"""Validate PBIR files against public Microsoft JSON schemas and bindings."""
import json
from pathlib import Path
from urllib.request import urlopen
from urllib.parse import urlparse
import jsonschema
from referencing import Registry, Resource
from functools import lru_cache

ROOT=Path(__file__).resolve().parents[1]
@lru_cache(maxsize=None)
def get(uri):
    if urlparse(uri).netloc not in {'developer.microsoft.com','raw.githubusercontent.com'}:
        raise ValueError(f'Unexpected schema host: {uri}')
    with urlopen(uri,timeout=30) as f:return json.load(f)
def retrieve(uri):
    return Resource.from_contents(get(uri))
def main():
    report=ROOT/'dashboard'
    model=json.loads((report/'HR.SemanticModel/model.bim').read_text())
    bindings={t['name']:{'Column':{c['name'] for c in t['columns']},'Measure':{m['name'] for m in t.get('measures',[])}} for t in model['model']['tables']}
    n=0
    for p in sorted(report.rglob('*')):
        if not p.is_file() or p.suffix not in {'.json','.pbip','.pbir','.pbism'}:continue
        d=json.loads(p.read_text())
        if '$schema' not in d:continue
        schema=get(d['$schema']); validator=jsonschema.validators.validator_for(schema)(schema,registry=Registry(retrieve=retrieve))
        errors=sorted(validator.iter_errors(d),key=lambda e:str(e.path))
        if errors:
            print('FAILED',p)
            for e in errors:print(list(e.path),e.message)
            raise SystemExit(1)
        n+=1
        if p.name=='visual.json':
            for role in d['visual'].get('query',{}).get('queryState',{}).values():
                for pr in role['projections']:
                    k,field=next(iter(pr['field'].items())); entity=field['Expression']['SourceRef']['Entity']
                    assert field['Property'] in bindings[entity][k],(p,entity,field)
    print(f'{n} Power BI definition files passed Microsoft JSON schema validation. All report bindings match model fields.')
if __name__=='__main__':main()
