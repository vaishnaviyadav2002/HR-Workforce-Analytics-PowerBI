"""Generate Power BI Project source (PBIP + TMSL model + PBIR report)."""
from pathlib import Path
import json
import uuid
from build_audit import FIELDS,AUDIT_FIELDS,DATES

ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'dashboard'
NAME='HR'
MODEL=OUT/(NAME+'.SemanticModel')
REPORT=OUT/(NAME+'.Report')
DEFINITION=REPORT/'definition'
FABRIC='https://developer.microsoft.com/json-schemas/fabric/'
REPORT_SCHEMA=FABRIC+'item/report/definition/'
NUMBERS={'SourceRow','Copies','MissingEmail','MissingPhone','MissingDOB','DuplicateID','MissingID','BadDepartment','StillBadDepartment','OtherIssues','HasError','AfterError'}
def uid(key):return uuid.uuid5(uuid.NAMESPACE_URL,'hr-workforce/'+key).hex
def save(path,data):
    path.parent.mkdir(parents=True,exist_ok=True)
    path.write_text(json.dumps(data,indent=2,ensure_ascii=False)+'\n',encoding='utf-8')
def measure(name,expression,description,fmt='0'):
    return {'name':name,'expression':expression,'formatString':fmt,'description':description,'lineageTag':uid(name)}
def col(name,dt,table,source=None,hidden=False,sort_by=None):
    v={'name':name,'dataType':dt,'sourceColumn':source or name,'summarizeBy':'none','lineageTag':uid(table+'/'+name)}
    if hidden:v['isHidden']=True
    if dt=='dateTime':v['formatString']='yyyy-MM-dd';v['annotations']=[{'name':'UnderlyingDateTimeDataType','value':'Date'}]
    if sort_by:v['sortByColumn']=sort_by
    return v
def workbook_table(name,fields,measures):
    types=[]
    cols=[]
    for field in fields:
        typ='dateTime' if field in DATES else 'int64' if field in NUMBERS else 'string'
        mtype='type date' if field in DATES else 'Int64.Type' if field in NUMBERS else 'type text'
        types.append('{"'+field+'", '+mtype+'}')
        cols.append(col(field,typ,name,hidden=field in {'Email','Phone','DateOfBirth'}))
    q=['let','    Workbook = Excel.Workbook(File.Contents(WorkbookPath), null, true),',
       f'    Source = Workbook{{[Item="{name}", Kind="Table"]}}[Data],',
       '    Types = Table.TransformColumnTypes(Source, {'+', '.join(types)+'}, "en-GB")','in','    Types']
    return {'name':name,'lineageTag':uid(name),'columns':cols,'measures':measures,'partitions':[{'name':name,'mode':'import','source':{'type':'m','expression':q}}]}
def mt(name,columns,m_expr):
    return {'name':name,'lineageTag':uid(name),'columns':columns,'partitions':[{'name':name,'mode':'import','source':{'type':'m','expression':m_expr}}]}
workforce=[
 measure('Total Employees','DISTINCTCOUNT(Employees[EmployeeID])','Unique accepted people, not all source rows.'),
 measure('Active Headcount','CALCULATE([Total Employees], Employees[EmploymentStatus] = "Active")','Accepted people with Active status at snapshot.'),
 measure('Left Employees','[Total Employees] - [Active Headcount]','Accepted people marked Left, without a status filter.'),
 measure('Active Departments','CALCULATE(DISTINCTCOUNT(Employees[Department]), Employees[EmploymentStatus] = "Active")','Departments with accepted active employees.')]
audit=[
 measure('Raw Rows','COUNTROWS(EmployeeAudit)','All source forms.'),
 measure('Affected Before','SUM(EmployeeAudit[HasError])','Rows with at least one original error.'),
 measure('Review Rows','SUM(EmployeeAudit[AfterError])','Rows with unresolved errors after approved correction.'),
 measure('Accepted Rows','[Raw Rows] - [Review Rows]','Rows passing all six checks.'),
 measure('Repaired Rows','[Affected Before] - [Review Rows]','Rows corrected, not rows merely quarantined.'),
 measure('Error Rate Before','DIVIDE([Affected Before], [Raw Rows], 0)','Before errors / original rows.','0.00%'),
 measure('Error Rate After','DIVIDE([Review Rows], [Raw Rows], 0)','Unresolved errors / original rows.','0.00%'),
 measure('Score Before','1 - [Error Rate Before]','Share passing all rules before.','0.00%'),
 measure('Score After','1 - [Error Rate After]','Share passing all rules after.','0.00%'),
 measure('Extra Rows','COUNTROWS(FILTER(EmployeeAudit, EmployeeAudit[MissingID] = 0)) - CALCULATE(DISTINCTCOUNT(EmployeeAudit[EmployeeID]), EmployeeAudit[MissingID] = 0)','Nonblank ID rows minus distinct nonblank IDs.'),
 measure('Issues Before','SWITCH(SELECTEDVALUE(Issues[Issue]), "Department", SUM(EmployeeAudit[BadDepartment]), "Email", SUM(EmployeeAudit[MissingEmail]), "Phone", SUM(EmployeeAudit[MissingPhone]), "Birth date", SUM(EmployeeAudit[MissingDOB]), "Repeated ID", SUM(EmployeeAudit[DuplicateID]), "Missing ID", SUM(EmployeeAudit[MissingID]))','Rows failing selected rule before correction.'),
 measure('Issues After','IF(SELECTEDVALUE(Issues[Issue]) = "Department", SUM(EmployeeAudit[StillBadDepartment]), [Issues Before])','Rows failing selected rule after correction.')]
def relationship(fr,fc,to,tc):
    return {'name':uid(fr+fc+to+tc),'fromTable':fr,'fromColumn':fc,'toTable':to,'toColumn':tc,'crossFilteringBehavior':'oneDirection','fromCardinality':'many','toCardinality':'one','isActive':True}
tables=[workbook_table('Employees',FIELDS,workforce),workbook_table('EmployeeAudit',AUDIT_FIELDS,audit),
        mt('DimDepartment',[col('Department','string','DimDepartment')],['let','    Source = #table(type table [Department=text], {{"IT"},{"Sales"},{"Operations"},{"Finance"},{"HR"}})','in','    Source']),
        mt('DimDate',[col('Date','dateTime','DimDate'),col('Year','int64','DimDate'),col('Month','string','DimDate',sort_by='MonthNo'),col('MonthNo','int64','DimDate',hidden=True)],
           ['let','    Dates = List.Dates(#date(2010,1,1), Duration.Days(#date(2025,12,31)-#date(2010,1,1))+1, #duration(1,0,0,0)),','    Source = Table.FromList(Dates, Splitter.SplitByNothing(), {"Date"}),','    Typed = Table.TransformColumnTypes(Source,{{"Date", type date}}),','    Year = Table.AddColumn(Typed,"Year", each Date.Year([Date]), Int64.Type),','    Month = Table.AddColumn(Year,"Month", each Date.ToText([Date],"MMM","en-GB"), type text),','    MonthNo = Table.AddColumn(Month,"MonthNo", each Date.Month([Date]), Int64.Type)','in','    MonthNo']),
        mt('Issues',[col('Issue','string','Issues')],['let','    Source = #table(type table [Issue=text], {{"Department"},{"Email"},{"Phone"},{"Birth date"},{"Repeated ID"},{"Missing ID"}})','in','    Source'])]
# Use the same supplied Power Query audit in the Power BI engine.
audit_source=(ROOT/'Audit.pq').read_text(encoding='utf-8-sig').replace(
    'Source = Excel.CurrentWorkbook(){[Name="Raw"]}[Content],',
    'Workbook = Excel.Workbook(File.Contents(WorkbookPath), null, true), Source = Workbook{[Item="Raw", Kind="Table"]}[Data],')
audit_source=audit_source.replace(
    'Dates = Table.TransformColumnTypes(K,{{"HireDate",type date},{"LeavingDate",type date},{"DateOfBirth",type date}},"en-GB")',
    'Dates = Table.TransformColumnTypes(K,{{"HireDate",type date},{"LeavingDate",type date},{"DateOfBirth",type date},{"Email",type text},{"Phone",type text},{"EmploymentStatus",type text},{"JobRole",type text},{"Location",type text},{"RawDepartment",type text}},"en-GB")')
tables[1]['partitions'][0]['source']['expression']=audit_source.splitlines()
tables[0]['partitions'][0]['source']['expression']=[
    'let',
    '    Source = EmployeeAudit,',
    '    Accepted = Table.SelectRows(Source, each [Decision] = "Accept"),',
    '    Columns = Table.SelectColumns(Accepted, {"EmployeeID","Department","Email","Phone","DateOfBirth","HireDate","LeavingDate","EmploymentStatus","JobRole","Location"}),',
    '    Types = Table.TransformColumnTypes(Columns, {{"EmployeeID",type text},{"Department",type text},{"Email",type text},{"Phone",type text},{"DateOfBirth",type date},{"HireDate",type date},{"LeavingDate",type date},{"EmploymentStatus",type text},{"JobRole",type text},{"Location",type text}}, "en-GB")',
    'in',
    '    Types']
tables[2]['columns'][0]['isKey']=True
tables[3]['columns'][0]['isKey']=True
tables[3]['dataCategory']='Time'
model={'name':'HR Workforce Analytics','compatibilityLevel':1601,'model':{'culture':'en-GB','defaultPowerBIDataSourceVersion':'powerBI_V3',
        'sourceQueryCulture':'en-GB','dataAccessOptions':{'legacyRedirects':True,'returnErrorValuesAsNull':True},
        'expressions':[{'name':'WorkbookPath','kind':'m','expression':'"C:\\HR_Project\\Data_Quality_Report.xlsx" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]','annotations':[{'name':'PBI_ResultType','value':'Text'}]}],
        'tables':tables,'relationships':[relationship('Employees','Department','DimDepartment','Department'),relationship('Employees','HireDate','DimDate','Date')],
        'annotations':[{'name':'PBI_QueryOrder','value':json.dumps(['WorkbookPath','EmployeeAudit','Employees','DimDepartment','DimDate','Issues'])},{'name':'__PBI_TimeIntelligenceEnabled','value':'0'}]}}
save(MODEL/'model.bim',model)
save(MODEL/'definition.pbism',{'$schema':FABRIC+'item/semanticModel/definitionProperties/1.0.0/schema.json','version':'4.0','settings':{'qnaEnabled':False}})
save(OUT/(NAME+'.pbip'),{'$schema':FABRIC+'pbip/pbipProperties/1.0.0/schema.json','version':'1.0','artifacts':[{'report':{'path':NAME+'.Report'}}],'settings':{'enableAutoRecovery':True}})
save(REPORT/'definition.pbir',{'$schema':FABRIC+'item/report/definitionProperties/2.0.0/schema.json','version':'4.0','datasetReference':{'byPath':{'path':'../'+NAME+'.SemanticModel'}}})
save(DEFINITION/'version.json',{'$schema':REPORT_SCHEMA+'versionMetadata/1.0.0/schema.json','version':'2.0.0'})
save(DEFINITION/'report.json',{'$schema':REPORT_SCHEMA+'report/3.0.0/schema.json','themeCollection':{}})
pages=['workforce','quality','cohorts']
save(DEFINITION/'pages/pages.json',{'$schema':REPORT_SCHEMA+'pagesMetadata/1.0.0/schema.json','pageOrder':pages,'activePageName':'workforce'})
def page(key,label):
    save(DEFINITION/'pages'/key/'page.json',{'$schema':REPORT_SCHEMA+'page/2.0.0/schema.json','name':key,'displayName':label,'displayOption':'FitToPage','height':720,'width':1280})
def proj(t,name,kind='Measure'):
    return {'field':{kind:{'Expression':{'SourceRef':{'Entity':t}},'Property':name}},'queryRef':t+'.'+name,'nativeQueryRef':name}
def literal(value):
    if isinstance(value,bool): value='true' if value else 'false'
    elif isinstance(value,int):value=f'{value}D'
    else:value="'"+value.replace("'","''")+"'"
    return {'expr':{'Literal':{'Value':value}}}
def make_visual(page,id,type_,pos,roles=None,title=None,objects=None):
    key=uid(page+'/'+id)[:20];x,y,w,h=pos
    visual={'visualType':type_,'drillFilterOtherVisuals':True}
    if roles:visual['query']={'queryState':{k:{'projections':v} for k,v in roles.items()}}
    if title:visual['visualContainerObjects']={'title':[{'properties':{'show':literal(True),'text':literal(title),'fontColor':{'solid':{'color':literal('#17364B')}},'fontSize':literal(12)}}]}
    if objects:visual['objects']=objects
    save(DEFINITION/'pages'/page/'visuals'/key/'visual.json',{'$schema':REPORT_SCHEMA+'visualContainer/2.0.0/schema.json','name':key,
          'position':{'x':x,'y':y,'width':w,'height':h,'z':y*10+x,'tabOrder':y*10+x},'visual':visual})
def cards(pg,table,metrics,start_y=74):
    n=len(metrics);width=(1200-(n-1)*12)//n
    for i,metric in enumerate(metrics):
        make_visual(pg,metric,'card',(40+i*(width+12),start_y,width,108),{'Values':[proj(table,metric)]},metric)
def label(pg,key,text,pos,fontsize=23):
    make_visual(pg,key,'textbox',pos,objects={'general':[{'properties':{'paragraphs':[{'textRuns':[{'value':text,'textStyle':{'fontSize':str(fontsize)+'pt','fontWeight':'bold','color':'#17364B'}}]}]}}]})
def bar(pg,id,pos,category,values,title,visual_type='clusteredBarChart'):
    make_visual(pg,id,visual_type,pos,{'Category':[proj(*category,'Column')],'Y':[proj(*v) for v in values]},title)
page('workforce','Workforce overview')
label('workforce','heading','Accepted workforce | 31 Dec 2025',(30,15,1200,50))
cards('workforce','Employees',['Total Employees','Active Headcount','Left Employees','Active Departments'])
bar('workforce','departments',(40,205,700,390),('DimDepartment','Department'),[('Employees','Active Headcount')],'Active employees by department')
make_visual('workforce','location','tableEx',(760,205,480,255),{'Values':[proj('Employees','Location','Column'),proj('Employees','Total Employees'),proj('Employees','Active Headcount')]},'Workforce by location')
make_visual('workforce','location-filter','slicer',(760,475,480,120),{'Values':[proj('Employees','Location','Column')]},'Filter by location')
label('workforce','scope','Only accepted records are included; 28 source forms are awaiting review.',(40,635,1190,45),12)
page('quality','Data quality')
label('quality','heading','Migration readiness | quality audit',(30,15,1200,50))
cards('quality','EmployeeAudit',['Raw Rows','Accepted Rows','Review Rows','Extra Rows','Repaired Rows'])
cards('quality','EmployeeAudit',['Error Rate Before','Error Rate After','Score Before','Score After'],198)
bar('quality','issue-chart',(40,330,1200,310),('Issues','Issue'),[('EmployeeAudit','Issues Before'),('EmployeeAudit','Issues After')],'Rows failing each rule')
label('quality','scope','Both stages use all 503 original rows. One row can fail multiple rules; quarantine is not repair.',(40,655,1200,45),12)
page('cohorts','Hiring cohorts')
label('cohorts','heading','Accepted records by hire year | simulated',(30,15,1200,50))
bar('cohorts','years',(40,85,1200,515),('DimDate','Year'),[('Employees','Total Employees')],'Accepted records by year of hire','clusteredColumnChart')
label('cohorts','scope','Cohorts show hire years of accepted records, not historical headcount or attrition.',(40,635,1200,45),12)
print('Power BI project authored:',OUT/(NAME+'.pbip'))
