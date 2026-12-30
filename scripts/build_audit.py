"""Reproduce the supplied HR migration exercise and create a review workbook."""
from __future__ import annotations
import csv
import json
import sqlite3
from collections import Counter
from datetime import date, datetime
from pathlib import Path
import xlsxwriter

ROOT = Path(__file__).resolve().parents[1]
DEPTS = ("IT", "Sales", "Operations", "Finance", "HR")
FIELDS = ("EmployeeID","Department","Email","Phone","DateOfBirth","HireDate","LeavingDate","EmploymentStatus","JobRole","Location")
DATES = {"DateOfBirth", "HireDate", "LeavingDate"}
FLAGS = ("MissingEmail","MissingPhone","MissingDOB","BadDepartment","DuplicateID","MissingID")
AUDIT_FIELDS = ("EmployeeID","RawDepartment", *FIELDS[2:], "SourceRow","Copies","Department",
                "MissingEmail","MissingPhone","MissingDOB","DuplicateID","MissingID","BadDepartment",
                "StillBadDepartment","OtherIssues","HasError","AfterError","Decision")
AS_OF = date(2025,12,31)

def read_source(path=ROOT/"data/Employee_Master.csv"):
    with open(path, newline="", encoding="utf-8-sig") as file:
        reader = csv.DictReader(file)
        if tuple(reader.fieldnames or ()) != FIELDS:
            raise ValueError(f"Unexpected columns: {reader.fieldnames}")
        rows = list(reader)
    if not rows:
        raise ValueError("Empty source")
    return rows

def audit(rows):
    counts = Counter(row["EmployeeID"].strip() for row in rows)
    audited = []
    for index,row in enumerate(rows,1):
        person_id = row["EmployeeID"].strip()
        raw_dep = row["Department"]
        dep = raw_dep.strip()
        if dep == "Ops":
            dep = "Operations"
        flags = {"MissingEmail":int(not row["Email"].strip()),
                 "MissingPhone":int(not row["Phone"].strip()),
                 "MissingDOB":int(not row["DateOfBirth"].strip()),
                 "BadDepartment":int(raw_dep not in DEPTS),
                 "DuplicateID":int(bool(person_id) and counts[person_id]>1),
                 "MissingID":int(not person_id)}
        other = sum(flags[k] for k in FLAGS if k!="BadDepartment")
        still_bad=int(dep not in DEPTS)
        before=int(bool(other+flags["BadDepartment"]))
        after=int(bool(other+still_bad))
        audited.append({**row,"EmployeeID":person_id,"RawDepartment":raw_dep,
                        "Department":dep,"SourceRow":index,"Copies":counts[person_id],
                        **flags,"StillBadDepartment":still_bad,"OtherIssues":other,
                        "HasError":before,"AfterError":after,"Decision":"Review" if after else "Accept"})
    return audited

def summarize(rows, audited):
    accepted=[a for a in audited if a["Decision"]=="Accept"]
    review=[a for a in audited if a["Decision"]=="Review"]
    active=[a for a in accepted if a["EmploymentStatus"]=="Active"]
    before=sum(a["HasError"] for a in audited)
    after=sum(a["AfterError"] for a in audited)
    nonblank=[r["EmployeeID"].strip() for r in rows if r["EmployeeID"].strip()]
    return {"raw_rows":len(rows),"unique_ids":len(set(nonblank)),"extra_rows":len(nonblank)-len(set(nonblank)),
            "affected_before":before,"review_rows":after,"accepted_rows":len(accepted),"repaired_rows":before-after,
            "active_headcount":len(active),"left_employees":len(accepted)-len(active),
            "active_departments":len({a["Department"] for a in active}),
            "before_rate":before/len(rows),"after_rate":after/len(rows),
            "before_score":1-before/len(rows),"after_score":1-after/len(rows),
            "flag_counts_before":{k:sum(a[k] for a in audited) for k in FLAGS},
            "flag_counts_after":{k:sum(a["StillBadDepartment" if k=="BadDepartment" else k] for a in audited) for k in FLAGS},
            "active_by_department":dict(Counter(a["Department"] for a in active).most_common()),
            "location_accepted":dict(sorted(Counter(a["Location"] for a in accepted).items())),
            "location_active":dict(sorted(Counter(a["Location"] for a in active).items())),
            "hire_year_counts":dict(sorted(Counter(a["HireDate"][:4] for a in accepted).items())),
            "duplicate_groups":{key:count for key,count in Counter(nonblank).items() if count>1}}

def sql_verify(rows, audited, result):
    with sqlite3.connect(":memory:") as con:
        con.execute("CREATE TABLE raw ("+", ".join(f'"{c}" TEXT' for c in FIELDS)+")")
        con.executemany("INSERT INTO raw VALUES ("+",".join("?" for _ in FIELDS)+")",
                        [tuple(row[c] for c in FIELDS) for row in rows])
        con.executescript((ROOT/"sql/analysis.sql").read_text())
        headline=con.execute("""SELECT count(*), count(nullif(id,''))-count(DISTINCT nullif(id,'')),
                                sum(before_error),sum(after_error),sum(1-after_error),
                                sum(after_error=0 AND EmploymentStatus='Active') FROM audit""").fetchone()
        expected=(result["raw_rows"],result["extra_rows"],result["affected_before"],result["review_rows"],
                  result["accepted_rows"],result["active_headcount"])
        assert headline==expected,(headline,expected)
        sql_deps=dict(con.execute("""SELECT clean_dep,count(*) FROM audit WHERE after_error=0
                                      AND EmploymentStatus='Active' GROUP BY clean_dep""").fetchall())
        assert sql_deps==result["active_by_department"]
        sql_rows=Counter(con.execute("SELECT id, Department, clean_dep, copies, before_error, after_error FROM audit"))
        python_rows=Counter((a["EmployeeID"],a["RawDepartment"],a["Department"],a["Copies"],a["HasError"],a["AfterError"]) for a in audited)
        assert sql_rows==python_rows
        assert dict(con.execute("SELECT id,count(*) FROM staged WHERE copies>1 GROUP BY id"))==result["duplicate_groups"]
    return headline

def write_csv(path, columns, rows):
    with open(path,"w",newline="",encoding="utf-8") as file:
        writer=csv.DictWriter(file,fieldnames=columns,extrasaction="ignore")
        writer.writeheader(); writer.writerows(rows)

def write_workbook(rows, audited, s, path):
    with xlsxwriter.Workbook(str(path)) as wb:
        wb.set_properties({"title":"HR Workforce Analytics and Data Quality","comments":"Fictional 31 Dec 2025 teaching snapshot. Audit rules and cached output independently verified."})
        navy="#17364B"; teal="#187F83"; orange="#C57037"
        title=wb.add_format({"bold":True,"font_size":18,"font_color":navy})
        header=wb.add_format({"bold":True,"font_color":"white","bg_color":navy,"text_wrap":True,"valign":"vcenter"})
        date_fmt=wb.add_format({"num_format":"yyyy-mm-dd"})
        text_fmt=wb.add_format({"num_format":"@"})
        pct=wb.add_format({"num_format":"0.00%","font_color":teal,"bold":True})
        whole=wb.add_format({"num_format":"#,##0","font_color":navy,"bold":True})
        bad=wb.add_format({"bg_color":"#FAE7D7","font_color":"#8C3617"})
        okay=wb.add_format({"bg_color":"#DCF0E7","font_color":"#106348"})
        wrapped=wb.add_format({"text_wrap":True,"valign":"top"})
        def table_sheet(name, table_name, cols, records):
            ws=wb.add_worksheet(name); ws.freeze_panes(1,1); ws.set_row(0,30)
            ws.set_tab_color(teal if name in ("Employees","Summary") else navy)
            for i,c in enumerate(cols):
                width=30 if c in ("Email","JobRole") else 17 if c in ("Department","RawDepartment","EmploymentStatus","Decision") else 15
                ws.set_column(i,i,width,date_fmt if c in DATES else None)
            for row_num,record in enumerate(records,1):
                for i,c in enumerate(cols):
                    value=record[c]
                    if c in DATES:
                        if value: ws.write_datetime(row_num,i,datetime.fromisoformat(value),date_fmt)
                    elif isinstance(value,int): ws.write_number(row_num,i,value)
                    elif value: ws.write_string(row_num,i,value,text_fmt if c=="EmployeeID" else None)
            ws.add_table(0,0,len(records),len(cols)-1,{"name":table_name,"style":"Table Style Medium 2","columns":[{"header":c} for c in cols]})
            return ws
        source=table_sheet("Source","Raw",FIELDS,rows)
        auditws=table_sheet("EmployeeAudit","EmployeeAudit",AUDIT_FIELDS,audited)
        accepted=[a for a in audited if a["Decision"]=="Accept"]
        rejected=[a for a in audited if a["Decision"]=="Review"]
        table_sheet("Employees","Employees",FIELDS,accepted)
        table_sheet("Rejected","Rejected",AUDIT_FIELDS,rejected)
        for key in ("HasError","AfterError","StillBadDepartment","DuplicateID"):
            i=AUDIT_FIELDS.index(key)
            auditws.conditional_format(1,i,len(audited),i,{"type":"cell","criteria":"==","value":1,"format":bad})
        checks=wb.add_worksheet("Checks"); checks.freeze_panes(1,0); checks.set_row(0,30)
        checks.set_column("A:G",16); checks.set_column("H:H",14); checks.set_column("J:K",24)
        labels=["MissingEmail","MissingPhone","MissingDOB","BadDept","DuplicateID","MissingID","HasError"]
        checks.write_row(0,0,labels,header)
        def formulas(n):
            return [f'=--(LEN(TRIM(Source!C{n}))=0)',f'=--(LEN(TRIM(Source!D{n}))=0)',
                    f'=--(LEN(TRIM(Source!E{n}))=0)',
                    '=--NOT(OR('+','.join(f'EXACT(Source!B{n},"{d}")' for d in DEPTS)+'))',
                    f'=--AND(Source!A{n}<>"",COUNTIF(Raw[EmployeeID],Source!A{n})>1)',
                    f'=--(LEN(TRIM(Source!A{n}))=0)',f'=--(SUM(A{n}:F{n})>0)']
        for n,a in enumerate(audited,2):
            for col,(f,k) in enumerate(zip(formulas(n),(*FLAGS,"HasError"))):
                checks.write_formula(n-1,col,f,None,a[k])
        totals=s["flag_counts_before"]; end=len(rows)+1
        for col,k in enumerate((*FLAGS,"HasError")):
            letter=chr(65+col)
            checks.write_formula(end,col,f'=SUM({letter}2:{letter}{end})',whole,s["affected_before"] if k=="HasError" else totals[k])
        checks.write(end,7,"Totals",header)
        checks.write("J1","Extra duplicate rows",header)
        checks.write_formula("J2",'=SUMPRODUCT((Raw[EmployeeID]<>"")*1)-SUMPRODUCT((Raw[EmployeeID]<>"")/COUNTIF(Raw[EmployeeID],Raw[EmployeeID]&""))',whole,s["extra_rows"])
        checks.conditional_format(1,0,len(rows),6,{"type":"cell","criteria":"==","value":1,"format":bad})
        summary=wb.add_worksheet("Summary"); summary.set_tab_color(teal); summary.set_column("A:A",30); summary.set_column("B:B",18); summary.set_column("D:D",58)
        summary.write("A1","Migration quality summary",title)
        measures=[("Original","=ROWS(EmployeeAudit[EmployeeID])",s["raw_rows"]),
                  ("Accepted","=ROWS(Employees[EmployeeID])",s["accepted_rows"]),
                  ("Review","=ROWS(Rejected[EmployeeID])",s["review_rows"]),
                  ("Difference","=B2-B3-B4",0),
                  ("Before rate","=SUM(EmployeeAudit[HasError])/B2",s["before_rate"]),
                  ("After rate","=SUM(EmployeeAudit[AfterError])/B2",s["after_rate"]),
                  ("Before score","=1-B6",s["before_score"]),
                  ("After score","=1-B7",s["after_score"]),
                  ("Repaired rows","=SUM(EmployeeAudit[HasError])-SUM(EmployeeAudit[AfterError])",s["repaired_rows"]),
                  ("Active headcount",'=COUNTIF(Employees[EmploymentStatus],"Active")',s["active_headcount"]),
                  ("Left employees",'=COUNTIF(Employees[EmploymentStatus],"Left")',s["left_employees"])]
        for idx,(label,formula,value) in enumerate(measures,1):
            summary.write(idx,0,label); summary.write_formula(idx,1,formula,pct if 5<=idx<=8 else whole,value)
        summary.write("D2","Scope: fictional source, as at 31 December 2025.",wrapped)
        summary.write("D4","Both error rates use all original rows, including rejected rows.",wrapped)
        summary.write("D6","Rejected rows are not repaired. Confirm them against an authoritative HR system.",wrapped)
        summary.write("D8","Source is intentionally preserved. Audit, Employees and Rejected are generated snapshots; install the Excel Power Query recipes for native refresh.",wrapped)
        summary.set_row(7,44)
        summary.write_row("A15",["Rule","Before","After"],header); summary.set_column("C:C",14)
        for idx,k in enumerate(FLAGS,15):
            summary.write(idx,0,k); summary.write_formula(idx,1,f"=SUM(EmployeeAudit[{k}])",None,s["flag_counts_before"][k]); summary.write_formula(idx,2,f"=SUM(EmployeeAudit[{'StillBadDepartment' if k=='BadDepartment' else k}])",None,s["flag_counts_after"][k])
        chart=wb.add_chart({"type":"bar"}); chart.add_series({"name":"Before","categories":"=Summary!$A$16:$A$21","values":"=Summary!$B$16:$B$21","fill":{"color":orange}}); chart.add_series({"name":"After","categories":"=Summary!$A$16:$A$21","values":"=Summary!$C$16:$C$21","fill":{"color":teal}}); chart.set_title({"name":"Rows failing each rule"}); chart.set_legend({"position":"bottom"}); summary.insert_chart("E11",chart)
        summary.activate()
        overview=wb.add_worksheet("ReadMe"); overview.set_column("A:A",25); overview.set_column("B:B",95); overview.write("A1","Workbook guide",title)
        for idx,(a,b) in enumerate([
            ("Source","Original 503 rows, imported without trimming. Do not edit the source CSV."),
            ("Checks","Manual Excel formula flags on the supplied 503 rows. Duplicate ID flags count every member; extra rows count repeats beyond one."),
            ("EmployeeAudit","Row-by-row output from the same rules in Audit.pq, independently reconciled against SQLite."),
            ("Employees","Accepted rows; unique IDs only. Rejected records are not included in the workforce metrics."),
            ("Rejected","Unresolved rows; all members of repeated-ID groups are held."),
            ("Summary","Migration totals, quality scores and workforce metrics with saved formula values."),
            ("Refresh","This portable workbook contains verified snapshots. For live Excel queries, run scripts/Install-ExcelQueries.ps1 on Windows with Excel installed. Keep the CSV and workbook together."),
            ("Source licence","Fictional starter dataset provided for this exercise. No real employee or employer details.")],2):
            overview.write(idx,0,a,header); overview.write(idx,1,b,wrapped); overview.set_row(idx,38)

def main():
    rows=read_source(); audited=audit(rows); s=summarize(rows,audited)
    sql_verify(rows,audited,s)
    for sub in ("reports","data"): (ROOT/sub).mkdir(exist_ok=True)
    (ROOT/"reports/verified_metrics.json").write_text(json.dumps(s,indent=2)+"\n")
    write_csv(ROOT/"reports/audit.csv",AUDIT_FIELDS,audited)
    write_csv(ROOT/"reports/accepted.csv",FIELDS,[a for a in audited if not a["AfterError"]])
    write_csv(ROOT/"reports/rejected.csv",AUDIT_FIELDS,[a for a in audited if a["AfterError"]])
    write_workbook(rows,audited,s,ROOT/"Data_Quality_Report.xlsx")
    print(json.dumps(s,indent=2))
if __name__=="__main__": main()
