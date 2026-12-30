# HR Workforce Analytics & Data Quality

A portfolio case study simulating an HR team preparing employee records for migration to a Human Capital Management (HCM) system. The goal is to identify quality issues, repair only approved department aliases and whitespace, quarantine unresolved records, and provide reliable workforce reporting.

**Tools:** Excel, Power Query (M), SQLite, Power BI (DAX, dimensional modelling), Git, Python (reproducibility and validation).

## Workflow

```text
Fictional employee CSV → Excel audit and quality checks
                      → Power Query audit from Raw table → accepted / review
                      → Power BI workforce, quality and hire-cohort reports
                      → independent SQLite and Python reconciliation
```

All 503 original forms are fictional (500 distinct employee IDs). The snapshot represents 31 December 2025. No real employee data is included.

## Findings

| KPI | Verified result |
|---|---:|
| Original forms | 503 |
| Accepted records | 475 |
| Unresolved records for review | 28 |
| Repeated rows above one per ID | 3 |
| Repaired records | 18 |
| Error rate, before → after | 9.15% → 5.57% |
| Quality score, before → after | 90.85% → 94.43% |
| Accepted workforce, active / left | 439 / 36 |

The quality score increased by 3.58 percentage points using the same denominator of 503. IT has the largest accepted active workforce (129). Duplicate groups are held rather than selecting a record without evidence.

## Verified Power BI dashboard

The original report was refreshed in Power BI Desktop and visually reconciled against SQLite. The Cork slicer was checked (158 accepted, 145 active); the live-audit version also displayed the same quality totals after refresh. The screenshot below shows the actual Power BI report after the tests.

![Workforce overview](screenshots/workforce.png)

![Live Power Query data quality audit](screenshots/quality.png)

## Reproduce

1. Open `Data_Quality_Report.xlsx`. Source contains the original data in the Raw table; Checks contains Excel formulas; EmployeeAudit, Employees, Rejected and Summary contain verified results. The workbook is a portable audit snapshot.
2. Open `dashboard/HR.pbip` in current Power BI Desktop. In Transform Data → Manage Parameters, set **WorkbookPath** to the absolute location of `Data_Quality_Report.xlsx`. Choose Close & Apply and Refresh. Power Query reads Raw, applies the supplied cleaning rules, then derives accepted Employees from EmployeeAudit. No Power BI Service account is needed for local viewing. The PBIP source is intentionally used instead of a binary PBIX for transparent version control.
3. For an independent SQL check, import `data/Employee_Master.csv` into DB Browser for SQLite as table raw, retaining whitespace. Run `sql/analysis.sql`. The first result should show 503, 3, 46, 28, 475, 439.
4. To reproduce using Python, install dependencies and run:
   ```shell
   python -m pip install -r requirements.txt
   python scripts/build_audit.py
   python -m unittest discover -s tests -v
   ```
   The audit script recreates the verified workbook and reports. The Power BI source can be regenerated with `python scripts/build_powerbi.py` and schema-checked with `python scripts/validate_powerbi.py` (requires network access to Microsoft's public JSON schemas).

## Repository contents

- `data/Employee_Master.csv` – unchanged fictional starter data
- `Data_Quality_Report.xlsx` – raw data, formulas, audit output, accepted and rejected records, KPI summary
- `Audit.pq`, `sql/analysis.sql` – repeatable Power Query and SQLite audit logic
- `dashboard/HR.pbip` – editable Power BI semantic model and report, including live audit
- `reports/` – verified audit results and key metrics
- `screenshots/` – actual report screenshots and independently rendered static previews
- `Data_Dictionary.md`, `Business_Insights.md` – KPI definitions and management recommendations

## Validation and limitations

Ten automated data/workbook tests passed. Python and the original SQLite audit agree row by row. The original Power BI JSON definitions passed Microsoft schema checks. Live Power BI Desktop views and location filtering were checked against those results. Excel's own native Power Query installation could not be completed on the test laptop, so the saved Excel workbook uses independently verified audit snapshots and formula checks, while the actual repeatable Power Query transformation runs in the live Power BI project. The optional Windows Excel query installer is provided as a starting point and is not certified as working.

Both quality rate denominators include all original forms; quarantining a record is not repair. The six checks measure only the specified rules, not every HCM migration requirement. The fictional hire dates do not support historical workforce or attrition inference. This is a learning project developed with AI assistance, not a real employer deployment.

References: [Power BI Projects](https://learn.microsoft.com/en-us/power-bi/developer/projects/projects-overview), [star schema guidance](https://learn.microsoft.com/en-us/power-bi/guidance/star-schema).
