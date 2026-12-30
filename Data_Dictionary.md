# Data dictionary

| Field | Type | Meaning |
|---|---|---|
| EmployeeID | Text | Fictional person identifier, expected unique and present |
| Department | Text | IT, Sales, Operations, Finance or HR |
| Email, Phone | Text | Dummy contact fields, checked for presence only |
| DateOfBirth | Date | Required for this exercise |
| HireDate | Date | Simulated start date |
| LeavingDate | Date | Blank for active employees |
| EmploymentStatus | Text | Active or Left at 2025-12-31 |
| JobRole, Location | Text | Fictional role and office |
| SourceRow | Integer | Original data position starting at 1 |
| RawDepartment | Text | Original spelling including spaces |
| Copies | Integer | Rows sharing the trimmed ID |
| MissingEmail, MissingPhone, MissingDOB, MissingID | Integer | 1 if blank after trimming |
| DuplicateID | Integer | 1 for every row sharing a nonblank ID |
| BadDepartment, StillBadDepartment | Integer | 1 if outside allowed list before or after correction |
| OtherIssues | Integer | Sum of all flags except department flags |
| HasError, AfterError | Integer | 1 if any rule fails before or after correction |
| Decision | Text | Review if any issue remains, otherwise Accept |

## Derived measures

| Measure | Definition | Filter context |
|---|---|---|
| Total Employees | Distinct unique IDs, accepted table | Department, location, hire date if applied |
| Active Headcount | Accepted people marked Active | Snapshot only; department and location |
| Left Employees | Accepted total minus active count | Assumes only Active and Left; no status slicer |
| Active Departments | Distinct departments of accepted Active rows | Workforce only |
| Raw Rows | All original audit rows | Company-wide |
| Affected Before | Sum of HasError | Company-wide |
| Review Rows | Sum of AfterError | Company-wide |
| Accepted Rows | Raw Rows minus Review Rows | Company-wide |
| Repaired Rows | Affected Before minus Review Rows | Company-wide; excluding quarantine |
| Error Rate Before / After | Counts failing before / after divided by original rows | Same fixed denominator |
| Score Before / After | One minus the relevant error rate | Same fixed denominator |
| Extra Rows | Nonblank ID records minus distinct nonblank IDs | Company-wide; not the duplicate-flag count |
| Issues Before / After | Sum of rule-specific flags in the disconnected Issues category | Company-wide; totals overlap |

**Model grain:** Employees is one row per accepted person. EmployeeAudit is one row per original form (including repeated IDs). Keep the audit disconnected from the workforce fact. Department and date dimensions each have a one-to-many, single-direction relationship to Employees. The active date relationship is HireDate; no historical headcount or attrition inference.

**Source:** fictional HR-Starter.zip exercise supplied for this project, 503 rows. Snapshot date 2025-12-31. The actual source file is data/Employee_Master.csv. Only whitespace and the authorised Ops alias are repaired; missing and unresolved values are retained for review.
