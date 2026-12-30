# HCM migration recommendation

## Decision

I recommend a staged migration rather than importing the whole file. Of 503 fictional source records, 475 pass the six agreed data quality rules and 28 need further review. The accepted records contain 439 active employees and 36 employees marked Left as at 31 December 2025. These are counts of the accepted subset, not the verified population of a real organisation.

## What the audit found

- 46 records initially failed one or more rules (9.15% of the 503 rows). Correcting leading/trailing spaces and the approved department alias Ops resolved 18 rows. The unresolved rate is 5.57%, a decline of 3.58 percentage points. The quality score rose from 90.85% to 94.43%.
- Department errors fell from 22 to 4. The four remaining Unknown departments should not be guessed. Ten missing emails are now the largest remaining individual rule count; there are also eight missing phones and five missing birth dates.
- EMP042 occurs three times and EMP043 twice: five affected rows and three extra rows. Without a trusted record to identify the correct version, all five records are quarantined. One row can fail multiple rules.
- IT has the largest accepted active workforce (129 of 439), followed by Sales (108), Operations (95), Finance (65) and HR (42). The 28 unresolved rows could change these counts.

## Next steps

| Action | Suggested owner | Release condition |
|---|---|---|
| Verify missing contact and birth fields against trusted employee records | HR operations | Valid source values supplied or documented waiver; no fabricated data |
| Resolve the four Unknown departments | Department owners | Each maps to an approved value or approved exception |
| Review both duplicate ID groups | HR master data owner | One independently verified record per person |
| Run all six checks again and reconcile counts | HR data analyst | Review queue resolved or signed off; accepted + review = source count |

A passing score measures these six checks only. It does not establish accuracy of contact details, identity, all mandatory HCM fields or historical attrition. A real migration needs documented business rules, permissions and HR sign-off. The fictional hiring dates do not establish historical headcount.
