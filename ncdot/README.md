# NCDOT budget, STIP and P7.0 analysis workbooks

| File | Contents |
|---|---|
| `NCDOT_Budget_STIP_Analysis.xlsx` | NCDOT certified operating budget FY2023-24 to FY2026-27 (all 9-10 DOT budget codes, by fund, account, object category, positions) and the 2026-2035 STIP as amended Oct 2026 (programmed $ by year, mode, division, program, fund type, MPO/RPO). |
| `NC_P7_Scores_by_MPO_RPO.xlsx` | Prioritization 7.0 scores for all 2,754 projects, plus Regional Impact and Division Needs local input points assigned by each of the 37 MPOs/RPOs. |

Each workbook has a README sheet with sources, definitions and caveats.

## Sources (downloaded 2026-11-09)
- OSBM Certified Budget (BD307), Transportation: https://www.osbm.nc.gov/budget/certified-budget and the Prior Certified Budgets Archive.
- NCDOT 2026-2035 STIP Excel workbook (Oct 2026 amendment): https://connect.ncdot.gov/projects/planning/Pages/State-Transportation-Improvement-Program.aspx
- NCDOT SPOT, "P7 Quantitative Scores - All Projects 6-4-25 for Transmittal.xlsx": connect.ncdot.gov > Prioritization Data > Z - Archives > Prioritization 7.0 (P7) > Results.

## Rebuilding
`scripts/` holds the parsers. Convert each BD307 PDF with `pdftotext -layout`, run `parse_bd307.py <txt> <json>`, check with `validate.py <json> <column>`, then run `build_budget.py <workdir> <out.xlsx>` and `build_p7.py <workdir> <out.xlsx>` (they expect the downloads in `<workdir>/dl/`).
