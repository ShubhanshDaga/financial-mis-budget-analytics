# Financial MIS & Budget Variance Analytics

A formula-driven Microsoft Excel portfolio project for management information systems (MIS), financial planning and analysis (FP&A), and business analytics. **Original AI-assisted practice project using synthetic data**, not company accounts or actual financial results. Personal validation and skill practice are in progress.

## Business problem

A finance team needs to compare actual spending with budget, identify overspending by department and month, and verify that reporting totals reconcile. This workbook models 288 expense records across six departments, four cost heads and 12 months in 2025. Amounts are in INR.

## Executive findings (synthetic example)

| Metric | Result |
|---|---:|
| Expense records | 288 |
| FY 2025 budget | INR 36,022,752 |
| FY 2025 actual expenses | INR 36,670,547 |
| Unfavorable variance | INR 647,795 |
| Variance percentage | 1.80% |
| Department with largest unfavorable variance | Technology (INR 185,155) |
| Department vs. monthly reconciliation difference | INR 0 |

Technology and Sales contribute INR 349,242 combined, approximately 53.9% of the total unfavorable variance. Prioritize reviewing their cost-head and monthly breakdowns before recommending corrective actions; the synthetic dataset cannot establish real business causes.

## Workbook design

- **Actuals:** original simulated expense inputs, IDs, months, departments, cost heads and budget/actual amounts.
- **Monthly:** SUMIFS-based monthly aggregation, variance in INR, variance percentage, totals, and conditional formatting.
- **Dashboard:** FY budget, expense, overspend and variance KPIs; departmental variance table; budget versus actual monthly line chart; reconciliation.

Positive actual-minus-budget variance is unfavorable overspend; negative variance is underspend.

### Core Excel formulas

| Measure | Formula example |
|---|---|
| Monthly budget | `=SUMIFS(Actuals!$F$7:$F$294,Actuals!$C$7:$C$294,B6)` |
| Monthly actual | `=SUMIFS(Actuals!$G$7:$G$294,Actuals!$C$7:$C$294,B6)` |
| Absolute variance | `=D6-C6` |
| Variance percentage | `=IFERROR(E6/C6,"n.a.")` |
| Reconciliation | `=SUM(D12:D17)-C7` |

## Files and reproduction

- [expense_data.csv](expense_data.csv): 288 synthetic expense records, ready for Excel import.
- [restore_workbook.py](restore_workbook.py): reconstructs the original Excel file byte-for-byte from an embedded, integrity-checked payload. Python 3 standard library only; no dependencies.

Download this repository (Code > Download ZIP), extract it, then run:

```bash
python restore_workbook.py
```

Open the resulting `Financial_MIS.xlsx` in Microsoft Excel. Select **Dashboard** for the executive view. The source workbook has editable inputs and live spreadsheet formulas. Modify an actual expense on a copy, check the change flows into monthly/department totals, and confirm the reconciliation remains zero.

## Skills demonstrated

Excel SUMIFS, SUM, IFERROR, formula-linked KPI reporting, conditional formatting, charting, financial variance analysis, data reconciliation and executive MIS communication.

The financial dataset is fictional and intended for learning. No third-party workbook was copied.
