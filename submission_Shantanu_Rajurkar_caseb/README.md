# Eaton Case B submission

This submission contains a repeatable Python pipeline, its clean output tables, a SQLite database, and a completed Results workbook with the required case sections and separate KPI tabs.

## Run it

From the repository root, install dependencies once and run the pipeline:

```powershell
python -m pip install -r submission_Shantanu_Rajurkar_caseb/requirements.txt
python submission_Shantanu_Rajurkar_caseb/code/run_pipeline.py
```

The pipeline rereads `input_data/` each time, rebuilds the `output/` directory, and fills the existing `Results_template.xlsx` cells with the calculated values. The workbook's tabs, cell formatting, dimensions and layout are preserved.

## Outputs

- `Results.xlsx`: recommendation, data-quality log, ETL counts, DSO, aging and AI declaration.
- `code/fill_template.py`: writes calculated values into the supplied template without changing its formatting or layout.
- `output/caseb_clean.db`: clean invoice, cash, company, customer, FX, data-quality, DSO and aging tables.
- `output/clean_tables/`: CSV exports of the clean source tables and rejected records.
- `output/dso_by_month.csv` and `output/ar_aging_by_country.csv`: KPI extracts.
- `output/customer_exposure.csv`: customer-level open AR, overdue balance and credit-limit review.
- `output/caseb_metrics.json`: run summary used to populate the workbook.

## Rules and assumptions

- Exact duplicate invoice and cash rows are deduplicated, logged, and retained in the source files. Rows with invalid required values or unavailable FX are written to `rejects.csv` and are not included in KPIs.
- Slash dates are interpreted as day/month/year; ISO dates are parsed as written. The source due date is retained for aging. Due dates that disagree with customer terms are flagged in the quality log rather than overwritten.
- The lone April 2026 INR rate is an inverse quote relative to the other INR-to-USD rates. It is inverted for calculations and disclosed. A conflicting duplicate March EUR rate is flagged; the first source row is retained pending owner confirmation. No BRL May rate is available, so affected source rows are rejected instead of interpolated.
- Applied receipts are allocated only when the invoice reference resolves uniquely and customer and currency agree. Unapplied cash is excluded from Open AR and shown separately. Cash linked to rejected invoices or invalid references is retained and flagged, not allocated.
- Zero or negative customer credit limits are flagged and excluded from utilization and over-limit comparisons.
- Eight customer master rows have missing payment terms. Aging still uses the supplied invoice due dates; those dates cannot be independently checked against terms.
- Credit notes remain signed negative amounts and reduce Open AR/aging. Aging is by customer country and uses the supplied due date as of 30-Jun-2026.
- DSO = month-end Open AR / sales in the current month and prior two months Ã— calendar days in those three months. January's window includes November and December 2025.

## Recommendation

Proceed with a changed plan: do not place every India or UK customer on hold. The corrected DSO series is 67.55 days in February and 76.53 in June, an 8.98-day increase, with a May dip. India has $661,177 past due (25%); the UK has $1,163,295 (45%). The customer screen flags 8 accounts above positive stated limits, while 3 master limits are nonpositive and need validation. Continue normal collections and assess targeted holds customer by customer after reconciling application exceptions and validating the FX assumptions.

The workbook is filled with the candidate name. Review the AI Declaration and be ready to explain the date, FX and cash-application assumptions in an interview.
