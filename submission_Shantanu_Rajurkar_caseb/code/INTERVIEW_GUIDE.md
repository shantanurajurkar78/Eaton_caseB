# Case B interview prep

## 60-second recommendation

Proceed with a changed plan: do not put every India or UK customer on hold. DSO rises from 67.55 days in February to 76.53 in June (+8.98 days), but the series dips in May, so it is not a continuous blowout. At 30-Jun, India has $661,177 past due (24.97% of its $2.65m open AR) and the UK has $1,163,295 past due (44.82% of its $2.60m open AR). The customer-level screen flags 8 accounts above valid credit limits. Resolve 75 cash-application exceptions and 3 invalid credit limits, keep normal collection work moving, then decide on holds for verified customer exposures.

## How the pipeline works

1. Reads the five raw CSV files without editing them.
2. Removes exact duplicate invoice/receipt rows and records the counts.
3. Parses amounts with `Decimal`, normalizes dates, validates required IDs and joins FX using invoice month.
4. Keeps rejected records in `output/clean_tables/rejects.csv`; flags questionable applications and FX/credit-limit issues in `output/data_quality.csv`.
5. Converts invoice values and valid applied cash to USD using the invoice-month rate. Unapplied cash uses the receipt-month rate and stays outside Open AR.
6. Calculates month-end Open AR, three-month DSO, country aging and customer exposure, then writes CSV, SQLite and Excel outputs.

## Calculation to explain

June DSO:

```text
Open AR at 30-Jun / (April sales + May sales + June sales) × 91 days
= $25.617m / $30.460m × 91
= 76.53 days
```

The same rule applies to February using December 2025, January 2026 and February 2026 (90 calendar days). Credit notes stay negative and reduce receivables. A cash receipt reduces an invoice only when its reference resolves and customer/currency agree.

## Data issues to know

- 20 invoice rows and 12 receipt rows were exact duplicates; one copy of each repeated record is retained in the pipeline output.
- One April INR FX value (73.828) is the inverse quote compared with the surrounding INR-to-USD rates; the pipeline inverts it and leaves the source file unchanged.
- March EUR has two rates under the same month/currency key. The first is used pending confirmation; the second is logged as a duplicate. Be ready to explain that this is an assumption and should be resolved with the FX owner.
- No BRL May 2026 FX rate exists, so 24 invoice rows and one receipt cannot be converted and are rejected/flagged rather than interpolated.
- There are 40 invoice rows with invalid/missing dates and 6 with unknown customer IDs; invoice validation rejects them. Another 43 receipt applications point to invoices rejected for validation.
- Six receipt references do not exist in the raw invoice file; 26 applications have customer or currency mismatches. These 75 exceptions are not allocated to invoices.
- Three customer credit limits are zero or negative. They are shown for review but excluded from over-limit comparisons.
- Eight customer master rows have missing terms. Aging uses the provided due dates, but those dates cannot be checked against the terms for those customers.

## Likely questions

**Why no blanket India/UK hold if DSO rose?** DSO alone does not identify which customers create the risk. Country totals show overdue balances, while customer-level credit limits and payment exceptions still need review. A targeted hold is more defensible than stopping credit sales for every customer in two countries.

**Why exclude unapplied cash?** The case explicitly says not to subtract it from Open AR. It is separately reported so it can be matched later without silently reducing receivables.

**Why reject rather than estimate missing FX?** An invented rate could change DSO, aging and credit decisions. The reproducible output makes the missing coverage visible and allows the FX owner to provide an approved rate.

**What would you improve next?** Confirm the duplicate EUR rate and inverse INR quote with Treasury; resolve receipt exceptions with entity finance; validate the three nonpositive credit limits; then rerun the same pipeline and compare the refreshed customer review before any hold letters go out.

## Before you submit

- Review the completed candidate name and AI Declaration in `Results.xlsx`; be ready to explain the date, FX and cash-application assumptions.
- Run the command in `README.md` from the repository root and confirm the workbook and output counts refresh.
- Review every flagged assumption and make sure you can explain the Python functions and decision rules in your own words.
