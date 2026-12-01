"""Populate the supplied workbook template without changing its layout or styles."""
import json
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parents[1]
OUTPUT = BASE / "output"
TEMPLATE = BASE / "Results_template.xlsx"
DESTINATION = BASE / "Results.xlsx"


def clear_example(ws, row, first_col=2, last_col=6):
    """Clear example text while keeping all template formatting intact."""
    for col in range(first_col, last_col + 1):
        ws.cell(row, col).value = None


def fill_results():
    metrics = json.loads((OUTPUT / "caseb_metrics.json").read_text(encoding="utf-8"))
    counts = json.loads((OUTPUT / "pipeline_counts.json").read_text(encoding="utf-8"))
    quality = metrics["quality_findings"]
    wb = load_workbook(TEMPLATE)
    ws = wb["Submission"]

    # Cover and recommendation section.
    ws["D5"] = "Shantanu Rajurkar"
    ws["D6"] = date.today().isoformat()
    ws["D7"] = "B"
    ws["D10"] = "PROCEED WITH A CHANGED PLAN"
    feb = metrics["dso"][1]["dso_days"]
    jun = metrics["dso"][-1]["dso_days"]
    change = jun - feb
    over_limit = sum(1 for row in metrics["customer_exposure"] if row["over_credit_limit"] is True)
    invalid_limits = sum(1 for row in metrics["customer_exposure"] if row["over_credit_limit"] is None)
    india = metrics["india"]
    uk = metrics["uk_gb"]
    india_past = sum(india[b] for b in ("1-30", "31-60", "61-90", "90+"))
    uk_past = sum(uk[b] for b in ("1-30", "31-60", "61-90", "90+"))
    exception_count = 0
    for item in quality:
        if "Applied receipt references absent" in item["issue"] or "Applied receipts refer to invoices rejected" in item["issue"] or "Applied receipts have customer or currency mismatch" in item["issue"]:
            exception_count += int(item["rows_or_amount"])

    ws["D11"] = (
        f"No blanket country-wide hold. DSO is {feb:.2f} days in February and {jun:.2f} in June, "
        f"up {change:.2f} days, with a dip in May. The customer-level screen flags {over_limit} accounts "
        f"above valid credit limits; India and UK overdue balances need account-level review."
    )
    ws["D12"] = (
        f"Reconcile {exception_count} cash-application exceptions and confirm {invalid_limits} nonpositive credit limits. "
        "Continue routine collections. Consider targeted holds only after confirming each invoice balance, payment status, disputes and credit limit with the account owner."
    )

    clear_example(ws, 16)
    numbers = [
        (1, feb, "February DSO (days)", "Feb Open AR / Dec-Feb sales x days", "DSO by Month"),
        (2, jun, "June DSO (days)", "Jun Open AR / Apr-Jun sales x days", "DSO by Month"),
        (3, india_past, "India past due (USD)", "Sum of India overdue buckets", "AR Aging by Country"),
        (4, uk_past, "UK past due (USD)", "Sum of UK overdue buckets", "AR Aging by Country"),
        (5, exception_count, "Cash application exceptions (#)", "6 absent + 43 rejected refs + 26 mismatches", "Data Quality Findings"),
    ]
    for row, values in enumerate(numbers, 17):
        for col, value in enumerate(values, 2):
            ws.cell(row, col).value = value

    clear_example(ws, 25)
    actions = [
        (1, "Reconcile 75 cash-application exceptions", "AR Operations / finance", "Before any hold", "Six refs are missing; resolve all 75."),
        (2, "Confirm INR and March EUR FX rates", "Treasury / Data Engineering", "Before aging sign-off", "Keep FX assumptions approved."),
        (3, f"Confirm {invalid_limits} nonpositive credit limits", "Credit master data owner", "Before targeted holds", "Do not use invalid limits as thresholds."),
        (4, "Review overdue balances by customer", "Credit & Collections", "Next business day", "Check payment history, disputes and limit."),
        (5, "Continue normal collection outreach", "Collections", "Immediate", "Avoid delaying recovery work."),
    ]
    for row, values in enumerate(actions, 26):
        for col, value in enumerate(values, 2):
            ws.cell(row, col).value = value

    # The template has twelve data rows. Combine related FX exceptions into one row so its layout stays unchanged.
    clear_example(ws, 36)
    dqs = [
        ("ar_invoices: Exact duplicate source rows", 20, "Fix: retain one copy", "Exact repeated invoices would double-count AR and sales."),
        ("cash_receipts: Exact duplicate source rows", 12, "Fix: retain one copy", "Exact repeated receipts would double-count cash."),
        ("ar_invoices: Slash-formatted dates", 554, "Fix: parse day/month/year to ISO", "ISO dates remain unchanged; slash dates are read day-first."),
        ("ar_invoices: Invalid or missing invoice/due dates", 40, "Reject", "A missing date cannot be assigned to a month or aging bucket."),
        ("fx_rates: Inverse INR quote, duplicate EUR month key, and missing BRL May rate", "1 INR inverted; 1 EUR duplicate; 24 invoices + 1 receipt lack BRL May", "Fix / flag / reject", "April INR is inverted; first March EUR row retained pending review; rows without BRL May FX are excluded."),
        ("ar_invoices: Customer IDs not found in customer_master", 6, "Reject", "A valid customer country and credit relationship are required."),
        ("customer_master: Missing payment terms", 8, "Flag; use source due date", "Terms cannot be checked, but provided due dates are used for aging."),
        ("customer_master: Zero or negative credit limits", 3, "Flag; exclude from limit test", "Do not interpret a nonpositive limit as a valid exposure threshold."),
        ("cash_receipts: Blank applied_invoice_no (unapplied cash)", 24, "Keep; report separately", "Unapplied cash is excluded from Open AR per the case instructions."),
        ("cash_receipts: Applied invoice reference absent from source", 6, "Flag; do not allocate", "No matching invoice exists in the raw invoice file."),
        ("cash_receipts: Applied invoice rejected during validation", 43, "Flag; do not allocate", "The receipt cannot safely reduce an invoice that failed validation."),
        ("cash_receipts: Customer or currency mismatch on applied invoice", 26, "Flag; do not allocate", "Do not reduce a potentially unrelated invoice."),
    ]
    for row, values in enumerate(dqs, 37):
        for col, value in enumerate((row - 36, *values), 2):
            ws.cell(row, col).value = value

    clear_example(ws, 53)
    etl = [
        ("ar_invoices", "One invoice or credit note", f"{counts['ar_invoices_in']:,} -> {counts['ar_invoices_loaded']:,} loaded / {counts['ar_invoices_rejected']:,} rejected / 20 exact duplicates", "Loaded + rejected + duplicates reconcile to source."),
        ("cash_receipts", "One receipt", f"{counts['cash_receipts_in']:,} -> {counts['cash_receipts_loaded']:,} loaded / {counts['cash_receipts_rejected']:,} rejected / 12 exact duplicates", "Loaded + rejected + duplicates reconcile to source."),
        ("customer_master", "One customer", f"{counts['customer_master_in']:,} -> {counts['customer_master_loaded']:,} loaded / 0 rejected", "All rows loaded; payment terms and limits are flagged separately."),
        ("company_codes", "One legal entity", f"{counts['company_codes_in']:,} -> {counts['company_codes_loaded']:,} loaded / 0 rejected", "All entity codes loaded."),
        ("fx_rates", "One currency/month rate", f"{counts['fx_rates_in']:,} -> {counts['fx_rates_loaded']:,} unique rates / 1 duplicate key", "Duplicate March EUR rate flagged; unique keys loaded."),
    ]
    for row, values in enumerate(etl, 54):
        for col, value in enumerate((row - 53, *values), 2):
            ws.cell(row, col).value = value

    ws["D61"] = "python submission_Shantanu_Rajurkar_caseb/code/run_pipeline.py"
    ws["D62"] = "Reads raw CSVs, validates and loads clean tables, records rejects and exceptions, calculates KPIs, then fills this workbook template."

    # Each requested chart/table has its own existing tab. Populate values only.
    ws["C65"] = "DSO and AR aging outputs are in their own tabs; each tab states its purpose in B2."
    clear_example(ws, 67)
    kpis = [
        (1, "DSO by Month", "Monthly rolling three-month DSO, January to June 2026", f"{feb:.2f} days in February; {jun:.2f} days in June", "Month-end Open AR / trailing-three-month sales x days"),
        (2, "AR Aging by Country", "USD Open AR by customer country at 30-Jun-2026", "India and UK have overdue balances; see country table", "Overdue bucket total / total unpaid amount"),
    ]
    for row, values in enumerate(kpis, 68):
        for col, value in enumerate(values, 2):
            ws.cell(row, col).value = value
    ws["D76"] = "Python 3; pandas; openpyxl; SQLite"
    ws["D77"] = "code/run_pipeline.py; code/fill_template.py; output/clean_tables/ and output/caseb_clean.db"

    # DSO detail tab (no layout, style, width or print settings changed).
    dso_ws = wb["DSO by Month"]
    dso_ws["B2"] = "Monthly DSO: month-end Open AR / sales in the current and prior two months x calendar days."
    dso_ws["B3"] = "DSO by Month"
    dso_headers = ["Month", "Open AR (USD)", "Trailing 3-month sales (USD)", "Days in 3 months", "DSO (days)"]
    for col, value in enumerate(dso_headers, 2):
        dso_ws.cell(5, col).value = value
    for row, item in enumerate(metrics["dso"], 6):
        values = [item["month"], item["open_ar_usd"], item["trailing_3m_sales_usd"], item["days_in_3m"], item["dso_days"]]
        for col, value in enumerate(values, 2):
            dso_ws.cell(row, col).value = value
    dso_ws["B14"] = "Unapplied cash (USD), excluded from Open AR"
    dso_ws["C14"] = metrics["unapplied_cash_usd"]

    # Country aging table.
    aging_ws = wb["AR Aging by Country"]
    aging_ws["B2"] = "USD unpaid AR by customer country and due-date bucket as of 30-Jun-2026."
    aging_ws["B3"] = "AR Aging by Country"
    aging_headers = ["Country", "Current (USD)", "1-30 (USD)", "31-60 (USD)", "61-90 (USD)", "90+ (USD)", "Total open AR (USD)", "Past due (%)"]
    for col, value in enumerate(aging_headers, 2):
        aging_ws.cell(5, col).value = value
    buckets = ("Current", "1-30", "31-60", "61-90", "90+")
    for row, item in enumerate(metrics["aging"], 6):
        values = [item["country"], *[item[b] for b in buckets], item["total_usd"], item["past_due_pct"] / 100]
        for col, value in enumerate(values, 2):
            aging_ws.cell(row, col).value = value
    total_row = 6 + len(metrics["aging"])
    total_buckets = [sum(item[b] for item in metrics["aging"]) for b in buckets]
    total_open = sum(item["total_usd"] for item in metrics["aging"])
    total_past = sum(sum(item[b] for b in buckets[1:]) for item in metrics["aging"])
    for col, value in enumerate(["All countries", *total_buckets, total_open, total_past / total_open if total_open else 0], 2):
        aging_ws.cell(total_row, col).value = value

    ai_ws = wb["AI Declaration"]
    declaration = {
        "D3": "ChatGPT (OpenAI)",
        "D4": "Interpreting the case, designing cleaning rules, drafting/reviewing pipeline code, and preparing the recommendation.",
        "D5": "1) so i have  given a case study by eaton company in the form of github link [https://github.com/aniketr201/caseb-credit-hold-decision] 2) so i have to make this project and i have only 4 hour remaing help with the project",
        "D6": "Re-ran the pipeline from raw CSVs; reconciled source rows to loaded, rejected and duplicate counts; checked FX joins, DSO windows, aging buckets and customer balances.",
        "D7": "Saved setup time and helped organize a reproducible, reviewable workflow.",
        "D8": "The case definitions and provided template made the calculation steps clear.",
        "D9": "The first DSO window missed the current month, and the inverse INR rate initially inflated totals. Both were corrected; the conflicting March EUR rate remains flagged for owner confirmation.",
        "D10": "I checked the formula and corrected the first DSO interpretation: each window includes the current month and prior two months. Unapplied cash was excluded from Open AR, and invalid payment links were flagged rather than guessed.",
        "D11": "Yes",
    }
    for cell, value in declaration.items():
        ai_ws[cell] = value

    # Deliberately do not alter fonts, fills, borders, dimensions, merged cells, charts or sheet order.
    wb.save(DESTINATION)
    return DESTINATION


if __name__ == "__main__":
    print(fill_results())
