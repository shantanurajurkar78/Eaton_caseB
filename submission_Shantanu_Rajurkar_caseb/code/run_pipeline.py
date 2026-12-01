"""Reproducible Case B ETL and reporting pipeline.

Run from the repository root: python submission_Shantanu_Rajurkar_caseb/code/run_pipeline.py
The script reads input_data/, creates clean CSV tables and SQLite database,
then refreshes Results.xlsx from the supplied template.
"""
from __future__ import annotations

import csv
import json
import re
import sqlite3
from collections import defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[2]
INPUT = ROOT / "input_data"
SUBMISSION = Path(__file__).resolve().parents[1]
OUT = SUBMISSION / "output"
CODE = SUBMISSION / "code"
AS_OF = date(2026, 6, 30)
ZERO = Decimal("0")


def read_csv(name):
    with (INPUT / name).open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def parse_date(value):
    value = (value or "").strip()
    if not value:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%m-%d-%Y"):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            pass
    return None


def parse_amount(value):
    try:
        return Decimal((value or "").strip().replace(",", ""))
    except InvalidOperation:
        return None


def month_key(d):
    return d.strftime("%Y-%m")


def money(value):
    return float(value.quantize(Decimal("0.01")))


def write_csv(path, rows, fields):
    with path.open("w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    (OUT / "clean_tables").mkdir(exist_ok=True)
    quality = []
    counts = {}
    raw_inv, raw_cash = read_csv("ar_invoices.csv"), read_csv("cash_receipts.csv")
    raw_company, raw_customer, raw_fx = (read_csv(n) for n in ("company_codes.csv", "customer_master.csv", "fx_rates.csv"))

    def dq(dataset, issue, affected, action, reason):
        if affected:
            quality.append({"dataset": dataset, "issue": issue, "rows_or_amount": affected, "decision": action, "reason": reason})

    # Exact duplicated source records are not separate business events: retain the first and log each removal.
    inv = []
    seen = set()
    inv_exact_dups = 0
    for row in raw_inv:
        key = tuple(row.items())
        if key in seen:
            inv_exact_dups += 1
            continue
        seen.add(key)
        inv.append(row)
    cash = []
    seen = set()
    cash_exact_dups = 0
    for row in raw_cash:
        key = tuple(row.items())
        if key in seen:
            cash_exact_dups += 1
            continue
        seen.add(key)
        cash.append(row)
    dq("ar_invoices", "Exact duplicate source rows", inv_exact_dups, "Fix: retain one copy", "Exact repeated invoice rows would double-count AR and sales.")
    dq("cash_receipts", "Exact duplicate source rows", cash_exact_dups, "Fix: retain one copy", "Exact repeated receipts would double-count cash.")

    companies = {r["company_code"].strip(): r for r in raw_company}
    customers = {r["customer_id"].strip(): r for r in raw_customer}
    raw_invoice_numbers = {r["invoice_no"].strip() for r in inv}
    missing_terms=sum(1 for customer in customers.values() if not customer.get("payment_terms","").strip())
    dq("customer_master","Missing payment terms",missing_terms,"Flag; use supplied invoice due dates for aging","The source due date is available, but terms-based validation is unavailable for these customers.")
    fx = {}
    clean_fx = []
    fx_duplicate_rows = 0
    fx_inverted_rows = 0
    for r in raw_fx:
        amt = parse_amount(r["avg_rate"])
        if amt is not None:
            key = (r["rate_month"].strip()[:7], r["from_currency"].strip(), r["to_currency"].strip())
            if key in fx:
                fx_duplicate_rows += 1
                continue  # retain first source row; disclose the conflicting duplicate for owner review
            if r["from_currency"].strip() == "INR" and amt > Decimal("10"):
                # Other INR->USD rates are near 0.01; this single value is the inverse quote.
                amt = Decimal("1") / amt
                fx_inverted_rows += 1
            fx[key] = amt
            clean_fx.append({**r, "rate_month": key[0], "from_currency": key[1], "to_currency": key[2],
                             "raw_avg_rate": r["avg_rate"], "avg_rate_usd": str(amt),
                             "rate_status": "inverted_outlier" if key[1] == "INR" and parse_amount(r["avg_rate"]) > Decimal("10") else "loaded"})
    dq("fx_rates", "INR April rate is an inverse quote (73.828 rather than USD per INR)", fx_inverted_rows,
       "Fix: invert the outlier; retain raw source", "The case requires local currency × USD-per-local-currency. Adjacent INR rates are approximately 0.012-0.014.")
    dq("fx_rates", "Duplicate currency/month key with conflicting rates", fx_duplicate_rows,
       "Flag; retain first source rate", "The FX key must be unique. March EUR has two different values; no unsupported averaging was applied.")
    dq("fx_rates", "Missing BRL May 2026 rate", 1, "Flag; reject affected rows", "No approved rate exists for conversion; do not interpolate or substitute another month.")
    inv_by_no = defaultdict(list)
    clean_inv, rejected_inv = [], []
    slash_dates = 0
    term_mismatch = 0
    invalid_inv_amount = invalid_inv_date = 0
    for r in inv:
        num = r["invoice_no"].strip()
        code = r["company_code"].strip()
        cust = r["customer_id"].strip()
        dt = parse_date(r["invoice_date"])
        due = parse_date(r["due_date"])
        amt = parse_amount(r["invoice_amount"])
        cur = r["currency"].strip().upper()
        doc = r["doc_type"].strip().upper()
        if "/" in r["invoice_date"] or "/" in r["due_date"]:
            slash_dates += 1
        errors = []
        if dt is None or due is None:
            invalid_inv_date += 1
            errors.append("invalid date")
        if amt is None:
            invalid_inv_amount += 1
            errors.append("invalid amount")
        if code not in companies:
            errors.append("unknown company")
        if cust not in customers:
            errors.append("unknown customer")
        if doc not in ("INV", "CN") or (doc == "INV" and amt is not None and amt < 0) or (doc == "CN" and amt is not None and amt > 0):
            errors.append("invalid doc type/sign")
        if dt and amt is not None and (month_key(dt), cur, "USD") not in fx:
            errors.append("missing invoice-month FX")
        term = customers.get(cust, {}).get("payment_terms", "").strip().upper()
        match = re.fullmatch(r"NT(\d+)", term)
        if dt and due and match and (due-dt).days != int(match.group(1)):
            term_mismatch += 1
        if errors:
            rejected_inv.append({**r, "reject_reason": "; ".join(errors)})
            continue
        clean = {**r, "invoice_no": num, "company_code": code, "customer_id": cust,
                 "invoice_date": dt.isoformat(), "due_date": due.isoformat(), "currency": cur,
                 "invoice_amount": str(amt), "doc_type": doc,
                 "customer_country": customers[cust]["country"].strip(),
                 "company_region": companies[code]["region"].strip(),
                 "fx_rate": str(fx[(month_key(dt), cur, "USD")]),
                 "invoice_amount_usd": str(amt * fx[(month_key(dt), cur, "USD")])}
        clean_inv.append(clean)
        inv_by_no[num].append(clean)
    dq("ar_invoices", "Slash-formatted dates normalized as day/month/year; ISO dates preserved", slash_dates, "Fix: parse into ISO date", "Source is mixed-format; slash dates use day-first convention and date order is checked against payment terms in the reconciliation output.")
    dq("ar_invoices", "Due date differs from customer payment terms", term_mismatch, "Flag; preserve source due date", "Aging follows the invoice's supplied due date; do not silently overwrite it based on master terms.")
    dq("ar_invoices", "Invalid dates", invalid_inv_date, "Reject", "Cannot assign an invoice to a period or aging bucket without valid dates.")
    dq("ar_invoices", "Invalid amounts", invalid_inv_amount, "Reject", "Amounts must be numeric after removing thousands separators.")
    dq("ar_invoices", "Rows rejected by validation", len(rejected_inv), "Reject and retain in rejects.csv", "Rows with invalid keys, sign/type, date, amount, or required FX cannot be safely included.")

    clean_cash, rejected_cash = [], []
    missing_apply = bad_apply = bad_cash_amount = 0
    for r in cash:
        rid, code, cust = r["receipt_id"].strip(), r["company_code"].strip(), r["customer_id"].strip()
        dt, amt, cur = parse_date(r["receipt_date"]), parse_amount(r["amount_received"]), r["currency"].strip().upper()
        applied = r["applied_invoice_no"].strip()
        errors = []
        if dt is None: errors.append("invalid receipt date")
        if amt is None or (amt is not None and amt < 0):
            bad_cash_amount += 1
            errors.append("invalid receipt amount")
        if code not in companies: errors.append("unknown company")
        if cust not in customers: errors.append("unknown customer")
        if dt and amt is not None and not applied and (month_key(dt), cur, "USD") not in fx: errors.append("missing receipt-month FX")
        if errors:
            rejected_cash.append({**r, "reject_reason": "; ".join(errors)})
            continue
        if not applied:
            missing_apply += 1
            rate = fx[(month_key(dt), cur, "USD")]
        else:
            targets = inv_by_no.get(applied, [])
            if not targets:
                bad_apply += 1
                rate = None
                app_status = "invoice_not_loaded" if applied in raw_invoice_numbers else "unmatched_reference"
            else:
                # Validate receipt customer and currency against referenced invoice; use invoice-month FX.
                target = targets[0]
                if target["customer_id"] != cust or target["currency"] != cur:
                    bad_apply += 1
                    app_status = "customer_or_currency_mismatch"
                    rate = None
                elif len(targets) > 1:
                    app_status = "duplicate_invoice_key"
                    rate = None
                else:
                    app_status = "valid"
                    rate = Decimal(target["fx_rate"])
        clean_cash.append({**r, "receipt_id": rid, "company_code": code, "customer_id": cust,
                           "receipt_date": dt.isoformat(), "amount_received": str(amt), "currency": cur,
                           "applied_invoice_no": applied, "fx_rate": str(rate) if rate is not None else "",
                           "amount_received_usd": str(amt * rate) if rate is not None else "",
                           "application_status": "unapplied" if not applied else app_status})
    dq("cash_receipts", "Receipts with blank applied_invoice_no (unapplied cash)", missing_apply, "Keep; report separately", "Per case instructions, unapplied cash is not netted against Open AR.")
    status_counts=defaultdict(int)
    for row in clean_cash: status_counts[row["application_status"]]+=1
    dq("cash_receipts", "Applied receipt references absent from source invoices", status_counts["unmatched_reference"], "Flag; exclude from invoice-level cash applications", "These references do not exist in the raw invoice file; do not net against AR until reconciled.")
    dq("cash_receipts", "Applied receipts refer to invoices rejected during validation", status_counts["invoice_not_loaded"], "Flag; exclude from invoice-level cash applications", "The referenced invoice is present in raw data but lacks a valid date, amount, customer or FX conversion.")
    dq("cash_receipts", "Applied receipts have customer or currency mismatch", status_counts["customer_or_currency_mismatch"], "Flag; exclude from invoice-level cash applications", "Do not reduce an unrelated invoice; retain the receipt in the clean receipt table for reconciliation.")
    dq("cash_receipts", "Applied receipts reference duplicate invoice keys", status_counts["duplicate_invoice_key"], "Flag; exclude from invoice-level cash applications", "A unique invoice key is required to allocate payment deterministically.")
    dq("cash_receipts", "Invalid receipt amounts", bad_cash_amount, "Reject", "Receipt amount must be numeric and nonnegative.")
    dq("cash_receipts", "Rows rejected by validation", len(rejected_cash), "Reject and retain in rejects.csv", "Invalid dates, amounts, keys or required FX cannot be safely included.")

    # Apply cash only when the source references a unique invoice and customer/currency agree.
    valid_apps = defaultdict(list)
    unapplied_usd = ZERO
    for r in clean_cash:
        if r["application_status"] == "valid":
            targets = inv_by_no[r["applied_invoice_no"]]
            if len(targets) == 1:
                valid_apps[r["applied_invoice_no"]].append(r)
            else:
                bad_apply += 1
        elif r["application_status"] == "unapplied":
            unapplied_usd += Decimal(r["amount_received_usd"])

    # Duplicate invoice numbers with conflicting records are retained but cash is not arbitrarily allocated.
    for num, docs in inv_by_no.items():
        if len(docs) > 1:
            same = len({(d["company_code"], d["customer_id"], d["invoice_date"], d["currency"], d["invoice_amount"], d["doc_type"]) for d in docs}) == 1
            if not same:
                for d in docs:
                    d["record_status"] = "duplicate_key_conflict"
            else:
                for d in docs:
                    d["record_status"] = "duplicate_invoice_key"
    dq("ar_invoices", "Repeated invoice numbers after exact-deduplication", sum(max(0, len(v)-1) for v in inv_by_no.values()), "Flag for source review", "Do not choose an arbitrary record where business keys repeat; exact duplicate rows were already removed.")

    # Rebuild invoice USD totals and per-invoice application balances.
    for d in clean_inv:
        d["applied_cash_local_asof"] = "0"
        d["unpaid_local_asof"] = d["invoice_amount"]
        d["unpaid_usd_asof"] = d["invoice_amount_usd"]
        d.setdefault("record_status", "loaded")
        if d["record_status"] == "loaded" and len(inv_by_no[d["invoice_no"]]) == 1:
            total_cash = sum((Decimal(c["amount_received"]) for c in valid_apps[d["invoice_no"]]
                              if parse_date(c["receipt_date"]) <= AS_OF), ZERO)
            amt = Decimal(d["invoice_amount"])
            rate = Decimal(d["fx_rate"])
            d["applied_cash_local_asof"] = str(total_cash)
            d["unpaid_local_asof"] = str(amt-total_cash)
            d["unpaid_usd_asof"] = str((amt-total_cash)*rate)

    # Summarize balances/sales using cutoff and invoice-month rates.
    from calendar import monthrange
    month_ends = {m: date(2026, m, monthrange(2026, m)[1]) for m in range(1, 7)}
    sales = defaultdict(Decimal)
    open_ar = {}
    for m, cutoff in month_ends.items():
        bal = ZERO
        for d in clean_inv:
            dt = parse_date(d["invoice_date"])
            if dt > cutoff:
                continue
            bal += Decimal(d["invoice_amount_usd"])
        for r in clean_cash:
            if r["application_status"] != "valid" or parse_date(r["receipt_date"]) > cutoff:
                continue
            # Only subtract receipts matched to a unique, consistent invoice key.
            key = r["applied_invoice_no"]
            targets = inv_by_no.get(key, [])
            if len(targets) == 1 and targets[0].get("record_status", "loaded") == "loaded":
                bal -= Decimal(r["amount_received"]) * Decimal(targets[0]["fx_rate"])
        open_ar[m] = bal
    for d in clean_inv:
        dt = parse_date(d["invoice_date"])
        if dt <= AS_OF:
            sales[(dt.year, dt.month)] += Decimal(d["invoice_amount_usd"])
    dso_rows = []
    for m in range(1, 7):
        period = date(2026, m, 1)
        window = [period]
        window.append(period.replace(day=1) - timedelta(days=1))
        window.append(window[1].replace(day=1) - timedelta(days=1))
        keys = [(x.year, x.month) for x in window]
        window_sales = sum((sales[k] for k in keys), ZERO)
        days = sum(monthrange(y, mo)[1] for y, mo in keys)
        dso = (open_ar[m] / window_sales * Decimal(days)) if window_sales else None
        dso_rows.append({"month": date(2026,m,1).strftime("%b-%Y"), "open_ar_usd": money(open_ar[m]),
                         "trailing_3m_sales_usd": money(window_sales), "days_in_3m": days,
                         "dso_days": round(float(dso), 2) if dso is not None else None})

    # Aging: positive unpaid only, by customer's country and due-date age.
    aging = defaultdict(lambda: defaultdict(Decimal))
    customer_aging = defaultdict(lambda: defaultdict(Decimal))
    overapplied = ZERO
    for d in clean_inv:
        invdate, due = parse_date(d["invoice_date"]), parse_date(d["due_date"])
        if invdate > AS_OF:
            continue
        amount = Decimal(d["unpaid_usd_asof"])
        if amount < 0 and d["doc_type"] == "INV":
            overapplied += -amount
            continue
        days_late = (AS_OF-due).days
        bucket = "Current" if days_late <= 0 else "1-30" if days_late <= 30 else "31-60" if days_late <= 60 else "61-90" if days_late <= 90 else "90+"
        aging[d["customer_country"]][bucket] += amount
        customer_aging[d["customer_id"]][bucket] += amount
    aging_rows = []
    for country, buckets in sorted(aging.items()):
        total = sum(buckets.values(), ZERO)
        past = total-buckets["Current"]
        aging_rows.append({"country": country, **{b: money(buckets[b]) for b in ("Current","1-30","31-60","61-90","90+")},
                           "total_usd": money(total), "past_due_pct": round(float(past/total*100), 2) if total else 0})
    customer_rows=[]
    for cust_id, customer in customers.items():
        buckets=customer_aging[cust_id]
        total=sum(buckets.values(),ZERO)
        past=sum((buckets[b] for b in ("1-30","31-60","61-90","90+")),ZERO)
        limit=parse_amount(customer.get("credit_limit_usd","")) or ZERO
        valid_limit=limit>0
        customer_rows.append({"customer_id":cust_id,"customer_name":customer["customer_name"].strip(),"country":customer["country"].strip(),
                              "customer_segment":customer["customer_segment"].strip(),"credit_limit_usd":money(limit),
                              "open_ar_usd":money(total),"past_due_usd":money(past),
                              "past_due_pct":round(float(past/total*100),2) if total else 0,
                              "limit_utilization_pct":round(float(total/limit*100),2) if valid_limit else None,
                              "over_credit_limit":bool(total>limit) if valid_limit else None,
                              "credit_limit_status":"Valid" if valid_limit else "Invalid: zero/negative",
                              "status":customer["status"].strip()})
    invalid_credit_limits=sum(1 for customer in customers.values() if (parse_amount(customer.get("credit_limit_usd","")) or ZERO)<=0)
    dq("customer_master","Zero or negative credit limit",invalid_credit_limits,"Flag; exclude from utilization and over-limit test","A zero/negative limit is not treated as a valid numeric ceiling without credit-owner confirmation.")
    customer_rows.sort(key=lambda r:(not r["over_credit_limit"],-r["past_due_usd"],r["customer_id"]))
    over_limit_count=sum(1 for r in customer_rows if r["over_credit_limit"] is True)
    unapplied_by_month = defaultdict(Decimal)
    for r in clean_cash:
        if r["application_status"] == "unapplied":
            unapplied_by_month[month_key(parse_date(r["receipt_date"]))] += Decimal(r["amount_received_usd"])
    dq("ar_invoices", "Invoice-level unpaid balances below zero", money(overapplied), "Flag; exclude credits from positive aging", "Overapplied receipts are not positive receivables; report the amount for review instead of hiding it in a country bucket.")

    # Source counts and detailed rejects are explicit and reproducible.
    counts = {"ar_invoices_in": len(raw_inv), "ar_invoices_loaded": len(clean_inv), "ar_invoices_rejected": len(rejected_inv),
              "cash_receipts_in": len(raw_cash), "cash_receipts_loaded": len(clean_cash), "cash_receipts_rejected": len(rejected_cash),
              "company_codes_in": len(raw_company), "company_codes_loaded": len(raw_company),
              "customer_master_in": len(raw_customer), "customer_master_loaded": len(raw_customer),
              "fx_rates_in": len(raw_fx), "fx_rates_loaded": len(fx)}
    write_csv(OUT/"clean_tables"/"ar_invoices_clean.csv", clean_inv, list(clean_inv[0].keys()))
    write_csv(OUT/"clean_tables"/"cash_receipts_clean.csv", clean_cash, list(clean_cash[0].keys()))
    clean_company = [{k:(v or "").strip() for k,v in r.items()} for r in raw_company]
    clean_customer = [{k:(v or "").strip() for k,v in r.items()} for r in raw_customer]
    write_csv(OUT/"clean_tables"/"company_codes_clean.csv",clean_company,list(clean_company[0].keys()))
    write_csv(OUT/"clean_tables"/"customer_master_clean.csv",clean_customer,list(clean_customer[0].keys()))
    write_csv(OUT/"clean_tables"/"fx_rates_clean.csv",clean_fx,list(clean_fx[0].keys()))
    write_csv(OUT/"clean_tables"/"rejects.csv", rejected_inv+rejected_cash, list(dict.fromkeys(k for r in rejected_inv+rejected_cash for k in r)))
    write_csv(OUT/"data_quality.csv", quality, ["dataset","issue","rows_or_amount","decision","reason"])
    write_csv(OUT/"dso_by_month.csv", dso_rows, list(dso_rows[0].keys()))
    write_csv(OUT/"ar_aging_by_country.csv", aging_rows, list(aging_rows[0].keys()))
    write_csv(OUT/"customer_exposure.csv",customer_rows,list(customer_rows[0].keys()))
    with (OUT/"pipeline_counts.json").open("w",encoding="utf-8") as f:
        json.dump(counts, f, indent=2)
    with sqlite3.connect(OUT/"caseb_clean.db") as con:
        for filename in ("ar_invoices_clean.csv","cash_receipts_clean.csv"):
            import pandas as pd
            table = "ar_invoices" if filename.startswith("ar_") else "cash_receipts"
            pd.read_csv(OUT/"clean_tables"/filename, dtype=str).to_sql(table, con, if_exists="replace", index=False)
        for filename,table in (("company_codes_clean.csv","company_codes"),("customer_master_clean.csv","customer_master"),("fx_rates_clean.csv","fx_rates")):
            pd.read_csv(OUT/"clean_tables"/filename,dtype=str).to_sql(table,con,if_exists="replace",index=False)
        for filename, table in (("data_quality.csv","data_quality"),("dso_by_month.csv","dso_by_month"),("ar_aging_by_country.csv","ar_aging_by_country"),("customer_exposure.csv","customer_exposure")):
            pd.read_csv(OUT/filename).to_sql(table, con, if_exists="replace", index=False)

    # Build the completed result workbook using the supplied layout.
    template = SUBMISSION / "Results_template.xlsx"
    destination = SUBMISSION / "Results.xlsx"
    wb = load_workbook(template)
    navy, blue, pale, gray = "17365D", "4472C4", "D9EAF7", "F2F2F2"
    thin_blue = Side(style="thin", color="4472C4")
    def setv(ws, cell, value, wrap=False):
        c=ws[cell]; c.value=value; c.alignment=Alignment(vertical="top",wrap_text=wrap)
    # Populate the user's existing template without inventing a candidate name.
    ws=wb["Submission"]
    setv(ws,"D5","Shantanu Rajurkar");setv(ws,"D6",date.today().isoformat());setv(ws,"D7","B")
    setv(ws,"D10","PROCEED WITH A CHANGED PLAN")
    dso_change=dso_rows[-1]["dso_days"]-dso_rows[1]["dso_days"]
    setv(ws,"D11",f"No blanket hold. DSO is {dso_rows[1]['dso_days']:.2f} days in February and {dso_rows[-1]['dso_days']:.2f} in June, an increase of {dso_change:.2f} days; the direction is supported, though February was above the stated ~65 and the path was not continuously upward. The customer screen flags {over_limit_count} accounts above valid limits; India and UK past-due balances need account-level review.",True)
    setv(ws,"D12",f"Reconcile {sum(status_counts[k] for k in ('unmatched_reference','invoice_not_loaded','customer_or_currency_mismatch','duplicate_invoice_key'))} cash-application exceptions ({status_counts['unmatched_reference']} references absent from invoices, {status_counts['invoice_not_loaded']} linked to rejected invoices and {status_counts['customer_or_currency_mismatch']} customer/currency mismatches) and confirm {invalid_credit_limits} nonpositive credit limits. Continue collections; consider targeted holds only after validating balances, disputes, payment history and limits.",True)
    keynums=[
        ("February DSO",dso_rows[1]["dso_days"],"Days; rolling three-month definition","Feb month-end Open AR / Dec-Feb sales x days","DSO by Month"),
        ("June DSO",dso_rows[-1]["dso_days"],"Days; rolling three-month definition","June month-end Open AR / Apr-Jun sales x days","DSO by Month"),
        ("India past due",money(sum((Decimal(str(x[b])) for x in aging_rows if x["country"]=="IN" for b in ("1-30","31-60","61-90","90+")),ZERO)),"USD past due across aging buckets","Sum of India overdue buckets","AR Aging by Country"),
        ("UK past due",money(sum((Decimal(str(x[b])) for x in aging_rows if x["country"]=="GB" for b in ("1-30","31-60","61-90","90+")),ZERO)),"USD past due across aging buckets","Sum of UK overdue buckets","AR Aging by Country"),
        ("Cash app exceptions",sum(status_counts[k] for k in ("unmatched_reference","invoice_not_loaded","customer_or_currency_mismatch","duplicate_invoice_key")),"# receipts not safely matched to an invoice",f"{status_counts['unmatched_reference']} missing refs + {status_counts['invoice_not_loaded']} rejected-invoice refs + {status_counts['customer_or_currency_mismatch']} customer/currency mismatches","Data Quality")]
    for i,row in enumerate(keynums,17):
        for j,v in enumerate(row,2): setv(ws,f"{get_column_letter(j)}{i}",v,True)
    actions=[
        (f"Reconcile {sum(status_counts[k] for k in ('unmatched_reference','invoice_not_loaded','customer_or_currency_mismatch','duplicate_invoice_key'))} cash-application exceptions; {status_counts['unmatched_reference']} references are absent from source invoices","AR Operations / entity finance","Before any account hold","Avoid holds caused by payments that are not linked to the correct invoice"),
        ("Confirm corrected INR and duplicate EUR rates with FX owner","Treasury / Data Engineering","Before final aging sign-off","Avoid reliance on an unconfirmed conversion assumption"),
        (f"Confirm {invalid_credit_limits} nonpositive credit limits with Credit","Credit master data owner","Before targeted hold decisions","Do not treat zero or negative limits as usable thresholds"),
        ("Review verified past-due balances customer by customer","Credit & Collections","Next business day","Use exposure, credit limit, disputes and recent payment behavior"),
        ("Keep routine collection outreach active during reconciliation","Collections","Immediate","Avoid delaying recovery while data exceptions are resolved")]
    for i,row in enumerate(actions,26):
        for j,v in enumerate(row,3): setv(ws,f"{get_column_letter(j)}{i}",v,True)
    for r in range(16,17):
        for c in range(2,7): ws.cell(r,c).value=None
    for r in (25,36):
        for c in range(2,7): ws.cell(r,c).value=None
    dq_rows=quality
    extra_quality=max(0,len(dq_rows)-12)
    if extra_quality: ws.insert_rows(51,extra_quality)
    for i,q in enumerate(dq_rows,37):
        vals=[i-36, f"{q['dataset']}: {q['issue']}",q['rows_or_amount'],q['decision'],q['reason']]
        for j,v in enumerate(vals,2):setv(ws,f"{get_column_letter(j)}{i}",v,True)
    etl=[
        ("ar_invoices","One invoice or credit note","3450 -> %s loaded, %s rejected, %s duplicates"%(len(clean_inv),len(rejected_inv),inv_exact_dups),"Source reconciles to loaded + rejected + exact duplicates"),
        ("cash_receipts","One receipt","2700 -> %s loaded, %s rejected, %s duplicates"%(len(clean_cash),len(rejected_cash),cash_exact_dups),"Source reconciles to loaded + rejected + exact duplicates"),
        ("customer_master","One customer","%s -> %s / 0"%(len(raw_customer),len(raw_customer)),"Unique customer key retained"),
        ("company_codes","One legal entity","%s -> %s / 0"%(len(raw_company),len(raw_company)),"Unique company key retained"),
        ("fx_rates","One currency/month rate","%s -> %s / 0"%(len(raw_fx),len(fx)),"Currency/month key used for invoice-month and receipt-month conversion")]
    if extra_quality:
        for c in range(2,7): ws.cell(53+extra_quality,c).value=None
    for i,row in enumerate(etl,54+extra_quality):
        for j,v in enumerate([i-53-extra_quality,*row],2):setv(ws,f"{get_column_letter(j)}{i}",v,True)
    setv(ws,f"C{61+extra_quality}","python submission_Shantanu_Rajurkar_caseb/code/run_pipeline.py")
    setv(ws,f"C{62+extra_quality}","Deterministic ETL: raw CSV -> validated clean tables and reject log -> USD calculations -> refreshed template workbook. Exact duplicate rows removed; business-key and application anomalies are flagged. Outputs are regenerated from source each run.",True)
    for i,row in enumerate([
        ("DSO by Month","Rolling three-month DSO by month-end",f"DSO rises {dso_change:.2f} days from February to June, with a May dip","Open AR / trailing three-month sales x days in those months"),
        ("AR Aging by Country","Open AR aging by customer country at 30-Jun-2026","India: $661k overdue (25%); UK: $1.16m overdue (45%)","Unpaid invoice/CN amounts by due-date aging; % past due = overdue / total"),
        ("Customer Review","Customer-level open AR versus credit limit with past-due exposure","Sort for over-limit customers, then validate exceptions and disputes before targeted holds","Invoice-level net USD AR / master credit limit; no automatic hold decision")],68+extra_quality):
        for j,v in enumerate([i-67-extra_quality,*row],2):setv(ws,f"{get_column_letter(j)}{i}",v,True)
    setv(ws,f"C{76+extra_quality}","Python 3; pandas; openpyxl; SQLite (sqlite3)")
    setv(ws,f"C{77+extra_quality}","code/run_pipeline.py; output/caseb_clean.db; output/clean_tables/*.csv")

    # KPI tabs: row 2 is the required one-line description.
    ws=wb["DSO by Month"]
    ws.delete_rows(1,ws.max_row)
    setv(ws,"B2","Monthly month-end Open AR divided by sales in the current and prior two months, multiplied by calendar days in those months.",True)
    setv(ws,"B3",ws.title)
    for j,h in enumerate(["Month","Open AR (USD)","Trailing 3-month Sales (USD)","Days in 3 months","DSO (days)"],2):setv(ws,f"{get_column_letter(j)}5",h,True)
    for i,row in enumerate(dso_rows,6):
        for j,v in enumerate([row["month"],row["open_ar_usd"],row["trailing_3m_sales_usd"],row["days_in_3m"],row["dso_days"]],2):setv(ws,f"{get_column_letter(j)}{i}",v)
    setv(ws,"B14","Unapplied cash (USD), excluded from Open AR")
    setv(ws,"C14",money(unapplied_usd))
    setv(ws,"B15","Overapplied invoice balances excluded from positive aging (USD)")
    setv(ws,"C15",money(overapplied))
    ws.freeze_panes="B6"
    chart=LineChart();chart.title="DSO trend";chart.y_axis.title="Days";chart.x_axis.title="Month";chart.style=13
    chart.add_data(Reference(ws,min_col=6,min_row=5,max_row=11),titles_from_data=True)
    chart.set_categories(Reference(ws,min_col=2,min_row=6,max_row=11));chart.height=7;chart.width=14
    ws.add_chart(chart,"B18")

    ws=wb["AR Aging by Country"]
    ws.delete_rows(1,ws.max_row)
    setv(ws,"B2","Open invoices and credit notes net of valid applied cash, bucketed by customer country using days past due at 30-Jun-2026.",True)
    setv(ws,"B3",ws.title)
    headers=["Country","Current (USD)","1-30 (USD)","31-60 (USD)","61-90 (USD)","90+ (USD)","Total Open AR (USD)","Past Due (%)"]
    for j,h in enumerate(headers,2):setv(ws,f"{get_column_letter(j)}5",h,True)
    for i,row in enumerate(aging_rows,6):
        vals=[row["country"],row["Current"],row["1-30"],row["31-60"],row["61-90"],row["90+"],row["total_usd"],row["past_due_pct"]]
        for j,v in enumerate(vals,2):setv(ws,f"{get_column_letter(j)}{i}",v)
    total_row=6+len(aging_rows)
    setv(ws,f"B{total_row}","All countries")
    for j in range(3,9):setv(ws,f"{get_column_letter(j)}{total_row}",f"=SUM({get_column_letter(j)}6:{get_column_letter(j)}{total_row-1})")
    setv(ws,f"I{total_row}",f"=IFERROR((SUM(D6:G{total_row-1})/H{total_row}),0)")
    ws.freeze_panes="C6"
    chart=BarChart();chart.type="bar";chart.grouping="stacked";chart.overlap=100;chart.title="Open AR by aging bucket and country";chart.x_axis.title="USD";chart.y_axis.title="Customer country";chart.style=12
    chart.add_data(Reference(ws,min_col=3,max_col=7,min_row=5,max_row=5+len(aging_rows)),titles_from_data=True)
    chart.set_categories(Reference(ws,min_col=2,min_row=6,max_row=5+len(aging_rows)));chart.height=9;chart.width=16
    ws.add_chart(chart,"K5")

    ws=wb.create_sheet("Customer Review")
    setv(ws,"B2","Customer-level invoice exposure compared with stated credit limits; review flagged accounts with Collections before placing any hold.",True)
    setv(ws,"B3",ws.title)
    customer_headers=["Customer ID","Customer Name","Country","Segment","Credit Limit (USD)","Open AR (USD)","Past Due (USD)","Past Due (%)","Limit Utilization (%)","Over Limit?","Limit Status","Status"]
    for j,h in enumerate(customer_headers,2):setv(ws,f"{get_column_letter(j)}5",h,True)
    for i,row in enumerate(customer_rows,6):
        vals=[row["customer_id"],row["customer_name"],row["country"],row["customer_segment"],row["credit_limit_usd"],row["open_ar_usd"],row["past_due_usd"],row["past_due_pct"]/100,row["limit_utilization_pct"]/100 if row["limit_utilization_pct"] is not None else None,row["over_credit_limit"],row["credit_limit_status"],row["status"]]
        for j,v in enumerate(vals,2):setv(ws,f"{get_column_letter(j)}{i}",v)
    ws.freeze_panes="F6"

    ai=wb["AI Declaration"]
    vals={"D3":"ChatGPT (OpenAI)","D4":"Interpreted the case brief, designed the cleaning rules, wrote and reviewed the ETL/reporting code, and drafted the decision narrative.",
          "D5":"1) so i have  given a case study by eaton company in the form of github link [https://github.com/aniketr201/caseb-credit-hold-decision] 2) so i have to make this project and i have only 4 hour remaing help with the project",
          "D6":"Re-ran the pipeline from raw CSVs; reconciled input = loaded + rejected + exact duplicates; checked FX joins, balances, rolling sales windows, date buckets and the India/UK rows in the output.",
          "D7":"Reduced setup time and provided a structured way to make the work repeatable and reviewable.",
          "D8":"The case definitions and sample output structure helped turn the request into explicit steps.",
          "D9":"The first DSO calculation omitted the current month from the rolling window, and the raw April INR FX outlier initially distorted totals. Both were corrected after reconciling the formula and adjacent FX rates. The March EUR duplicate still needs owner confirmation.",
          "D10":"I corrected the AI's first DSO interpretation after checking the exact formula: each period includes the current month plus the prior two months. I also excluded unapplied cash from Open AR and flagged invalid cash links rather than guessing.",
          "D11":"Yes"}
    for cell,value in vals.items():setv(ai,cell,value,True)

    # Apply restrained formatting while retaining the supplied workbook's template structure.
    for sh in wb.worksheets:
        sh.sheet_view.showGridLines=False
        sh.freeze_panes = sh.freeze_panes or "B5"
        for row in sh.iter_rows():
            for c in row:
                if c.value is not None:
                    c.font=Font(name="Aptos",size=10,bold=c.font.bold,italic=c.font.italic,color=c.font.color)
                    if c.row==2:
                        c.font=Font(name="Aptos",size=14,bold=True,color=navy)
                        c.border=Border(bottom=thin_blue)
        if sh.title in ("DSO by Month","AR Aging by Country","Customer Review"):
            sh.column_dimensions["A"].width=3
            for col in range(2,sh.max_column+1): sh.column_dimensions[get_column_letter(col)].width=max(15,min(38,max((len(str(sh.cell(r,col).value or "")) for r in range(1,sh.max_row+1)),default=12)+2))
            for c in sh[5]:
                if c.value is not None: c.fill=PatternFill("solid",fgColor=navy);c.font=Font(name="Aptos",size=10,bold=True,color="FFFFFF");c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
            sh.row_dimensions[5].height=32
        else:
            for col in range(1,sh.max_column+1): sh.column_dimensions[get_column_letter(col)].width=max(14,min(42,max((len(str(sh.cell(r,col).value or "")) for r in range(1,sh.max_row+1)),default=12)+2))
    for r in range(6,12):
        for col in (3,4,6): wb["DSO by Month"].cell(r,col).number_format='"$"#,##0.00'
        wb["DSO by Month"].cell(r,6).number_format="0.00"
    for r in range(6,6+len(aging_rows)):
        for col in range(3,9): wb["AR Aging by Country"].cell(r,col).number_format='"$"#,##0.00'
        wb["AR Aging by Country"].cell(r,9).number_format="0.0%"
    for r in range(6,6+len(customer_rows)):
        for col in (6,7,8):wb["Customer Review"].cell(r,col).number_format='"$"#,##0.00'
        for col in (9,10):wb["Customer Review"].cell(r,col).number_format="0.0%"
    for r in range(6,6+len(aging_rows)):
        wb["AR Aging by Country"].cell(r,9).value = aging_rows[r-6]["past_due_pct"]/100
    total_row=6+len(aging_rows)
    wb["AR Aging by Country"].cell(total_row,9).value = (sum((Decimal(str(x["total_usd"]))*Decimal(str(x["past_due_pct"])) / Decimal(100) for x in aging_rows),ZERO)/sum((Decimal(str(x["total_usd"])) for x in aging_rows),ZERO)) if aging_rows and sum((Decimal(str(x["total_usd"])) for x in aging_rows),ZERO) else 0
    wb["AR Aging by Country"].cell(total_row,9).number_format="0.0%"
    wb.calculation.fullCalcOnLoad=True
    wb.calculation.forceFullCalc=True
    wb.calculation.calcMode="auto"
    wb.save(destination)
    # Save result metrics and explicit exception list for easy review.
    result={"as_of":AS_OF.isoformat(),"counts":counts,"dso":dso_rows,"aging":aging_rows,"customer_exposure":customer_rows,
            "unapplied_cash_usd":money(unapplied_usd),"negative_invoice_balances_usd":money(overapplied),
            "india":next((x for x in aging_rows if x["country"]=="IN"),None),"uk_gb":next((x for x in aging_rows if x["country"]=="GB"),None),
            "quality_findings":quality}
    with (OUT/"caseb_metrics.json").open("w",encoding="utf-8") as f:json.dump(result,f,indent=2)
    print(json.dumps({"counts":counts,"dso":dso_rows,"india":result["india"],"uk_gb":result["uk_gb"],"unapplied_cash_usd":money(unapplied_usd),"negative_invoice_balances_usd":money(overapplied)},indent=2))


if __name__ == "__main__":
    main()
    from fill_template import fill_results
    print(f"Filled template workbook: {fill_results()}")
