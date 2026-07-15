#!/usr/bin/env python3
"""append_to_ledger.py — deterministic AP ledger writer.

Takes a JSON array of invoice records (extracted by the model), validates them,
deduplicates against the existing ledger, and appends rows to an Excel workbook.

Everything here is deterministic: amount parsing, math checks, duplicate
detection, flags, Excel formatting, backups, and logging are byte-for-byte
identical on every run. The model never edits the workbook directly.

Exit codes:
  0 — run completed (individual records may still have errored; see outcomes)
  1 — bad input (unreadable/invalid records.json) or unexpected fatal error
  2 — workbook locked or unwritable (e.g. open in Excel); nothing was written

Usage:
  python append_to_ledger.py --input records.json --workbook AP_Ledger.xlsx --source-dir <folder>
"""

import argparse
import datetime as dt
import json
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

LEDGER_SHEET = "AP Ledger"
LINE_ITEMS_SHEET = "Line Items"
LOG_SHEET = "Processing Log"

COLUMNS = [
    "source_file", "date_processed", "vendor_name", "vendor_id", "vendor_tax_id", "remit_to",
    "invoice_number", "po_number", "job_number", "phase_code", "cost_type", "gl_account",
    "invoice_date", "due_date", "payment_terms",
    "currency", "subtotal", "discount", "shipping", "tax_amount",
    "retainage_percent", "retainage_amount", "total_amount",
    "amount_due", "status", "confidence", "notes", "flags",
]
COL_IDX = {name: i + 1 for i, name in enumerate(COLUMNS)}
AMOUNT_COLS = {"subtotal", "discount", "shipping", "tax_amount", "retainage_amount",
               "total_amount", "amount_due"}
DATE_COLS = {"invoice_date", "due_date"}

# job_number/phase_code/cost_type/gl_account/vendor_id are construction/Viewpoint
# (Vista/Spectrum) job-costing fields. They're populated only when the source
# document actually shows a job or coding reference; otherwise left blank for
# the AP clerk to code during Viewpoint entry. See references/extraction_notes.md.

LINE_ITEM_COLUMNS = ["invoice_number", "line_no", "description", "quantity", "unit_price", "line_total"]
LOG_COLUMNS = ["timestamp", "files_seen", "rows_added", "duplicates_skipped",
               "possible_duplicates", "non_invoices_skipped", "errors"]

COLUMN_WIDTHS = {
    "source_file": 34, "date_processed": 14, "vendor_name": 26, "vendor_id": 12,
    "vendor_tax_id": 16, "remit_to": 30, "invoice_number": 16, "po_number": 14,
    "job_number": 12, "phase_code": 12, "cost_type": 12, "gl_account": 12,
    "invoice_date": 13, "due_date": 13, "payment_terms": 14, "currency": 9, "subtotal": 12,
    "discount": 11, "shipping": 11, "tax_amount": 12, "retainage_percent": 12,
    "retainage_amount": 14, "total_amount": 13,
    "amount_due": 13, "status": 10, "confidence": 11, "notes": 40, "flags": 28,
}

# Fixed list of trailing legal-entity suffixes stripped from vendor names for
# duplicate detection. Documented in references/extraction_notes.md.
LEGAL_SUFFIXES = {
    "inc", "incorporated", "llc", "ltd", "limited", "corp", "corporation",
    "co", "company", "gmbh", "sa", "srl", "bv", "plc",
}

# ISO 4217 currencies with zero decimal places — a separator followed by
# 3 digits is thousands grouping, never a fabricated decimal part.
ZERO_DECIMAL_CURRENCIES = {
    "JPY", "KRW", "VND", "CLP", "ISK", "UGX", "RWF", "GNF", "PYG",
    "XOF", "XAF", "XPF", "KMF", "DJF", "BIF",
}

MAX_BACKUPS = 5
TOLERANCE = 0.01

HEADER_FONT = Font(bold=True)
FLAG_FILL = PatternFill("solid", fgColor="FFF3CD")


# ---------------------------------------------------------------- normalizing

def normalize_vendor(name):
    """Lowercase, strip punctuation, collapse whitespace, strip trailing
    legal-entity suffixes (repeatedly, but never down to an empty string)."""
    s = re.sub(r"[^a-z0-9]+", " ", str(name).lower()).strip()
    tokens = s.split()
    while len(tokens) > 1 and tokens[-1] in LEGAL_SUFFIXES:
        tokens.pop()
    return " ".join(tokens)


def normalize_invnum(num):
    """Lowercase, strip punctuation and whitespace."""
    return re.sub(r"[^a-z0-9]+", "", str(num).lower())


def hard_key(vendor, invnum):
    return normalize_vendor(vendor) + "|" + normalize_invnum(invnum)


# ------------------------------------------------------------- amount parsing

def parse_amount(raw, currency=None):
    """Locale-aware amount parser.

    Returns (value, ok):
      (None, True)   — field absent/blank (not an error)
      (float, True)  — parsed
      (None, False)  — present but unparseable → caller flags BAD_AMOUNT
    """
    if raw is None:
        return None, True
    if isinstance(raw, bool):
        return None, False
    if isinstance(raw, (int, float)):
        return float(raw), True
    s = str(raw).strip()
    if s == "":
        return None, True

    negative = False
    if s.startswith("(") and s.endswith(")"):
        negative = True
        s = s[1:-1]
    s = s.replace("−", "-")  # unicode minus
    s = s.strip()
    if re.search(r"CR\s*$", s, re.IGNORECASE):
        negative = True
        s = re.sub(r"CR\s*$", "", s, flags=re.IGNORECASE)
    s = s.strip()
    if s.startswith("-"):
        negative = True
        s = s[1:]
    if s.endswith("-"):
        negative = True
        s = s[:-1]

    # Strip currency codes (letters), symbols, and all whitespace including
    # non-breaking / narrow spaces; keep only digits and separators.
    s = re.sub(r"[A-Za-z]", "", s)
    s = re.sub(r"[^\d.,]", "", s)
    if not re.search(r"\d", s):
        return None, False

    has_dot = "." in s
    has_comma = "," in s
    zero_dec = (currency or "").upper() in ZERO_DECIMAL_CURRENCIES

    if has_dot and has_comma:
        # Rightmost separator is the decimal separator.
        dec_sep = "." if s.rfind(".") > s.rfind(",") else ","
        grp_sep = "," if dec_sep == "." else "."
        s = s.replace(grp_sep, "").replace(dec_sep, ".")
        if s.count(".") > 1:
            return None, False
    elif has_dot or has_comma:
        sep = "." if has_dot else ","
        if s.count(sep) > 1:
            # Repeated identical separator can only be grouping.
            s = s.replace(sep, "")
        else:
            trailing = len(s) - s.rfind(sep) - 1
            if trailing == 3 and zero_dec:
                s = s.replace(sep, "")       # never invent decimals for JPY etc.
            elif trailing == 2:
                s = s.replace(sep, ".")
            elif trailing == 3:
                s = s.replace(sep, "")       # thousands grouping
            else:
                s = s.replace(sep, ".")
    try:
        value = float(s)
    except ValueError:
        return None, False
    return (-value if negative else value), True


# --------------------------------------------------------------- date parsing

def parse_date(raw):
    """Returns (date_or_None, ok). Absent → (None, True). Non-ISO → (None, False)."""
    if raw is None:
        return None, True
    if isinstance(raw, dt.datetime):
        return raw.date(), True
    if isinstance(raw, dt.date):
        return raw, True
    s = str(raw).strip()
    if s == "":
        return None, True
    for fmt in ("%Y-%m-%d", "%Y/%m/%d"):
        try:
            return dt.datetime.strptime(s, fmt).date(), True
        except ValueError:
            pass
    return None, False


# ------------------------------------------------------------------ workbook

def ensure_ledger_sheet(wb):
    if LEDGER_SHEET in wb.sheetnames:
        return wb[LEDGER_SHEET]
    ws = wb.create_sheet(LEDGER_SHEET, 0)
    ws.append(COLUMNS)
    for cell in ws[1]:
        cell.font = HEADER_FONT
    ws.freeze_panes = "A2"
    for name, width in COLUMN_WIDTHS.items():
        ws.column_dimensions[get_column_letter(COL_IDX[name])].width = width
    return ws


def ensure_line_items_sheet(wb):
    if LINE_ITEMS_SHEET in wb.sheetnames:
        return wb[LINE_ITEMS_SHEET]
    ws = wb.create_sheet(LINE_ITEMS_SHEET)
    ws.append(LINE_ITEM_COLUMNS)
    for cell in ws[1]:
        cell.font = HEADER_FONT
    ws.freeze_panes = "A2"
    widths = [16, 8, 50, 10, 12, 12]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    return ws


def ensure_log_sheet(wb):
    if LOG_SHEET in wb.sheetnames:
        return wb[LOG_SHEET]
    ws = wb.create_sheet(LOG_SHEET)
    ws.append(LOG_COLUMNS)
    for cell in ws[1]:
        cell.font = HEADER_FONT
    widths = [21, 11, 11, 19, 19, 21, 8]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    return ws


def load_existing_index(ws):
    """Build the duplicate-detection index from existing ledger rows.

    Returns (hard_keys set, soft_index dict: normalized invoice_number →
    list of (vendor_key, total_amount_float_or_None))."""
    hard_keys = set()
    soft_index = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        vendor = row[COL_IDX["vendor_name"] - 1]
        invnum = row[COL_IDX["invoice_number"] - 1]
        total = row[COL_IDX["total_amount"] - 1]
        if vendor is None or invnum is None:
            continue
        vkey = normalize_vendor(vendor)
        ikey = normalize_invnum(invnum)
        if vkey and ikey:
            hard_keys.add(vkey + "|" + ikey)
        total_val = float(total) if isinstance(total, (int, float)) else None
        soft_index.setdefault(ikey, []).append((vkey, total_val))
    return hard_keys, soft_index


# ------------------------------------------------------------------- backups

def backup_workbook(workbook_path, backups_dir):
    """Copy the current workbook into backups_dir, then prune to MAX_BACKUPS."""
    if not workbook_path.exists():
        return None
    backups_dir.mkdir(parents=True, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    stem = workbook_path.stem
    dest = backups_dir / f"{stem}_{stamp}.xlsx"
    n = 1
    while dest.exists():
        n += 1
        dest = backups_dir / f"{stem}_{stamp}_{n}.xlsx"
    shutil.copy2(workbook_path, dest)
    os.chmod(dest, 0o644)  # a read-only source must not make the backup unprunable
    backups = sorted(backups_dir.glob(f"{stem}_*.xlsx"), key=lambda p: p.stat().st_mtime)
    while len(backups) > MAX_BACKUPS:
        old = backups.pop(0)
        os.chmod(old, 0o644)
        old.unlink()
    return dest


def atomic_save(wb, workbook_path):
    """Save via a temp file in the same directory, then os.replace, so a crash
    can never leave a half-written ledger."""
    fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=str(workbook_path.parent))
    os.close(fd)
    tmp = Path(tmp)
    try:
        wb.save(tmp)
        os.replace(tmp, workbook_path)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass


# ---------------------------------------------------------------- validation

def validate_record(rec, hard_keys, soft_index):
    """Validate one record. Returns a dict describing what to do with it."""
    flags = []
    notes = str(rec.get("notes") or "").strip()

    def add_note(text):
        nonlocal notes
        notes = (notes + "; " + text) if notes else text

    vendor = (str(rec.get("vendor_name")).strip() or None) if rec.get("vendor_name") not in (None, "") else None
    invnum = (str(rec.get("invoice_number")).strip() or None) if rec.get("invoice_number") not in (None, "") else None
    currency = (str(rec.get("currency")).upper().strip() or None) if rec.get("currency") not in (None, "") else None

    amounts = {}
    for field in AMOUNT_COLS:
        raw = rec.get(field)
        value, ok = parse_amount(raw, currency)
        amounts[field] = {"raw": raw, "value": value, "ok": ok}
        if not ok:
            flags.append("BAD_AMOUNT")
            add_note(f"unparseable amount in {field}: {raw!r}")

    total = amounts["total_amount"]["value"]

    if not vendor:
        flags.append("MISSING_VENDOR_NAME")
    if not invnum:
        flags.append("MISSING_INVOICE_NUMBER")
    # ok-but-None means the field was absent or blank (e.g. whitespace-only) —
    # distinct from present-but-unparseable, which already got BAD_AMOUNT above.
    if total is None and amounts["total_amount"]["ok"]:
        flags.append("MISSING_TOTAL_AMOUNT")

    if not currency:
        flags.append("MISSING_CURRENCY")

    inv_date, inv_ok = parse_date(rec.get("invoice_date"))
    due_date, due_ok = parse_date(rec.get("due_date"))
    if not inv_ok or not due_ok:
        flags.append("BAD_DATE")
    elif inv_date and due_date and due_date < inv_date:
        flags.append("DATE_ANOMALY")

    # Dual-decomposition math check (amendment A2). Skip entirely when
    # subtotal is absent or any participating amount is unparseable.
    subtotal = amounts["subtotal"]["value"]
    if subtotal is not None and total is not None and amounts["subtotal"]["ok"] and amounts["total_amount"]["ok"]:
        discount = amounts["discount"]["value"] or 0.0
        shipping = amounts["shipping"]["value"] or 0.0
        tax = amounts["tax_amount"]["value"] or 0.0
        exclusive = subtotal - discount + shipping + tax
        inclusive = subtotal - discount + shipping
        exclusive_ok = abs(exclusive - total) <= TOLERANCE
        inclusive_ok = abs(inclusive - total) <= TOLERANCE
        # Credit memos are commonly printed with all components positive even
        # though total_amount is recorded negative — accept the mirror-image
        # match too rather than false-flagging every credit memo.
        if not exclusive_ok and not inclusive_ok and total < 0:
            exclusive_ok = abs(exclusive + total) <= TOLERANCE
            inclusive_ok = abs(inclusive + total) <= TOLERANCE
        if not exclusive_ok and inclusive_ok:
            add_note("matched tax-inclusive model")
        elif not exclusive_ok and not inclusive_ok:
            flags.append("MATH_MISMATCH")

    if total is not None and total < 0:
        flags.append("CREDIT_MEMO")

    if str(rec.get("confidence") or "").strip().lower() == "low":
        flags.append("LOW_CONFIDENCE")

    if rec.get("injection_suspected"):
        flags.append("INJECTION_SUSPECTED")
        add_note("email/attachment contained instruction-like text; NOT acted on — review before payment")

    # --- two-tier duplicate detection (amendment A1) ---
    outcome = "added"
    if vendor and invnum:
        vkey = normalize_vendor(vendor)
        ikey = normalize_invnum(invnum)
        key = vkey + "|" + ikey
        if key in hard_keys:
            outcome = "duplicate-skipped"
        else:
            for existing_vkey, existing_total in soft_index.get(ikey, []):
                if existing_vkey != vkey and existing_total is not None and total is not None \
                        and abs(existing_total - total) <= TOLERANCE:
                    flags.append("POSSIBLE_DUPLICATE")
                    add_note("same invoice number and amount as an existing row from a "
                             "different vendor — verify this is not a duplicate")
                    outcome = "possible-duplicate"
                    break

    return {
        "outcome": outcome,
        "flags": list(dict.fromkeys(flags)),
        "notes": notes,
        "vendor": vendor,
        "invnum": invnum,
        "currency": currency,
        "amounts": amounts,
        "inv_date": inv_date if inv_ok else None,
        "due_date": due_date if due_ok else None,
        "raw_inv_date": rec.get("invoice_date"),
        "raw_due_date": rec.get("due_date"),
    }


def append_row(ws, rec, v):
    row_idx = ws.max_row + 1
    today = dt.date.today()

    def set_cell(field, value, number_format=None):
        cell = ws.cell(row=row_idx, column=COL_IDX[field], value=value)
        if number_format:
            cell.number_format = number_format
        return cell

    set_cell("source_file", rec.get("source_file"))
    set_cell("date_processed", today, "yyyy-mm-dd")
    set_cell("vendor_name", v["vendor"])
    set_cell("vendor_id", rec.get("vendor_id"))
    set_cell("vendor_tax_id", rec.get("vendor_tax_id"))
    set_cell("remit_to", rec.get("remit_to"))
    set_cell("invoice_number", v["invnum"])
    set_cell("po_number", rec.get("po_number"))
    set_cell("job_number", rec.get("job_number"))
    set_cell("phase_code", rec.get("phase_code"))
    set_cell("cost_type", rec.get("cost_type"))
    set_cell("gl_account", rec.get("gl_account"))

    for field, parsed, raw in (("invoice_date", v["inv_date"], v["raw_inv_date"]),
                               ("due_date", v["due_date"], v["raw_due_date"])):
        if parsed is not None:
            set_cell(field, parsed, "yyyy-mm-dd")
        elif raw not in (None, ""):
            set_cell(field, str(raw))  # unparseable — keep raw text, BAD_DATE flag set

    set_cell("payment_terms", rec.get("payment_terms"))
    set_cell("currency", v["currency"])

    for field in ("subtotal", "discount", "shipping", "tax_amount", "retainage_amount",
                  "total_amount", "amount_due"):
        info = v["amounts"][field]
        if info["value"] is not None:
            set_cell(field, info["value"], "#,##0.00")
        elif info["raw"] not in (None, ""):
            set_cell(field, str(info["raw"]))  # unparseable — keep raw, BAD_AMOUNT flag set

    set_cell("retainage_percent", rec.get("retainage_percent"))

    set_cell("status", rec.get("status") or "Pending")
    set_cell("confidence", rec.get("confidence"))
    set_cell("notes", v["notes"] or None)
    flags_str = ",".join(v["flags"])
    cell = set_cell("flags", flags_str or None)
    if flags_str:
        cell.fill = FLAG_FILL
    return row_idx


def append_line_items(wb, rec):
    items = rec.get("line_items") or []
    if not items:
        return 0
    ws = ensure_line_items_sheet(wb)
    invnum = rec.get("invoice_number")
    for i, item in enumerate(items, start=1):
        ws.append([
            invnum,
            item.get("line_no", i),
            item.get("description"),
            item.get("quantity"),
            item.get("unit_price"),
            item.get("line_total"),
        ])
        for col in (5, 6):
            ws.cell(row=ws.max_row, column=col).number_format = "#,##0.00"
    return len(items)


# --------------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(description="Validate, dedup and append AP invoice records to the Excel ledger.")
    ap.add_argument("--input", required=True, help="Path to records.json (JSON array of invoice records)")
    ap.add_argument("--workbook", default="./AP_Ledger.xlsx", help="Path to the ledger workbook")
    ap.add_argument("--source-dir", default=None,
                    help="Target folder holding the invoice files (state lives in <folder>/.ap_state)")
    args = ap.parse_args()

    input_path = Path(args.input)
    workbook_path = Path(args.workbook)
    source_dir = Path(args.source_dir) if args.source_dir else workbook_path.parent
    state_dir = source_dir / ".ap_state"
    backups_dir = state_dir / "backups"

    if args.source_dir and not source_dir.exists():
        print(f"ERROR: source directory not found: {source_dir}")
        return 1

    try:
        records = json.loads(input_path.read_text(encoding="utf-8"))
        if not isinstance(records, list):
            raise ValueError("records.json must contain a JSON array")
    except Exception as exc:
        print(f"ERROR: could not read records from {input_path}: {exc}")
        return 1

    if workbook_path.exists():
        try:
            wb = openpyxl.load_workbook(workbook_path)
        except PermissionError:
            print(f"The ledger file ({workbook_path}) is locked — it is probably open in Excel.\n"
                  f"Please close it and run again. Nothing was changed and your extracted\n"
                  f"records file is untouched, so no work is lost.")
            return 2
        except Exception as exc:
            print(f"The ledger file ({workbook_path}) could not be opened — it may be corrupted "
                  f"or not a valid .xlsx file ({type(exc).__name__}: {exc}).\n"
                  f"A backup of the last known-good version is in {backups_dir} (if any runs have "
                  f"completed before) — restore the newest one and re-run.\n"
                  f"Nothing was changed and your extracted records file is untouched.")
            return 2
        if "Sheet" in wb.sheetnames and wb["Sheet"].max_row == 1 and wb["Sheet"].max_column == 1 \
                and wb["Sheet"].cell(1, 1).value is None:
            del wb["Sheet"]
    else:
        wb = openpyxl.Workbook()
        del wb[wb.sheetnames[0]]

    ledger = ensure_ledger_sheet(wb)
    hard_keys, soft_index = load_existing_index(ledger)

    outcomes = []          # one entry per record
    counts = {"added": 0, "duplicate-skipped": 0, "possible-duplicate": 0,
              "non-invoice": 0, "error": 0}
    flagged_rows = []
    possible_dups = []

    for rec in records:
        source_file = rec.get("source_file") if isinstance(rec, dict) else None
        try:
            if not isinstance(rec, dict):
                raise ValueError("record is not a JSON object")

            if rec.get("non_invoice"):
                counts["non-invoice"] += 1
                outcomes.append({
                    "file": source_file, "outcome": "non-invoice",
                    "vendor_name": rec.get("vendor_name"), "invoice_number": None,
                    "total_amount": None,
                    "detail": rec.get("non_invoice_reason") or rec.get("notes") or "not an invoice",
                })
                continue

            v = validate_record(rec, hard_keys, soft_index)

            if v["outcome"] == "duplicate-skipped":
                counts["duplicate-skipped"] += 1
                outcomes.append({
                    "file": source_file, "outcome": "duplicate-skipped",
                    "vendor_name": v["vendor"], "invoice_number": v["invnum"],
                    "total_amount": v["amounts"]["total_amount"]["value"],
                    "detail": "already in ledger (same vendor + invoice number)",
                })
                continue

            append_row(ledger, rec, v)
            append_line_items(wb, rec)

            # register in the in-run index so a second copy in the same batch dedups
            if v["vendor"] and v["invnum"]:
                vkey, ikey = normalize_vendor(v["vendor"]), normalize_invnum(v["invnum"])
                hard_keys.add(vkey + "|" + ikey)
                soft_index.setdefault(ikey, []).append((vkey, v["amounts"]["total_amount"]["value"]))

            entry = {
                "file": source_file, "outcome": v["outcome"],
                "vendor_name": v["vendor"], "invoice_number": v["invnum"],
                "total_amount": v["amounts"]["total_amount"]["value"],
                "flags": v["flags"], "notes": v["notes"],
            }
            counts[v["outcome"]] += 1
            outcomes.append(entry)
            if v["flags"]:
                flagged_rows.append(entry)
            if v["outcome"] == "possible-duplicate":
                possible_dups.append(entry)
        except Exception as exc:
            counts["error"] += 1
            outcomes.append({
                "file": source_file, "outcome": "error",
                "vendor_name": None, "invoice_number": None, "total_amount": None,
                "detail": f"{type(exc).__name__}: {exc}",
            })

    # refresh autofilter ranges
    ledger.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{ledger.max_row}"
    if LINE_ITEMS_SHEET in wb.sheetnames:
        li = wb[LINE_ITEMS_SHEET]
        li.auto_filter.ref = f"A1:{get_column_letter(len(LINE_ITEM_COLUMNS))}{li.max_row}"

    log = ensure_log_sheet(wb)
    files_seen = len({o["file"] for o in outcomes if o["file"]})
    log.append([
        dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), files_seen,
        counts["added"] + counts["possible-duplicate"], counts["duplicate-skipped"],
        counts["possible-duplicate"], counts["non-invoice"], counts["error"],
    ])

    # ---- write: backup first, then atomic save ----
    try:
        backup_workbook(workbook_path, backups_dir)
        atomic_save(wb, workbook_path)
    except PermissionError:
        print(f"The ledger file ({workbook_path}) is locked or read-only — it is probably\n"
              f"open in Excel. Please close it and run again. Nothing was changed and your\n"
              f"extracted records file is untouched, so no work is lost.")
        return 2

    # ---- machine-readable outcomes for the move-to-processed step ----
    state_dir.mkdir(parents=True, exist_ok=True)
    move_ok = {"added", "duplicate-skipped", "possible-duplicate"}
    per_file = {}
    for o in outcomes:
        if o["file"]:
            per_file.setdefault(o["file"], []).append(o["outcome"])
    files_to_move = sorted(f for f, outs in per_file.items() if all(x in move_ok for x in outs))
    (state_dir / "last_run_outcomes.json").write_text(
        json.dumps({"timestamp": dt.datetime.now().isoformat(),
                    "outcomes": outcomes, "files_to_move": files_to_move}, indent=2, default=str),
        encoding="utf-8")

    # ---- stdout report ----
    rows_added = counts["added"] + counts["possible-duplicate"]
    print("=== RUN SUMMARY ===")
    print(f"Rows added:                 {rows_added} ({len(flagged_rows)} flagged)")
    print(f"Duplicates skipped:         {counts['duplicate-skipped']}")
    print(f"Possible duplicates (appended + flagged): {counts['possible-duplicate']}")
    print(f"Non-invoices skipped:       {counts['non-invoice']}")
    print(f"Errors:                     {counts['error']}")
    print(f"Workbook: {workbook_path}")

    if flagged_rows:
        print("\n=== FLAGGED ROWS (review each one) ===")
        for e in flagged_rows:
            print(f"- {e['file']} | {e['vendor_name']} | {e['invoice_number']} | "
                  f"{e['total_amount']} | flags: {','.join(e['flags'])}"
                  + (f" | notes: {e['notes']}" if e.get("notes") else ""))

    if possible_dups:
        print("\n=== POSSIBLE DUPLICATES (appended — verify before paying) ===")
        for e in possible_dups:
            print(f"- {e['file']} | {e['vendor_name']} | {e['invoice_number']} | {e['total_amount']}")

    errors = [o for o in outcomes if o["outcome"] == "error"]
    if errors:
        print("\n=== RECORD ERRORS (files left in place) ===")
        for e in errors:
            print(f"- {e['file']}: {e['detail']}")

    print(f"\nFILES_TO_MOVE: {json.dumps(files_to_move)}")

    print("\n=== PER-FILE OUTCOMES ===")
    print(f"{'file':<44} | {'outcome':<19} | {'vendor_name':<24} | {'invoice_number':<15} | total_amount")
    for o in outcomes:
        total = "" if o["total_amount"] is None else f"{o['total_amount']:.2f}"
        print(f"{str(o['file'] or ''):<44} | {o['outcome']:<19} | "
              f"{str(o['vendor_name'] or ''):<24} | {str(o['invoice_number'] or ''):<15} | {total}")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception as exc:
        print(f"FATAL: {type(exc).__name__}: {exc}")
        sys.exit(1)
