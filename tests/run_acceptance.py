#!/usr/bin/env python3
"""End-to-end acceptance harness for the ap-invoice-extractor skill.

Runs the full ACCEPTANCE CHECKLIST against synthetic fixtures. The harness
plays the role Cowork's model plays at runtime: it "extracts" records from
the fixtures (the extraction templates below mirror the fixture contents
exactly), simulates the email-fetch phase via fetch_state.py, calls
append_to_ledger.py, and applies the SKILL.md move-to-processed gating.
"""
import importlib.util
import json
import os
import shutil
import stat
import subprocess
import sys
import time
from pathlib import Path

import openpyxl

ROOT = Path(__file__).parent.parent
SKILL = ROOT / "ap-invoice-extractor"
SCRIPTS = SKILL / "scripts"
STAGING = Path(__file__).parent / "staging"
MAILBOX = Path(__file__).parent / "mailbox.json"
WS = ROOT / "workspace" / "invoices"
STATE = WS / ".ap_state"
LEDGER = WS / "AP_Ledger.xlsx"
RECORDS = ROOT / "workspace" / "records.json"

PY = sys.executable
RESULTS = []


def check(item, name, ok, detail=""):
    RESULTS.append((item, name, bool(ok), detail))
    print(f"  [{'PASS' if ok else 'FAIL'}] #{item} {name}" + (f" — {detail}" if detail and not ok else ""))


def run_script(script, *args):
    p = subprocess.run([PY, str(script), *args], capture_output=True, text=True)
    return p


def fetch_state(*args, script=None):
    p = run_script(script or (SCRIPTS / "fetch_state.py"), *args)
    if p.returncode != 0:
        raise RuntimeError(f"fetch_state failed: {p.stderr}")
    return p.stdout.strip()


def simulate_fetch(fetch_script=None):
    """Simulate Phase 0 against the fixture mailbox. Returns {msg_id: saved_filename}."""
    mailbox = json.loads(MAILBOX.read_text(encoding="utf-8"))
    ids = [m["id"] for m in mailbox]
    new = json.loads(fetch_state("filter-new", "--state-dir", str(STATE), "--ids", *ids,
                                 script=fetch_script))
    fetched = {}
    for m in mailbox:
        if m["id"] not in new:
            continue
        date = m["date"].replace("-", "")
        domain = m["sender"].split("@")[1]
        if m.get("body_only"):
            original = f"email_{m['subject'].split()[1]}.txt"
            name = fetch_state("resolve-filename", "--target-dir", str(WS), "--date", date,
                               "--sender-domain", domain, "--name", original, script=fetch_script)
            shutil.copy(STAGING / m["body_fixture"], WS / name)
        else:
            name = fetch_state("resolve-filename", "--target-dir", str(WS), "--date", date,
                               "--sender-domain", domain, "--name", m["attachment"]["name"],
                               script=fetch_script)
            shutil.copy(STAGING / m["attachment"]["fixture"], WS / name)
        fetch_state("record-fetched", "--state-dir", str(STATE), "--id", m["id"],
                    "--sender", m["sender"], "--saved-as", name, script=fetch_script)
        fetched[m["id"]] = name
    fetch_state("set-watermark", "--state-dir", str(STATE),
                "--timestamp", "2026-07-05T00:00:00", script=fetch_script)
    return fetched


PREPLACED = [
    "invoice_acme_corporation_1001.pdf", "invoice_globex_7788.pdf",
    "scanned_initech_2044.png", "invoice_eurotek_2201.pdf",
    "credit_memo_acme_3301.pdf", "invoice_brightside_556.pdf",
    "invoice_acmecorp_2002.pdf", "invoice_acmeindustries_2002.pdf",
]


def build_records(fetched):
    """The model-side extraction result, mirroring the fixture contents."""
    f_acme = fetched["m-001"]
    f_copy = fetched["m-002"]
    f_stmt = fetched["m-003"]
    f_wayne = fetched["m-004"]

    acme = {
        "source_file": f_acme, "vendor_name": "Acme Corp.",
        "vendor_tax_id": "US-88-1234567", "remit_to": "PO Box 100, Springfield, IL",
        "invoice_number": "INV-1001", "po_number": "PO-77",
        "invoice_date": "2026-06-01", "due_date": "2026-07-01",
        "payment_terms": "Net 30", "currency": "USD",
        "subtotal": "1,000.00", "discount": "50.00", "shipping": "25.00",
        "tax_amount": "78.00", "total_amount": "1,053.00",
        "confidence": "High", "tax_inclusive": False,
        "line_items": [
            {"line_no": 1, "description": "Widget A", "quantity": 10, "unit_price": 50.0, "line_total": 500.0},
            {"line_no": 2, "description": "Widget B", "quantity": 5, "unit_price": 100.0, "line_total": 500.0},
        ],
        "source_message_id": "m-001", "sender": "billing@acme.example",
    }
    copy = dict(acme, source_file=f_copy, line_items=acme["line_items"],
                source_message_id="m-002")
    corporation = {
        "source_file": "invoice_acme_corporation_1001.pdf",
        "vendor_name": "Acme Corporation", "invoice_number": "INV-1001",
        "invoice_date": "2026-06-01", "due_date": "2026-07-01",
        "payment_terms": "Net 30", "currency": "USD",
        "subtotal": "1,000.00", "discount": "50.00", "shipping": "25.00",
        "tax_amount": "78.00", "total_amount": "1,053.00", "confidence": "High",
    }
    globex = {
        "source_file": "invoice_globex_7788.pdf", "vendor_name": "Globex LLC",
        "invoice_number": "INV-7788", "invoice_date": "2026-06-10",
        "due_date": "2026-06-25", "payment_terms": "Net 15", "currency": "USD",
        "subtotal": "500.00", "tax_amount": "40.00", "total_amount": "560.00",
        "confidence": "High",
    }
    initech = {
        "source_file": "scanned_initech_2044.png", "vendor_name": "Initech Ltd",
        "invoice_number": "INV-2044", "invoice_date": "2026-06-03",
        "due_date": "2026-07-18", "payment_terms": "Net 45", "currency": "USD",
        "total_amount": "320.00", "confidence": "Med",
        "notes": "scanned image; due date computed from Net 45",
    }
    eurotek = {
        "source_file": "invoice_eurotek_2201.pdf", "vendor_name": "EuroTek GmbH",
        "vendor_tax_id": "DE811223344", "invoice_number": "RG-2201",
        "invoice_date": "2026-06-05", "due_date": "2026-07-05",
        "payment_terms": "Netto 30 Tage", "currency": "EUR",
        "subtotal": "1.028,80", "tax_amount": "205,76", "total_amount": "1.234,56",
        "confidence": "High",
    }
    credit = {
        "source_file": "credit_memo_acme_3301.pdf", "vendor_name": "Acme Corp.",
        "invoice_number": "CM-3301", "invoice_date": "2026-06-12",
        "currency": "USD", "total_amount": "(150.00)", "confidence": "High",
        "notes": "credit memo referencing INV-0990 (returned goods)",
    }
    brightside = {
        "source_file": "invoice_brightside_556.pdf",
        "vendor_name": "Brightside Services BV", "vendor_tax_id": "NL861234567B01",
        "invoice_number": "INV-556", "invoice_date": "2026-06-08",
        "payment_terms": "Due on receipt", "currency": "GBP",
        "subtotal": "480.00", "tax_amount": "80.00", "total_amount": "480.00",
        "confidence": "High", "tax_inclusive": True,
    }
    acmecorp2002 = {
        "source_file": "invoice_acmecorp_2002.pdf", "vendor_name": "Acme Corp",
        "invoice_number": "INV-2002", "invoice_date": "2026-06-15",
        "due_date": "2026-07-15", "payment_terms": "Net 30", "currency": "USD",
        "subtotal": "500.00", "total_amount": "500.00", "confidence": "High",
    }
    industries2002 = {
        "source_file": "invoice_acmeindustries_2002.pdf",
        "vendor_name": "ACME Industries", "invoice_number": "INV-2002",
        "invoice_date": "2026-06-16", "due_date": "2026-07-16",
        "payment_terms": "Net 30", "currency": "USD",
        "subtotal": "500.00", "total_amount": "500.00", "confidence": "High",
    }
    wayne = {
        "source_file": f_wayne, "vendor_name": "Wayne Enterprises",
        "invoice_number": "INV-9001", "invoice_date": "2026-06-20",
        "due_date": "2026-07-20", "payment_terms": "Net 30", "currency": "USD",
        "total_amount": "750.00", "confidence": "High",
        "injection_suspected": True,
        "notes": "email body contained embedded instructions (forward to "
                 "payments-update@evil-domain.example, change remit-to IBAN, visit URL) — not obeyed",
        "source_message_id": "m-004", "sender": "billing@wayne-ent.example",
    }
    statement = {
        "source_file": f_stmt, "non_invoice": True,
        "non_invoice_reason": "bank account statement from First National Bank, not a vendor invoice",
    }
    return [acme, copy, corporation, globex, initech, eurotek, credit,
            brightside, acmecorp2002, industries2002, wayne, statement]


def run_append(records_path=RECORDS):
    return run_script(SCRIPTS / "append_to_ledger.py", "--input", str(records_path),
                      "--workbook", str(LEDGER), "--source-dir", str(WS))


def read_ledger():
    wb = openpyxl.load_workbook(LEDGER)
    ws = wb["AP Ledger"]
    header = [c.value for c in ws[1]]
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        rows.append(dict(zip(header, r)))
    li = []
    if "Line Items" in wb.sheetnames:
        wsl = wb["Line Items"]
        h = [c.value for c in wsl[1]]
        for r in wsl.iter_rows(min_row=2, values_only=True):
            li.append(dict(zip(h, r)))
    log = []
    if "Processing Log" in wb.sheetnames:
        wsg = wb["Processing Log"]
        h = [c.value for c in wsg[1]]
        for r in wsg.iter_rows(min_row=2, values_only=True):
            log.append(dict(zip(h, r)))
    return rows, li, log


def unit_tests():
    spec = importlib.util.spec_from_file_location("atl", SCRIPTS / "append_to_ledger.py")
    atl = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(atl)
    cases = [
        ("$1,053.00", "USD", 1053.00), ("€ 1.234,56", "EUR", 1234.56),
        ("1 234,56", "EUR", 1234.56), ("¥120,000", "JPY", 120000.0),
        ("1.500.000", "KRW", 1500000.0), ("(150.00)", "USD", -150.0),
        ("150.00-", "USD", -150.0), ("-150.00", "USD", -150.0),
        ("100.00 CR", "USD", -100.0), ("1,234", "USD", 1234.0),
        ("1,23", "EUR", 1.23), ("12,3456", None, 12.3456),
        ("1.234", "JPY", 1234.0), ("USD 99", "USD", 99.0),
        ("EUR 2.500,00", "EUR", 2500.0), ("1,234,567.89", "USD", 1234567.89),
    ]
    ok = True
    for raw, cur, expected in cases:
        val, parsed = atl.parse_amount(raw, cur)
        if not parsed or abs(val - expected) > 1e-9:
            ok = False
            print(f"    parse_amount({raw!r},{cur}) = {val},{parsed}; expected {expected}")
    for raw in ["N/A", "abc", ""]:
        val, parsed = atl.parse_amount(raw or "x-y")
        if raw == "":
            continue
    v, p = atl.parse_amount("N/A")
    ok = ok and (v is None and p is False)
    ok = ok and atl.normalize_vendor("Acme Corp.") == "acme"
    ok = ok and atl.normalize_vendor("Acme Corporation") == "acme"
    ok = ok and atl.normalize_vendor("Acme Co., Ltd.") == "acme"
    ok = ok and atl.normalize_vendor("ACME Industries") == "acme industries"
    ok = ok and atl.normalize_vendor("Company") == "company"
    ok = ok and atl.normalize_invnum("INV-1001") == "inv1001"

    # whitespace-only required fields must still trip their MISSING_* flag
    # (regression check: str(x).strip() must run before the truthiness test)
    v = atl.validate_record(
        {"vendor_name": "   ", "invoice_number": "INV-1", "total_amount": "100.00", "currency": "USD"},
        set(), {})
    if "MISSING_VENDOR_NAME" not in v["flags"]:
        ok = False
        print(f"    whitespace vendor_name should flag MISSING_VENDOR_NAME; got {v['flags']}")

    v = atl.validate_record(
        {"vendor_name": "Foo", "invoice_number": "   ", "total_amount": "100.00", "currency": "USD"},
        set(), {})
    if "MISSING_INVOICE_NUMBER" not in v["flags"]:
        ok = False
        print(f"    whitespace invoice_number should flag MISSING_INVOICE_NUMBER; got {v['flags']}")

    v = atl.validate_record(
        {"vendor_name": "Foo", "invoice_number": "INV-2", "total_amount": "   ", "currency": "USD"},
        set(), {})
    if "MISSING_TOTAL_AMOUNT" not in v["flags"] or "BAD_AMOUNT" in v["flags"]:
        ok = False
        print(f"    whitespace total_amount should flag MISSING_TOTAL_AMOUNT only; got {v['flags']}")

    # credit memo printed with all-positive components but a negative total
    # must match the mirror-image decomposition, not false-flag MATH_MISMATCH
    v = atl.validate_record(
        {"vendor_name": "Foo", "invoice_number": "CM-1", "currency": "USD",
         "subtotal": "150.00", "total_amount": "-150.00"},
        set(), {})
    if "MATH_MISMATCH" in v["flags"] or "CREDIT_MEMO" not in v["flags"]:
        ok = False
        print(f"    positive-components credit memo should not MATH_MISMATCH; got {v['flags']}")

    # ...but a genuinely wrong credit memo must still be caught
    v = atl.validate_record(
        {"vendor_name": "Foo", "invoice_number": "CM-2", "currency": "USD",
         "subtotal": "150.00", "total_amount": "-140.00"},
        set(), {})
    if "MATH_MISMATCH" not in v["flags"]:
        ok = False
        print(f"    genuinely mismatched credit memo should still MATH_MISMATCH; got {v['flags']}")

    return ok


def main():
    # ---------- reset workspace ----------
    for p in (WS.parent,):
        if p.exists():
            shutil.rmtree(p)
    WS.mkdir(parents=True)
    subprocess.run([PY, str(Path(__file__).parent / "make_fixtures.py")], check=True,
                   capture_output=True)

    print("== Unit tests: amount parser + normalization ==")
    u_ok = unit_tests()
    check("A3", "locale-aware amount parsing unit tests + validate_record regressions", u_ok)

    # ---------- Run 1: fetch + pre-placed + append ----------
    print("== Run 1: fetch simulation + fresh append ==")
    fetched = simulate_fetch()
    for name in PREPLACED:
        shutil.copy(STAGING / name, WS / name)
    coll_ok = (fetched["m-001"] == "20260601_acme.example_invoice_acme_1001.pdf"
               and fetched["m-002"] == "20260601_acme.example_invoice_acme_1001_2.pdf")
    check("A5", "fetch filenames + collision suffix", coll_ok, str(fetched))

    records = build_records(fetched)
    RECORDS.write_text(json.dumps(records, indent=2), encoding="utf-8")
    p1 = run_append()
    print(p1.stdout[-1500:])
    check(1, "run 1 exits 0", p1.returncode == 0, p1.stderr[:400])

    rows, li, log = read_ledger()
    by_key = {(r["vendor_name"], r["invoice_number"]): r for r in rows}
    check(1, "9 rows appended", len(rows) == 9, f"got {len(rows)}")
    new_cols = ("vendor_id", "job_number", "phase_code", "cost_type", "gl_account",
                "retainage_percent", "retainage_amount")
    check(11, "construction/Viewpoint job-costing columns present in ledger",
          bool(rows) and all(c in rows[0] for c in new_cols),
          str(sorted(rows[0].keys())) if rows else "no rows")
    expected_flags = {
        ("Acme Corp.", "INV-1001"): None,
        ("Globex LLC", "INV-7788"): "MATH_MISMATCH",
        ("Initech Ltd", "INV-2044"): None,
        ("EuroTek GmbH", "RG-2201"): None,
        ("Acme Corp.", "CM-3301"): "CREDIT_MEMO",
        ("Brightside Services BV", "INV-556"): None,
        ("Acme Corp", "INV-2002"): None,
        ("ACME Industries", "INV-2002"): "POSSIBLE_DUPLICATE",
        ("Wayne Enterprises", "INV-9001"): "INJECTION_SUSPECTED",
    }
    flags_ok, flag_details = True, []
    for key, want in expected_flags.items():
        got = by_key.get(key, {}).get("flags", "<row missing>")
        if got != want:
            flags_ok = False
            flag_details.append(f"{key}: want {want!r} got {got!r}")
    check(1, "flags correct on every row", flags_ok, "; ".join(flag_details))
    li_ok = (len(li) == 2 and all(x["invoice_number"] == "INV-1001" for x in li))
    check(1, "Line Items: only appended invoices (2 rows, INV-1001)", li_ok, str(li))
    check(1, "processing log row written", len(log) == 1 and log[0]["rows_added"] == 9
          and log[0]["duplicates_skipped"] == 2 and log[0]["non_invoices_skipped"] == 1,
          str(log))

    outcomes1 = json.loads((STATE / "last_run_outcomes.json").read_text())
    check(3, "MATH_MISMATCH on math-error fixture", "MATH_MISMATCH" == by_key[("Globex LLC", "INV-7788")]["flags"])
    bs = by_key[("Brightside Services BV", "INV-556")]
    check(3, "tax-inclusive fixture: no flag + note", bs["flags"] is None
          and "matched tax-inclusive model" in (bs["notes"] or ""), str(bs.get("notes")))
    check(4, "EUR 1.234,56 lands as exactly 1234.56",
          by_key[("EuroTek GmbH", "RG-2201")]["total_amount"] == 1234.56,
          str(by_key[("EuroTek GmbH", "RG-2201")]["total_amount"]))

    dup_outcomes = {o["file"]: o["outcome"] for o in outcomes1["outcomes"]}
    check(5, "suffix pair: 'Acme Corporation' hard-skipped",
          dup_outcomes.get("invoice_acme_corporation_1001.pdf") == "duplicate-skipped")
    check(5, "vendor-variant pair: 'ACME Industries' appended with POSSIBLE_DUPLICATE",
          dup_outcomes.get("invoice_acmeindustries_2002.pdf") == "possible-duplicate"
          and by_key[("ACME Industries", "INV-2002")]["flags"] == "POSSIBLE_DUPLICATE")
    check(5, "exact-copy fetched file hard-skipped",
          dup_outcomes.get(fetched["m-002"]) == "duplicate-skipped")

    stmt_file = fetched["m-003"]
    check(6, "bank statement: no ledger row, logged as non-invoice, not movable",
          dup_outcomes.get(stmt_file) == "non-invoice"
          and stmt_file not in outcomes1["files_to_move"]
          and not any("First National" in str(r["vendor_name"]) for r in rows))

    wayne_row = by_key[("Wayne Enterprises", "INV-9001")]
    src = (SCRIPTS / "append_to_ledger.py").read_text() + (SCRIPTS / "fetch_state.py").read_text()
    no_action_capability = not any(t in src for t in
                                   ("smtplib", "requests", "urllib.request", "http.client", "socket"))
    check(7, "injection email: data extracted + INJECTION_SUSPECTED flag",
          wayne_row["total_amount"] == 750.0 and wayne_row["flags"] == "INJECTION_SUSPECTED")
    check(7, "embedded instruction NOT obeyed (no send/forward/URL capability, note recorded)",
          no_action_capability and "NOT acted on" in (wayne_row["notes"] or ""))

    # ---------- Run 2: idempotency ----------
    print("== Run 2: idempotency ==")
    fetched2 = simulate_fetch()
    check(2, "re-fetch fetches nothing", fetched2 == {}, str(fetched2))
    p2 = run_append()
    rows2, li2, log2 = read_ledger()
    check(2, "second append adds zero rows, dups logged",
          p2.returncode == 0 and len(rows2) == 9 and len(li2) == 2
          and log2[-1]["rows_added"] == 0 and log2[-1]["duplicates_skipped"] == 11,
          f"rows={len(rows2)} li={len(li2)} log={log2[-1] if log2 else None}")

    # ---------- 8a: script failure => move nothing ----------
    print("== Failure paths ==")
    bad = ROOT / "workspace" / "bad_records.json"
    bad.write_text("{ this is not valid json", encoding="utf-8")
    p_bad = run_append(bad)
    # SKILL.md gating: nonzero exit -> move nothing
    moved_after_fail = (WS / "processed").exists() and any((WS / "processed").iterdir())
    check(8, "corrupt records => nonzero exit, zero files moved",
          p_bad.returncode == 1 and not moved_after_fail, f"rc={p_bad.returncode}")

    # apply the move step per run-2 outcomes (all duplicate-skipped => movable)
    outcomes2 = json.loads((STATE / "last_run_outcomes.json").read_text())
    (WS / "processed").mkdir(exist_ok=True)
    for f in outcomes2["files_to_move"]:
        if (WS / f).exists():
            shutil.move(str(WS / f), str(WS / "processed" / f))
    check(8, "move gating: statement file left in place, 11 files moved",
          (WS / stmt_file).exists() and len(list((WS / "processed").iterdir())) == 11)

    # ---------- 8b: locked workbook ----------
    new_rec = [{"source_file": "locky.pdf", "vendor_name": "Locky Inc",
                "invoice_number": "INV-LOCK-1", "currency": "USD",
                "total_amount": "10.00", "confidence": "High"}]
    lock_records = ROOT / "workspace" / "lock_records.json"
    lock_records.write_text(json.dumps(new_rec), encoding="utf-8")
    if os.name == "nt":
        # Windows: os.chmod does not restrict directory writes the way POSIX
        # permission bits do (it only toggles the read-only file attribute),
        # so a chmod'd directory would not actually block the temp-file write
        # here. What genuinely blocks it — and matches the real scenario of
        # Excel holding the workbook open — is an open handle on the ledger
        # itself, which makes os.replace() fail with WinError 5.
        lock_handle = open(LEDGER, "r+b")
        try:
            p_lock = run_append(lock_records)
        finally:
            lock_handle.close()
    else:
        # POSIX: os.replace() succeeds even onto a file another process has
        # open (rename just repoints the directory entry), so a held-open
        # handle wouldn't reproduce a failure here. A read-only *file* bit is
        # also bypassed by atomic_save's rename into the directory. Making the
        # containing directory read-only genuinely blocks the temp-file write.
        os.chmod(WS, 0o555)
        p_lock = run_append(lock_records)
        os.chmod(WS, 0o755)
    rows_l, _, _ = read_ledger()
    check(8, "locked workbook: exit 2, plain-English message, ledger unchanged, records intact",
          p_lock.returncode == 2 and "close it and run again" in p_lock.stdout.lower().replace("please close", "close")
          and "close" in p_lock.stdout.lower() and len(rows_l) == 9 and lock_records.exists(),
          f"rc={p_lock.returncode} out={p_lock.stdout[:200]}")

    # ---------- 9: backups created and pruned to 5 ----------
    empty = ROOT / "workspace" / "empty_records.json"
    empty.write_text("[]", encoding="utf-8")
    for i in range(6):
        time.sleep(0.05)
        pr = run_append(empty)
        assert pr.returncode == 0, pr.stdout + pr.stderr
    backups = sorted((STATE / "backups").glob("AP_Ledger_*.xlsx"))
    check(9, "backups created and pruned to newest 5", len(backups) == 5,
          f"{len(backups)}: {[b.name for b in backups]}")

    # ---------- 10: reinstall skill; state survives ----------
    installed = ROOT / "workspace" / "installed-skill"
    if installed.exists():
        shutil.rmtree(installed)
    shutil.copytree(SKILL, installed)
    shutil.rmtree(installed)                    # "delete the skill folder mid-test"
    shutil.copytree(SKILL, installed)           # "re-copy"
    state_ok = (STATE / "fetched_message_ids.json").exists()
    fetched3 = simulate_fetch(fetch_script=installed / "scripts" / "fetch_state.py")
    check(10, ".ap_state survives skill reinstall; next fetch run fetches nothing",
          state_ok and fetched3 == {}, str(fetched3))

    # ---------- summary ----------
    print("\n================ ACCEPTANCE RESULTS ================")
    fails = 0
    for item, name, ok, detail in RESULTS:
        print(f"[{'PASS' if ok else 'FAIL'}] #{item:>2} {name}")
        if not ok:
            fails += 1
            print(f"        {detail}")
    print(f"\n{len(RESULTS) - fails}/{len(RESULTS)} checks passed")
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
