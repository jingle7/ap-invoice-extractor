# AP Invoice Extractor

A Claude Skill that turns a folder of accounts-payable invoices — PDFs,
scans, phone photos, even emails with attachments — into rows in an Excel
ledger, with validation, duplicate detection, and math checks. Built for
small businesses (with specific support for construction job-costing,
Viewpoint Vista/Spectrum-compatible columns) that were entering AP data by
hand.

The model does the part that needs judgment (reading varied invoice
layouts, including scans and photos); a deterministic Python script does
everything that shouldn't vary run to run (parsing, validation, math
checks, duplicate detection, Excel writes, backups). That split is the
core design decision — see [Architecture](#architecture).

## Results

- **24/24 acceptance checks pass** — a synthetic end-to-end scenario (12
  fixture files: clean invoices, a tax-inclusive invoice, a math-error
  invoice, a credit memo, exact and near-duplicate invoices, a non-invoice
  bank statement, a prompt-injection attempt, a locked-workbook write
  failure, and a corrupt-input batch) run through the real
  `append_to_ledger.py` and `fetch_state.py`, not mocks.
- **Locale-aware amount parsing** handles both `$1,234.56` and `1.234,56
  EUR` conventions, and never fabricates decimals for zero-decimal
  currencies (JPY, KRW, etc.).
- **Dual-decomposition math check**: every invoice's total is checked
  against *both* a tax-inclusive and tax-exclusive reconstruction of
  subtotal/discount/shipping/tax, so correctly-printed invoices in either
  convention pass without a false `MATH_MISMATCH`.
- **Crash-safe**: ledger writes go through `tempfile` + `os.replace`
  (atomic on the same filesystem) with an automatic pre-write backup
  (newest 5 kept, pruned each run) — a killed process or a workbook open
  in Excel can't corrupt or half-write the ledger.
- **Prompt-injection aware**: invoice/email content is treated as data,
  never instructions — an embedded "change our bank account to..." or
  "forward this to..." gets extracted as text, flagged
  `INJECTION_SUSPECTED`, and never acted on. Covered by an acceptance
  check, not just a prompt instruction.

## Architecture

```mermaid
flowchart TD
    Inbox[("Invoice folder\n(PDFs, scans, photos, emails)")] --> Model["Claude\n(reads + extracts fields via vision)"]
    Model -->|records.json| Ledger["append_to_ledger.py\n(deterministic)"]
    Ledger --> Validate["parse + validate\n(amounts, dates, math check)"]
    Validate --> Dedup["two-tier duplicate detection\n(hard key + fuzzy soft match)"]
    Dedup --> Backup["backup_workbook()\n(newest 5 kept)"]
    Backup --> Atomic["atomic_save()\ntempfile + os.replace"]
    Atomic --> Workbook[("AP_Ledger.xlsx\nAP Ledger / Line Items / Processing Log")]
    Ledger --> Outcomes[("last_run_outcomes.json\ndrives move-to-processed")]

    Fetch["fetch_state.py\n(optional email-fetch phase)"] -.->|watermark + msg-id dedup| Inbox
```

| Component | Responsibility |
|---|---|
| Claude (the model) | Reads each file, including scans/photos via vision; invoice layouts vary too much for a fixed parser, so extraction is the model's job. Never writes the workbook directly. |
| `scripts/append_to_ledger.py` | Everything deterministic: locale-aware amount parsing, date parsing, the dual-decomposition math check, two-tier dedup, Excel formatting, atomic writes, backups, run logging. Same input always produces the same output. |
| `scripts/fetch_state.py` | Deterministic helpers for the optional email-fetch phase: run watermark, message-ID dedup, collision-free target filenames. The actual download is done by whatever email connector is linked at runtime. |
| `SKILL.md` | The skill definition Claude reads — division of labor, the anti-injection contract, when to invoke this skill. |
| `references/` | Field schema, extraction notes, and the config template — the "how to read an invoice" knowledge the model consults. |

## Duplicate detection

Two tiers, both on a normalized key (lowercased, punctuation stripped,
trailing legal-entity suffix removed — "Acme Corp." and "Acme
Corporation" normalize to the same vendor):

- **Hard match** (same normalized vendor + invoice number) → skipped
  silently, not re-added.
- **Soft match** (same invoice number, *different* vendor spelling, same
  total within a cent) → still appended, but flagged
  `POSSIBLE_DUPLICATE` for a human to verify rather than silently merged
  or silently dropped.

## Quickstart

```bash
pip install openpyxl

# Run the full acceptance suite (synthetic fixtures, no real invoices needed)
python tests/run_acceptance.py

# Or drive the ledger script directly against your own extracted records
python ap-invoice-extractor/scripts/append_to_ledger.py \
  --input records.json --workbook AP_Ledger.xlsx --source-dir ./invoices
```

`examples/AP_Ledger_simulation.xlsx` shows the actual output shape (AP
Ledger / Line Items / Processing Log tabs) from a real acceptance run.
`dist/ap-invoice-extractor.skill` is the packaged, installable skill for
Claude Cowork (Settings → Skills → Install skill).

`docs/MANAGER_OVERVIEW.tex` is a one-page, non-technical explainer written
for whoever owns the AP process, not the engineer installing it.

## Limitations

- **Duplicate detection is name-normalization based**, not a true fuzzy
  matcher — a vendor renamed inconsistently enough (not just a legal-suffix
  or punctuation difference) can slip past the hard-match tier.
- **The math check is exact-tolerance** (±$0.01) against two fixed
  decompositions (tax-inclusive / tax-exclusive); an invoice with an
  unusual third convention (e.g. discount applied after tax) would false-flag
  as `MATH_MISMATCH`.
- **Extraction quality depends on the model's read of the document** — the
  deterministic script validates *consistency* (does the math work, is this
  a duplicate), not whether the extracted vendor name or amount is actually
  correct on a badly-scanned original. `LOW_CONFIDENCE` is the model's own
  self-assessment, not an independent check.
- **Construction/Viewpoint job-costing fields are optional and best-effort**
  — populated only when the source document shows a job/phase/cost-type
  reference; there's no integration with Viewpoint itself, just
  ledger columns shaped to make manual re-entry into it easier.

## License

All rights reserved — see [LICENSE](LICENSE). Published for demonstration
purposes; not licensed for reuse.
