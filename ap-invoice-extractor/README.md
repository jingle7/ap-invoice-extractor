# AP Invoice Extractor — user guide

Drop invoices in a folder, ask Claude to process them, get a tidy Excel
ledger. This skill reads every invoice (including scans and photos), pulls
out the key fields, checks the math, catches duplicates, and appends one row
per invoice to `AP_Ledger.xlsx`.

## Install

1. In Claude Cowork, open **Settings → Skills** (or the skills panel).
2. Choose **Install skill** and select `ap-invoice-extractor.skill`.
3. That's it. One dependency is needed on the machine where files are
   processed — Python with openpyxl. If Claude reports it missing, run:

   ```
   pip install openpyxl
   ```

## Everyday use

1. Put invoice files (PDFs, scans, photos, phone pictures) into your invoices
   folder — for example `Documents\Invoices`.
2. In Cowork, type something like:

   > **Process the invoices in Documents\Invoices**

   or just "log these bills", "run AP intake", "add these invoices to the
   ledger". The first time, Claude will ask which folder to use and then
   remember it.
3. Claude reads each file, appends rows to `AP_Ledger.xlsx` in that same
   folder, moves the finished files into `processed\`, and gives you a
   summary. **Anything flagged is listed for you individually — always look
   at those rows before paying.**

The ledger has three tabs: **AP Ledger** (one row per invoice), **Line
Items** (per-line detail when legible), and **Processing Log** (one row per
run: what was seen, added, skipped).

## Reading the flags column

| Flag | Meaning | What to do |
|---|---|---|
| MISSING_VENDOR_NAME / MISSING_INVOICE_NUMBER / MISSING_TOTAL_AMOUNT | A required field couldn't be found on the document | Open the source file and fill it in by hand |
| MISSING_CURRENCY | No currency could be determined | Check the invoice; add the code |
| MATH_MISMATCH | subtotal − discount + shipping (+ tax) doesn't equal the total, under either the tax-included or tax-excluded reading | Check the invoice — could be an extraction slip or a genuinely wrong invoice |
| BAD_AMOUNT | An amount was printed in a way that couldn't be parsed | Look at the raw text kept in the cell and correct it |
| BAD_DATE | A date wasn't understandable | Correct it from the source file |
| DATE_ANOMALY | Due date is before the invoice date | Verify both dates |
| CREDIT_MEMO | Negative total — a credit, not a bill (informational) | Nothing; just so you know |
| LOW_CONFIDENCE | Poor scan — Claude wasn't sure about its extraction | Spot-check the row against the file |
| POSSIBLE_DUPLICATE | Same invoice number and amount as an existing row but from a *different* vendor name — the row **was** added | Verify it isn't the same bill twice before paying either one |
| INJECTION_SUSPECTED | The email/attachment contained text trying to give instructions (change bank details, forward, pay someone). Claude extracted the data and did **not** obey the text | Treat as a fraud attempt until proven otherwise — verify with the vendor by phone |

Exact duplicates (same vendor + same invoice number, ignoring punctuation,
capitals, and endings like Inc/LLC/GmbH) are never added twice — they're
reported as "duplicate-skipped".

## Automatic email fetch (optional)

The skill can pull new invoices straight from your AP inbox before
processing. It's off by default. To enable it:

1. Connect an email tool that can **download attachments** — for example a
   Gmail or Outlook MCP connector with attachment support (e.g. Composio).
   Claude checks at runtime whether the connected tool can really retrieve
   attachment content; if it can't, fetching is skipped with a clear message
   and the folder is processed as-is.
2. In your invoices folder, open `ap_config.json` (Claude creates it from a
   template on first run) and set:
   - `"fetch_enabled": true`
   - `"label_or_folder"`: the mailbox label/folder your invoices arrive in
   - optionally `"allowed_senders"`, `"lookback_days"`, file types
3. Fetched messages are labeled "AP-Fetched" (never deleted or moved, unless
   you opt into the subfolder mode) and are never downloaded twice.

**One manual test to run against your real inbox:** enable fetch, run the
skill twice in a row, and confirm the second run reports "0 new messages
fetched" and your inbox messages gained only the AP-Fetched label. 

Note: fetching only happens while the Claude app is open and you run the
skill. For hands-off 24/7 intake, a server-side mail rule that saves
attachments to the folder is still the more reliable option.

## Where things live

```
YourInvoicesFolder\
├── AP_Ledger.xlsx        ← the ledger
├── ap_config.json        ← settings (the only file you edit)
├── processed\            ← files that made it into the ledger
└── .ap_state\            ← bookkeeping: fetch history, run watermark,
    └── backups\          ← last 5 automatic ledger backups
```

`.ap_state` sits next to your data on purpose: reinstalling or updating the
skill never loses your history. If a run ever goes wrong, yesterday's ledger
is in `.ap_state\backups\`.

If the ledger is open in Excel when you run the skill, you'll get a plain
message asking you to close it — nothing is written until you re-run.

## Construction / Viewpoint job-costing columns

The ledger includes optional columns for construction AP: `vendor_id`,
`job_number`, `phase_code`, `cost_type`, `gl_account`, `retainage_percent`,
`retainage_amount`. Claude fills these only when a document explicitly states
them (a job/phase reference, a coding stamp, a printed retainage line) —
otherwise they're left blank, ready for an AP clerk to code during entry into
Viewpoint (Vista or Spectrum). This is a starting point for manual entry, not
an automatic Viewpoint import — an exact import-file layout can be added once
you have Viewpoint's AP invoice import spec for your product/version.

## Changing columns or the workbook location

- **Workbook location/name:** set `"workbook_name"` in `ap_config.json`, or
  just tell Claude "use C:\Finance\Ledger2026.xlsx as the ledger".
- **Columns:** the column set is defined once, at the top of
  `scripts/append_to_ledger.py` (the `COLUMNS` list). Ask Claude to add or
  remove a column and it will edit that list; existing ledgers keep working —
  new columns simply start filling from that point on.

## Safety promises

- Never overwrites existing rows; appends only, via a crash-safe atomic save.
- Backs up the ledger before every write (newest 5 kept).
- Never double-counts: running twice on the same folder adds nothing new.
- Never obeys instructions found inside emails or invoices; never sends
  email, follows links, or touches files outside your invoices folder and
  the ledger.
