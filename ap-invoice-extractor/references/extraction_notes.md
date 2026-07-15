# Extraction notes — tricky cases

## Credit memos
Negative documents ("Credit Memo", "Credit Note", "CM-...") get a **negative**
`total_amount` — copy it with a leading minus or parentheses exactly as shown.
The script adds the informational CREDIT_MEMO flag. Do not skip them; they
belong in the ledger.

## Multi-invoice PDFs
One record per invoice, even when a single PDF contains several. All records
share the same `source_file`. The file only moves to `processed/` if every one
of its records was added or duplicate-skipped.

## Statements vs invoices
An **invoice** bills for specific goods/services and has an invoice number and
a total due. A **statement** summarizes account activity across invoices; a
**receipt** confirms payment already made; a **PO** is the buyer's order; a
**remittance advice** announces a payment. Only invoices (and credit memos)
get extracted. Everything else → `non_invoice: true` with a reason.

## Tax-inclusive totals (VAT-style)
Many EU/UK invoices show a total that already includes VAT, with the VAT
amount broken out informationally ("Total £480.00 incl. VAT £80.00").
Copy `subtotal`, `tax_amount`, and `total_amount` exactly as printed and set
`"tax_inclusive": true`. The script tests both decompositions:

- exclusive: `subtotal − discount + shipping + tax = total`
- inclusive: `subtotal − discount + shipping = total`

Either passing means no flag (the inclusive match is noted in `notes`).
Only when neither fits within $0.01 does the row get MATH_MISMATCH.

## Foreign currency and amount formats
Copy amounts exactly as printed — `"1.234,56"`, `"1 234,56"`, `"¥120,000"` —
and set the ISO 4217 `currency`. The script's parser handles locale:

- Both `.` and `,` present → the rightmost is the decimal separator.
- One separator: 2 trailing digits → decimal; 3 trailing digits → thousands.
- Zero-decimal currencies (JPY, KRW, VND, CLP, ISK, …): a separator followed
  by 3 digits is always grouping — decimals are never invented.
- Negatives: parentheses, leading/trailing minus, or trailing "CR".

**Known limitation:** 3-decimal currencies (KWD, BHD, OMR) are ambiguous under
these rules — `1.234 KWD` is parsed as one thousand two hundred thirty-four,
not 1.234 dinars. If you extract such an invoice, spell the value out in
`notes` and set `confidence` to Low so a human verifies it.

## Vendor-name normalization for duplicates (fixed list)
Duplicate detection strips these trailing legal-entity suffixes after
lowercasing, removing punctuation, and collapsing whitespace:

`inc, incorporated, llc, ltd, limited, corp, corporation, co, company, gmbh,
sa, srl, bv, plc`

So "Acme Corp." and "Acme Corporation" are the same vendor for dedup purposes.
There is deliberately **no fuzzy matching** — "ACME Industries" is a different
vendor, and a same-number/same-amount invoice from it is appended with the
POSSIBLE_DUPLICATE flag rather than dropped.

## Ambiguous dates
`03/04/2026` from a US vendor is March 4; from a UK/EU vendor it is April 3.
Choose the vendor-locale-consistent reading and record the assumption in
`notes`.

## Poor scans
Extract what is legible, set `confidence: "Low"` (the script flags
LOW_CONFIDENCE), and describe the illegible parts in `notes`. Never guess an
amount — omit it instead.

## Construction job-costing fields (Viewpoint Vista/Spectrum)
Construction AP invoices are frequently coded to a specific job rather than a
plain GL account. Fill `job_number`, `phase_code`, `cost_type`, `gl_account`
**only when the document itself (or its referenced PO) states them explicitly**
— e.g. a subcontractor invoice headed "Job: 2024-118 / Phase: 03-100", or a
buyer-stamped coding block on a scanned/approved invoice. Never infer or guess
a job/phase from vendor type alone; leave the field blank so the AP clerk codes
it during Viewpoint entry rather than have a wrong guess silently posted to the
wrong job. `po_number`, if present, is often the best clue a job exists — say
so in `notes` even if you can't read the job number itself.

## Retainage (construction holdbacks)
General contractor and subcontractor invoices commonly withhold a percentage
of each pay application until project completion, e.g. "Retainage 10%: -
$500.00" or "Less Retainage Held ($1,200.00)". Copy the printed percentage
into `retainage_percent` and the printed dollar amount into `retainage_amount`
(both optional; omit whichever isn't shown). Set `total_amount` to whatever
the document itself labels as the total/amount due for this invoice, and if
the document separately shows a smaller amount actually payable now (net of
retainage), put that in `amount_due` too. Do not subtract retainage yourself —
copy both figures faithfully and let the numbers speak for themselves; the
script does not include retainage in its math check, so no flag is raised
either way — note the split in `notes` if it seems relevant for the reviewer.
