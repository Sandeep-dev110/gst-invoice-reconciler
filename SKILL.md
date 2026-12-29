---
name: gst-invoice-reconciler
description: Reconciles an Indian purchase register against GSTR-2B and lists matched, mismatched and missing invoices with the ITC involved. Use when someone shares purchase data and a GSTR-2B file, or asks why their ITC does not match, which suppliers have not filed, or for a 2B reconciliation. Not for GSTR-1 or sales, filing returns, or deciding whether ITC is legally eligible.
---

# GST invoice reconciler

Compare what the business booked with what its suppliers reported, then say what to do about each difference.

## 1. Get the inputs

You need two files for the same period, each `.csv` or `.xlsx`:

- Purchase register, with supplier GSTIN, invoice number and taxable value. Date and IGST, CGST, SGST and cess columns make the result better.
- GSTR-2B, as downloaded from the GST portal or in the same kind of table.

If one is missing, ask for it. If the periods differ, say so before running.

## 2. Run the script

From this skill's folder:

```
python scripts/reconcile.py BOOKS GSTR2B -o report.xlsx
```

Reading or writing `.xlsx` needs `pip install openpyxl`. Amounts may differ by ₹2; change that with `--tolerance` only if the user asks.

Use the script's numbers. Do not match invoices or add up tax yourself. If the script cannot find the columns, copy the file, rename the headers in the copy, and tell the user which ones you renamed.

## 3. Check before you report

- Read "Rows to check". A total row is fine to ignore. Tell the user about any other row there, because it was left out or read without its date.
- `PROBABLE_MATCH` and `GSTIN_MISMATCH` are suggestions. Show both values and ask the user to check the bill. Never call them matched.
- If most invoices are unmatched, suspect the wrong month or the wrong file before blaming suppliers.

## 4. Report

Reply in the user's language, in this order:

1. One line with the tax that matched and the tax on hold (`ONLY_IN_BOOKS`).
2. The status table from the script.
3. What to do, largest tax first: supplier, invoice, what differs, next step.
4. The path of the Excel report.

For `ONLY_IN_BOOKS`, offer to draft a short message asking the supplier to check their GSTR-1. Do not send it.

## Limits

- Never edit the user's original files.
- A match means the two records agree. It does not mean the ITC is legally claimable. Send eligibility questions to their CA.
- An invoice missing from this month's 2B may appear in a later month if the supplier files late. Say "not in this 2B", not "not filed".
- Files contain GSTINs and party names. Do not upload them anywhere or put them in examples.
