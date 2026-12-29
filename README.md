# GST Invoice Reconciler

An AI skill that compares a purchase register with GSTR-2B, finds the invoices that don't agree, and says what to do about each one. It is for Indian businesses and accountants who do this by hand every month.

It works in tools that read `SKILL.md` and can run Python. The matching is done by a script, so the numbers don't depend on the AI model.

## Example

All names, GSTINs and amounts here are made up.

**Input.** The [purchase register](examples/purchase_register.csv) and [GSTR-2B](examples/gstr2b.csv) describe the same month differently:

| Purchase register | GSTR-2B | Problem |
|---|---|---|
| `DSC/001`, 03-11-2026, 1,20,000.00 | `DSC/1`, 03/11/2026, 120000.00 | Same bill, written differently |
| `27` | `DSC/26-27/27` | Short number in the books |
| `SPW/118`, entered twice | `SPW/118` | Booked twice |
| `SPW/125`, 32,500 | `SPW/125`, 35,200 | Digits swapped in the amount |
| `MT/77`, GSTIN ending `Z0` | `MT/77`, GSTIN ending `Z9` | GSTIN typo |
| `TCT-2114` | not there | ITC of ₹17,640 on hold |

**Output.** [Full text](examples/output.md). Add `-o report.xlsx` to get the same thing as an Excel file.

| Status | Documents | Tax in books | Tax in 2B |
|---|---|---|---|
| MATCHED | 5 | 58454.52 | 58454.50 |
| VALUE_MISMATCH | 1 | 5850.00 | 6336.00 |
| PROBABLE_MATCH | 1 | 3200.00 | 3200.00 |
| GSTIN_MISMATCH | 1 | 900.00 | 900.00 |
| ONLY_IN_BOOKS | 1 | 17640.00 | 0 |
| ONLY_IN_2B | 1 | 0 | 4860.00 |

A bill booked twice is counted once in this table and flagged in the details.

## Install

For Claude Code, copy this folder to `~/.claude/skills/gst-invoice-reconciler`, restart, and type `/gst-invoice-reconciler`. For another tool, add the folder the way that tool installs skills.

You need Python 3. For Excel files, also run `pip install openpyxl`.

To run it without an AI tool:

```
python scripts/reconcile.py examples/purchase_register.csv examples/gstr2b.csv -o report.xlsx
```

## What testing changed

The first version handled the example above, then failed 3 of 13 fresh cases. All three were false matches:

| What went wrong | Rule now |
|---|---|
| Bills 2041 and 2042 for the same amount were paired | The serial must be equal or have swapped digits |
| Bill 5 from April was paired with bill 5 from November | Dates must be within 31 days |
| Bill 1 from two different suppliers was called a GSTIN typo | At most two characters may differ, or the PAN must be the same |

All 13 pass now: `python tests/test_reconcile.py` (needs openpyxl).

## Limits

- It has been tested on made-up data, including a table laid out like the portal's two-row header, but not yet on a real GSTR-2B download.
- A match means the two records agree, not that the ITC is legally claimable. Ask your CA about eligibility.
- Don't commit real purchase data to a public repo.

Suggestions are welcome. Open an issue with a made-up example of the case that went wrong.
