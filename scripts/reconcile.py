#!/usr/bin/env python3
"""Reconcile a purchase register against GSTR-2B.

Usage: python reconcile.py BOOKS GSTR2B [-o report.xlsx] [--tolerance 2]
Inputs: .csv or .xlsx. For .xlsx, every sheet with recognisable headers is read.
Only .xlsx input/output needs openpyxl (pip install openpyxl).
"""
import argparse
import csv
import re
import sys
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from difflib import SequenceMatcher
from pathlib import Path

ZERO = Decimal("0")

ALIASES = {
    "gstin": ["gstin", "gstinofsupplier", "suppliergstin", "partygstin", "vendorgstin", "gstno", "gstinno", "gstinuin"],
    "party": ["party", "partyname", "supplier", "suppliername", "vendor", "vendorname", "tradelegalname", "particulars"],
    "number": ["invoicenumber", "invoiceno", "invno", "billno", "billnumber", "supplierinvoiceno", "notenumber",
               "noteno", "documentnumber", "docno"],
    "date": ["invoicedate", "invdate", "billdate", "supplierinvoicedate", "notedate", "documentdate", "date"],
    "taxable": ["taxablevalue", "taxableamount", "taxableamt", "taxable"],
    "igst": ["igst", "igstamount", "integratedtax"],
    "cgst": ["cgst", "cgstamount", "centraltax"],
    "sgst": ["sgst", "sgstamount", "sgstutgst", "stateuttax", "statetax"],
    "cess": ["cess", "cessamount"],
    "kind": ["doctype", "documenttype", "notetype", "vouchertype"],
    "itc": ["itcavailability", "itcavailable"],
}
LOOKUP = {a: field for field, names in ALIASES.items() for a in names}
REQUIRED = {"gstin", "number", "taxable"}

ACTIONS = {
    "MATCHED": "None. Claim ITC.",
    "VALUE_MISMATCH": "Check the bill, then correct the books or ask the supplier to amend.",
    "PROBABLE_MATCH": "Confirm against the bill that this is the same document.",
    "GSTIN_MISMATCH": "Check which GSTIN is on the bill.",
    "ONLY_IN_BOOKS": "Hold ITC. Ask the supplier whether it was filed.",
    "ONLY_IN_2B": "Find the bill and book it, or confirm it is not yours.",
}


def header_field(cell):
    text = re.sub(r"\(.*?\)", "", str(cell or "").lower())
    return LOOKUP.get(re.sub(r"[^a-z]", "", text))


def find_header(rows):
    """Return (column map, first data row). Handles headers split over two rows."""
    best = ({}, 0)
    for i in range(min(len(rows), 20)):
        for depth in (1, 2):
            cols = {}
            for row in rows[i:i + depth]:
                for c, cell in enumerate(row):
                    field = header_field(cell)
                    if field and field not in cols:
                        cols[field] = c
            if REQUIRED <= set(cols) and len(cols) > len(best[0]):
                best = (cols, i + depth)
    return best


def read_tables(path):
    path = Path(path)
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        import openpyxl
        book = openpyxl.load_workbook(path, data_only=True)
        return [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in book]
    with open(path, newline="", encoding="utf-8-sig") as f:
        return [(path.name, list(csv.reader(f)))]


def money(value):
    if value in (None, ""):
        return ZERO
    text = re.sub(r"[₹,\s]|Rs\.?", "", str(value))
    if text in ("", "-"):
        return ZERO
    if re.fullmatch(r"\(.*\)", text):
        text = "-" + text[1:-1]
    return Decimal(text).quantize(Decimal("0.01"))


def parse_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value or "").strip()
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d", "%d-%b-%Y", "%d-%b-%y", "%d/%m/%y", "%d-%m-%y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def number_key(value):
    """INV-001, inv/1 and INV001 all become INV-1."""
    parts = re.findall(r"[A-Z]+|\d+", str(value).upper())
    return "-".join(p.lstrip("0") or "0" if p.isdigit() else p for p in parts)


def load(path):
    """Return (documents, problems). Lines of one invoice are grouped."""
    groups, problems, seen_table = defaultdict(list), [], False
    for sheet, rows in read_tables(path):
        cols, start = find_header(rows)
        if not cols:
            continue
        seen_table = True
        for n, row in enumerate(rows[start:], start + 1):
            get = lambda f: row[cols[f]] if f in cols and cols[f] < len(row) else None
            if not any(str(c or "").strip() for c in row):
                continue
            where = f"{sheet} row {n}"
            gstin = re.sub(r"\s", "", str(get("gstin") or "")).upper()
            number = str(get("number") or "").strip()
            if not gstin or not number:
                problems.append(f"{where}: no GSTIN or invoice number, not reconciled: "
                                + " | ".join(str(c) for c in row if c not in (None, "")))
                continue
            try:
                line = {f: money(get(f)) for f in ("taxable", "igst", "cgst", "sgst", "cess")}
            except InvalidOperation:
                problems.append(f"{where}: amount is not a number, not reconciled: {number}")
                continue
            kind = "CN" if "credit" in str(get("kind") or "").lower() or line["taxable"] < 0 else "INV"
            line = {k: abs(v) for k, v in line.items()}
            line["tax"] = line["igst"] + line["cgst"] + line["sgst"] + line["cess"]
            line.update(where=where, date=parse_date(get("date")), number=number,
                        party=str(get("party") or "").strip(),
                        blocked=str(get("itc") or "").strip().lower() in ("no", "n"))
            if get("date") and line["date"] is None:
                problems.append(f"{where}: date not understood ({get('date')}), reconciled without it")
            groups[(gstin, number_key(number), kind)].append(line)
    if not seen_table:
        sys.exit(f"{path}: no table found with GSTIN, invoice number and taxable value columns")

    docs = []
    for (gstin, key, kind), lines in groups.items():
        once = {(l["taxable"], l["igst"], l["cgst"], l["sgst"], l["date"]): l for l in lines}.values()
        docs.append({
            "gstin": gstin, "key": key, "kind": kind, "number": lines[0]["number"], "party": lines[0]["party"],
            "date": lines[0]["date"], "where": ", ".join(l["where"] for l in lines),
            "blocked": any(l["blocked"] for l in lines), "repeated": len(once) < len(lines),
            **{f: sum((l[f] for l in lines), ZERO) for f in ("taxable", "igst", "cgst", "sgst", "cess", "tax")},
            "once": {f: sum((l[f] for l in once), ZERO) for f in ("taxable", "igst", "cgst", "sgst", "cess", "tax")},
        })
    return docs, problems


def differences(b, g, tol):
    names = {"taxable": "taxable value", "igst": "IGST", "cgst": "CGST", "sgst": "SGST", "cess": "cess"}
    return [f"{label}: books {b[f]}, 2B {g[f]}" for f, label in names.items() if abs(b[f] - g[f]) > tol]


def similarity(b, g):
    """0..1 score that two numbers of one supplier are the same document.

    Only an equal or digit-swapped serial counts. 2041 and 2042 look alike but are usually
    two different bills, often for the same truckload value.
    """
    if b["date"] and g["date"] and abs((b["date"] - g["date"]).days) > 31:
        return 0.0
    b_nums, g_nums = re.findall(r"\d+", b["key"]), re.findall(r"\d+", g["key"])
    if not b_nums or not g_nums:
        return 0.0
    if b_nums[-1] == g_nums[-1]:
        return 1.0
    return 0.8 if sorted(b_nums[-1]) == sorted(g_nums[-1]) else 0.0


def gstin_typo(b, g):
    """True for the same PAN (another state's registration) or at most two wrong characters."""
    x, y = b["gstin"], g["gstin"]
    return len(x) == len(y) and (x[2:12] == y[2:12] or sum(p != q for p, q in zip(x, y)) <= 2)


def reconcile(books, portal, tol):
    results = []

    def add(status, b, g, notes):
        if b and g:
            if b["repeated"] and differences(b, g, tol) and not differences(b["once"], g, tol):
                notes = [n for n in notes if ": books " not in n]
                notes.append(f"booked more than once ({b['where']}); remove the duplicate")
                b = {**b, **b["once"]}
                if status == "VALUE_MISMATCH":
                    status = "MATCHED"
            if b["date"] and g["date"] and b["date"] != g["date"]:
                notes.append(f"date: books {b['date']:%d-%m-%Y}, 2B {g['date']:%d-%m-%Y}")
        if g and g["blocked"]:
            notes.append("2B marks ITC as not available")
        results.append({"status": status, "books": b, "portal": g, "notes": notes})

    # 1. Same supplier, same number.
    left = {(g["gstin"], g["key"], g["kind"]): g for g in portal}
    open_books = []
    for b in books:
        g = left.pop((b["gstin"], b["key"], b["kind"]), None)
        if g is None:
            open_books.append(b)
            continue
        diff = differences(b, g, tol)
        add("VALUE_MISMATCH" if diff else "MATCHED", b, g, diff)
    open_portal = list(left.values())

    # 2. Same supplier and amounts, similar number. 3. Same number and amounts, other GSTIN.
    def pair(status, eligible, score, note):
        candidates = [(score(b, g), i, j) for i, b in enumerate(open_books) for j, g in enumerate(open_portal)
                      if b["kind"] == g["kind"] and eligible(b, g) and not differences(b, g, tol)]
        used_b, used_g = set(), set()
        for s, i, j in sorted(candidates, key=lambda c: (-c[0], c[1], c[2])):
            if i in used_b or j in used_g:
                continue
            used_b.add(i)
            used_g.add(j)
            add(status, open_books[i], open_portal[j], [note(open_books[i], open_portal[j])])
        open_books[:] = [b for i, b in enumerate(open_books) if i not in used_b]
        open_portal[:] = [g for j, g in enumerate(open_portal) if j not in used_g]

    pair("PROBABLE_MATCH", lambda b, g: b["gstin"] == g["gstin"] and similarity(b, g) > 0, similarity,
         lambda b, g: f"invoice number: books {b['number']}, 2B {g['number']}")
    pair("GSTIN_MISMATCH", lambda b, g: b["key"] == g["key"] and gstin_typo(b, g),
         lambda b, g: SequenceMatcher(None, b["gstin"], g["gstin"]).ratio(),
         lambda b, g: f"GSTIN: books {b['gstin']}, 2B {g['gstin']}")

    for b in open_books:
        add("ONLY_IN_BOOKS", b, None, ["entered more than once in books"] if b["repeated"] else [])
    for g in open_portal:
        add("ONLY_IN_2B", None, g, [])
    order = list(ACTIONS)
    return sorted(results, key=lambda r: order.index(r["status"]))


def signed(doc, field):
    return -doc[field] if doc["kind"] == "CN" else doc[field]


def summary(results, side):
    out = {}
    for status in ACTIONS:
        docs = [r[side] for r in results if r["status"] == status and r[side]]
        out[status] = sum((signed(d, "tax") for d in docs), ZERO)
    return out


HEAD = ["Status", "Supplier", "GSTIN", "Type", "Invoice (books)", "Invoice (2B)", "Taxable (books)", "Taxable (2B)",
        "Tax (books)", "Tax (2B)", "What differs", "Next step", "Books rows"]


def table(results):
    for r in results:
        b, g = r["books"], r["portal"]
        d = b or g
        yield [r["status"], d["party"] or (g or d)["party"], d["gstin"], d["kind"], b["number"] if b else "",
               g["number"] if g else "", signed(b, "taxable") if b else "", signed(g, "taxable") if g else "",
               signed(b, "tax") if b else "", signed(g, "tax") if g else "", "; ".join(r["notes"]),
               ACTIONS[r["status"]], b["where"] if b else ""]


def write_xlsx(path, results, problems):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    counts, bt, gt = Counter(r["status"] for r in results), summary(results, "books"), summary(results, "portal")
    ws.append(["Status", "Documents", "Tax in books", "Tax in 2B", "Next step"])
    for s, action in ACTIONS.items():
        ws.append([s, counts[s], bt[s], gt[s], action])
    ws2 = wb.create_sheet("Details")
    ws2.append(HEAD)
    for row in table(results):
        ws2.append(row)
    ws3 = wb.create_sheet("Rows to check")
    ws3.append(["Problem"])
    for p in problems:
        ws3.append([p])
    for sheet in wb:
        sheet.freeze_panes = "A2"
        for cell in sheet[1]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="DDE7F0")
        for col in sheet.columns:
            sheet.column_dimensions[col[0].column_letter].width = min(60, max(len(str(c.value or "")) for c in col) + 2)
        for row in sheet.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value, Decimal):
                    c.number_format = "#,##0.00"
                elif isinstance(c.value, str) and c.value.startswith("="):
                    c.data_type = "s"
    wb.save(path)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("books")
    ap.add_argument("gstr2b")
    ap.add_argument("-o", "--output", help="write an .xlsx report here")
    ap.add_argument("--tolerance", type=Decimal, default=Decimal("2"), help="rupees allowed per amount (default 2)")
    a = ap.parse_args()
    books, p1 = load(a.books)
    portal, p2 = load(a.gstr2b)
    results = reconcile(books, portal, a.tolerance)
    problems = [f"books, {p}" for p in p1] + [f"2B, {p}" for p in p2]

    counts, bt, gt = Counter(r["status"] for r in results), summary(results, "books"), summary(results, "portal")
    print("| Status | Documents | Tax in books | Tax in 2B |\n|---|---|---|---|")
    for s in ACTIONS:
        print(f"| {s} | {counts[s]} | {bt[s]} | {gt[s]} |")
    print("\n| Status | Supplier | Books | 2B | What differs |\n|---|---|---|---|---|")
    for row in table(results):
        if row[0] != "MATCHED" or row[10]:
            print(f"| {row[0]} | {row[1]} | {row[4]} | {row[5]} | {row[10]} |")
    print("\nRows to check: " + ("none" if not problems else ""))
    for p in problems:
        print(f"- {p}")
    if a.output:
        write_xlsx(a.output, results, problems)
        print(f"\nReport: {a.output}")


if __name__ == "__main__":
    main()
