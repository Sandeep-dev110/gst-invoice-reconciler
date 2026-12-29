"""Fresh cases, separate from examples/. Run: python tests/test_reconcile.py"""
import csv
import sys
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import reconcile as r  # noqa: E402

HEAD = ["GSTIN", "Invoice No", "Date", "Taxable", "IGST", "CGST", "SGST", "Doc Type"]
A, B = "06AAAAA0000A1Z0", "06BBBBB0000B1Z0"


def row(gstin, number, taxable, tax, day="10-11-2026", kind=""):
    return [gstin, number, day, str(taxable), "", str(tax), str(tax), kind]


class Cases(unittest.TestCase):
    def run_case(self, books, portal, tol="2"):
        with tempfile.TemporaryDirectory() as tmp:
            docs = []
            for name, rows in (("b.csv", books), ("g.csv", portal)):
                path = Path(tmp, name)
                with open(path, "w", newline="") as f:
                    csv.writer(f).writerows([HEAD] + rows)
                docs.append(r.load(path))
            results = r.reconcile(docs[0][0], docs[1][0], Decimal(tol))
            return [x["status"] for x in results], results, docs[0][1] + docs[1][1]

    def test_two_rate_invoice_is_added_up(self):
        s, _, _ = self.run_case([row(A, "7", 1000, 25), row(A, "7", 500, 45)], [row(A, "7", 1500, 70)])
        self.assertEqual(s, ["MATCHED"])

    def test_two_identical_truckloads_are_not_a_duplicate(self):
        s, x, _ = self.run_case([row(A, "7", 1000, 25)] * 2, [row(A, "7", 2000, 50)])
        self.assertEqual((s, x[0]["notes"]), (["MATCHED"], []))

    def test_double_booking_is_named(self):
        s, x, _ = self.run_case([row(A, "7", 1000, 25)] * 2, [row(A, "7", 1000, 25)])
        self.assertEqual(s, ["MATCHED"])
        self.assertIn("more than once", x[0]["notes"][0])

    def test_neighbouring_bills_with_equal_amounts_stay_apart(self):
        # Same supplier, same truckload value, consecutive bills: different documents.
        s, _, _ = self.run_case([row(A, "DSC/2041", 1000, 25)], [row(A, "DSC/2042", 1000, 25)])
        self.assertEqual(s, ["ONLY_IN_BOOKS", "ONLY_IN_2B"])

    def test_same_last_number_far_apart_in_time_stays_apart(self):
        s, _, _ = self.run_case([row(A, "APR/5", 1000, 25, "05-04-2026")], [row(A, "NOV/5", 1000, 25, "20-11-2026")])
        self.assertEqual(s, ["ONLY_IN_BOOKS", "ONLY_IN_2B"])

    def test_swapped_digits_are_a_probable_match(self):
        s, _, _ = self.run_case([row(A, "DSC/2014", 1370, 34.25)], [row(A, "DSC/2041", 1370, 34.25)])
        self.assertEqual(s, ["PROBABLE_MATCH"])

    def test_credit_note_signs(self):
        s, x, _ = self.run_case([row(A, "CN1", -1000, -25)], [row(A, "CN1", 1000, 25, kind="Credit Note")])
        self.assertEqual(s, ["MATCHED"])
        self.assertEqual(r.summary(x, "books")["MATCHED"], Decimal("-50.00"))

    def test_credit_note_never_matches_invoice(self):
        s, _, _ = self.run_case([row(A, "9", 1000, 25)], [row(A, "9", 1000, 25, kind="Credit Note")])
        self.assertEqual(s, ["ONLY_IN_BOOKS", "ONLY_IN_2B"])

    def test_common_number_of_two_suppliers_is_not_a_gstin_typo(self):
        s, _, _ = self.run_case([row(A, "1", 1000, 25)], [row(B, "1", 1000, 25)])
        self.assertEqual(s, ["ONLY_IN_BOOKS", "ONLY_IN_2B"])

    def test_gstin_typo(self):
        s, _, _ = self.run_case([row(A, "1", 1000, 25)], [row("06AAAAA0000A1Z9", "1", 1000, 25)])
        self.assertEqual(s, ["GSTIN_MISMATCH"])

    def test_wrong_tax_head_is_a_mismatch(self):
        igst = [A, "3", "10-11-2026", "1000", "50", "", "", ""]
        s, _, _ = self.run_case([row(A, "3", 1000, 25)], [igst])
        self.assertEqual(s, ["VALUE_MISMATCH"])

    def test_bad_rows_are_reported_not_dropped(self):
        s, _, p = self.run_case([row(A, "1", "abc", 25), row("", "2", 100, 5)], [row(A, "1", 1000, 25)])
        self.assertEqual((s, len(p)), (["ONLY_IN_2B"], 2))

    def test_portal_style_two_row_header(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as tmp:
            wb = openpyxl.Workbook()
            wb.active.append(["Read me"])
            ws = wb.create_sheet("B2B")
            ws.append(["Taxable inward supplies received from registered persons"])
            ws.append([])
            ws.append(["GSTIN of supplier", "Trade/Legal name", "Invoice Details", None, None, None,
                       "Taxable Value (₹)", "Tax Amount", None, None, None])
            ws.append([None, None, "Invoice number", "Invoice type", "Invoice Date", "Invoice Value(₹)", None,
                       "Integrated Tax(₹)", "Central Tax(₹)", "State/UT Tax(₹)", "Cess(₹)"])
            ws.append([A, "DEMO", "D/1", "Regular", "03/11/2026", 1050, 1000, 0, 25, 25, 0])
            path = Path(tmp, "2b.xlsx")
            wb.save(path)
            docs, problems = r.load(path)
        self.assertEqual((len(docs), problems), (1, []))
        self.assertEqual((docs[0]["taxable"], docs[0]["tax"], docs[0]["key"]), (Decimal("1000.00"), Decimal("50.00"), "D-1"))


if __name__ == "__main__":
    unittest.main()
