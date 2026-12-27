import csv
import sys
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import qb_to_iris as q

SAMPLE = ROOT / "examples" / "sample_tb.csv"
CLIENT = ROOT / "examples" / "sample_client_codes.csv"


class Tests(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.dir.cleanup)
        self.out = Path(self.dir.name) / "out.csv"

    def tb(self, body):
        p = Path(self.dir.name) / "tb.csv"
        p.write_text('Test Ltd\nTrial Balance\n"As of 31 Mar, 2026"\n\nAccount,Debit,Credit\n' + body)
        return p

    def test_sample_matches_expected_and_nets_to_zero(self):
        self.assertEqual(q.main([str(SAMPLE), "--codes", str(CLIENT), "--out", str(self.out)]), 0)
        got = list(csv.reader(open(self.out)))
        self.assertEqual(got, list(csv.reader(open(ROOT / "examples" / "sample_output.csv"))))
        self.assertEqual(sum(Decimal(r[2]) for r in got[1:] if r[2]), 0)

    def test_missing_code_stops_and_writes_nothing(self):
        self.assertEqual(q.main([str(SAMPLE), "--out", str(self.out)]), 1)
        self.assertFalse(self.out.exists())

    def test_out_of_balance_stops(self):
        with self.assertRaisesRegex(q.TBError, "out by 1.00"):
            q.parse_tb(self.tb("Sales,,100\nCurrent Account,101,\n"))

    def test_unreadable_amount_stops(self):
        with self.assertRaisesRegex(q.TBError, "can't read"):
            q.parse_tb(self.tb("Sales,,abc\n"))

    def test_brackets_are_negative(self):
        self.assertEqual(q.money("(1,234.50)", "x"), Decimal("-1234.50"))

    def test_xlsx_reads_the_same_as_csv(self):
        try:
            import openpyxl
        except ImportError:
            self.skipTest("openpyxl not installed")
        wb = openpyxl.Workbook()
        for row in csv.reader(open(SAMPLE)):
            wb.active.append(row)
        p = Path(self.dir.name) / "tb.xlsx"
        wb.save(p)
        self.assertEqual(q.parse_tb(p), q.parse_tb(SAMPLE))


if __name__ == "__main__":
    unittest.main()
