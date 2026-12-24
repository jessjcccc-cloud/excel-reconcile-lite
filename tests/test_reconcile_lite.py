"""Tests for Excel Reconcile Lite. Run: python3 -m unittest discover -s tests -v"""
import csv
import json
import os
import subprocess
import sys
import tempfile
import unittest
from decimal import Decimal

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

import reconcile_lite as rl  # noqa: E402

LEFT = os.path.join(ROOT, "sample_left.csv")
RIGHT = os.path.join(ROOT, "sample_right.csv")
SCRIPT = os.path.join(ROOT, "reconcile_lite.py")


def by_key(results):
    return {r["key"].strip().upper(): r for r in results}


class TempCsvMixin:
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = self._tmp.name

    def tearDown(self):
        self._tmp.cleanup()

    def write(self, name, text):
        path = os.path.join(self.tmp, name)
        with open(path, "w", encoding="utf-8", newline="") as fh:
            fh.write(text)
        return path

    def run_cli(self, *args):
        return subprocess.run([sys.executable, SCRIPT, *args], capture_output=True, text=True, cwd=ROOT)


class TestSampleReconciliation(unittest.TestCase):
    def test_clean_sample_counts(self):
        s, res = rl.reconcile(LEFT, RIGHT, clean=True)
        self.assertEqual(s["matched"], 6)
        self.assertEqual(s["amount_mismatches"], 1)
        self.assertEqual(s["left_only"], 1)
        self.assertEqual(s["right_only"], 1)
        self.assertEqual(s["duplicate_keys"], 1)
        self.assertEqual(s["left_rows"], 10)
        self.assertEqual(s["right_rows"], 9)

    def test_exact_mismatch_delta(self):
        _, res = rl.reconcile(LEFT, RIGHT, clean=True)
        r = by_key(res)["ORD-1004"]
        self.assertEqual(r["status"], rl.MISMATCH)
        self.assertEqual(r["left_amount"], Decimal("210.00"))
        self.assertEqual(r["right_amount"], Decimal("199.00"))
        self.assertEqual(r["difference"], Decimal("11.00"))

    def test_missing_rows_both_sides(self):
        _, res = rl.reconcile(LEFT, RIGHT, clean=True)
        k = by_key(res)
        self.assertEqual(k["ORD-1006"]["status"], rl.LEFT_ONLY)
        self.assertIsNone(k["ORD-1006"]["right_amount"])
        self.assertEqual(k["ORD-1007"]["status"], rl.RIGHT_ONLY)
        self.assertIsNone(k["ORD-1007"]["left_amount"])

    def test_duplicate_detection(self):
        _, res = rl.reconcile(LEFT, RIGHT, clean=True)
        r = by_key(res)["ORD-1008"]
        self.assertEqual(r["status"], rl.DUPLICATE)
        self.assertEqual(r["left_rows"], 2)
        self.assertEqual(r["right_rows"], 1)
        self.assertEqual(r["left_amount"], Decimal("30.00"))
        self.assertEqual(r["left_row_numbers"], [8, 9])

    def test_totals_use_decimal(self):
        s, _ = rl.reconcile(LEFT, RIGHT, clean=True)
        self.assertEqual(s["left_total"], Decimal("1636.60"))
        self.assertEqual(s["right_total"], Decimal("1641.50"))
        self.assertEqual(s["net_difference"], Decimal("-4.90"))
        self.assertEqual(s["mismatch_abs_total"], Decimal("11.00"))

    def test_without_clean_dirty_data_is_flagged(self):
        s, res = rl.reconcile(LEFT, RIGHT, clean=False)
        self.assertEqual(len(s["left_unreadable_amounts"]), 3)
        pairs = {(r["status"], r["key"]) for r in res}
        # surrounding spaces and case differences prevent matching without --clean
        self.assertIn((rl.LEFT_ONLY, "ORD-1003"), pairs)
        self.assertIn((rl.RIGHT_ONLY, "ORD-1003"), pairs)
        self.assertIn((rl.LEFT_ONLY, "ORD-1002"), pairs)
        self.assertIn((rl.RIGHT_ONLY, "ord-1002"), pairs)


class TestCleaningAndParsing(unittest.TestCase):
    def test_amount_formats(self):
        cases = {"$1,234.50": "1234.50", "USD 20": "20", "(20.00)": "-20.00", "15.00-": "-15.00",
                 "\u00a0 7.25 ": "7.25", "\u20ac99.99": "99.99", "-3.5": "-3.5"}
        for raw, expected in cases.items():
            self.assertEqual(rl.parse_amount(raw, True), Decimal(expected), raw)
        self.assertIsNone(rl.parse_amount("", True))
        self.assertIsNone(rl.parse_amount("abc", True))
        self.assertIsNone(rl.parse_amount("$5.00", False))
        self.assertEqual(rl.parse_amount("5.00", False), Decimal("5.00"))

    def test_key_cleaning(self):
        self.assertEqual(rl.clean_key("  ORD-1  ", True), "ord-1")
        self.assertEqual(rl.clean_key("\u00a0ORD  1", True), "ord 1")
        self.assertEqual(rl.clean_key("  ORD-1  ", False), "  ORD-1  ")

    def test_negative_parentheses_match(self):
        _, res = rl.reconcile(LEFT, RIGHT, clean=True)
        r = by_key(res)["ORD-1011"]
        self.assertEqual(r["status"], rl.MATCH)
        self.assertEqual(r["left_amount"], Decimal("-20.00"))


class TestToleranceAndColumns(TempCsvMixin, unittest.TestCase):
    def test_tolerance(self):
        left = self.write("l.csv", "order_id,amount\nA1,100.00\nA2,50.00\n")
        right = self.write("r.csv", "order_id,amount\nA1,100.01\nA2,50.02\n")
        s, _ = rl.reconcile(left, right, tolerance="0")
        self.assertEqual((s["matched"], s["amount_mismatches"]), (0, 2))
        s, _ = rl.reconcile(left, right, tolerance="0.01")
        self.assertEqual((s["matched"], s["amount_mismatches"]), (1, 1))
        s, _ = rl.reconcile(left, right, tolerance="0.02")
        self.assertEqual((s["matched"], s["amount_mismatches"]), (2, 0))

    def test_decimal_precision_no_float_drift(self):
        left = self.write("l.csv", "order_id,amount\nA1,0.10\nA1x,0.20\n")
        right = self.write("r.csv", "order_id,amount\nA1,0.30\nA1x,0.20\n")
        _, res = rl.reconcile(left, right)
        k = by_key(res)
        self.assertEqual(k["A1"]["difference"], Decimal("-0.20"))
        self.assertEqual(k["A1X"]["status"], rl.MATCH)

    def test_different_column_names_per_side(self):
        left = self.write("l.csv", "Invoice No,Gross Amount\nINV-1,10\nINV-2,20\n")
        right = self.write("r.csv", "Ref,Total\nINV-1,10\nINV-2,25\n")
        s, _ = rl.reconcile(left, right, left_key="Invoice No", right_key="Ref",
                            left_amount="Gross Amount", right_amount="Total")
        self.assertEqual((s["matched"], s["amount_mismatches"]), (1, 1))

    def test_auto_detect_key(self):
        left = self.write("l.csv", "name,order_id,amount\nx,K1,1\n")
        right = self.write("r.csv", "order_id,amount,note\nK1,1,ok\n")
        s, _ = rl.reconcile(left, right)
        self.assertEqual(s["left_key_column"], "order_id")
        self.assertEqual(s["matched"], 1)

    def test_semicolon_delimiter(self):
        left = self.write("l.csv", "order_id;amount\nK1;1.5\nK2;2\n")
        right = self.write("r.csv", "order_id;amount\nK1;1.5\nK2;3\n")
        s, _ = rl.reconcile(left, right)
        self.assertEqual((s["matched"], s["amount_mismatches"]), (1, 1))

    def test_blank_key_rows_skipped(self):
        left = self.write("l.csv", "order_id,amount\nK1,1\n,999\n\n")
        right = self.write("r.csv", "order_id,amount\nK1,1\n")
        s, _ = rl.reconcile(left, right)
        self.assertEqual(s["left_blank_keys_skipped"], 1)
        self.assertEqual(s["matched"], 1)

    def test_errors(self):
        with self.assertRaises(rl.ReconcileError):
            rl.reconcile(os.path.join(self.tmp, "nope.csv"), RIGHT)
        bad = self.write("bad.csv", "foo,bar\n1,2\n")
        with self.assertRaises(rl.ReconcileError):
            rl.reconcile(bad, RIGHT, key="order_id")
        empty = self.write("empty.csv", "")
        with self.assertRaises(rl.ReconcileError):
            rl.reconcile(empty, RIGHT)
        with self.assertRaises(rl.ReconcileError):
            rl.reconcile(LEFT, RIGHT, tolerance="abc")


class TestCli(TempCsvMixin, unittest.TestCase):
    def test_cli_summary(self):
        p = self.run_cli("--left", "sample_left.csv", "--right", "sample_right.csv", "--clean")
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertIn("Exact matches                         6", p.stdout)
        self.assertIn("AMOUNT_MISMATCH  ORD-1004", p.stdout)
        self.assertIn("DUPLICATE        ORD-1008", p.stdout)

    def test_cli_out_csv(self):
        out = os.path.join(self.tmp, "diff.csv")
        p = self.run_cli("--left", LEFT, "--right", RIGHT, "--clean", "--out", out)
        self.assertEqual(p.returncode, 0, p.stderr)
        with open(out, encoding="utf-8-sig", newline="") as fh:
            rows = list(csv.DictReader(fh))
        self.assertEqual(len(rows), 4)
        self.assertEqual([r["status"] for r in rows],
                         ["AMOUNT_MISMATCH", "LEFT_ONLY", "DUPLICATE", "RIGHT_ONLY"])
        self.assertEqual(rows[0]["difference"], "11.00")
        out2 = os.path.join(self.tmp, "all.csv")
        self.run_cli("--left", LEFT, "--right", RIGHT, "--clean", "--out", out2, "--include-matches")
        with open(out2, encoding="utf-8-sig", newline="") as fh:
            self.assertEqual(len(list(csv.DictReader(fh))), 10)

    def test_cli_json(self):
        p = self.run_cli("--left", LEFT, "--right", RIGHT, "--clean", "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        data = json.loads(p.stdout)
        self.assertEqual(data["matched"], 6)
        self.assertEqual(data["net_difference"], "-4.90")
        self.assertEqual(len(data["results"]), 10)

    def test_cli_error_exit_code(self):
        p = self.run_cli("--left", "missing.csv", "--right", RIGHT)
        self.assertEqual(p.returncode, 2)
        self.assertIn("File not found", p.stderr)
        p = self.run_cli("--right", RIGHT)
        self.assertNotEqual(p.returncode, 0)

    def test_cli_help_and_version(self):
        self.assertEqual(self.run_cli("--help").returncode, 0)
        p = self.run_cli("--version")
        self.assertEqual(p.returncode, 0)
        self.assertIn(rl.__version__, p.stdout)


if __name__ == "__main__":
    unittest.main()
