#!/usr/bin/env python3
"""Excel Reconcile Lite - offline two-file CSV reconciliation (standard library only).

Compares two CSV ledgers on a key column and an amount column and reports
exact matches, amount mismatches (with the exact difference), rows missing on
either side, and duplicate keys. Nothing is uploaded anywhere.

Copyright (c) 2026 Jess Dev Tools. MIT License.
"""
from __future__ import annotations

import argparse
import csv
import io
import json
import re
import sys
from collections import OrderedDict
from decimal import Decimal, InvalidOperation

__version__ = "1.0.0"

MATCH = "MATCH"
MISMATCH = "AMOUNT_MISMATCH"
LEFT_ONLY = "LEFT_ONLY"
RIGHT_ONLY = "RIGHT_ONLY"
DUPLICATE = "DUPLICATE"

DIFF_COLUMNS = [
    "status", "key", "left_amount", "right_amount", "difference",
    "left_rows", "right_rows", "left_row_numbers", "right_row_numbers",
]

KEY_HINTS = ["order_id", "order id", "invoice_no", "invoice no", "invoice", "id",
             "transaction_id", "transaction id", "reference", "ref", "key"]
AMOUNT_HINTS = ["amount", "gross amount", "total", "value", "net amount", "paid"]

CURRENCY_WORDS = re.compile(r"(?i)\b(usd|eur|gbp|myr|aud|cad|sgd|hkd|cny|rm)\b")


class ReconcileError(Exception):
    """User-facing error (bad file, missing column, ...)."""


# ----------------------------------------------------------------- helpers
def norm_header(name):
    return re.sub(r"\s+", " ", (name or "").replace("\ufeff", "").replace("\u00a0", " ")).strip().lower()


def clean_key(value, clean):
    value = (value or "").replace("\u00a0", " ")
    if clean:
        value = re.sub(r"\s+", " ", value).strip().casefold()
    return value


def parse_amount(raw, clean):
    """Return Decimal or None when the cell is empty / not a number."""
    text = (raw or "").replace("\u00a0", " ").strip()
    if text == "":
        return None
    negative = False
    if clean:
        text = CURRENCY_WORDS.sub("", text)
        text = re.sub(r"[$\u20ac\u00a3\u00a5\u20b9]", "", text)
        text = text.replace(",", "").replace(" ", "")
        if text.startswith("(") and text.endswith(")"):
            negative, text = True, text[1:-1]
        if text.endswith("-"):
            negative, text = True, text[:-1]
    try:
        value = Decimal(text)
    except InvalidOperation:
        return None
    if not value.is_finite():
        return None
    return -value if negative else value


def fmt(value):
    if value is None:
        return ""
    return format(value.quantize(Decimal("0.01")) if value == value.quantize(Decimal("0.01")) else value, "f")


def read_csv(path):
    try:
        with open(path, "r", encoding="utf-8-sig", newline="") as fh:
            text = fh.read()
    except FileNotFoundError:
        raise ReconcileError("File not found: %s" % path)
    except UnicodeDecodeError:
        with open(path, "r", encoding="latin-1", newline="") as fh:
            text = fh.read()
    except OSError as exc:
        raise ReconcileError("Cannot read %s: %s" % (path, exc))
    if not text.strip():
        raise ReconcileError("File is empty: %s" % path)
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    rows = [r for r in csv.reader(io.StringIO(text), dialect)]
    rows = [r for r in rows if any((c or "").strip() for c in r)]
    if not rows:
        raise ReconcileError("No data rows in %s" % path)
    return rows[0], rows[1:]


def find_column(header, wanted, side):
    target = norm_header(wanted)
    for i, h in enumerate(header):
        if norm_header(h) == target:
            return i
    if wanted.strip().isalpha() and len(wanted.strip()) <= 2:  # column letter, e.g. C
        idx = 0
        for ch in wanted.strip().upper():
            idx = idx * 26 + (ord(ch) - 64)
        if 1 <= idx <= len(header):
            return idx - 1
    raise ReconcileError("Column '%s' not found in %s file. Available columns: %s"
                         % (wanted, side, ", ".join(header)))


def auto_pick(left_header, right_header, hints, what):
    left_norm = {norm_header(h) for h in left_header}
    right_norm = {norm_header(h) for h in right_header}
    common = left_norm & right_norm
    for hint in hints:
        if hint in common:
            return hint
    for name in common:
        if any(hint in name for hint in hints):
            return name
    raise ReconcileError("Could not auto-detect the %s column. Common columns: %s. "
                         "Please pass --%s <column>." % (what, ", ".join(sorted(common)) or "(none)", what))


def load_side(path, key_col, amount_col, clean, side):
    header, rows = read_csv(path)
    k = find_column(header, key_col, side)
    a = find_column(header, amount_col, side)
    groups = OrderedDict()
    blank_keys = 0
    bad_amounts = []
    for n, row in enumerate(rows, start=2):  # line number in file (header = 1)
        raw_key = row[k] if k < len(row) else ""
        key = clean_key(raw_key, clean)
        if key.strip() == "":
            blank_keys += 1
            continue
        raw_amt = row[a] if a < len(row) else ""
        amt = parse_amount(raw_amt, clean)
        if amt is None:
            bad_amounts.append((n, raw_amt))
            amt = Decimal("0")
        g = groups.setdefault(key, {"display": (raw_key or "").strip(), "amounts": [], "rows": []})
        g["amounts"].append(amt)
        g["rows"].append(n)
    return {"path": path, "header": header, "groups": groups, "rows": len(rows),
            "blank_keys": blank_keys, "bad_amounts": bad_amounts,
            "key_col": header[k], "amount_col": header[a]}


# ----------------------------------------------------------------- core
def reconcile(left_path, right_path, key=None, amount=None, tolerance="0", clean=False,
              left_key=None, right_key=None, left_amount=None, right_amount=None):
    try:
        tol = Decimal(str(tolerance))
    except InvalidOperation:
        raise ReconcileError("Invalid --tolerance value: %s" % tolerance)
    if tol < 0:
        raise ReconcileError("--tolerance must be zero or positive")

    lh, _ = read_csv(left_path)
    rh, _ = read_csv(right_path)
    lk = left_key or key or auto_pick(lh, rh, KEY_HINTS, "key")
    rk = right_key or key or lk
    la = left_amount or amount or auto_pick(lh, rh, AMOUNT_HINTS, "amount")
    ra = right_amount or amount or la

    left = load_side(left_path, lk, la, clean, "left")
    right = load_side(right_path, rk, ra, clean, "right")

    results = []
    keys = list(left["groups"].keys()) + [k for k in right["groups"] if k not in left["groups"]]
    for key_ in keys:
        lg = left["groups"].get(key_)
        rg = right["groups"].get(key_)
        lamt = sum(lg["amounts"], Decimal("0")) if lg else None
        ramt = sum(rg["amounts"], Decimal("0")) if rg else None
        lcount = len(lg["rows"]) if lg else 0
        rcount = len(rg["rows"]) if rg else 0
        if lcount > 1 or rcount > 1:
            status = DUPLICATE
        elif lg and rg:
            status = MATCH if abs(lamt - ramt) <= tol else MISMATCH
        elif lg:
            status = LEFT_ONLY
        else:
            status = RIGHT_ONLY
        diff = (lamt - ramt) if (lamt is not None and ramt is not None) else None
        results.append({
            "status": status,
            "key": (lg or rg)["display"],
            "left_amount": lamt, "right_amount": ramt, "difference": diff,
            "left_rows": lcount, "right_rows": rcount,
            "left_row_numbers": lg["rows"] if lg else [],
            "right_row_numbers": rg["rows"] if rg else [],
        })

    counts = {s: sum(1 for r in results if r["status"] == s)
              for s in (MATCH, MISMATCH, LEFT_ONLY, RIGHT_ONLY, DUPLICATE)}
    left_total = sum((sum(g["amounts"], Decimal("0")) for g in left["groups"].values()), Decimal("0"))
    right_total = sum((sum(g["amounts"], Decimal("0")) for g in right["groups"].values()), Decimal("0"))
    mismatch_total = sum((abs(r["difference"]) for r in results if r["status"] == MISMATCH), Decimal("0"))
    summary = {
        "left_file": left_path, "right_file": right_path,
        "left_key_column": left["key_col"], "right_key_column": right["key_col"],
        "left_amount_column": left["amount_col"], "right_amount_column": right["amount_col"],
        "tolerance": str(tol), "clean": bool(clean),
        "left_rows": left["rows"], "right_rows": right["rows"],
        "left_keys": len(left["groups"]), "right_keys": len(right["groups"]),
        "matched": counts[MATCH], "amount_mismatches": counts[MISMATCH],
        "left_only": counts[LEFT_ONLY], "right_only": counts[RIGHT_ONLY],
        "duplicate_keys": counts[DUPLICATE],
        "left_total": left_total, "right_total": right_total,
        "net_difference": left_total - right_total,
        "mismatch_abs_total": mismatch_total,
        "left_blank_keys_skipped": left["blank_keys"], "right_blank_keys_skipped": right["blank_keys"],
        "left_unreadable_amounts": [{"row": n, "value": v} for n, v in left["bad_amounts"]],
        "right_unreadable_amounts": [{"row": n, "value": v} for n, v in right["bad_amounts"]],
    }
    return summary, results


def discrepancies(results):
    return [r for r in results if r["status"] != MATCH]


def write_diff_csv(path, results, include_matches=False):
    rows = results if include_matches else discrepancies(results)
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(DIFF_COLUMNS)
        for r in rows:
            w.writerow([r["status"], r["key"], fmt(r["left_amount"]), fmt(r["right_amount"]),
                        fmt(r["difference"]), r["left_rows"], r["right_rows"],
                        " ".join(map(str, r["left_row_numbers"])),
                        " ".join(map(str, r["right_row_numbers"]))])
    return len(rows)


def to_json(summary, results):
    def conv(v):
        return fmt(v) if isinstance(v, Decimal) else v
    out = {k: conv(v) for k, v in summary.items()}
    out["results"] = [{k: conv(v) for k, v in r.items()} for r in results]
    return json.dumps(out, indent=2, ensure_ascii=False)


def render(summary, results, preview=15):
    line = "=" * 78
    out = [line, "  EXCEL RECONCILE LITE v%s  -  Two-CSV Reconciliation (offline)" % __version__, line]
    out.append("  Left  : %s  (%d rows, key '%s', amount '%s')" % (
        summary["left_file"], summary["left_rows"], summary["left_key_column"], summary["left_amount_column"]))
    out.append("  Right : %s  (%d rows, key '%s', amount '%s')" % (
        summary["right_file"], summary["right_rows"], summary["right_key_column"], summary["right_amount_column"]))
    out.append("  Clean : %s   |   Tolerance: %s" % ("on" if summary["clean"] else "off", summary["tolerance"]))
    out.append("")
    out.append("SUMMARY")
    rows = [
        ("Exact matches", summary["matched"]),
        ("Amount mismatches", summary["amount_mismatches"]),
        ("Left only (missing in right)", summary["left_only"]),
        ("Right only (missing in left)", summary["right_only"]),
        ("Duplicate keys", summary["duplicate_keys"]),
    ]
    for label, n in rows:
        out.append("  %-32s %6d" % (label, n))
    out.append("  %-32s %12s" % ("Left total", fmt(summary["left_total"])))
    out.append("  %-32s %12s" % ("Right total", fmt(summary["right_total"])))
    out.append("  %-32s %12s" % ("Net difference (left - right)", fmt(summary["net_difference"])))
    for side in ("left", "right"):
        if summary[side + "_blank_keys_skipped"]:
            out.append("  Note: skipped %d %s row(s) with an empty key" % (summary[side + "_blank_keys_skipped"], side))
        for bad in summary[side + "_unreadable_amounts"]:
            out.append("  Warning: %s row %d has an unreadable amount %r (counted as 0%s)" % (
                side, bad["row"], bad["value"], "" if summary["clean"] else "; try --clean"))
    out.append("")
    disc = discrepancies(results)
    out.append("DISCREPANCIES (%d)" % len(disc))
    if not disc:
        out.append("  None - both files reconcile.")
    else:
        hdr = "  %-16s %-12s %12s %12s %12s  %s" % ("Status", "Key", "Left", "Right", "Diff", "Rows L/R")
        out.append(hdr)
        out.append("  " + "-" * (len(hdr) - 2))
        for r in disc[:preview]:
            out.append("  %-16s %-12s %12s %12s %12s  %d/%d" % (
                r["status"], r["key"][:12], fmt(r["left_amount"]), fmt(r["right_amount"]),
                fmt(r["difference"]), r["left_rows"], r["right_rows"]))
        if len(disc) > preview:
            out.append("  ... %d more (use --out to export all)" % (len(disc) - preview))
    return "\n".join(out)


# ----------------------------------------------------------------- CLI
def build_parser():
    p = argparse.ArgumentParser(
        prog="reconcile_lite.py",
        description="Reconcile two CSV ledgers offline on a key column and an amount column.")
    p.add_argument("--left", required=True, help="left CSV file (e.g. bank / payment export)")
    p.add_argument("--right", required=True, help="right CSV file (e.g. order / invoice ledger)")
    p.add_argument("--key", help="key column on both sides (default: auto-detect, prefers 'order_id')")
    p.add_argument("--amount", help="amount column on both sides (default: auto-detect, prefers 'amount')")
    p.add_argument("--left-key", help="key column in the left file if named differently")
    p.add_argument("--right-key", help="key column in the right file if named differently")
    p.add_argument("--left-amount", help="amount column in the left file if named differently")
    p.add_argument("--right-amount", help="amount column in the right file if named differently")
    p.add_argument("--tolerance", default="0", help="allowed absolute amount difference (default 0)")
    p.add_argument("--clean", action="store_true",
                   help="normalize keys (trim spaces, ignore case) and amounts ($, commas, (negatives))")
    p.add_argument("--out", help="write discrepancies to this CSV file")
    p.add_argument("--include-matches", action="store_true", help="also write matched keys to --out")
    p.add_argument("--json", action="store_true", help="print machine-readable JSON instead of the table")
    p.add_argument("--preview", type=int, default=15, help="max discrepancy rows shown (default 15)")
    p.add_argument("--version", action="version", version="%(prog)s " + __version__)
    return p


def main(argv=None):
    args = build_parser().parse_args(argv)
    try:
        summary, results = reconcile(
            args.left, args.right, key=args.key, amount=args.amount, tolerance=args.tolerance,
            clean=args.clean, left_key=args.left_key, right_key=args.right_key,
            left_amount=args.left_amount, right_amount=args.right_amount)
        written = None
        if args.out:
            written = write_diff_csv(args.out, results, args.include_matches)
    except ReconcileError as exc:
        print("Error: %s" % exc, file=sys.stderr)
        return 2
    if args.json:
        print(to_json(summary, results))
    else:
        print(render(summary, results, max(args.preview, 0)))
        if written is not None:
            print("\nDiscrepancy CSV written: %s (%d rows)" % (args.out, written))
    return 0


if __name__ == "__main__":
    sys.exit(main())
