# Excel Reconcile Lite

## Reconcile Two CSV Ledgers Offline in Seconds — Zero Excel VLOOKUP Headaches, Zero Cloud Uploads

Comparing a bank or payment-processor export against your order ledger line by line is slow, and one
missed row can throw off a whole month of books. **Excel Reconcile Lite** is a tiny, free command-line
tool that compares two CSV files on a key column (order ID, invoice number, …) and an amount column,
then tells you exactly **what matches, what differs (and by how much), what is missing on each side,
and which IDs appear more than once**.

- 🔒 **100% local & private** — no network calls, no accounts, no telemetry; your ledgers never leave your computer
- 📦 **Zero dependencies** — Python 3.8+ standard library only, nothing to `pip install`
- 🧮 **Exact `Decimal` math** — no floating-point rounding surprises, optional `--tolerance` for cent-level differences
- 🧽 **Optional `--clean`** — trims spaces, ignores key case, and understands `$89.50`, `1,050.75` and `(20.00)`
- 🧾 **Export-friendly** — discrepancy CSV (`--out`) and machine-readable `--json`

> This is the free, open-source lite edition from **Jess Dev Tools**. The full toolkit with Excel
> `.xlsx` support, styled Excel reports, batch merging and more is linked at the bottom.

## Quick Start

```bash
git clone https://github.com/jessjcccc-cloud/excel-reconcile-lite.git
cd excel-reconcile-lite
python3 reconcile_lite.py --left sample_left.csv --right sample_right.csv --clean
```

On Windows use `python` instead of `python3` if needed. No installation step is required.

### Reconcile your own files

```bash
# Same column names on both sides
python3 reconcile_lite.py --left bank_export.csv --right ledger.csv --key order_id --amount amount --clean

# Different column names on each side
python3 reconcile_lite.py --left payouts.csv --right invoices.csv \
    --left-key "Transaction ID" --right-key "Invoice No" \
    --left-amount "Gross" --right-amount "Amount" --clean

# Allow a 1-cent difference to count as a match
python3 reconcile_lite.py --left a.csv --right b.csv --tolerance 0.01 --clean

# Export discrepancies to CSV, or print JSON
python3 reconcile_lite.py --left a.csv --right b.csv --clean --out discrepancies.csv
python3 reconcile_lite.py --left a.csv --right b.csv --clean --json > result.json
```

If `--key` / `--amount` are omitted, the columns are auto-detected from the headers both files share
(preferring `order_id` and `amount`).

| Option | Description |
| --- | --- |
| `--left PATH`, `--right PATH` | The two CSV files to compare (required) |
| `--key NAME` | Key column on both sides (default: auto-detect). Column letters like `C` also work |
| `--amount NAME` | Amount column on both sides (default: auto-detect) |
| `--left-key`, `--right-key` | Key column per side when the names differ |
| `--left-amount`, `--right-amount` | Amount column per side when the names differ |
| `--tolerance N` | Allowed absolute difference to still count as a match (default `0`) |
| `--clean` | Normalize keys (trim, collapse spaces, ignore case) and amounts (`$`, currency codes, thousands separators, parentheses = negative) |
| `--out PATH` | Write discrepancies to a CSV file (`--include-matches` adds matched keys too) |
| `--json` | Print JSON instead of the table |
| `--preview N` | Max discrepancy rows shown in the terminal (default 15) |

Comma, semicolon, tab and pipe delimiters are detected automatically. Rows with an empty key
(e.g. a totals row) are skipped and counted in the summary.

## Example Output

Real output of `python3 reconcile_lite.py --left sample_left.csv --right sample_right.csv --clean --out diff.csv`
(the samples are a payment-processor export vs. an order ledger with planted discrepancies):

```text
==============================================================================
  EXCEL RECONCILE LITE v1.0.0  -  Two-CSV Reconciliation (offline)
==============================================================================
  Left  : sample_left.csv  (10 rows, key 'order_id', amount 'amount')
  Right : sample_right.csv  (9 rows, key 'order_id', amount 'amount')
  Clean : on   |   Tolerance: 0

SUMMARY
  Exact matches                         6
  Amount mismatches                     1
  Left only (missing in right)          1
  Right only (missing in left)          1
  Duplicate keys                        1
  Left total                            1636.60
  Right total                           1641.50
  Net difference (left - right)           -4.90

DISCREPANCIES (4)
  Status           Key                  Left        Right         Diff  Rows L/R
  ------------------------------------------------------------------------------
  AMOUNT_MISMATCH  ORD-1004           210.00       199.00        11.00  1/1
  LEFT_ONLY        ORD-1006            33.10                            1/0
  DUPLICATE        ORD-1008            30.00        15.00        15.00  2/1
  RIGHT_ONLY       ORD-1007                         64.00               0/1

Discrepancy CSV written: diff.csv (4 rows)
```

`diff.csv`:

```csv
status,key,left_amount,right_amount,difference,left_rows,right_rows,left_row_numbers,right_row_numbers
AMOUNT_MISMATCH,ORD-1004,210.00,199.00,11.00,1,1,5,5
LEFT_ONLY,ORD-1006,33.10,,,1,0,7,
DUPLICATE,ORD-1008,30.00,15.00,15.00,2,1,8 9,8
RIGHT_ONLY,ORD-1007,,64.00,,0,1,,7
```

Status meanings:

| Status | Meaning |
| --- | --- |
| `MATCH` | Key found on both sides and amounts equal (within `--tolerance`) |
| `AMOUNT_MISMATCH` | Key found on both sides, amounts differ; `difference` = left − right |
| `LEFT_ONLY` | In the left file, missing from the right file |
| `RIGHT_ONLY` | In the right file, missing from the left file |
| `DUPLICATE` | The key appears more than once in at least one file — review manually |

## Free Lite vs. Full Version ($19)

| Feature | Excel Reconcile Lite (free) | Excel Reconciliation & Cleaning Automation Toolkit ($19) |
| --- | --- | --- |
| Input files | One pair of **CSV** files | Any two **`.xlsx` or `.csv`** files (CSV/Excel mix supported) |
| Match key | One key column (different names per side allowed) | One column **or a composite key** (e.g. Date + Account); left/right columns can differ |
| Duplicate keys on one side | Flagged as `DUPLICATE` for manual review | **Summed automatically** before comparing, with a row count |
| Amount formats | Plain numbers; with `--clean`: `$`, currency codes, commas, `(negatives)` | `1,200.00`, `$4.50`, `(20.00)` and trailing minus handled automatically |
| CSV quirks | UTF-8, auto-detected delimiter | UTF-8 / GBK encodings, comma / semicolon / tab delimiters, title rows above the header |
| Report | Terminal summary + discrepancy **CSV** + JSON | **Styled 4-tab Excel report** (Summary, Mismatches, Only_in_Left, Only_in_Right with full original rows) |
| Batch merging & cleaning | — | **Batch Folder Merger & Cleaner**: merges many .xlsx/.csv files into one clean master sheet, removes blanks/duplicates, keeps leading zeros, adds `Source_File` |
| Google Sheets | — | **Daily Auto-Rollover Apps Script** (new daily tab, balance carry-forward, edit timestamps) |
| Ease of use | Command line | Double-click **Windows (.bat) and Mac (.command) launchers**, drop-2-files-in-`input` mode, interactive column picker, `config.json` |
| Price | Free (MIT) | $19 one-time |

## Tests

```bash
python3 -m unittest discover -s tests -v
```

The suite checks the sample reconciliation counts, exact mismatch deltas, tolerance matching,
cleaning/normalization of keys and amounts, duplicate detection, different column names per side,
semicolon delimiters, error handling, discrepancy CSV export, `--json` and CLI execution.

## Upgrade to the Full Toolkit

If you work with **Excel `.xlsx` files**, need composite keys, automatic summing of split payments,
a **styled Excel reconciliation report**, folder-wide merging and cleaning, or double-click launchers,
the full toolkit does all of that locally:

**➡️ [Excel Reconciliation & Cleaning Automation Toolkit — $19 on Shoppex](https://jess-dev-tools.myshoppex.io/product/excel-reconciliation-cleaning-automation-toolkit)**

- Instant download after checkout
- One-time $19 payment, no subscription
- Crypto checkout supported: **BTC / LTC / SOL / USDT — no KYC**

## Compare: Free Lite vs. Pro vs. All-Access Mega Bundle

| Tier | What You Get | Price (One-Time) | Link |
| --- | --- | --- | --- |
| **Free Lite (This Repo)** | Single-file CSV diff & basic reconciliation CLI (MIT) | $0 | GitHub |
| **Excel Reconciliation Pro Suite** | Multi-sheet `.xlsx` audit, fuzzy matching, styled Excel + HTML reports, double-click launchers | $19 | [Get on Shoppex](https://jess-dev-tools.myshoppex.io/product/excel-reconciliation-cleaning-automation-toolkit) |
| **10-in-1 Python Automation Bundle** | All 10 offline Python finance, PDF, crypto & e-com suites (Value $227, Save 65%) | $79 | [Get on Shoppex](https://jess-dev-tools.myshoppex.io/product/all-access-8-in-1-offline-python-automation-bundle-v1-0-save-57-value-183) |
| **All-Access Complete Mega Bundle v2.0** | Every offline Python suite + 5 n8n workflows + AI Coding + Shorts Studio + 1099-DA/DAC8 (Value $397, Save 68%) | $129 | [Get on Shoppex](https://jess-dev-tools.myshoppex.io/product/all-access-complete-mega-bundle-v2-0-every-offline-tool-n8n-workflow-129-value-397-save-68) |

## Disclaimer

This tool compares the files you provide and is **not accounting advice**. Always review the results
before using them for bookkeeping.

## License

[MIT](LICENSE) © 2026 Jess Dev Tools
