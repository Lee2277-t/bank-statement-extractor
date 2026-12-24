# Bank Statement Extractor

[中文说明](README.md) · **English** · [Releases](https://github.com/Lee2277-t/bank-statement-extractor/releases/latest)

100% offline Windows desktop tool that scans bank statement PDFs (single files or nested folders), extracts account name, account number (preserving leading zeros), bank name, currency, statement period, last transaction date, and ending balance, and exports a ready-to-use Excel roster compatible with [bank-confirmation-tool](https://github.com/Lee2277-t/bank-confirmation-tool).

## Features

- **Batch PDF scanning**: Recursive folder scan supporting landscape/rotated pages, ascending/descending ledgers, multi-account PDFs, and single-page multi-account balance summaries.
- **Balance cross-checks**: Combines running-balance chain checks, column positioning, closing-balance labels, and summary table parsing; flags zero-transaction statements carrying opening balances for review.
- **Editable review grid**: Double-click to fix fields or batch-rename accounts; review/error rows are color-coded with clear reasons.
- **Direct Excel export**: Outputs `发函整理` and `扫描汇总` sheets aligned with `bank-confirmation-tool` (account numbers forced to text format `@`, balances formatted `#,##0.00`).
- **Wide bank coverage**: Rules for 60+ major Chinese and foreign banks, plus automatic header extraction for unlisted local banks.

## Quick Start

- **Windows EXE**: Download from [Releases](https://github.com/Lee2277-t/bank-statement-extractor/releases/latest) and run locally.
- **From source (Windows, Python 3.11+)**:

```powershell
python -m pip install -r requirements.txt
```

## License

[MIT](LICENSE) © 2026 LeeConstantine
