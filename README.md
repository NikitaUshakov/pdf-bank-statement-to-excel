# PDF Bank Statement → Excel Converter

Extracts transaction tables from PDF bank statements and writes a clean,
normalized `.xlsx` (Date, Description, Debit, Credit, Balance).

Built with `pdfplumber` for table detection and `openpyxl` for the output
workbook — no external services, runs fully offline.

## Usage

```bash
pip install -r requirements.txt
python converter.py input.pdf output.xlsx
```

## How it works

- `pdfplumber` extracts every table on every page of the PDF.
- Header cells are matched against common bank-statement column names
  (`Date`/`Transaction Date`, `Description`/`Details`, `Debit`/`Withdrawal`,
  `Credit`/`Deposit`, `Amount`, `Balance`/`Running Balance`) so it isn't
  tied to one bank's exact wording.
- Amounts are normalized: commas stripped, `(123.45)` parenthetical negatives
  converted to `-123.45`, currency symbols removed.
- A single `Amount` column (instead of separate Debit/Credit) is split into
  the two columns automatically based on sign.
- Rows without a valid date in the first column are skipped, which filters
  out subtotal/footer rows that leak into extracted tables.

## Extending to new bank layouts

Add any additional header spellings your bank uses to `COLUMN_MAP` in
`converter.py` — no other code changes needed. For statements where
`pdfplumber`'s default table detection misses rows (e.g. borderless
layouts), pass custom `table_settings` to `page.extract_tables()`.

## Packaging as a standalone .exe

```bash
pip install pyinstaller
pyinstaller --onefile converter.py
```

Produces `dist/converter.exe` — wire it up behind your web upload endpoint
as a subprocess call, or wrap `parse_statement`/`write_xlsx` directly in a
REST handler for streaming responses instead of a temp file.

## Tests

```bash
pip install -r requirements.txt
pip install pytest
python make_sample_pdf.py   # regenerates the synthetic test PDF
pytest -q
```

`make_sample_pdf.py` generates `sample_statement.pdf`, a synthetic
multi-row statement (used both as a live demo input and as test fixture),
so the test suite runs without needing a real bank statement.
