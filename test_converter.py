import os
import subprocess
import sys

from openpyxl import load_workbook

from converter import parse_statement, write_xlsx

HERE = os.path.dirname(__file__)
SAMPLE_PDF = os.path.join(HERE, "sample_statement.pdf")


def _ensure_sample_pdf():
    if not os.path.exists(SAMPLE_PDF):
        subprocess.run([sys.executable, os.path.join(HERE, "make_sample_pdf.py")], cwd=HERE, check=True)


def test_parse_statement_extracts_all_rows():
    _ensure_sample_pdf()
    transactions = parse_statement(SAMPLE_PDF)
    assert len(transactions) == 7


def test_amounts_are_normalized_without_commas():
    _ensure_sample_pdf()
    transactions = parse_statement(SAMPLE_PDF)
    salary = next(t for t in transactions if "Salary" in t.description)
    assert salary.credit == "2500.00"
    assert salary.debit == ""


def test_write_xlsx_roundtrip(tmp_path):
    _ensure_sample_pdf()
    transactions = parse_statement(SAMPLE_PDF)
    out_path = tmp_path / "out.xlsx"
    write_xlsx(transactions, str(out_path))

    wb = load_workbook(out_path)
    ws = wb.active
    assert ws.cell(row=1, column=1).value == "Date"
    assert ws.max_row == len(transactions) + 1


def test_balance_column_extracted():
    _ensure_sample_pdf()
    transactions = parse_statement(SAMPLE_PDF)
    atm = next(t for t in transactions if "ATM" in t.description)
    assert atm.balance == "3134.80"
    assert atm.debit == "200.00"
