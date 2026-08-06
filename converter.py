"""Convert PDF bank statements (table-based layouts) to clean XLSX.

Usage:
    python converter.py input.pdf output.xlsx
"""
from __future__ import annotations

import re
import sys
from dataclasses import dataclass

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

DATE_RE = re.compile(r"^\d{1,2}[/\-.]\d{1,2}[/\-.]\d{2,4}$")
AMOUNT_RE = re.compile(r"^-?\(?\$?\s?[\d,]+\.\d{2}\)?$")

COLUMN_MAP = {
    "date": ["date", "transaction date", "posting date", "trans date"],
    "description": ["description", "details", "narration", "particulars", "memo"],
    "debit": ["debit", "withdrawal", "withdrawals", "amount debit"],
    "credit": ["credit", "deposit", "deposits", "amount credit"],
    "amount": ["amount", "transaction amount"],
    "balance": ["balance", "running balance", "closing balance"],
}


@dataclass
class Transaction:
    date: str
    description: str
    debit: str
    credit: str
    balance: str


def _normalize_amount(value: str) -> str:
    if not value:
        return ""
    value = value.strip().replace(",", "")
    negative = value.startswith("(") and value.endswith(")")
    value = value.strip("()$ ")
    if negative and value:
        value = f"-{value}"
    return value


def _classify_header(cell: str) -> str | None:
    cell_l = (cell or "").strip().lower()
    for key, aliases in COLUMN_MAP.items():
        if cell_l in aliases:
            return key
    return None


def _extract_tables(pdf_path: str) -> list[list[list[str]]]:
    tables: list[list[list[str]]] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables():
                if table and len(table) > 1:
                    tables.append(table)
    return tables


def _rows_from_table(table: list[list[str]]) -> list[Transaction]:
    header = table[0]
    col_roles = [_classify_header(c) for c in header]

    if not any(col_roles):
        return []

    rows: list[Transaction] = []
    for raw in table[1:]:
        cells = {role: (raw[i] or "").strip() for i, role in enumerate(col_roles) if role}
        date = cells.get("date", "")
        if not date or not DATE_RE.match(date.split(" ")[0]):
            continue

        debit = _normalize_amount(cells.get("debit", ""))
        credit = _normalize_amount(cells.get("credit", ""))
        amount = _normalize_amount(cells.get("amount", ""))
        if amount and not debit and not credit:
            try:
                debit, credit = (amount, "") if float(amount) < 0 else ("", amount)
            except ValueError:
                pass

        rows.append(
            Transaction(
                date=date,
                description=cells.get("description", ""),
                debit=debit,
                credit=credit,
                balance=_normalize_amount(cells.get("balance", "")),
            )
        )
    return rows


def parse_statement(pdf_path: str) -> list[Transaction]:
    transactions: list[Transaction] = []
    for table in _extract_tables(pdf_path):
        transactions.extend(_rows_from_table(table))
    return transactions


def write_xlsx(transactions: list[Transaction], output_path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Statement"

    headers = ["Date", "Description", "Debit", "Credit", "Balance"]
    ws.append(headers)
    for col in range(1, len(headers) + 1):
        ws.cell(row=1, column=col).font = Font(bold=True)

    for t in transactions:
        ws.append([t.date, t.description, t.debit, t.credit, t.balance])

    widths = [12, 45, 14, 14, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    wb.save(output_path)


def main() -> None:
    if len(sys.argv) != 3:
        print("Usage: python converter.py input.pdf output.xlsx", file=sys.stderr)
        raise SystemExit(1)

    pdf_path, output_path = sys.argv[1], sys.argv[2]
    transactions = parse_statement(pdf_path)
    write_xlsx(transactions, output_path)
    print(f"Extracted {len(transactions)} transactions -> {output_path}")


if __name__ == "__main__":
    main()
