"""Generate a synthetic bank-statement PDF for testing converter.py."""
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet

ROWS = [
    ["Date", "Description", "Debit", "Credit", "Balance"],
    ["01/03/2026", "Opening Balance", "", "", "1,000.00"],
    ["03/03/2026", "Grocery Store Purchase", "45.20", "", "954.80"],
    ["05/03/2026", "Salary Deposit", "", "2,500.00", "3,454.80"],
    ["07/03/2026", "Electric Bill Payment", "120.00", "", "3,334.80"],
    ["10/03/2026", "ATM Withdrawal", "200.00", "", "3,134.80"],
    ["15/03/2026", "Online Transfer Received", "", "150.00", "3,284.80"],
    ["20/03/2026", "Restaurant Charge", "38.50", "", "3,246.30"],
]


def build(path: str) -> None:
    doc = SimpleDocTemplate(path, pagesize=letter)
    styles = getSampleStyleSheet()
    elements = [Paragraph("First National Bank — Statement of Account", styles["Title"]), Spacer(1, 12)]

    table = Table(ROWS, hAlign="LEFT")
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#333333")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("FONTSIZE", (0, 0), (-1, -1), 9),
            ]
        )
    )
    elements.append(table)
    doc.build(elements)


if __name__ == "__main__":
    build("sample_statement.pdf")
    print("wrote sample_statement.pdf")
