#!/usr/bin/env python3
"""Builds ERP-Access-Importer.xlsx and the matching sample output CSV.

Usage:
    python3 scripts/Generate-Workbook.py

Requires openpyxl (pip install openpyxl). All data is fictional.
"""
import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
WORKBOOK = ROOT / "ERP-Access-Importer.xlsx"
SAMPLE_CSV = ROOT / "output" / "erp-import-ready.csv"

# Pure RBAC matrix: Job Role -> Generic Enterprise ERP module and entitlement code.
ROLE_MATRIX = {
    "Accounts Payable Clerk": [
        ("Accounts Payable", "AP_INVOICE_ENTRY"),
        ("Accounts Payable", "AP_SUPPLIER_VIEW"),
        ("General Ledger", "GL_JOURNAL_VIEW"),
    ],
    "Procurement Officer": [
        ("Procurement", "PO_CREATE"),
        ("Procurement", "PO_VIEW"),
        ("Procurement", "SUPPLIER_VIEW"),
    ],
    "Finance Manager": [
        ("Accounts Payable", "AP_PAYMENT_APPROVE"),
        ("General Ledger", "GL_JOURNAL_POST"),
        ("General Ledger", "GL_JOURNAL_VIEW"),
        ("Procurement", "PO_APPROVE"),
    ],
    "Warehouse Supervisor": [
        ("Inventory", "INV_STOCK_ADJUST"),
        ("Inventory", "INV_STOCK_VIEW"),
        ("Procurement", "GOODS_RECEIPT_ENTRY"),
    ],
    "HR Administrator": [
        ("HR Core", "HR_RECORD_VIEW"),
        ("HR Core", "HR_RECORD_MAINTAIN"),
    ],
    "IT Support Analyst": [
        ("System Admin", "ERP_USER_READ"),
        ("System Admin", "ERP_USER_MAINTAIN"),
        ("Audit", "ERP_AUDIT_READ"),
    ],
    "Read-Only Auditor": [
        ("Audit", "ERP_AUDIT_READ"),
        ("General Ledger", "GL_JOURNAL_VIEW"),
        ("System Admin", "ERP_USER_READ"),
    ],
}

# Fictional Taff Valley Services staff.
USERS = [
    ("Hannah Clarke", "hannah.clarke@taffvalley.example", "Accounts Payable Clerk"),
    ("Carys Lewis", "carys.lewis@taffvalley.example", "Procurement Officer"),
    ("Rhian Thomas", "rhian.thomas@taffvalley.example", "Finance Manager"),
    ("Dylan Hughes", "dylan.hughes@taffvalley.example", "Warehouse Supervisor"),
    ("Elin Williams", "elin.williams@taffvalley.example", "HR Administrator"),
    ("Gareth Price", "gareth.price@taffvalley.example", "IT Support Analyst"),
    ("Bethan Jones", "bethan.jones@taffvalley.example", "Read-Only Auditor"),
    ("Owen Davies", "owen.davies@taffvalley.example", "Accounts Payable Clerk"),
]

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=14, color="1F3864")
BOX_FILL = PatternFill("solid", fgColor="EEF2F7")
THIN = Side(style="thin", color="B4C0D0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_header(ws, row, cols):
    for col in cols:
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(vertical="center")
        cell.border = BORDER


def build_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = "UserInput"

    ws["A1"] = "Generic Enterprise ERP: Access Importer"
    ws["A1"].font = TITLE_FONT

    for col, name in enumerate(["FullName", "Email", "Role"], start=1):
        ws.cell(row=3, column=col, value=name)
    style_header(ws, 3, [1, 2, 3])

    for i, (name, email, role) in enumerate(USERS, start=4):
        for col, value in enumerate([name, email, role], start=1):
            cell = ws.cell(row=i, column=col, value=value)
            cell.border = BORDER
    ws.freeze_panes = "A4"

    # Instructions callout beside the table.
    ws["E3"] = "How to use"
    ws["E3"].fill = HEADER_FILL
    ws["E3"].font = HEADER_FONT
    ws["F3"].fill = HEADER_FILL
    steps = [
        "1. Enter one person per row: full name, email and a job role.",
        "2. Pick the job role from the dropdown in the Role column.",
        "3. Press Alt + F8, choose ExportErpImportCsv and click Run.",
        "4. The macro writes erp-import-ready.csv next to this workbook.",
        "5. Review the summary, then load the CSV into the ERP.",
        "Rows with a missing name, bad email, duplicate email",
        "or unknown role are skipped and listed in the summary.",
    ]
    for i, text in enumerate(steps, start=4):
        ws.cell(row=i, column=5, value=text).fill = BOX_FILL
        ws.cell(row=i, column=6).fill = BOX_FILL
    ws.merge_cells("E3:F3")
    for i in range(4, 4 + len(steps)):
        ws.merge_cells(start_row=i, start_column=5, end_row=i, end_column=6)

    widths = {"A": 22, "B": 38, "C": 24, "D": 3, "E": 34, "F": 30}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    # Hidden RBAC matrix.
    mx = wb.create_sheet("RoleMatrix")
    mx.cell(row=1, column=1, value="JobRole")
    style_header(mx, 1, [1])

    # A2:A8 lists each role once so the dropdown has no duplicates.
    # The full role to entitlement mapping starts at row 11.
    for i, role in enumerate(ROLE_MATRIX, start=2):
        mx.cell(row=i, column=1, value=role)

    map_header = 1 + len(ROLE_MATRIX) + 2
    for col, name in enumerate(["JobRole", "ErpModule", "EntitlementCode"], start=1):
        mx.cell(row=map_header, column=col, value=name)
    style_header(mx, map_header, [1, 2, 3])

    row = map_header + 1
    for role, grants in ROLE_MATRIX.items():
        for module, code in grants:
            mx.cell(row=row, column=1, value=role)
            mx.cell(row=row, column=2, value=module)
            mx.cell(row=row, column=3, value=code)
            row += 1
    for col, width in {"A": 24, "B": 18, "C": 22}.items():
        mx.column_dimensions[col].width = width
        mx.sheet_state = "hidden"

    last_role = 1 + len(ROLE_MATRIX)
    dv = DataValidation(
        type="list",
        formula1=f"=RoleMatrix!$A$2:$A${last_role}",
        allow_blank=True,
        showErrorMessage=True,
        errorTitle="Unknown role",
        error="Please pick a job role from the list.",
    )
    dv.add("C4:C500")
    ws.add_data_validation(dv)

    wb.save(WORKBOOK)


def build_sample_csv():
    """Mirrors the macro: one row per user and entitlement, Action = GRANT."""
    SAMPLE_CSV.parent.mkdir(exist_ok=True)
    with SAMPLE_CSV.open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f, lineterminator="\r\n")
        writer.writerow(["FullName", "Email", "JobRole", "ErpModule", "EntitlementCode", "Action"])
        for name, email, role in USERS:
            for module, code in ROLE_MATRIX[role]:
                writer.writerow([name, email, role, module, code, "GRANT"])


if __name__ == "__main__":
    build_workbook()
    build_sample_csv()
    print(f"Wrote {WORKBOOK.name} and output/{SAMPLE_CSV.name}")
