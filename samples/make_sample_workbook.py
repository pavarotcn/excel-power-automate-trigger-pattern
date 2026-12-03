"""Generate samples/open_claims_sample.xlsx - fictional data only.

Usage:  python samples/make_sample_workbook.py
"""
import datetime as dt
import os
import random

import openpyxl
from openpyxl.worksheet.table import Table, TableStyleInfo

AUDIT = ["BatchID", "Status", "ProcessedAt", "OutputFile", "ErrorMsg"]
CLAIM_COLS = ["ClaimNo", "SourceVendorCode", "ClaimDate", "DueDate", "Amount_THB", "Description"] + AUDIT

# source code, vendor id, vendor name  (NW01 + NW02 both map to V001)
VENDORS = [
    ("NW01", "V001", "Northwind Supplies"),
    ("NW02", "V001", "Northwind Supplies"),
    ("BH-22", "V002", "Blue Harbor Trading"),
    ("EG7", "V003", "Evergreen Packaging"),
    ("SP_09", "V004", "Summit Plastics & Co."),
    ("LF3", "V005", "Lakeside Foods"),
]
# V005 deliberately has NO recipients row -> the flow logs and skips it.
RECIPIENTS = [
    ("V001", "ar.team@northwind.example.com", "buyer@example.com"),
    ("V002", "accounts@blueharbor.example.com", ""),
    ("V003", "billing@evergreen.example.com", "ops.lead@example.com;qa@example.com"),
    ("V004", "finance@summit.example.com", ""),
]
DESCRIPTIONS = ["Damaged pallets on receipt", "Short delivery vs PO", "Late delivery penalty",
                "Pricing difference on invoice", "Returned goods credit pending"]


def _add_table(ws, name, ncols, nrows):
    ref = "A1:%s%d" % (openpyxl.utils.get_column_letter(ncols), max(nrows, 2))
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(t)


def build(path):
    rnd = random.Random(42)
    wb = openpyxl.Workbook()
    wb.properties.creator = "excel-pa-trigger-pattern-demo"
    ws = wb.active
    ws.title = "OpenClaims"
    ws.append(CLAIM_COLS)
    codes = ["NW01", "NW02", "BH-22", "EG7", "SP_09", "LF3"]
    weights = [4, 2, 6, 5, 5, 3]
    for i in range(1, 26):
        code = codes[i - 1] if i <= len(codes) else rnd.choices(codes, weights)[0]  # every code appears at least once
        claim = dt.date(2026, 9, 1) + dt.timedelta(days=rnd.randint(0, 45))
        ws.append(["CN-%04d" % (1000 + i), code, claim, claim + dt.timedelta(days=30),
                   round(rnd.uniform(1500, 48000), 2), rnd.choice(DESCRIPTIONS)] + [None] * 5)
    ws.append(["CN-1026", "ZZ99", dt.date(2026, 10, 2), dt.date(2026, 11, 1), 9900.0,
               "Unmapped source code (demo error row)"] + [None] * 5)
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 3).number_format = ws.cell(r, 4).number_format = "yyyy-mm-dd"
        ws.cell(r, 5).number_format = "#,##0.00"
    _add_table(ws, "tblOpenClaims", len(CLAIM_COLS), ws.max_row)

    vm = wb.create_sheet("VendorMap")
    vm.append(["SourceCode", "VendorID", "VendorName"])
    for row in VENDORS:
        vm.append(list(row))
    _add_table(vm, "tblVendorMap", 3, vm.max_row)

    rc = wb.create_sheet("Recipients")
    rc.append(["VendorID", "To", "CC"])
    for row in RECIPIENTS:
        rc.append(list(row))
    _add_table(rc, "tblRecipients", 3, rc.max_row)

    st = wb.create_sheet("Settings")
    st.append(["Name", "Value"])
    st.append(["BaseFolder", "shared"])
    st.append(["Company", "Example Logistics Co. (fictional)"])
    for sheet in wb.worksheets:
        for col in sheet.columns:
            sheet.column_dimensions[col[0].column_letter].width = 22
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb.save(path)


if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    out = os.path.join(here, "open_claims_sample.xlsx")
    build(out)
    print("wrote " + out)
