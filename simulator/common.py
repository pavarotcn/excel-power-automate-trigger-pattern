"""Shared constants and helpers used by both the exporter (VBA side) and the
flow simulator (Power Automate side). All data in this repo is fictional."""
import datetime as dt
import os
import re
from collections import OrderedDict

# Sheet / table names (must match the workbook and the VBA constants)
CLAIMS_SHEET = "OpenClaims"
VENDORMAP_SHEET = "VendorMap"
RECIPIENTS_SHEET = "Recipients"
SETTINGS_SHEET = "Settings"

# Audit columns written back by the macro
AUDIT_COLS = ["BatchID", "Status", "ProcessedAt", "OutputFile", "ErrorMsg"]
STATUS_EXPORTED = "Exported"
STATUS_SENT = "Sent"
STATUS_ERROR = "Error"
DONE_STATUSES = (STATUS_EXPORTED, STATUS_SENT)  # rows with these are skipped

TRIGGER_DIR = "trigger"
FINISHED_DIR = "finished"
RETRY_DIR = "retry"  # trigger arrived before its files: parked until an operator moves it back
OUT_DIR = "out"
ARCHIVE_DIR = "archive"
OUTBOX_DIR = "outbox"  # simulator only: stands in for the mail server

TS_FORMAT = "%Y-%m-%d %H:%M:%S"
_ILLEGAL = re.compile(r'[#%&*:<>?/\\{|}"~\x00-\x1f]')


def sanitize_filename(name, max_len=60):
    """Make a string safe for SharePoint/OneDrive file and folder names."""
    s = _ILLEGAL.sub("_", str(name))
    s = re.sub(r"\s+", "_", s.strip())
    s = re.sub(r"_+", "_", s).strip("._")
    return s[:max_len] or "unnamed"


def make_batch_id(now):
    return "BATCH-" + now.strftime("%Y%m%d-%H%M%S")


def header_map(ws):
    """Header text -> 1-based column index (row 1)."""
    return OrderedDict(
        (str(c.value).strip(), c.column) for c in ws[1] if c.value not in (None, "")
    )


def table_rows(ws):
    """Rows below the header as dicts; '_row' holds the sheet row number."""
    cols = header_map(ws)
    out = []
    for r in range(2, ws.max_row + 1):
        rec = {name: ws.cell(r, ix).value for name, ix in cols.items()}
        if all(v in (None, "") for v in rec.values()):
            continue
        rec["_row"] = r
        out.append(rec)
    return out


def vendor_lookup(wb):
    """Return ({source code: vendor id}, {vendor id: vendor name})."""
    codes, names = {}, {}
    for rec in table_rows(wb[VENDORMAP_SHEET]):
        vid = str(rec["VendorID"]).strip()
        codes[str(rec["SourceCode"]).strip()] = vid
        names[vid] = str(rec.get("VendorName") or vid).strip()
    return codes, names


def recipients_lookup(wb):
    """Return {vendor id: {'to': [...], 'cc': [...]}}."""
    out = {}
    for rec in table_rows(wb[RECIPIENTS_SHEET]):
        split = lambda v: [x.strip() for x in str(v or "").split(";") if x.strip()]
        out[str(rec["VendorID"]).strip()] = {"to": split(rec.get("To")), "cc": split(rec.get("CC"))}
    return out


def read_setting(wb, name, default=None):
    """Settings sheet: column A = name, column B = value."""
    ws = wb[SETTINGS_SHEET]
    for r in range(1, ws.max_row + 1):
        if str(ws.cell(r, 1).value or "").strip() == name:
            return ws.cell(r, 2).value
    return default


def validate_trigger(doc):
    """Raise ValueError unless doc matches the trigger-file contract."""
    if not isinstance(doc, dict):
        raise ValueError("trigger must be a JSON object")
    for key in ("schema_version", "batch_id", "created_at", "vendors"):
        if key not in doc:
            raise ValueError("missing key: " + key)
    if not isinstance(doc["vendors"], list):
        raise ValueError("vendors must be a list")
    dt.datetime.strptime(doc["created_at"], TS_FORMAT)
    for v in doc["vendors"]:
        for key in ("vendor_id", "vendor_name", "vendor_slug", "file", "row_count"):
            if key not in v:
                raise ValueError("vendor entry missing key: " + key)
        if sanitize_filename(v["vendor_slug"]) != v["vendor_slug"]:
            raise ValueError("vendor_slug is not a sanitized folder name")
        if not isinstance(v["row_count"], int) or v["row_count"] < 0:
            raise ValueError("row_count must be a non-negative integer")
    return doc


def unique_path(path):
    """Return path, or path with _1, _2 ... if it already exists."""
    base, ext = os.path.splitext(path)
    n, cand = 0, path
    while os.path.exists(cand):
        n += 1
        cand = "%s_%d%s" % (base, n, ext)
    return cand
