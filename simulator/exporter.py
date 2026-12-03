"""Python mirror of the VBA macro (vba/modFollowUp.bas).

Reads the ops workbook, splits pending rows per vendor, writes one .xlsx per
vendor into out/<BatchID>/, writes audit columns back, then writes ONE JSON
trigger file into trigger/. It never talks to Power Automate: the shared
folder is the only handoff.
"""
import json
import logging
import os
from collections import OrderedDict

import openpyxl

from .common import (AUDIT_COLS, CLAIMS_SHEET, DONE_STATUSES, OUT_DIR, STATUS_ERROR,
                     STATUS_EXPORTED, TRIGGER_DIR, TS_FORMAT, header_map, make_batch_id,
                     read_setting, sanitize_filename, vendor_lookup)

log = logging.getLogger("exporter")


def resolve_base(wb, workbook_path, base_folder=None):
    """Base folder: explicit argument, else Settings!BaseFolder (relative paths
    are resolved against the workbook's own folder)."""
    base = base_folder or read_setting(wb, "BaseFolder", "shared")
    if not os.path.isabs(base):
        base = os.path.join(os.path.dirname(os.path.abspath(workbook_path)), base)
    return os.path.abspath(base)


def write_vendor_file(ws, cols, rows, path):
    """Write one vendor's rows (business columns only) to a new workbook."""
    business = [name for name in cols if name not in AUDIT_COLS]
    out = openpyxl.Workbook()
    out.properties.creator = "excel-pa-trigger-pattern-demo"
    sheet = out.active
    sheet.title = "OpenClaims"
    sheet.append(business)
    for r in rows:
        sheet.append([ws.cell(r, cols[n]).value for n in business])
        for i, n in enumerate(business, 1):
            sheet.cell(sheet.max_row, i).number_format = ws.cell(r, cols[n]).number_format
    out.save(path)


def _set_audit(ws, cols, row, batch, status, now, out_file="", err="", dirty=None):
    if dirty is not None:
        dirty.append(row)  # remember that the workbook changed and must be saved
    vals = {"BatchID": batch, "Status": status, "ProcessedAt": now.strftime(TS_FORMAT),
            "OutputFile": out_file, "ErrorMsg": err}
    for k, v in vals.items():
        ws.cell(row, cols[k]).value = v


def write_trigger(base, doc):
    """Write trigger/<BatchID>.json via a .tmp file + rename; return the path."""
    tdir = os.path.join(base, TRIGGER_DIR)
    os.makedirs(tdir, exist_ok=True)
    final = os.path.join(tdir, doc["batch_id"] + ".json")
    tmp = final + ".tmp"  # the flow never sees a half-written file
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(doc, fh, indent=2)
    os.replace(tmp, final)
    return final


def run_export(workbook_path, base_folder=None, vendor_ids=None, now=None):
    """Export pending rows. vendor_ids=None means 'all' (the picker selection).

    Returns {'batch_id', 'trigger_path', 'vendors': [...], 'errors': int};
    trigger_path is None when nothing was exported (idempotent rerun)."""
    import datetime as dt
    now = now or dt.datetime.now()
    wb = openpyxl.load_workbook(workbook_path)
    ws = wb[CLAIMS_SHEET]
    cols = header_map(ws)
    base = resolve_base(wb, workbook_path, base_folder)
    codes, names = vendor_lookup(wb)
    batch = make_batch_id(now)
    dirty = []  # rows whose audit cells changed -> workbook needs saving
    result = {"batch_id": batch, "trigger_path": None, "vendors": [], "errors": 0}

    groups = OrderedDict()
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, cols["ClaimNo"]).value in (None, ""):
            continue
        if ws.cell(r, cols["Status"]).value in DONE_STATUSES:
            continue  # idempotency: already Exported / Sent
        code = str(ws.cell(r, cols["SourceVendorCode"]).value or "").strip()
        vid = codes.get(code)
        if vid is None:
            msg = "No VendorMap entry for source code '%s'" % code
            if ws.cell(r, cols["ErrorMsg"]).value != msg:
                _set_audit(ws, cols, r, batch, STATUS_ERROR, now, err=msg, dirty=dirty)
            result["errors"] += 1
            continue
        if vendor_ids is not None and vid not in vendor_ids:
            continue
        groups.setdefault(vid, []).append(r)

    batch_dir = os.path.join(base, OUT_DIR, batch)
    entries = []
    for vid, rows in groups.items():
        fname = "%s_%s_%s.xlsx" % (vid, sanitize_filename(names[vid]), batch)
        rel = "%s/%s/%s" % (OUT_DIR, batch, fname)
        try:
            os.makedirs(batch_dir, exist_ok=True)
            write_vendor_file(ws, cols, rows, os.path.join(batch_dir, fname))
        except Exception as exc:  # write the error back, never crash
            log.error("Vendor %s failed: %s", vid, exc)
            for r in rows:
                _set_audit(ws, cols, r, batch, STATUS_ERROR, now, err=str(exc)[:250], dirty=dirty)
            result["errors"] += len(rows)
            continue
        total = sum(float(ws.cell(r, cols["Amount_THB"]).value or 0) for r in rows)
        for r in rows:
            _set_audit(ws, cols, r, batch, STATUS_EXPORTED, now, out_file=rel, dirty=dirty)
        entries.append({"vendor_id": vid, "vendor_name": names[vid],
                        "vendor_slug": sanitize_filename(names[vid]), "file": rel,
                        "row_count": len(rows), "total_amount_thb": round(total, 2)})

    if dirty:
        wb.save(workbook_path)  # audit columns are saved BEFORE the trigger is written
    if entries:
        doc = {"schema_version": 1, "batch_id": batch, "created_at": now.strftime(TS_FORMAT),
               "vendors": entries, "total_rows": sum(e["row_count"] for e in entries)}
        try:
            result["trigger_path"] = write_trigger(base, doc)
            result["vendors"] = entries
        except Exception as exc:  # rows are saved as Exported: flip them to Error so a rerun retries
            log.error("Trigger not written: %s", exc)
            msg = ("trigger not written: %s" % exc)[:250]
            for vid in groups:
                if any(e["vendor_id"] == vid for e in entries):
                    for r in groups[vid]:
                        _set_audit(ws, cols, r, batch, STATUS_ERROR, now, err=msg)
                        result["errors"] += 1
            wb.save(workbook_path)
    log.info("%s: %d vendor file(s), %d error row(s)", batch, len(result["vendors"]), result["errors"])
    return result
