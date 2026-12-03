"""Python mirror of the Power Automate cloud flow (flow/flow-definition.json).

Consumes trigger files from trigger/, 'sends' one email per vendor by writing
an .eml file into an outbox folder, archives the vendor file, then moves the
trigger to trigger/finished/ (the processed marker).
"""
import json
import logging
import mimetypes
import os
import shutil
from email.message import EmailMessage

import openpyxl

from .common import (ARCHIVE_DIR, CLAIMS_SHEET, FINISHED_DIR, OUTBOX_DIR, RETRY_DIR, STATUS_SENT,
                     TRIGGER_DIR, TS_FORMAT, header_map, recipients_lookup,
                     unique_path, validate_trigger)

log = logging.getLogger("flow_sim")
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def archive_path(base, vendor_slug, created_at, file_name):
    """archive/{vendor_slug}/{YYYY}/{MM}/<file>, dated by the trigger's created_at.
    The slug is taken verbatim from the trigger (the exporter already sanitized it)."""
    return os.path.join(base, ARCHIVE_DIR, vendor_slug,
                        created_at.strftime("%Y"), created_at.strftime("%m"), file_name)


def build_email(sender, rcpt, subject, body, attachment):
    msg = EmailMessage()
    msg["From"], msg["To"], msg["Subject"] = sender, ", ".join(rcpt["to"]), subject
    if rcpt["cc"]:
        msg["Cc"] = ", ".join(rcpt["cc"])
    msg.set_content(body)
    with open(attachment, "rb") as fh:
        msg.add_attachment(fh.read(), maintype="application", subtype=XLSX_MIME.split("/")[1],
                           filename=os.path.basename(attachment))
    return msg


def _mark_sent(workbook_path, batch_id, files):
    wb = openpyxl.load_workbook(workbook_path)
    ws = wb[CLAIMS_SHEET]
    cols = header_map(ws)
    for r in range(2, ws.max_row + 1):
        if (ws.cell(r, cols["BatchID"]).value == batch_id
                and ws.cell(r, cols["OutputFile"]).value in files):
            ws.cell(r, cols["Status"]).value = STATUS_SENT
    wb.save(workbook_path)


def process_triggers(base_folder, workbook_path, outbox=None, mark_sent=True,
                     sender="followup@example.com"):
    """Handle every trigger in <base>/trigger. Returns a list of result dicts
    {'batch_id', 'vendor_id', 'action'} where action is one of: sent,
    skipped_no_recipients, skipped_no_rows, deferred_missing_files (whole trigger parked in trigger/retry/),
    skipped_already_processed, rejected_invalid_trigger."""
    import datetime as dt
    tdir = os.path.join(base_folder, TRIGGER_DIR)
    fin = os.path.join(tdir, FINISHED_DIR)
    outbox = outbox or os.path.join(base_folder, OUTBOX_DIR)
    results = []
    if not os.path.isdir(tdir):
        return results
    wb = openpyxl.load_workbook(workbook_path, read_only=False)
    recipients = recipients_lookup(wb)
    for name in sorted(os.listdir(tdir)):
        path = os.path.join(tdir, name)
        if not (os.path.isfile(path) and name.lower().endswith(".json")):
            continue  # ignore .tmp files and sub folders
        if os.path.exists(os.path.join(fin, name)):
            log.warning("%s already in finished/ - ignored", name)
            results.append({"batch_id": name[:-5], "vendor_id": None,
                            "action": "skipped_already_processed"})
            continue
        try:
            with open(path, encoding="utf-8") as fh:
                doc = validate_trigger(json.load(fh))
        except (ValueError, OSError) as exc:  # JSONDecodeError is a ValueError
            log.error("%s rejected: %s", name, exc)
            os.makedirs(os.path.join(tdir, "failed"), exist_ok=True)
            shutil.move(path, unique_path(os.path.join(tdir, "failed", name)))
            results.append({"batch_id": name[:-5], "vendor_id": None,
                            "action": "rejected_invalid_trigger"})
            continue
        created = dt.datetime.strptime(doc["created_at"], TS_FORMAT)
        # SharePoint sync can deliver the trigger before the vendor files: check ALL first.
        missing = [v["file"] for v in doc["vendors"]
                   if v["row_count"] > 0 and not os.path.isfile(os.path.join(base_folder, *v["file"].split("/")))]
        if missing:
            log.warning("%s: files not there yet %s - parked in retry/", doc["batch_id"], missing)
            os.makedirs(os.path.join(tdir, RETRY_DIR), exist_ok=True)
            shutil.move(path, unique_path(os.path.join(tdir, RETRY_DIR, name)))
            results.append({"batch_id": doc["batch_id"], "vendor_id": None,
                            "action": "deferred_missing_files"})
            continue
        sent_files = []
        for v in doc["vendors"]:
            res = {"batch_id": doc["batch_id"], "vendor_id": v["vendor_id"]}
            src = os.path.join(base_folder, *v["file"].split("/"))
            rcpt = recipients.get(v["vendor_id"])
            if not rcpt or not rcpt["to"]:
                log.warning("%s: no recipients for %s - skipped", doc["batch_id"], v["vendor_id"])
                res["action"] = "skipped_no_recipients"
            elif v["row_count"] <= 0:
                res["action"] = "skipped_no_rows"
            else:
                subject = "Open claims follow-up - %s - %s" % (v["vendor_name"], doc["batch_id"])
                body = ("Dear %s,\n\nPlease find attached %d open claim(s) that need your "
                        "follow-up.\n\nExample Logistics Co. (fictional demo)\n"
                        % (v["vendor_name"], v["row_count"]))
                msg = build_email(sender, rcpt, subject, body, src)
                os.makedirs(outbox, exist_ok=True)
                eml = "%s_%s.eml" % (doc["batch_id"], v["vendor_id"])
                with open(os.path.join(outbox, eml), "wb") as fh:
                    fh.write(bytes(msg))
                dest = archive_path(base_folder, v["vendor_slug"], created, os.path.basename(src))
                os.makedirs(os.path.dirname(dest), exist_ok=True)
                shutil.move(src, unique_path(dest))
                sent_files.append(v["file"])
                res["action"] = "sent"
            results.append(res)
        if mark_sent and sent_files:
            _mark_sent(workbook_path, doc["batch_id"], sent_files)
        os.makedirs(fin, exist_ok=True)
        shutil.move(path, os.path.join(fin, name))  # processed marker
    return results
