import datetime as dt
import glob
import json
import os
import shutil
from email import policy
from email.parser import BytesParser

import openpyxl
import pytest

from simulator import exporter
from simulator.common import sanitize_filename, table_rows, validate_trigger
from simulator.exporter import run_export
from simulator.flow_sim import archive_path, process_triggers

from conftest import NOW


def claims(wb):
    return table_rows(openpyxl.load_workbook(wb)["OpenClaims"])


def actions(res):
    return {(r["vendor_id"], r["action"]) for r in res}


def test_export_writes_one_file_per_vendor_and_audit_columns(env):
    res = run_export(env["wb"], env["base"], now=NOW)
    assert len(res["vendors"]) == 5
    files = glob.glob(os.path.join(env["base"], "out", res["batch_id"], "*.xlsx"))
    assert len(files) == 5
    rows = claims(env["wb"])
    exported = [r for r in rows if r["Status"] == "Exported"]
    assert len(exported) == 25 and all(r["BatchID"] == res["batch_id"] and r["OutputFile"] for r in exported)
    assert [r["Status"] for r in rows if r["SourceVendorCode"] == "ZZ99"] == ["Error"]
    assert res["errors"] == 1


def test_second_run_is_idempotent(env):
    first = run_export(env["wb"], env["base"], now=NOW)
    before = claims(env["wb"])
    second = run_export(env["wb"], env["base"], now=NOW + dt.timedelta(minutes=5))
    assert second["trigger_path"] is None and second["vendors"] == []
    assert len(os.listdir(os.path.join(env["base"], "trigger"))) == 1
    assert len(os.listdir(os.path.join(env["base"], "out"))) == 1
    assert claims(env["wb"]) == before  # no audit cell changed, not even the error row
    assert first["trigger_path"]


def test_rerun_picks_up_error_rows(env, monkeypatch):
    def boom(*a, **k):
        raise PermissionError("file is locked")
    monkeypatch.setattr(exporter, "write_vendor_file", boom)
    bad = run_export(env["wb"], env["base"], now=NOW)
    assert bad["trigger_path"] is None
    assert {r["Status"] for r in claims(env["wb"])} == {"Error"}
    assert "locked" in claims(env["wb"])[0]["ErrorMsg"]
    monkeypatch.undo()
    good = run_export(env["wb"], env["base"], now=NOW + dt.timedelta(minutes=1))
    assert len(good["vendors"]) == 5 and good["trigger_path"]
    ok = [r for r in claims(env["wb"]) if r["SourceVendorCode"] != "ZZ99"]
    assert all(r["Status"] == "Exported" and r["ErrorMsg"] in (None, "") for r in ok)


def test_vendor_selection_limits_export(env):
    res = run_export(env["wb"], env["base"], vendor_ids=["V002"], now=NOW)
    assert [v["vendor_id"] for v in res["vendors"]] == ["V002"]
    pending = [r for r in claims(env["wb"]) if r["Status"] in (None, "")]
    assert pending and all(r["SourceVendorCode"] != "BH-22" for r in pending)


def test_trigger_json_schema(env):
    res = run_export(env["wb"], env["base"], now=NOW)
    with open(res["trigger_path"], encoding="utf-8") as fh:
        doc = validate_trigger(json.load(fh))
    assert doc["batch_id"] == "BATCH-20261120-093000"
    assert doc["created_at"] == "2026-11-20 09:30:00"
    assert doc["total_rows"] == sum(v["row_count"] for v in doc["vendors"]) == 25
    assert all(os.path.isfile(os.path.join(env["base"], *v["file"].split("/"))) for v in doc["vendors"])
    assert [v["vendor_slug"] for v in doc["vendors"]][:2] == ["Northwind_Supplies", "Blue_Harbor_Trading"]
    with pytest.raises(ValueError):
        bad = dict(doc, vendors=[dict(doc["vendors"][0], vendor_slug="A/B")])
        validate_trigger(bad)
    with pytest.raises(ValueError):
        validate_trigger({"batch_id": "x"})
    with pytest.raises(ValueError):
        bad = dict(doc, vendors=[{"vendor_id": "V1", "vendor_name": "n", "vendor_slug": "n", "file": "f", "row_count": -1}])
        validate_trigger(bad)


def test_flow_sends_archives_and_finishes(env):
    res = run_export(env["wb"], env["base"], now=NOW)
    out = process_triggers(env["base"], env["wb"])
    assert actions(out) == {("V001", "sent"), ("V002", "sent"), ("V003", "sent"),
                            ("V004", "sent"), ("V005", "skipped_no_recipients")}
    emls = sorted(glob.glob(os.path.join(env["base"], "outbox", "*.eml")))
    assert len(emls) == 4
    msg = BytesParser(policy=policy.default).parse(open(emls[2], "rb"))  # V003
    assert msg["To"] == "billing@evergreen.example.com"
    assert "qa@example.com" in msg["Cc"]
    assert [a.get_filename() for a in msg.iter_attachments()][0].startswith("V003_Evergreen_Packaging")
    assert os.path.isfile(os.path.join(env["base"], "trigger", "finished", res["batch_id"] + ".json"))
    assert not glob.glob(os.path.join(env["base"], "trigger", "*.json"))
    statuses = {r["SourceVendorCode"]: r["Status"] for r in claims(env["wb"])}
    assert statuses["BH-22"] == "Sent" and statuses["LF3"] == "Exported"


def test_flow_ignores_trigger_already_in_finished(env):
    res = run_export(env["wb"], env["base"], now=NOW)
    trig = res["trigger_path"]
    fin = os.path.join(env["base"], "trigger", "finished")
    os.makedirs(fin)
    shutil.copy(trig, fin)  # same trigger name was already handled
    out = process_triggers(env["base"], env["wb"])
    assert [r["action"] for r in out] == ["skipped_already_processed"]
    assert not os.path.exists(os.path.join(env["base"], "outbox"))


def test_no_recipients_is_logged_and_skipped_not_crash(env, caplog):
    run_export(env["wb"], env["base"], vendor_ids=["V005"], now=NOW)
    out = process_triggers(env["base"], env["wb"])
    assert actions(out) == {("V005", "skipped_no_recipients")}
    assert "no recipients for V005" in caplog.text
    assert os.listdir(os.path.join(env["base"], "trigger", "finished"))


def test_zero_rows_vendor_is_skipped(env):
    res = run_export(env["wb"], env["base"], vendor_ids=["V001", "V002"], now=NOW)
    with open(res["trigger_path"], encoding="utf-8") as fh:
        doc = json.load(fh)
    doc["vendors"][1]["row_count"] = 0
    with open(res["trigger_path"], "w", encoding="utf-8") as fh:
        json.dump(doc, fh)
    assert actions(process_triggers(env["base"], env["wb"])) == {("V001", "sent"), ("V002", "skipped_no_rows")}


def test_trigger_before_files_is_parked_in_retry_then_processed(env):
    res = run_export(env["wb"], env["base"], vendor_ids=["V001", "V002"], now=NOW)
    gone = os.path.join(env["base"], *res["vendors"][0]["file"].split("/"))
    hold = gone + ".hold"
    os.rename(gone, hold)  # sync has not delivered the file yet
    out = process_triggers(env["base"], env["wb"])
    assert [r["action"] for r in out] == ["deferred_missing_files"]
    tdir = os.path.join(env["base"], "trigger")
    assert os.path.isfile(os.path.join(tdir, "retry", res["batch_id"] + ".json"))
    assert not os.path.exists(os.path.join(env["base"], "outbox"))  # nothing half-sent
    assert not os.path.exists(os.path.join(tdir, "finished"))
    os.rename(hold, gone)  # file arrives; operator moves the trigger back
    shutil.move(os.path.join(tdir, "retry", res["batch_id"] + ".json"), tdir)
    assert actions(process_triggers(env["base"], env["wb"])) == {("V001", "sent"), ("V002", "sent")}


def test_trigger_write_failure_marks_rows_error_and_rerun_retries(env, monkeypatch):
    def boom(*a, **k):
        raise OSError("disk full")
    monkeypatch.setattr(exporter, "write_trigger", boom)
    bad = run_export(env["wb"], env["base"], now=NOW)
    assert bad["trigger_path"] is None and bad["vendors"] == []
    rows = [r for r in claims(env["wb"]) if r["SourceVendorCode"] != "ZZ99"]
    assert all(r["Status"] == "Error" and r["ErrorMsg"].startswith("trigger not written") for r in rows)
    monkeypatch.undo()
    good = run_export(env["wb"], env["base"], now=NOW + dt.timedelta(minutes=1))
    assert len(good["vendors"]) == 5 and good["trigger_path"]
    assert all(r["Status"] == "Exported" for r in claims(env["wb"]) if r["SourceVendorCode"] != "ZZ99")


def test_audit_is_saved_before_trigger_is_written(env, monkeypatch):
    seen = {}
    real = exporter.write_trigger

    def spy(base, doc):
        seen["statuses"] = {r["Status"] for r in claims(env["wb"]) if r["SourceVendorCode"] != "ZZ99"}
        return real(base, doc)
    monkeypatch.setattr(exporter, "write_trigger", spy)
    run_export(env["wb"], env["base"], now=NOW)
    assert seen["statuses"] == {"Exported"}


def test_invalid_trigger_is_moved_to_failed(env):
    tdir = os.path.join(env["base"], "trigger")
    os.makedirs(tdir)
    with open(os.path.join(tdir, "junk.json"), "w") as fh:
        fh.write("{not json")
    out = process_triggers(env["base"], env["wb"])
    assert out[0]["action"] == "rejected_invalid_trigger"
    assert os.path.isfile(os.path.join(tdir, "failed", "junk.json"))


def test_archive_path_format(env):
    p = archive_path("base", "Blue_Harbor_Trading", dt.datetime(2026, 3, 5), "x.xlsx")
    assert p.replace("\\", "/") == "base/archive/Blue_Harbor_Trading/2026/03/x.xlsx"
    res = run_export(env["wb"], env["base"], vendor_ids=["V002"], now=NOW)
    process_triggers(env["base"], env["wb"])
    found = glob.glob(os.path.join(env["base"], "archive", "Blue_Harbor_Trading", "2026", "11", "*.xlsx"))
    assert len(found) == 1
    assert not os.path.exists(os.path.join(env["base"], *res["vendors"][0]["file"].split("/")))


@pytest.mark.parametrize("raw,expected", [
    ("Blue Harbor Trading", "Blue_Harbor_Trading"),
    ("Summit Plastics & Co.", "Summit_Plastics_Co"),
    ('A/B:C*D?"E<F>G|H', "A_B_C_D_E_F_G_H"),
    ("  #50% off {deal}  ", "50_off_deal"),
    ("???", "unnamed"),
])
def test_sanitize_filename(raw, expected):
    assert sanitize_filename(raw) == expected


def test_vendor_file_name_uses_sanitized_name(env):
    res = run_export(env["wb"], env["base"], vendor_ids=["V004"], now=NOW)
    assert os.path.basename(res["vendors"][0]["file"]) == "V004_Summit_Plastics_Co_BATCH-20261120-093000.xlsx"


def test_example_trigger_file_is_valid():
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    with open(os.path.join(here, "samples", "example_trigger.json"), encoding="utf-8") as fh:
        doc = validate_trigger(json.load(fh))
    assert doc["total_rows"] == sum(v["row_count"] for v in doc["vendors"])
