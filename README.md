# Excel <-> Power Automate trigger-file pattern

A small, tested reference for a common office-automation problem: **an Excel workbook holds open items per
vendor, and someone has to split them, mail each vendor its own file, and not do it twice.**

The pattern: a VBA macro writes one file per vendor plus **one JSON trigger file** into a shared (SharePoint-synced)
folder. A Power Automate cloud flow watches that folder, sends the emails, archives the files and moves the trigger
to `finished/`. The two sides never call each other.

> **All companies, people and data in this demo are fictional** ("Example Logistics Co.", `@example.com`
> addresses, made-up vendors and THB amounts). The author credit at the bottom is the only real name.

## The scenario

* `OpenClaims` table: open claims per vendor (e.g. overdue credit notes), amounts in THB.
* `VendorMap`: source vendor code -> internal vendor ID (several source codes can map to one vendor).
* `Recipients`: vendor ID -> To / CC addresses.
* Audit columns the macro writes back: `BatchID`, `Status` (blank / `Exported` / `Sent` / `Error`), `ProcessedAt`,
  `OutputFile`, `ErrorMsg`.

## How it flows

```mermaid
sequenceDiagram
    actor Ops
    participant X as Excel + VBA macro
    participant F as Shared folder (SharePoint, synced)
    participant PA as Power Automate flow
    participant V as Vendors
    Ops->>X: Run macro, tick vendors in the picker
    X->>X: Skip rows already Exported / Sent
    X->>F: out/{BatchID}/{Vendor}.xlsx (one per vendor)
    X->>X: Write audit columns (BatchID, Status, ...)
    X->>F: trigger/{BatchID}.json (written last)
    F-->>PA: File created in trigger/
    PA->>PA: Parse JSON, look up Recipients
    PA->>V: One email per vendor with its file
    PA->>F: Move file to archive/{Vendor}/{YYYY}/{MM}/
    PA->>F: Move trigger to trigger/finished/
```

### Folder convention

```mermaid
flowchart TD
    R[FollowUp/] --> T[trigger/<br/>BatchID.json]
    R --> O[out/BatchID/<br/>VendorID_Name_BatchID.xlsx]
    R --> A[archive/vendor_slug/YYYY/MM/]
    T --> TF[trigger/finished/<br/>processed marker]
    T --> TR[trigger/retry/<br/>files not synced yet]
    T --> TX[trigger/failed/<br/>invalid JSON]
```

## Idempotency (why a rerun is safe)

1. **Rows**: the macro only picks rows whose `Status` is not `Exported` or `Sent`. Running it twice exports nothing
   new and writes **no** trigger file. Rows in `Error` are retried on the next run.
2. **Batches**: every run gets a new `BatchID` (`BATCH-yyyymmdd-hhnnss`), which also names the trigger file.
3. **Trigger file**: the flow moves it to `trigger/finished/` when done. A file with the same name already in
   `finished/` is ignored by the simulator, so one trigger is never processed twice.
4. **Half-written files**: the macro writes `<BatchID>.json.tmp` and renames it; the flow's trigger condition only
   accepts `.json`.
5. **Save order**: the macro saves the audit columns **before** it writes the trigger. If the trigger cannot be
   written, the exported rows are flipped to `Error` ("trigger not written ...") so the next run retries them.
6. **Trigger before files**: the flow checks that every listed file exists first. If not, nothing is sent and the
   trigger is parked in `trigger/retry/` (not `finished/`) until an operator copies it back into `trigger/`.
7. **Where errors go**: problems tied to rows are written to `ErrorMsg` (unknown vendor code, a vendor file that
   cannot be written, trigger not written) and the run continues. Problems that stop the whole run before any
   row is touched (empty or missing `BaseFolder`, missing sheet/table) only show a message box.

Trigger file contract (`samples/example_trigger.json`):

```json
{
  "schema_version": 1,
  "batch_id": "BATCH-20261120-093000",
  "created_at": "2026-11-20 09:30:00",
  "vendors": [
    {"vendor_id": "V001", "vendor_name": "Northwind Supplies", "vendor_slug": "Northwind_Supplies",
     "file": "out/BATCH-20261120-093000/V001_Northwind_Supplies_BATCH-20261120-093000.xlsx",
     "row_count": 7, "total_amount_thb": 151234.5}
  ],
  "total_rows": 7
}
```

## Design decisions: why a trigger file instead of an HTTP call?

| Decision | Reason |
|---|---|
| Shared folder as the only handoff | The macro needs no credentials, no URL, no premium connector. The HTTP trigger is a premium feature and its URL is a secret that would live inside a workbook. |
| JSON trigger file written last | It doubles as a manifest and as a "everything is ready" signal. Locally the files are written first; because sync order is not guaranteed, the flow still checks they exist (see 6 above). |
| Human in the loop (picker) | Ops decides which vendors go out today; automation does the repetitive part, not the judgement. |
| Moving the trigger to `finished/` | A visible, auditable processed marker that survives flow edits and run-history expiry. |
| Audit columns in the source table | Ops can see what happened per row without opening Power Automate. |
| Recipients looked up in the flow | Email addresses can change without touching the macro. |
| `vendor_slug` written by the macro | The flow uses the archive folder name verbatim; no string cleaning in the flow, so both sides always agree. |
| Missing recipients -> log and skip | One bad vendor must not block the rest of the batch. |

## Repository layout

| Path | Contents |
|---|---|
| `vba/modFollowUp.bas`, `vba/frmVendorPicker.frm` | The macro and the vendor picker (controls are built at runtime, so no binary `.frx` is needed). Folder paths come from the `Settings` sheet. |
| `flow/flow-definition.json`, `flow/flow-steps.md` | Illustrative flow definition with placeholder connections, plus an action-by-action rebuild guide. |
| `simulator/` | Python mirror of both sides (`exporter.py`, `flow_sim.py`) so behaviour is testable without Microsoft 365. Emails become `.eml` files. |
| `samples/` | `make_sample_workbook.py`, the generated `open_claims_sample.xlsx`, `example_trigger.json`. |
| `tests/` | pytest suite for idempotency, error reruns, save-before-trigger order, trigger-before-files, processed markers, missing recipients, schema, paths and file names. |

## Run the simulator and the tests

Python 3.8+ (tested on Python 3.8.9).

```bash
python -m venv .venv
.venv\Scriptsctivate          # Windows (cmd / PowerShell)
source .venv/bin/activate        # macOS / Linux
pip install -r requirements.txt

python -m simulator demo         # whole pipeline, round 1 AND round 2, on the sample data (work/demo/)
python -m pytest
python samples/make_sample_workbook.py   # regenerate the sample workbook
```

**Expected output of the demo.** The single command runs both rounds:

* Round 1: **5 vendor files** written, **4 emailed**, **1 skipped for no recipients** (V005 Lakeside Foods, logged),
  and **1 error row** (claim CN-1026 with the unmapped source code `ZZ99`).
* Round 2: "no new rows" and "nothing to do": nothing is exported or sent twice (the same 1 error row is reported again).

Look in `work/demo/shared/` for `out/`, `archive/`, `outbox/*.eml` and `trigger/finished/`.

## Set it up for real

1. **Workbook**: create sheets `OpenClaims`, `VendorMap`, `Recipients`, `Settings` with the columns shown in
   `samples/open_claims_sample.xlsx`; format each as a table named `tblOpenClaims`, `tblVendorMap`, `tblRecipients`.
   Save as `.xlsm`. In `Settings`, set `BaseFolder` to the local path of your synced SharePoint folder.
2. **Macro**: in the VBA editor, File > Import File for `vba/modFollowUp.bas` and `vba/frmVendorPicker.frm`.
   Assign `RunFollowUpExport` to a button.
3. **Folders**: create `trigger/`, `trigger/finished/`, `trigger/retry/`, `trigger/failed/`, `out/`, `archive/` in the SharePoint library (the flow's Move file steps fail if a target folder is missing) and sync it.
4. **Flow**: build it in the designer from `flow/flow-steps.md` (or import and repair `flow-definition.json`),
   pointing at your site, library and Recipients workbook; turn it on.
5. **Test** with one vendor first, then verify the email, the archive path and `trigger/finished/`.

## Known limitations

* Renaming `.tmp` to `.json` may surface in SharePoint as a **modify** event rather than a **create**, depending on
  the sync client. If the flow never fires, switch the trigger to "when a file is created **or modified**"; the
  `.json` condition keeps the `.tmp` file out, but the cloud flow has no `finished/` duplicate check (only the
  simulator does), so add one (see below) before relying on create-or-modify.
* The VBA code has **not been executed in this repository's CI**; only the Python mirror is tested. Treat the macro
  as a reviewed starting point and test it in Excel.
* `flow-definition.json` is an illustrative skeleton, not a verified export; connector parameter names vary by version.
* If the Ops user keeps the workbook open, a flow that updates it (to mark `Sent`) will hit a lock. The optional
  `Sent` write-back is therefore not in the JSON; `Exported` is enough for idempotency.
* A trigger file with the same name copied back into `trigger/` is only guarded in the simulator; add a metadata
  check in the cloud flow if that can happen.
* Retrying a vendor whose email failed means resetting its rows' `Status` (they are already `Exported`).
* A parked trigger in `trigger/retry/` is only re-run when someone copies it back into `trigger/` (or a scheduled sweep flow does). Copy rather than move:
  a moved file usually keeps its created date, so "when a file is created" may not fire again.
* Vendors without a Recipients row are skipped, and their rows stay `Exported` with the file left in `out/` - someone
  has to notice (the flow logs it; add a notification if you need one).
* Sample size is tiny; very large batches may hit connector throttling (loop concurrency is set to 1 on purpose).

## Credit and license

Created by Pavarot Chanok. MIT licensed, see `LICENSE`.
