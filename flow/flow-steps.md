# Flow steps - rebuild guide

`flow-definition.json` is an **illustrative skeleton** in Power Automate / Logic Apps definition style. All
identifiers are placeholders (`<sharepoint-site-url>`, `<connection-ref>`, `<library>`, `<drive-id>`,
`<workbook-file-id>`). Connector operation names and parameter shapes change between connector versions, so
the most reliable way to use it is to rebuild the flow in the designer using the steps below and use the JSON as
a map. The Python reference (`simulator/flow_sim.py`) is the executable spec of the same behaviour.

Shared folder layout (a SharePoint library synced to the Ops machine with OneDrive):

```
FollowUp/
  trigger/            <BatchID>.json          <- macro writes, flow consumes
  trigger/finished/   <BatchID>.json          <- processed marker
  trigger/retry/      <BatchID>.json          <- arrived before its files; parked, not processed
  trigger/failed/     <BatchID>.json          <- unreadable / invalid JSON
  out/<BatchID>/      <VendorID>_<Name>_<BatchID>.xlsx
  archive/<vendor_slug>/<YYYY>/<MM>/<file>.xlsx
```

## Trigger file contract

Each vendor entry carries `vendor_id`, `vendor_name`, **`vendor_slug`**, `file`, `row_count`, `total_amount_thb`.
`vendor_slug` is the vendor name already cleaned of illegal file-name characters by the macro. The flow uses it
**verbatim** as the archive folder name: no `replace()` / cleaning logic lives in the flow, so the macro and the
flow can never disagree on a folder name.

## Actions

| # | Action | Connector | What it does / why |
|---|--------|-----------|--------------------|
| 0 | **When a file is created (properties only)** - trigger | SharePoint | Folder `FollowUp/trigger`, **subfolders off**. Add a trigger condition `endsWith(toLower(triggerOutputs()?['body/{FilenameWithExtension}']), '.json')` so the macro's `.json.tmp` file is ignored. Because `finished/`, `retry/` and `failed/` are subfolders, moving a file there cannot re-fire the flow. |
| 1 | **Get file content** | SharePoint | Reads the trigger file by `Identifier`. |
| 2 | **Parse JSON** | Data Operations | Content `json(base64ToString(...))`; schema from `samples/example_trigger.json` ("Generate from sample"). |
| 2b | **Move file** to `trigger/failed/` | SharePoint | Run after = **Parse JSON failed**. A bad file is parked instead of sitting in `trigger/` looking unprocessed. |
| 3 | **Delay** 2 min, then **Initialize variable** `MissingCount = 0` | Control | Grace period for OneDrive/SharePoint sync (see "Sync order" below). |
| 4 | **Apply to each** vendor: **Get file metadata using path** | SharePoint | One lookup per vendor file with `row_count > 0`. A failed lookup (run after = failed) increments `MissingCount`. |
| 5 | **Condition** `MissingCount = 0` | Control | **No** -> **Move file** trigger to `trigger/retry/` and stop (nothing is emailed, nothing is half-processed). **Yes** -> steps 6-7. |
| 6 | **Apply to each** `vendors` (concurrency 1) | Control | Concurrency 1 keeps run history readable and avoids Excel connector throttling. |
| 6a | **List rows present in a table** | Excel Online (Business) | Recipients table, **Filter Query** `VendorID eq '<vendor_id>'`: gives To / CC. |
| 6b | **Condition** | Control | `length(value) > 0` **and** `row_count > 0`. The No branch only logs (Compose): a missing recipient row must not stop other vendors. |
| 6c | **Get file content using path** | SharePoint | `FollowUp/` + `file` from the JSON. |
| 6d | **Send an email (V2)** | Office 365 Outlook | To / Cc from the Recipients row (semicolon separated), subject `Open claims follow-up - <vendor> - <batch>`, attachment = vendor file. |
| 6e | **Create new folder** x3 | SharePoint | `archive/<vendor_slug>`, then `/<YYYY>`, then `/<MM>`. Year and month come from the trigger's `created_at` (not `utcNow()`), so a delayed run archives where Ops expects. Run after = succeeded **or failed**: an existing folder is not an error. |
| 6f | **Move file** | SharePoint | Vendor file -> `archive/<vendor_slug>/<YYYY>/<MM>/`. Only reached after the email was sent, so an unsent file stays in `out/`. |
| 7 | **Move file** trigger -> `trigger/finished/` | SharePoint | **Processed marker.** Run after the loop = succeeded **or failed**, so one bad vendor never makes the whole trigger retry forever (that would email the other vendors twice). Failures stay visible in run history. |

## Sync order: trigger before files

OneDrive/SharePoint sync does not guarantee that the macro's files arrive before the trigger. A flow that emailed
"whatever exists" would silently drop vendors. So the flow (and `flow_sim.py`) checks **every** listed file
(`row_count > 0`) before doing anything. If any is missing:

* the trigger is **not** moved to `finished/` and nothing is sent;
* it is moved to `trigger/retry/` (chosen over "leave it in `trigger/`" because a "file created" trigger fires
  once per file: a file left in place would never be re-evaluated, but a file in `retry/` is an explicit,
  visible work queue);
* once the files have arrived, an operator (or a scheduled sweep flow) copies the file back to `trigger/` (then deletes
  the one in `retry/`), which fires the flow again. Copy rather than move: a moved file usually keeps its created
  date, so the "when a file is created" trigger may not fire. `finished/` stays reserved for triggers that were really processed.

## Optional: write `Sent` back to the workbook

The simulator marks rows `Sent` after the email goes out (`mark_sent=True`). In the real flow this is an
Excel Online "Update a row" keyed on `ClaimNo`. It is optional and **not** in the JSON skeleton, because the
workbook is usually open on the Ops user's desktop (Excel Online then returns a lock error). If you skip it,
rows simply stay `Exported`, which is enough for idempotency.

## Testing the rebuilt flow

1. Turn the flow on, then copy `samples/example_trigger.json` (edit file names to match files that really exist in `out/`) into `trigger/`.
2. Check run history: one email per vendor, files moved to `archive/...`, trigger in `trigger/finished/`.
3. Copy a trigger whose files do not exist: it must end up in `trigger/retry/` with nothing sent.
4. Copy the same finished trigger back into `trigger/`: the flow fires again. This is why the macro always
   writes a **new BatchID** per run and why the simulator ignores a name already in `finished/`. In the cloud flow
   add a "Get file metadata using path" check on `trigger/finished/<name>` + Condition if you want the same guard.
5. Add a vendor with no Recipients row and confirm it is logged and skipped.
