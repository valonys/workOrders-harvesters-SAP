# Harvester workflow

This is the map of every job in the repo. Print the same catalog from a terminal:

```bat
python -m iw29_export catalog
```

The Python package is still named `iw29_export` because the project started as an
IW29 exporter. Jobs are grouped by SAP transaction below.

## How to run anything

From the project folder on the Windows SAP machine:

```bat
set PYTHONPATH=%CD%\src
python -m iw29_export catalog
python -m iw29_export check
python -m iw29_export <command>
```

Or:

```bat
scripts\run_export.cmd <command>
```

Write jobs that change SAP (`iw22-cleanup`, `iw22-priority`) always start with
`--dry-run`, then `--limit 3`, then the full list.

## Operator sequence

1. `check` — SAP, folders, credentials.
2. `run` — **IW29** notification list export.
3. **IW22** as needed:
   - `iw22-attachments` → `iw22-merge-pdfs` → `iw22-lookup`
   - `iw22-cleanup` (description `/ST/` → `/SA/`)
   - `iw22-priority` (`VIQMEL-QMCOD` = `0001`–`0004`)
4. `iw38` then `iw38-kpi` — **IW39** order lists (folder/CLI still say IW38).
5. **IP10 / IP02** — `ip10`, `ip10-middle`, `ip10-internal`, `ip10-called`, `ip10-wo`, `ip02`.
6. `ih06` — functional-location inspection-plan check. `ih06-report` — tag to plan, order, and notification report.
7. `sp-attachments` — SharePoint Fame+ documents (no SAP GUI).

## Catalog

The tables below are generated from `src/iw29_export/catalog.py`. If a label
changes, update that file and regenerate this page.

<!-- catalog:start -->
# Harvester workflow

This repo is a SAP GUI harvester suite. The Python package is still named `iw29_export` because it started as an IW29 exporter.

Start here:

```bat
python -m iw29_export catalog
python -m iw29_export check
```

## IW29 notifications

| Command | SAP | Label | What it does | Reads | Writes |
| --- | --- | --- | --- | --- | --- |
| `run` | IW29 | Notification list export | Runs IW29 (display notifications), exports the ALV list, and publishes a typed workbook into the SharePoint-synced folder. | config.toml selection / variant | IW29_{system}_{date}.xlsx + dataset CSV |
| `sync-master` | — | Master dashboard refresh | Copies the latest IW29 harvest columns A:N into the master workbook Open_NINC sheet. Does not open SAP. | latest IW29 workbook | master Open_NINC sheet |

## IW22 notifications

| Command | SAP | Label | What it does | Reads | Writes |
| --- | --- | --- | --- | --- | --- |
| `iw22-attachments` | IW22 | Notification GOS attachment harvest | Opens each notification in IW22 and downloads its GOS attachments (reports/PDFs) for the configured FPSO batches. | notification list(s) in config [iw22_attachments] | iw22_attachments/<batch>/<notif>(n).ext |
| `iw22-merge-pdfs` | — | Notification PDF merge | Merges notif(1).pdf + notif(2).pdf + … into one notif.pdf per batch folder. Does not open SAP. | harvested IW22 attachment folders | notif.pdf |
| `iw22-lookup` | — | Notification lookup + Scenario | Rebuilds per-FPSO Excel lookup lists from harvested IW22 PDFs and writes a one-line Scenario summary per notification. | harvested IW22 PDFs | iw22_notification_lookup*.xlsx |
| `iw22-cleanup` | IW22 | Notification description cleanup | Opens each notification in IW22 and rewrites VIQMEL-QMTXT. Default mode swaps /ST/ to /SA/ and leaves /SA/ unchanged. Always dry-run first; the audit CSV keeps Previous Description. | data/iw22/cleanup_notifications.txt (or corrections CSV/XLSX) | data/iw22_cleanup_results_*.csv / .xlsx |
| `iw22-priority` | IW22 | Notification coding priority (QMCOD) | Opens each notification in IW22 and sets VIQMEL-QMCOD to the 000-numbered code from the list (0001–0004). Separate from description cleanup. Always dry-run first. | data/iw22/priority_codes.csv (Notification + code) | data/iw22_priority_results_*.csv / .xlsx |

## IW39 / IW38 work orders

| Command | SAP | Label | What it does | Reads | Writes |
| --- | --- | --- | --- | --- | --- |
| `iw38` | IW39 | Work-order list harvest | Runs IW39 (display orders), not IW38. The CLI name and OneDrive folder stay IW38 because that is the historical ops name. Harvests GIR/DAL/PAZ/CLV PG2026 variants. | [iw38] variants in config.toml | IW38_{system}_{variant}.xlsx + FPSO_wo_fact.csv |
| `iw38-kpi` | — | Work-order KPI workbook | Rebuilds Performance / Backlog KPI workbooks from the latest IW39 harvest. Does not open SAP. | IW38 harvest workbooks | KPI workbook under the IW38 folder |
| `correct-item-class` | — | Work-order Item Class correction | Remaps Campaign work orders that were stored as Pressure Vessel (VII) in the FPSO lookup/fact CSVs. Re-applied after each IW39 harvest. | data/item_class/corrections.csv | FPSO_item_class_lookup.csv + FPSO_wo_fact.csv |

## IP10 / IP02 maintenance plans

| Command | SAP | Label | What it does | Reads | Writes |
| --- | --- | --- | --- | --- | --- |
| `ip10` | IP10 | Maintenance-plan next PlanDate | Opens each maintenance plan in IP10 and records the next PlanDate that is still on or after today and not Complete, plus the latest completion date and due packages. | data/ip10/maintenance_plans.txt | data/ip10_plan_dates.csv / .xlsx |
| `ip10-middle` | IP10 | Maintenance-plan PlanDate this year | Same IP10 read as ip10, but keeps this year's PlanDate, including a date on or before today. | data/ip10/maintenance_plans.txt | data/ip10_middle_dates.csv / .xlsx |
| `ip10-internal` | IP02 | Intrusive / internal item calls | Opens each plan in IP02 and harvests Schedule-call dates only for items whose description is Intrusive or Internal. Non Intrusive items are skipped. | data/ip10/maintenance_plans.txt | data/ip10_internal_plan_dates.csv + item log |
| `ip10-called` | IP10 | Called 2027 schedules and work orders | For 2027 calls: reads the WPM work order on Called rows, releases Hold rows, then runs one IW38/IW39 batch to fill remaining orders. This command writes to SAP when it releases a call. | data/ip10/maintenance_plans.txt | data/ip10_called_orders.csv / .xlsx |
| `ip10-wo` | IP10 | WPM work orders from Called rows | Opens IP10 Calls for every Called row and records the WPM work order. Releases 2027 Hold rows first. Does not open IW38. | data/ip10/wo_plans.txt | data/ip10_wo_orders.csv / .xlsx |
| `ip02` | IP02 | All maintenance-item calls | Opens each plan in IP02 and harvests every item's upcoming calls, including Non Intrusive items. One plan may have one item or several. | data/ip10/maintenance_plans.txt | data/ip02_plan_dates.csv + item log |

## IH06 functional locations

| Command | SAP | Label | What it does | Reads | Writes |
| --- | --- | --- | --- | --- | --- |
| `ih06` | IH06 | Functional-location inspection-plan check | Opens IH06 for each tag, searches *tag*, and checks Environment > Maintenance item. A non-empty item list means the functional location has an inspection plan. | data/ih06/tags.txt | data/ih06_inspection_plans.csv / .xlsx |
| `ih06-report` | IH06 / IP02 / IW33 | Tag to plan, order, and notification report | For each tag, searches IH06 as *tag*, opens the functional location and its maintenance items, reads every schedule call on IP02, and records the Calls work order, notification, and attachment names. Reopens the order in IW33 when the call screen did not show the notification. Summarizes the descriptions and report text it found into one findings note per tag. The note uses fixed rules now; a later language model can fill the same summary. Each harvest replaces that tag's cached reports and does not keep older copies. | data/ih06/report_tags.txt | data/ih06_tag_report.csv / .xlsx (Findings sheet) |

## SharePoint

| Command | SAP | Label | What it does | Reads | Writes |
| --- | --- | --- | --- | --- | --- |
| `sp-attachments` | — | SharePoint Fame+ tag harvest | Searches a SharePoint site for Fame+/equipment tags and downloads matching documents. Uses Microsoft Graph, not SAP GUI. | Fame+ tag list + [sharepoint_attachments] | sp_attachments/<tag>.pdf |

## Setup and inspect

| Command | SAP | Label | What it does | Reads | Writes |
| --- | --- | --- | --- | --- | --- |
| `check` | any | Pre-flight check | Verifies SAP, folders, credentials, and config. Touches nothing. | config.toml | console report |
| `inspect` | configured | Live screen-id dump | Opens the configured SAP transaction and writes every element id, label, and tooltip so a drifted screen can be corrected. | live SAP GUI screen | logs/screen_dump.txt |
| `archive` | — | Report housekeeping | Files away old IW29 workbooks and deletes expired archives. | export folder | archive/YYYY/MM/ |
| `gui` | IW29 / IW39 | Desktop window | Opens the one-window app for an IW29 export or IW39 FPSO update. | config.toml | same outputs as run / iw38 |
| `catalog` | — | This catalog | Prints every job, SAP transaction, label, and description. | catalog.py | console |
| `store-password` | — | Save SAP password | Stores the SAP password in Windows Credential Manager. | prompt | Credential Manager |
| `forget-password` | — | Remove SAP password | Deletes the stored SAP password. | Credential Manager | — |

## Operator sequence

1. `check` — confirm SAP and folders.
2. `run` — IW29 notification list.
3. IW22 jobs as needed: attachments → merge → lookup; cleanup; priority.
4. `iw38` then `iw38-kpi` — IW39 order lists and KPIs.
5. IP10 / IP02 — maintenance-plan PlanDates, item calls, called work orders.
6. `ih06` — functional-location inspection-plan check. `ih06-report` — tag to plan, order, and notification report.
7. `sp-attachments` — Fame+ documents from SharePoint.

IW22 write jobs (`iw22-cleanup`, `iw22-priority`):

```bat
python -m iw29_export iw22-cleanup --dry-run
python -m iw29_export iw22-priority --dry-run
python -m iw29_export iw22-priority --limit 3
```

## SAP transactions not automated here

| Code | Note |
| --- | --- |
| IH01 | Functional location structure — not automated here |
| IH08 | Display functional locations (list) — not automated here |
| IP01 | Create maintenance plan — not automated here |
| IP03 | Display maintenance plan — this repo uses IP02 to change/read items |
| IP16 | Display maintenance plans (list) — not automated here |
| IP24 | Scheduling overview list — not automated here |
| IP30 | Deadline monitoring — not automated here |
| IW23 | Display notification — this repo uses IW22 to change, IW29 to list |
| IW33 | Display order — ih06-report reopens a called order; iw38 lists orders in IW39 |
| IW38 | Change order — the CLI name iw38 actually runs IW39 list harvest |

## Data folders

| Path | Role |
| --- | --- |
| `data/iw22/cleanup_notifications.txt` | IW22 cleanup input |
| `data/iw22/cleanup_corrections.csv` | Optional explicit descriptions |
| `data/iw22/priority_codes.csv` | IW22 QMCOD input (Notification + 000N) |
| `data/item_class/corrections.csv` | Item Class remaps |
| `data/ip10/maintenance_plans.txt` | IP10 / IP02 plan list |
| `data/ip10/wo_plans.txt` | IP10 work-order harvest list |
| `data/ih06/tags.txt` | IH06 functional-location tags |
| `data/ih06/report_tags.txt` | IH06 tags for the order and notification report |
| `data/ih06/findings_cache/` | Latest report files and one findings summary per tag |
| `data/iw22_cleanup_results_*.csv` | Cleanup audit (runtime) |
| `data/iw22_priority_results_*.csv` | Priority audit (runtime) |

Old flat paths (`data/iw22_cleanup_notifications.txt`, `data/iw22_priority_codes.csv`) still work if the new files are missing.

Canonical runner: `python -m iw29_export <command>` or `scripts\run_export.cmd <command>`.
<!-- catalog:end -->

## Local project name

Your Windows folder may still be called `sap-iw29-export`. That is the same
project. Use that folder as the working directory; do not look for a second
`workOrders-harvesters-SAP` folder unless you cloned the GitHub repo under that
name.
