# Reusing this repo

This project started as a small **IW29 → SharePoint xlsx** exporter. It now
also hosts several FPSO/ops automation features. Operator labels and the run
order live in [WORKFLOW.md](../WORKFLOW.md). Use this map when copying
patterns into another project, or when deciding what to keep enabled here.

## Core (safe to reuse as a toolkit)

| Module | Purpose |
| --- | --- |
| `sap.py` | SAP GUI Scripting: attach/logon, waits, status bar, popups |
| `config.py` | TOML config loader + validation |
| `credentials.py` | SSO / Windows Credential Manager |
| `files.py` | Atomic publish into synced folders |
| `xlsx.py` | Stdlib `.xlsx` writer (no Excel / openpyxl required) |
| `convert.py` | SAP list text → typed table |
| `source.py` | Source interface + `--mock` generator |
| `iw29.py` | IW29 driver (variant, filters, export) |
| `pipeline.py` | Orchestration, locking, housekeeping |
| `dataset.py` | Flat CSV for Power BI |
| `archive.py` | Retention / archive moves |
| `doctor.py` | `check` pre-flight |
| `screen_dump.py` | `inspect` live element ids |
| `cli.py` / `__main__.py` | CLI entry |
| `errors.py`, `lock.py`, `logging_setup.py` | Shared plumbing |

Entry points: `python -m iw29_export …`, `scripts/run_export.cmd`, `launch_app.cmd`.

Dependencies for core: `requirements.txt` (`pywin32` on Windows only).

## Optional product features

These are real, supported commands, but **not** required for basic IW29 export.
Another project can omit them (and their optional packages) without breaking the
core path.

| Feature | Modules | CLI | Extra deps |
| --- | --- | --- | --- |
| Desktop GUI | `gui.py` | `gui` | none |
| Master dashboard sync | `master_sync.py` | `sync-master` / `run` when enabled | none (Excel COM on Windows). Imported lazily; safe to omit if `[master_dashboard]` stays disabled |
| IW22 attachments | `iw22_attachments.py`, `notif_list.py`, `pdf_merge.py` | `iw22-attachments`, `iw22-merge-pdfs` | `pypdf` (merge) |
| IW22 PDF lookup / Scenario | `iw22_lookup.py`, `iw22_scenario.py` | `iw22-lookup` | `pypdf` (text) |
| IW22 description cleanup | `iw22_cleanup.py` | `iw22-cleanup` | none |
| IW22 coding priority | `iw22_priority.py` | `iw22-priority` | none |
| IW38 / IW39 harvest | `iw38.py` | `iw38` | none |
| IW38 KPI / FPSO dataset | `iw38_kpi.py` | `iw38-kpi` | none |
| Item class corrections | `item_class_fix.py` | `correct-item-class` | none |
| SharePoint / Fame+ harvest | `sp_attachments.py` | `sp-attachments` | `msal`, `pypdf` |
| Power BI Desktop publish | `scripts/powerbi/` | via FPSO pipeline | Power BI Desktop + optional Azure CLI token |

Install optional packages with `pip install -r requirements-optional.txt` only when
you need those features.

## Site-specific ops scripts

Keep if you run the FPSO scheduled pipeline; skip when reusing only the SAP
toolkit:

- `scripts/run_iw38_fpso_pipeline.cmd`
- `scripts/register_iw38_fpso_tasks.ps1`
- `scripts/powerbi/*`

## What was removed

Superseded CLV-only Power BI path and duplicate launchers (FPSO pipeline
replaced them). See `scripts/README.md`.

## Suggested reuse patterns

1. **Copy the toolkit:** `sap.py`, `files.py`, `xlsx.py`, `errors.py`,
   `logging_setup.py`, plus the thin patterns in `iw29.py` for a new transaction.
2. **Keep this repo as the host:** leave optional modules in place; disable
   unused config sections (`[sharepoint_attachments]`, `[iw38]`,
   `[master_dashboard]`). To skip Power BI refresh/publish on the FPSO pipeline,
   run `run_iw38_fpso_pipeline.cmd --no-pbi` (first argument). Removing
   `[powerbi]` from config alone does **not** disable that step.
3. **Do not** copy `scripts/powerbi/` unless the new project also drives Power BI
   Desktop UI automation — it is brittle and machine-specific.
