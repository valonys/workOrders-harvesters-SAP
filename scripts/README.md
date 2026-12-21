# Scripts

Canonical entry points for scheduled and one-click runs.
Job labels: [WORKFLOW.md](../WORKFLOW.md) or `python -m iw29_export catalog`.

| Script | Role |
| --- | --- |
| `run_export.cmd` | **Primary CLI wrapper** for Task Scheduler. Passes args to `python -m iw29_export …` |
| `run_iw22_priority.cmd` | Standalone IW22 QMCOD runner (same job as `iw22-priority`) |
| `../run_now.cmd` | Interactive one-click IW29 export (summary + pause). Used by Desktop shortcuts |
| `register_task.ps1` | Register an interactive Windows scheduled task for any CLI command |
| `create_shortcut.ps1` | Desktop shortcuts for IW29 run + GUI |
| `run_iw38_fpso_pipeline.cmd` | GIR+DAL+PAZ+CLV IW38 harvest → FPSO dataset → optional Power BI |
| `register_iw38_fpso_tasks.ps1` | Twice-daily schedule for the FPSO pipeline (also drops legacy CLV tasks) |
| `powerbi/` | Power BI Desktop refresh/publish helpers used by the FPSO pipeline |

## After updating this repo

Recreate Desktop shortcuts so they do not keep pointing at an old path:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\create_shortcut.ps1
```

If you previously registered the CLV-only schedule, remove those tasks (they
target the deleted `run_iw38_clv_pipeline.cmd`) and register the FPSO pipeline:

```powershell
schtasks /Delete /TN "SAP IW38 CLV Morning" /F
schtasks /Delete /TN "SAP IW38 CLV Evening" /F
powershell -ExecutionPolicy Bypass -File .\scripts\register_iw38_fpso_tasks.ps1
```

`register_iw38_fpso_tasks.ps1` also unregisters those legacy CLV task names when
it runs.

## Removed (superseded by the FPSO pipeline)

- `run_iw38_clv_pipeline.cmd`
- `register_iw38_clv_tasks.ps1`
- `refresh_clv_powerbi.ps1`
- `force_iw38_fpso_update.cmd` (thin wrapper; use `run_iw38_fpso_pipeline.cmd --no-pbi`)
