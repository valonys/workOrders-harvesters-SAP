# Scripts

Canonical entry points for scheduled and one-click runs.

| Script | Role |
| --- | --- |
| `run_export.cmd` | **Primary CLI wrapper.** Passes args to `python -m iw29_export …` |
| `register_task.ps1` | Register an interactive Windows scheduled task for any CLI command |
| `create_shortcut.ps1` | Desktop shortcuts for IW29 run + GUI |
| `run_iw38_fpso_pipeline.cmd` | GIR+DAL+PAZ+CLV IW38 harvest → FPSO dataset → optional Power BI |
| `register_iw38_fpso_tasks.ps1` | Twice-daily schedule for the FPSO pipeline |
| `powerbi/` | Power BI Desktop refresh/publish helpers used by the FPSO pipeline |

Removed (superseded by the FPSO pipeline):

- `run_iw38_clv_pipeline.cmd`
- `register_iw38_clv_tasks.ps1`
- `refresh_clv_powerbi.ps1`
- `force_iw38_fpso_update.cmd` (thin wrapper; use `run_iw38_fpso_pipeline.cmd --no-pbi`)
- root `run_now.cmd` (use `run_export.cmd run`)
