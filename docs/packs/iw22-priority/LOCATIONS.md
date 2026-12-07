# IW22 priority + cleanup file locations

Copy the `data/` files into the repo root `data/` folder (same place as cleanup).

## Folder map

```
workOrders-harvesters-SAP/
├── data/
│   ├── iw22_cleanup_notifications.txt   # cleanup input (notif list)
│   ├── iw22_cleanup_corrections.csv     # optional cleanup CSV/XLSX input
│   ├── iw22_cleanup_results_*.csv       # cleanup audit (auto-written)
│   ├── iw22_cleanup_results_*.xlsx
│   ├── iw22_priority_codes.csv          # priority input (Notification + 000x)
│   ├── CLV_TBR_Priority.xlsx            # original Excel (optional --list)
│   ├── iw22_priority_results_*.csv      # priority audit (auto-written)
│   └── iw22_priority_results_*.xlsx
└── reference/                           # not required to run
    └── iw22_notifs_prodPriority.vbs     # SAP GUI recording (QMCOD set)
```

## What goes where

| File | Role | Default path |
| --- | --- | --- |
| Priority list (CSV) | Input: col A notification, col B `0001`–`0004` | `data/iw22_priority_codes.csv` |
| Priority workbook | Same input as Excel | `data/CLV_TBR_Priority.xlsx` |
| Priority audit | Output after each run | `data/iw22_priority_results_*.csv` (+ `.xlsx`) |
| Cleanup list | Input for ST→SA | `data/iw22_cleanup_notifications.txt` |
| Cleanup audit | Output after each run | `data/iw22_cleanup_results_*.csv` (+ `.xlsx`) |
| VBS | Recording only; do not run for production batch | `reference/iw22_notifs_prodPriority.vbs` |

## Commands (from repo root, Windows + SAP GUI)

```bat
REM dry-run priority list
python -m iw29_export iw22-priority --dry-run

REM smoke a few
python -m iw29_export iw22-priority --limit 3

REM full list (default data/iw22_priority_codes.csv)
python -m iw29_export iw22-priority

REM use the Excel workbook instead
python -m iw29_export iw22-priority --list data\CLV_TBR_Priority.xlsx
```

Cleanup stays separate:

```bat
python -m iw29_export iw22-cleanup --dry-run
python -m iw29_export iw22-cleanup
```
