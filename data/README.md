# Data files

Inputs live in labelled folders. Runtime audits stay at `data/` root so older
runs and `[plan_reports]` keep working.

| Path | Used by |
| --- | --- |
| `iw22/cleanup_notifications.txt` | `iw22-cleanup` |
| `iw22/cleanup_corrections.csv` | `iw22-cleanup --list …` |
| `iw22/priority_codes.csv` | `iw22-priority` |
| `item_class/corrections.csv` | `correct-item-class` |
| `ip10/maintenance_plans.txt` | `ip10` / `ip10-middle` / `ip10-internal` / `ip10-called` / `ip02` |
| `ip10/wo_plans.txt` | `ip10-wo` |
| `ih06/tags.txt` | `ih06` |
| `ih06/report_tags.txt` | `ih06-report` |
| `ih06/findings_cache/` | Latest IH06 report files and one findings summary per tag |

See [WORKFLOW.md](../WORKFLOW.md).
