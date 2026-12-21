# Data files

Inputs live in labelled folders. Runtime audits stay at `data/` root so older
runs and `[plan_reports]` keep working.

| Path | Used by |
| --- | --- |
| `iw22/cleanup_notifications.txt` | `iw22-cleanup` |
| `iw22/cleanup_corrections.csv` | `iw22-cleanup --list …` |
| `iw22/priority_codes.csv` | `iw22-priority` |
| `item_class/corrections.csv` | `correct-item-class` |

See [WORKFLOW.md](../WORKFLOW.md).
