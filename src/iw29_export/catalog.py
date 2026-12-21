"""Single source of truth for every harvester / ops command in this repo.

The CLI, ``WORKFLOW.md``, and ``python -m iw29_export catalog`` all read this
list so labels and descriptions cannot drift apart.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable, List, Sequence, Tuple


@dataclass(frozen=True)
class Harvester:
    """One runnable job."""

    command: str
    sap: str
    label: str
    does: str
    reads: str
    writes: str
    group: str
    sap_gui: bool = True


# Order is the operator workflow, not alphabetical.
HARVESTERS: Tuple[Harvester, ...] = (
    Harvester(
        command="run",
        sap="IW29",
        label="Notification list export",
        does=(
            "Runs IW29 (display notifications), exports the ALV list, and "
            "publishes a typed workbook into the SharePoint-synced folder."
        ),
        reads="config.toml selection / variant",
        writes="IW29_{system}_{date}.xlsx + dataset CSV",
        group="IW29 notifications",
    ),
    Harvester(
        command="sync-master",
        sap="—",
        label="Master dashboard refresh",
        does=(
            "Copies the latest IW29 harvest columns A:N into the master "
            "workbook Open_NINC sheet. Does not open SAP."
        ),
        reads="latest IW29 workbook",
        writes="master Open_NINC sheet",
        group="IW29 notifications",
        sap_gui=False,
    ),
    Harvester(
        command="iw22-attachments",
        sap="IW22",
        label="Notification GOS attachment harvest",
        does=(
            "Opens each notification in IW22 and downloads its GOS "
            "attachments (reports/PDFs) for the configured FPSO batches."
        ),
        reads="notification list(s) in config [iw22_attachments]",
        writes="iw22_attachments/<batch>/<notif>(n).ext",
        group="IW22 notifications",
    ),
    Harvester(
        command="iw22-merge-pdfs",
        sap="—",
        label="Notification PDF merge",
        does=(
            "Merges notif(1).pdf + notif(2).pdf + … into one notif.pdf per "
            "batch folder. Does not open SAP."
        ),
        reads="harvested IW22 attachment folders",
        writes="notif.pdf",
        group="IW22 notifications",
        sap_gui=False,
    ),
    Harvester(
        command="iw22-lookup",
        sap="—",
        label="Notification lookup + Scenario",
        does=(
            "Rebuilds per-FPSO Excel lookup lists from harvested IW22 PDFs "
            "and writes a one-line Scenario summary per notification."
        ),
        reads="harvested IW22 PDFs",
        writes="iw22_notification_lookup*.xlsx",
        group="IW22 notifications",
        sap_gui=False,
    ),
    Harvester(
        command="iw22-cleanup",
        sap="IW22",
        label="Notification description cleanup",
        does=(
            "Opens each notification in IW22 and rewrites VIQMEL-QMTXT. "
            "Default mode swaps /ST/ to /SA/ and leaves /SA/ unchanged. "
            "Always dry-run first; the audit CSV keeps Previous Description."
        ),
        reads="data/iw22/cleanup_notifications.txt (or corrections CSV/XLSX)",
        writes="data/iw22_cleanup_results_*.csv / .xlsx",
        group="IW22 notifications",
    ),
    Harvester(
        command="iw22-priority",
        sap="IW22",
        label="Notification coding priority (QMCOD)",
        does=(
            "Opens each notification in IW22 and sets VIQMEL-QMCOD to the "
            "000-numbered code from the list (0001–0004). Separate from "
            "description cleanup. Always dry-run first."
        ),
        reads="data/iw22/priority_codes.csv (Notification + code)",
        writes="data/iw22_priority_results_*.csv / .xlsx",
        group="IW22 notifications",
    ),
    Harvester(
        command="iw38",
        sap="IW39",
        label="Work-order list harvest",
        does=(
            "Runs IW39 (display orders), not IW38. The CLI name and OneDrive "
            "folder stay IW38 because that is the historical ops name. "
            "Harvests GIR/DAL/PAZ/CLV PG2026 variants."
        ),
        reads="[iw38] variants in config.toml",
        writes="IW38_{system}_{variant}.xlsx + FPSO_wo_fact.csv",
        group="IW39 / IW38 work orders",
    ),
    Harvester(
        command="iw38-kpi",
        sap="—",
        label="Work-order KPI workbook",
        does=(
            "Rebuilds Performance / Backlog KPI workbooks from the latest "
            "IW39 harvest. Does not open SAP."
        ),
        reads="IW38 harvest workbooks",
        writes="KPI workbook under the IW38 folder",
        group="IW39 / IW38 work orders",
        sap_gui=False,
    ),
    Harvester(
        command="correct-item-class",
        sap="—",
        label="Work-order Item Class correction",
        does=(
            "Remaps Campaign work orders that were stored as Pressure Vessel "
            "(VII) in the FPSO lookup/fact CSVs. Re-applied after each IW39 harvest."
        ),
        reads="data/item_class/corrections.csv",
        writes="FPSO_item_class_lookup.csv + FPSO_wo_fact.csv",
        group="IW39 / IW38 work orders",
        sap_gui=False,
    ),
    Harvester(
        command="ip10",
        sap="IP10",
        label="Maintenance-plan next PlanDate",
        does=(
            "Opens each maintenance plan in IP10 and records the next PlanDate "
            "that is still on or after today and not Complete, plus the latest "
            "completion date and due packages."
        ),
        reads="data/ip10/maintenance_plans.txt",
        writes="data/ip10_plan_dates.csv / .xlsx",
        group="IP10 / IP02 maintenance plans",
    ),
    Harvester(
        command="ip10-middle",
        sap="IP10",
        label="Maintenance-plan PlanDate this year",
        does=(
            "Same IP10 read as ip10, but keeps this year's PlanDate, including "
            "a date on or before today."
        ),
        reads="data/ip10/maintenance_plans.txt",
        writes="data/ip10_middle_dates.csv / .xlsx",
        group="IP10 / IP02 maintenance plans",
    ),
    Harvester(
        command="ip10-internal",
        sap="IP02",
        label="Intrusive / internal item calls",
        does=(
            "Opens each plan in IP02 and harvests Schedule-call dates only for "
            "items whose description is Intrusive or Internal. Non Intrusive "
            "items are skipped."
        ),
        reads="data/ip10/maintenance_plans.txt",
        writes="data/ip10_internal_plan_dates.csv + item log",
        group="IP10 / IP02 maintenance plans",
    ),
    Harvester(
        command="ip10-called",
        sap="IP10",
        label="Called 2027 schedules and work orders",
        does=(
            "For 2027 calls: reads the WPM work order on Called rows, releases "
            "Hold rows, then runs one IW38/IW39 batch to fill remaining orders. "
            "This command writes to SAP when it releases a call."
        ),
        reads="data/ip10/maintenance_plans.txt",
        writes="data/ip10_called_orders.csv / .xlsx",
        group="IP10 / IP02 maintenance plans",
    ),
    Harvester(
        command="ip10-wo",
        sap="IP10",
        label="WPM work orders from Called rows",
        does=(
            "Opens IP10 Calls for every Called row and records the WPM work "
            "order. Releases 2027 Hold rows first. Does not open IW38."
        ),
        reads="data/ip10/wo_plans.txt",
        writes="data/ip10_wo_orders.csv / .xlsx",
        group="IP10 / IP02 maintenance plans",
    ),
    Harvester(
        command="ip02",
        sap="IP02",
        label="All maintenance-item calls",
        does=(
            "Opens each plan in IP02 and harvests every item's upcoming calls, "
            "including Non Intrusive items. One plan may have one item or several."
        ),
        reads="data/ip10/maintenance_plans.txt",
        writes="data/ip02_plan_dates.csv + item log",
        group="IP10 / IP02 maintenance plans",
    ),
    Harvester(
        command="ih06",
        sap="IH06",
        label="Functional-location inspection-plan check",
        does=(
            "Opens IH06 for each tag, searches *tag*, and checks Environment > "
            "Maintenance item. A non-empty item list means the functional "
            "location has an inspection plan."
        ),
        reads="data/ih06/tags.txt",
        writes="data/ih06_inspection_plans.csv / .xlsx",
        group="IH06 functional locations",
    ),
    Harvester(
        command="ih06-report",
        sap="IH06 / IP02 / IW33",
        label="Tag to plan, order, and notification report",
        does=(
            "For each tag, searches IH06 as *tag*, opens the functional "
            "location and its maintenance items, reads every schedule call "
            "on IP02, and records the Calls work order, notification, and "
            "attachment names. Reopens the order in IW33 when the call "
            "screen did not show the notification. Summarizes the "
            "descriptions and report text it found into one findings note "
            "per tag. The note uses fixed rules now; a later language model "
            "can fill the same summary. Each harvest replaces that tag's "
            "cached reports and does not keep older copies."
        ),
        reads="data/ih06/report_tags.txt",
        writes="data/ih06_tag_report.csv / .xlsx (Findings sheet)",
        group="IH06 functional locations",
    ),
    Harvester(
        command="sp-attachments",
        sap="—",
        label="SharePoint Fame+ tag harvest",
        does=(
            "Searches a SharePoint site for Fame+/equipment tags and "
            "downloads matching documents. Uses Microsoft Graph, not SAP GUI."
        ),
        reads="Fame+ tag list + [sharepoint_attachments]",
        writes="sp_attachments/<tag>.pdf",
        group="SharePoint",
        sap_gui=False,
    ),
    Harvester(
        command="check",
        sap="any",
        label="Pre-flight check",
        does="Verifies SAP, folders, credentials, and config. Touches nothing.",
        reads="config.toml",
        writes="console report",
        group="Setup and inspect",
        sap_gui=False,
    ),
    Harvester(
        command="inspect",
        sap="configured",
        label="Live screen-id dump",
        does=(
            "Opens the configured SAP transaction and writes every element "
            "id, label, and tooltip so a drifted screen can be corrected."
        ),
        reads="live SAP GUI screen",
        writes="logs/screen_dump.txt",
        group="Setup and inspect",
    ),
    Harvester(
        command="archive",
        sap="—",
        label="Report housekeeping",
        does="Files away old IW29 workbooks and deletes expired archives.",
        reads="export folder",
        writes="archive/YYYY/MM/",
        group="Setup and inspect",
        sap_gui=False,
    ),
    Harvester(
        command="gui",
        sap="IW29 / IW39",
        label="Desktop window",
        does="Opens the one-window app for an IW29 export or IW39 FPSO update.",
        reads="config.toml",
        writes="same outputs as run / iw38",
        group="Setup and inspect",
    ),
    Harvester(
        command="catalog",
        sap="—",
        label="This catalog",
        does="Prints every job, SAP transaction, label, and description.",
        reads="catalog.py",
        writes="console",
        group="Setup and inspect",
        sap_gui=False,
    ),
    Harvester(
        command="store-password",
        sap="—",
        label="Save SAP password",
        does="Stores the SAP password in Windows Credential Manager.",
        reads="prompt",
        writes="Credential Manager",
        group="Setup and inspect",
        sap_gui=False,
    ),
    Harvester(
        command="forget-password",
        sap="—",
        label="Remove SAP password",
        does="Deletes the stored SAP password.",
        reads="Credential Manager",
        writes="—",
        group="Setup and inspect",
        sap_gui=False,
    ),
)

NOT_IN_THIS_REPO: Tuple[Tuple[str, str], ...] = (
    ("IH01", "Functional location structure — not automated here"),
    ("IH08", "Display functional locations (list) — not automated here"),
    ("IP01", "Create maintenance plan — not automated here"),
    ("IP03", "Display maintenance plan — this repo uses IP02 to change/read items"),
    ("IP16", "Display maintenance plans (list) — not automated here"),
    ("IP24", "Scheduling overview list — not automated here"),
    ("IP30", "Deadline monitoring — not automated here"),
    ("IW23", "Display notification — this repo uses IW22 to change, IW29 to list"),
    ("IW33", "Display order — ih06-report reopens a called order; iw38 lists orders in IW39"),
    ("IW38", "Change order — the CLI name iw38 actually runs IW39 list harvest"),
)


def groups() -> List[str]:
    seen: List[str] = []
    for item in HARVESTERS:
        if item.group not in seen:
            seen.append(item.group)
    return seen


def by_command(command: str) -> Harvester:
    for item in HARVESTERS:
        if item.command == command:
            return item
    raise KeyError(command)


def format_catalog(*, markdown: bool = False) -> str:
    lines: List[str] = []
    if markdown:
        lines.append("# Harvester workflow")
        lines.append("")
        lines.append(
            "This repo is a SAP GUI harvester suite. The Python package is still "
            "named `iw29_export` because it started as an IW29 exporter."
        )
        lines.append("")
        lines.append("Start here:")
        lines.append("")
        lines.append("```bat")
        lines.append("python -m iw29_export catalog")
        lines.append("python -m iw29_export check")
        lines.append("```")
        lines.append("")
    else:
        lines.append("SAP harvesters in this repo")
        lines.append("Package name iw29_export is historical (started as IW29 export).")
        lines.append("")

    for group in groups():
        if markdown:
            lines.append(f"## {group}")
            lines.append("")
            lines.append("| Command | SAP | Label | What it does | Reads | Writes |")
            lines.append("| --- | --- | --- | --- | --- | --- |")
            for item in HARVESTERS:
                if item.group != group:
                    continue
                lines.append(
                    f"| `{item.command}` | {item.sap} | {item.label} | "
                    f"{item.does} | {item.reads} | {item.writes} |"
                )
            lines.append("")
        else:
            lines.append(group)
            lines.append("-" * len(group))
            for item in HARVESTERS:
                if item.group != group:
                    continue
                gui = "SAP GUI" if item.sap_gui else "no SAP GUI"
                lines.append(f"  {item.command}")
                lines.append(f"    SAP: {item.sap}    {gui}")
                lines.append(f"    {item.label}")
                lines.append(f"    {item.does}")
                lines.append(f"    reads:  {item.reads}")
                lines.append(f"    writes: {item.writes}")
                lines.append("")

    if markdown:
        lines.append("## Operator sequence")
        lines.append("")
        lines.append("1. `check` — confirm SAP and folders.")
        lines.append("2. `run` — IW29 notification list.")
        lines.append("3. IW22 jobs as needed: attachments → merge → lookup; cleanup; priority.")
        lines.append("4. `iw38` then `iw38-kpi` — IW39 order lists and KPIs.")
        lines.append("5. IP10 / IP02 — maintenance-plan PlanDates, item calls, called work orders.")
        lines.append(
            "6. `ih06` — functional-location inspection-plan check. "
            "`ih06-report` — tag to plan, order, and notification report."
        )
        lines.append("7. `sp-attachments` — Fame+ documents from SharePoint.")
        lines.append("")
        lines.append("IW22 write jobs (`iw22-cleanup`, `iw22-priority`):")
        lines.append("")
        lines.append("```bat")
        lines.append("python -m iw29_export iw22-cleanup --dry-run")
        lines.append("python -m iw29_export iw22-priority --dry-run")
        lines.append("python -m iw29_export iw22-priority --limit 3")
        lines.append("```")
        lines.append("")
        lines.append("## SAP transactions not automated here")
        lines.append("")
        lines.append("| Code | Note |")
        lines.append("| --- | --- |")
        for code, note in NOT_IN_THIS_REPO:
            lines.append(f"| {code} | {note} |")
        lines.append("")
        lines.append("## Data folders")
        lines.append("")
        lines.append("| Path | Role |")
        lines.append("| --- | --- |")
        lines.append("| `data/iw22/cleanup_notifications.txt` | IW22 cleanup input |")
        lines.append("| `data/iw22/cleanup_corrections.csv` | Optional explicit descriptions |")
        lines.append("| `data/iw22/priority_codes.csv` | IW22 QMCOD input (Notification + 000N) |")
        lines.append("| `data/item_class/corrections.csv` | Item Class remaps |")
        lines.append("| `data/ip10/maintenance_plans.txt` | IP10 / IP02 plan list |")
        lines.append("| `data/ip10/wo_plans.txt` | IP10 work-order harvest list |")
        lines.append("| `data/ih06/tags.txt` | IH06 functional-location tags |")
        lines.append(
            "| `data/ih06/report_tags.txt` | IH06 tags for the order and notification report |"
        )
        lines.append(
            "| `data/ih06/findings_cache/` | Latest report files and one findings summary per tag |"
        )
        lines.append("| `data/iw22_cleanup_results_*.csv` | Cleanup audit (runtime) |")
        lines.append("| `data/iw22_priority_results_*.csv` | Priority audit (runtime) |")
        lines.append("")
        lines.append(
            "Old flat paths (`data/iw22_cleanup_notifications.txt`, "
            "`data/iw22_priority_codes.csv`) still work if the new files are missing."
        )
        lines.append("")
        lines.append("Canonical runner: `python -m iw29_export <command>` "
                     "or `scripts\\run_export.cmd <command>`.")
        lines.append("")
    else:
        lines.append("Not automated in this repo")
        lines.append("--------------------------")
        for code, note in NOT_IN_THIS_REPO:
            lines.append(f"  {code}: {note}")
        lines.append("")
        lines.append("Full write-up: WORKFLOW.md")
        lines.append("Run: python -m iw29_export <command> --help")
    return "\n".join(lines).rstrip() + "\n"


def cli_epilog() -> str:
    """Grouped help text for argparse."""
    blocks: List[str] = ["commands:"]
    for group in groups():
        blocks.append(f"  [{group}]")
        for item in HARVESTERS:
            if item.group != group:
                continue
            sap = f"{item.sap}: " if item.sap not in {"—", "any", "configured"} else ""
            blocks.append(f"  {item.command:<20} {sap}{item.label}")
    blocks.append("")
    blocks.append("examples:")
    blocks.append("  python -m iw29_export catalog")
    blocks.append("  python -m iw29_export check")
    blocks.append("  python -m iw29_export run --days 7")
    blocks.append("  python -m iw29_export iw22-cleanup --dry-run")
    blocks.append("  python -m iw29_export iw22-priority --dry-run")
    blocks.append("  python -m iw29_export iw22-priority --limit 3")
    blocks.append("  python -m iw29_export iw38")
    blocks.append("  python -m iw29_export iw38-kpi")
    blocks.append("  python -m iw29_export ip10")
    blocks.append("  python -m iw29_export ip02")
    blocks.append("  python -m iw29_export ih06")
    blocks.append("  python -m iw29_export ih06-report")
    return "\n".join(blocks)


def command_names() -> Sequence[str]:
    return tuple(item.command for item in HARVESTERS)


def iter_harvesters() -> Iterable[Harvester]:
    return HARVESTERS
