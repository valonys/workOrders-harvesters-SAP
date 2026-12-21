"""One IP02 harvest for a plan with one maintenance item or several.

ip02_internal.vbs is a plan that opens straight on its only item: select
Schedule call item and read the call list. ip02_extension.vbs is a plan with
two items: on the item overview, select a row, focus its item number, open
Schedule call item, then go back to the overview and do the next row. This
driver does whichever of those the plan actually shows.

Dates stay the ones ip10 and ip10-internal already keep. Every item is read,
including Non Intrusive. Each upcoming call (today or later, not Complete) is
a row. An item whose calls are all in the past still gets one row, with the
latest Completion date and a blank PlanDate, which is what ip10 writes for a
plan that has no upcoming call.
"""

from __future__ import annotations

import csv
import time
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

from .config import PROJECT_ROOT, Config
from .credentials import resolve
from .errors import ExportError
from .files import deliver
from .ip10 import (
    _elapsed_seconds,
    latest_completion_date,
    load_plans,
    write_plan_workbook,
)
from .ip10_internal import (
    SINGLE_ITEM_ROW,
    _ITEM_TAB,
    _header_item,
    _mock_items,
    _open_plan,
    _read_call_table,
    _read_items,
    _select_item_row,
    _select_named,
    rows_for_item,
    write_maintenance_log,
)
from .logging_setup import get_logger
from .paths import IP10_PLAN_LIST, IP10_PLAN_LIST_LEGACY, first_existing
from .sap import SapGui

log = get_logger("ip02")

DEFAULT_LIST = first_existing(IP10_PLAN_LIST, IP10_PLAN_LIST_LEGACY)
DEFAULT_OUT = PROJECT_ROOT / "data" / "ip02_plan_dates.csv"
DEFAULT_LOG = PROJECT_ROOT / "data" / "ip02_maintenance_items.txt"

COLUMNS = (
    "Inspection Plan",
    "Maintenance Item",
    "Item Text",
    "Completion Date",
    "Due Packages",
    "PlanDate",
    "Checks",
    "Seconds",
)
_WIDTHS = (22, 18, 42, 18, 16, 14, 12, 12)

# "ok" plus calls, or "err" plus a detail string
_Pending = Tuple[str, str, str, object]


@dataclass
class Ip02Row:
    plan: str
    item: str = ""
    text: str = ""
    plan_date: str = ""
    completion_date: str = ""
    due_packages: str = ""
    check: str = ""
    seconds: str = ""
    detail: str = ""


def rows_for_plan_item(
    plan: str,
    item_id: str,
    text: str,
    calls: Sequence[Sequence[str]],
    today: date,
    seconds: str,
) -> List[Ip02Row]:
    """Upcoming calls for one item, or one completion-only row when none qualify."""
    chosen = rows_for_item(plan, calls, today, seconds)
    if not chosen:
        return [
            Ip02Row(
                plan=plan,
                item=item_id,
                text=text,
                completion_date=latest_completion_date(calls),
                seconds=seconds,
            )
        ]
    return [
        Ip02Row(
            plan=plan,
            item=item_id,
            text=text,
            plan_date=row.plan_date,
            completion_date=row.completion_date,
            due_packages=row.due_packages,
            check=row.check,
            seconds=row.seconds,
        )
        for row in chosen
    ]


def write_csv(path: Path, rows: Sequence[Ip02Row]) -> Path:
    """CSV is the file to open. The workbook beside it is Tw Cen MT 10."""
    csv_path = path if path.suffix.lower() == ".csv" else path.with_suffix(".csv")
    table_rows = [_table_row(row) for row in rows]

    def _produce(staged: Path) -> None:
        with staged.open("w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(COLUMNS)
            writer.writerows(table_rows)

    try:
        deliver(csv_path, _produce)
    except (PermissionError, ExportError):
        log.warning("Could not overwrite %s; it is open elsewhere.", csv_path.name)
        raise
    log.info("Wrote %d row(s) to %s", len(rows), csv_path)
    write_plan_workbook(
        csv_path.with_suffix(".xlsx"),
        table_rows,
        headers=COLUMNS,
        column_widths=_WIDTHS,
        sheet_name="IP02",
    )
    return csv_path


def run(
    config: Config,
    list_path: Path,
    out_path: Path,
    log_path: Optional[Path] = None,
    today: Optional[date] = None,
    password: Optional[str] = None,
) -> List[Ip02Row]:
    plans = load_plans(list_path)
    as_of = today or date.today()
    item_log: List[Tuple[str, str, str]] = []
    rows: List[Ip02Row] = []
    if config.runtime.mock:
        for plan in plans:
            started = time.perf_counter()
            items = _mock_items(plan, as_of)
            seconds = _elapsed_seconds(started)
            item_log.extend((plan, item_id, text) for item_id, text, _calls in items)
            for item_id, text, calls in items:
                rows.extend(rows_for_plan_item(plan, item_id, text, calls, as_of, seconds))
        write_csv(out_path, rows)
        write_maintenance_log(
            log_path or DEFAULT_LOG,
            item_log,
            title="Maintenance items identified by ip02.",
        )
        return rows

    secret = password if password is not None else resolve(config)
    gui = SapGui.from_config(config, secret)
    with gui.session() as session:
        session.maximise()
        for index, plan in enumerate(plans, start=1):
            log.info("[%d/%d] %s", index, len(plans), plan)
            started = time.perf_counter()
            try:
                plan_rows, found = _read_plan(session, plan, as_of, started)
                item_log.extend(found)
                rows.extend(plan_rows)
                log.info(
                    "%s -> %d item(s), %d row(s), %ss",
                    plan,
                    len(found),
                    len(plan_rows),
                    _elapsed_seconds(started),
                )
            except Exception as exc:
                log.exception("Failed on plan %s", plan)
                seconds = _elapsed_seconds(started)
                rows.append(Ip02Row(plan=plan, seconds=seconds, detail=str(exc)))
                log.info("%s failed after %ss: %s", plan, seconds, exc)
    write_csv(out_path, rows)
    write_maintenance_log(
        log_path or DEFAULT_LOG,
        item_log,
        title="Maintenance items identified by ip02.",
    )
    return rows


def _read_plan(
    session,
    plan: str,
    today: date,
    started: float,
) -> Tuple[List[Ip02Row], List[Tuple[str, str, str]]]:
    _open_plan(session, plan)
    overview = _read_items(session)
    found = [(plan, item_id, text) for _row, item_id, text in overview]
    pending: List[_Pending] = []
    for absolute, item_id, text in overview:
        if absolute != SINGLE_ITEM_ROW and not _select_item_row(session, absolute):
            pending.append(("err", item_id, text, f"could not select {item_id}"))
            continue
        if not _select_named(session, "GuiTab", _ITEM_TAB):
            pending.append(("err", item_id, text, "Schedule call item tab was not on screen"))
            continue
        opened = _header_item(session) or item_id
        pending.append(("ok", opened, text, _read_call_table(session)))
    seconds = _elapsed_seconds(started)
    rows: List[Ip02Row] = []
    for kind, item_id, text, payload in pending:
        if kind == "err":
            rows.append(
                Ip02Row(
                    plan=plan,
                    item=item_id,
                    text=text,
                    seconds=seconds,
                    detail=str(payload),
                )
            )
            continue
        calls = payload if isinstance(payload, list) else []
        rows.extend(rows_for_plan_item(plan, item_id, text, calls, today, seconds))
    return rows, found


def _table_row(row: Ip02Row) -> List[str]:
    return [
        row.plan,
        row.item,
        row.text,
        row.completion_date,
        row.due_packages,
        row.plan_date,
        row.check,
        row.seconds,
    ]
