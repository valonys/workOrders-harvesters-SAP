"""WPM work orders from IP10 Calls, for the plans in ip10_wo_plans.txt.

ip10_WO_Call.vbs opens /nIP10, selects a scheduling row, focuses the call
number, and presses Calls. That is the Display call object glass: IW33
opens on the work order, with order type WPM beside the number. The row
the glass opens says Called (Scheduled Called or New start Called),
whichever year it falls in. Complete and Skipped rows are left alone.

ip10_WO_Call_Amend.vbs covers a 2027 row that is not called yet (Hold, or
New start without Called): select it, press Release, confirm, save, press
Enter to reopen the plan, then press Calls on the same row to read the
work order. Hold rows in other years stay as they are. This command does
not open IW38.

The list and the workbook belong to this command only.
"""

from __future__ import annotations

import csv
import time
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional, Sequence

from .config import PROJECT_ROOT, Config
from .credentials import resolve
from .errors import ExportError, SapError
from .files import deliver
from .ip10 import (
    _elapsed_seconds,
    _find_plan_field,
    _normalize_due_packages,
    load_plans,
    write_plan_workbook,
)
from .ip10_called import (
    _CALLED,
    _SAVE,
    _confirm_if_open,
    _find_release_button,
    _mock_calls,
    _mock_order,
    _mock_released_order,
    _on_schedule,
    _open_order,
    _open_plan,
    _read_schedule,
    _return_to_schedule,
    _select_call_row,
    disposition,
)
from .logging_setup import get_logger
from .paths import (
    IP10_PLAN_LIST,
    IP10_PLAN_LIST_LEGACY,
    IP10_WO_LIST,
    IP10_WO_LIST_LEGACY,
    first_existing,
)
from .sap import SapGui, SapSession

log = get_logger("ip10_wo")

DEFAULT_LIST = first_existing(
    IP10_WO_LIST, IP10_WO_LIST_LEGACY, IP10_PLAN_LIST, IP10_PLAN_LIST_LEGACY
)
DEFAULT_OUT = PROJECT_ROOT / "data" / "ip10_wo_orders.csv"

COLUMNS = ("Inspection Plan", "PlanDate", "Packages", "Work Order", "Seconds")
_WIDTHS = (22, 14, 14, 18, 12)


@dataclass
class WoRow:
    plan: str
    plan_date: str = ""
    packages: str = ""
    order: str = ""
    seconds: str = ""
    detail: str = ""


def opens_work_order(scheduling_type: str) -> bool:
    """True when the glass can open this row in IW33.

    On the scheduling list that status reads Scheduled Called, Schedule
    Called, or New start Called. The plan date can be any year. Hold and
    Complete stay on the list.
    """
    text = " ".join((scheduling_type or "").casefold().split())
    if not text or any(word in text for word in ("complete", "skip", "hold")):
        return False
    return _CALLED.search(scheduling_type or "") is not None


def needs_release(plan_date: str, scheduling_type: str) -> bool:
    """True for a 2027 row that has to be released before Calls opens an order."""
    if opens_work_order(scheduling_type):
        return False
    return disposition(plan_date, scheduling_type) == "release"


def write_csv(path: Path, rows: Sequence[WoRow]) -> Path:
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
        sheet_name="IP10 WO",
    )
    return csv_path


def run(
    config: Config,
    list_path: Path,
    out_path: Path,
    password: Optional[str] = None,
) -> List[WoRow]:
    plans = load_plans(list_path)
    rows: List[WoRow] = []
    if config.runtime.mock:
        for plan in plans:
            started = time.perf_counter()
            calls = _mock_calls(plan)
            seconds = _elapsed_seconds(started)
            for call in calls:
                if opens_work_order(call.scheduling_type):
                    order = _mock_order(call.absolute)
                elif needs_release(call.plan_date, call.scheduling_type):
                    order = _mock_released_order(call.absolute)
                else:
                    continue
                rows.append(_row(plan, call.plan_date, call.packages, order, seconds))
        write_csv(out_path, rows)
        return rows

    secret = password if password is not None else resolve(config)
    gui = SapGui.from_config(config, secret)
    with gui.session() as session:
        session.maximise()
        for index, plan in enumerate(plans, start=1):
            log.info("[%d/%d] %s", index, len(plans), plan)
            started = time.perf_counter()
            try:
                found = _read_plan(session, plan, started)
                rows.extend(found)
                log.info("%s -> %d work order(s), %ss", plan, len(found), _elapsed_seconds(started))
            except Exception as exc:
                log.exception("Failed on plan %s", plan)
                seconds = _elapsed_seconds(started)
                rows.append(WoRow(plan=plan, seconds=seconds, detail=str(exc)))
                log.info("%s failed after %ss: %s", plan, seconds, exc)
    write_csv(out_path, rows)
    return rows


def _read_plan(session: SapSession, plan: str, started: float) -> List[WoRow]:
    _open_plan(session, plan)
    rows: List[WoRow] = []
    for call in _read_schedule(session):
        release = needs_release(call.plan_date, call.scheduling_type)
        if not release and not opens_work_order(call.scheduling_type):
            continue
        try:
            if release:
                _release_and_reopen(session, plan, call.absolute)
                log.info("%s %s released and saved", plan, call.plan_date)
            order = _open_order(session, plan, call.absolute)
            rows.append(_row(plan, call.plan_date, call.packages, order, ""))
            log.info("%s %s -> %s", plan, call.plan_date, order or "<none>")
        except Exception as exc:
            log.exception("Failed on %s %s", plan, call.plan_date)
            rows.append(_row(plan, call.plan_date, call.packages, "", "", str(exc)))
            try:
                _return_to_schedule(session, plan)
            except Exception as back_exc:
                log.info("Staying on the current screen after %s: %s", plan, back_exc)
    seconds = _elapsed_seconds(started)
    for row in rows:
        row.seconds = seconds
    return rows


def _release_and_reopen(session: SapSession, plan: str, absolute: int) -> None:
    """Release, confirm, save, then Enter on the plan field so the list comes back."""
    if not _select_call_row(session, absolute):
        raise SapError(f"Could not select scheduling row {absolute}.")
    button = _find_release_button(session)
    if button is None:
        raise SapError("IP10 Release button was not on screen.")
    button.press()
    session.wait_ready()
    _confirm_if_open(session)
    session.press(_SAVE)
    _confirm_if_open(session)
    session.raise_on_error()
    if _on_schedule(session):
        return
    try:
        field_id = _find_plan_field(session)
        session.set_text(field_id, plan)
        session.send_vkey(0)
        session.dismiss_popups()
    except SapError as exc:
        log.info("Plan field not on screen after saving %s: %s", plan, exc)
    if not _on_schedule(session):
        _open_plan(session, plan)


def _row(plan: str, plan_date: str, packages: str, order: str, seconds: str, detail: str = "") -> WoRow:
    return WoRow(
        plan=plan,
        plan_date=plan_date,
        packages=_normalize_due_packages(packages),
        order=order,
        seconds=seconds,
        detail=detail,
    )


def _table_row(row: WoRow) -> List[str]:
    return [row.plan, row.plan_date, row.packages, row.order, row.seconds]
