"""IP10 work orders for 2027 calls whose scheduling type is Schedule Called.

ip10_schedCalled.vbs opens /nIP10, enters a maintenance plan, selects a row
on the scheduling list, focuses the call number, and presses Calls. That
opens Display Planned Work Order. On the header the order type
(CAUFVD-AUART) shows WPM, and the work order number (CAUFVD-AUFNR) is the
box beside it. The recording sets the caret on AUFNR. The Work Order column
is that number, read from the live header each time the command runs.

Two steps share one plan list. A 2027 call that is already released
(Schedule Called, or Released) is opened with Calls and its work order is
read here. A 2027 call on Hold, or any other 2027 call that is not
complete or skipped, is released the way ip10_release.vbs does: select the row,
press Release, save, and confirm. After the plans, iw38_release.vbs runs
once for every plan that was released: order type WPM, basic dates in that
year, and the plans pasted into the maintenance-plan multiple selection.
The list that comes back fills the work order on those rows.

The plan list is the same text file as ip10 and ip02. Packages are the due
packages on that row, as a month count. Seconds is how long the IP10 pass
for that plan took. The CSV columns are Inspection Plan, PlanDate,
Packages, Work Order, Action, and Seconds. The workbook beside it is Tw
Cen MT 10.
"""

from __future__ import annotations

import csv
import re
import time
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional, Sequence

from .config import PROJECT_ROOT, Config
from .credentials import resolve
from .errors import ExportError, SapError
from .files import deliver
from .ip10 import (
    _TABLE_NAME,
    _attr,
    _cell_text,
    _column_index,
    _find_plan_field,
    _find_table,
    _elapsed_seconds,
    _int_attr,
    _normalize_due_packages,
    _visible_row,
    load_plans,
    parse_sap_date,
    write_plan_workbook,
)
from .logging_setup import get_logger
from .paths import IP10_PLAN_LIST, IP10_PLAN_LIST_LEGACY, first_existing
from .sap import VKEY_F3_BACK, SapGui, SapSession, set_clipboard_text

log = get_logger("ip10_called")

DEFAULT_LIST = first_existing(IP10_PLAN_LIST, IP10_PLAN_LIST_LEGACY)
DEFAULT_OUT = PROJECT_ROOT / "data" / "ip10_called_orders.csv"

CALLED_YEAR = 2027
COLUMNS = (
    "Inspection Plan",
    "PlanDate",
    "Packages",
    "Work Order",
    "Action",
    "Seconds",
)
_WIDTHS = (22, 14, 14, 18, 12, 12)
# Scheduled Called, Schedule Called, and New start Called all open an order.
_CALLED = re.compile(r"\bcalled\b", re.IGNORECASE)
_ORDER_NUMBER = re.compile(r"\b(\d{6,12})\b")
_DATE = "RMIPM-NPLDA"
_TYPE = "TERMFELD2"
_PACKAGES = "TERMFELD3"
_CALL_NUMBER = "RMIPM-ABNUM"
# Order-type box on the planned-order header. The screenshot shows WPM here.
_ORDER_TYPE = "CAUFVD-AUART"
# Work order number in the next box. The recording focuses this field.
_ORDER = "CAUFVD-AUFNR"
_CALLS = "CALLS"
_RELEASE = "%#AUTOTEXT001"
_SAVE = "wnd[0]/tbar[0]/btn[11]"
_CONFIRM = "wnd[1]/usr/btnBUTTON_1"
_IW38_EXECUTE = "wnd[0]/tbar[1]/btn[8]"
_WARPL_MULTI = "wnd[0]/usr/btn%_WARPL_%_APP_%-VALU_PUSH"
_MULTI_CLEAR = "wnd[1]/tbar[0]/btn[16]"
_MULTI_PASTE = "wnd[1]/tbar[0]/btn[24]"
_MULTI_COPY = "wnd[1]/tbar[0]/btn[8]"
_IW38_GRIDS = (
    "wnd[0]/usr/cntlGRID1/shellcont/shell",
    "wnd[0]/usr/cntlCONTAINER/shellcont/shell",
    "wnd[0]/usr/cntlALV_CONTAINER_1/shellcont/shell",
    "wnd[0]/usr/cntlCUSTOM_CONTROL/shellcont/shell",
)


@dataclass
class ScheduleCall:
    absolute: int
    plan_date: str
    scheduling_type: str
    packages: str


@dataclass
class CalledRow:
    plan: str
    plan_date: str = ""
    packages: str = ""
    order: str = ""
    action: str = ""
    seconds: str = ""
    detail: str = ""


def disposition(plan_date: str, scheduling_type: str, year: int = CALLED_YEAR) -> str:
    """``call`` when the 2027 row is already released, ``release`` when it is waiting.

    Hold is the scheduling status of a call that is ready to release. Complete
    and skipped rows are left alone, as is anything outside ``year``.
    """
    parsed = parse_sap_date(plan_date)
    if parsed is None or parsed.year != year:
        return ""
    text = " ".join((scheduling_type or "").casefold().split())
    if not text or any(word in text for word in ("complete", "skip")):
        return ""
    if "not released" in text or "unreleased" in text:
        return "release"
    if keep_call(plan_date, scheduling_type, year) or re.search(r"\breleased\b", text):
        return "call"
    return "release"


def parsed_year(plan_date: str) -> Optional[int]:
    parsed = parse_sap_date(plan_date)
    return parsed.year if parsed else None


def keep_call(plan_date: str, scheduling_type: str, year: int = CALLED_YEAR) -> bool:
    """True when PlanDate falls in ``year`` and the status is Called."""
    parsed = parse_sap_date(plan_date)
    if parsed is None or parsed.year != year:
        return False
    return _CALLED.search(scheduling_type or "") is not None


def write_csv(path: Path, rows: Sequence[CalledRow]) -> Path:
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
        sheet_name="IP10 Called",
    )
    return csv_path


def run(
    config: Config,
    list_path: Path,
    out_path: Path,
    password: Optional[str] = None,
) -> List[CalledRow]:
    plans = load_plans(list_path)
    rows: List[CalledRow] = []
    if config.runtime.mock:
        for plan in plans:
            started = time.perf_counter()
            chosen = [
                (call, disposition(call.plan_date, call.scheduling_type))
                for call in _mock_calls(plan)
            ]
            chosen = [(call, step) for call, step in chosen if step]
            seconds = _elapsed_seconds(started)
            for call, step in chosen:
                order = _mock_order(call.absolute) if step == "call" else _mock_released_order(call.absolute)
                rows.append(_called_row(plan, call, order, seconds, _action_label(step)))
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
                log.info(
                    "%s -> %d work order(s), %ss",
                    plan,
                    len(found),
                    _elapsed_seconds(started),
                )
            except Exception as exc:
                log.exception("Failed on plan %s", plan)
                seconds = _elapsed_seconds(started)
                rows.append(CalledRow(plan=plan, seconds=seconds, detail=str(exc)))
                log.info("%s failed after %ss: %s", plan, seconds, exc)
        try:
            _fill_from_iw38(session, rows)
        except Exception as exc:
            log.exception("IW38 batch failed")
            for row in rows:
                if row.action == "Released" and not row.order and not row.detail:
                    row.detail = str(exc)
    write_csv(out_path, rows)
    return rows


def _read_plan(session: SapSession, plan: str, started: Optional[float] = None) -> List[CalledRow]:
    if started is None:
        started = time.perf_counter()
    _open_plan(session, plan)
    calls = [
        (call, disposition(call.plan_date, call.scheduling_type))
        for call in _read_schedule(session)
    ]
    rows: List[CalledRow] = []
    for call, step in calls:
        if parsed_year(call.plan_date) == CALLED_YEAR:
            log.info(
                "%s %s [%s] -> %s",
                plan,
                call.plan_date,
                call.scheduling_type or "<blank>",
                step or "skip",
            )
        if not step:
            continue
        label = _action_label(step)
        try:
            if step == "call":
                order = _open_order(session, plan, call.absolute)
                rows.append(_called_row(plan, call, order, "", label))
                log.info("%s %s called -> %s", plan, call.plan_date, order or "<none>")
            else:
                _release_call(session, plan, call.absolute)
                rows.append(_called_row(plan, call, "", "", label))
                log.info("%s %s released", plan, call.plan_date)
        except Exception as exc:
            log.exception("Failed on %s %s", plan, call.plan_date)
            rows.append(_called_row(plan, call, "", "", label, str(exc)))
            try:
                _return_to_schedule(session, plan)
            except Exception as back_exc:
                log.info("Staying on the current screen after %s: %s", plan, back_exc)
    seconds = _elapsed_seconds(started)
    for row in rows:
        row.seconds = seconds
    return rows


def _action_label(step: str) -> str:
    return "Called" if step == "call" else "Released"


def _called_row(
    plan: str,
    call: ScheduleCall,
    order: str,
    seconds: str,
    action: str = "",
    detail: str = "",
) -> CalledRow:
    return CalledRow(
        plan=plan,
        plan_date=call.plan_date,
        packages=_normalize_due_packages(call.packages),
        order=order,
        action=action,
        seconds=seconds,
        detail=detail,
    )


def _open_plan(session: SapSession, plan: str) -> None:
    session.start_transaction("IP10")
    session.dismiss_popups()
    field_id = _find_plan_field(session)
    session.set_text(field_id, plan)
    session.send_vkey(0)
    session.dismiss_popups()
    session.raise_on_error()
    if _schedule_table(session) is None:
        status = session.status()
        raise SapError(
            f"IP10 did not open a scheduling list for {plan}. "
            f"Status: {status.text or session.window_title() or 'no table'}"
        )


def _open_order(session: SapSession, plan: str, absolute: int) -> str:
    if not _select_call_row(session, absolute):
        raise SapError(f"Could not select scheduling row {absolute}.")
    _press_calls(session)
    try:
        return _read_order(session)
    finally:
        _return_to_schedule(session, plan)


def _select_call_row(session: SapSession, absolute: int) -> bool:
    table = _schedule_table(session)
    if table is None:
        return False
    try:
        table.verticalScrollbar.position = absolute
        session.wait_ready()
    except Exception:
        log.info("Could not scroll the scheduling list to row %s", absolute)
    table = _schedule_table(session) or table
    try:
        table.getAbsoluteRow(absolute).selected = True
        session.wait_ready()
    except Exception:
        log.info("Could not select scheduling row %s", absolute)
        return False
    _focus_call_number(table, absolute)
    return True


def _focus_call_number(table, absolute: int) -> None:
    """Focus RMIPM-ABNUM on the visible row, as ip10_schedCalled.vbs does."""
    visible = absolute - _scroll_position(table)
    try:
        count = int(table.Children.Count)
    except Exception:
        return
    for index in range(count):
        try:
            child = table.Children(index)
        except Exception:
            continue
        if _attr(child, "Name") != _CALL_NUMBER or _visible_row(child) != visible:
            continue
        try:
            child.setFocus()
            child.caretPosition = 0
        except Exception:
            log.info("Could not focus call number on row %s", absolute)
        return


def _release_call(session: SapSession, plan: str, absolute: int) -> None:
    """Select the call, press Release, save, and confirm, as ip10_release.vbs does."""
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
    if not _on_schedule(session):
        _return_to_schedule(session, plan)


def _confirm_if_open(session: SapSession) -> None:
    if not session.wait_for_window("wnd[1]", timeout_s=2):
        return
    if session.exists(_CONFIRM):
        session.press(_CONFIRM)
        return
    session.confirm_popup()


def _find_release_button(session: SapSession):
    user = session.optional("wnd[0]/usr")
    found = _find_button_text(user, "release")
    if found is not None:
        return found
    return _find_named(user, _RELEASE)


def _find_button_text(node, needle: str):
    if node is None:
        return None
    try:
        count = int(node.Children.Count)
    except Exception:
        return None
    for index in range(count):
        try:
            child = node.Children(index)
        except Exception:
            continue
        kind = _attr(child, "Type").upper()
        child_id = _attr(child, "Id").upper()
        if kind == "GUIBUTTON" or "/BTN" in child_id:
            blob = " ".join(
                _attr(child, prop) for prop in ("Text", "text", "Tooltip", "Name")
            ).casefold()
            if needle in blob and "unrelease" not in blob:
                return child
        found = _find_button_text(child, needle)
        if found is not None:
            return found
    return None


def _fill_from_iw38(session: SapSession, rows: Sequence[CalledRow]) -> None:
    """One IW38 selection for every plan that was released and still has no order."""
    plans: List[str] = []
    seen = set()
    for row in rows:
        if row.action != "Released" or row.order:
            continue
        key = row.plan.upper()
        if key in seen:
            continue
        seen.add(key)
        plans.append(row.plan)
    if not plans:
        return
    log.info("IW38 batch for %d released plan(s)", len(plans))
    session.start_transaction("IW38")
    session.dismiss_popups()
    _set_text_if_present(session, "wnd[0]/usr/ctxtAUART-LOW", "WPM")
    _set_text_if_present(session, "wnd[0]/usr/ctxtDATUV", f"01.01.{CALLED_YEAR}")
    _set_text_if_present(session, "wnd[0]/usr/ctxtDATUB", f"31.12.{CALLED_YEAR}")
    session.send_vkey(0)
    if not session.exists(_WARPL_MULTI):
        raise SapError("IW38 maintenance-plan multiple selection was not on screen.")
    session.press(_WARPL_MULTI)
    if session.exists(_MULTI_CLEAR):
        session.press(_MULTI_CLEAR)
    set_clipboard_text("\r\n".join(plans))
    if not session.exists(_MULTI_PASTE):
        raise SapError("IW38 multiple selection has no clipboard paste button.")
    session.press(_MULTI_PASTE)
    session.press(_MULTI_COPY)
    session.raise_on_error()
    variant = session.optional("wnd[0]/usr/ctxtVARIANT")
    if variant is not None:
        try:
            variant.setFocus()
        except Exception:
            log.info("Could not focus the IW38 variant field.")
    session.press(_IW38_EXECUTE)
    session.dismiss_popups()
    session.raise_on_error()
    assign_orders(rows, _read_iw38_hits(session))


def _set_text_if_present(session: SapSession, element_id: str, value: str) -> None:
    if session.exists(element_id):
        session.set_text(element_id, value)
        return
    log.info("IW38 field %s was not on screen.", element_id)


def _read_iw38_hits(session: SapSession) -> List[tuple]:
    grid = _find_iw38_grid(session)
    if grid is not None:
        return _read_grid_orders(grid)
    order = _order_number(_field_text(_find_input(session.optional("wnd[0]/usr"), _ORDER)))
    if not order:
        order = _order_number(session.window_title())
    if not order:
        return []
    return [("", "", order)]


def _find_iw38_grid(session: SapSession):
    for element_id in _IW38_GRIDS:
        grid = session.optional(element_id)
        if grid is not None:
            return grid
    return None


def _read_grid_orders(grid) -> List[tuple]:
    titled = _grid_columns(grid)
    order_col = _pick_column(titled, "order", "aufnr")
    plan_col = _pick_column(titled, "maintenance plan", "warpl")
    date_col = _pick_column(titled, "plan date", "basic start", "start date")
    if not order_col:
        return []
    try:
        count = int(grid.RowCount)
    except Exception:
        count = 0
    hits = []
    for index in range(min(count, 400)):
        order = _order_number(_grid_cell(grid, index, order_col))
        plan = _grid_cell(grid, index, plan_col) if plan_col else ""
        plan_date = _grid_cell(grid, index, date_col) if date_col else ""
        if order:
            hits.append((plan.split()[0] if plan else "", plan_date, order))
    return hits


def _grid_columns(grid) -> dict:
    titled = {}
    try:
        order = grid.ColumnOrder
        count = int(grid.ColumnCount)
    except Exception:
        return titled
    for index in range(count):
        try:
            name = str(order(index))
        except Exception:
            try:
                name = str(order.Item(index))
            except Exception:
                continue
        try:
            title = str(grid.GetColumnTitle(name) or name)
        except Exception:
            title = name
        titled[title.casefold()] = name
        titled[name.casefold()] = name
    return titled


def _pick_column(titled: dict, *needles: str) -> str:
    for title, name in titled.items():
        if "order type" in title:
            continue
        if any(needle in title for needle in needles):
            return name
    return ""


def _grid_cell(grid, row: int, column: str) -> str:
    if not column:
        return ""
    try:
        return str(grid.GetCellValue(row, column) or "").strip()
    except Exception:
        return ""


def assign_orders(rows: Sequence[CalledRow], listed: Sequence[tuple]) -> None:
    """Fill released rows from an IW38 hit list of (plan, plan date, order)."""
    pool = [item for item in listed if len(item) > 2 and item[2]]
    for row in rows:
        if row.action != "Released" or row.order:
            continue
        order = _take_listed_order(pool, row.plan, row.plan_date)
        if order:
            row.order = order
    open_rows = [row for row in rows if row.action == "Released" and not row.order]
    unnamed = [item for item in pool if not item[0] and item[2]]
    if len(open_rows) == 1 and len(unnamed) == 1:
        open_rows[0].order = unnamed[0][2]


def _take_listed_order(pool: List[tuple], plan: str, plan_date: str) -> str:
    plan_key = plan.upper()
    dated = []
    undated = []
    has_dated = False
    for index, item in enumerate(pool):
        listed_plan = (item[0] or "").upper()
        if listed_plan != plan_key:
            continue
        listed_date = item[1] or ""
        if listed_date:
            has_dated = True
        if listed_date and plan_date and listed_date == plan_date:
            dated.append(index)
        elif not listed_date:
            undated.append(index)
    if dated:
        chosen = dated[0]
    elif undated and not has_dated:
        chosen = undated[0]
    else:
        return ""
    order = pool.pop(chosen)[2]
    return order


def _press_calls(session: SapSession) -> None:
    button = _find_named(session.optional("wnd[0]/usr"), _CALLS)
    if button is None:
        raise SapError("IP10 Calls button was not on screen.")
    button.press()
    session.wait_ready()
    session.dismiss_popups()


def _read_order(session: SapSession) -> str:
    """Work order number beside the WPM type. The screen label is the word Order."""
    user = session.optional("wnd[0]/usr")
    number = _order_number(_field_text(_find_input(user, _ORDER)))
    if not number:
        number = _order_number(session.window_title())
    if not number:
        status = session.status()
        raise SapError(
            "Work order number was not on the call. "
            f"Status: {status.text or session.window_title() or 'no order'}"
        )
    order_type = _field_text(_find_input(user, _ORDER_TYPE))
    if order_type:
        log.info("Planned order type %s, work order %s", order_type, number)
    return number


def _return_to_schedule(session: SapSession, plan: str) -> None:
    """Get back to the IP10 list. Back is disabled on that list, so a failed F3 reopens the plan."""
    for _ in range(3):
        if _on_schedule(session):
            return
        if session.exists("wnd[1]"):
            try:
                session.decline_popup()
            except Exception as exc:
                log.info("Could not close the popup on %s: %s", plan, exc)
                break
            continue
        if not _back_if_enabled(session):
            break
    if _on_schedule(session):
        return
    try:
        _open_plan(session, plan)
    except Exception as exc:
        log.info("Could not reopen %s: %s", plan, exc)


def _back_if_enabled(session: SapSession) -> bool:
    try:
        session.send_vkey(VKEY_F3_BACK)
        return True
    except Exception as exc:
        log.info("Back is not available on this screen: %s", exc)
        return False


def _on_schedule(session: SapSession) -> bool:
    table = _find_table(session)
    if table is None or _attr(table, "Name") != _TABLE_NAME:
        return False
    transaction = getattr(session, "transaction", "") or ""
    return transaction.upper() in {"", "IP10"}


def _schedule_table(session: SapSession):
    table = _find_table(session)
    if table is None:
        return None
    name = _attr(table, "Name")
    if name and name != _TABLE_NAME:
        transaction = getattr(session, "transaction", "") or ""
        if transaction.upper() not in {"", "IP10"}:
            return None
    return table


def _read_schedule(session: SapSession) -> List[ScheduleCall]:
    seen = {}

    def add(table) -> int:
        added = 0
        origin = _scroll_position(table)
        for call in _visible_calls(table, origin):
            if call.absolute in seen:
                continue
            if not any((call.plan_date, call.scheduling_type, call.packages)):
                continue
            seen[call.absolute] = call
            added += 1
        return added

    table = _schedule_table(session)
    if table is None:
        return []
    if add(table) == 0:
        total = _int_attr(table, "RowCount")
        visible = _int_attr(table, "VisibleRowCount") or total
        try:
            for call in _visible_via_getcell(table, min(visible or total, total or visible), 0):
                if call.absolute not in seen and any((call.plan_date, call.scheduling_type, call.packages)):
                    seen[call.absolute] = call
        except Exception:
            return [seen[key] for key in sorted(seen)]
    total = _int_attr(table, "RowCount")
    visible = _int_attr(table, "VisibleRowCount") or 8
    position = 0
    for _ in range(40):
        try:
            current = _schedule_table(session) or table
            current.verticalScrollbar.position = position
            session.wait_ready()
            current = _schedule_table(session) or current
            page = add(current)
        except Exception:
            log.info("Stopped paging the scheduling list at position %s", position)
            break
        if page == 0 and position:
            break
        position += max(visible, 1)
        if total and position >= total:
            break
    return [seen[key] for key in sorted(seen)]


def _visible_calls(table, origin: int) -> List[ScheduleCall]:
    dates = {}
    types = {}
    packages = {}
    try:
        count = int(table.Children.Count)
    except Exception:
        return []
    for index in range(count):
        try:
            child = table.Children(index)
        except Exception:
            continue
        name = _attr(child, "Name")
        if name not in {_DATE, _TYPE, _PACKAGES}:
            continue
        row = _visible_row(child)
        if row is None:
            continue
        text = _attr(child, "Text")
        if name == _DATE:
            dates[row] = text
        elif name == _TYPE:
            types[row] = text
        else:
            packages[row] = text
    calls: List[ScheduleCall] = []
    for row in sorted(set(dates) | set(types) | set(packages)):
        calls.append(
            ScheduleCall(
                absolute=origin + row,
                plan_date=dates.get(row, ""),
                scheduling_type=types.get(row, ""),
                packages=packages.get(row, ""),
            )
        )
    return calls


def _visible_via_getcell(table, count: int, origin: int) -> List[ScheduleCall]:
    date_col = _column_index(table, "plandate", "plan date")
    type_col = _column_index(table, "scheduling type", "status")
    pack_col = _column_index(table, "due package", "package")
    if date_col is None:
        date_col = 1
    calls: List[ScheduleCall] = []
    for offset in range(count):
        raw_date = _cell_text(table, offset, date_col)
        scheduling_type = _cell_text(table, offset, type_col) if type_col is not None else ""
        packages = _cell_text(table, offset, pack_col) if pack_col is not None else ""
        if raw_date or scheduling_type or packages:
            calls.append(
                ScheduleCall(
                    absolute=origin + offset,
                    plan_date=raw_date,
                    scheduling_type=scheduling_type,
                    packages=packages,
                )
            )
    return calls


def _order_number(text: str) -> str:
    """Digits from a field or the window title. The label word Order is not a number."""
    match = _ORDER_NUMBER.search(text or "")
    return match.group(1) if match else ""


def _field_text(node) -> str:
    if node is None:
        return ""
    for prop in ("text", "Text"):
        value = _attr(node, prop)
        if value:
            return value
    return ""


def _find_input(node, name: str):
    """Text field for ``name``. The label lblCAUFVD-AUFNR shares the suffix and reads Order."""
    if node is None:
        return None
    try:
        count = int(node.Children.Count)
    except Exception:
        return None
    wanted = name.upper()
    for index in range(count):
        try:
            child = node.Children(index)
        except Exception:
            continue
        child_name = _attr(child, "Name").upper()
        child_id = _attr(child, "Id").upper()
        kind = _attr(child, "Type").upper()
        named = child_name == wanted or child_id.endswith(wanted)
        if named and _is_input(child_id, kind) and "TBL" not in child_id:
            return child
        found = _find_input(child, name)
        if found is not None:
            return found
    return None


def _is_input(element_id: str, kind: str) -> bool:
    if "LBL" in element_id or kind == "GUILABEL":
        return False
    if kind in {"GUITEXTFIELD", "GUICTEXTFIELD"}:
        return True
    return "/TXT" in element_id or "/CTXT" in element_id


def _find_named(node, name: str, skip_table: bool = False):
    if node is None:
        return None
    try:
        count = int(node.Children.Count)
    except Exception:
        return None
    wanted = name.upper()
    for index in range(count):
        try:
            child = node.Children(index)
        except Exception:
            continue
        child_name = _attr(child, "Name").upper()
        child_id = _attr(child, "Id").upper()
        in_table = "TBL" in child_id
        if (child_name == wanted or child_id.endswith(wanted)) and not (skip_table and in_table):
            return child
        found = _find_named(child, name, skip_table)
        if found is not None:
            return found
    return None


def _scroll_position(table) -> int:
    try:
        return int(table.verticalScrollbar.position)
    except Exception:
        return 0


def _table_row(row: CalledRow) -> List[str]:
    return [row.plan, row.plan_date, row.packages, row.order, row.action, row.seconds]


def _mock_calls(plan: str) -> List[ScheduleCall]:
    """Stable demo calls so a list run can be checked without SAP."""
    if plan.upper().endswith("0"):
        return [ScheduleCall(0, "01.06.2026", "Schedule Called", "12")]
    return [
        ScheduleCall(1, "15.08.2026", "Scheduled Hold", "24"),
        ScheduleCall(4, "04.01.2027", "Schedule Called", "36"),
        ScheduleCall(5, "15.09.2027", "New start Hold", "48"),
        ScheduleCall(6, "01.11.2027", "Scheduled Called", "3 YR"),
        ScheduleCall(7, "15.03.2027", "New start", "12"),
    ]


def _mock_order(absolute: int) -> str:
    return f"4{absolute:07d}"


def _mock_released_order(absolute: int) -> str:
    return f"7325{absolute:04d}"
