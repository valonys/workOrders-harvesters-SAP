"""IH06 tag to maintenance-plan calls, work order, notification, and attachments.

ih06_to_ip02_to_iw33_to_report.vbs searches one functional-location tag in IH06
as *tag*, opens the location, chooses Environment > Maintenance item, opens the
maintenance plan, reads the item's schedule calls, presses Calls, lists the
order attachments, opens the notification, and can reopen the order in IW33.

This command does that path for every tag in the text list and writes one
report row per schedule call. A call that has no work order still gets a row.
Each tag also gets one findings summary, written to the Findings sheet and
replaced in the per-tag cache. Tags live in data/ih06/report_tags.txt.
"""

from __future__ import annotations

import csv
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from . import ih06
from . import ih06_findings
from . import iw22_attachments as gos
from .config import PROJECT_ROOT, Config
from .credentials import resolve
from .errors import ConfigError, ExportError, SapError
from .files import deliver
from .ip10 import IP10_FONT, IP10_FONT_SIZE, _elapsed_seconds, _int_attr, _visible_row
from .ip10_called import _find_input, _field_text, _order_number
from .ip10_internal import (
    SINGLE_ITEM_ROW,
    _CALL_TABLE,
    _ITEM_TAB,
    _header_item,
    _open_plan,
    _read_items,
    _select_item_row,
    _select_named,
    _table_named,
)
from .logging_setup import get_logger
from .paths import IH06_REPORT_TAG_LIST, first_existing
from .sap import VKEY_F3_BACK, SapGui, SapSession

log = get_logger("ih06_report")

DEFAULT_LIST = first_existing(IH06_REPORT_TAG_LIST)
DEFAULT_OUT = PROJECT_ROOT / "data" / "ih06_tag_report.csv"

COLUMNS = (
    "Tag",
    "Functional Location",
    "Maintenance Plan",
    "Maintenance Item",
    "Item Text",
    "Call",
    "PlanDate",
    "Scheduling Type",
    "Work Order",
    "Order Text",
    "Notification",
    "Attachments",
    "Seconds",
    "Detail",
)
_WIDTHS = (18, 28, 18, 16, 28, 10, 14, 20, 14, 28, 16, 36, 10, 36)

_ORDER_FIELD = "wnd[0]/usr/ctxtCAUFVD-AUFNR"
_NOTIFICATION_BUTTON = "ICON_NTF"
_NOTIFICATION_NAMES = ("RIWO00-QMNUM", "VIQMEL-QMNUM", "QMNUM")
_NOTIFICATION_TEXT = ("VIQMEL-QMTXT", "RIWO00-QMTXT", "QMTXT")
_LONG_TEXT = (
    "wnd[0]/usr/subSUB_ALL:SAPLCOIH:3001/ssubSUB_LEVEL:SAPLCOIH:1100/"
    "subSUB_KOPF:SAPLCOIH:1102/subSUB_TEXT:SAPLCOIH:1103/cntlLTEXT/shell"
)


@dataclass
class ReportRow:
    tag: str
    functional_location: str = ""
    plan: str = ""
    item: str = ""
    item_text: str = ""
    call: str = ""
    plan_date: str = ""
    scheduling_type: str = ""
    work_order: str = ""
    order_text: str = ""
    notification: str = ""
    notification_text: str = ""
    attachments: str = ""
    seconds: str = ""
    detail: str = ""


@dataclass
class ScheduleCall:
    absolute: int
    number: str
    plan_date: str
    scheduling_type: str


def write_csv(
    path: Path,
    rows: Sequence[ReportRow],
    summaries: Optional[Sequence[ih06_findings.FindingSummary]] = None,
) -> Path:
    csv_path = path if path.suffix.lower() == ".csv" else path.with_suffix(".csv")
    table_rows = [_table_row(row) for row in rows]
    findings = list(summaries) if summaries is not None else summarize_report(rows)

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
    _write_findings_csv(csv_path, findings)
    _write_report_workbook(csv_path, table_rows, findings)
    return csv_path


def findings_csv_path(report_csv: Path) -> Path:
    return report_csv.with_name(report_csv.stem + "_findings.csv")


def summarize_report(
    rows: Sequence[ReportRow],
    report_texts: Optional[Dict[str, List[str]]] = None,
    report_names: Optional[Dict[str, List[str]]] = None,
) -> List[ih06_findings.FindingSummary]:
    grouped: Dict[str, List[ReportRow]] = {}
    order: List[str] = []
    for row in rows:
        key = row.tag.strip()
        if key not in grouped:
            grouped[key] = []
            order.append(key)
        grouped[key].append(row)
    texts = report_texts or {}
    names = report_names or {}
    return [
        ih06_findings.summarize_rows(
            tag,
            grouped[tag],
            texts.get(tag, ()),
            names.get(tag, ()),
        )
        for tag in order
    ]


def run(
    config: Config,
    list_path: Path,
    out_path: Path,
    password: Optional[str] = None,
    tags: Optional[Sequence[str]] = None,
) -> List[ReportRow]:
    chosen = [tag.strip() for tag in (tags or ih06.load_tags(list_path)) if tag.strip()]
    if tags is not None:
        for tag in chosen:
            if not ih06._is_tag(tag):
                raise ConfigError(f"Not a functional-location tag: {tag!r}")
    cache_root = ih06_findings.cache_root_for(
        out_path if out_path.suffix.lower() == ".csv" else out_path.with_suffix(".csv")
    )
    report_texts: Dict[str, List[str]] = {}
    report_names: Dict[str, List[str]] = {}
    if config.runtime.mock:
        rows = [_mock_row(tag) for tag in chosen]
        for tag in chosen:
            ih06_findings.reset_tag_cache(cache_root, tag)
            if not tag.strip("*").upper().endswith("0"):
                report_texts[tag] = [
                    "Inspection report. Findings: visual inspection complete. "
                    "No further description was stored with the mock attachment."
                ]
                report_names[tag] = ["inspection-report.pdf"]
        summaries = summarize_report(rows, report_texts, report_names)
        ih06_findings.write_cache(cache_root, summaries)
        write_csv(out_path, rows, summaries)
        return rows

    secret = password if password is not None else resolve(config)
    gui = SapGui.from_config(config, secret)
    rows: List[ReportRow] = []
    with gui.session() as session:
        session.maximise()
        for index, tag in enumerate(chosen, start=1):
            log.info("[%d/%d] %s", index, len(chosen), tag)
            started = time.perf_counter()
            folder = ih06_findings.reset_tag_cache(cache_root, tag)
            budget = ih06_findings.ReportBudget()
            try:
                found = _report_tag(session, tag, folder, budget)
            except Exception as exc:
                log.exception("Failed on tag %s", tag)
                found = [ReportRow(tag=tag, detail=str(exc))]
            seconds = _elapsed_seconds(started)
            for row in found:
                row.seconds = seconds
                rows.append(row)
            report_texts[tag] = list(budget.texts)
            report_names[tag] = list(budget.read_names)
            log.info("%s -> %d row(s), %ss", tag, len(found), seconds)
    summaries = summarize_report(rows, report_texts, report_names)
    ih06_findings.write_cache(cache_root, summaries)
    write_csv(out_path, rows, summaries)
    return rows


def _mock_row(tag: str) -> ReportRow:
    bare = tag.strip("*")
    if bare.upper().endswith("0"):
        return ReportRow(tag=tag, detail="no maintenance plan")
    return ReportRow(
        tag=tag,
        functional_location=f"CLV/FPSOT/{bare}",
        plan=f"IP-{bare}",
        item=f"IP-{bare}-1",
        item_text=f"{bare} inspection",
        call="1",
        plan_date="15.08.2027",
        scheduling_type="Schedule Called",
        work_order="63271454",
        order_text=f"{bare} called order",
        notification="10000001",
        notification_text=f"{bare} visual inspection complete",
        attachments="inspection-report.pdf",
    )


def _report_tag(
    session: SapSession,
    tag: str,
    folder: Optional[Path] = None,
    budget: Optional[ih06_findings.ReportBudget] = None,
) -> List[ReportRow]:
    location, plans, missed = _plans_for_tag(session, tag)
    if missed:
        return [ReportRow(tag=tag, functional_location=location, detail=missed)]
    if not plans:
        return [
            ReportRow(
                tag=tag,
                functional_location=location,
                detail="no maintenance plan",
            )
        ]

    rows: List[ReportRow] = []
    for plan in plans:
        try:
            rows.extend(_report_plan(session, tag, location, plan, folder, budget))
        except Exception as exc:
            log.exception("Failed on %s plan %s", tag, plan)
            rows.append(
                ReportRow(
                    tag=tag,
                    functional_location=location,
                    plan=plan,
                    detail=str(exc),
                )
            )
    return rows or [
        ReportRow(tag=tag, functional_location=location, detail="no schedule call")
    ]


def _plans_for_tag(session: SapSession, tag: str) -> Tuple[str, List[str], str]:
    session.start_transaction("IH06")
    session.dismiss_popups()
    session.set_text(ih06._find_strno(session), ih06.search_pattern(tag))
    notes = ih06._execute(session)
    missed = ih06._first_no_hit(notes)
    if missed:
        return "", [], missed
    status = session.status()
    if status.is_error:
        raise SapError(status.text or "IH06 search failed")

    location = _open_functional_location(session, tag)
    element_id, label = ih06.menu_to_open(
        ih06._menu_leaves(session), session.exists(ih06._RECORDED_MENU)
    )
    log.info("Opening %s for %s", label, tag)
    session.select(element_id)
    session.dismiss_popups()
    if ih06._needs_second_execute(session):
        notes = ih06._execute(session)
    else:
        notes = [session.status().text]
    missed = ih06._first_no_hit(notes)
    if missed:
        return location, [], missed
    status = session.status()
    if status.is_error:
        raise SapError(status.text or "Maintenance item list failed")

    plans, row_count = ih06._read_plans(session)
    if not plans and not row_count:
        return location, [], "no maintenance plan"
    return location, plans, ""


def _open_functional_location(session: SapSession, tag: str) -> str:
    """Double-click the functional location, as the recording does."""
    grid = ih06._find_grid(session)
    if grid is None:
        return ""
    columns = ih06._grid_columns(grid)
    column = _location_column(columns)
    if not column:
        return ""
    try:
        count = int(grid.RowCount)
    except Exception:
        return ""
    chosen = 0
    location = ""
    needle = tag.strip("*").upper()
    for index in range(min(count, 200)):
        try:
            value = str(grid.GetCellValue(index, column) or "").strip()
        except Exception:
            continue
        if not value:
            continue
        if not location:
            chosen = index
            location = value
        if needle and needle in value.upper():
            chosen = index
            location = value
            break
    if not location:
        return ""
    try:
        grid.currentCellRow = chosen
        grid.currentCellColumn = column
        grid.doubleClickCurrentCell()
        session.wait_ready()
        session.dismiss_popups()
    except Exception as exc:
        log.info("Could not open functional location %s: %s", location, exc)
    return location


def _location_column(titled: dict) -> str:
    for title, name in titled.items():
        if title in {"tplnr", "strno", "functional location", "functional loc."}:
            return name
    for title, name in titled.items():
        if "functional loc" in title or title.endswith("tplnr"):
            return name
    return ""


def _report_plan(
    session: SapSession,
    tag: str,
    location: str,
    plan: str,
    folder: Optional[Path] = None,
    budget: Optional[ih06_findings.ReportBudget] = None,
) -> List[ReportRow]:
    _open_plan(session, plan)
    overview = _read_items(session)
    rows: List[ReportRow] = []
    for absolute, item_id, text in overview:
        rows.extend(
            _report_item(
                session, tag, location, plan, absolute, item_id, text, folder, budget
            )
        )
    if not rows:
        rows.append(
            ReportRow(
                tag=tag,
                functional_location=location,
                plan=plan,
                detail="no maintenance item",
            )
        )
    return rows


def _report_item(
    session: SapSession,
    tag: str,
    location: str,
    plan: str,
    absolute: int,
    item_id: str,
    text: str,
    folder: Optional[Path] = None,
    budget: Optional[ih06_findings.ReportBudget] = None,
) -> List[ReportRow]:
    if not _show_item_calls(session, plan, absolute):
        return [
            ReportRow(
                tag=tag,
                functional_location=location,
                plan=plan,
                item=item_id,
                item_text=text,
                detail="could not open schedule calls",
            )
        ]
    opened = _header_item(session) or item_id
    calls = _read_calls(session)
    if not calls:
        return [
            ReportRow(
                tag=tag,
                functional_location=location,
                plan=plan,
                item=opened,
                item_text=text,
                detail="no schedule call",
            )
        ]

    rows: List[ReportRow] = []
    for call in calls:
        row = ReportRow(
            tag=tag,
            functional_location=location,
            plan=plan,
            item=opened,
            item_text=text,
            call=call.number,
            plan_date=call.plan_date,
            scheduling_type=call.scheduling_type,
        )
        try:
            _fill_from_call(session, call, row, folder, budget)
        except Exception as exc:
            log.info("Call %s on %s: %s", call.number or call.absolute, plan, exc)
            row.detail = str(exc)
        rows.append(row)
        if not _show_item_calls(session, plan, absolute):
            row.detail = row.detail or "could not return to the schedule calls"
            break
    return rows


def _show_item_calls(session: SapSession, plan: str, absolute: int) -> bool:
    if _table_named(session, _CALL_TABLE) is None:
        _open_plan(session, plan)
    if absolute != SINGLE_ITEM_ROW and not _select_item_row(session, absolute):
        return False
    if _table_named(session, _CALL_TABLE) is not None:
        return True
    return _select_named(session, "GuiTab", _ITEM_TAB)


def _read_calls(session: SapSession) -> List[ScheduleCall]:
    table = _table_named(session, _CALL_TABLE)
    if table is None:
        return []
    seen = {}

    def add(current) -> int:
        added = 0
        origin = _scroll_position(current)
        for call in _visible_calls(current, origin):
            if call.absolute in seen:
                continue
            if not any((call.number, call.plan_date, call.scheduling_type)):
                continue
            seen[call.absolute] = call
            added += 1
        return added

    add(table)
    total = _int_attr(table, "RowCount")
    visible = _int_attr(table, "VisibleRowCount") or 8
    position = 0
    for _ in range(40):
        try:
            current = _table_named(session, _CALL_TABLE) or table
            current.verticalScrollbar.position = position
            session.wait_ready()
            current = _table_named(session, _CALL_TABLE) or current
            page = add(current)
        except Exception:
            log.info("Stopped paging schedule calls at position %s", position)
            break
        if page == 0 and position:
            break
        position += max(visible, 1)
        if total and position >= total:
            break
    return [seen[key] for key in sorted(seen)]


def _visible_calls(table, origin: int) -> List[ScheduleCall]:
    numbers = {}
    dates = {}
    types = {}
    try:
        count = int(table.Children.Count)
    except Exception:
        return []
    for index in range(count):
        try:
            child = table.Children(index)
        except Exception:
            continue
        name = _control_name(child)
        row = _visible_row(child)
        if row is None:
            continue
        text = _control_text(child)
        if name == "RMIPM-ABNUM":
            numbers[row] = text
        elif name == "RMIPM-NPLDA":
            dates[row] = text
        elif name == "TERMFELD2":
            types[row] = text
    calls: List[ScheduleCall] = []
    for row in sorted(set(numbers) | set(dates) | set(types)):
        calls.append(
            ScheduleCall(
                absolute=origin + row,
                number=numbers.get(row, ""),
                plan_date=dates.get(row, ""),
                scheduling_type=types.get(row, ""),
            )
        )
    return calls


def _fill_from_call(
    session: SapSession,
    call: ScheduleCall,
    row: ReportRow,
    folder: Optional[Path] = None,
    budget: Optional[ih06_findings.ReportBudget] = None,
) -> None:
    if not _select_call_row(session, call.absolute):
        row.detail = "could not select the schedule call"
        return
    if not _press_calls(session):
        row.detail = "Calls did not open a work order"
        return
    order = _read_open_order(session)
    if not order:
        row.detail = session.status().text or "no work order on this call"
        _leave_order(session)
        return
    row.work_order = order
    row.order_text = _order_text(session)
    row.attachments = _attachment_names(
        session, folder, budget, source=f"order:{order}"
    )
    row.notification = _open_notification(session)
    if row.notification:
        row.notification_text = _notification_text(session)
        note_files = _attachment_names(
            session, folder, budget, source=f"notification:{row.notification}"
        )
        row.attachments = _join_attachments(row.attachments, note_files)
        _back(session)
    _leave_order(session)
    if row.work_order and not row.notification:
        _fill_from_iw33(session, row, folder, budget)


def _fill_from_iw33(
    session: SapSession,
    row: ReportRow,
    folder: Optional[Path] = None,
    budget: Optional[ih06_findings.ReportBudget] = None,
) -> None:
    """Reopen the order in IW33 when Calls left the notification unread."""
    if not row.work_order:
        return
    try:
        session.start_transaction("IW33")
        field = _ORDER_FIELD if session.exists(_ORDER_FIELD) else ""
        if not field:
            node = _find_input(session.optional("wnd[0]/usr"), "CAUFVD-AUFNR")
            if node is None:
                return
            node.text = row.work_order
        else:
            session.set_text(field, row.work_order)
        session.send_vkey(0)
        session.dismiss_popups()
        if not row.order_text:
            row.order_text = _order_text(session)
        if not row.attachments:
            row.attachments = _attachment_names(
                session, folder, budget, source=f"order:{row.work_order}"
            )
        if not row.notification:
            row.notification = _open_notification(session)
            if row.notification:
                row.notification_text = row.notification_text or _notification_text(session)
                row.attachments = _join_attachments(
                    row.attachments,
                    _attachment_names(
                        session,
                        folder,
                        budget,
                        source=f"notification:{row.notification}",
                    ),
                )
                _back(session)
    except Exception as exc:
        log.info("IW33 could not reopen order %s: %s", row.work_order, exc)
        if not row.detail:
            row.detail = f"IW33: {exc}"


def _select_call_row(session: SapSession, absolute: int) -> bool:
    table = _table_named(session, _CALL_TABLE)
    if table is None:
        return False
    try:
        table.verticalScrollbar.position = absolute
        session.wait_ready()
    except Exception:
        log.info("Could not scroll schedule calls to row %s", absolute)
    table = _table_named(session, _CALL_TABLE) or table
    try:
        table.getAbsoluteRow(absolute).selected = True
        session.wait_ready()
    except Exception:
        log.info("Could not select schedule call row %s", absolute)
        return False
    _focus_call_number(table, absolute)
    return True


def _focus_call_number(table, absolute: int) -> None:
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
        if _control_name(child) != "RMIPM-ABNUM" or _visible_row(child) != visible:
            continue
        try:
            child.setFocus()
            child.caretPosition = 0
        except Exception:
            log.info("Could not focus call number on row %s", absolute)
        return


def _press_calls(session: SapSession) -> bool:
    button = _find_named(session.optional("wnd[0]/usr"), "CALLS")
    if button is None:
        button = _find_named(session.optional("wnd[0]/usr"), "btnCALLS")
    if button is None:
        return False
    try:
        button.press()
        session.wait_ready()
        session.dismiss_popups()
    except Exception as exc:
        log.info("Calls button failed: %s", exc)
        return False
    return True


def _read_open_order(session: SapSession) -> str:
    user = session.optional("wnd[0]/usr")
    number = _order_number(_field_text(_find_input(user, "CAUFVD-AUFNR")))
    if not number and session.exists(_ORDER_FIELD):
        number = _order_number(session.text(_ORDER_FIELD))
    if not number:
        number = _order_number(session.window_title())
    return number


def _order_text(session: SapSession) -> str:
    user = session.optional("wnd[0]/usr")
    for name in ("CAUFVD-KTEXT", "AUFK-KTEXT"):
        text = _field_text(_find_input(user, name)).strip()
        if text:
            return text
    shell = session.optional(_LONG_TEXT)
    if shell is None:
        return ""
    try:
        return " ".join(str(shell.text or "").split())
    except Exception:
        return ""


def _open_notification(session: SapSession) -> str:
    button = _find_named(session.optional("wnd[0]/usr"), _NOTIFICATION_BUTTON)
    if button is None:
        return ""
    try:
        button.press()
        session.wait_ready()
        session.dismiss_popups()
    except Exception as exc:
        log.info("Notification button failed: %s", exc)
        return ""
    user = session.optional("wnd[0]/usr")
    for name in _NOTIFICATION_NAMES:
        number = _order_number(_field_text(_find_input(user, name)))
        if number:
            return number
    return _order_number(session.window_title())


def _notification_text(session: SapSession) -> str:
    user = session.optional("wnd[0]/usr")
    for name in _NOTIFICATION_TEXT:
        text = _field_text(_find_input(user, name)).strip()
        if text:
            return text
    return ""


def _attachment_names(
    session: SapSession,
    folder: Optional[Path] = None,
    budget: Optional[ih06_findings.ReportBudget] = None,
    source: str = "",
) -> str:
    if not gos._open_attachment_list(session):
        return ""
    grid = gos._attachment_grid(session)
    names: List[str] = []
    if grid is not None:
        for index in range(gos._row_count(grid)):
            name = gos._cell_text(grid, index, "BITM_DESCR") or gos._cell_text(
                grid, index, "DESCRIPTION"
            )
            if name:
                names.append(name)
    if folder is not None and budget is not None:
        try:
            ih06_findings.collect_open_reports(session, folder, budget, source=source)
        except Exception as exc:
            log.info("Could not read report files: %s", exc)
    gos._close_attachment_dialogs(session)
    return "; ".join(names)


def _leave_order(session: SapSession) -> None:
    for _ in range(4):
        if _table_named(session, _CALL_TABLE) is not None:
            return
        if session.exists("wnd[1]"):
            gos._close_attachment_dialogs(session)
            continue
        if not _back(session):
            return


def _back(session: SapSession) -> bool:
    try:
        session.send_vkey(VKEY_F3_BACK)
        session.dismiss_popups()
        return True
    except Exception as exc:
        log.info("Back is not available: %s", exc)
        return False


def _join_attachments(first: str, second: str) -> str:
    names: List[str] = []
    seen = set()
    for blob in (first, second):
        for name in blob.split(";"):
            token = name.strip()
            key = token.casefold()
            if not token or key in seen:
                continue
            seen.add(key)
            names.append(token)
    return "; ".join(names)


def _find_named(node, name: str, depth: int = 0):
    if node is None or depth > 8:
        return None
    wanted = name.upper()
    try:
        count = int(node.Children.Count)
    except Exception:
        return None
    for index in range(count):
        try:
            child = node.Children(index)
        except Exception:
            continue
        child_name = _control_name(child).upper()
        child_id = ""
        try:
            child_id = str(child.Id or "").upper()
        except Exception:
            child_id = ""
        if child_name == wanted or child_id.endswith(wanted):
            return child
        found = _find_named(child, name, depth + 1)
        if found is not None:
            return found
    return None


def _scroll_position(table) -> int:
    try:
        return int(table.verticalScrollbar.position)
    except Exception:
        return 0


def _control_name(node) -> str:
    try:
        return str(node.Name or "")
    except Exception:
        return ""


def _control_text(node) -> str:
    for prop in ("Text", "text"):
        try:
            value = str(getattr(node, prop, "") or "").strip()
        except Exception:
            value = ""
        if value:
            return value
    return ""


def _write_findings_csv(
    report_csv: Path, summaries: Sequence[ih06_findings.FindingSummary]
) -> Path:
    path = findings_csv_path(report_csv)

    def _produce(staged: Path) -> None:
        with staged.open("w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(ih06_findings.FINDING_COLUMNS)
            writer.writerows(item.as_row() for item in summaries)

    try:
        deliver(path, _produce)
    except (PermissionError, ExportError):
        log.warning("Could not overwrite %s; it is open elsewhere.", path.name)
        raise
    log.info("Wrote %d finding summary row(s) to %s", len(summaries), path)
    return path


def _write_report_workbook(
    report_csv: Path,
    table_rows: Sequence[Sequence[str]],
    summaries: Sequence[ih06_findings.FindingSummary],
) -> Path:
    from .xlsx import write_sheets

    path = report_csv.with_suffix(".xlsx")

    def _produce(staged: Path) -> None:
        write_sheets(
            (
                ("IH06 report", COLUMNS, table_rows, _WIDTHS),
                (
                    "Findings",
                    ih06_findings.FINDING_COLUMNS,
                    [item.as_row() for item in summaries],
                    ih06_findings.FINDING_WIDTHS,
                ),
            ),
            staged,
            font_name=IP10_FONT,
            font_size=IP10_FONT_SIZE,
        )

    try:
        deliver(path, _produce)
    except (PermissionError, ExportError):
        log.warning("Could not overwrite %s; it is open elsewhere.", path.name)
        return path
    log.info("Wrote %s with a Findings sheet", path.name)
    return path


def _table_row(row: ReportRow) -> List[str]:
    return [
        row.tag,
        row.functional_location,
        row.plan,
        row.item,
        row.item_text,
        row.call,
        row.plan_date,
        row.scheduling_type,
        row.work_order,
        row.order_text,
        row.notification,
        row.attachments,
        row.seconds,
        row.detail,
    ]
