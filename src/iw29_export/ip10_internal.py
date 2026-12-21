"""IP02 maintenance-item harvest for the same plan list as IP10.

The recorded ip10_internal.vbs opens /nIP02, enters a maintenance plan, selects
a row on the item overview, and opens the Schedule call item tab. This driver
does that for every plan in the text list, and only for items whose description
says Intrusive, Intr., or Internal. "Non Intrusive" and "Non Intr." are not
selected. Each chosen item's call list is read with the same PlanDate, status, completion and due-package
fields as IP10.

Rows whose PlanDate is earlier than today are left out of the CSV. A
complete call is also left out, matching the IP10 lookahead. The columns stay
Inspection Plan, Completion Date, Due Packages, PlanDate, Checks, Seconds.
The same rows are also written to a workbook in Tw Cen MT 10. Identified
maintenance items are written to a separate text log.
"""

from __future__ import annotations

import csv
import re
import time
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

from .config import PROJECT_ROOT, Config
from .credentials import resolve
from .errors import ExportError, SapError
from .files import deliver
from .ip10 import (
    PLAN_COLUMNS,
    _elapsed_seconds,
    _find_plan_field,
    _int_attr,
    _normalize_due_packages,
    _read_visible_pairs,
    _visible_row,
    latest_completion_date,
    load_plans,
    parse_sap_date,
    schedule_check,
    write_plan_workbook,
)
from .logging_setup import get_logger
from .paths import IP10_PLAN_LIST, IP10_PLAN_LIST_LEGACY, first_existing
from .sap import OK_CODE, SapGui, SapSession

log = get_logger("ip10_internal")

DEFAULT_LIST = first_existing(IP10_PLAN_LIST, IP10_PLAN_LIST_LEGACY)
DEFAULT_OUT = PROJECT_ROOT / "data" / "ip10_internal_plan_dates.csv"
DEFAULT_LOG = PROJECT_ROOT / "data" / "ip10_internal_maintenance_items.txt"

_ITEM_TABLE = "SAPLIWP3TCTRL_0220"
_CALL_TABLE = "SAPLIWP3TCTRL_0123"
_ITEM_TAB = "T\\14"
_OVERVIEW_TAB = "T\\10"
_SINGLE_ITEM_TAB = "T\\11"
# Overview row for a plan with one item: IP02 shows it directly, with no row to select.
SINGLE_ITEM_ROW = -1

# absolute overview row, item id, item text
OverviewItem = Tuple[int, str, str]
_NON_INTRUSIVE = re.compile(
    r"\bnon[\s_-]*intr(?:usive|\.)",
    re.IGNORECASE,
)
# "Intr." is the abbreviation SAP uses on the item text, as in "Major Intr. Inspection".
_INTRUSIVE = re.compile(r"\bintr(?:usive\b|\.)", re.IGNORECASE)
_INTERNAL = re.compile(r"\binternal\b", re.IGNORECASE)
# item id, item text, call rows
ItemCalls = Tuple[str, str, Sequence[Sequence[str]]]


@dataclass
class InternalRow:
    plan: str
    plan_date: str
    completion_date: str = ""
    due_packages: str = ""
    check: str = ""
    seconds: str = ""
    detail: str = ""


def is_internal_description(text: str) -> bool:
    """True when the item text says Internal, Intrusive, or Intr. Not Non Intrusive."""
    if _INTERNAL.search(text or ""):
        return True
    without_non = _NON_INTRUSIVE.sub(" ", text or "")
    return _INTRUSIVE.search(without_non) is not None


def keep_call(call: Sequence[str], today: date) -> bool:
    """True when the call is not Complete and its PlanDate is today or later."""
    status = call[1] if len(call) > 1 else ""
    if "complete" in (status or "").lower():
        return False
    parsed = parse_sap_date(call[0] if call else "")
    return parsed is not None and parsed >= today


def rows_for_item(
    plan: str,
    item_calls: Sequence[Sequence[str]],
    today: date,
    seconds: str,
) -> List[InternalRow]:
    """Rows for one item. Past and complete calls are omitted."""
    completed = latest_completion_date(item_calls)
    rows: List[InternalRow] = []
    for call in item_calls:
        if not keep_call(call, today):
            continue
        own_completion = call[2] if len(call) > 2 else ""
        completion = own_completion or completed
        due = _normalize_due_packages(call[3] if len(call) > 3 else "")
        plan_date = call[0]
        rows.append(
            InternalRow(
                plan=plan,
                plan_date=plan_date,
                completion_date=completion,
                due_packages=due,
                check=schedule_check(completion, due, plan_date),
                seconds=seconds,
            )
        )
    return rows


def write_csv(path: Path, rows: Sequence[InternalRow]) -> Path:
    """CSV is the file to open. The workbook beside it is Tw Cen MT 10."""
    csv_path = path if path.suffix.lower() == ".csv" else path.with_suffix(".csv")
    table_rows = [
        [
            row.plan,
            row.completion_date,
            row.due_packages,
            row.plan_date,
            row.check,
            row.seconds,
        ]
        for row in rows
    ]

    def _produce(staged: Path) -> None:
        with staged.open("w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(PLAN_COLUMNS)
            writer.writerows(table_rows)

    try:
        deliver(csv_path, _produce)
    except (PermissionError, ExportError):
        log.warning("Could not overwrite %s; it is open elsewhere.", csv_path.name)
        raise
    log.info("Wrote %d row(s) to %s", len(rows), csv_path)
    write_plan_workbook(csv_path.with_suffix(".xlsx"), table_rows)
    return csv_path


def write_maintenance_log(
    path: Path,
    items: Sequence[ItemId],
    title: str = "Maintenance items identified by ip10_internal.",
) -> Path:
    """One identified maintenance item per line: plan, item, text."""
    lines = [
        f"# {title}",
        "# Inspection Plan, Maintenance Item, Maintenance Item Text",
    ]
    seen = set()
    for plan, item_id, text in _as_log_rows(items):
        key = (plan.upper(), item_id.upper())
        if key in seen:
            continue
        seen.add(key)
        lines.append(f"{plan}\t{item_id}\t{text}")
    body = "\n".join(lines) + "\n"

    def _produce(staged: Path) -> None:
        staged.write_text(body, encoding="utf-8")

    try:
        deliver(path, _produce)
    except (PermissionError, ExportError):
        log.warning("Could not overwrite %s; it is open elsewhere.", path.name)
        raise
    log.info("Wrote %d maintenance item(s) to %s", len(lines) - 2, path)
    return path


def _as_log_rows(items: Sequence) -> List[Tuple[str, str, str]]:
    rows: List[Tuple[str, str, str]] = []
    for item in items:
        if len(item) >= 3:
            rows.append((str(item[0]), str(item[1]), str(item[2])))
        else:
            rows.append((str(item[0]), str(item[1]), ""))
    return rows


def run(
    config: Config,
    list_path: Path,
    out_path: Path,
    log_path: Optional[Path] = None,
    today: Optional[date] = None,
    password: Optional[str] = None,
) -> List[InternalRow]:
    plans = load_plans(list_path)
    as_of = today or date.today()
    item_log: List[Tuple[str, str, str]] = []
    if config.runtime.mock:
        rows: List[InternalRow] = []
        for plan in plans:
            started = time.perf_counter()
            items = [
                item
                for item in _mock_items(plan, as_of)
                if is_internal_description(item[1])
            ]
            seconds = _elapsed_seconds(started)
            item_log.extend((plan, item_id, text) for item_id, text, _calls in items)
            for _item_id, _text, calls in items:
                rows.extend(rows_for_item(plan, calls, as_of, seconds))
        write_csv(out_path, rows)
        write_maintenance_log(log_path or DEFAULT_LOG, item_log)
        return rows

    secret = password if password is not None else resolve(config)
    gui = SapGui.from_config(config, secret)
    rows = []
    with gui.session() as session:
        session.maximise()
        for index, plan in enumerate(plans, start=1):
            log.info("[%d/%d] %s", index, len(plans), plan)
            started = time.perf_counter()
            try:
                _open_plan(session, plan)
                overview_all = _read_items(session)
                overview = []
                for item in overview_all:
                    if is_internal_description(item[2]):
                        overview.append(item)
                    else:
                        log.info(
                            "Leaving item %s (%s); it is not internal or intrusive.",
                            item[1],
                            item[2],
                        )
                item_log.extend(
                    (plan, item_id, text) for _row, item_id, text in overview
                )
                harvested = _read_item_calls(session, overview)
                seconds = _elapsed_seconds(started)
                kept = 0
                for _item_id, _text, calls in harvested:
                    item_rows = rows_for_item(plan, calls, as_of, seconds)
                    kept += len(item_rows)
                    rows.extend(item_rows)
                log.info(
                    "%s -> %d item(s), %d upcoming call(s), %ss",
                    plan,
                    len(overview),
                    kept,
                    seconds,
                )
            except Exception as exc:
                log.exception("Failed on plan %s", plan)
                log.info("%s failed after %ss: %s", plan, _elapsed_seconds(started), exc)
    write_csv(out_path, rows)
    write_maintenance_log(log_path or DEFAULT_LOG, item_log)
    return rows


def _mock_items(plan: str, today: date) -> List[ItemCalls]:
    year = today.year
    past = (f"01.01.{year - 1}", "New start Complete", f"15.01.{year - 1}", "12")
    future = (f"15.08.{year + 1}", "Scheduled Hold", "", "36")
    on_today = (today.strftime("%d.%m.%Y"), "Scheduled Hold", "", "24")
    if plan.upper().endswith("0"):
        first_calls: List[Sequence[str]] = [past]
    else:
        first_calls = [past, future, on_today]
    return [
        (f"{plan}-1", f"{plan} Intrusive Major Insp.", first_calls),
        (f"{plan}-2", f"{plan} Non Intrusive Maj. Insp.", [past]),
    ]


def _open_plan(session: SapSession, plan: str) -> None:
    _decline_save(session)
    session.set_text(OK_CODE, "/nIP02")
    session.send_vkey(0)
    _decline_save(session)
    session.dismiss_popups()
    session.raise_on_error()
    actual = (session.transaction or "").strip().upper()
    if actual != "IP02":
        raise SapError(
            f"Asked SAP for IP02 but it is showing {actual or '<none>'} "
            f"({session.window_title() or 'no title'})."
        )
    field_id = _find_plan_field(session)
    session.set_text(field_id, plan)
    session.send_vkey(0)
    session.dismiss_popups()
    session.raise_on_error()


def _decline_save(session: SapSession) -> None:
    if not session.exists("wnd[1]"):
        return
    text = (session.popup_text() or "").lower()
    if "save" in text:
        log.info("Declining SAP save prompt: %s", session.popup_text())
        session.decline_popup()


def _read_items(session: SapSession) -> List[OverviewItem]:
    table = None
    if _select_named(session, "GuiTab", _OVERVIEW_TAB):
        table = _table_named(session, _ITEM_TABLE)
    if table is None:
        return _single_item(session)
    seen: List[OverviewItem] = []

    def add(page: Sequence[OverviewItem]) -> int:
        added = 0
        known = {item_id for _row, item_id, _text in seen}
        for row, item_id, text in page:
            if not item_id or item_id in known:
                continue
            seen.append((row, item_id, text))
            known.add(item_id)
            added += 1
        return added

    add(_item_page(table, _scroll_position(table)))
    total = _int_attr(table, "RowCount")
    visible = _int_attr(table, "VisibleRowCount") or 8
    position = 0
    for _ in range(40):
        try:
            current = _table_named(session, _ITEM_TABLE) or table
            current.verticalScrollbar.position = position
            session.wait_ready()
            current = _table_named(session, _ITEM_TABLE) or current
            page = _item_page(current, position)
        except Exception:
            log.info("Stopped paging the item overview at position %s", position)
            break
        if add(page) == 0 and position:
            break
        position += max(visible, 1)
        if total and position >= total:
            break
    return seen


def _single_item(session: SapSession) -> List[OverviewItem]:
    """The one item IP02 opens directly when a plan has no item overview."""
    _select_named(session, "GuiTab", _SINGLE_ITEM_TAB)
    user = session.optional("wnd[0]/usr")
    item_id = _find_header_item(user)
    if not item_id:
        raise SapError(
            "IP02 showed neither the maintenance item overview nor a single item."
        )
    text = _find_header_text(user)
    log.info("Plan has one maintenance item, %s (%s).", item_id, text)
    return [(SINGLE_ITEM_ROW, item_id, text)]


def _scroll_position(table) -> int:
    try:
        return int(table.verticalScrollbar.position)
    except Exception:
        return 0


def _item_page(table, origin: int) -> List[OverviewItem]:
    ids = {}
    texts = {}
    try:
        count = int(table.Children.Count)
    except Exception:
        return []
    for index in range(count):
        try:
            child = table.Children(index)
        except Exception:
            continue
        name = _name(child)
        if name not in {"RMIPM-WAPOS", "RMIPM-PSTXT"}:
            continue
        row = _visible_row(child)
        if row is None:
            continue
        text = _text(child)
        if name == "RMIPM-WAPOS":
            ids[row] = text
        else:
            texts[row] = text
    return [
        (origin + row, ids[row], texts.get(row, "")) for row in sorted(ids)
    ]


def _read_item_calls(
    session: SapSession, overview: Sequence[OverviewItem]
) -> List[ItemCalls]:
    harvested: List[ItemCalls] = []
    for absolute, item_id, text in overview:
        if absolute != SINGLE_ITEM_ROW and not _select_item_row(session, absolute):
            log.info("Could not select maintenance item %s", item_id)
            continue
        if not _select_named(session, "GuiTab", _ITEM_TAB):
            raise SapError("IP02 Schedule call item tab was not on screen.")
        opened = _header_item(session) or item_id
        harvested.append((opened, text, _read_call_table(session)))
    return harvested


def _select_item_row(session: SapSession, absolute: int) -> bool:
    _select_named(session, "GuiTab", _OVERVIEW_TAB)
    table = _table_named(session, _ITEM_TABLE)
    if table is None:
        return False
    try:
        table.verticalScrollbar.position = absolute
        session.wait_ready()
    except Exception:
        log.info("Could not scroll the item overview to row %s", absolute)
    table = _table_named(session, _ITEM_TABLE) or table
    try:
        table.getAbsoluteRow(absolute).selected = True
        session.wait_ready()
    except Exception:
        log.info("Could not select item overview row %s", absolute)
        return False
    # ip02_extension.vbs focuses the item number before opening Schedule call item.
    # Without that, the calls tab can stay on the previously selected item.
    _focus_wapos(table, absolute)
    return True


def _focus_wapos(table, absolute: int) -> None:
    """Focus RMIPM-WAPOS on the visible row that shows this absolute overview row."""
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
        if _name(child) != "RMIPM-WAPOS" or _visible_row(child) != visible:
            continue
        try:
            child.setFocus()
            child.caretPosition = 0
        except Exception:
            log.info("Could not focus maintenance item row %s", absolute)
        return


def _read_call_table(session: SapSession) -> List[Tuple[str, str, str, str]]:
    table = _table_named(session, _CALL_TABLE)
    if table is None:
        return []
    seen: List[Tuple[str, str, str, str]] = []

    def add(page: Sequence[Sequence[str]]) -> int:
        added = 0
        for call in page:
            row = (
                call[0] if len(call) > 0 else "",
                call[1] if len(call) > 1 else "",
                call[2] if len(call) > 2 else "",
                call[3] if len(call) > 3 else "",
            )
            if row in seen or not any(row):
                continue
            seen.append(row)
            added += 1
        return added

    add(_read_visible_pairs(table))
    total = _int_attr(table, "RowCount")
    visible = _int_attr(table, "VisibleRowCount") or 8
    position = 0
    for _ in range(40):
        try:
            current = _table_named(session, _CALL_TABLE) or table
            current.verticalScrollbar.position = position
            session.wait_ready()
            current = _table_named(session, _CALL_TABLE) or current
            page = _read_visible_pairs(current)
        except Exception:
            log.info("Stopped paging item calls at position %s", position)
            break
        if add(page) == 0 and position:
            break
        position += max(visible, 1)
        if total and position >= total:
            break
    return seen


def _header_item(session: SapSession) -> str:
    """Maintenance item shown above the call list, not a cell inside a table."""
    user = session.optional("wnd[0]/usr")
    found = _find_header_item(user)
    return found


def _find_header_text(node) -> str:
    """Item text beside the header item number, outside any table."""
    if node is None:
        return ""
    try:
        count = int(node.Children.Count)
    except Exception:
        return ""
    for index in range(count):
        try:
            child = node.Children(index)
        except Exception:
            continue
        try:
            element_id = str(child.Id)
        except Exception:
            element_id = ""
        if _name(child) == "RMIPM-PSTXT" and "tbl" not in element_id.lower():
            return _text(child)
        found = _find_header_text(child)
        if found:
            return found
    return ""


def _find_header_item(node) -> str:
    if node is None:
        return ""
    try:
        count = int(node.Children.Count)
    except Exception:
        return ""
    for index in range(count):
        try:
            child = node.Children(index)
        except Exception:
            continue
        name = _name(child)
        element_id = ""
        try:
            element_id = str(child.Id)
        except Exception:
            element_id = ""
        if name == "RMIPM-WAPOS" and "tbl" not in element_id.lower():
            return _text(child)
        found = _find_header_item(child)
        if found:
            return found
    return ""


def _table_named(session: SapSession, name: str):
    user = session.optional("wnd[0]/usr")
    if user is None:
        return None
    found: List = []
    _collect(user, found, name)
    if not found:
        return None
    found.sort(key=lambda table: _int_attr(table, "RowCount"), reverse=True)
    return found[0]


def _collect(node, found: List, table_name: str) -> None:
    try:
        count = int(node.Children.Count)
    except Exception:
        return
    for index in range(count):
        try:
            child = node.Children(index)
        except Exception:
            continue
        try:
            kind = str(child.Type)
        except Exception:
            kind = ""
        if kind == "GuiTableControl" and _name(child) == table_name:
            found.append(child)
        _collect(child, found, table_name)


def _select_named(session: SapSession, kind: str, name: str) -> bool:
    user = session.optional("wnd[0]/usr")
    node = _find_control(user, kind, name)
    if node is None:
        return False
    try:
        node.select()
        session.wait_ready()
        return True
    except Exception:
        log.info("Could not select %s %s", kind, name)
        return False


def _find_control(node, kind: str, name: str):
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
        try:
            child_kind = str(child.Type)
        except Exception:
            child_kind = ""
        if child_kind == kind and _name(child) == name:
            return child
        found = _find_control(child, kind, name)
        if found is not None:
            return found
    return None


def _name(node) -> str:
    try:
        return str(getattr(node, "Name") or "").strip()
    except Exception:
        return ""


def _text(node) -> str:
    try:
        return str(getattr(node, "Text") or "").strip()
    except Exception:
        return ""
