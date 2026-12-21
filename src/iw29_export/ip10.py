"""Look up the next IP10 PlanDate for a list of maintenance plans.

The recorded planDate.vbs only opens /nIP10 and scrolls the scheduling table.
This driver enters each plan, reads PlanDate, status, Completion date and the
Due packages on that PlanDate row, and keeps the earliest call that is still
on or after today and is not Complete, plus the latest Completion date on the
open scheduling page.
"""

from __future__ import annotations

import csv
import re
import time
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Callable, List, Optional, Sequence, Tuple

from .config import PROJECT_ROOT, Config
from .paths import IP10_PLAN_LIST, IP10_PLAN_LIST_LEGACY, first_existing
from .credentials import resolve
from .errors import ConfigError, ExportError, SapError
from .files import deliver
from .logging_setup import get_logger
from .sap import SapGui, SapSession, relative_id

log = get_logger("ip10")

DEFAULT_LIST = first_existing(IP10_PLAN_LIST, IP10_PLAN_LIST_LEGACY)
DEFAULT_OUT = PROJECT_ROOT / "data" / "ip10_plan_dates.csv"
DEFAULT_MIDDLE_OUT = PROJECT_ROOT / "data" / "ip10_middle_dates.csv"

_SAP_DATE = re.compile(r"^(\d{2})\.(\d{2})\.(\d{4})$")
_PLAN_MAX = 60

_PLAN_FIELDS = (
    "wnd[0]/usr/ctxtRMIPM-WARPL",
    "wnd[0]/usr/ctxtWARPL",
    "wnd[0]/usr/txtRMIPM-WARPL",
)
# Live FR3 path. Screen numbers drift (8031 vs the recording's 0121), so the
# reader also falls back to the table name SAPLIWP3TCTRL_0121.
_TABLE_ID = (
    "wnd[0]/usr/subSUBSCREEN_SCHEDULING:SAPLIWP3:8003/"
    "tabsTABSTRIP_SCHEDULING/tabpT\\01/"
    "ssubSUBSCREEN_BODY:SAPLIWP3:8031/subSUBSCREEN_CALL:SAPLIWP3:0121/"
    "tblSAPLIWP3TCTRL_0121"
)
_TABLE_NAME = "SAPLIWP3TCTRL_0121"

# plan date, status, completion date, due packages (months on that row)
CallRow = Tuple[str, str, str, str]
_CHECK_TOLERANCE_MONTHS = 6


@dataclass
class PlanDateResult:
    plan: str
    plan_date: str
    completion_date: str = ""
    due_packages: str = ""
    check: str = ""
    seconds: str = ""
    detail: str = ""


def _is_plan_id(plan: str) -> bool:
    """True for a SAP plan id, including ``/``, ``\\``, ``|``, ``_`` and ``-``.

    The id must contain a letter or digit. Other printable characters are kept
    so newly created plans are not rejected for punctuation.
    """
    if not 2 <= len(plan) <= _PLAN_MAX:
        return False
    if any(ord(ch) < 32 for ch in plan):
        return False
    return any(ch.isalnum() for ch in plan)


def load_plans(path: Path) -> List[str]:
    """One maintenance plan per line. Comments and blanks are ignored."""
    if not path.is_file():
        raise ConfigError(f"Maintenance plan list not found: {path}")
    plans: List[str] = []
    seen = set()
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        text = line.strip()
        if not text or text.startswith("#"):
            continue
        plan = re.split(r"[\s,;]+", text, maxsplit=1)[0].strip()
        if not _is_plan_id(plan):
            raise ConfigError(f"Not a maintenance plan id: {plan!r} in {path.name}")
        key = plan.upper()
        if key in seen:
            continue
        seen.add(key)
        plans.append(plan)
    if not plans:
        raise ExportError(f"No maintenance plans found in {path.name}.")
    log.info("Loaded %d maintenance plan(s) from %s", len(plans), path.name)
    return plans


def parse_sap_date(text: str) -> Optional[date]:
    match = _SAP_DATE.match((text or "").strip())
    if not match:
        return None
    day, month, year = (int(match.group(i)) for i in (1, 2, 3))
    try:
        return date(year, month, day)
    except ValueError:
        return None


def format_sap_date(value: date) -> str:
    return value.strftime("%d.%m.%Y")


def plan_call(calls: Sequence[Sequence[str]], today: date) -> Optional[Sequence[str]]:
    """Call row for the earliest PlanDate on or after today that is not Complete."""
    best: Optional[Sequence[str]] = None
    best_date: Optional[date] = None
    for call in calls:
        raw_date, status = call[0], call[1]
        if "complete" in (status or "").lower():
            continue
        parsed = parse_sap_date(raw_date)
        if parsed is None or parsed < today:
            continue
        if best_date is None or parsed < best_date:
            best = call
            best_date = parsed
    return best


def middle_plan_call(calls: Sequence[Sequence[str]], today: date) -> Optional[Sequence[str]]:
    """One open call whose PlanDate is in today's calendar year.

    The earliest date still on or after today wins. When every open call this
    year is already on or before today, the latest of those is kept. A date in
    any other year is ignored, including the next year's call.
    """
    in_year: List[Tuple[date, Sequence[str]]] = []
    for call in calls:
        if "complete" in (call[1] or "").lower():
            continue
        parsed = parse_sap_date(call[0] if call else "")
        if parsed is None or parsed.year != today.year:
            continue
        in_year.append((parsed, call))
    if not in_year:
        return None
    upcoming = [item for item in in_year if item[0] >= today]
    pool = upcoming or in_year
    pool.sort(key=lambda item: item[0])
    return pool[0][1] if upcoming else pool[-1][1]


def next_plan_date(calls: Sequence[Sequence[str]], today: date) -> str:
    """Earliest PlanDate on or after today whose status is not Complete.

    ``calls`` are ``(plan_date_text, status_text, ...)`` as shown on the IP10 list.
    The returned text stays in SAP's ``DD.MM.YYYY`` form. Empty when none qualify.
    """
    chosen = plan_call(calls, today)
    return chosen[0] if chosen else ""


def due_packages_for(calls: Sequence[Sequence[str]], today: date) -> str:
    """Due packages on the same row as the harvested PlanDate, as a month count."""
    chosen = plan_call(calls, today)
    if not chosen or len(chosen) < 4:
        return ""
    return _normalize_due_packages(chosen[3])


_DUE_MONTHS = re.compile(
    r"^(\d+)\s*(mon|month|months|m|yr|year|years|y)?$",
    re.IGNORECASE,
)


def parse_due_months(text: str) -> Optional[int]:
    """Month count from an IP10 Due packages cell. ``3 YR`` is 36 months."""
    match = _DUE_MONTHS.match((text or "").strip())
    if not match:
        return None
    value = int(match.group(1))
    unit = (match.group(2) or "").lower()
    if unit in {"yr", "year", "years", "y"}:
        return value * 12
    return value


def _normalize_due_packages(text: str) -> str:
    months = parse_due_months(text)
    if months is None:
        return (text or "").strip()
    return str(months)


def schedule_check(completion: str, due_packages: str, plan_date: str) -> str:
    """✅ when Completion Date + Due Packages is within 6 months of PlanDate.

    The gap is the absolute difference in calendar months, the same comparison
    as Excel ``EDATE``. Blank when any of the three values is missing.
    """
    completed = parse_sap_date(completion)
    planned = parse_sap_date(plan_date)
    months = parse_due_months(due_packages)
    if completed is None or planned is None or months is None:
        return ""
    expected = completed.year * 12 + completed.month + months
    actual = planned.year * 12 + planned.month
    if abs(actual - expected) <= _CHECK_TOLERANCE_MONTHS:
        return "✅"
    return "❌"


def latest_completion_date(calls: Sequence[Sequence[str]]) -> str:
    """Latest non-blank Completion date on the scheduling list, as DD.MM.YYYY."""
    best: Optional[date] = None
    for call in calls:
        raw = call[2] if len(call) > 2 else ""
        parsed = parse_sap_date(raw)
        if parsed is None:
            continue
        if best is None or parsed > best:
            best = parsed
    return format_sap_date(best) if best else ""


IP10_FONT = "Tw Cen MT"
IP10_FONT_SIZE = 10
PLAN_COLUMNS = (
    "Inspection Plan",
    "Completion Date",
    "Due Packages",
    "PlanDate",
    "Checks",
    "Seconds",
)


def write_csv(path: Path, rows: Sequence[PlanDateResult]) -> Path:
    try:
        deliver(path, lambda staged: _write_csv(staged, rows))
    except (PermissionError, ExportError):
        log.warning("Could not overwrite %s; it is open elsewhere.", path.name)
        raise
    write_plan_workbook(
        path.with_suffix(".xlsx"),
        [
            [
                row.plan,
                row.completion_date,
                row.due_packages,
                row.plan_date,
                row.check,
                row.seconds,
            ]
            for row in rows
        ],
    )
    log.info("Wrote %d row(s) to %s", len(rows), path)
    return path


def write_plan_workbook(
    path: Path,
    rows: Sequence[Sequence[str]],
    headers: Sequence[str] = PLAN_COLUMNS,
    column_widths: Sequence[int] = (22, 18, 16, 14, 12, 12),
    sheet_name: str = "IP10",
) -> Path:
    """Sheet in Tw Cen MT 10. A locked workbook does not fail the CSV."""
    from .xlsx import write

    def _produce(staged: Path) -> None:
        write(
            headers=headers,
            rows=rows,
            destination=staged,
            sheet_name=sheet_name,
            column_widths=column_widths,
            font_name=IP10_FONT,
            font_size=IP10_FONT_SIZE,
        )

    try:
        deliver(path, _produce)
    except (PermissionError, ExportError):
        log.warning("Could not overwrite %s; it is open elsewhere.", path.name)
        return path
    log.info("Wrote %s in %s %s", path.name, IP10_FONT, IP10_FONT_SIZE)
    return path


def _write_csv(path: Path, rows: Sequence[PlanDateResult]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(PLAN_COLUMNS)
        for row in rows:
            writer.writerow(
                [
                    row.plan,
                    row.completion_date,
                    row.due_packages,
                    row.plan_date,
                    row.check,
                    row.seconds,
                ]
            )


def run(
    config: Config,
    list_path: Path,
    out_path: Path,
    today: Optional[date] = None,
    password: Optional[str] = None,
    choose: Optional[Callable[[Sequence[Sequence[str]], date], Optional[Sequence[str]]]] = None,
) -> List[PlanDateResult]:
    plans = load_plans(list_path)
    as_of = today or date.today()
    picker = choose or plan_call
    if config.runtime.mock:
        rows = [_mock_row(plan, as_of, choose=picker) for plan in plans]
        write_csv(out_path, rows)
        return rows

    secret = password if password is not None else resolve(config)
    gui = SapGui.from_config(config, secret)
    rows: List[PlanDateResult] = []
    with gui.session() as session:
        for index, plan in enumerate(plans, start=1):
            log.info("[%d/%d] %s", index, len(plans), plan)
            started = time.perf_counter()
            try:
                calls = _read_plan(session, plan)
                fields = _result_fields(calls, as_of, choose=picker)
                chosen, completed, due, check = fields
                detail = "" if chosen else _empty_detail(picker)
                seconds = _elapsed_seconds(started)
                log.info(
                    "%s -> plan %s, completed %s, due %s, check %s, %ss (%d call(s))",
                    plan,
                    chosen or "<none>",
                    completed or "<none>",
                    due or "<none>",
                    check or "<none>",
                    seconds,
                    len(calls),
                )
            except Exception as exc:
                log.exception("Failed on plan %s", plan)
                chosen = ""
                completed = ""
                due = ""
                check = ""
                seconds = _elapsed_seconds(started)
                detail = str(exc)
            rows.append(
                PlanDateResult(
                    plan=plan,
                    plan_date=chosen,
                    completion_date=completed,
                    due_packages=due,
                    check=check,
                    seconds=seconds,
                    detail=detail,
                )
            )
    write_csv(out_path, rows)
    return rows


def _elapsed_seconds(started: float) -> str:
    """Seconds from ``started`` (a ``time.perf_counter`` value) to now."""
    return f"{time.perf_counter() - started:.2f}"


def _empty_detail(choose: Callable) -> str:
    if choose is middle_plan_call:
        return "no PlanDate in the current year"
    return "no upcoming PlanDate"


def _result_fields(
    calls: Sequence[Sequence[str]],
    today: date,
    choose: Callable[[Sequence[Sequence[str]], date], Optional[Sequence[str]]] = plan_call,
) -> Tuple[str, str, str, str]:
    chosen_row = choose(calls, today)
    chosen = chosen_row[0] if chosen_row else ""
    completed = latest_completion_date(calls)
    due = ""
    if chosen_row and len(chosen_row) > 3:
        due = _normalize_due_packages(chosen_row[3])
    return chosen, completed, due, schedule_check(completed, due, chosen)


def _mock_row(
    plan: str,
    today: date,
    choose: Callable[[Sequence[Sequence[str]], date], Optional[Sequence[str]]] = plan_call,
) -> PlanDateResult:
    """Stable demo calls so a list run can be checked without SAP."""
    year = today.year
    if choose is middle_plan_call:
        calls: List[CallRow] = [
            (f"14.02.{year - 1}", "New start Complete", f"27.02.{year - 1}", "12"),
            (f"15.03.{year}", "Scheduled Hold", "", "12"),
            (f"20.12.{year}", "Scheduled Hold", "", "24"),
            (f"15.08.{year + 1}", "Scheduled Hold", "", "36"),
        ]
        if plan.upper().endswith("0"):
            calls = [
                (f"14.02.{year - 1}", "New start Complete", f"27.02.{year - 1}", "12"),
                (f"15.08.{year + 1}", "Scheduled Hold", "", "36"),
            ]
    else:
        calls = [
            (f"01.01.{year - 6}", "New start Complete", f"15.01.{year - 6}", "12"),
            (f"14.02.{year - 4}", "New start Complete", f"27.02.{year - 4}", "24"),
            (f"15.08.{year + 3}", "New start Hold", "", "84"),
            (f"15.02.{year + 7}", "Scheduled Hold", "", "48"),
        ]
        if plan.upper().endswith("0"):
            calls = [(f"14.02.{year - 4}", "New start Complete", f"27.02.{year - 4}", "24")]
    started = time.perf_counter()
    chosen, completed, due, check = _result_fields(calls, today, choose=choose)
    return PlanDateResult(
        plan=plan,
        plan_date=chosen,
        completion_date=completed,
        due_packages=due,
        check=check,
        seconds=_elapsed_seconds(started),
    )


def _read_plan(session: SapSession, plan: str) -> List[CallRow]:
    session.start_transaction("IP10")
    session.dismiss_popups()
    field_id = _find_plan_field(session)
    session.set_text(field_id, plan)
    session.send_vkey(0)
    session.dismiss_popups()
    session.raise_on_error()
    table = _find_table(session)
    if table is None:
        status = session.status()
        raise SapError(
            f"IP10 did not open a scheduling list for {plan}. "
            f"Status: {status.text or session.window_title() or 'no table'}"
        )
    return _read_calls(session, table)


def _find_plan_field(session: SapSession) -> str:
    for element_id in _PLAN_FIELDS:
        if session.exists(element_id):
            return element_id
    user = session.optional("wnd[0]/usr")
    if user is not None:
        found = _walk_for_plan_field(user)
        if found:
            return found
    raise SapError(
        "IP10 maintenance-plan field was not on screen. "
        "Run inspect on IP10 and record the field id."
    )


def _walk_for_plan_field(node) -> str:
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
            kind = str(child.Type)
        except Exception:
            kind = ""
        element_id = ""
        try:
            element_id = relative_id(str(child.Id))
        except Exception:
            element_id = ""
        blob = " ".join(
            _attr(child, name) for name in ("Name", "Tooltip", "Text")
        ).upper()
        if kind in {"GuiCTextField", "GuiTextField"} and (
            "WARPL" in element_id.upper() or "MAINT" in blob or "PLAN" in blob
        ):
            return element_id
        nested = _walk_for_plan_field(child)
        if nested:
            return nested
    return ""


def _find_table(session: SapSession):
    if session.wait_for_element(_TABLE_ID, timeout_s=4):
        table = session.find(_TABLE_ID)
        if _int_attr(table, "RowCount") > 0:
            return table
    user = session.optional("wnd[0]/usr")
    tables: List = []
    if user is not None:
        _collect_tables(user, tables)
    named = [table for table in tables if _attr(table, "Name") == _TABLE_NAME]
    pool = named or tables
    if not pool:
        return None
    pool.sort(key=lambda table: _int_attr(table, "RowCount"), reverse=True)
    best = pool[0]
    if _int_attr(best, "RowCount") <= 0:
        return None
    return best


def _collect_tables(node, found: List) -> None:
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
        if kind == "GuiTableControl":
            found.append(child)
        _collect_tables(child, found)


def _read_calls(session: SapSession, table) -> List[CallRow]:
    """Read every page. Upcoming calls are on the open page; older Completion
    dates sit above it. Re-find the table after each scroll because the
    GuiTableControl COM object does not survive a scrollbar change.
    """
    seen: List[CallRow] = []

    def add(page: List[CallRow]) -> int:
        added = 0
        for call in page:
            if call in seen or not any(call):
                continue
            seen.append(call)
            added += 1
        return added

    add(_read_visible_pairs(table))
    if not seen:
        total = _int_attr(table, "RowCount")
        visible = _int_attr(table, "VisibleRowCount") or total
        try:
            add(_read_visible_via_getcell(table, min(visible or total, total or visible)))
        except Exception:
            return seen
    total = _int_attr(table, "RowCount")
    visible = _int_attr(table, "VisibleRowCount") or 8
    position = 0
    for _ in range(40):
        try:
            current = _find_table(session) or table
            current.verticalScrollbar.position = position
            session.wait_ready()
            current = _find_table(session) or current
            page = _read_visible_pairs(current)
        except Exception:
            log.info("Stopped paging the scheduling list at position %s", position)
            break
        if add(page) == 0 and position:
            break
        position += max(visible, 1)
        if total and position >= total:
            break
    return seen


def _read_visible_pairs(table) -> List[CallRow]:
    """PlanDate is RMIPM-NPLDA; Due packages is TERMFELD3. Ids look like name[col,row]."""
    dates = {}
    statuses = {}
    completions = {}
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
        if name not in {"RMIPM-NPLDA", "TERMFELD2", "RMIPM-LRMDT", "TERMFELD3"}:
            continue
        row = _visible_row(child)
        if row is None:
            continue
        text = _attr(child, "Text")
        if name == "RMIPM-NPLDA":
            dates[row] = text
        elif name == "RMIPM-LRMDT":
            completions[row] = text
        elif name == "TERMFELD3":
            packages[row] = text
        else:
            statuses[row] = text
    pairs: List[CallRow] = []
    for row in sorted(set(dates) | set(statuses) | set(completions) | set(packages)):
        pairs.append(
            (
                dates.get(row, ""),
                statuses.get(row, ""),
                completions.get(row, ""),
                packages.get(row, ""),
            )
        )
    return pairs


def _visible_row(node) -> Optional[int]:
    match = re.search(r"\[(\d+),(\d+)\]", _attr(node, "Id"))
    if not match:
        return None
    return int(match.group(2))


def _read_visible_via_getcell(table, count: int) -> List[CallRow]:
    date_col = _column_index(table, "plandate", "plan date")
    status_col = _column_index(table, "scheduling type", "status")
    done_col = _column_index(table, "completion")
    due_col = _column_index(table, "due package")
    if date_col is None:
        date_col = 1
    rows: List[CallRow] = []
    for offset in range(count):
        raw_date = _cell_text(table, offset, date_col)
        status = _cell_text(table, offset, status_col) if status_col is not None else ""
        completed = _cell_text(table, offset, done_col) if done_col is not None else ""
        due = _cell_text(table, offset, due_col) if due_col is not None else ""
        if raw_date or status or completed or due:
            rows.append((raw_date, status, completed, due))
    return rows


def _column_index(table, *needles: str) -> Optional[int]:
    try:
        columns = getattr(table, "Columns", None)
    except Exception:
        return None
    if columns is None:
        return None
    try:
        count = int(columns.Count)
    except Exception:
        return None
    for index in range(count):
        try:
            column = columns(index)
        except Exception:
            try:
                column = columns.Item(index)
            except Exception:
                continue
        title = _attr(column, "Title").lower()
        if any(needle in title for needle in needles):
            return index
    return None


def _cell_text(table, row: int, column: int) -> str:
    try:
        cell = table.GetCell(row, column)
    except Exception:
        return ""
    return _attr(cell, "Text")


def _int_attr(node, name: str) -> int:
    try:
        return int(getattr(node, name))
    except Exception:
        return 0


def _attr(node, name: str) -> str:
    try:
        return str(getattr(node, name) or "").strip()
    except Exception:
        return ""
