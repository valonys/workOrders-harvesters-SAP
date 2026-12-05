"""Optional feature: engineer IW38/IW39 harvests into Performance and Backlog KPIs.

Not required for IW29 export.

Column mapping (CLV text export → business meaning):
  Order          → work order (user's col F in the wide SoW layout)
  UserStatus     → completion / lifecycle status (QCAP, EXDO, APPR, INIT, SWE…)
  SysStatus      → system status (secondary)
  Basic fin.     → planned due date (user's "col Q" due date in the SoW layout;
                   Actual end is often blank on open orders)
  UserStatus SCE → SECE flag

Performance = count(QCAP or EXDO) / count(work orders)
Backlog     = not complete AND (due_date + 28 days) < today
Age buckets from days overdue after the +28 grace period.
"""

from __future__ import annotations

import csv
import shutil
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from . import convert, xlsx
from .config import Config
from .errors import ConfigError, ExportError
from .logging_setup import get_logger

log = get_logger("iw38_kpi")

COMPLETED_STATUSES = frozenset({"QCAP", "EXDO"})
GRACE_DAYS = 28

BACKLOG_BUCKETS = (
    ("< 6 Months", 0, 183),
    ("6 Months < x < 1 Yrs", 183, 365),
    ("1 Yrs < x < 2 Yrs", 365, 730),
    ("2 Yrs < x < 3 Yrs", 730, 1095),
    ("> 3 Yrs", 1095, 10_000_000),
)

# Item Class comes from column A (Excel XLOOKUP), never invented here.
_ITEM_CLASS_HEADERS = ("item class", "itemclass", "equipment class", "equipmentclass")


@dataclass
class KpiBuildResult:
    fact_csv: Path
    dashboard_xlsx: Optional[Path]
    total_orders: int
    completed: int
    performance_pct: float
    backlog: int
    site: str = ""


def build_for_variant(
    config: Config,
    variant: str = "CLV-PG2026",
    as_of: Optional[date] = None,
    table: Optional[convert.Table] = None,
) -> KpiBuildResult:
    """Read the fixed harvest workbook for ``variant`` and publish KPI outputs."""
    cfg = config.iw38
    folder = cfg.folder or Path.home() / "IW38"
    if table is None:
        site = _site_code(variant)
        table = _load_harvest_table(folder, site=site, system=config.sap.system, variant=variant)
    return build_from_table(table, folder, variant, as_of=as_of)


def build_from_table(
    table: convert.Table,
    folder: Path,
    variant: str,
    as_of: Optional[date] = None,
    item_class_by_order: Optional[Dict[str, str]] = None,
) -> KpiBuildResult:
    """Enrich one site's harvest and upsert into dataset\\FPSO_*.csv only.

    Per-site ``GIR_wo_fact.csv`` / ``CLV_kpi_summary.csv`` etc. are no longer written;
    Power BI consumes the combined FPSO files.
    """
    as_of = as_of or date.today()
    lookup = item_class_by_order or load_item_class_lookup(folder, variant)
    table = ensure_item_class_column(
        table, lookup, folder=folder, site=_site_code(variant)
    )
    # Persist Item Class into the FPSO master lookup (Site, Order, ItemClass).
    save_item_class_lookup(folder, variant, table)
    site = _site_code(variant)
    rows = [
        _enrich_row(
            headers=table.headers,
            row=row,
            as_of=as_of,
            item_class_by_order=lookup,
            site=site,
        )
        for row in table.rows
    ]
    if not rows:
        raise ExportError(f"{variant}: no rows to build KPIs from.")

    completed = sum(1 for r in rows if r["IsCompleted"])
    backlog = sum(1 for r in rows if r["IsBacklog"])
    total = len(rows)
    perf = (completed / total) if total else 0.0

    fact_csv = upsert_fpso_site(
        folder,
        site=site,
        rows=rows,
        variant=variant,
        as_of=as_of,
        total=total,
        completed=completed,
        backlog=backlog,
        performance_pct=perf,
    )
    log.info(
        "%s KPIs: %d WOs, performance %.1f%%, backlog %d → %s",
        variant,
        total,
        perf * 100,
        backlog,
        fact_csv.name,
    )
    return KpiBuildResult(
        fact_csv=fact_csv,
        dashboard_xlsx=None,
        total_orders=total,
        completed=completed,
        performance_pct=perf,
        backlog=backlog,
        site=site,
    )


def _fixed_harvest_name(system: str, variant: str) -> str:
    return f"IW38_{system}_{variant}.xlsx"


def _site_code(variant: str) -> str:
    return variant.split("-", 1)[0].upper()


def _load_harvest_table(
    folder: Path, *, site: str, system: str, variant: str
) -> convert.Table:
    staging = Path(
        __import__("os").environ.get("LOCALAPPDATA", str(Path.home() / "AppData" / "Local"))
    ) / "sap-iw29-export" / "staging"
    texts = sorted(staging.glob("IW39_raw_*.txt"), key=lambda p: p.stat().st_mtime, reverse=True)
    for path in texts:
        try:
            table = convert.read_sap_text(path)
        except Exception:
            continue
        if table.row_count and _looks_like_site(table, site):
            log.info("Loading KPI source from staging %s", path.name)
            return table

    harvest = folder / _fixed_harvest_name(system, variant)
    dated = sorted(folder.glob(f"IW38_{system}_{variant}_*.xlsx"), reverse=True)
    for candidate in (harvest, *dated):
        if not candidate.exists():
            continue
        try:
            return convert.read_xlsx(candidate)
        except ExportError as exc:
            log.info("Could not read %s: %s", candidate.name, exc)

    raise ConfigError(
        f"No harvest data for {variant}. Run `python -m iw29_export iw38` first "
        f"(expected {harvest})."
    )


def _looks_like_site(table: convert.Table, site: str) -> bool:
    idx = _col(table.headers, "Functional Location")
    if idx is None:
        return False
    sample = table.rows[: min(30, len(table.rows))]
    hits = sum(1 for row in sample if str(row[idx] or "").upper().startswith(site))
    return hits >= max(1, len(sample) // 2)


def _enrich_row(
    headers: Sequence[str],
    row: Sequence[Any],
    as_of: date,
    item_class_by_order: Optional[Dict[str, str]] = None,
    site: str = "",
) -> Dict[str, Any]:
    user_status = str(_val(headers, row, "UserStatus") or "")
    sys_status = str(_val(headers, row, "SysStatus") or "")
    tokens = set(user_status.split()) | set(sys_status.split())
    completed = bool(tokens & COMPLETED_STATUSES)
    due = _as_date(_val(headers, row, "Basic fin."))
    if due is None:
        due = _as_date(_val(headers, row, "Bsc start"))
    grace_deadline = due + timedelta(days=GRACE_DAYS) if due else None
    is_backlog = (not completed) and grace_deadline is not None and grace_deadline < as_of
    days_overdue = (as_of - grace_deadline).days if is_backlog and grace_deadline else None
    bucket = _bucket(days_overdue) if is_backlog else ""
    fl_desc = str(_val(headers, row, "Description of functional location") or "")
    desc = str(_val(headers, row, "Desc.") or "")
    fl = str(_val(headers, row, "Functional Location") or "")
    order = _val(headers, row, "Order")
    item_class = resolve_item_class(headers, row, order, item_class_by_order)
    sece = "SECE" if "SCE" in tokens else "NON SECE"
    bsc_start = _as_date(_val(headers, row, "Bsc start"))
    actual_end = _as_date(_val(headers, row, "Actual end"))
    status_primary = _status_primary(tokens, user_status)
    plan_month = bsc_start.strftime("%Y-%m") if bsc_start else ""
    complete_month = actual_end.strftime("%Y-%m") if actual_end else ""
    bucket_sort = next(
        (i for i, (label, _, _) in enumerate(BACKLOG_BUCKETS) if label == bucket),
        "",
    )
    return {
        "Site": site,
        "ItemClass": item_class,
        "WorkOrder": order,
        "Message": _val(headers, row, "Message"),
        "Description": desc,
        "UserStatus": user_status,
        "SysStatus": sys_status,
        "StatusPrimary": status_primary,
        "FunctionalLocation": fl,
        "FunctionalLocationDesc": fl_desc,
        "DueDate": due.isoformat() if due else "",
        "GraceDeadline": grace_deadline.isoformat() if grace_deadline else "",
        "IsCompleted": completed,
        "IsBacklog": is_backlog,
        "DaysOverdue": days_overdue if days_overdue is not None else "",
        "BacklogBucket": bucket,
        "BucketSort": bucket_sort if bucket else "",
        "SECE": sece,
        "BscStart": bsc_start.isoformat() if bsc_start else "",
        "ActualEnd": actual_end.isoformat() if actual_end else "",
        "PlanMonth": plan_month,
        "CompleteMonth": complete_month,
        "MnWkCtr": _val(headers, row, "Mn.wk.ctr"),
        "AsOf": as_of.isoformat(),
    }


def _status_primary(tokens: set, user_status: str) -> str:
    """Single status label for donut / status breakdown visuals."""
    for code in ("QCAP", "EXDO", "APPR", "INIT", "SWE", "COMP", "TECO"):
        if code in tokens:
            return code
    parts = [p for p in str(user_status or "").split() if p]
    return parts[0] if parts else ""


def resolve_item_class(
    headers: Sequence[str],
    row: Sequence[Any],
    order: Any,
    item_class_by_order: Optional[Dict[str, str]] = None,
) -> str:
    """Keep Item Class exactly as column A / XLOOKUP provided it."""
    direct = _item_class_from_headers(headers, row)
    if direct:
        return direct
    key = _order_key(order)
    if item_class_by_order and key in item_class_by_order:
        return item_class_by_order[key]
    return ""


def _item_class_from_headers(headers: Sequence[str], row: Sequence[Any]) -> str:
    for index, header in enumerate(headers):
        name = str(header or "").strip().lower()
        if name in _ITEM_CLASS_HEADERS and index < len(row):
            text = str(row[index] or "").strip()
            if text:
                return text
    # Column A convention when the harvest was enriched in Excel.
    if headers and str(headers[0] or "").strip().lower() in _ITEM_CLASS_HEADERS:
        return str(row[0] or "").strip() if row else ""
    return ""


def _order_key(order: Any) -> str:
    """Stable Order key; repairs date-mangled values such as ``7323-10-22``."""
    return convert.identifier_text(order)


def load_item_class_lookup(folder: Path, variant: str) -> Dict[str, str]:
    """Load Order → Item Class from cache and any enriched workbooks on disk.

    Sources (later wins on key clash — FPSO master is authoritative):
      1. dataset\\{SITE}_item_class_lookup.csv  (runtime cache)
      2. Newest enriched IW38_*_{variant}*.xlsx col A (XLOOKUP)
      3. dataset\\FPSO_item_class_lookup.csv    (Site, Order, ItemClass) ← master
    """
    mapping: Dict[str, str] = {}
    site = _site_code(variant)
    dataset_dir = folder / "dataset"
    cache = dataset_dir / f"{site}_item_class_lookup.csv"
    if cache.exists():
        mapping.update(_read_lookup_csv(cache))
    # Prefer the newest enriched workbook that already has col A = Item Class.
    candidates = sorted(
        list(folder.glob(f"IW38_*_{variant}*.xlsx"))
        + list(folder.glob(f"IW38_*{_site_code(variant)}*.xlsx")),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    for path in candidates:
        name = path.name.upper()
        if "INSPECTION_DASHBOARD" in name or name.startswith("FPSO_"):
            continue
        try:
            extracted = _extract_item_class_map_from_xlsx(path)
        except Exception as exc:
            log.info("Could not read Item Class from %s: %s", path.name, exc)
            continue
        if extracted:
            mapping.update(extracted)
            log.info(
                "Loaded %d Item Class values from %s (XLOOKUP col A)",
                len(extracted),
                path.name,
            )
            break
    fpso = dataset_dir / "FPSO_item_class_lookup.csv"
    if fpso.exists():
        from_fpso = _read_lookup_csv(fpso, site=site)
        if from_fpso:
            mapping.update(from_fpso)
            log.info(
                "Applied %d Item Class value(s) for %s from master %s",
                len(from_fpso),
                site,
                fpso.name,
            )
    from .item_class_fix import apply_to_order_map

    return apply_to_order_map(mapping, folder=folder, site=site)


def save_item_class_lookup(folder: Path, variant: str, table: convert.Table) -> Path:
    """Update master dataset\\FPSO_item_class_lookup.csv for this site (no per-site CSV)."""
    dataset_dir = folder / "dataset"
    dataset_dir.mkdir(parents=True, exist_ok=True)
    site = _site_code(variant)
    order_idx = _col(table.headers, "Order")
    class_idx = None
    for index, header in enumerate(table.headers):
        if str(header or "").strip().lower() in _ITEM_CLASS_HEADERS:
            class_idx = index
            break
    path = dataset_dir / "FPSO_item_class_lookup.csv"
    if order_idx is None or class_idx is None:
        return path
    order_class: Dict[str, str] = {}
    for row in table.rows:
        key = _order_key(row[order_idx] if order_idx < len(row) else "")
        klass = str(row[class_idx] if class_idx < len(row) else "").strip()
        if not key or not klass:
            continue
        if klass.upper().startswith("IFERROR") or "XLOOKUP" in klass.upper():
            continue
        order_class[key] = klass
    if not order_class:
        log.info(
            "Keeping existing FPSO Item Class master (harvest had no values for %s)",
            site,
        )
        return path
    return sync_fpso_item_class_lookup(folder, site=site, order_class=order_class)


def sync_fpso_item_class_lookup(
    folder: Path,
    *,
    site: Optional[str] = None,
    order_class: Optional[Dict[str, str]] = None,
) -> Path:
    """Merge/rewrite dataset\\FPSO_item_class_lookup.csv (Site, Order, ItemClass).

    If ``site`` + ``order_class`` are given, replace that site's rows and keep others.
    Otherwise rebuild from all per-site ``{SITE}_item_class_lookup.csv`` files.
    """
    dataset_dir = folder / "dataset"
    dataset_dir.mkdir(parents=True, exist_ok=True)
    path = dataset_dir / "FPSO_item_class_lookup.csv"
    by_site: Dict[str, Dict[str, str]] = {}

    if path.is_file():
        with path.open("r", encoding="utf-8-sig", newline="") as handle:
            reader = csv.DictReader(handle)
            for row in reader:
                site_key = str(row.get("Site") or row.get("site") or "").strip().upper()
                order = _order_key(row.get("Order") or row.get("order"))
                klass = str(
                    row.get("ItemClass") or row.get("Item Class") or ""
                ).strip()
                if not site_key or not order or not klass:
                    continue
                by_site.setdefault(site_key, {})[order] = klass

    for site_code in ("GIR", "DAL", "PAZ", "CLV"):
        # Legacy per-site caches (optional); FPSO master is authoritative.
        cache = dataset_dir / f"{site_code}_item_class_lookup.csv"
        if cache.is_file() and cache.stat().st_size > 0:
            loaded = _read_lookup_csv(cache)
            if loaded:
                by_site[site_code] = loaded

    if site and order_class is not None:
        site_key = site.upper()
        merged = dict(by_site.get(site_key) or {})
        for order, klass in order_class.items():
            key = _order_key(order)
            text = str(klass or "").strip()
            if key and text:
                merged[key] = text
        by_site[site_key] = merged

    tmp = path.with_suffix(path.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Site", "Order", "ItemClass"])
        for site_key in ("GIR", "DAL", "PAZ", "CLV"):
            for order, klass in sorted((by_site.get(site_key) or {}).items()):
                writer.writerow([site_key, order, klass])
    return _replace_file(tmp, path)


def write_item_class_lookup_xlsx(
    folder: Path, variant: str, table: convert.Table
) -> Path:
    """Write a stable 2-column workbook for Excel XLOOKUP against Order."""
    dataset_dir = folder / "dataset"
    dataset_dir.mkdir(parents=True, exist_ok=True)
    site = _site_code(variant)
    path = dataset_dir / f"{site}_item_class_lookup.xlsx"
    order_idx = _col(table.headers, "Order")
    class_idx = next(
        (
            i
            for i, header in enumerate(table.headers)
            if str(header or "").strip().lower() in _ITEM_CLASS_HEADERS
        ),
        None,
    )
    rows: List[List[object]] = []
    seen = set()
    if order_idx is not None and class_idx is not None:
        for row in table.rows:
            key = _order_key(row[order_idx] if order_idx < len(row) else "")
            klass = str(row[class_idx] if class_idx < len(row) else "").strip()
            if not key or not klass or key in seen:
                continue
            if klass.upper().startswith("IFERROR") or "XLOOKUP" in klass.upper():
                continue
            seen.add(key)
            rows.append([key, klass])
    if not rows and path.is_file():
        return path
    rows.sort(key=lambda item: str(item[0]))
    tmp = path.with_suffix(path.suffix + ".tmp")
    xlsx.write(
        ["Order", "ItemClass"],
        rows,
        tmp,
        sheet_name="Lookup",
        column_widths=(14, 28),
    )
    return _replace_file(tmp, path)

def _read_lookup_csv(path: Path, site: Optional[str] = None) -> Dict[str, str]:
    """Read Order→ItemClass; optional ``site`` filters FPSO-style Site,Order,ItemClass."""
    mapping: Dict[str, str] = {}
    want = site.upper() if site else None
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        for row in reader:
            if want is not None:
                row_site = str(row.get("Site") or row.get("site") or "").strip().upper()
                if row_site and row_site != want:
                    continue
            key = _order_key(row.get("Order") or row.get("order"))
            klass = str(row.get("ItemClass") or row.get("Item Class") or "").strip()
            if key and klass:
                mapping[key] = klass
    return mapping


def ensure_item_class_column(
    table: convert.Table,
    lookup: Dict[str, str],
    *,
    folder: Optional[Path] = None,
    site: str = "",
) -> convert.Table:
    """Guarantee headers start with Item Class, filled from col A or Order lookup.

    Order is always normalised to text so weekly harvests cannot reintroduce
    Excel date corruption that breaks XLOOKUP / cache keys.
    """
    table = convert.normalise_identifier_columns(table)
    headers = list(table.headers)
    has_class = any(str(h or "").strip().lower() in _ITEM_CLASS_HEADERS for h in headers)
    order_idx = _col(headers, "Order")
    # Normalise lookup keys once up front.
    clean_lookup = {
        _order_key(key): str(value).strip()
        for key, value in lookup.items()
        if _order_key(key) and str(value).strip()
    }
    new_rows: List[List[Any]] = []
    from .item_class_fix import correct_item_class, load_rules

    rules = load_rules(folder)

    def _corrected(order: str, klass: str) -> str:
        return correct_item_class(
            order, klass, site=site, folder=folder, rules=rules
        )

    if has_class:
        class_idx = next(
            i
            for i, h in enumerate(headers)
            if str(h or "").strip().lower() in _ITEM_CLASS_HEADERS
        )
        for row in table.rows:
            values = list(row)
            while len(values) < len(headers):
                values.append(None)
            if order_idx is not None:
                values[order_idx] = _order_key(values[order_idx])
            current = str(values[class_idx] or "").strip()
            # Ignore leftover formula text if a cached value was not available.
            if current.upper().startswith("IFERROR") or "XLOOKUP" in current.upper():
                current = ""
            order = values[order_idx] if order_idx is not None else ""
            if not current and order_idx is not None:
                current = clean_lookup.get(order, "")
            values[class_idx] = _corrected(str(order or ""), current)
            new_rows.append(values)
        return convert.Table(headers=headers, rows=new_rows)

    # Prepend Item Class (column A), resolved only from the XLOOKUP cache.
    new_headers = ["Item Class", *headers]
    for row in table.rows:
        values = list(row)
        order = (
            _order_key(values[order_idx])
            if order_idx is not None and order_idx < len(values)
            else ""
        )
        if order_idx is not None and order_idx < len(values):
            values[order_idx] = order
        klass = _corrected(order, clean_lookup.get(order, ""))
        new_rows.append([klass, *values])
    return convert.Table(headers=new_headers, rows=new_rows)


def _extract_item_class_map_from_xlsx(path: Path) -> Dict[str, str]:
    """Read Order → Item Class from an enriched workbook (stdlib ZIP/XML)."""
    import re
    import zipfile
    from xml.etree import ElementTree as ET

    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    mapping: Dict[str, str] = {}

    def col_index(cell_ref: str) -> int:
        letters = re.match(r"([A-Z]+)", cell_ref or "")
        if not letters:
            return 0
        number = 0
        for char in letters.group(1):
            number = number * 26 + (ord(char) - 64)
        return number

    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        strings: List[str] = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", ns):
                texts = [
                    node.text or ""
                    for node in si.iter(
                        "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t"
                    )
                ]
                strings.append("".join(texts))
        sheet_name = next(
            (n for n in names if n.startswith("xl/worksheets/sheet")), None
        )
        if not sheet_name:
            return mapping
        sheet = ET.fromstring(archive.read(sheet_name))

        def cell_val(cell: Any) -> Any:
            kind = cell.attrib.get("t")
            node = cell.find("m:v", ns)
            inline = cell.find("m:is", ns)
            if kind == "inlineStr" and inline is not None:
                return "".join(
                    node.text or ""
                    for node in inline.iter(
                        "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t"
                    )
                )
            if node is None:
                return None
            if kind == "s":
                index = int(node.text)
                return strings[index] if 0 <= index < len(strings) else None
            text = node.text
            # Numeric cells may be mangled date serials for Order.
            try:
                number = float(text)
            except (TypeError, ValueError):
                return text
            if number.is_integer():
                return int(number)
            return number

        rows = sheet.findall("m:sheetData/m:row", ns)
        if not rows:
            return mapping

        def row_values(row_el: Any) -> Dict[int, Any]:
            values: Dict[int, Any] = {}
            for cell in row_el.findall("m:c", ns):
                index = col_index(cell.attrib.get("r", ""))
                if index:
                    values[index] = cell_val(cell)
            return values

        header_map = row_values(rows[0])
        if not header_map:
            return mapping
        class_col = next(
            (
                index
                for index, header in header_map.items()
                if str(header or "").strip().lower() in _ITEM_CLASS_HEADERS
            ),
            None,
        )
        order_col = next(
            (
                index
                for index, header in header_map.items()
                if str(header or "").strip().lower() == "order"
            ),
            None,
        )
        if class_col is None or order_col is None:
            return mapping
        for row in rows[1:]:
            values = row_values(row)
            key = _order_key(values.get(order_col))
            klass = str(values.get(class_col) or "").strip()
            if not key or not klass:
                continue
            if klass.upper().startswith("IFERROR") or "XLOOKUP" in klass.upper():
                continue
            mapping[key] = klass
    return mapping


def _bucket(days_overdue: Optional[int]) -> str:
    if days_overdue is None or days_overdue < 0:
        return ""
    for label, low, high in BACKLOG_BUCKETS:
        if low <= days_overdue < high:
            return label
    return BACKLOG_BUCKETS[-1][0]


def _write_fact_csv(path: Path, rows: List[Dict[str, Any]]) -> None:
    fieldnames = list(rows[0].keys())
    tmp = path.with_suffix(path.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)
    _replace_file(tmp, path)


def _write_summary_csv(
    path: Path,
    *,
    variant: str,
    as_of: date,
    total: int,
    completed: int,
    backlog: int,
    performance_pct: float,
    site: str = "",
) -> None:
    tmp = path.with_suffix(path.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Metric", "Value", "Site", "Variant", "AsOf"])
        writer.writerow(
            ["Global Plan (WOs)", total, site, variant, as_of.isoformat()]
        )
        writer.writerow(
            ["Perf (QCAP or EXDO)", completed, site, variant, as_of.isoformat()]
        )
        writer.writerow(
            [
                "Performance %",
                round(performance_pct, 4),
                site,
                variant,
                as_of.isoformat(),
            ]
        )
        writer.writerow(
            [
                "Backlog (open & due+28 < today)",
                backlog,
                site,
                variant,
                as_of.isoformat(),
            ]
        )
    _replace_file(tmp, path)


def _write_matrix_csv(
    path: Path, rows: List[Dict[str, Any]], site: str = ""
) -> None:
    """Long-form matrix for Power BI matrix visual (Equipment Class × bucket × SECE)."""
    counts: Dict[Tuple[str, str, str], int] = defaultdict(int)
    for row in rows:
        if not row["IsBacklog"]:
            continue
        counts[(row["ItemClass"], row["BacklogBucket"], row["SECE"])] += 1
    tmp = path.with_suffix(path.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(
            ["Site", "EquipmentClass", "BacklogBucket", "SECE", "WO_Count", "BucketSort"]
        )
        sort_map = {label: i for i, (label, _, _) in enumerate(BACKLOG_BUCKETS)}
        for (item_class, bucket, sece), count in sorted(
            counts.items(),
            key=lambda item: (
                item[0][0],
                sort_map.get(item[0][1], 99),
                item[0][2],
            ),
        ):
            writer.writerow(
                [site, item_class, bucket, sece, count, sort_map.get(bucket, 99)]
            )
    _replace_file(tmp, path)


def upsert_fpso_site(
    folder: Path,
    *,
    site: str,
    rows: List[Dict[str, Any]],
    variant: str,
    as_of: date,
    total: int,
    completed: int,
    backlog: int,
    performance_pct: float,
) -> Path:
    """Replace one Site's rows inside dataset\\FPSO_*.csv (Power BI inputs only)."""
    dataset_dir = folder / "dataset"
    dataset_dir.mkdir(parents=True, exist_ok=True)
    site_key = site.upper()
    fact_path = dataset_dir / "FPSO_wo_fact.csv"

    existing = _load_fact_dicts(fact_path)
    kept = [r for r in existing if str(r.get("Site") or "").upper() != site_key]
    merged = kept + [_fact_row_as_dict(r) for r in rows]
    if not merged:
        raise ExportError("FPSO fact would be empty after upsert.")

    fieldnames = list(merged[0].keys())
    for row in merged[1:]:
        for key in row:
            if key not in fieldnames:
                fieldnames.append(key)
    _write_rows_csv(fact_path, fieldnames, merged)

    # Rebuild summary + matrix from the full combined fact (all sites).
    _rewrite_fpso_summary_and_matrix(
        dataset_dir,
        merged,
        touch_site=site_key,
        touch_variant=variant,
        touch_as_of=as_of,
        touch_total=total,
        touch_completed=completed,
        touch_backlog=backlog,
        touch_performance_pct=performance_pct,
    )
    log.info(
        "FPSO dataset upsert %s: %d rows (fact total %d) → %s",
        site_key,
        len(rows),
        len(merged),
        fact_path.name,
    )
    return fact_path


def write_combined_fpso_dataset(
    folder: Path,
    sites: Sequence[str] = ("GIR", "DAL", "PAZ", "CLV"),
) -> Dict[str, Path]:
    """Ensure FPSO_* Power BI files exist; rebuild from harvest workbooks if needed.

    Prefer the in-run ``upsert_fpso_site`` path. This is a safety net for
    ``iw38-kpi`` / end-of-harvest when facts were just upserted, or a full
    rebuild from ``IW38_*_{SITE}-PG2026.xlsx`` when FPSO_wo_fact.csv is missing.
    """
    dataset_dir = folder / "dataset"
    dataset_dir.mkdir(parents=True, exist_ok=True)
    fact_out = dataset_dir / "FPSO_wo_fact.csv"
    summary_out = dataset_dir / "FPSO_kpi_summary.csv"
    matrix_out = dataset_dir / "FPSO_backlog_matrix.csv"

    if fact_out.is_file() and fact_out.stat().st_size > 0:
        rows = _load_fact_dicts(fact_out)
        if rows:
            _rewrite_fpso_summary_and_matrix(dataset_dir, rows)
            log.info(
                "FPSO dataset ready: %d rows → %s",
                len(rows),
                fact_out.name,
            )
            _mirror_clv_wo_fact(dataset_dir, fact_out)
            _apply_item_class_safety_net(folder)
            return {"fact": fact_out, "summary": summary_out, "matrix": matrix_out}

    # Cold start: rebuild each site from the latest harvest workbook.
    for site in sites:
        variant = f"{site}-PG2026"
        harvest = folder / f"IW38_FR3_{variant}.xlsx"
        if not harvest.exists():
            # Try any system code in the filename.
            matches = sorted(folder.glob(f"IW38_*_{variant}.xlsx"))
            harvest = matches[0] if matches else harvest
        if not harvest.exists():
            continue
        try:
            table = convert.read_xlsx(harvest)
            build_from_table(table, folder, variant)
        except Exception as exc:
            log.warning("Could not rebuild %s from %s: %s", site, harvest.name, exc)

    if not fact_out.is_file():
        raise ExportError(
            "No FPSO dataset CSVs found. Run `python -m iw29_export iw38` first."
        )
    _mirror_clv_wo_fact(dataset_dir, fact_out)
    _apply_item_class_safety_net(folder)
    return {
        "fact": fact_out,
        "summary": summary_out,
        "matrix": matrix_out,
    }


def _apply_item_class_safety_net(folder: Path) -> None:
    """Re-apply the explicit Campaign/PV-VII mapping after a harvest rewrite."""
    from .item_class_fix import apply_to_dataset, load_rules

    if not load_rules(folder):
        return
    report = apply_to_dataset(folder, persist_rules=False)
    if report.lookup_changed or report.fact_changed:
        log.info(
            "Item Class corrections applied: lookup %d, fact %d",
            report.lookup_changed,
            report.fact_changed,
        )


def _mirror_clv_wo_fact(dataset_dir: Path, fact_out: Path) -> None:
    """FPSO_Inspection.pbix still queries CLV_wo_fact — keep that file in sync."""
    if not fact_out.is_file():
        return
    clv = dataset_dir / "CLV_wo_fact.csv"
    try:
        shutil.copyfile(fact_out, clv)
        log.info("Mirrored %s → %s (PBIX query CLV_wo_fact)", fact_out.name, clv.name)
    except OSError as exc:
        log.warning("Could not mirror %s: %s", clv.name, exc)


def _fact_row_as_dict(row: Dict[str, Any]) -> Dict[str, str]:
    out: Dict[str, str] = {}
    for key, value in row.items():
        if isinstance(value, bool):
            out[key] = "True" if value else "False"
        elif value is None:
            out[key] = ""
        else:
            out[key] = str(value)
    return out


def _load_fact_dicts(path: Path) -> List[Dict[str, str]]:
    if not path.is_file() or path.stat().st_size == 0:
        return []
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        if not reader.fieldnames:
            return []
        return [{key: (row.get(key) or "") for key in reader.fieldnames} for row in reader]


def _rewrite_fpso_summary_and_matrix(
    dataset_dir: Path,
    fact_rows: Sequence[Dict[str, str]],
    *,
    touch_site: str = "",
    touch_variant: str = "",
    touch_as_of: Optional[date] = None,
    touch_total: int = 0,
    touch_completed: int = 0,
    touch_backlog: int = 0,
    touch_performance_pct: float = 0.0,
) -> None:
    """Rewrite FPSO_kpi_summary.csv + FPSO_backlog_matrix.csv from fact rows."""
    summary_path = dataset_dir / "FPSO_kpi_summary.csv"
    # Preserve prior summary rows for sites not in this fact snapshot when possible.
    prior: Dict[str, Dict[str, str]] = {}
    if summary_path.is_file():
        with summary_path.open("r", encoding="utf-8-sig", newline="") as handle:
            reader = csv.DictReader(handle)
            for row in reader:
                site = str(row.get("Site") or "").upper()
                metric = str(row.get("Metric") or "")
                if site and metric:
                    prior[f"{site}|{metric}"] = dict(row)

    # Compute per-site totals from fact.
    by_site: Dict[str, List[Dict[str, str]]] = defaultdict(list)
    for row in fact_rows:
        site = str(row.get("Site") or "").upper()
        if site:
            by_site[site].append(row)

    summary_rows: List[Dict[str, str]] = []
    for site, rows in by_site.items():
        if site == touch_site.upper() and touch_variant:
            total = touch_total
            completed = touch_completed
            backlog = touch_backlog
            perf = touch_performance_pct
            as_of = (touch_as_of or date.today()).isoformat()
            variant = touch_variant
        else:
            total = len(rows)
            completed = sum(1 for r in rows if _truthy(r.get("IsCompleted")))
            backlog = sum(1 for r in rows if _truthy(r.get("IsBacklog")))
            perf = (completed / total) if total else 0.0
            as_of = next((r.get("AsOf") or "" for r in rows if r.get("AsOf")), "")
            variant = prior.get(f"{site}|Global Plan (WOs)", {}).get("Variant") or f"{site}-PG2026"
        for metric, value in (
            ("Global Plan (WOs)", total),
            ("Perf (QCAP or EXDO)", completed),
            ("Performance %", round(perf, 4)),
            ("Backlog (open & due+28 < today)", backlog),
        ):
            summary_rows.append(
                {
                    "Metric": metric,
                    "Value": str(value),
                    "Site": site,
                    "Variant": variant,
                    "AsOf": as_of,
                }
            )

    if summary_rows:
        _write_rows_csv(
            summary_path,
            ["Metric", "Value", "Site", "Variant", "AsOf"],
            summary_rows,
        )

    # Matrix from backlog rows across all sites.
    matrix_path = dataset_dir / "FPSO_backlog_matrix.csv"
    counts: Dict[Tuple[str, str, str, str], int] = defaultdict(int)
    for row in fact_rows:
        if not _truthy(row.get("IsBacklog")):
            continue
        site = str(row.get("Site") or "").upper()
        counts[
            (
                site,
                str(row.get("ItemClass") or ""),
                str(row.get("BacklogBucket") or ""),
                str(row.get("SECE") or ""),
            )
        ] += 1
    sort_map = {label: i for i, (label, _, _) in enumerate(BACKLOG_BUCKETS)}
    matrix_rows: List[Dict[str, str]] = []
    for (site, item_class, bucket, sece), count in sorted(
        counts.items(),
        key=lambda item: (
            item[0][0],
            item[0][1],
            sort_map.get(item[0][2], 99),
            item[0][3],
        ),
    ):
        matrix_rows.append(
            {
                "Site": site,
                "EquipmentClass": item_class,
                "BacklogBucket": bucket,
                "SECE": sece,
                "WO_Count": str(count),
                "BucketSort": str(sort_map.get(bucket, 99)),
            }
        )
    _write_rows_csv(
        matrix_path,
        ["Site", "EquipmentClass", "BacklogBucket", "SECE", "WO_Count", "BucketSort"],
        matrix_rows,
    )


def _truthy(value: Any) -> bool:
    text = str(value or "").strip().lower()
    return text in {"1", "true", "yes", "y"}


def _read_csv_rows_with_site(
    paths: Sequence[Path],
    *,
    site_hint_from_name: bool = False,
) -> Tuple[List[Dict[str, str]], List[str]]:
    rows: List[Dict[str, str]] = []
    fieldnames: List[str] = []
    for path in paths:
        if not path.is_file():
            continue
        site_guess = ""
        if site_hint_from_name:
            site_guess = path.name.split("_", 1)[0].upper()
        with path.open("r", encoding="utf-8-sig", newline="") as handle:
            reader = csv.DictReader(handle)
            if not reader.fieldnames:
                continue
            for name in reader.fieldnames:
                if name not in fieldnames:
                    fieldnames.append(name)
            if "Site" not in fieldnames:
                fieldnames.insert(0, "Site")
            for raw in reader:
                row = {key: (raw.get(key) or "") for key in fieldnames}
                if not str(row.get("Site") or "").strip():
                    row["Site"] = site_guess
                rows.append(row)
    return rows, fieldnames


def _write_rows_csv(
    path: Path, fieldnames: Sequence[str], rows: Sequence[Dict[str, str]]
) -> None:
    tmp = path.with_suffix(path.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(fieldnames), extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)
    _replace_file(tmp, path)


def _replace_file(tmp: Path, path: Path) -> Path:
    import os

    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        os.replace(str(tmp), str(path))
        return path
    except PermissionError:
        # File open in Excel/Power BI — write a sibling refresh copy instead.
        alt = path.with_name(path.stem + "_refresh" + path.suffix)
        os.replace(str(tmp), str(alt))
        log.warning(
            "Could not overwrite %s (file in use). Wrote %s instead.",
            path.name,
            alt.name,
        )
        return alt


def _write_dashboard_xlsx(
    path: Path,
    rows: List[Dict[str, Any]],
    *,
    variant: str,
    as_of: date,
    total: int,
    completed: int,
    backlog: int,
    performance_pct: float,
) -> None:
    """Single overwrite workbook Power BI (or Excel) can point at."""
    try:
        from openpyxl import Workbook
        from openpyxl.chart import BarChart, Reference
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        # Stdlib fallback: KPI strip + fact in one sheet (Power BI uses the CSVs).
        headers = [
            "Metric",
            "Value",
            "",
            *list(rows[0].keys()),
        ]
        summary = [
            ["Global Plan (WOs)", total, "", *([""] * len(rows[0]))],
            ["Perf (QCAP or EXDO)", completed, "", *([""] * len(rows[0]))],
            ["Performance %", round(performance_pct, 4), "", *([""] * len(rows[0]))],
            ["Backlog", backlog, "", *([""] * len(rows[0]))],
            [],
        ]
        # Simpler: write fact only; summary/matrix live as CSVs beside it.
        fact_headers = list(rows[0].keys())
        values = [[row.get(h, "") for h in fact_headers] for row in rows]
        xlsx.write(fact_headers, values, path, sheet_name="Fact")
        del headers, summary
        return

    wb = Workbook()

    # --- KPI strip ---
    kpi = wb.active
    kpi.title = "KPI"
    kpi["A1"] = f"{_site_code(variant)} Topside SoW Progress — smoke test"
    kpi["A1"].font = Font(bold=True, size=14)
    kpi["A2"] = f"Variant {variant} · as of {as_of.isoformat()} · source IW39 harvest"
    kpi["A4"] = "Global Plan (WOs)"
    kpi["B4"] = total
    kpi["A5"] = "Perf (QCAP ∪ EXDO)"
    kpi["B5"] = completed
    kpi["A6"] = "Performance %"
    kpi["B6"] = performance_pct
    kpi["B6"].number_format = "0.0%"
    kpi["A7"] = "Backlog (open & due+28 < today)"
    kpi["B7"] = backlog
    kpi["A8"] = "Target (YTD) note"
    kpi["B8"] = "Set in Power BI once confirmed"
    for cell in ("B4", "B5", "B7"):
        kpi[cell].font = Font(bold=True, size=16, color="1F4E79")
    kpi["B5"].font = Font(bold=True, size=16, color="548235")
    kpi["B6"].font = Font(bold=True, size=16, color="548235")

    # --- Backlog matrix (Equipment Class × age bucket × SECE) ---
    matrix = wb.create_sheet("BacklogMatrix")
    bucket_labels = [b[0] for b in BACKLOG_BUCKETS]
    classes = sorted({r["ItemClass"] for r in rows if r["IsBacklog"]} or {"Other"})
    # Header
    matrix["A1"] = f"{_site_code(variant)} 2026 Backlog Status Per Equipment"
    matrix["A1"].font = Font(bold=True, size=12)
    matrix["A3"] = "Equipment Class"
    col = 2
    fills = {
        "< 6 Months": "548235",
        "6 Months < x < 1 Yrs": "A9D08E",
        "1 Yrs < x < 2 Yrs": "FFD966",
        "2 Yrs < x < 3 Yrs": "F4B183",
        "> 3 Yrs": "C00000",
    }
    sece_fill = PatternFill("solid", fgColor="F8CBAD")
    non_fill = PatternFill("solid", fgColor="BDD7EE")
    for bucket in bucket_labels:
        matrix.cell(3, col, bucket)
        matrix.cell(3, col).fill = PatternFill("solid", fgColor=fills[bucket])
        matrix.cell(3, col).font = Font(bold=True, color="FFFFFF" if bucket == "> 3 Yrs" else "000000")
        matrix.merge_cells(start_row=3, start_column=col, end_row=3, end_column=col + 1)
        matrix.cell(4, col, "SECE")
        matrix.cell(4, col + 1, "NON SECE")
        matrix.cell(4, col).fill = sece_fill
        matrix.cell(4, col + 1).fill = non_fill
        col += 2
    matrix.cell(3, col, "Grand Total")
    matrix.cell(3, col).font = Font(bold=True)

    counts: Dict[Tuple[str, str, str], int] = defaultdict(int)
    for row in rows:
        if not row["IsBacklog"]:
            continue
        counts[(row["ItemClass"], row["BacklogBucket"], row["SECE"])] += 1

    r = 5
    for item_class in classes:
        matrix.cell(r, 1, item_class)
        c = 2
        row_total = 0
        for bucket in bucket_labels:
            sece_n = counts[(item_class, bucket, "SECE")]
            non_n = counts[(item_class, bucket, "NON SECE")]
            matrix.cell(r, c, sece_n or None)
            matrix.cell(r, c + 1, non_n or None)
            row_total += sece_n + non_n
            c += 2
        matrix.cell(r, c, row_total or None)
        r += 1

    # Totals
    matrix.cell(r, 1, "Total")
    matrix.cell(r, 1).font = Font(bold=True)
    c = 2
    grand = 0
    for bucket in bucket_labels:
        sece_n = sum(counts[(cls, bucket, "SECE")] for cls in classes)
        non_n = sum(counts[(cls, bucket, "NON SECE")] for cls in classes)
        matrix.cell(r, c, sece_n or None)
        matrix.cell(r, c + 1, non_n or None)
        matrix.cell(r + 1, c, (sece_n + non_n) or None)
        grand += sece_n + non_n
        c += 2
    matrix.cell(r + 1, 1, "Grand Total")
    matrix.cell(r + 1, 1).font = Font(bold=True, color="C00000")
    matrix.cell(r + 1, c, grand)
    matrix.cell(r + 1, c).font = Font(bold=True, color="C00000")

    # --- Backlog bucket chart data ---
    chart_sheet = wb.create_sheet("BacklogByAge")
    chart_sheet["A1"] = "BacklogBucket"
    chart_sheet["B1"] = "SECE"
    chart_sheet["C1"] = "NON SECE"
    chart_sheet["D1"] = "Total"
    for i, bucket in enumerate(bucket_labels, start=2):
        sece_n = sum(counts[(cls, bucket, "SECE")] for cls in classes)
        non_n = sum(counts[(cls, bucket, "NON SECE")] for cls in classes)
        chart_sheet.cell(i, 1, bucket)
        chart_sheet.cell(i, 2, sece_n)
        chart_sheet.cell(i, 3, non_n)
        chart_sheet.cell(i, 4, sece_n + non_n)
    bar = BarChart()
    bar.type = "col"
    bar.grouping = "stacked"
    bar.title = f"{_site_code(variant)} Backlog by age bucket"
    bar.y_axis.title = "Nb of WO"
    bar.x_axis.title = "Age bucket"
    data = Reference(chart_sheet, min_col=2, min_row=1, max_col=3, max_row=1 + len(bucket_labels))
    cats = Reference(chart_sheet, min_col=1, min_row=2, max_row=1 + len(bucket_labels))
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.shape = 4
    chart_sheet.add_chart(bar, "F2")

    # --- Fact ---
    fact = wb.create_sheet("Fact")
    headers = list(rows[0].keys())
    for c, header in enumerate(headers, start=1):
        cell = fact.cell(1, c, header)
        cell.font = Font(bold=True)
    for r_i, row in enumerate(rows, start=2):
        for c, header in enumerate(headers, start=1):
            fact.cell(r_i, c, row.get(header, ""))

    # --- Power BI measure crib ---
    dax = wb.create_sheet("PowerBI_Measures")
    dax["A1"] = "Paste into Power BI (or connect to dataset\\*_wo_fact.csv)"
    dax["A1"].font = Font(bold=True)
    measures = [
        ("Total WOs", "COUNTROWS( Fact )"),
        (
            "Completed",
            'CALCULATE( COUNTROWS( Fact ), Fact[IsCompleted] = TRUE() )',
        ),
        (
            "Performance %",
            "DIVIDE( [Completed], [Total WOs] )",
        ),
        (
            "Backlog",
            'CALCULATE( COUNTROWS( Fact ), Fact[IsBacklog] = TRUE() )',
        ),
        (
            "Completed rule",
            "UserStatus/SysStatus contains QCAP or EXDO",
        ),
        (
            "Backlog rule",
            "NOT completed AND (Basic fin. + 28 days) < TODAY()",
        ),
        (
            "SECE rule",
            "UserStatus contains SCE",
        ),
    ]
    dax["A3"] = "Measure"
    dax["B3"] = "DAX / rule"
    for i, (name, expr) in enumerate(measures, start=4):
        dax.cell(i, 1, name)
        dax.cell(i, 2, expr)
    dax.column_dimensions["A"].width = 18
    dax.column_dimensions["B"].width = 70

    for sheet in wb.worksheets:
        for column_cells in sheet.columns:
            letter = get_column_letter(column_cells[0].column)
            width = min(40, max(10, max(len(str(c.value or "")) for c in column_cells[:50]) + 2))
            sheet.column_dimensions[letter].width = width

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def _col(headers: Sequence[str], name: str) -> Optional[int]:
    try:
        return list(headers).index(name)
    except ValueError:
        return None


def _val(headers: Sequence[str], row: Sequence[Any], name: str) -> Any:
    idx = _col(headers, name)
    if idx is None or idx >= len(row):
        return None
    return row[idx]


def _as_date(value: Any) -> Optional[date]:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    # Stdlib xlsx reads often leave Excel day-serials as ints.
    coerced = convert.excel_serial_to_date(value)
    if isinstance(coerced, date):
        return coerced
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%Y%m%d", "%d/%m/%Y"):
        try:
            parsed = datetime.strptime(text[:10], fmt).date()
        except ValueError:
            continue
        if fmt == "%Y%m%d" and not (1990 <= parsed.year <= 2100):
            continue
        return parsed
    return None


def _iso(value: Any) -> str:
    d = _as_date(value)
    return d.isoformat() if d else ""
