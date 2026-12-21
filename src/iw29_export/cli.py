"""Command line entry point. This is what Task Scheduler runs."""

from __future__ import annotations

import argparse
import getpass
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

from . import __version__, archive, catalog, credentials, doctor, logging_setup, pipeline
from .config import Config
from .errors import ConfigError, EmptyResultError, Iw29Error
from .logging_setup import get_logger

log = get_logger("cli")

COMMANDS = catalog.command_names()
_EPILOG = catalog.cli_epilog()


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="iw29-export",
        description=(
            "SAP GUI harvester suite: IW29 notification lists, IW22 notification "
            "jobs, IW39 order lists (CLI name iw38), and related ops commands. "
            "Run `catalog` for the labelled map."
        ),
        epilog=_EPILOG,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "command", nargs="?", default="run", choices=COMMANDS, help=argparse.SUPPRESS
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument(
        "-c", "--config", type=Path, help="path to a TOML config (default: config.toml)"
    )
    parser.add_argument(
        "--log-level", choices=["DEBUG", "INFO", "WARNING", "ERROR"], help="override log level"
    )
    parser.add_argument("-q", "--quiet", action="store_true", help="no console output")
    parser.add_argument("--mock", action="store_true", help="use generated data, never touch SAP")
    parser.add_argument("--system", help="override sap.system, e.g. FR3")
    parser.add_argument("--variant", help="override selection.variant")
    parser.add_argument("--days", type=int, help="override selection.lookback_days")
    parser.add_argument("--date-from", help="override selection.date_from (YYYY-MM-DD)")
    parser.add_argument("--date-to", help="override selection.date_to (YYYY-MM-DD)")
    parser.add_argument("--out", type=Path, help="override export.folder")
    parser.add_argument("--no-archive", action="store_true", help="skip the archive pass")
    parser.add_argument("--no-dataset", action="store_true", help="skip the Power BI dataset")
    parser.add_argument(
        "--no-master",
        action="store_true",
        help="skip syncing the master dashboard Open_NINC sheet",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="archive / correct-item-class / iw22-cleanup / iw22-priority: preview without saving",
    )
    parser.add_argument(
        "--execute",
        action="store_true",
        help="inspect command only: run the report first and dump the result screen",
    )
    parser.add_argument(
        "--batch",
        action="append",
        dest="batches",
        help="iw22-attachments only: run one FPSO batch (repeatable: GIR, DAL, PAZ, CLV)",
    )
    parser.add_argument(
        "--list",
        type=Path,
        dest="list_path",
        help=(
            "input list: iw22-cleanup / iw22-priority (.txt/.csv/.xlsx) or "
            "ip10 / ip02 / ih06 / ih06-report (.txt, one id per line)"
        ),
    )
    parser.add_argument(
        "--from-token",
        default="ST",
        dest="from_token",
        help="iw22-cleanup: slash-delimited token to replace when --list has notification numbers only (default: ST)",
    )
    parser.add_argument(
        "--to-token",
        default="SA",
        dest="to_token",
        help="iw22-cleanup: replacement token when --list has notification numbers only (default: SA)",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=0,
        dest="limit",
        help="iw22-cleanup / iw22-priority: stop after N notifications (0 = all)",
    )
    parser.add_argument(
        "--sheet",
        default="",
        dest="sheet",
        help="iw22-cleanup / iw22-priority: worksheet name when --list is an Excel workbook",
    )
    parser.add_argument(
        "--check-current",
        action="store_true",
        dest="check_current",
        help="iw22-cleanup: skip rows whose live SAP text differs from Expected Description",
    )
    parser.add_argument(
        "--allow-truncate",
        action="store_true",
        dest="allow_truncate",
        help="iw22-cleanup: truncate descriptions longer than 40 chars instead of failing",
    )
    parser.add_argument(
        "--variants",
        nargs="+",
        dest="iw38_variants",
        help="iw38 / iw38-kpi only: limit to these variants (e.g. CLV-PG2026)",
    )
    parser.add_argument(
        "--orders",
        nargs="+",
        dest="item_class_orders",
        help="correct-item-class: work order numbers to remap",
    )
    parser.add_argument(
        "--from-class",
        default="Pressure Vessel (VII)",
        dest="item_class_from",
        help="correct-item-class: current Item Class to match",
    )
    parser.add_argument(
        "--to-class",
        default="Campaign",
        dest="item_class_to",
        help="correct-item-class: replacement Item Class",
    )
    parser.add_argument(
        "--mapping",
        type=Path,
        dest="item_class_mapping",
        help="correct-item-class: extra mapping CSV (Site,Order,FromClass,ToClass)",
    )
    parser.add_argument(
        "--tags",
        nargs="+",
        dest="sp_tags",
        help="sp-attachments or ih06-report: harvest these tags instead of the list file",
    )
    parser.add_argument(
        "--json",
        action="store_true",
        dest="json_summary",
        help="ih06-report: print the findings summaries as JSON for the inspection notes box",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    command = args.command or "run"

    if command == "catalog":
        print(catalog.format_catalog(), end="")
        return 0

    try:
        config = _load_config(args)
    except Iw29Error as exc:
        print(f"Configuration problem: {exc}", file=sys.stderr)
        return exc.exit_code

    log_path = logging_setup.configure(
        config.log_folder, config.runtime.log_level, console=not args.quiet
    )

    handlers = {
        "run": _command_run,
        "check": _command_check,
        "inspect": _command_inspect,
        "sync-master": _command_sync_master,
        "iw22-attachments": _command_iw22_attachments,
        "iw22-merge-pdfs": _command_iw22_merge_pdfs,
        "iw22-lookup": _command_iw22_lookup,
        "iw22-cleanup": _command_iw22_cleanup,
        "iw22-priority": _command_iw22_priority,
        "iw38": _command_iw38,
        "iw38-kpi": _command_iw38_kpi,
        "ip10": _command_ip10,
        "ip10-middle": _command_ip10_middle,
        "ip10-internal": _command_ip10_internal,
        "ip10-called": _command_ip10_called,
        "ip10-wo": _command_ip10_wo,
        "ip02": _command_ip02,
        "ih06": _command_ih06,
        "ih06-report": _command_ih06_report,
        "correct-item-class": _command_correct_item_class,
        "sp-attachments": _command_sp_attachments,
        "archive": _command_archive,
        "gui": _command_gui,
        "store-password": _command_store_password,
        "forget-password": _command_forget_password,
        "catalog": _command_catalog,
    }

    try:
        return handlers[command](config, args)
    except EmptyResultError as exc:
        log.warning("%s", exc)
        return exc.exit_code
    except Iw29Error as exc:
        log.error("%s", exc)
        if args.quiet:
            print(f"Failed: {exc}", file=sys.stderr)
        print(f"Details in {log_path}", file=sys.stderr)
        return exc.exit_code
    except KeyboardInterrupt:
        log.warning("Interrupted by the user.")
        return 130
    except Exception as exc:  # pragma: no cover - last resort
        log.exception("Unexpected failure")
        print(f"Unexpected failure: {exc}\nDetails in {log_path}", file=sys.stderr)
        return 1


def _load_config(args: argparse.Namespace) -> Config:
    config = Config.load(args.config)
    overrides: Dict[str, Any] = {}
    if getattr(args, "mock", False):
        overrides["runtime.mock"] = True
    if getattr(args, "system", None):
        overrides["sap.system"] = args.system
    if getattr(args, "variant", None) is not None:
        overrides["selection.variant"] = args.variant
    if getattr(args, "days", None) is not None:
        overrides["selection.lookback_days"] = args.days
        overrides["selection.date_from"] = ""
    if getattr(args, "date_from", None):
        overrides["selection.date_from"] = args.date_from
    if getattr(args, "date_to", None):
        overrides["selection.date_to"] = args.date_to
    if getattr(args, "out", None):
        overrides["export.folder"] = Path(args.out).expanduser()
    if getattr(args, "no_dataset", False):
        overrides["dataset.enabled"] = False
    if getattr(args, "no_master", False):
        overrides["master_dashboard.enabled"] = False
    if getattr(args, "no_archive", False):
        overrides["archive.enabled"] = False
    if getattr(args, "log_level", None):
        overrides["runtime.log_level"] = args.log_level
    return config.with_overrides(**overrides) if overrides else config


def _command_run(config: Config, args: argparse.Namespace) -> int:
    failures = [check for check in doctor.run(config) if check.status == doctor.FAIL]
    if failures:
        for check in failures:
            log.error("Pre-flight check failed: %s", check)
        return 2

    # Progress goes through the logger, which already owns the console handler.
    result = pipeline.run(config)
    _print_summary(result, quiet=args.quiet)
    return 0


def _command_check(config: Config, args: argparse.Namespace) -> int:
    checks = doctor.run(config)
    for check in checks:
        print(check)
    verdict = doctor.worst(checks)
    print()
    print(
        {
            doctor.OK: "Ready to run.",
            doctor.WARN: "Runnable, but look at the warnings above.",
            doctor.FAIL: "Not ready: fix the failures above.",
        }[verdict]
    )
    del args
    return 0 if verdict != doctor.FAIL else 2


def _command_inspect(config: Config, args: argparse.Namespace) -> int:
    from .screen_dump import dump

    execute = bool(getattr(args, "execute", False))
    text = dump(config, execute=execute)
    name = "screen_dump_result.txt" if execute else "screen_dump.txt"
    destination = config.log_folder / name
    destination.write_text(text, encoding="utf-8")
    print(text)
    print(f"\nSaved to {destination}")
    return 0


def _command_sync_master(config: Config, args: argparse.Namespace) -> int:
    from . import master_sync

    del args
    if not config.master_dashboard.enabled:
        # Allow an explicit sync-master even if the daily run flag is off.
        config = config.with_overrides(**{"master_dashboard.enabled": True})
    result = master_sync.sync(config)
    print(
        f"Copied {result.rows_copied:,} rows from {result.source.name} "
        f"into {result.master.name}!{config.master_dashboard.dest_sheet}"
    )
    return 0


def _command_iw22_attachments(config: Config, args: argparse.Namespace) -> int:
    from . import iw22_attachments

    if not config.iw22_attachments.enabled:
        config = config.with_overrides(**{"iw22_attachments.enabled": True})
    result = iw22_attachments.run(config, batch_names=args.batches)
    print(
        f"IW22 attachments: {result.saved} saved, {result.skipped} skipped, "
        f"{result.failed} failed"
    )
    for item in result.results:
        paths = item.paths or ([item.path] if item.path else [])
        where = f" -> {', '.join(p.name for p in paths)}" if paths else ""
        detail = f" ({item.detail})" if item.detail else ""
        batch = f"{item.batch} " if item.batch else ""
        print(f"  [{item.status}] {batch}{item.notification}{where}{detail}")
    return 1 if result.failed and result.saved == 0 else 0


def _command_iw22_merge_pdfs(config: Config, args: argparse.Namespace) -> int:
    from . import iw22_attachments, pdf_merge

    if not config.iw22_attachments.enabled:
        config = config.with_overrides(**{"iw22_attachments.enabled": True})
    jobs = iw22_attachments._resolve_jobs(config, args.batches)
    if not jobs:
        print("No IW22 batch folders configured.", file=sys.stderr)
        return 2
    keep = config.iw22_attachments.merge_keep_parts
    exit_code = 0
    for name, _list_path, out_dir in jobs:
        result = pdf_merge.merge_folder(out_dir, keep_parts=keep)
        print(
            f"[{name}] merged {result.merged_count} in {out_dir} "
            f"(skipped {len(result.skipped)}, errors {len(result.errors)})"
        )
        for path in result.merged:
            print(f"  -> {path.name}")
        for err in result.errors:
            print(f"  [error] {err}", file=sys.stderr)
            exit_code = 1
    return exit_code


def _command_iw22_lookup(config: Config, args: argparse.Namespace) -> int:
    from . import iw22_attachments, iw22_lookup

    if not config.iw22_attachments.enabled:
        config = config.with_overrides(**{"iw22_attachments.enabled": True})
    cfg = config.iw22_attachments
    jobs = iw22_attachments._resolve_jobs(config, args.batches)
    if not jobs and cfg.batches and not args.batches:
        base = cfg.output_folder or (config.export.folder / "iw22_attachments")
        jobs = [
            (batch.name, batch.list_path, batch.output_folder or (base / batch.name))
            for batch in cfg.batches
        ]
    if not jobs:
        print("No IW22 batch folders configured.", file=sys.stderr)
        return 2
    destination = cfg.lookup_xlsx_path or (
        (cfg.output_folder or (config.export.folder / "iw22_attachments"))
        / "iw22_notification_lookup.xlsx"
    )
    result = iw22_lookup.build_lookup_xlsx(
        [(name, out_dir) for name, _list, out_dir in jobs],
        destination,
        sheet_name=cfg.lookup_sheet_name,
        fill_scenario=cfg.fill_scenario,
        scenario_max_pages=cfg.scenario_max_pages,
        split_by_fpso=cfg.lookup_split_by_fpso,
        write_combined=cfg.lookup_write_combined,
    )
    names = ", ".join(p.name for p in result.paths) or result.path.name
    print(f"IW22 lookup: {result.row_count} notification(s) -> {names}")
    return 0


def _command_iw22_cleanup(config: Config, args: argparse.Namespace) -> int:
    from . import iw22_cleanup

    limit = int(getattr(args, "limit", 0) or 0)
    if limit < 0:
        raise ConfigError(
            f"--limit must be 0 (unlimited) or a positive integer, got {limit}."
        )

    list_path = args.list_path or iw22_cleanup.DEFAULT_LIST
    out_path = iw22_cleanup.resolve_output_path(config, getattr(args, "out", None))
    rows = iw22_cleanup.run(
        config,
        list_path,
        out_path,
        dry_run=bool(getattr(args, "dry_run", False)),
        limit=limit,
        sheet=str(getattr(args, "sheet", "") or ""),
        check_current=bool(getattr(args, "check_current", False)),
        allow_truncate=bool(getattr(args, "allow_truncate", False)),
        from_token=str(getattr(args, "from_token", iw22_cleanup.DEFAULT_FROM_TOKEN) or ""),
        to_token=str(getattr(args, "to_token", iw22_cleanup.DEFAULT_TO_TOKEN) or ""),
    )
    counts = {
        "updated": sum(1 for row in rows if row.status == "updated"),
        "unchanged": sum(1 for row in rows if row.status == "unchanged"),
        "dry-run": sum(1 for row in rows if row.status == "dry-run"),
        "skipped": sum(1 for row in rows if row.status == "skipped"),
        "failed": sum(1 for row in rows if row.status == "failed"),
    }
    if not getattr(args, "quiet", False):
        print(
            f"IW22 cleanup: {counts['updated']} updated, {counts['unchanged']} unchanged, "
            f"{counts['dry-run']} dry-run, {counts['skipped']} skipped, "
            f"{counts['failed']} failed -> {out_path}"
        )
        for row in rows:
            detail = f" ({row.detail})" if row.detail else ""
            sap_msg = f" [{row.sap_status}]" if row.sap_status else ""
            print(
                f"  [{row.status}] {row.notification}: "
                f"{row.previous_description!r} -> {row.new_description!r}"
                f"{sap_msg} ({row.seconds}s){detail}"
            )
    return 1 if counts["failed"] else 0


def _command_iw22_priority(config: Config, args: argparse.Namespace) -> int:
    from . import iw22_priority

    limit = int(getattr(args, "limit", 0) or 0)
    if limit < 0:
        raise ConfigError(
            f"--limit must be 0 (unlimited) or a positive integer, got {limit}."
        )

    list_path = args.list_path or iw22_priority.DEFAULT_LIST
    out_path = iw22_priority.resolve_output_path(config, getattr(args, "out", None))
    rows = iw22_priority.run(
        config,
        list_path,
        out_path,
        dry_run=bool(getattr(args, "dry_run", False)),
        limit=limit,
        sheet=str(getattr(args, "sheet", "") or ""),
    )
    counts = {
        "updated": sum(1 for row in rows if row.status == "updated"),
        "unchanged": sum(1 for row in rows if row.status == "unchanged"),
        "dry-run": sum(1 for row in rows if row.status == "dry-run"),
        "skipped": sum(1 for row in rows if row.status == "skipped"),
        "failed": sum(1 for row in rows if row.status == "failed"),
    }
    if not getattr(args, "quiet", False):
        print(
            f"IW22 priority: {counts['updated']} updated, {counts['unchanged']} unchanged, "
            f"{counts['dry-run']} dry-run, {counts['skipped']} skipped, "
            f"{counts['failed']} failed -> {out_path}"
        )
        for row in rows:
            detail = f" ({row.detail})" if row.detail else ""
            sap_msg = f" [{row.sap_status}]" if row.sap_status else ""
            print(
                f"  [{row.status}] {row.notification}: "
                f"{row.previous_code!r} -> {row.new_code!r}"
                f"{sap_msg} ({row.seconds}s){detail}"
            )
    return 1 if counts["failed"] else 0


def _command_iw38(config: Config, args: argparse.Namespace) -> int:
    from dataclasses import replace

    from . import iw38

    if not config.iw38.enabled:
        config = replace(config, iw38=replace(config.iw38, enabled=True))
    variants = getattr(args, "iw38_variants", None)
    if variants:
        config = replace(config, iw38=replace(config.iw38, variants=list(variants)))
    result = iw38.run(config)
    print(f"IW38: {result.saved} saved, {result.failed} failed")
    for item in result.results:
        where = f" -> {item.workbook.name}" if item.workbook else ""
        detail = f" ({item.detail})" if item.detail else ""
        print(f"  [{item.status}] {item.variant}{where}{detail}")
    return 1 if result.failed and result.saved == 0 else 0


def _plan_output(config: Config, args: argparse.Namespace, default: Path) -> Path:
    """CSV path for an ip10/ip02/ih06 command. --out still names the file itself."""
    chosen = getattr(args, "out", None)
    if chosen:
        return Path(chosen)
    return config.plan_report_path(default)


def _plan_log(config: Config, args: argparse.Namespace, out_path: Path, default: Path) -> Path:
    """Item log sits beside the csv once that csv leaves the project data folder."""
    if getattr(args, "out", None) or config.plan_reports.folder is not None:
        return out_path.with_name(default.name)
    return default


def _command_ip10(config: Config, args: argparse.Namespace) -> int:
    from . import ip10

    list_path = args.list_path or ip10.DEFAULT_LIST
    out_path = _plan_output(config, args, ip10.DEFAULT_OUT)
    rows = ip10.run(config, list_path, out_path)
    filled = sum(1 for row in rows if row.plan_date)
    print(f"IP10: {filled}/{len(rows)} plan(s) with a next PlanDate -> {out_path}")
    for row in rows:
        detail = f" ({row.detail})" if row.detail else ""
        print(
            f"  {row.plan},{row.completion_date},{row.due_packages},"
            f"{row.plan_date},{row.check},{row.seconds}{detail}"
        )
    return 0


def _command_ip10_middle(config: Config, args: argparse.Namespace) -> int:
    from . import ip10

    list_path = args.list_path or ip10.DEFAULT_LIST
    out_path = _plan_output(config, args, ip10.DEFAULT_MIDDLE_OUT)
    rows = ip10.run(config, list_path, out_path, choose=ip10.middle_plan_call)
    filled = sum(1 for row in rows if row.plan_date)
    print(f"IP10 middle: {filled}/{len(rows)} plan(s) with a PlanDate this year -> {out_path}")
    for row in rows:
        detail = f" ({row.detail})" if row.detail else ""
        print(
            f"  {row.plan},{row.completion_date},{row.due_packages},"
            f"{row.plan_date},{row.check},{row.seconds}{detail}"
        )
    return 0


def _command_ip10_internal(config: Config, args: argparse.Namespace) -> int:
    from . import ip10_internal

    list_path = args.list_path or ip10_internal.DEFAULT_LIST
    out_path = _plan_output(config, args, ip10_internal.DEFAULT_OUT)
    log_path = _plan_log(config, args, out_path, ip10_internal.DEFAULT_LOG)
    rows = ip10_internal.run(config, list_path, out_path, log_path=log_path)
    print(
        f"IP10 internal: {len(rows)} upcoming call(s) -> {out_path}; items -> {log_path}"
    )
    for row in rows:
        detail = f" ({row.detail})" if row.detail else ""
        print(
            f"  {row.plan},{row.completion_date},{row.due_packages},"
            f"{row.plan_date},{row.check},{row.seconds}{detail}"
        )
    return 0


def _command_ip10_called(config: Config, args: argparse.Namespace) -> int:
    from . import ip10_called

    list_path = args.list_path or ip10_called.DEFAULT_LIST
    out_path = _plan_output(config, args, ip10_called.DEFAULT_OUT)
    rows = ip10_called.run(config, list_path, out_path)
    print(f"IP10 called: {len(rows)} row(s) -> {out_path}")
    for row in rows:
        detail = f" ({row.detail})" if row.detail else ""
        print(
            f"  {row.plan},{row.plan_date},{row.packages},{row.order},{row.action},{row.seconds}{detail}"
        )
    return 0


def _command_ip10_wo(config: Config, args: argparse.Namespace) -> int:
    from . import ip10_wo

    list_path = args.list_path or ip10_wo.DEFAULT_LIST
    out_path = _plan_output(config, args, ip10_wo.DEFAULT_OUT)
    rows = ip10_wo.run(config, list_path, out_path)
    print(f"IP10 WO: {len(rows)} row(s) -> {out_path}")
    for row in rows:
        detail = f" ({row.detail})" if row.detail else ""
        print(f"  {row.plan},{row.plan_date},{row.packages},{row.order},{row.seconds}{detail}")
    return 0


def _command_ip02(config: Config, args: argparse.Namespace) -> int:
    from . import ip02

    list_path = args.list_path or ip02.DEFAULT_LIST
    out_path = _plan_output(config, args, ip02.DEFAULT_OUT)
    log_path = _plan_log(config, args, out_path, ip02.DEFAULT_LOG)
    rows = ip02.run(config, list_path, out_path, log_path=log_path)
    print(f"IP02: {len(rows)} row(s) -> {out_path}; items -> {log_path}")
    for row in rows:
        detail = f" ({row.detail})" if row.detail else ""
        print(
            f"  {row.plan},{row.item},{row.completion_date},{row.due_packages},"
            f"{row.plan_date},{row.check},{row.seconds}{detail}"
        )
    return 0


def _command_ih06(config: Config, args: argparse.Namespace) -> int:
    from . import ih06

    list_path = args.list_path or ih06.DEFAULT_LIST
    out_path = _plan_output(config, args, ih06.DEFAULT_OUT)
    rows = ih06.run(config, list_path, out_path)
    found = sum(1 for row in rows if row.has_plan == "Yes")
    print(f"IH06: {found}/{len(rows)} tag(s) with an inspection plan -> {out_path}")
    for row in rows:
        detail = f" ({row.detail})" if row.detail else ""
        print(f"  {row.tag},{row.has_plan},{row.plans},{row.seconds}{detail}")
    return 0


def _command_ih06_report(config: Config, args: argparse.Namespace) -> int:
    import json

    from . import ih06_findings, ih06_report

    list_path = args.list_path or ih06_report.DEFAULT_LIST
    out_path = _plan_output(config, args, ih06_report.DEFAULT_OUT)
    tags = getattr(args, "sp_tags", None)
    rows = ih06_report.run(config, list_path, out_path, tags=tags)
    csv_path = out_path if out_path.suffix.lower() == ".csv" else out_path.with_suffix(".csv")
    cache_root = ih06_findings.cache_root_for(csv_path)
    cache = ih06_findings.read_cache(cache_root)
    summaries = []
    seen = set()
    for row in rows:
        key = row.tag.strip().strip("*").upper()
        if key in seen or key not in cache:
            continue
        seen.add(key)
        summaries.append(ih06_findings.FindingSummary(**cache[key]))
    if not summaries:
        summaries = ih06_report.summarize_report(rows)
    if getattr(args, "json_summary", False):
        payload = summaries[0].as_json() if len(summaries) == 1 else [item.as_json() for item in summaries]
        print(json.dumps(payload, ensure_ascii=False))
        return 0
    orders = sum(1 for row in rows if row.work_order)
    print(f"IH06 report: {orders}/{len(rows)} row(s) with a work order -> {out_path}")
    for row in rows:
        detail = f" ({row.detail})" if row.detail else ""
        print(
            f"  {row.tag},{row.plan},{row.call},{row.work_order},"
            f"{row.notification},{row.seconds}{detail}"
        )
    print(f"Findings: {ih06_report.findings_csv_path(csv_path)}")
    for item in summaries:
        print(f"  {item.tag}: {item.summary}")
    return 0


def _command_iw38_kpi(config: Config, args: argparse.Namespace) -> int:
    from . import iw38_kpi

    variants = getattr(args, "iw38_variants", None) or config.iw38.variants or [
        "CLV-PG2026"
    ]
    exit_code = 0
    for variant in variants:
        try:
            result = iw38_kpi.build_for_variant(config, variant=variant)
        except Exception as exc:
            print(f"[{variant}] KPI failed: {exc}", file=sys.stderr)
            exit_code = 1
            continue
        print(
            f"[{variant}] performance {result.performance_pct:.1%} "
            f"({result.completed}/{result.total_orders} complete), "
            f"backlog {result.backlog}"
        )
        print(f"  fact: {result.fact_csv}")
    if exit_code == 0 or len(variants) > 1:
        try:
            folder = config.iw38.folder or Path.home() / "IW38"
            combined = iw38_kpi.write_combined_fpso_dataset(folder)
            fact = combined.get("fact")
            if fact:
                print(f"Combined FPSO fact: {fact}")
        except Exception as exc:
            print(f"Combined FPSO dataset skipped: {exc}", file=sys.stderr)
    return exit_code


def _command_correct_item_class(config: Config, args: argparse.Namespace) -> int:
    from . import item_class_fix

    folder = config.iw38.folder or Path.home() / "IW38"
    extra_rules = []
    extra_paths = []
    mapping = getattr(args, "item_class_mapping", None)
    if mapping:
        extra_paths.append(Path(mapping))
    orders = getattr(args, "item_class_orders", None) or []
    if orders:
        extra_rules.extend(
            item_class_fix.rules_from_orders(
                orders,
                from_class=args.item_class_from,
                to_class=args.item_class_to,
            )
        )
    rules = item_class_fix.merge_rules(
        item_class_fix.load_rules(folder, extra_paths=extra_paths or None),
        extra_rules,
    )
    if not rules:
        print(
            "No correction rules. Add rows to data/item_class_corrections.csv "
            "(Site,Order,FromClass,ToClass) or pass --orders.",
            file=sys.stderr,
        )
        return 2
    report = item_class_fix.apply_to_dataset(
        folder,
        dry_run=bool(getattr(args, "dry_run", False)),
        extra_rules=rules,
        persist_rules=not bool(getattr(args, "dry_run", False)),
    )
    print(item_class_fix.format_report(report))
    if report.missing_from_lookup or report.order_mismatches:
        return 1
    return 0


def _command_sp_attachments(config: Config, args: argparse.Namespace) -> int:
    from dataclasses import replace

    from . import sp_attachments

    if not config.sharepoint_attachments.enabled:
        config = replace(
            config,
            sharepoint_attachments=replace(
                config.sharepoint_attachments, enabled=True
            ),
        )
    tags = getattr(args, "sp_tags", None)
    result = sp_attachments.run(config, tags=tags)
    print(
        f"SharePoint attachments: {result.saved} saved, "
        f"{result.skipped} skipped, {result.failed} failed"
    )
    for item in result.results:
        where = ""
        if item.files:
            where = " -> " + ", ".join(path.name for path in item.files[:5])
            if len(item.files) > 5:
                where += f" (+{len(item.files) - 5} more)"
        detail = f" ({item.detail})" if item.detail else ""
        print(f"  [{item.status}] {item.tag}{where}{detail}")
    return 1 if result.failed and result.saved == 0 else 0


def _command_archive(config: Config, args: argparse.Namespace) -> int:
    result = archive.run(config, dry_run=args.dry_run)
    print(("Dry run: " if args.dry_run else "") + result.summary)
    return 0


def _command_gui(config: Config, args: argparse.Namespace) -> int:
    from .gui import launch  # imported lazily so the CLI works without tkinter

    del args
    return launch(config)


def _command_store_password(config: Config, args: argparse.Namespace) -> int:
    del args
    first = getpass.getpass(f"SAP password for {config.sap.user}: ")
    second = getpass.getpass("Repeat: ")
    if first != second:
        print("The two entries did not match.", file=sys.stderr)
        return 2
    credentials.store(config, first)
    print(
        f"Stored for {config.sap.user} under '{config.sap.credential_service}' in "
        "Windows Credential Manager."
    )
    return 0


def _command_forget_password(config: Config, args: argparse.Namespace) -> int:
    del args
    removed = credentials.forget(config)
    print("Removed." if removed else "Nothing was stored.")
    return 0


def _command_catalog(config: Config, args: argparse.Namespace) -> int:
    del config, args
    print(catalog.format_catalog(), end="")
    return 0


def _print_summary(result: pipeline.RunResult, quiet: bool) -> None:
    if quiet:
        return
    lines: List[str] = [
        "",
        f"Source        : {result.source}",
        f"Rows          : {result.row_count:,} x {result.column_count} columns",
        f"Workbook      : {result.workbook}",
    ]
    if result.dataset_file:
        lines.append(f"Dataset       : {result.dataset_file}")
    if result.master_synced:
        lines.append(
            f"Master        : {result.master_synced} ({result.master_rows:,} rows)"
        )
    if result.archived or result.deleted:
        lines.append(f"Housekeeping  : {result.archived} archived, {result.deleted} deleted")
    lines.append(f"Duration      : {result.duration_s:.1f}s")
    for warning in result.warnings:
        lines.append(f"Warning       : {warning}")
    print("\n".join(lines))
