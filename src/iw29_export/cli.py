"""Command line entry point. This is what Task Scheduler runs."""

from __future__ import annotations

import argparse
import getpass
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

from . import __version__, archive, credentials, doctor, logging_setup, pipeline
from .config import Config
from .errors import ConfigError, EmptyResultError, Iw29Error
from .logging_setup import get_logger

log = get_logger("cli")


COMMANDS = (
    "run",
    "check",
    "inspect",
    "sync-master",
    "iw22-attachments",
    "iw22-merge-pdfs",
    "iw22-lookup",
    "iw22-cleanup",
    "iw22-priority",
    "iw38",
    "iw38-kpi",
    "correct-item-class",
    "sp-attachments",
    "archive",
    "gui",
    "store-password",
    "forget-password",
)

_EPILOG = """\
commands:
  run                 export the report (default when no command is given)
  check               verify SAP, folders and credentials without running anything
  inspect             open the transaction and dump the real screen element ids
  sync-master         copy the latest harvest A2:N into the master Open_NINC sheet
  iw22-attachments    open each notification in IW22 and harvest its GOS attachment
  iw22-merge-pdfs     merge notif(1).pdf + (2).pdf + … into notif.pdf per batch folder
  iw22-lookup         rebuild per-FPSO Excel lists with Scenario summaries
  iw22-cleanup        batch-update IW22 notification descriptions (VIQMEL-QMTXT)
  iw22-priority       batch-set IW22 coding priority codes (VIQMEL-QMCOD, e.g. 0001)
  iw38                harvest IW39 order lists for the configured PG2026 variants
  iw38-kpi            rebuild Performance/Backlog KPI workbook from the latest harvest
  correct-item-class  remap Campaign WOs that were stored as Pressure Vessel (VII)
  sp-attachments      search SharePoint for Fame+ tags and harvest/merge documents
  archive             only file away old reports
  gui                 open the desktop app
  store-password      save the SAP password in Windows Credential Manager
  forget-password     remove the stored SAP password

examples:
  iw29-export --mock                     try the whole flow with generated data
  iw29-export check                      pre-flight the setup
  iw29-export run --days 7               last 7 days into the synced folder
  iw29-export sync-master                refresh Open_NINC from the latest harvest
  iw29-export iw22-attachments           harvest attachments for the configured list
  iw29-export iw22-merge-pdfs --batch GIR
  iw29-export iw22-lookup                rebuild GIR/DAL/PAZ/CLV lookup + Scenario
  iw29-export iw22-cleanup --dry-run     preview IW22 description updates without saving
  iw29-export iw22-cleanup --list corrections.csv
  iw29-export iw22-priority --dry-run    preview VIQMEL-QMCOD updates from the priority list
  iw29-export iw22-priority --list data/iw22_priority_codes.csv
  iw29-export iw38                       download configured IW38/IW39 variants
  iw29-export iw38 --variants CLV-PG2026 CLV-only harvest + KPI dataset refresh
  iw29-export iw38                       harvest GIR+DAL+PAZ+CLV + FPSO_wo_fact.csv
  iw29-export iw38-kpi                   rebuild CLV Performance/Backlog smoke KPIs
  iw29-export iw38-kpi --variants GIR-PG2026 DAL-PG2026 PAZ-PG2026 CLV-PG2026
  iw29-export correct-item-class --dry-run
  iw29-export correct-item-class --orders 73232811 73234290
  iw29-export sp-attachments --tags EC511B EC830 DA973
  iw29-export archive --dry-run          show what housekeeping would do
"""


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="iw29-export",
        description="Export a SAP IW29 notification list into a SharePoint-synced folder.",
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
        help="iw22-cleanup / iw22-priority: input file (.txt/.csv/.tsv/.xlsx)",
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
        help="sp-attachments only: harvest these Fame+/equipment tags",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    command = args.command or "run"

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
        "correct-item-class": _command_correct_item_class,
        "sp-attachments": _command_sp_attachments,
        "archive": _command_archive,
        "gui": _command_gui,
        "store-password": _command_store_password,
        "forget-password": _command_forget_password,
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
