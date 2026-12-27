"""Unified CLI entrypoint: MCP stdio server, 10-second demo, and direct deck compiler."""

from __future__ import annotations

import argparse
import sys
from contextlib import ExitStack
from importlib import resources
from pathlib import Path
from typing import Literal

from officepilot.audit import run_visual_qa, write_audit_html, write_audit_json
from officepilot.compiler import CompileOptions, compile_deck
from officepilot.contracts.mapping import load_mapping_file
from officepilot.exceptions import CompilationBlockedError, OfficePilotError
from officepilot.ingest import load_workbook_ingested, lock_manifest, propose_kpi_mapping
from officepilot.ingest.recalc import RecalcEngine
from officepilot.mcp_server.server import create_server
from officepilot.validate import validate_workbook

_REPO_ROOT = Path(__file__).resolve().parent.parent.parent
_SAMPLES_DIR = _REPO_ROOT / "samples"
_CLEAN_SAMPLE_NAME = "acme_q3_2026_clean.xlsx"
_BROKEN_SAMPLE_NAME = "acme_q3_2026_broken.xlsx"
_CLI_ENGINES: tuple[Literal["xlcalculator", "libreoffice", "excel_com", "none"], ...] = (
    "xlcalculator",
    "libreoffice",
    "excel_com",
    "none",
)


def _run_pipeline(
    *,
    workbook_path: Path,
    output_dir: Path,
    deck_filename: str,
    recalc_engine: RecalcEngine,
    allow_blocked: bool,
    report_title: str | None = None,
    mapping_path: Path | None = None,
    override_reason: str | None = None,
) -> tuple[bool, int, int, Path, Path, Path, int, str]:
    out_dir = output_dir.expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    pptx_target = out_dir / deck_filename
    stem = pptx_target.stem

    with load_workbook_ingested(workbook_path, recalc_engine=recalc_engine) as wb:
        if mapping_path is not None:
            loaded = load_mapping_file(mapping_path)
            locked = (
                loaded
                if loaded.locked
                else lock_manifest(loaded, wb.metadata.sha256)
            )
        else:
            locked = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        report = validate_workbook(wb, locked)
        result = compile_deck(
            wb,
            locked,
            report,
            pptx_target,
            options=CompileOptions(
                report_title=report_title,
                allow_blocked=allow_blocked,
                override_reason=override_reason,
                allowed_output_root=out_dir,
            ),
        )

    json_path = write_audit_json(
        result.audit_manifest,
        out_dir / f"{stem}_audit.json",
        allowed_output_root=out_dir,
    )
    html_path = write_audit_html(
        result.audit_manifest,
        out_dir / f"{stem}_audit.html",
        layout_issues=result.layout_issues,
        allowed_output_root=out_dir,
    )
    qa = run_visual_qa(result.output_path, result.layout_issues, render_previews=False)
    qa_summary = f"{qa.blocker_count} blockers, {qa.warning_count} warnings"
    return (
        report.passed,
        report.blocker_count,
        report.warning_count,
        result.output_path,
        json_path,
        html_path,
        len(result.audit_manifest.entries),
        qa_summary,
    )


def _resolve_sample_path(filename: str, stack: ExitStack) -> Path | None:
    """Resolve a demo workbook from packaged resources first, then repo-root ``samples/``."""
    try:
        traversable = resources.files("officepilot.samples").joinpath(filename)
        if traversable.is_file():
            return stack.enter_context(resources.as_file(traversable))
    except (ModuleNotFoundError, FileNotFoundError):
        pass
    fallback = _SAMPLES_DIR / filename
    return fallback if fallback.is_file() else None


def _cmd_demo(output_dir: Path, recalc_engine: RecalcEngine) -> int:
    with ExitStack() as stack:
        clean_xlsx = _resolve_sample_path(_CLEAN_SAMPLE_NAME, stack)
        broken_xlsx = _resolve_sample_path(_BROKEN_SAMPLE_NAME, stack)
        if clean_xlsx is None or broken_xlsx is None:
            print(
                f"Sample workbooks not found in officepilot.samples or {_SAMPLES_DIR}. "
                "Run 'python samples/generate_samples.py' to regenerate them.",
                file=sys.stderr,
            )
            return 1
        return _run_demo_with_samples(
            clean_xlsx=clean_xlsx,
            broken_xlsx=broken_xlsx,
            output_dir=output_dir,
            recalc_engine=recalc_engine,
        )


def _run_demo_with_samples(
    *,
    clean_xlsx: Path,
    broken_xlsx: Path,
    output_dir: Path,
    recalc_engine: RecalcEngine,
) -> int:

    print("OfficePilot v0.1.0 Demo")
    print("=" * 72)

    # Run A: Clean reconciled workbook
    clean_dir = output_dir / "clean"
    passed, blockers, warnings, pptx_p, json_p, html_p, entries, qa = _run_pipeline(
        workbook_path=clean_xlsx,
        output_dir=clean_dir,
        deck_filename="acme_q3_2026_board_deck.pptx",
        recalc_engine=recalc_engine,
        allow_blocked=False,
        report_title="Acme Q3 2026 Financial Review",
    )
    print(f"[Run A] clean.xlsx   | passed={passed} | blockers={blockers} | warnings={warnings}")
    print(f"        PPTX         | {pptx_p}")
    print(f"        Audit JSON   | {json_p}")
    print(f"        Audit HTML   | {html_p}")
    print(f"        Lineage/QA   | {entries} entries | layout: {qa}")

    # Run B: Broken workbook — prove strict refusal, then emit watermarked draft
    broken_refused = False
    broken_blocker_count = 0
    with load_workbook_ingested(broken_xlsx, recalc_engine=recalc_engine) as wb:
        locked = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        broken_report = validate_workbook(wb, locked)
        broken_blocker_count = broken_report.blocker_count
        try:
            compile_deck(
                wb,
                locked,
                broken_report,
                output_dir / "broken_blocked_should_not_exist.pptx",
            )
        except CompilationBlockedError:
            broken_refused = True

    if not broken_refused:
        print("ERROR: broken workbook was unexpectedly allowed without override.", file=sys.stderr)
        return 1

    print(
        f"[Run B] broken.xlsx  | refused={broken_refused} | "
        f"blockers={broken_blocker_count} | warnings={broken_report.warning_count}"
    )

    override_dir = output_dir / "broken_override"
    _, ov_blockers, ov_warnings, ov_pptx, ov_json, ov_html, ov_entries, ov_qa = _run_pipeline(
        workbook_path=broken_xlsx,
        output_dir=override_dir,
        deck_filename="acme_q3_2026_draft_override.pptx",
        recalc_engine=recalc_engine,
        allow_blocked=True,
        report_title="Acme Q3 2026 Draft (Blocked Override)",
    )
    print(
        f"        Override     | watermarked draft | blockers={ov_blockers} | "
        f"warnings={ov_warnings}"
    )
    print(f"        PPTX         | {ov_pptx}")
    print(f"        Audit JSON   | {ov_json}")
    print(f"        Audit HTML   | {ov_html}")
    print(f"        Lineage/QA   | {ov_entries} entries | layout: {ov_qa}")
    print("=" * 72)
    return 0


def _cmd_compile(
    workbook_path: Path,
    output_dir: Path,
    deck_filename: str,
    allow_blocked: bool,
    recalc_engine: RecalcEngine,
    report_title: str | None,
    mapping_path: Path | None = None,
    override_reason: str | None = None,
) -> int:
    try:
        passed, blockers, warnings, pptx_p, json_p, html_p, entries, qa = _run_pipeline(
            workbook_path=workbook_path,
            output_dir=output_dir,
            deck_filename=deck_filename,
            recalc_engine=recalc_engine,
            allow_blocked=allow_blocked,
            report_title=report_title,
            mapping_path=mapping_path,
            override_reason=override_reason,
        )
    except OfficePilotError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    print(f"Compiled: {pptx_p}")
    print(f"Audit JSON: {json_p}")
    print(f"Audit HTML: {html_p}")
    print(
        f"Validation: passed={passed} blockers={blockers} warnings={warnings} | "
        f"Lineage: {entries} entries | Layout QA: {qa}"
    )
    return 0


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="officepilot",
        description=(
            "OfficePilot compiles Excel financial models (.xlsx) into editable PowerPoint decks "
            "(.pptx) with cell-level provenance and accounting validation."
        ),
    )
    sub = parser.add_subparsers(dest="command")

    serve_p = sub.add_parser("serve", help="Run the FastMCP server over stdio (default).")
    serve_p.add_argument(
        "--allowed-root",
        type=Path,
        default=None,
        help="Optional root directory sandboxing all workbook reads and artifact writes.",
    )

    demo_p = sub.add_parser("demo", help="Run the 10-second clean vs. broken showcase.")
    demo_p.add_argument(
        "--output-dir",
        type=Path,
        default=Path("./officepilot_demo"),
        help="Destination directory for demo PPTX and audit reports.",
    )
    demo_p.add_argument(
        "--recalc-engine",
        choices=_CLI_ENGINES,
        default="xlcalculator",
        help="Formula recalculation backend.",
    )

    comp_p = sub.add_parser("compile", help="Compile a single .xlsx workbook directly.")
    comp_p.add_argument("workbook", type=Path, help="Path to input .xlsx workbook.")
    comp_p.add_argument(
        "--output-dir",
        type=Path,
        required=True,
        help="Output directory for .pptx, _audit.json, and _audit.html.",
    )
    comp_p.add_argument(
        "--deck-filename",
        default="board_deck.pptx",
        help="Output .pptx filename (default: board_deck.pptx).",
    )
    comp_p.add_argument(
        "--title",
        default=None,
        help="Cover slide report title (defaults to period from workbook mapping).",
    )
    comp_p.add_argument(
        "--mapping",
        type=Path,
        default=None,
        help="Optional user-edited JSON mapping manifest file.",
    )
    comp_p.add_argument(
        "--override-reason",
        default=None,
        help="Optional audit trail reason recorded when --allow-blocked is set.",
    )
    comp_p.add_argument(
        "--allow-blocked",
        action="store_true",
        help="Emit a crimson-watermarked draft even when validation blockers exist.",
    )
    comp_p.add_argument(
        "--recalc-engine",
        choices=_CLI_ENGINES,
        default="xlcalculator",
        help="Formula recalculation backend.",
    )
    return parser


def main(argv: list[str] | None = None) -> None:
    """CLI entrypoint; bare ``officepilot`` launches the stdio MCP server silently."""
    raw_args = list(sys.argv[1:] if argv is None else argv)
    # Keep backwards compatibility with Phase 3 bare invocation & `officepilot --allowed-root`.
    if not raw_args or raw_args[0] == "--allowed-root":
        raw_args = ["serve", *raw_args]

    parser = _build_parser()
    args = parser.parse_args(raw_args)

    if args.command == "serve":
        server = create_server(allowed_root=args.allowed_root)
        server.run(transport="stdio")
        return

    if args.command == "demo":
        raise SystemExit(_cmd_demo(args.output_dir, args.recalc_engine))

    if args.command == "compile":
        raise SystemExit(
            _cmd_compile(
                workbook_path=args.workbook,
                output_dir=args.output_dir,
                deck_filename=args.deck_filename,
                allow_blocked=args.allow_blocked,
                recalc_engine=args.recalc_engine,
                report_title=args.title,
                mapping_path=args.mapping,
                override_reason=args.override_reason,
            )
        )

    parser.print_help()
    raise SystemExit(2)
