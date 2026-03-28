from __future__ import annotations

import argparse
from pathlib import Path

from .config import DEFAULT_TOTAL_TEXT, build_default_config, dump_json, load_json
from .excel import inspect_template, render_form
from .safety import scan_repository


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="acceptance-invoice-form")
    subparsers = parser.add_subparsers(dest="command", required=True)

    render_parser = subparsers.add_parser("render", help="Render a workbook from template, config, and data.")
    render_parser.add_argument("--template", required=True, type=Path, help="Input Excel template path.")
    render_parser.add_argument("--config", required=True, type=Path, help="Template mapping JSON path.")
    render_parser.add_argument("--data", required=True, type=Path, help="Structured data JSON path.")
    render_parser.add_argument("--output", required=True, type=Path, help="Rendered workbook path.")

    inspect_parser = subparsers.add_parser("inspect", help="Inspect workbook sheet names and populated cells.")
    inspect_parser.add_argument("--template", required=True, type=Path, help="Workbook path.")
    inspect_parser.add_argument("--sheet-name", help="Optional sheet name to inspect.")
    inspect_parser.add_argument("--max-rows", type=int, default=25, help="Maximum rows to print per sheet.")
    inspect_parser.add_argument("--max-cols", type=int, default=12, help="Maximum columns to print per sheet.")

    init_parser = subparsers.add_parser("init-config", help="Generate a starter template config JSON.")
    init_parser.add_argument("--output", required=True, type=Path, help="Output JSON path.")
    init_parser.add_argument("--sheet-name", default="Sheet1", help="Worksheet name.")
    init_parser.add_argument("--total-text", default=DEFAULT_TOTAL_TEXT, help="Total label text to locate.")

    scan_parser = subparsers.add_parser("scan", help="Scan repository content for sensitive information.")
    scan_parser.add_argument("--root", default=Path("."), type=Path, help="Root directory to scan.")
    scan_parser.add_argument(
        "--keyword",
        action="append",
        default=[],
        help="Additional sensitive keyword. Can be passed multiple times.",
    )

    return parser


def command_render(args: argparse.Namespace) -> int:
    config = load_json(args.config)
    payload = load_json(args.data)
    output = render_form(args.template, config, payload, args.output)
    print(output)
    return 0


def command_inspect(args: argparse.Namespace) -> int:
    report = inspect_template(args.template, args.sheet_name, args.max_rows, args.max_cols)
    print(report)
    return 0


def command_init_config(args: argparse.Namespace) -> int:
    config = build_default_config(args.sheet_name, args.total_text)
    dump_json(args.output, config)
    print(args.output.resolve())
    return 0


def command_scan(args: argparse.Namespace) -> int:
    findings = scan_repository(args.root, args.keyword)
    if findings:
        print("Sensitive content detected:")
        for finding in findings:
            print(f"- {finding}")
        return 1
    print("No sensitive content detected in the scanned scope.")
    return 0


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()

    if args.command == "render":
        return command_render(args)
    if args.command == "inspect":
        return command_inspect(args)
    if args.command == "init-config":
        return command_init_config(args)
    if args.command == "scan":
        return command_scan(args)

    parser.error(f"Unsupported command: {args.command}")
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
