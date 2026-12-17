"""Command line interface: docx-sanitize FILE_OR_DIR [...]"""

from __future__ import annotations

import argparse
import json
import sys
from dataclasses import fields
from pathlib import Path

from .core import Options, sanitize_file


def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        prog="docx-sanitize",
        description="Clean Word .docx files so they place cleanly in InDesign.",
    )
    ap.add_argument("inputs", nargs="+", type=Path, help=".docx files or folders (folders are scanned recursively)")
    ap.add_argument("-o", "--output", type=Path, help="output file (single input) or folder")
    ap.add_argument("--suffix", default="_clean", help="suffix added to output names (default: _clean)")
    ap.add_argument("--report", action="store_true", help="print a JSON report of what was changed")
    ap.add_argument("-q", "--quiet", action="store_true")
    opts = ap.add_argument_group("cleanup options (defaults shown in brackets)")
    defaults = Options()
    for f in fields(Options):
        flag = "--" + f.name.replace("_", "-")
        meta = f.metadata
        default = getattr(defaults, f.name)
        if meta.get("choices"):
            opts.add_argument(flag, choices=list(meta["choices"]), default=default,
                              help=f"{meta['label']} [{default}]")
        else:
            opts.add_argument(flag, action=argparse.BooleanOptionalAction, default=default,
                              help=f"{meta['label']} [{'on' if default else 'off'}]")
    return ap


def collect(inputs: list[Path]) -> list[Path]:
    files = []
    for path in inputs:
        if path.is_dir():
            files += sorted(p for p in path.rglob("*.docx") if not p.name.startswith("~$"))
        else:
            files.append(path)
    return files


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    options = Options(**{f.name: getattr(args, f.name) for f in fields(Options)})
    files = collect(args.inputs)
    if not files:
        print("No .docx files found", file=sys.stderr)
        return 1
    single_target = args.output is not None and len(files) == 1 and args.output.suffix.lower() == ".docx"
    reports, failed = {}, 0
    for src in files:
        if single_target:
            dst = args.output
        else:
            folder = args.output or src.parent
            folder.mkdir(parents=True, exist_ok=True)
            dst = folder / f"{src.stem}{args.suffix}.docx"
        try:
            report = sanitize_file(src, dst, options)
        except Exception as exc:  # keep processing the rest of the batch
            failed += 1
            print(f"FAILED {src}: {exc}", file=sys.stderr)
            continue
        reports[str(src)] = report.as_dict()
        if not args.quiet:
            print(f"{src} -> {dst}")
    if args.report:
        print(json.dumps(reports, indent=2, ensure_ascii=False))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
