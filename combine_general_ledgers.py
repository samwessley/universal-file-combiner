#!/usr/bin/env python3
"""
CLI entrypoint for the General Ledger combiner.

The combining logic lives in `gl_combiner.py` so the CLI, Streamlit UI, and Colab
notebook all behave identically.
"""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import List, Optional

from gl_combiner import CombineOptions, collect_xlsx_files, combine_to_bytes, is_xlsx_file


def main() -> int:
    parser = argparse.ArgumentParser(description="Combine multiple General Ledger .xlsx files into one .xlsx output.")
    parser.add_argument("paths", nargs="*", help="Optional .xlsx file(s) and/or directory(s) to include.")
    parser.add_argument("--input-dir", help="Directory containing .xlsx files to combine.")
    parser.add_argument("--output", required=True, help="Output .xlsx path.")
    parser.add_argument(
        "--mode",
        choices=["raw-stack", "table-union"],
        default="raw-stack",
        help="How to combine files. raw-stack is safest for preserving all rows exactly.",
    )
    parser.add_argument("--sheet", help="Sheet name to read from each workbook (default: ALL sheets left-to-right).")
    parser.add_argument(
        "--keep-formulas",
        action="store_true",
        help="Copy formulas instead of displayed values (not recommended when stacking sheets).",
    )
    parser.add_argument(
        "--include-source-sheets",
        action="store_true",
        help="Also include each input workbook copied into its own sheet in the output.",
    )
    # table-union knobs
    parser.add_argument("--header-scan-rows", type=int, default=50, help="Rows to scan when detecting the header.")
    parser.add_argument(
        "--header-row",
        type=int,
        default=None,
        help="Override header row number (1-based) for table-union mode.",
    )

    args = parser.parse_args()

    output_path = Path(args.output).expanduser().resolve()
    input_files: List[Path] = []
    if args.input_dir:
        input_files.extend(collect_xlsx_files(Path(args.input_dir).expanduser(), recursive=False))
    for p in args.paths:
        pp = Path(p).expanduser()
        if pp.is_dir():
            input_files.extend(collect_xlsx_files(pp, recursive=False))
        elif is_xlsx_file(pp):
            input_files.append(pp)
    # de-dupe
    seen: set[Path] = set()
    deduped: List[Path] = []
    for f in input_files:
        rf = f.resolve()
        if rf not in seen:
            seen.add(rf)
            deduped.append(rf)
    input_files = deduped
    if not input_files:
        raise ValueError("No input .xlsx files found.")

    # Safety: avoid writing into the input directory with same name as inputs, etc.
    if any(output_path == f.resolve() for f in input_files):
        raise ValueError("Output path must be different from all input files.")

    options = CombineOptions(
        mode=args.mode,
        sheet_name=args.sheet,
        keep_formulas=bool(args.keep_formulas),
        include_source_sheets=bool(args.include_source_sheets),
        header_scan_rows=int(args.header_scan_rows),
        header_row=args.header_row,
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_bytes(combine_to_bytes(input_files, options=options))

    print(f"Wrote: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())


