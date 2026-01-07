"""
Reusable General Ledger combiner library.

This module contains the *single source of truth* for combining logic so that:
- CLI (`combine_general_ledgers.py`)
- Streamlit UI (`app_streamlit.py`)
- Google Colab notebook

can all behave identically.
"""

from __future__ import annotations

import datetime as _dt
import io
import re
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet


ALLOWED_EXCEL_SUFFIXES = {".xlsx", ".xlsm"}
EXCEL_TEMP_PREFIX = "~$"
EXCEL_MAX_ROWS = 1_048_576


@dataclass(frozen=True)
class CombineOptions:
    mode: str = "raw-stack"  # "raw-stack" | "table-union"
    sheet_name: Optional[str] = None
    keep_formulas: bool = False
    include_source_sheets: bool = False
    header_scan_rows: int = 50
    header_row: Optional[int] = None  # 1-based override for table-union


def is_xlsx_file(p: Path) -> bool:
    """
    Backwards-compatible name: accepts .xlsx and .xlsm (zip-based Excel formats).
    """
    return (
        p.is_file()
        and p.suffix.lower() in ALLOWED_EXCEL_SUFFIXES
        and not p.name.startswith(EXCEL_TEMP_PREFIX)
        and not p.name.startswith("._")  # macOS AppleDouble resource fork
        and "__MACOSX" not in p.parts
        and zipfile.is_zipfile(p)
    )


def collect_xlsx_files(directory: Path, *, recursive: bool = True) -> List[Path]:
    directory = Path(directory)
    if not directory.exists():
        raise FileNotFoundError(f"Input dir not found: {directory}")
    if directory.is_file():
        return [directory] if is_xlsx_file(directory) else []
    candidates = ([p for p in directory.rglob("*") if p.is_file()] if recursive else [p for p in directory.iterdir() if p.is_file()])
    # Filter out macOS metadata files that can end with .xlsx (e.g. __MACOSX/._File.xlsx)
    candidates = [
        p
        for p in candidates
        if not p.name.startswith(EXCEL_TEMP_PREFIX)
        and not p.name.startswith("._")
        and "__MACOSX" not in p.parts
    ]
    invalid = [
        p
        for p in candidates
        if p.suffix.lower() in ALLOWED_EXCEL_SUFFIXES and not zipfile.is_zipfile(p)
    ]
    if invalid:
        show = "\n".join(f"- {p.name}" for p in sorted(invalid, key=lambda x: x.name.lower())[:50])
        raise ValueError(
            "Some files end with .xlsx/.xlsm but are not valid Excel workbooks (often misnamed .xls/.csv or corrupted).\n"
            f"{show}"
        )
    files = [p for p in candidates if is_xlsx_file(p)]
    return sorted(files, key=lambda p: p.name.lower())


def safe_extract_zip(zip_bytes: bytes, dest_dir: Path) -> None:
    """
    Extract zip into dest_dir while preventing path traversal.
    """
    dest_dir = Path(dest_dir)
    dest_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        for member in zf.infolist():
            name = member.filename
            # Skip macOS metadata entries that often appear in zips created on macOS.
            if name.startswith("__MACOSX/") or Path(name).name.startswith("._"):
                continue
            # Skip directories
            if name.endswith("/"):
                continue
            target = (dest_dir / name).resolve()
            if not str(target).startswith(str(dest_dir.resolve())):
                raise ValueError(f"Unsafe zip entry path: {name}")
            target.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(member) as src, open(target, "wb") as dst:
                dst.write(src.read())


def _load_workbook(path: Path, *, data_only: bool) -> openpyxl.Workbook:
    try:
        return openpyxl.load_workbook(path, data_only=data_only, read_only=False)
    except zipfile.BadZipFile as e:
        raise ValueError(
            f"{path.name}: not a valid Excel workbook (file is not a zip container). "
            "Re-export as .xlsx or .xlsm and try again."
        ) from e


def _iter_source_sheets(wb: openpyxl.Workbook, *, sheet_name: Optional[str]) -> List[Worksheet]:
    """
    - If sheet_name is provided: return that sheet
    - Else: return all sheets left-to-right in workbook order
    """
    if sheet_name:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"sheet '{sheet_name}' not found. Available: {wb.sheetnames}")
        return [wb[sheet_name]]
    return [wb[name] for name in wb.sheetnames]


def load_sheet(path: Path, *, sheet_name: Optional[str], data_only: bool) -> Tuple[openpyxl.Workbook, Worksheet]:
    """
    Backwards-compatible helper: return a single worksheet
    (specified sheet_name, otherwise the first sheet).
    """
    wb = _load_workbook(path, data_only=data_only)
    if sheet_name:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"{path.name}: sheet '{sheet_name}' not found. Available: {wb.sheetnames}")
        return wb, wb[sheet_name]
    return wb, wb[wb.sheetnames[0]]


def _cell_has_value(v: object) -> bool:
    return v is not None and v != ""


def _last_nonempty_row(ws: Worksheet, max_cols: int) -> int:
    for r in range(ws.max_row or 1, 0, -1):
        if any(_cell_has_value(ws.cell(r, c).value) for c in range(1, max_cols + 1)):
            return r
    return 1


def _last_nonempty_col(ws: Worksheet, max_rows: int) -> int:
    for c in range(ws.max_column or 1, 0, -1):
        if any(_cell_has_value(ws.cell(r, c).value) for r in range(1, max_rows + 1)):
            return c
    return 1


def _copy_range_values(
    *,
    src_ws: Worksheet,
    dst_ws: Worksheet,
    src_min_row: int,
    src_max_row: int,
    src_min_col: int,
    src_max_col: int,
    dst_start_row: int,
    dst_start_col: int,
) -> None:
    for r in range(src_min_row, src_max_row + 1):
        for c in range(src_min_col, src_max_col + 1):
            dst_ws.cell(
                row=dst_start_row + (r - src_min_row),
                column=dst_start_col + (c - src_min_col),
                value=src_ws.cell(r, c).value,
            )


def _sanitize_sheet_name(name: str, taken: set[str]) -> str:
    base = re.sub(r"[:\\/?*\[\]]", " ", name).strip()
    if not base:
        base = "Sheet"
    base = base[:31]
    candidate = base
    i = 2
    while candidate in taken or candidate.lower() in (t.lower() for t in taken):
        suffix = f"_{i}"
        candidate = (base[: 31 - len(suffix)] + suffix) if len(base) + len(suffix) > 31 else (base + suffix)
        i += 1
    taken.add(candidate)
    return candidate


_MONTH_ABBR_TO_NUM: Dict[str, int] = {
    "jan": 1,
    "feb": 2,
    "mar": 3,
    "apr": 4,
    "may": 5,
    "jun": 6,
    "jul": 7,
    "aug": 8,
    "sep": 9,
    "sept": 9,
    "oct": 10,
    "nov": 11,
    "dec": 12,
}


def _period_from_filename(p: Path) -> Optional[_dt.date]:
    stem = p.stem
    m = re.search(
        r"(?i)(?:^|[^a-z])"
        r"(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)"
        r"(?:[^0-9a-z]*)"
        r"(\d{2}|\d{4})"
        r"(?:$|[^0-9])",
        stem,
    )
    if not m:
        return None
    mon = _MONTH_ABBR_TO_NUM[m.group(1).lower()]
    y = int(m.group(2))
    if y < 100:
        y += 2000
    return _dt.date(y, mon, 1)


def _coerce_to_date(v: object) -> Optional[_dt.date]:
    if v is None or v == "":
        return None
    if isinstance(v, _dt.datetime):
        return v.date()
    if isinstance(v, _dt.date):
        return v
    if isinstance(v, str):
        s = v.strip()
        try:
            return _dt.datetime.fromisoformat(s.replace("Z", "")).date()
        except Exception:
            pass
        m = re.match(r"^\s*(\d{1,2})/(\d{1,2})/(\d{4})\s*$", s)
        if m:
            mm, dd, yyyy = int(m.group(1)), int(m.group(2)), int(m.group(3))
            try:
                return _dt.date(yyyy, mm, dd)
            except Exception:
                return None
    return None


@dataclass(frozen=True)
class HeaderDetection:
    header_row: int
    header_min_col: int
    header_max_col: int


def _detect_header_row(ws: Worksheet, *, scan_rows: int = 50) -> HeaderDetection:
    scan_rows = max(1, scan_rows)
    max_r = min(ws.max_row or 1, scan_rows)
    max_c = ws.max_column or 1

    best_row = 1
    best_score = -1.0
    best_nonempty = 0

    for r in range(1, max_r + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, max_c + 1)]
        nonempty = [v for v in row_vals if _cell_has_value(v)]
        if len(nonempty) < 4:
            continue
        str_count = sum(isinstance(v, str) for v in nonempty)
        uniq = len({str(v).strip().lower() for v in nonempty})
        score = len(nonempty) + 0.5 * str_count + 0.2 * uniq
        if score > best_score or (score == best_score and len(nonempty) > best_nonempty):
            best_row = r
            best_score = score
            best_nonempty = len(nonempty)

    nonempty_cols = [c for c in range(1, max_c + 1) if _cell_has_value(ws.cell(best_row, c).value)]
    if not nonempty_cols:
        return HeaderDetection(header_row=best_row, header_min_col=1, header_max_col=max_c)
    return HeaderDetection(header_row=best_row, header_min_col=min(nonempty_cols), header_max_col=max(nonempty_cols))


def _normalize_header(v: object) -> str:
    if v is None:
        return ""
    s = str(v).strip().lower()
    s = re.sub(r"\s+", " ", s)
    s = s.replace("\u00a0", " ")
    return s


def _find_date_col_index(ws: Worksheet, det: HeaderDetection, *, last_c: int) -> Optional[int]:
    for c in range(1, last_c + 1):
        norm = _normalize_header(ws.cell(det.header_row, c).value)
        if norm == "date" or norm.endswith(" date") or norm.startswith("date "):
            return c
    for c in range(1, last_c + 1):
        norm = _normalize_header(ws.cell(det.header_row, c).value)
        if "date" in norm.split(" "):
            return c
    return None


def _earliest_date_in_sheet(
    ws: Worksheet,
    *,
    header_scan_rows: int = 50,
    header_row_override: Optional[int] = None,
) -> Optional[_dt.date]:
    max_c = ws.max_column or 1
    last_r = _last_nonempty_row(ws, max_c)
    last_c = _last_nonempty_col(ws, last_r)

    det = (
        HeaderDetection(header_row=header_row_override, header_min_col=1, header_max_col=last_c)
        if header_row_override
        else _detect_header_row(ws, scan_rows=header_scan_rows)
    )
    date_col = _find_date_col_index(ws, det, last_c=last_c)
    if not date_col:
        return None

    best: Optional[_dt.date] = None
    empty_streak = 0
    for r in range(det.header_row + 1, last_r + 1):
        d = _coerce_to_date(ws.cell(r, date_col).value)
        if d is None:
            empty_streak += 1
            if best is not None and empty_streak >= 200:
                break
            continue
        empty_streak = 0
        best = d if best is None else min(best, d)
    return best


def sort_input_files_by_date(
    files: List[Path],
    *,
    sheet_name: Optional[str],
    data_only: bool,
    header_scan_rows: int,
    header_row_override: Optional[int],
) -> List[Path]:
    dated: List[Tuple[Optional[_dt.date], str, Path]] = []
    for f in files:
        d = _period_from_filename(f)
        if d is None:
            try:
                wb = _load_workbook(f, data_only=data_only)
                best: Optional[_dt.date] = None
                for ws in _iter_source_sheets(wb, sheet_name=sheet_name):
                    dd = _earliest_date_in_sheet(
                        ws,
                        header_scan_rows=header_scan_rows,
                        header_row_override=header_row_override,
                    )
                    if dd is not None:
                        best = dd if best is None else min(best, dd)
                d = best
                wb.close()
            except Exception:
                d = None
        dated.append((d, f.name.lower(), f))

    far_future = _dt.date(9999, 12, 31)
    dated.sort(key=lambda t: (t[0] or far_future, t[1]))
    return [f for _, _, f in dated]


def _combine_raw_stack_workbook(
    input_files: List[Path],
    *,
    options: CombineOptions,
    data_only: bool,
) -> Workbook:
    out_wb = Workbook()
    taken: set[str] = set()

    sheet_idx = 1
    combined = out_wb.active
    combined.title = "Combined_Raw_1"
    taken.add(combined.title)
    out_row = 1

    def new_output_sheet() -> None:
        nonlocal combined, out_row, sheet_idx
        sheet_idx += 1
        combined = out_wb.create_sheet(title=_sanitize_sheet_name(f"Combined_Raw_{sheet_idx}", taken))
        out_row = 1

    for f in input_files:
        wb = _load_workbook(f, data_only=data_only)
        for ws in _iter_source_sheets(wb, sheet_name=options.sheet_name):
            max_c = ws.max_column or 1
            last_r = _last_nonempty_row(ws, max_c)
            last_c = _last_nonempty_col(ws, last_r)

            remaining = last_r
            src_row = 1
            while remaining > 0:
                space = EXCEL_MAX_ROWS - out_row + 1
                if space <= 0:
                    new_output_sheet()
                    space = EXCEL_MAX_ROWS - out_row + 1
                chunk = min(space, remaining)
                _copy_range_values(
                    src_ws=ws,
                    dst_ws=combined,
                    src_min_row=src_row,
                    src_max_row=src_row + chunk - 1,
                    src_min_col=1,
                    src_max_col=last_c,
                    dst_start_row=out_row,
                    dst_start_col=1,
                )
                out_row += chunk
                src_row += chunk
                remaining -= chunk
                if remaining > 0 and out_row > EXCEL_MAX_ROWS:
                    new_output_sheet()

            if options.include_source_sheets:
                name = _sanitize_sheet_name(f"{f.stem} - {ws.title}", taken)
                dst = out_wb.create_sheet(title=name)
                _copy_range_values(
                    src_ws=ws,
                    dst_ws=dst,
                    src_min_row=1,
                    src_max_row=last_r,
                    src_min_col=1,
                    src_max_col=last_c,
                    dst_start_row=1,
                    dst_start_col=1,
                )
        wb.close()

    if sheet_idx == 1:
        combined.title = "Combined_Raw"
    return out_wb


def _combine_table_union_workbook(
    input_files: List[Path],
    *,
    options: CombineOptions,
    data_only: bool,
) -> Workbook:
    master_keys: List[str] = []
    key_to_display: Dict[str, object] = {}

    file_rows: List[Tuple[Path, List[Dict[str, object]]]] = []

    for f in input_files:
        wb = _load_workbook(f, data_only=data_only)
        for ws in _iter_source_sheets(wb, sheet_name=options.sheet_name):
            max_c = ws.max_column or 1
            last_r = _last_nonempty_row(ws, max_c)
            last_c = _last_nonempty_col(ws, last_r)

            det = (
                HeaderDetection(header_row=options.header_row, header_min_col=1, header_max_col=last_c)
                if options.header_row
                else _detect_header_row(ws, scan_rows=options.header_scan_rows)
            )

            headers: List[object] = [ws.cell(det.header_row, c).value for c in range(1, last_c + 1)]

            col_keys: List[str] = []
            for idx, h in enumerate(headers, start=1):
                norm = _normalize_header(h)
                key = norm if norm else f"__col{idx}"
                col_keys.append(key)
                if key not in key_to_display:
                    key_to_display[key] = h if _cell_has_value(h) else f"Column {idx}"
                if key not in master_keys:
                    master_keys.append(key)

            rows_out: List[Dict[str, object]] = []
            for r in range(det.header_row + 1, last_r + 1):
                row_dict: Dict[str, object] = {}
                any_val = False
                for c in range(1, last_c + 1):
                    v = ws.cell(r, c).value
                    if _cell_has_value(v):
                        any_val = True
                    row_dict[col_keys[c - 1]] = v
                if any_val:
                    rows_out.append(row_dict)

            file_rows.append((Path(f"{f.name}::{ws.title}"), rows_out))
        wb.close()

    out_wb = Workbook()
    taken: set[str] = set()
    sheet_idx = 1
    combined = out_wb.active
    combined.title = "Combined_Table_1"
    taken.add(combined.title)

    def write_header(ws_out: Worksheet) -> None:
        for c, key in enumerate(master_keys, start=1):
            ws_out.cell(1, c, value=key_to_display.get(key, key))

    write_header(combined)

    out_row = 2
    for _id, rows in file_rows:
        for row in rows:
            if out_row > EXCEL_MAX_ROWS:
                sheet_idx += 1
                combined = out_wb.create_sheet(title=_sanitize_sheet_name(f"Combined_Table_{sheet_idx}", taken))
                write_header(combined)
                out_row = 2
            for c, key in enumerate(master_keys, start=1):
                combined.cell(out_row, c, value=row.get(key))
            out_row += 1

    if options.include_source_sheets:
        # Add each input sheet as its own output tab for auditing.
        for f in input_files:
            wb = _load_workbook(f, data_only=data_only)
            for ws in _iter_source_sheets(wb, sheet_name=options.sheet_name):
                max_c = ws.max_column or 1
                last_r = _last_nonempty_row(ws, max_c)
                last_c = _last_nonempty_col(ws, last_r)
                name = _sanitize_sheet_name(f"{f.stem} - {ws.title}", taken)
                dst = out_wb.create_sheet(title=name)
                _copy_range_values(
                    src_ws=ws,
                    dst_ws=dst,
                    src_min_row=1,
                    src_max_row=last_r,
                    src_min_col=1,
                    src_max_col=last_c,
                    dst_start_row=1,
                    dst_start_col=1,
                )
            wb.close()

    if sheet_idx == 1:
        combined.title = "Combined_Table"
    return out_wb


def combine_workbooks(input_files: List[Path], *, options: CombineOptions) -> Workbook:
    if not input_files:
        raise ValueError("No input .xlsx files provided.")

    data_only = not options.keep_formulas
    input_files = sort_input_files_by_date(
        input_files,
        sheet_name=options.sheet_name,
        data_only=data_only,
        header_scan_rows=options.header_scan_rows,
        header_row_override=options.header_row,
    )

    if options.mode == "raw-stack":
        return _combine_raw_stack_workbook(input_files, options=options, data_only=data_only)
    if options.mode == "table-union":
        return _combine_table_union_workbook(input_files, options=options, data_only=data_only)
    raise ValueError(f"Unknown mode: {options.mode}")


def combine_to_bytes(input_files: List[Path], *, options: CombineOptions) -> bytes:
    wb = combine_workbooks(input_files, options=options)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


