"""Excel / CSV geochemical table loader, header detector, and group assignment engine."""
from __future__ import annotations

import csv
import math
from pathlib import Path
import re
from typing import Any

import openpyxl

from .standards import OXIDE_TO_PPM, eval_expr


def _to_float(val: Any) -> float | None:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val) if math.isfinite(val) else None
    text = str(val).strip()
    if not text or text in ("-", "--", "nd", "n.d.", "N.D.", "bdl", "BDL", "NA", "N/A", "null"):
        return None
    # Handle below-detection strings like "<0.01" -> treat as None (skip rather than fabricate)
    if text.startswith("<") or text.startswith(">"):
        return None
    try:
        num = float(text.replace(",", ""))
        return num if math.isfinite(num) else None
    except ValueError:
        return None


def _clean_str(val: Any) -> str:
    if val is None:
        return ""
    return str(val).strip()


def _detect_header_row(rows: list[list[Any]]) -> int:
    """Heuristically pick the 1-indexed header row containing column names like SiO2, La, Sr, Sample."""
    geochem_tokens = {
        "sio2", "tio2", "al2o3", "fe2o3", "feo", "mgo", "cao", "na2o", "k2o",
        "la", "ce", "nd", "sm", "eu", "yb", "lu", "sr", "y", "zr", "nb", "rb", "ba",
        "sample", "name", "样号", "样品号", "样品编号", "编号", "岩性",
    }
    best_idx = 1
    best_score = -1
    for i, row in enumerate(rows[:15], start=1):
        score = 0
        non_empty = 0
        for cell in row:
            s = _clean_str(cell)
            if not s:
                continue
            non_empty += 1
            low = s.lower().replace(" ", "")
            if low in geochem_tokens:
                score += 5
            elif any(tok in low for tok in ("sio2", "al2o3", "样品", "样号", "sample")):
                score += 3
        total = score + min(non_empty, 10)
        if total > best_score and non_empty >= 3:
            best_score = total
            best_idx = i
    return best_idx


def _read_raw_rows(file_path: str | Path, sheet_name: str | None = None) -> tuple[list[str], str, list[list[Any]]]:
    path = Path(file_path).expanduser().resolve()
    if not path.is_file():
        raise FileNotFoundError(f"数据文件不存在: {path}")

    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        try:
            sheets = list(wb.sheetnames)
            target = sheet_name if (sheet_name and sheet_name in sheets) else sheets[0]
            if sheet_name and sheet_name not in sheets:
                raise ValueError(f"找不到工作表 '{sheet_name}'，可用工作表: {sheets}")
            ws = wb[target]
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            return sheets, target, rows
        finally:
            wb.close()

    if suffix in (".csv", ".tsv", ".txt"):
        raw = path.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "utf-8", "latin-1"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise ValueError(f"无法解码文本表格: {path}")
        delim = "\t" if suffix == ".tsv" else ","
        rows = list(csv.reader(text.splitlines(), delimiter=delim))
        return [path.name], path.name, rows

    raise ValueError(f"暂不支持的数据文件格式 '{suffix}'，请提供 .xlsx 或 .csv 文件。")


def inspect_table(
    file_path: str | Path,
    sheet_name: str | None = None,
    header_row: int | None = None,
    preview_rows: int = 8,
) -> dict[str, Any]:
    """Inspect an Excel or CSV geochemistry table to aid column/group mapping."""
    sheets, active_sheet, raw_rows = _read_raw_rows(file_path, sheet_name)
    if not raw_rows:
        return {"file": str(file_path), "sheets": sheets, "active_sheet": active_sheet, "row_count": 0, "columns": []}

    hdr_idx = header_row if header_row is not None else _detect_header_row(raw_rows)
    if hdr_idx < 1 or hdr_idx > len(raw_rows):
        raise ValueError(f"header_row={hdr_idx} 超出总行数 {len(raw_rows)}")

    header_cells = raw_rows[hdr_idx - 1]
    headers: list[str] = []
    seen_names: dict[str, int] = {}
    for col_i, cell in enumerate(header_cells):
        base = _clean_str(cell) or f"Col_{col_i + 1}"
        if base in seen_names:
            seen_names[base] += 1
            base = f"{base}_{seen_names[base]}"
        else:
            seen_names[base] = 1
        headers.append(base)

    data_rows = raw_rows[hdr_idx:]
    non_empty_counts = [0] * len(headers)
    numeric_counts = [0] * len(headers)
    sample_values: list[list[Any]] = [[] for _ in headers]

    valid_row_count = 0
    for r in data_rows:
        if not any(c is not None and str(c).strip() != "" for c in r):
            continue
        valid_row_count += 1
        for ci in range(len(headers)):
            v = r[ci] if ci < len(r) else None
            if v is not None and str(v).strip() != "":
                non_empty_counts[ci] += 1
                if _to_float(v) is not None:
                    numeric_counts[ci] += 1
                if len(sample_values[ci]) < 3:
                    sample_values[ci].append(v)

    col_info = []
    for ci, name in enumerate(headers):
        if non_empty_counts[ci] == 0 and name.startswith("Col_"):
            continue
        col_info.append({
            "index": ci + 1,
            "name": name,
            "non_empty": non_empty_counts[ci],
            "numeric": numeric_counts[ci],
            "examples": sample_values[ci],
        })

    preview: list[dict[str, Any]] = []
    for offset, r in enumerate(data_rows):
        if len(preview) >= preview_rows:
            break
        if not any(c is not None and str(c).strip() != "" for c in r):
            continue
        rec: dict[str, Any] = {"_excel_row": hdr_idx + 1 + offset}
        for ci, name in enumerate(headers[:14]):
            val = r[ci] if ci < len(r) else None
            if val is not None and str(val).strip() != "":
                rec[name] = val
        preview.append(rec)

    return {
        "file": str(Path(file_path).resolve()),
        "sheets": sheets,
        "active_sheet": active_sheet,
        "detected_header_row": hdr_idx,
        "total_rows": len(raw_rows),
        "non_empty_data_rows": valid_row_count,
        "columns": col_info,
        "preview": preview,
    }


def load_records(
    file_path: str | Path,
    sheet_name: str | None = None,
    header_row: int | None = None,
    sample_col: str | None = None,
    lithology_col: str | None = None,
    group_col: str | None = None,
    symbol_col: str | None = None,
    row_min: int | None = None,
    row_max: int | None = None,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Load structured geochemistry records with both raw strings and numeric values."""
    sheets, active_sheet, raw_rows = _read_raw_rows(file_path, sheet_name)
    hdr_idx = header_row if header_row is not None else _detect_header_row(raw_rows)
    header_cells = raw_rows[hdr_idx - 1]

    headers: list[str] = []
    seen_names: dict[str, int] = {}
    for col_i, cell in enumerate(header_cells):
        base = _clean_str(cell) or f"Col_{col_i + 1}"
        if base in seen_names:
            seen_names[base] += 1
            base = f"{base}_{seen_names[base]}"
        else:
            seen_names[base] = 1
        headers.append(base)

    # Auto-detect sample_col if omitted
    if not sample_col:
        for cand in headers:
            if cand.lower() in ("sample", "sample_id", "name", "样号", "样品号", "样品编号", "样品原号", "编号"):
                sample_col = cand
                break
        if not sample_col:
            sample_col = headers[0]

    records: list[dict[str, Any]] = []
    seen_sample_names: dict[str, int] = {}

    for offset, row in enumerate(raw_rows[hdr_idx:], start=1):
        excel_row = hdr_idx + offset
        if row_min is not None and excel_row < row_min:
            continue
        if row_max is not None and excel_row > row_max:
            continue

        raw_map: dict[str, Any] = {}
        num_map: dict[str, float] = {}
        numeric_count = 0
        for ci, h in enumerate(headers):
            v = row[ci] if ci < len(row) else None
            raw_map[h] = v
            fv = _to_float(v)
            if fv is not None:
                num_map[h] = fv
                numeric_count += 1

        # Skip section header / blank rows that have no numeric data
        if numeric_count == 0:
            continue

        raw_name = _clean_str(raw_map.get(sample_col))
        if not raw_name:
            continue
        # Sanitize commas in sample names because CorelKit encodes dot names as "Sample,x,y"
        clean_name = raw_name.replace(",", "_").replace("\n", " ").replace("\r", "").strip()
        if clean_name in seen_sample_names:
            seen_sample_names[clean_name] += 1
            unique_name = f"{clean_name}_{seen_sample_names[clean_name]}"
        else:
            seen_sample_names[clean_name] = 1
            unique_name = clean_name

        # Automatically populate K, P, Ti ppm from K2O, P2O5, TiO2 wt% if missing
        for elem, (oxide, factor) in OXIDE_TO_PPM.items():
            if elem not in num_map and oxide in num_map:
                num_map[elem] = num_map[oxide] * factor

        raw_sym = _to_float(raw_map.get(symbol_col)) if symbol_col else None
        records.append({
            "excel_row": excel_row,
            "name": unique_name,
            "raw_name": raw_name,
            "lithology": _clean_str(raw_map.get(lithology_col)) if lithology_col else "",
            "group_raw": _clean_str(raw_map.get(group_col)) if group_col else "",
            "symbol_raw": int(raw_sym) if raw_sym is not None else None,
            "raw": raw_map,
            "num": num_map,
        })

    meta = {
        "file": str(Path(file_path).resolve()),
        "sheet": active_sheet,
        "header_row": hdr_idx,
        "sample_col": sample_col,
        "lithology_col": lithology_col,
        "group_col": group_col,
        "symbol_col": symbol_col,
        "record_count": len(records),
    }
    return records, meta


def assign_group(record: dict[str, Any], groups: list[dict[str, Any]]) -> dict[str, Any] | None:
    """Match a record against ordered group rules (row_range, column equals/contains/regex, or default)."""
    if not groups:
        return {
            "id": "default",
            "label": "Samples",
            "symbol_code": 605,
            "fill_hex": "#009E73",
            "outline_hex": "#332C2B",
            "outline_mm": 0.10,
            "hollow": False,
            "rotate_deg": 0.0,
            "z_order": 1,
        }

    excel_row = record["excel_row"]
    raw_map = record["raw"]
    default_grp = None

    for grp in groups:
        match = grp.get("match") or {}
        if match.get("default") is True or not match:
            if default_grp is None:
                default_grp = grp
            continue

        matched = True
        if "row_min" in match and excel_row < int(match["row_min"]):
            matched = False
        if "row_max" in match and excel_row > int(match["row_max"]):
            matched = False

        if matched and "column" in match:
            col_val = _clean_str(raw_map.get(match["column"]))
            if "equals" in match:
                targets = match["equals"] if isinstance(match["equals"], list) else [match["equals"]]
                if col_val not in [str(t).strip() for t in targets]:
                    matched = False
            if matched and "contains" in match:
                targets = match["contains"] if isinstance(match["contains"], list) else [match["contains"]]
                if not any(str(t) in col_val for t in targets):
                    matched = False
            if matched and "regex" in match:
                if not re.search(str(match["regex"]), col_val):
                    matched = False

        if matched and "name_regex" in match:
            if not re.search(str(match["name_regex"]), record["name"]):
                matched = False

        if matched and "expr" in match:
            # Optional numeric filter like "SiO2 >= 55"
            val = eval_expr(str(match["expr"]), record["num"])
            if val is None or val == 0:
                matched = False

        if matched:
            return grp

    return default_grp
