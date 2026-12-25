"""Phase 1: Generate CorelKit-exact ANSI/CRLF CSVs, manifests, and plotting checklists.

Supports all 4 major geochemistry CorelKit plot types:
  - binary  (Scatter plot: No.,Name,x,y,Symbol)
  - ternary (Triangular plot: No.,Name,Left,Right,Top-Bottom,Symbol)
  - ree     (REE spider diagram: 样品原号,岩性,La..Lu,符号)
  - trace   (Trace element spider diagram: 编号,样号,<elements>,符号)
"""
from __future__ import annotations

import json
import math
from pathlib import Path
from typing import Any

from .data_io import assign_group, load_records
from .standards import (
    CORELKIT_SYMBOL_CATALOG,
    REE_ELEMENTS,
    REE_STANDARDS,
    TRACE_ORDER_PM24,
    TRACE_STANDARDS,
    eval_expr,
    resolve_symbol_code,
)


def _normalize_group(g: dict[str, Any], idx: int) -> dict[str, Any]:
    """Fill defaults for a group style definition, resolving symbolic aliases and 82xx extended codes."""
    out = dict(g)
    sym_alias = out.get("symbol")
    if sym_alias and sym_alias in CORELKIT_SYMBOL_CATALOG:
        cat = CORELKIT_SYMBOL_CATALOG[sym_alias]
        out.setdefault("symbol_code", cat["code"])
        out.setdefault("rotate_deg", cat["rotate_deg"])
        if "hollow" in cat:
            out.setdefault("hollow", cat["hollow"])
    out.setdefault("id", f"group_{idx + 1}")
    out.setdefault("label", out["id"])
    out.setdefault("symbol_code", 605)

    resolved = resolve_symbol_code(out["symbol_code"])
    out["symbol_code"] = resolved["input_code"]
    out["native_symbol_code"] = resolved["native_code"]
    if resolved["is_extended"]:
        if not out.get("rotate_deg"):
            out["rotate_deg"] = resolved["rotate_deg"]
        if resolved["default_hollow"] is not None:
            out.setdefault("hollow", resolved["default_hollow"])

    out.setdefault("fill_hex", "#009E73")
    out.setdefault("outline_hex", "#332C2B")
    out.setdefault("outline_mm", 0.10)
    out.setdefault("hollow", False)
    out.setdefault("rotate_deg", 0.0)
    out.setdefault("z_order", idx + 1)
    out.setdefault("line_hex", out["fill_hex"])
    out.setdefault("line_mm", 0.15)
    out.setdefault("line_dashed", False)
    return out


def _resolve_sample_symbol(rec: dict[str, Any], grp: dict[str, Any]) -> dict[str, Any]:
    """Resolve final symbol code for one sample (Excel symbol_col overrides group default when present)."""
    raw_sym = rec.get("symbol_raw")
    if raw_sym is not None:
        r = resolve_symbol_code(raw_sym)
        return {
            "symbol_code": r["input_code"],
            "native_symbol_code": r["native_code"],
            "rotate_deg": r["rotate_deg"] if r["is_extended"] else float(grp.get("rotate_deg", 0.0)),
            "hollow": r["default_hollow"] if r["default_hollow"] is not None else bool(grp.get("hollow", False)),
        }
    return {
        "symbol_code": int(grp["symbol_code"]),
        "native_symbol_code": int(grp["native_symbol_code"]),
        "rotate_deg": float(grp.get("rotate_deg", 0.0)),
        "hollow": bool(grp.get("hollow", False)),
    }


def _write_ansi_csv(path: Path, header: list[str], rows: list[list[Any]]) -> None:
    """Write strictly CorelKit-compatible ANSI (GB18030) + CRLF CSV without quotes unless needed."""
    path.parent.mkdir(parents=True, exist_ok=True)
    lines: list[str] = [",".join(str(h) for h in header)]
    for r in rows:
        cells = []
        for item in r:
            if item is None:
                cells.append("")
            elif isinstance(item, float):
                cells.append(f"{item:.6g}" if abs(item) >= 1e-4 and abs(item) < 1e7 else f"{item:.6e}")
            else:
                s = str(item).replace(",", " ").replace("\r", "").replace("\n", " ")
                cells.append(s)
        lines.append(",".join(cells))
    content = "\r\n".join(lines) + "\r\n"
    path.write_bytes(content.encode("gb18030", errors="replace"))


def _nice_range(vals: list[float], is_log: bool = False) -> tuple[float, float]:
    if not vals:
        return (0.0, 100.0) if not is_log else (1.0, 1000.0)
    lo, hi = min(vals), max(vals)
    if is_log:
        pos = [v for v in vals if v > 0]
        if not pos:
            return (0.1, 100.0)
        p_lo = math.floor(math.log10(min(pos)))
        p_hi = math.ceil(math.log10(max(pos)))
        if p_hi <= p_lo:
            p_hi = p_lo + 1
        return (10.0 ** p_lo, 10.0 ** p_hi)
    if hi <= lo:
        hi = lo + 1.0
    span = hi - lo
    step = 10.0 ** math.floor(math.log10(span / 4.0))
    for mult in (1.0, 2.0, 2.5, 5.0, 10.0):
        cand = step * mult
        if span / cand <= 6.0:
            step = cand
            break
    n_lo = math.floor(lo / step) * step
    if lo >= 0 and n_lo < 0:
        n_lo = 0.0
    n_hi = math.ceil(hi / step) * step
    return (round(n_lo, 6), round(n_hi, 6))


def prepare_binary_csvs(
    file_path: str | Path,
    output_dir: str | Path,
    panels: list[dict[str, Any]],
    groups: list[dict[str, Any]] | None = None,
    sheet_name: str | None = None,
    header_row: int | None = None,
    sample_col: str | None = None,
    lithology_col: str | None = None,
    group_col: str | None = None,
    symbol_col: str | None = None,
    row_min: int | None = None,
    row_max: int | None = None,
    project_name: str = "BinaryPlot",
) -> dict[str, Any]:
    """Generate CorelKit Scatter Plot CSV(s) (No.,Name,x,y,Symbol) + manifest + checklist."""
    out_root = Path(output_dir).expanduser().resolve()
    csv_dir = out_root / "csv"
    csv_dir.mkdir(parents=True, exist_ok=True)

    norm_groups = [_normalize_group(g, i) for i, g in enumerate(groups or [])]
    records, table_meta = load_records(
        file_path, sheet_name, header_row, sample_col, lithology_col, group_col, symbol_col, row_min, row_max
    )

    panel_manifests: list[dict[str, Any]] = []
    guide_lines: list[str] = [
        f"# {project_name} — CorelKit 二元图（散点图）投图清单",
        "",
        "在 CorelDRAW 中运行 `CorelKit → 散点图 (Scatter_plot)`，按以下参数依次选择对应 CSV 投图，完成后保存为 `.cdr` 交回给 AI 后处理：",
        "",
        "| 子图 ID | CSV 文件 | X 轴 | X 范围 | Y 轴 | Y 范围 | 对数轴 | 点数 | 跳过/超界 |",
        "| :--- | :--- | :--- | :--- | :--- | :--- | :--- | ---: | ---: |",
    ]

    for p_idx, p in enumerate(panels):
        pid = str(p.get("id") or f"Panel_{chr(65 + p_idx)}")
        x_expr = str(p["x"])
        y_expr = str(p["y"])
        x_log = bool(p.get("x_log", False))
        y_log = bool(p.get("y_log", False))
        x_label = str(p.get("x_label") or x_expr)
        y_label = str(p.get("y_label") or y_expr)

        rows_csv: list[list[Any]] = []
        sample_entries: list[dict[str, Any]] = []
        skipped: list[dict[str, Any]] = []
        xs, ys = [], []

        for rec in records:
            grp = assign_group(rec, norm_groups)
            if grp is None:
                continue
            xv = eval_expr(x_expr, rec["num"])
            yv = eval_expr(y_expr, rec["num"])
            if xv is None or yv is None:
                skipped.append({"name": rec["name"], "reason": "missing_value"})
                continue
            if (x_log and xv <= 0) or (y_log and yv <= 0):
                skipped.append({"name": rec["name"], "reason": "non_positive_for_log"})
                continue
            xs.append(xv)
            ys.append(yv)
            sym = _resolve_sample_symbol(rec, grp)
            idx_no = len(rows_csv) + 1
            rows_csv.append([idx_no, rec["name"], xv, yv, sym["native_symbol_code"]])
            sample_entries.append({
                "no": idx_no,
                "name": rec["name"],
                "excel_row": rec["excel_row"],
                "group_id": grp["id"],
                "x": xv,
                "y": yv,
                "symbol_code": sym["symbol_code"],
                "native_symbol_code": sym["native_symbol_code"],
                "rotate_deg": sym["rotate_deg"],
                "hollow": sym["hollow"],
            })

        auto_xmin, auto_xmax = _nice_range(xs, x_log)
        auto_ymin, auto_ymax = _nice_range(ys, y_log)
        xmin = float(p["xmin"]) if p.get("xmin") is not None else auto_xmin
        xmax = float(p["xmax"]) if p.get("xmax") is not None else auto_xmax
        ymin = float(p["ymin"]) if p.get("ymin") is not None else auto_ymin
        ymax = float(p["ymax"]) if p.get("ymax") is not None else auto_ymax

        out_of_bounds = [
            s["name"]
            for s in sample_entries
            if not (xmin <= s["x"] <= xmax and ymin <= s["y"] <= ymax)
        ]

        csv_path = csv_dir / f"{pid}_scatter.csv"
        _write_ansi_csv(csv_path, ["No.", "Name", "x", "y", "Symbol"], rows_csv)

        log_desc = []
        if x_log:
            log_desc.append("X 对数")
        if y_log:
            log_desc.append("Y 对数")
        log_str = "+".join(log_desc) if log_desc else "线性"
        guide_lines.append(
            f"| {pid} | `{csv_path.name}` | {x_label} | `{xmin} ~ {xmax}` | {y_label} | `{ymin} ~ {ymax}` | {log_str} | {len(sample_entries)} | 缺值 {len(skipped)} / 超界 {len(out_of_bounds)} |"
        )

        panel_manifests.append({
            "id": pid,
            "plot_type": "binary",
            "csv_path": str(csv_path),
            "x_expr": x_expr,
            "y_expr": y_expr,
            "x_label": x_label,
            "y_label": y_label,
            "xmin": xmin,
            "xmax": xmax,
            "ymin": ymin,
            "ymax": ymax,
            "x_log": x_log,
            "y_log": y_log,
            "sample_count": len(sample_entries),
            "skipped": skipped,
            "out_of_bounds": out_of_bounds,
            "samples": sample_entries,
        })

    manifest = {
        "schema_version": "1.0",
        "project_name": project_name,
        "plot_type": "binary",
        "source": table_meta,
        "groups": norm_groups,
        "panels": panel_manifests,
    }
    manifest_path = out_root / f"{project_name}_manifest.json"
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    guide_path = out_root / f"{project_name}_投图清单.md"
    guide_path.write_text("\n".join(guide_lines) + "\n", encoding="utf-8")

    return {
        "plot_type": "binary",
        "manifest_path": str(manifest_path),
        "guide_path": str(guide_path),
        "panels": [
            {
                "id": pm["id"],
                "csv_path": pm["csv_path"],
                "x_range": [pm["xmin"], pm["xmax"]],
                "y_range": [pm["ymin"], pm["ymax"]],
                "x_log": pm["x_log"],
                "y_log": pm["y_log"],
                "sample_count": pm["sample_count"],
                "skipped_count": len(pm["skipped"]),
                "out_of_bounds_count": len(pm["out_of_bounds"]),
            }
            for pm in panel_manifests
        ],
    }


def prepare_ternary_csvs(
    file_path: str | Path,
    output_dir: str | Path,
    panels: list[dict[str, Any]],
    groups: list[dict[str, Any]] | None = None,
    sheet_name: str | None = None,
    header_row: int | None = None,
    sample_col: str | None = None,
    lithology_col: str | None = None,
    group_col: str | None = None,
    symbol_col: str | None = None,
    row_min: int | None = None,
    row_max: int | None = None,
    project_name: str = "TernaryPlot",
) -> dict[str, Any]:
    """Generate CorelKit Triangular Plot CSV(s) (No.,Name,Left,Right,Top-Bottom,Symbol) + manifest."""
    out_root = Path(output_dir).expanduser().resolve()
    csv_dir = out_root / "csv"
    csv_dir.mkdir(parents=True, exist_ok=True)

    norm_groups = [_normalize_group(g, i) for i, g in enumerate(groups or [])]
    records, table_meta = load_records(
        file_path, sheet_name, header_row, sample_col, lithology_col, group_col, symbol_col, row_min, row_max
    )

    panel_manifests: list[dict[str, Any]] = []
    guide_lines: list[str] = [
        f"# {project_name} — CorelKit 三元图（三角图）投图清单",
        "",
        "在 CorelDRAW 中运行 `CorelKit → 三角图 (Triangular)`，选择以下 CSV 文件投图（如需标准底图可在 CorelKit 内勾选对应三角底图），完成后保存 `.cdr` 交回 AI 后处理：",
        "",
        "| 子图 ID | CSV 文件 | 左顶点 (Left) | 右顶点 (Right) | 上/下顶点 (Top-Bottom) | 归一化 | 点数 | 跳过 |",
        "| :--- | :--- | :--- | :--- | :--- | :--- | ---: | ---: |",
    ]

    for p_idx, p in enumerate(panels):
        pid = str(p.get("id") or f"Tri_{chr(65 + p_idx)}")
        left_expr = str(p["left"])
        right_expr = str(p["right"])
        top_expr = str(p["top_bottom"])
        normalize_100 = bool(p.get("normalize_100", True))
        left_label = str(p.get("left_label") or left_expr)
        right_label = str(p.get("right_label") or right_expr)
        top_label = str(p.get("top_label") or top_expr)
        basemap_name = p.get("basemap") or ""

        rows_csv: list[list[Any]] = []
        sample_entries: list[dict[str, Any]] = []
        skipped: list[dict[str, Any]] = []

        for rec in records:
            grp = assign_group(rec, norm_groups)
            if grp is None:
                continue
            lv = eval_expr(left_expr, rec["num"])
            rv = eval_expr(right_expr, rec["num"])
            tv = eval_expr(top_expr, rec["num"])
            if lv is None or rv is None or tv is None:
                skipped.append({"name": rec["name"], "reason": "missing_value"})
                continue
            if lv < 0 or rv < 0 or tv < 0:
                skipped.append({"name": rec["name"], "reason": "negative_apex_value"})
                continue
            total = lv + rv + tv
            if total <= 0:
                skipped.append({"name": rec["name"], "reason": "zero_sum"})
                continue

            if normalize_100:
                l_out = 100.0 * lv / total
                r_out = 100.0 * rv / total
                t_out = 100.0 * tv / total
            else:
                l_out, r_out, t_out = lv, rv, tv

            # Normalized barycentric fractions (sum=1) for exact Phase 2 verification
            fl, fr, ft = lv / total, rv / total, tv / total
            sym = _resolve_sample_symbol(rec, grp)
            idx_no = len(rows_csv) + 1
            rows_csv.append([idx_no, rec["name"], l_out, r_out, t_out, sym["native_symbol_code"]])
            sample_entries.append({
                "no": idx_no,
                "name": rec["name"],
                "excel_row": rec["excel_row"],
                "group_id": grp["id"],
                "left": l_out,
                "right": r_out,
                "top_bottom": t_out,
                "frac_left": fl,
                "frac_right": fr,
                "frac_top": ft,
                "symbol_code": sym["symbol_code"],
                "native_symbol_code": sym["native_symbol_code"],
                "rotate_deg": sym["rotate_deg"],
                "hollow": sym["hollow"],
            })

        csv_path = csv_dir / f"{pid}_ternary.csv"
        _write_ansi_csv(csv_path, ["No.", "Name", "Left", "Right", "Top-Bottom", "Symbol"], rows_csv)

        guide_lines.append(
            f"| {pid} | `{csv_path.name}` | {left_label} | {right_label} | {top_label} | {'100%' if normalize_100 else '原始值'} | {len(sample_entries)} | {len(skipped)} |"
        )
        panel_manifests.append({
            "id": pid,
            "plot_type": "ternary",
            "csv_path": str(csv_path),
            "left_expr": left_expr,
            "right_expr": right_expr,
            "top_expr": top_expr,
            "left_label": left_label,
            "right_label": right_label,
            "top_label": top_label,
            "normalize_100": normalize_100,
            "basemap": basemap_name,
            "sample_count": len(sample_entries),
            "skipped": skipped,
            "samples": sample_entries,
        })

    manifest = {
        "schema_version": "1.0",
        "project_name": project_name,
        "plot_type": "ternary",
        "source": table_meta,
        "groups": norm_groups,
        "panels": panel_manifests,
    }
    manifest_path = out_root / f"{project_name}_manifest.json"
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    guide_path = out_root / f"{project_name}_投图清单.md"
    guide_path.write_text("\n".join(guide_lines) + "\n", encoding="utf-8")

    return {
        "plot_type": "ternary",
        "manifest_path": str(manifest_path),
        "guide_path": str(guide_path),
        "panels": [
            {
                "id": pm["id"],
                "csv_path": pm["csv_path"],
                "apex_labels": [pm["left_label"], pm["right_label"], pm["top_label"]],
                "sample_count": pm["sample_count"],
                "skipped_count": len(pm["skipped"]),
            }
            for pm in panel_manifests
        ],
    }


def prepare_spider_csv(
    file_path: str | Path,
    output_dir: str | Path,
    plot_type: str = "ree",
    standard: str | None = None,
    elements: list[str] | None = None,
    already_normalized: bool = False,
    custom_standard_values: dict[str, float] | None = None,
    groups: list[dict[str, Any]] | None = None,
    sheet_name: str | None = None,
    header_row: int | None = None,
    sample_col: str | None = None,
    lithology_col: str | None = None,
    group_col: str | None = None,
    symbol_col: str | None = None,
    row_min: int | None = None,
    row_max: int | None = None,
    panel_id: str | None = None,
    project_name: str | None = None,
) -> dict[str, Any]:
    """Generate CorelKit REE or Trace Element Spider Diagram CSV (standardized) + manifest.

    - REE official header:   样品原号,岩性,La,Ce,Pr,Nd,Sm,Eu,Gd,Tb,Dy,Ho,Er,Tm,Yb,Lu,符号
    - Trace official header: 编号,样号,<elements...>,符号
    """
    if plot_type not in ("ree", "trace"):
        raise ValueError("plot_type 必须为 'ree' 或 'trace'")

    out_root = Path(output_dir).expanduser().resolve()
    csv_dir = out_root / "csv"
    csv_dir.mkdir(parents=True, exist_ok=True)

    proj = project_name or ("REE_Spider" if plot_type == "ree" else "Trace_Spider")
    pid = panel_id or ("REE" if plot_type == "ree" else "Trace")

    if plot_type == "ree":
        elem_list = list(elements) if elements else list(REE_ELEMENTS)
        std_key = standard or "chondrite_sm89"
        std_table = REE_STANDARDS
    else:
        elem_list = list(elements) if elements else list(TRACE_ORDER_PM24)
        std_key = standard or "pm_sm89"
        std_table = TRACE_STANDARDS

    if already_normalized:
        std_label = "Already normalized (input used directly)"
        std_vals: dict[str, float] = {}
    elif custom_standard_values:
        std_label = standard or "Custom Standard"
        std_vals = {k: float(v) for k, v in custom_standard_values.items()}
    else:
        if std_key not in std_table:
            raise ValueError(f"未知标准化方案 '{std_key}'，可选: {list(std_table.keys())}")
        std_label = std_table[std_key]["label"]
        std_vals = std_table[std_key]["values"]

    norm_groups = [_normalize_group(g, i) for i, g in enumerate(groups or [])]
    records, table_meta = load_records(
        file_path, sheet_name, header_row, sample_col, lithology_col, group_col, symbol_col, row_min, row_max
    )

    rows_csv: list[list[Any]] = []
    sample_entries: list[dict[str, Any]] = []
    skipped: list[dict[str, Any]] = []
    all_positive_vals: list[float] = []

    for rec in records:
        grp = assign_group(rec, norm_groups)
        if grp is None:
            continue

        norm_row: list[float | None] = []
        valid_elems = 0
        for el in elem_list:
            raw_v = eval_expr(el, rec["num"])
            if raw_v is None or raw_v <= 0:
                norm_row.append(None)
                continue
            if already_normalized:
                nv = raw_v
            else:
                denom = std_vals.get(el)
                if denom is None or denom <= 0:
                    raise ValueError(f"标准化方案 '{std_label}' 缺少元素 '{el}' 的标准值。")
                nv = raw_v / denom
            norm_row.append(nv)
            all_positive_vals.append(nv)
            valid_elems += 1

        if valid_elems == 0:
            skipped.append({"name": rec["name"], "reason": "no_positive_element_values"})
            continue

        lith = rec["lithology"] or grp["label"]
        sym = _resolve_sample_symbol(rec, grp)
        rows_csv.append([rec["name"], lith, *norm_row, sym["native_symbol_code"]])
        sample_entries.append({
            "name": rec["name"],
            "excel_row": rec["excel_row"],
            "lithology": lith,
            "group_id": grp["id"],
            "symbol_code": sym["symbol_code"],
            "native_symbol_code": sym["native_symbol_code"],
            "rotate_deg": sym["rotate_deg"],
            "hollow": sym["hollow"],
            "values": {el: val for el, val in zip(elem_list, norm_row)},
        })

    ymin, ymax = _nice_range(all_positive_vals, is_log=True)

    if plot_type == "ree":
        header = ["样品原号", "岩性", *elem_list, "符号"]
        csv_path = csv_dir / f"{pid}_REE_standardized.csv"
        menu_hint = "稀土配分图 (REE spider diagram)"
    else:
        header = ["编号", "样号", *elem_list, "符号"]
        csv_path = csv_dir / f"{pid}_Trace_standardized.csv"
        menu_hint = "微量元素蛛网图 (Trace element spider diagram)"

    _write_ansi_csv(csv_path, header, rows_csv)

    panel_manifest = {
        "id": pid,
        "plot_type": plot_type,
        "csv_path": str(csv_path),
        "standard_key": std_key if not already_normalized else "none",
        "standard_label": std_label,
        "elements": elem_list,
        "ymin": ymin,
        "ymax": ymax,
        "y_log": True,
        "sample_count": len(sample_entries),
        "skipped": skipped,
        "samples": sample_entries,
    }
    manifest = {
        "schema_version": "1.0",
        "project_name": proj,
        "plot_type": plot_type,
        "source": table_meta,
        "groups": norm_groups,
        "panels": [panel_manifest],
    }
    manifest_path = out_root / f"{proj}_manifest.json"
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    guide_lines = [
        f"# {proj} — CorelKit {menu_hint} 投图清单",
        "",
        f"- **CSV 文件**：`{csv_path}`（ANSI/GB18030 + CRLF，已按 **{std_label}** 完成标准化）",
        f"- **元素顺序（{len(elem_list)} 个）**：`{', '.join(elem_list)}`",
        f"- **有效样品数**：{len(sample_entries)}（跳过 {len(skipped)}）",
        f"- **建议 Y 轴对数范围**：`{ymin:g} ~ {ymax:g}`",
        "",
        "在 CorelDRAW 中运行 CorelKit 对应配分图/蛛网图功能导入上述 CSV，保存草图 `.cdr` 后交回 AI 完成配色、线型、Arial 字体、原生对数上标（`10^0, 10^1, ...`）与图例精修。",
    ]
    guide_path = out_root / f"{proj}_投图清单.md"
    guide_path.write_text("\n".join(guide_lines) + "\n", encoding="utf-8")

    return {
        "plot_type": plot_type,
        "manifest_path": str(manifest_path),
        "guide_path": str(guide_path),
        "csv_path": str(csv_path),
        "standard_label": std_label,
        "elements": elem_list,
        "recommended_y_range": [ymin, ymax],
        "sample_count": len(sample_entries),
        "skipped_count": len(skipped),
    }
