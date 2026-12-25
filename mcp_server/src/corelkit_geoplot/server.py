"""FastMCP stdio server for CorelKit GeoPlot (Way-A CSV prep + isolated CorelDRAW COM post-processing)."""
from __future__ import annotations

import asyncio
import json
from pathlib import Path
from typing import Any, Literal

try:
    from mcp.server.mcpserver import MCPServer as _MCPServer  # mcp >= 2.x
except ImportError:  # pragma: no cover - mcp 1.x fallback
    from mcp.server.fastmcp import FastMCP as _MCPServer
from mcp.types import ToolAnnotations

from .csv_generator import prepare_binary_csvs, prepare_spider_csv, prepare_ternary_csvs
from .data_io import inspect_table
from .discovery import discover_coreldraw, list_corelkit_basemaps, resolve_corelkit_basemap
from .isolation import run_isolated_worker
from .standards import (
    CORELKIT_SYMBOL_CATALOG,
    EXTENDED_SYMBOL_CODES,
    REE_ELEMENTS,
    REE_STANDARDS,
    TRACE_ORDER_CORELKIT22,
    TRACE_ORDER_PM24,
    TRACE_STANDARDS,
)

server = _MCPServer(
    "corelkit_geoplot",
    instructions=(
        "CorelKit GeoPlot 支持两种模式："
        "(1) 一键直出模式 (geoplot_direct_plot)：零人工点草图，直接从 Excel/CSV 在隔离后台 CorelDRAW COM 中生成 CorelKit 规格图框/内置底图、原生矢量点/折线、8200/8201 等边菱形、Arial+原生上下标、多子图拼板、图例并导出 .cdr/.pdf/.png；"
        "(2) 两阶段草图模式 (Way-A)：geoplot_prepare_csv 生成 ANSI/CRLF CSV 给用户用 CorelKit 投草图，再由 geoplot_postprocess 后台精修。"
        "绝不修改用户原始数据表、原始草图 .cdr、CorelKit 底图或 Settings.txt。"
    ),
)
_COM_LOCK = asyncio.Lock()


def _resolve_prog_id(prog_id: str | None = None) -> tuple[str, dict[str, Any]]:
    env = discover_coreldraw()
    if prog_id:
        return prog_id, env
    sel = env.get("selected")
    if not sel or not sel.get("prog_id"):
        raise RuntimeError("未检测到本机已安装的 CorelDRAW COM ProgID，请确认已安装 CorelDRAW。")
    return str(sel["prog_id"]), env


@server.tool(annotations=ToolAnnotations(readOnlyHint=True, openWorldHint=False))
async def geoplot_check_env(probe_com: bool = False) -> dict[str, Any]:
    """检测本机 CorelDRAW 版本、CorelKitData/Settings.txt 图框与点尺寸配置及内置底图；probe_com=true 时在隔离桌面测试 COM 连接。"""
    info = discover_coreldraw()
    if probe_com:
        prog_id, _ = _resolve_prog_id()
        async with _COM_LOCK:
            info["com_probe"] = await asyncio.to_thread(
                run_isolated_worker,
                "corelkit_geoplot.com_workers",
                {"op": "probe", "prog_id": prog_id},
                60,
            )
    return info


@server.tool(annotations=ToolAnnotations(readOnlyHint=True, openWorldHint=False))
def geoplot_list_standards() -> dict[str, Any]:
    """列出内置稀土/微量元素标准化参考值（Sun & McDonough 1989、Boynton 1984、Rudnick & Gao 2003、PAAS）、推荐元素顺序及 CorelKit 常用符号码对照表。"""
    return {
        "ree_elements": REE_ELEMENTS,
        "trace_orders": {
            "pm24": TRACE_ORDER_PM24,
            "corelkit22": TRACE_ORDER_CORELKIT22,
        },
        "ree_standards": {k: v["label"] for k, v in REE_STANDARDS.items()},
        "trace_standards": {k: v["label"] for k, v in TRACE_STANDARDS.items()},
        "symbol_catalog": CORELKIT_SYMBOL_CATALOG,
        "extended_symbol_codes": EXTENDED_SYMBOL_CODES,
    }


@server.tool(annotations=ToolAnnotations(readOnlyHint=True, openWorldHint=False))
def geoplot_inspect_table(
    file_path: str,
    sheet_name: str | None = None,
    header_row: int | None = None,
    preview_rows: int = 8,
) -> dict[str, Any]:
    """读取并预览用户的 Excel (.xlsx) 或 CSV 地球化学数据表，返回工作表列表、表头行、各列非空/数值统计和前若干行示例。"""
    return inspect_table(file_path, sheet_name=sheet_name, header_row=header_row, preview_rows=preview_rows)


@server.tool(annotations=ToolAnnotations(readOnlyHint=False, openWorldHint=False))
async def geoplot_extract_palette(
    cdr_path: str,
    output_json: str | None = None,
    prog_id: str | None = None,
) -> dict[str, Any]:
    """在隔离后台打开用户的配色方案/图例模板 .cdr（只读副本），提取每个符号的填充色、描边色、线宽、尺寸和对应图例文字。"""
    pid, _ = _resolve_prog_id(prog_id)
    async with _COM_LOCK:
        return await asyncio.to_thread(
            run_isolated_worker,
            "corelkit_geoplot.com_workers",
            {"op": "extract_palette", "prog_id": pid, "cdr_path": cdr_path, "output_json": output_json},
            120,
        )


@server.tool(annotations=ToolAnnotations(readOnlyHint=False, openWorldHint=False))
def geoplot_prepare_csv(
    plot_type: Literal["binary", "ternary", "ree", "trace"],
    file_path: str,
    output_dir: str,
    project_name: str = "GeoPlot",
    sheet_name: str | None = None,
    header_row: int | None = None,
    sample_col: str | None = None,
    lithology_col: str | None = None,
    group_col: str | None = None,
    symbol_col: str | None = None,
    row_min: int | None = None,
    row_max: int | None = None,
    groups: list[dict[str, Any]] | None = None,
    panels: list[dict[str, Any]] | None = None,
    standard: str | None = None,
    elements: list[str] | None = None,
    already_normalized: bool = False,
    custom_standard_values: dict[str, float] | None = None,
    panel_id: str | None = None,
) -> dict[str, Any]:
    """Phase 1：生成严格符合 CorelKit 规范的 ANSI(GB18030)+CRLF CSV、manifest.json 与投图参数清单（支持二元图 binary、三元图 ternary、稀土配分图 ree、微量蛛网图 trace；支持 symbol_col 直接读取 Excel 中的原生符号码或扩展等边菱形码 8200/8201）。"""
    if plot_type == "binary":
        if not panels:
            raise ValueError("binary 模式必须提供 panels 列表，每项至少包含 x、y（支持列名或公式如 'Sr/Y'、'Eu/Eu*'、'Na2O+K2O'）。")
        return prepare_binary_csvs(
            file_path=file_path, output_dir=output_dir, panels=panels, groups=groups,
            sheet_name=sheet_name, header_row=header_row, sample_col=sample_col,
            lithology_col=lithology_col, group_col=group_col, symbol_col=symbol_col,
            row_min=row_min, row_max=row_max, project_name=project_name,
        )
    if plot_type == "ternary":
        if not panels:
            raise ValueError("ternary 模式必须提供 panels 列表，每项至少包含 left、right、top_bottom。")
        return prepare_ternary_csvs(
            file_path=file_path, output_dir=output_dir, panels=panels, groups=groups,
            sheet_name=sheet_name, header_row=header_row, sample_col=sample_col,
            lithology_col=lithology_col, group_col=group_col, symbol_col=symbol_col,
            row_min=row_min, row_max=row_max, project_name=project_name,
        )
    return prepare_spider_csv(
        file_path=file_path, output_dir=output_dir, plot_type=plot_type,
        standard=standard, elements=elements, already_normalized=already_normalized,
        custom_standard_values=custom_standard_values, groups=groups,
        sheet_name=sheet_name, header_row=header_row, sample_col=sample_col,
        lithology_col=lithology_col, group_col=group_col, symbol_col=symbol_col,
        row_min=row_min, row_max=row_max, panel_id=panel_id, project_name=project_name,
    )


@server.tool(annotations=ToolAnnotations(readOnlyHint=True, openWorldHint=False))
async def geoplot_inspect_draft(
    cdr_path: str,
    frame_width_cm: float | None = None,
    frame_height_cm: float | None = None,
    prog_id: str | None = None,
) -> dict[str, Any]:
    """在隔离后台只读检查用户用 CorelKit 投出的草图 .cdr，识别其中的图框数量、类型（矩形/三角）、样品点数、曲线数与刻度文本。"""
    pid, env = _resolve_prog_id(prog_id)
    settings = env.get("settings") or {}
    fw = frame_width_cm if frame_width_cm is not None else float(settings.get("frame_width_cm", 7.0))
    fh = frame_height_cm if frame_height_cm is not None else float(settings.get("frame_height_cm", 5.0))
    async with _COM_LOCK:
        return await asyncio.to_thread(
            run_isolated_worker,
            "corelkit_geoplot.com_workers",
            {
                "op": "inspect_draft",
                "prog_id": pid,
                "cdr_path": cdr_path,
                "frame_width_cm": fw,
                "frame_height_cm": fh,
            },
            120,
        )


@server.tool(annotations=ToolAnnotations(readOnlyHint=False, openWorldHint=False))
async def geoplot_postprocess(
    inputs: list[dict[str, str]] | None = None,
    output_dir: str | None = None,
    output_name: str = "GeoPlot_Final",
    layout: dict[str, Any] | None = None,
    legend: dict[str, Any] | None = None,
    overlays: dict[str, list[dict[str, Any]]] | None = None,
    panel_overrides: dict[str, dict[str, Any]] | None = None,
    group_overrides: list[dict[str, Any]] | None = None,
    png_dpi: int = 600,
    config_path: str | None = None,
    prog_id: str | None = None,
    timeout_sec: int = 300,
) -> dict[str, Any]:
    """Phase 2：对用户投出的 CorelKit 草图 .cdr 执行全自动后台 COM 精修、颜色/45°菱形矫正、Arial 与原生属性栏上下标排版、判别线叠加、多子图拼板、统一图例、逐点坐标校验并导出 .cdr/.pdf/.png。"""
    cfg: dict[str, Any] = {}
    if config_path:
        cfg = json.loads(Path(config_path).expanduser().read_text(encoding="utf-8"))
    if inputs is not None:
        cfg["inputs"] = inputs
    if output_dir is not None:
        cfg["output_dir"] = output_dir
    if output_name != "GeoPlot_Final" or "output_name" not in cfg:
        cfg["output_name"] = output_name
    if layout is not None:
        cfg["layout"] = layout
    if legend is not None:
        cfg["legend"] = legend
    if overlays is not None:
        cfg["overlays"] = overlays
    if panel_overrides is not None:
        cfg["panel_overrides"] = panel_overrides
    if group_overrides is not None:
        cfg["group_overrides"] = group_overrides
    cfg.setdefault("png_dpi", png_dpi)

    if not cfg.get("inputs") or not cfg.get("output_dir"):
        raise ValueError("必须提供 inputs（每项含 cdr_path 和 manifest_path）和 output_dir（或通过 config_path 传入）。")

    pid, env = _resolve_prog_id(prog_id)
    settings = env.get("settings") or {}
    cfg.setdefault("frame_width_cm", float(settings.get("frame_width_cm", 7.0)))
    cfg.setdefault("frame_height_cm", float(settings.get("frame_height_cm", 5.0)))
    cfg.setdefault("dot_size_cm", float(settings.get("dot_size_cm", 0.15)))
    cfg["op"] = "postprocess"
    cfg["prog_id"] = pid

    async with _COM_LOCK:
        return await asyncio.to_thread(
            run_isolated_worker,
            "corelkit_geoplot.com_workers",
            cfg,
            timeout_sec,
        )


@server.tool(annotations=ToolAnnotations(readOnlyHint=True, openWorldHint=False))
def geoplot_list_basemaps(
    query: str | None = None,
    plot_type: Literal["all", "binary", "ternary"] = "all",
    limit: int = 30,
) -> dict[str, Any]:
    """搜索本机 CorelKitData 内置的二元散点底图与三元三角底图 .cdr（只读），返回底图名及配套 .txt 的坐标范围/对数轴配置。"""
    env = discover_coreldraw()
    sel = env.get("selected") or {}
    data_dir = sel.get("corelkit_data_dir")
    if not data_dir:
        return {"data_dir": None, "scatter": [], "triangular": [], "error": "未检测到 CorelKitData 目录"}
    all_bm = list_corelkit_basemaps(data_dir)
    q = (query or "").strip().lower()

    def _filter(names: list[str], ptype: str) -> list[dict[str, Any]]:
        matched = [n for n in names if not q or q in n.lower()][:limit]
        out = []
        for n in matched:
            info = resolve_corelkit_basemap(n, plot_type=ptype, data_dir=data_dir) or {"name": n}
            out.append(info)
        return out

    return {
        "data_dir": data_dir,
        "scatter_total": len(all_bm["scatter"]),
        "triangular_total": len(all_bm["triangular"]),
        "scatter": _filter(all_bm["scatter"], "binary") if plot_type in ("all", "binary") else [],
        "triangular": _filter(all_bm["triangular"], "ternary") if plot_type in ("all", "ternary") else [],
    }


@server.tool(annotations=ToolAnnotations(readOnlyHint=False, openWorldHint=False))
async def geoplot_direct_plot(
    output_dir: str,
    output_name: str = "GeoPlot_Direct",
    manifest_paths: list[str] | None = None,
    plot_type: Literal["binary", "ternary", "ree", "trace"] | None = None,
    file_path: str | None = None,
    project_name: str | None = None,
    sheet_name: str | None = None,
    header_row: int | None = None,
    sample_col: str | None = None,
    lithology_col: str | None = None,
    group_col: str | None = None,
    symbol_col: str | None = None,
    row_min: int | None = None,
    row_max: int | None = None,
    groups: list[dict[str, Any]] | None = None,
    panels: list[dict[str, Any]] | None = None,
    standard: str | None = None,
    elements: list[str] | None = None,
    already_normalized: bool = False,
    custom_standard_values: dict[str, float] | None = None,
    panel_id: str | None = None,
    layout: dict[str, Any] | None = None,
    legend: dict[str, Any] | None = None,
    overlays: dict[str, list[dict[str, Any]]] | None = None,
    panel_overrides: dict[str, dict[str, Any]] | None = None,
    group_overrides: list[dict[str, Any]] | None = None,
    png_dpi: int = 600,
    prog_id: str | None = None,
    timeout_sec: int = 300,
) -> dict[str, Any]:
    """一键直出模式（零手动草图）：直接从 Excel/CSV（或已有 manifest_paths，支持混合多图种拼板）在隔离后台 CorelDRAW COM 中原生绘制 CorelKit 规格图框/内置底图、矢量点/折线、8200/8201 等边菱形、Arial+原生上下标、图例与质检报告，直接导出 .cdr/.pdf/.png。"""
    pid, env = _resolve_prog_id(prog_id)
    settings = env.get("settings") or {}
    sel = env.get("selected") or {}
    data_dir = sel.get("corelkit_data_dir")

    mf_list: list[str] = list(manifest_paths or [])
    prep_info: dict[str, Any] | None = None

    if not mf_list:
        if not file_path or not plot_type:
            raise ValueError("必须提供 manifest_paths，或者同时提供 file_path 与 plot_type ('binary'/'ternary'/'ree'/'trace')。")
        prep_info = geoplot_prepare_csv(
            plot_type=plot_type,
            file_path=file_path,
            output_dir=output_dir,
            project_name=project_name or output_name,
            sheet_name=sheet_name,
            header_row=header_row,
            sample_col=sample_col,
            lithology_col=lithology_col,
            group_col=group_col,
            symbol_col=symbol_col,
            row_min=row_min,
            row_max=row_max,
            groups=groups,
            panels=panels,
            standard=standard,
            elements=elements,
            already_normalized=already_normalized,
            custom_standard_values=custom_standard_values,
            panel_id=panel_id,
        )
        mf_list = [prep_info["manifest_path"]]

    # Resolve any built-in CorelKit basemaps referenced in panels or panel_overrides
    basemaps_resolved: dict[str, dict[str, Any]] = {}
    ov_map = dict(panel_overrides or {})
    for mp in mf_list:
        mf = json.loads(Path(mp).read_text(encoding="utf-8"))
        for p in mf.get("panels", []):
            p_id = p["id"]
            bm_ref = (ov_map.get(p_id) or {}).get("basemap") or p.get("basemap")
            if bm_ref:
                resolved = resolve_corelkit_basemap(str(bm_ref), plot_type=p["plot_type"], data_dir=data_dir)
                if resolved:
                    basemaps_resolved[p_id] = resolved

    payload = {
        "prog_id": pid,
        "manifest_paths": mf_list,
        "output_dir": output_dir,
        "output_name": output_name,
        "frame_width_cm": float(settings.get("frame_width_cm", 7.0)),
        "frame_height_cm": float(settings.get("frame_height_cm", 5.0)),
        "dot_size_cm": float(settings.get("dot_size_cm", 0.15)),
        "layout": layout,
        "legend": legend,
        "overlays": overlays,
        "panel_overrides": ov_map,
        "group_overrides": group_overrides or [],
        "basemaps_resolved": basemaps_resolved,
        "png_dpi": png_dpi,
    }

    async with _COM_LOCK:
        result = await asyncio.to_thread(
            run_isolated_worker,
            "corelkit_geoplot.direct_worker",
            payload,
            timeout_sec,
        )
    if prep_info:
        result["prepared"] = prep_info
    return result


def main() -> None:
    server.run(transport="stdio")


if __name__ == "__main__":
    main()
