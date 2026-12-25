"""Zero-Click Direct Native CorelDRAW COM Renderer (Way-B / Direct Mode).

Draws publication-ready CorelKit-spec geochemical plots directly inside an isolated
background CorelDRAW session with ZERO manual clicking in CorelKit:
  - Binary scatter plots (linear & log10 axes, inward major/minor ticks, optional CorelKit .cdr basemaps)
  - Ternary diagrams (equilateral triangle, inward edge ticks, optional CorelKit .cdr basemaps)
  - REE chondrite-normalized spider plots (log10 Y axis with native 10^k superscripts, polylines + markers)
  - Trace-element spider plots (custom element order, log10 Y axis, polylines + markers)
  - Multi-panel grid assembly, unified vector legend, overlays, coordinate audit CSV, and CDR/PDF/PNG export.
"""
from __future__ import annotations

import csv
import json
import math
from pathlib import Path
import shutil
import sys
import tempfile
import traceback
from typing import Any

import fitz  # PyMuPDF
import win32com.client
import win32process

from .com_workers import (
    _add_text,
    _data_to_cm_binary,
    _data_to_cm_ternary,
    _detect_frames,
    _draw_legend_symbol,
    _draw_polyline,
    _rgb,
    _ungroup_all,
)


def _draw_line(doc, layer, app, x1: float, y1: float, x2: float, y2: float,
               color: str = "#231916", width_cm: float = 0.025, name: str = ""):
    curve = doc.CreateCurve()
    sp = curve.CreateSubPath(x1, y1)
    sp.AppendLineSegment(x2, y2)
    sh = layer.CreateCurve(curve)
    sh.Fill.ApplyNoFill()
    sh.Outline.Width = width_cm
    sh.Outline.Color.CopyAssign(_rgb(app, color))
    if name:
        sh.Name = name
    return sh


def _draw_native_symbol(
    doc,
    layer,
    app,
    cx: float,
    cy: float,
    grp: dict[str, Any],
    dot_cm: float = 0.15,
    name: str = "",
):
    """Draw a CorelKit-exact native vector symbol at (cx, cy) without SVG import or aspect distortion."""
    fill_hex = grp.get("fill_hex", "#009E73")
    outline_hex = grp.get("outline_hex", "#332C2B")
    outline_cm = float(grp.get("outline_mm", 0.10)) / 10.0
    hollow = bool(grp.get("hollow", False))
    code = int(grp.get("symbol_code", 605))
    shape_code = code // 100
    rot = float(grp.get("rotate_deg", 0.0))
    if shape_code == 82 and not rot:
        rot = 45.0

    r = dot_cm / 2.0
    sh = None

    if shape_code in (1, 2, 82):  # Square or 82xx equilateral diamond
        sh = layer.CreateRectangle2(cx - r, cy - r, dot_cm, dot_cm)
    elif shape_code in (3, 4):  # Narrow diamond (CorelKit 302/403)
        rx, ry = r * 0.65, r
        pts = [(cx, cy + ry), (cx + rx, cy), (cx, cy - ry), (cx - rx, cy)]
        c = doc.CreateCurve()
        sp = c.CreateSubPath(*pts[0])
        for p in pts[1:]:
            sp.AppendLineSegment(*p)
        sp.Closed = True
        sh = layer.CreateCurve(c)
    elif shape_code in (5, 6):  # Circle
        sh = layer.CreateEllipse2(cx, cy, r)
    elif shape_code in (9, 10):  # Equilateral up-triangle
        h_tri = dot_cm * math.sqrt(3.0) / 2.0
        pts = [(cx, cy + h_tri * 2.0 / 3.0), (cx - r, cy - h_tri / 3.0), (cx + r, cy - h_tri / 3.0)]
        c = doc.CreateCurve()
        sp = c.CreateSubPath(*pts[0])
        sp.AppendLineSegment(*pts[1])
        sp.AppendLineSegment(*pts[2])
        sp.Closed = True
        sh = layer.CreateCurve(c)
    elif shape_code in (13, 14):  # Equilateral down-triangle
        h_tri = dot_cm * math.sqrt(3.0) / 2.0
        pts = [(cx, cy - h_tri * 2.0 / 3.0), (cx - r, cy + h_tri / 3.0), (cx + r, cy + h_tri / 3.0)]
        c = doc.CreateCurve()
        sp = c.CreateSubPath(*pts[0])
        sp.AppendLineSegment(*pts[1])
        sp.AppendLineSegment(*pts[2])
        sp.Closed = True
        sh = layer.CreateCurve(c)
    elif shape_code in (25, 26):  # Regular pentagon
        pts = [(cx + r * math.cos(math.radians(90 + 72 * k)), cy + r * math.sin(math.radians(90 + 72 * k))) for k in range(5)]
        c = doc.CreateCurve()
        sp = c.CreateSubPath(*pts[0])
        for p in pts[1:]:
            sp.AppendLineSegment(*p)
        sp.Closed = True
        sh = layer.CreateCurve(c)
    elif shape_code in (29, 30):  # 5-point star
        r_in = r * 0.40
        pts = []
        for k in range(10):
            ang = math.radians(90 + 36 * k)
            rad = r if k % 2 == 0 else r_in
            pts.append((cx + rad * math.cos(ang), cy + rad * math.sin(ang)))
        c = doc.CreateCurve()
        sp = c.CreateSubPath(*pts[0])
        for p in pts[1:]:
            sp.AppendLineSegment(*p)
        sp.Closed = True
        sh = layer.CreateCurve(c)
    elif shape_code in (68, 69):  # Flat-top regular hexagon (exact 1 : 0.866)
        pts = [(cx + r * math.cos(math.radians(60 * k)), cy + r * math.sin(math.radians(60 * k))) for k in range(6)]
        c = doc.CreateCurve()
        sp = c.CreateSubPath(*pts[0])
        for p in pts[1:]:
            sp.AppendLineSegment(*p)
        sp.Closed = True
        sh = layer.CreateCurve(c)
    elif shape_code in (70, 71):  # Pointy-top regular hexagon
        pts = [(cx + r * math.cos(math.radians(60 * k + 30)), cy + r * math.sin(math.radians(60 * k + 30))) for k in range(6)]
        c = doc.CreateCurve()
        sp = c.CreateSubPath(*pts[0])
        for p in pts[1:]:
            sp.AppendLineSegment(*p)
        sp.Closed = True
        sh = layer.CreateCurve(c)
    elif shape_code == 11:  # Cross X
        d = r * 0.85
        c = doc.CreateCurve()
        sp1 = c.CreateSubPath(cx - d, cy - d)
        sp1.AppendLineSegment(cx + d, cy + d)
        sp2 = c.CreateSubPath(cx - d, cy + d)
        sp2.AppendLineSegment(cx + d, cy - d)
        sh = layer.CreateCurve(c)
        hollow = True
    elif shape_code == 12:  # Plus +
        c = doc.CreateCurve()
        sp1 = c.CreateSubPath(cx - r, cy)
        sp1.AppendLineSegment(cx + r, cy)
        sp2 = c.CreateSubPath(cx, cy - r)
        sp2.AppendLineSegment(cx, cy + r)
        sh = layer.CreateCurve(c)
        hollow = True
    else:
        sh = layer.CreateEllipse2(cx, cy, r)

    if rot:
        sh.RotateEx(rot, cx, cy)
    if hollow:
        sh.Fill.ApplyNoFill()
    else:
        sh.Fill.ApplyUniformFill(_rgb(app, fill_hex))

    if outline_cm > 0:
        sh.Outline.Width = outline_cm
        sh.Outline.Color.CopyAssign(_rgb(app, outline_hex))
    elif hollow:
        sh.Outline.Width = 0.015
        sh.Outline.Color.CopyAssign(_rgb(app, fill_hex))
    else:
        sh.Outline.SetNoOutline()

    if name:
        sh.Name = name
    return sh


def _linear_ticks(vmin: float, vmax: float, step: float | None = None) -> tuple[list[float], list[float]]:
    """Compute clean major and minor linear tick positions within [vmin, vmax]."""
    span = vmax - vmin
    if span <= 0:
        return [vmin], []
    if step is None or step <= 0:
        raw = span / 5.0
        mag = 10.0 ** math.floor(math.log10(raw))
        for mult in (1.0, 2.0, 2.5, 5.0, 10.0):
            cand = mag * mult
            if span / cand <= 6.5:
                step = cand
                break
        else:
            step = mag * 10.0

    start_k = math.ceil((vmin - 1e-9) / step)
    end_k = math.floor((vmax + 1e-9) / step)
    majors = [round(k * step, 8) for k in range(start_k, end_k + 1)]
    # Minor ticks: halfway between majors
    minor_step = step / 2.0
    m_start = math.ceil((vmin - 1e-9) / minor_step)
    m_end = math.floor((vmax + 1e-9) / minor_step)
    major_set = {round(m, 6) for m in majors}
    minors = [round(k * minor_step, 8) for k in range(m_start, m_end + 1) if round(k * minor_step, 6) not in major_set]
    return majors, minors


def _log_ticks(vmin: float, vmax: float) -> tuple[list[float], list[float]]:
    """Compute decade major ticks (10^k) and intermediate minor ticks (2..9 * 10^k) in [vmin, vmax]."""
    if vmin <= 0 or vmax <= vmin:
        return [1.0, 10.0], []
    p_lo = math.floor(math.log10(vmin))
    p_hi = math.ceil(math.log10(vmax))
    majors: list[float] = []
    minors: list[float] = []
    for p in range(p_lo, p_hi + 1):
        base = 10.0 ** p
        if vmin * (1 - 1e-7) <= base <= vmax * (1 + 1e-7):
            majors.append(base)
        for m in range(2, 10):
            v = m * base
            if vmin * (1 - 1e-7) <= v <= vmax * (1 + 1e-7):
                minors.append(v)
    return majors, minors


def _fmt_tick(v: float, is_log: bool = False, use_power_label: bool = False) -> str:
    if is_log and v > 0:
        exp = math.log10(v)
        if abs(exp - round(exp)) < 1e-6:
            k = int(round(exp))
            if use_power_label or k < -2 or k > 4:
                return f"10^{{{k}}}"
            if k >= 0:
                return str(int(round(v)))
            return f"{v:.{-k}f}"
    if abs(v) < 1e-10:
        return "0"
    if abs(v - round(v)) < 1e-6:
        return str(int(round(v)))
    return f"{v:g}"


def _draw_binary_frame(doc, layer, app, tx: float, ty: float, fw: float, fh: float, ps: dict[str, Any]) -> None:
    """Draw CorelKit-spec rectangular frame (named bottom/top/left/right) + inward ticks + Arial labels."""
    _draw_line(doc, layer, app, tx, ty, tx + fw, ty, width_cm=0.025, name="bottom")
    _draw_line(doc, layer, app, tx, ty + fh, tx + fw, ty + fh, width_cm=0.025, name="top")
    _draw_line(doc, layer, app, tx, ty, tx, ty + fh, width_cm=0.025, name="left")
    _draw_line(doc, layer, app, tx + fw, ty, tx + fw, ty + fh, width_cm=0.025, name="right")

    xmin, xmax = float(ps["xmin"]), float(ps["xmax"])
    ymin, ymax = float(ps["ymin"]), float(ps["ymax"])
    x_log, y_log = bool(ps.get("x_log", False)), bool(ps.get("y_log", False))
    use_pow = bool(ps.get("log_power_labels", False))
    tick_maj = 0.12
    tick_min = 0.06

    # X-axis ticks & labels
    x_maj, x_min = _log_ticks(xmin, xmax) if x_log else _linear_ticks(xmin, xmax, ps.get("x_tick_step"))
    for xv in x_maj:
        px, _ = _data_to_cm_binary(xv, ymin, tx, ty, fw, fh, ps)
        if tx - 1e-4 <= px <= tx + fw + 1e-4:
            _draw_line(doc, layer, app, px, ty, px, ty + tick_maj, width_cm=0.018)
            lbl = _fmt_tick(xv, is_log=x_log, use_power_label=use_pow)
            t = _add_text(layer, app, lbl, px, ty - 0.23, pt_size=7.5, anchor="center", auto_chem=False)
            if abs(px - tx) < 0.15:
                t.LeftX = max(float(t.LeftX), tx - 0.04)
    for xv in x_min:
        px, _ = _data_to_cm_binary(xv, ymin, tx, ty, fw, fh, ps)
        if tx + 1e-3 < px < tx + fw - 1e-3:
            _draw_line(doc, layer, app, px, ty, px, ty + tick_min, width_cm=0.014)

    # Y-axis ticks & labels
    y_maj, y_min = _log_ticks(ymin, ymax) if y_log else _linear_ticks(ymin, ymax, ps.get("y_tick_step"))
    for yv in y_maj:
        _, py = _data_to_cm_binary(xmin, yv, tx, ty, fw, fh, ps)
        if ty - 1e-4 <= py <= ty + fh + 1e-4:
            _draw_line(doc, layer, app, tx, py, tx + tick_maj, py, width_cm=0.018)
            lbl = _fmt_tick(yv, is_log=y_log, use_power_label=use_pow)
            ly = ty + 0.04 if abs(py - ty) < 0.08 else py
            _add_text(layer, app, lbl, tx - 0.14, ly, pt_size=7.5, anchor="right", auto_chem=False)
    for yv in y_min:
        _, py = _data_to_cm_binary(xmin, yv, tx, ty, fw, fh, ps)
        if ty + 1e-3 < py < ty + fh - 1e-3:
            _draw_line(doc, layer, app, tx, py, tx + tick_min, py, width_cm=0.014)


def _draw_spider_frame(doc, layer, app, tx: float, ty: float, fw: float, fh: float, ps: dict[str, Any]) -> None:
    """Draw REE / Trace spider frame with evenly spaced element ticks and log10 Y-axis (10^k superscripts)."""
    _draw_line(doc, layer, app, tx, ty, tx + fw, ty, width_cm=0.025, name="bottom")
    _draw_line(doc, layer, app, tx, ty + fh, tx + fw, ty + fh, width_cm=0.025, name="top")
    _draw_line(doc, layer, app, tx, ty, tx, ty + fh, width_cm=0.025, name="left")
    _draw_line(doc, layer, app, tx + fw, ty, tx + fw, ty + fh, width_cm=0.025, name="right")

    elems: list[str] = list(ps.get("elements", []))
    n_el = len(elems)
    if n_el >= 1:
        pad = 0.22 if n_el > 1 else fw / 2.0
        usable_w = max(0.5, fw - 2.0 * pad)
        if n_el <= 16:
            el_font = 7.5
        elif n_el <= 22:
            el_font = 6.0
        else:
            el_font = 5.4
        for idx, el in enumerate(elems):
            px = tx + pad + (usable_w * idx / max(1, n_el - 1)) if n_el > 1 else tx + fw / 2.0
            _draw_line(doc, layer, app, px, ty, px, ty + 0.10, width_cm=0.016)
            _add_text(layer, app, el, px, ty - 0.23, pt_size=el_font, anchor="center", auto_chem=False)

    ymin, ymax = float(ps["ymin"]), float(ps["ymax"])
    use_pow = bool(ps.get("log_power_labels", True))
    y_maj, y_min = _log_ticks(ymin, ymax)
    for yv in y_maj:
        frac = (math.log10(yv) - math.log10(ymin)) / (math.log10(ymax) - math.log10(ymin))
        py = ty + frac * fh
        _draw_line(doc, layer, app, tx, py, tx + 0.12, py, width_cm=0.018)
        lbl = _fmt_tick(yv, is_log=True, use_power_label=use_pow)
        ly = ty + 0.04 if abs(py - ty) < 0.08 else py
        _add_text(layer, app, lbl, tx - 0.14, ly, pt_size=7.5, anchor="right", auto_chem=False)
    for yv in y_min:
        frac = (math.log10(yv) - math.log10(ymin)) / (math.log10(ymax) - math.log10(ymin))
        py = ty + frac * fh
        _draw_line(doc, layer, app, tx, py, tx + 0.06, py, width_cm=0.014)


def _draw_ternary_frame(doc, layer, app, tx: float, ty: float, fw: float, fh: float, ps: dict[str, Any]) -> None:
    """Draw CorelKit-spec equilateral ternary triangle (height=5cm, base=5.7735cm) with 10% inward V-prong ticks."""
    v_left = (tx, ty)
    v_right = (tx + fw, ty)
    v_top = (tx + fw / 2.0, ty + fh)

    c = doc.CreateCurve()
    sp = c.CreateSubPath(*v_left)
    sp.AppendLineSegment(*v_right)
    sp.AppendLineSegment(*v_top)
    sp.Closed = True
    sh = layer.CreateCurve(c)
    sh.Fill.ApplyNoFill()
    sh.Outline.Width = 0.025
    sh.Outline.Color.CopyAssign(_rgb(app, "#231916"))
    sh.Name = "ternary_frame"

    show_grid = bool(ps.get("show_grid", False))
    tick_len = float(ps.get("ternary_tick_cm", 0.085))
    s3_2 = math.sqrt(3.0) / 2.0

    # CorelKit native style: 9 tick marks per side (every 10%), each as an inward double-prong V
    # aligned parallel to the other two triangle edges.
    for k in range(1, 10):
        frac = k / 10.0

        # Bottom edge (left -> right): inward prongs at +60 deg (+0.5, +s3_2) and +120 deg (-0.5, +s3_2)
        bx, by = tx + fw * frac, ty
        c_b = doc.CreateCurve()
        sp_b = c_b.CreateSubPath(bx - 0.5 * tick_len, by + s3_2 * tick_len)
        sp_b.AppendLineSegment(bx, by)
        sp_b.AppendLineSegment(bx + 0.5 * tick_len, by + s3_2 * tick_len)
        sh_b = layer.CreateCurve(c_b)
        sh_b.Fill.ApplyNoFill()
        sh_b.Outline.Width = 0.015
        sh_b.Outline.Color.CopyAssign(_rgb(app, "#231916"))

        # Left edge (left -> top): inward prongs at 0 deg (+1, 0) and -60 deg (+0.5, -s3_2)
        lx, ly = tx + fw * 0.5 * frac, ty + fh * frac
        c_l = doc.CreateCurve()
        sp_l = c_l.CreateSubPath(lx + tick_len, ly)
        sp_l.AppendLineSegment(lx, ly)
        sp_l.AppendLineSegment(lx + 0.5 * tick_len, ly - s3_2 * tick_len)
        sh_l = layer.CreateCurve(c_l)
        sh_l.Fill.ApplyNoFill()
        sh_l.Outline.Width = 0.015
        sh_l.Outline.Color.CopyAssign(_rgb(app, "#231916"))

        # Right edge (right -> top): inward prongs at 180 deg (-1, 0) and -120 deg (-0.5, -s3_2)
        rx, ry = tx + fw * (1.0 - 0.5 * frac), ty + fh * frac
        c_r = doc.CreateCurve()
        sp_r = c_r.CreateSubPath(rx - tick_len, ry)
        sp_r.AppendLineSegment(rx, ry)
        sp_r.AppendLineSegment(rx - 0.5 * tick_len, ry - s3_2 * tick_len)
        sh_r = layer.CreateCurve(c_r)
        sh_r.Fill.ApplyNoFill()
        sh_r.Outline.Width = 0.015
        sh_r.Outline.Color.CopyAssign(_rgb(app, "#231916"))

        if show_grid and k % 2 == 0:
            _draw_line(doc, layer, app, lx, ly, rx, ry, color="#CCCCCC", width_cm=0.010)
            p1x, p1y = tx + fw * frac, ty
            p2x, p2y = tx + fw * (0.5 + 0.5 * frac), ty + fh * (1.0 - frac)
            _draw_line(doc, layer, app, p1x, p1y, p2x, p2y, color="#CCCCCC", width_cm=0.010)
            p3x, p3y = tx + fw * (1.0 - frac), ty
            p4x, p4y = tx + fw * 0.5 * (1.0 - frac), ty + fh * (1.0 - frac)
            _draw_line(doc, layer, app, p3x, p3y, p4x, p4y, color="#CCCCCC", width_cm=0.010)


def _import_basemap_to_panel(doc, layer, app, basemap_cdr: Path, tx: float, ty: float, fw: float, fh: float, tmp_dir: Path) -> tuple[float, float]:
    """Import a CorelKit native .cdr basemap (read-only copy) and align its frame cleanly to (tx, ty)."""
    bm_copy = tmp_dir / f"bm_{basemap_cdr.name}"
    shutil.copyfile(basemap_cdr, bm_copy)
    before_ids = {int(s.StaticID) for s in layer.Shapes}
    layer.Import(str(bm_copy), 1795, app.CreateStructImportOptions())
    new_shapes = [s for s in list(layer.Shapes) if int(s.StaticID) not in before_ids]
    if not new_shapes:
        return fw, fh

    # Ungroup once if wrapped in import group
    flat: list = []
    for s in new_shapes:
        if s.Type == 7:
            rng = s.UngroupEx()
            for j in range(1, rng.Count + 1):
                flat.append(rng.Item(j))
        else:
            flat.append(s)

    # Detect frame inside basemap to anchor exactly at (tx, ty)
    bm_frames = _detect_frames(flat, fw, fh, tol=0.6)
    if bm_frames:
        bf = bm_frames[0]
        ox, oy = bf["left"], bf["bottom"]
        actual_w, actual_h = bf["width"], bf["height"]
    else:
        ox = min(float(s.LeftX) for s in flat)
        oy = min(float(s.BottomY) for s in flat)
        actual_w = fw
        actual_h = fh

    sr = app.CreateShapeRange()
    for s in flat:
        sr.Add(s)
    sr.Move(tx - ox, ty - oy)
    return actual_w, actual_h


def _op_direct_plot(app, payload: dict[str, Any]) -> dict[str, Any]:
    """Zero-click native CorelDRAW rendering directly from manifest(s) without manual CorelKit drafting."""
    app.Optimization = True
    app.EventsEnabled = False

    manifest_paths: list[str] = payload["manifest_paths"]
    output_dir = Path(payload["output_dir"]).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    output_name = str(payload.get("output_name", "GeoPlot_Direct"))
    default_fw = float(payload.get("frame_width_cm", 7.0))
    default_fh = float(payload.get("frame_height_cm", 5.0))
    dot_cm = float(payload.get("dot_size_cm", 0.15))
    layout = payload.get("layout") or {}
    legend_cfg = payload.get("legend") or {"enabled": True, "columns": 3}
    overlays_by_panel: dict[str, list[dict[str, Any]]] = payload.get("overlays") or {}
    panel_overrides: dict[str, dict[str, Any]] = payload.get("panel_overrides") or {}
    basemaps_resolved: dict[str, dict[str, Any]] = payload.get("basemaps_resolved") or {}
    export_dpi = int(payload.get("png_dpi", 600))

    panels: list[dict[str, Any]] = []
    groups_by_id: dict[str, dict[str, Any]] = {}
    group_order: list[str] = []

    for mp in manifest_paths:
        mf = json.loads(Path(mp).read_text(encoding="utf-8"))
        for g in mf.get("groups", []):
            gid = g["id"]
            if gid not in groups_by_id:
                groups_by_id[gid] = g
                group_order.append(gid)
        for p in mf.get("panels", []):
            panels.append(dict(p))

    for g_ov in payload.get("group_overrides", []):
        gid = g_ov.get("id")
        if gid and gid in groups_by_id:
            groups_by_id[gid].update(g_ov)

    if not panels:
        raise ValueError("Manifest 中没有任何待绘制的子图 panel。")

    # Apply per-panel overrides & basemap metadata
    for p in panels:
        pid = p["id"]
        if pid in panel_overrides:
            p.update(panel_overrides[pid])
        if pid in basemaps_resolved:
            bm = basemaps_resolved[pid]
            for k in ("xmin", "xmax", "ymin", "ymax", "x_log", "y_log", "x_label", "y_label"):
                if k in bm and p.get(k) is None:
                    p[k] = bm[k]
            p["_basemap_cdr"] = bm.get("cdr_path")

    # Compute per-panel frame dimensions matching CorelKit native specs:
    # - Binary / REE / Trace: exact 7:5 (default 7.0 x 5.0 cm from Settings.txt)
    # - Ternary: CorelKit equilateral triangle with exact height = 5.0 cm (base = 5.0 / (sqrt(3)/2) = 5.7735 cm)
    panel_dims: list[tuple[float, float]] = []
    for p in panels:
        ptype = p["plot_type"]
        if ptype == "ternary":
            fh = float(p.get("frame_height_cm") or default_fh)
            fw = float(p.get("frame_width_cm") or (fh / (math.sqrt(3.0) / 2.0)))
        else:
            fw = float(p.get("frame_width_cm") or default_fw)
            fh = float(p.get("frame_height_cm") or default_fh)
        panel_dims.append((fw, fh))

    n_panels = len(panels)
    cols = int(layout.get("cols") or (1 if n_panels == 1 else (2 if n_panels <= 6 else 3)))
    rows = int(layout.get("rows") or math.ceil(n_panels / cols))
    max_fw = max(w for w, _ in panel_dims)
    max_fh = max(h for _, h in panel_dims)

    margin_left = float(layout.get("margin_left_cm", 1.65))
    margin_right = float(layout.get("margin_right_cm", 0.90))
    margin_top = float(layout.get("margin_top_cm", 0.85))
    legend_enabled = bool(legend_cfg.get("enabled", True))
    n_leg_cols = max(1, int(legend_cfg.get("columns", 3)))
    n_leg_rows = math.ceil(max(1, len(group_order)) / n_leg_cols)
    legend_h = (0.45 * n_leg_rows + 0.85) if legend_enabled else 0.4
    margin_bottom = float(layout.get("margin_bottom_cm", legend_h + 1.00))
    gap_x = float(layout.get("gap_x_cm", 1.95))
    gap_y = float(layout.get("gap_y_cm", 1.35))

    page_w = margin_left + cols * max_fw + (cols - 1) * gap_x + margin_right
    page_h = margin_bottom + rows * max_fh + (rows - 1) * gap_y + margin_top

    doc = app.CreateDocument()
    doc.Unit = 4  # cm
    doc.BeginCommandGroup("CorelKitGeoPlotDirect")

    with tempfile.TemporaryDirectory(prefix="gp-direct-") as tmp:
        tmp_dir = Path(tmp)
        try:
            page = doc.ActivePage
            page.SetSize(page_w, page_h)

            axes_layer = doc.ActiveLayer
            axes_layer.Name = "Axes (CorelKit)"
            boundaries_layer = page.CreateLayer("Boundaries")
            samples_layer = page.CreateLayer("Samples")
            legend_layer = page.CreateLayer("Legend")
            boundaries_layer.MoveAbove(axes_layer)
            samples_layer.MoveAbove(boundaries_layer)
            legend_layer.MoveAbove(samples_layer)

            audit_rows: list[dict[str, Any]] = []
            panel_summaries: list[dict[str, Any]] = []

            for p_idx, (ps, (fw, fh)) in enumerate(zip(panels, panel_dims)):
                pid = ps["id"]
                ptype = ps["plot_type"]
                r_idx = p_idx // cols
                c_idx = p_idx % cols
                # Center narrower panels (e.g. 5.7735 cm ternary) horizontally inside the column cell
                tx = margin_left + c_idx * (max_fw + gap_x) + (max_fw - fw) / 2.0
                ty = page_h - margin_top - (r_idx + 1) * max_fh - r_idx * gap_y

                # 1. Draw frame or import CorelKit built-in basemap .cdr
                has_basemap = bool(ps.get("_basemap_cdr"))
                if has_basemap:
                    fw, fh = _import_basemap_to_panel(doc, boundaries_layer, app, Path(ps["_basemap_cdr"]), tx, ty, fw, fh, tmp_dir)
                elif ptype == "binary":
                    _draw_binary_frame(doc, axes_layer, app, tx, ty, fw, fh, ps)
                elif ptype == "ternary":
                    _draw_ternary_frame(doc, axes_layer, app, tx, ty, fw, fh, ps)
                elif ptype in ("ree", "trace"):
                    _draw_spider_frame(doc, axes_layer, app, tx, ty, fw, fh, ps)

                # 2. Axis / apex titles (skip if basemap already carries full labels unless explicitly overridden)
                if not has_basemap or pid in panel_overrides:
                    if ptype in ("binary", "ree", "trace"):
                        x_label = ps.get("x_label")
                        y_label = ps.get("y_label")
                        if ptype == "ree" and not y_label:
                            y_label = "Sample / Chondrite"
                        elif ptype == "trace" and not y_label:
                            y_label = "Sample / Primitive Mantle"
                        if x_label:
                            t_x = _add_text(axes_layer, app, str(x_label), tx + fw / 2.0, ty - 0.68, pt_size=8.5, bold=True, anchor="center")
                            t_x.Name = f"{pid}_X_title"
                        if y_label:
                            t_y = _add_text(axes_layer, app, str(y_label), tx - 0.92, ty + fh / 2.0, pt_size=8.5, bold=True, anchor="center", angle=90.0)
                            t_y.Name = f"{pid}_Y_title"
                    elif ptype == "ternary":
                        if ps.get("left_label"):
                            _add_text(axes_layer, app, str(ps["left_label"]), tx - 0.14, ty - 0.25, pt_size=8.5, bold=True, anchor="right")
                        if ps.get("right_label"):
                            _add_text(axes_layer, app, str(ps["right_label"]), tx + fw + 0.14, ty - 0.25, pt_size=8.5, bold=True, anchor="left")
                        if ps.get("top_label"):
                            _add_text(axes_layer, app, str(ps["top_label"]), tx + fw / 2.0, ty + fh + 0.28, pt_size=8.5, bold=True, anchor="center")

                # Panel tag (A, B, C...)
                corner_tag = ps.get("panel_tag") or (chr(65 + p_idx) if n_panels > 1 else "")
                if corner_tag:
                    _add_text(boundaries_layer, app, str(corner_tag), tx + 0.22, ty + fh - 0.26, pt_size=10.5, bold=True, anchor="left", auto_chem=False)

                # 3. Plot native sample markers & spider curves sorted by Z-order
                samples = list(ps.get("samples", []))
                samples.sort(key=lambda s: int(groups_by_id.get(s["group_id"], {}).get("z_order", 1)))

                plotted_dots = 0
                plotted_curves = 0
                skipped_oob = 0
                max_err = 0.0
                clip_oob = bool(ps.get("clip_out_of_bounds", True))

                if ptype == "binary":
                    xmin, xmax = float(ps["xmin"]), float(ps["xmax"])
                    ymin, ymax = float(ps["ymin"]), float(ps["ymax"])
                    for rec in samples:
                        xv, yv = float(rec["x"]), float(rec["y"])
                        if clip_oob and not (xmin <= xv <= xmax and ymin <= yv <= ymax):
                            skipped_oob += 1
                            continue
                        cx, cy = _data_to_cm_binary(xv, yv, tx, ty, fw, fh, ps)
                        grp = dict(groups_by_id.get(rec["group_id"], {}))
                        if "symbol_code" in rec:
                            grp["symbol_code"] = rec["symbol_code"]
                        if "rotate_deg" in rec and rec["rotate_deg"]:
                            grp["rotate_deg"] = float(rec["rotate_deg"])
                        if "hollow" in rec:
                            grp["hollow"] = bool(rec["hollow"])
                        sh = _draw_native_symbol(
                            doc, samples_layer, app, cx, cy, grp, dot_cm=dot_cm,
                            name=f"{rec['name']},{xv:g},{yv:g}",
                        )
                        err = math.hypot(float(sh.CenterX) - cx, float(sh.CenterY) - cy)
                        max_err = max(max_err, err)
                        plotted_dots += 1
                        audit_rows.append({
                            "panel": pid, "sample": rec["name"], "group": rec["group_id"],
                            "symbol_code": grp.get("symbol_code", ""), "rotate_deg": grp.get("rotate_deg", 0),
                            "actual_x_cm": round(float(sh.CenterX), 5), "actual_y_cm": round(float(sh.CenterY), 5),
                            "pos_err_cm": round(err, 6),
                        })

                elif ptype == "ternary":
                    for rec in samples:
                        cx, cy = _data_to_cm_ternary(rec["frac_left"], rec["frac_right"], rec["frac_top"], tx, ty, fw, fh)
                        grp = dict(groups_by_id.get(rec["group_id"], {}))
                        if "symbol_code" in rec:
                            grp["symbol_code"] = rec["symbol_code"]
                        if "rotate_deg" in rec and rec["rotate_deg"]:
                            grp["rotate_deg"] = float(rec["rotate_deg"])
                        if "hollow" in rec:
                            grp["hollow"] = bool(rec["hollow"])
                        sh = _draw_native_symbol(
                            doc, samples_layer, app, cx, cy, grp, dot_cm=dot_cm,
                            name=f"{rec['name']},{rec['left']:g},{rec['right']:g},{rec['top_bottom']:g}",
                        )
                        err = math.hypot(float(sh.CenterX) - cx, float(sh.CenterY) - cy)
                        max_err = max(max_err, err)
                        plotted_dots += 1
                        audit_rows.append({
                            "panel": pid, "sample": rec["name"], "group": rec["group_id"],
                            "symbol_code": grp.get("symbol_code", ""), "rotate_deg": grp.get("rotate_deg", 0),
                            "actual_x_cm": round(float(sh.CenterX), 5), "actual_y_cm": round(float(sh.CenterY), 5),
                            "pos_err_cm": round(err, 6),
                        })

                elif ptype in ("ree", "trace"):
                    elems = list(ps.get("elements", []))
                    n_el = len(elems)
                    pad = 0.22 if n_el > 1 else fw / 2.0
                    usable_w = max(0.5, fw - 2.0 * pad)
                    ymin, ymax = float(ps["ymin"]), float(ps["ymax"])
                    lmin, lmax = math.log10(ymin), math.log10(ymax)
                    show_markers = bool(ps.get("show_markers", True))
                    show_lines = bool(ps.get("show_lines", True))
                    spider_dot_cm = float(ps.get("spider_dot_cm", dot_cm * 0.72))

                    for rec in samples:
                        grp = dict(groups_by_id.get(rec["group_id"], {}))
                        if "symbol_code" in rec:
                            grp["symbol_code"] = rec["symbol_code"]
                        if "rotate_deg" in rec and rec["rotate_deg"]:
                            grp["rotate_deg"] = float(rec["rotate_deg"])
                        if "hollow" in rec:
                            grp["hollow"] = bool(rec["hollow"])

                        vals_map = rec.get("values", {})
                        seg_pts: list[tuple[float, float]] = []
                        valid_pts: list[tuple[str, float, float, float]] = []

                        for idx, el in enumerate(elems):
                            v = vals_map.get(el)
                            if v is None or v <= 0 or (clip_oob and not (ymin <= v <= ymax)):
                                if show_lines and len(seg_pts) >= 2:
                                    csh = _draw_polyline(
                                        doc, samples_layer, app, seg_pts,
                                        stroke_hex=grp.get("line_hex", grp.get("fill_hex", "#009E73")),
                                        width_cm=float(grp.get("line_mm", 0.14)) / 10.0,
                                        dashed=bool(grp.get("line_dashed", False)),
                                    )
                                    csh.Name = rec["name"]
                                    plotted_curves += 1
                                seg_pts = []
                                continue
                            px = tx + pad + (usable_w * idx / max(1, n_el - 1)) if n_el > 1 else tx + fw / 2.0
                            py = ty + fh * (math.log10(v) - lmin) / (lmax - lmin)
                            seg_pts.append((px, py))
                            valid_pts.append((el, v, px, py))

                        if show_lines and len(seg_pts) >= 2:
                            csh = _draw_polyline(
                                doc, samples_layer, app, seg_pts,
                                stroke_hex=grp.get("line_hex", grp.get("fill_hex", "#009E73")),
                                width_cm=float(grp.get("line_mm", 0.14)) / 10.0,
                                dashed=bool(grp.get("line_dashed", False)),
                            )
                            csh.Name = rec["name"]
                            plotted_curves += 1

                        if show_markers:
                            for el, v, px, py in valid_pts:
                                _draw_native_symbol(
                                    doc, samples_layer, app, px, py, grp, dot_cm=spider_dot_cm,
                                    name=f"{rec['name']},{el},{v:g}",
                                )
                                plotted_dots += 1

                # 4. Overlays (hline / vline / polyline / text)
                for ov in overlays_by_panel.get(pid, []):
                    kind = ov.get("kind")
                    if kind == "hline" and ptype in ("binary", "ree", "trace"):
                        yv = float(ov["y"])
                        if ptype in ("ree", "trace"):
                            y_cm = ty + fh * (math.log10(yv) - math.log10(float(ps["ymin"]))) / (math.log10(float(ps["ymax"])) - math.log10(float(ps["ymin"])))
                        else:
                            _, y_cm = _data_to_cm_binary(float(ps["xmin"]), yv, tx, ty, fw, fh, ps)
                        if ty <= y_cm <= ty + fh:
                            _draw_polyline(
                                doc, boundaries_layer, app, [(tx, y_cm), (tx + fw, y_cm)],
                                stroke_hex=ov.get("color", "#231916"),
                                width_cm=float(ov.get("width_mm", 0.18)) / 10.0,
                                dashed=bool(ov.get("dashed", True)),
                            )
                    elif kind == "vline" and ptype == "binary":
                        xv = float(ov["x"])
                        x_cm, _ = _data_to_cm_binary(xv, float(ps["ymin"]), tx, ty, fw, fh, ps)
                        if tx <= x_cm <= tx + fw:
                            _draw_polyline(
                                doc, boundaries_layer, app, [(x_cm, ty), (x_cm, ty + fh)],
                                stroke_hex=ov.get("color", "#231916"),
                                width_cm=float(ov.get("width_mm", 0.18)) / 10.0,
                                dashed=bool(ov.get("dashed", True)),
                            )
                    elif kind == "polyline" and ptype == "binary":
                        pts_cm = [_data_to_cm_binary(float(px), float(py), tx, ty, fw, fh, ps) for px, py in ov["points"]]
                        if len(pts_cm) >= 2:
                            _draw_polyline(
                                doc, boundaries_layer, app, pts_cm,
                                stroke_hex=ov.get("color", "#231916"),
                                width_cm=float(ov.get("width_mm", 0.20)) / 10.0,
                                dashed=bool(ov.get("dashed", False)),
                                arrow_end=bool(ov.get("arrow_end", False)),
                            )
                    elif kind == "text":
                        if "x" in ov and "y" in ov and ptype == "binary":
                            lx, ly = _data_to_cm_binary(float(ov["x"]), float(ov["y"]), tx, ty, fw, fh, ps)
                        else:
                            lx = tx + float(ov.get("rel_x", 0.5)) * fw
                            ly = ty + float(ov.get("rel_y", 0.5)) * fh
                        _add_text(
                            boundaries_layer, app, str(ov["text"]), lx, ly,
                            pt_size=float(ov.get("pt_size", 7.5)),
                            bold=bool(ov.get("bold", False)),
                            italic=bool(ov.get("italic", False)),
                            color=ov.get("color", "#231916"),
                            anchor=ov.get("anchor", "left"),
                        )

                panel_summaries.append({
                    "id": pid,
                    "plot_type": ptype,
                    "basemap": ps.get("basemap") or None,
                    "plotted_dots": plotted_dots,
                    "plotted_curves": plotted_curves,
                    "skipped_out_of_bounds": skipped_oob,
                    "max_pos_err_cm": round(max_err, 6),
                    "origin_cm": [round(tx, 3), round(ty, 3)],
                })

            # 5. Unified Legend
            if legend_enabled and group_order:
                is_spider_any = any(p["plot_type"] in ("ree", "trace") for p in panels)
                leg_col_w = (page_w - margin_left - margin_right) / n_leg_cols
                leg_top_y = legend_h - 0.35
                for gi, gid in enumerate(group_order):
                    grp = groups_by_id[gid]
                    r_i = gi // n_leg_cols
                    c_i = gi % n_leg_cols
                    sx = margin_left + c_i * leg_col_w + 0.25
                    sy = leg_top_y - r_i * 0.45
                    _draw_legend_symbol(doc, legend_layer, app, sx, sy, grp, dot_cm=dot_cm, is_spider=is_spider_any)
                    _add_text(legend_layer, app, str(grp.get("label", gid)), sx + 0.35, sy, pt_size=8.0, anchor="left")

            doc.EndCommandGroup()
            app.Optimization = False
            app.EventsEnabled = True

            # 6. Export CDR, PDF, PNG, and audit CSV
            final_cdr = output_dir / f"{output_name}.cdr"
            final_pdf = output_dir / f"{output_name}.pdf"
            final_png = output_dir / f"{output_name}.png"
            audit_csv = output_dir / f"{output_name}_audit.csv"

            doc.SaveAs(str(final_cdr), app.CreateStructSaveAsOptions())
            doc.PublishToPDF(str(final_pdf))
            doc.Close()

            pdf_doc = fitz.open(str(final_pdf))
            try:
                pix = pdf_doc[0].get_pixmap(dpi=export_dpi, alpha=False)
                pix.save(str(final_png))
            finally:
                pdf_doc.close()

            if audit_rows:
                with audit_csv.open("w", encoding="utf-8-sig", newline="") as f_out:
                    writer = csv.DictWriter(f_out, fieldnames=list(audit_rows[0].keys()))
                    writer.writeheader()
                    writer.writerows(audit_rows)

            return {
                "mode": "direct_native_com",
                "cdr_path": str(final_cdr),
                "pdf_path": str(final_pdf),
                "png_path": str(final_png),
                "audit_csv_path": str(audit_csv) if audit_rows else None,
                "page_cm": [round(page_w, 3), round(page_h, 3)],
                "panels": panel_summaries,
                "total_audited_points": len(audit_rows),
            }
        except Exception:
            try:
                doc.EndCommandGroup()
            except Exception:
                pass
            try:
                doc.Close()
            except Exception:
                pass
            raise


def main() -> None:
    in_path = Path(sys.argv[1])
    out_path = Path(sys.argv[2])
    payload = json.loads(in_path.read_text(encoding="utf-8"))
    prog_id = payload.get("prog_id", "CorelDRAW.Application")

    corel_pid: int | None = None
    app = None
    try:
        app = win32com.client.DispatchEx(prog_id)
        try:
            _, corel_pid = win32process.GetWindowThreadProcessId(app.AppWindow.Handle)
            corel_pid = int(corel_pid)
        except Exception:
            corel_pid = None

        data = _op_direct_plot(app, payload)
        out_path.write_text(json.dumps({"data": data, "corel_pid": corel_pid}, ensure_ascii=False), encoding="utf-8")
    except Exception as exc:
        out_path.write_text(
            json.dumps(
                {"error": f"{type(exc).__name__}: {exc}\n{traceback.format_exc()}", "corel_pid": corel_pid},
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
    finally:
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass


if __name__ == "__main__":
    main()
