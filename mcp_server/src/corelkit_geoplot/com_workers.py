"""Isolated CorelDRAW COM workers for probe, palette extraction, draft inspection, and Phase 2 post-processing.

Executed strictly inside a private non-input Windows Desktop via `isolation.run_isolated_worker`.
"""
from __future__ import annotations

import csv
import json
import math
from pathlib import Path
import re
import shutil
import sys
import tempfile
import traceback
from typing import Any

import fitz  # PyMuPDF
import win32com.client
import win32process

from .typography import CDR_POS_SUPERSCRIPT, apply_text_style_com


# CorelDRAW Shape Type constants
CDR_RECTANGLE = 1
CDR_ELLIPSE = 2
CDR_CURVE = 3
CDR_POLYGON = 4
CDR_TEXT = 6
CDR_GROUP = 7


def _rgb(app, hex_color: str):
    h = hex_color.lstrip("#")
    return app.CreateRGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _color_to_hex(color_obj) -> str | None:
    try:
        dup = color_obj.GetCopy()
        dup.ConvertToRGB()
        return f"#{int(dup.RGBRed):02X}{int(dup.RGBGreen):02X}{int(dup.RGBBlue):02X}"
    except Exception:
        return None


def _iter_leaf_shapes(shapes):
    """Recursively yield all non-group shapes (or top-level shapes when ungrouped)."""
    for s in shapes:
        if s.Type == CDR_GROUP:
            for sub in _iter_leaf_shapes(s.Shapes):
                yield sub
        else:
            yield s


def _ungroup_all(layer) -> None:
    """Safely ungroup top-level CorelKit groups so individual dots/ticks can be styled."""
    for _ in range(5):
        groups = [s for s in layer.Shapes if s.Type == CDR_GROUP]
        if not groups:
            break
        for g in groups:
            try:
                g.Ungroup()
            except Exception:
                pass


def _is_frame_rect(shape, exp_w: float, exp_h: float, tol: float = 0.35) -> bool:
    """Check if a shape is a CorelKit rectangular plot frame (~7x5 cm by default)."""
    if shape.Type not in (CDR_RECTANGLE, CDR_CURVE, CDR_POLYGON):
        return False
    w, h = float(shape.SizeWidth), float(shape.SizeHeight)
    return abs(w - exp_w) <= tol and abs(h - exp_h) <= tol


def _is_ternary_frame(shape, min_size: float = 3.0) -> bool:
    """Detect equilateral ternary triangle frame (width ~ W, height ~ W * sqrt(3)/2)."""
    if shape.Type not in (CDR_CURVE, CDR_POLYGON):
        return False
    w, h = float(shape.SizeWidth), float(shape.SizeHeight)
    if w < min_size or h < min_size * 0.7:
        return False
    ratio = h / w if w > 0 else 0
    if not (0.80 <= ratio <= 0.93):
        return False
    # Triangle should have no fill (or transparent) and 3-4 segments
    try:
        if shape.Type == CDR_CURVE and shape.Curve.SubPaths.Count >= 1:
            n_segs = shape.Curve.SubPaths.Item(1).Segments.Count
            return 3 <= n_segs <= 4
    except Exception:
        pass
    return shape.Type == CDR_POLYGON


def _parse_dot_name(name: str) -> tuple[str, list[float]] | None:
    """Parse CorelKit dot object name like 'ZD23-39,17.86,11.70' or '1ZD23-39,55.2,100'."""
    if "," not in name:
        return None
    parts = [p.strip() for p in name.split(",")]
    if len(parts) < 2:
        return None
    nums: list[float] = []
    for p in parts[1:]:
        try:
            nums.append(float(p))
        except ValueError:
            pass
    return (parts[0], nums)


def _match_sample(raw_prefix: str, lookup: dict[str, dict[str, Any]]) -> dict[str, Any] | None:
    """Match CorelKit dot name prefix (may have leading No. digits like '1ZD23-39') to manifest sample."""
    if raw_prefix in lookup:
        return lookup[raw_prefix]
    for cand_name, rec in lookup.items():
        if raw_prefix.endswith(cand_name):
            lead = raw_prefix[: -len(cand_name)]
            if lead.isdigit():
                return rec
    return None


def _draw_polyline(doc, layer, app, pts_cm, stroke_hex="#231916", width_cm=0.02, dashed=False, arrow_end=False):
    curve = doc.CreateCurve()
    sp = curve.CreateSubPath(pts_cm[0][0], pts_cm[0][1])
    for x, y in pts_cm[1:]:
        sp.AppendLineSegment(x, y)
    sh = layer.CreateCurve(curve)
    sh.Fill.ApplyNoFill()
    sh.Outline.Width = width_cm
    sh.Outline.Color.CopyAssign(_rgb(app, stroke_hex))
    if dashed:
        try:
            sh.Outline.Style = app.OutlineStyles.Item(2)
        except Exception:
            pass
    if arrow_end and len(pts_cm) >= 2:
        x1, y1 = pts_cm[-2]
        x2, y2 = pts_cm[-1]
        ang = math.atan2(y2 - y1, x2 - x1)
        alen, aw = 0.14, 0.055
        bx, by = x2 - alen * math.cos(ang), y2 - alen * math.sin(ang)
        nx, ny = -math.sin(ang) * aw, math.cos(ang) * aw
        ac = doc.CreateCurve()
        asp = ac.CreateSubPath(x2, y2)
        asp.AppendLineSegment(bx + nx, by + ny)
        asp.AppendLineSegment(bx - nx, by - ny)
        asp.Closed = True
        ash = layer.CreateCurve(ac)
        ash.Fill.ApplyUniformFill(_rgb(app, stroke_hex))
        ash.Outline.SetNoOutline()
    return sh


def _draw_legend_symbol(doc, layer, app, cx: float, cy: float, grp: dict[str, Any], dot_cm: float = 0.15, is_spider: bool = False):
    """Draw a vector legend swatch matching the exact group style (square, rot45 diamond, 6900 hexagon, triangle, circle, or spider line)."""
    fill_hex = grp.get("fill_hex", "#009E73")
    outline_hex = grp.get("outline_hex", "#332C2B")
    outline_cm = float(grp.get("outline_mm", 0.10)) / 10.0
    hollow = bool(grp.get("hollow", False))
    code = int(grp.get("symbol_code", 605))
    shape_code = code // 100
    rot = float(grp.get("rotate_deg", 0.0))

    if is_spider:
        line_hex = grp.get("line_hex", fill_hex)
        line_cm = float(grp.get("line_mm", 0.15)) / 10.0
        _draw_polyline(
            doc, layer, app, [(cx - 0.22, cy), (cx + 0.22, cy)],
            stroke_hex=line_hex, width_cm=line_cm, dashed=bool(grp.get("line_dashed", False))
        )

    sh = None
    if shape_code in (1, 2, 82):  # Square (and 82xx / rot45 equilateral diamond)
        sh = layer.CreateRectangle2(cx - dot_cm / 2, cy - dot_cm / 2, dot_cm, dot_cm)
        if shape_code == 82 and not rot:
            rot = 45.0
    elif shape_code in (5, 6):  # Circle
        sh = layer.CreateEllipse2(cx, cy, dot_cm / 2)
    elif shape_code in (9, 10):  # Up triangle
        r = dot_cm / 2
        pts = [(cx, cy + r), (cx - dot_cm / 2, cy - r), (cx + dot_cm / 2, cy - r)]
        c = doc.CreateCurve()
        sp = c.CreateSubPath(*pts[0])
        sp.AppendLineSegment(*pts[1])
        sp.AppendLineSegment(*pts[2])
        sp.Closed = True
        sh = layer.CreateCurve(c)
    elif shape_code in (13, 14):  # Down triangle
        r = dot_cm / 2
        pts = [(cx, cy - r), (cx - dot_cm / 2, cy + r), (cx + dot_cm / 2, cy + r)]
        c = doc.CreateCurve()
        sp = c.CreateSubPath(*pts[0])
        sp.AppendLineSegment(*pts[1])
        sp.AppendLineSegment(*pts[2])
        sp.Closed = True
        sh = layer.CreateCurve(c)
    elif shape_code in (68, 69):  # Flat-top regular hexagon
        r = dot_cm / 2
        pts = [(cx + r * math.cos(math.radians(60 * k)), cy + r * math.sin(math.radians(60 * k))) for k in range(6)]
        c = doc.CreateCurve()
        sp = c.CreateSubPath(*pts[0])
        for p in pts[1:]:
            sp.AppendLineSegment(*p)
        sp.Closed = True
        sh = layer.CreateCurve(c)
    elif shape_code in (70, 71):  # Pointy-top regular hexagon
        r = dot_cm / 2
        pts = [(cx + r * math.cos(math.radians(60 * k + 30)), cy + r * math.sin(math.radians(60 * k + 30))) for k in range(6)]
        c = doc.CreateCurve()
        sp = c.CreateSubPath(*pts[0])
        for p in pts[1:]:
            sp.AppendLineSegment(*p)
        sp.Closed = True
        sh = layer.CreateCurve(c)
    else:  # Default circle fallback
        sh = layer.CreateEllipse2(cx, cy, dot_cm / 2)

    if rot:
        sh.RotateEx(rot, cx, cy)
    if hollow:
        sh.Fill.ApplyNoFill()
    else:
        sh.Fill.ApplyUniformFill(_rgb(app, fill_hex))
    if outline_cm > 0:
        sh.Outline.Width = outline_cm
        sh.Outline.Color.CopyAssign(_rgb(app, outline_hex))
    else:
        sh.Outline.SetNoOutline()
    return sh


def _add_text(layer, app, markup_text: str, x: float, y: float, pt_size: float = 8.5,
              bold: bool = False, italic: bool = False, color: str = "#231916",
              anchor: str = "left", angle: float = 0.0, auto_chem: bool = True):
    t = layer.CreateArtisticText(0, 0, "X")
    apply_text_style_com(
        t, markup_text, font="Arial", cjk_font="Microsoft YaHei",
        pt_size=pt_size, bold=bold, italic=italic, color_rgb=_rgb(app, color), auto_chem=auto_chem
    )
    if angle:
        t.Rotate(angle)
    t.CenterY = y
    if anchor == "center":
        t.CenterX = x
    elif anchor == "right":
        t.RightX = x
    else:
        t.LeftX = x
    return t


def _op_probe(app, payload: dict[str, Any]) -> dict[str, Any]:
    return {
        "connected": True,
        "version": str(getattr(app, "Version", "")),
        "version_major": int(getattr(app, "VersionMajor", 0)),
        "visible": bool(getattr(app, "Visible", False)),
    }


def _op_extract_palette(app, payload: dict[str, Any]) -> dict[str, Any]:
    cdr_path = Path(payload["cdr_path"]).resolve()
    with tempfile.TemporaryDirectory(prefix="gp-pal-") as tmp:
        work_cdr = Path(tmp) / cdr_path.name
        shutil.copyfile(cdr_path, work_cdr)
        doc = app.OpenDocument(str(work_cdr))
        try:
            doc.Unit = 4  # cm
            texts: list[dict[str, Any]] = []
            symbols: list[dict[str, Any]] = []
            for page in doc.Pages:
                for layer in page.Layers:
                    if not layer.Visible:
                        continue
                    for sh in _iter_leaf_shapes(layer.Shapes):
                        if sh.Type == CDR_TEXT:
                            txt = str(sh.Text.Story.Text).strip()
                            if txt:
                                texts.append({
                                    "text": txt,
                                    "cx": round(float(sh.CenterX), 4),
                                    "cy": round(float(sh.CenterY), 4),
                                    "font": str(sh.Text.Story.Font),
                                    "size": round(float(sh.Text.Story.Size), 2),
                                })
                        elif sh.Type in (CDR_RECTANGLE, CDR_ELLIPSE, CDR_CURVE, CDR_POLYGON):
                            w, h = float(sh.SizeWidth), float(sh.SizeHeight)
                            # Small marker-like shapes (< 1.5 cm)
                            if 0.04 <= w <= 1.5 and 0.04 <= h <= 1.5:
                                fill_hex = None
                                hollow = True
                                try:
                                    if sh.Fill.Type == 1:  # Uniform fill
                                        fill_hex = _color_to_hex(sh.Fill.UniformColor)
                                        hollow = False
                                except Exception:
                                    pass
                                outline_hex = None
                                outline_mm = 0.0
                                try:
                                    if sh.Outline.Type != 0:
                                        outline_hex = _color_to_hex(sh.Outline.Color)
                                        outline_mm = round(float(sh.Outline.Width) * 10.0, 3)
                                except Exception:
                                    pass
                                symbols.append({
                                    "name": str(sh.Name),
                                    "type": int(sh.Type),
                                    "cx": round(float(sh.CenterX), 4),
                                    "cy": round(float(sh.CenterY), 4),
                                    "w_cm": round(w, 4),
                                    "h_cm": round(h, 4),
                                    "fill_hex": fill_hex,
                                    "hollow": hollow,
                                    "outline_hex": outline_hex,
                                    "outline_mm": outline_mm,
                                })

            # Associate each symbol with its nearest text label on roughly the same row
            entries = []
            for sym in symbols:
                best_txt = None
                best_dist = 999.0
                for tx in texts:
                    dy = abs(tx["cy"] - sym["cy"])
                    dx = tx["cx"] - sym["cx"]
                    if dy < 0.6 and -1.0 <= dx <= 8.0:
                        d = math.hypot(dx * 0.25, dy)
                        if d < best_dist:
                            best_dist = d
                            best_txt = tx["text"]
                entries.append({**sym, "nearest_label": best_txt})

            entries.sort(key=lambda e: (-e["cy"], e["cx"]))
            result = {
                "source_cdr": str(cdr_path),
                "symbol_count": len(entries),
                "text_count": len(texts),
                "entries": entries,
                "texts": texts,
            }
            out_json = payload.get("output_json")
            if out_json:
                out_p = Path(out_json).expanduser().resolve()
                out_p.parent.mkdir(parents=True, exist_ok=True)
                out_p.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
                result["saved_json"] = str(out_p)
            return result
        finally:
            doc.Close()


def _detect_frames(shapes: list, exp_w: float, exp_h: float, tol: float = 0.35) -> list[dict[str, Any]]:
    """Detect CorelKit plot frames:
    1) Native 4-line CorelKit frames (line named 'bottom' of width ~exp_w + optional 'left' of height ~exp_h)
    2) Closed rectangular frames (~exp_w x exp_h)
    3) Equilateral ternary triangle frames (closed triangle or 3-segment base line)
    """
    frames: list[dict[str, Any]] = []

    def _add_unique(entry: dict[str, Any]) -> None:
        if not any(abs(entry["left"] - u["left"]) < 0.2 and abs(entry["bottom"] - u["bottom"]) < 0.2 for u in frames):
            frames.append(entry)

    # 1. Native CorelKit 4-line frames ('bottom' + 'left')
    lefts = [s for s in shapes if str(s.Name).strip().lower() == "left" and abs(float(s.SizeHeight) - exp_h) <= tol]
    for sh in shapes:
        if str(sh.Name).strip().lower() == "bottom" and abs(float(sh.SizeWidth) - exp_w) <= tol:
            fl = float(sh.LeftX)
            fb = float(sh.CenterY)
            fw = float(sh.SizeWidth)
            fh = exp_h
            for lf in lefts:
                if abs(float(lf.CenterX) - fl) <= 0.2 and abs(float(lf.BottomY) - fb) <= 0.2:
                    fh = float(lf.SizeHeight)
                    break
            _add_unique({
                "kind": "rect", "shape": sh, "left": fl, "bottom": fb,
                "width": fw, "height": fh, "name": str(sh.Name),
                "members": [], "dots": [], "curves": [], "texts": [],
            })

    # 2. Closed rectangular frames (e.g. basemaps or custom templates)
    for sh in shapes:
        if _is_frame_rect(sh, exp_w, exp_h, tol=tol):
            _add_unique({
                "kind": "rect", "shape": sh,
                "left": float(sh.LeftX), "bottom": float(sh.BottomY),
                "width": float(sh.SizeWidth), "height": float(sh.SizeHeight),
                "name": str(sh.Name),
                "members": [], "dots": [], "curves": [], "texts": [],
            })

    # 3. Equilateral ternary triangles
    for sh in shapes:
        if _is_ternary_frame(sh):
            _add_unique({
                "kind": "triangle", "shape": sh,
                "left": float(sh.LeftX), "bottom": float(sh.BottomY),
                "width": float(sh.SizeWidth), "height": float(sh.SizeHeight),
                "name": str(sh.Name),
                "members": [], "dots": [], "curves": [], "texts": [],
            })

    return frames


def _op_inspect_draft(app, payload: dict[str, Any]) -> dict[str, Any]:
    cdr_path = Path(payload["cdr_path"]).resolve()
    exp_w = float(payload.get("frame_width_cm", 7.0))
    exp_h = float(payload.get("frame_height_cm", 5.0))
    with tempfile.TemporaryDirectory(prefix="gp-insp-") as tmp:
        work_cdr = Path(tmp) / cdr_path.name
        shutil.copyfile(cdr_path, work_cdr)
        doc = app.OpenDocument(str(work_cdr))
        try:
            doc.Unit = 4  # cm
            all_leaf: list = []
            for page in doc.Pages:
                for layer in page.Layers:
                    all_leaf.extend(list(_iter_leaf_shapes(layer.Shapes)))

            uniq_frames = _detect_frames(all_leaf, exp_w, exp_h)
            dots = []
            curves = []
            texts = []
            for sh in all_leaf:
                if sh.Type == CDR_TEXT:
                    texts.append({
                        "name": str(sh.Name),
                        "text": str(sh.Text.Story.Text).strip(),
                        "cx": round(float(sh.CenterX), 3),
                        "cy": round(float(sh.CenterY), 3),
                        "font": str(sh.Text.Story.Font),
                    })
                    continue
                parsed = _parse_dot_name(str(sh.Name))
                w, h = float(sh.SizeWidth), float(sh.SizeHeight)
                if parsed and w <= 0.65 and h <= 0.65:
                    dots.append({
                        "name": str(sh.Name),
                        "prefix": parsed[0],
                        "nums": parsed[1],
                        "cx": round(float(sh.CenterX), 4),
                        "cy": round(float(sh.CenterY), 4),
                    })
                elif sh.Type == CDR_CURVE and str(sh.Name).strip().lower() not in ("bottom", "top", "left", "right") and (w > 1.0 or h > 0.5):
                    curves.append({
                        "name": str(sh.Name),
                        "left": round(float(sh.LeftX), 4),
                        "bottom": round(float(sh.BottomY), 4),
                        "width": round(float(sh.SizeWidth), 4),
                        "height": round(float(sh.SizeHeight), 4),
                    })

            # Cluster dots & texts per frame
            out_frames = []
            for idx, f in enumerate(uniq_frames):
                fl, fb, fr, ft = f["left"], f["bottom"], f["left"] + f["width"], f["bottom"] + f["height"]
                f_dots = [d for d in dots if fl - 0.2 <= d["cx"] <= fr + 0.2 and fb - 0.2 <= d["cy"] <= ft + 0.2]
                f_curves = [c for c in curves if fl - 0.2 <= c["left"] + c["width"] / 2 <= fr + 0.2 and fb - 0.2 <= c["bottom"] + c["height"] / 2 <= ft + 0.2]
                f_ticks = [t["text"] for t in texts if fl - 1.5 <= t["cx"] <= fr + 0.6 and fb - 1.2 <= t["cy"] <= ft + 0.6]
                out_frames.append({
                    "index": idx,
                    "kind": f["kind"],
                    "left": round(f["left"], 4),
                    "bottom": round(f["bottom"], 4),
                    "width": round(f["width"], 4),
                    "height": round(f["height"], 4),
                    "dot_count": len(f_dots),
                    "curve_count": len(f_curves),
                    "sample_preview": [d["name"] for d in f_dots[:5]],
                    "nearby_texts": f_ticks[:25],
                })

            return {
                "source_cdr": str(cdr_path),
                "frame_count": len(out_frames),
                "total_dots": len(dots),
                "total_curves": len(curves),
                "frames": out_frames,
            }
        finally:
            doc.Close()


def _style_marker_shape(app, sh, grp: dict[str, Any]) -> None:
    """Apply exact fill, outline, hollow flag, and center-preserving rotation to a native CorelKit dot."""
    cx, cy = float(sh.CenterX), float(sh.CenterY)
    rot = float(grp.get("rotate_deg", 0.0))
    if rot:
        sh.RotateEx(rot, cx, cy)

    hollow = bool(grp.get("hollow", False))
    fill_hex = grp.get("fill_hex", "#009E73")
    outline_hex = grp.get("outline_hex", "#332C2B")
    outline_cm = float(grp.get("outline_mm", 0.10)) / 10.0

    if hollow:
        sh.Fill.ApplyNoFill()
    else:
        sh.Fill.ApplyUniformFill(_rgb(app, fill_hex))

    if outline_cm > 0:
        sh.Outline.Width = outline_cm
        sh.Outline.Color.CopyAssign(_rgb(app, outline_hex))
    else:
        sh.Outline.SetNoOutline()


def _data_to_cm_binary(xv: float, yv: float, fx: float, fy: float, fw: float, fh: float, pspec: dict[str, Any]) -> tuple[float, float]:
    xmin, xmax = float(pspec["xmin"]), float(pspec["xmax"])
    ymin, ymax = float(pspec["ymin"]), float(pspec["ymax"])
    if pspec.get("x_log"):
        tx = (math.log10(xv) - math.log10(xmin)) / (math.log10(xmax) - math.log10(xmin))
    else:
        tx = (xv - xmin) / (xmax - xmin)
    if pspec.get("y_log"):
        ty = (math.log10(yv) - math.log10(ymin)) / (math.log10(ymax) - math.log10(ymin))
    else:
        ty = (yv - ymin) / (ymax - ymin)
    return (fx + tx * fw, fy + ty * fh)


def _data_to_cm_ternary(fl: float, fr: float, ft: float, fx: float, fy: float, fw: float, fh: float) -> tuple[float, float]:
    # Equilateral triangle with base on bottom: Left=(fx, fy), Right=(fx+fw, fy), Top=(fx+fw/2, fy+fh)
    x = fx + fw * (fr + 0.5 * ft)
    y = fy + fh * ft
    return (x, y)


def _op_postprocess(app, payload: dict[str, Any]) -> dict[str, Any]:
    """Full Phase 2 post-processor: multi-CDR import, styling, audit, typography, overlays, layout, legend, export."""
    app.Optimization = True
    app.EventsEnabled = False

    inputs: list[dict[str, Any]] = payload["inputs"]  # [{cdr_path, manifest_path, panel_ids?}]
    output_dir = Path(payload["output_dir"]).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    output_name = str(payload.get("output_name", "GeoPlot_Final"))
    frame_w = float(payload.get("frame_width_cm", 7.0))
    frame_h = float(payload.get("frame_height_cm", 5.0))
    dot_cm = float(payload.get("dot_size_cm", 0.15))
    layout = payload.get("layout") or {}
    legend_cfg = payload.get("legend") or {"enabled": True, "position": "bottom", "columns": 3}
    overlays_by_panel: dict[str, list[dict[str, Any]]] = payload.get("overlays") or {}
    panel_overrides: dict[str, dict[str, Any]] = payload.get("panel_overrides") or {}
    export_dpi = int(payload.get("png_dpi", 600))

    # Load all manifests & unify group styles
    panel_specs: dict[str, dict[str, Any]] = {}
    groups_by_id: dict[str, dict[str, Any]] = {}
    group_order: list[str] = []

    for inp in inputs:
        mf = json.loads(Path(inp["manifest_path"]).read_text(encoding="utf-8"))
        for g in mf.get("groups", []):
            gid = g["id"]
            if gid not in groups_by_id:
                groups_by_id[gid] = g
                group_order.append(gid)
        for p in mf.get("panels", []):
            panel_specs[p["id"]] = p

    # Apply optional user group overrides
    for g_ov in payload.get("group_overrides", []):
        gid = g_ov.get("id")
        if gid and gid in groups_by_id:
            groups_by_id[gid].update(g_ov)

    with tempfile.TemporaryDirectory(prefix="gp-post-") as tmp:
        tmp_dir = Path(tmp)
        # Open first CDR as master document; import any additional CDRs onto active layer
        first_cdr = Path(inputs[0]["cdr_path"]).expanduser().resolve()
        master_copy = tmp_dir / "master.cdr"
        shutil.copyfile(first_cdr, master_copy)
        doc = app.OpenDocument(str(master_copy))
        doc.Unit = 4  # cm
        doc.BeginCommandGroup("CorelKitGeoPlot")

        try:
            page = doc.ActivePage
            axes_layer = doc.ActiveLayer
            axes_layer.Name = "Axes (CorelKit)"

            # Import secondary draft CDRs cleanly shifted in X so frames never overlap before relocation
            x_offset = 40.0
            for idx, inp in enumerate(inputs[1:], start=1):
                extra_cdr = Path(inp["cdr_path"]).expanduser().resolve()
                extra_copy = tmp_dir / f"extra_{idx}.cdr"
                shutil.copyfile(extra_cdr, extra_copy)
                before_ids = {int(s.StaticID) for s in axes_layer.Shapes}
                axes_layer.Import(str(extra_copy), 1795, app.CreateStructImportOptions())
                for s in list(axes_layer.Shapes):
                    if int(s.StaticID) not in before_ids:
                        s.Move(x_offset, 0.0)
                x_offset += 40.0

            _ungroup_all(axes_layer)

            boundaries_layer = page.CreateLayer("Boundaries")
            samples_layer = page.CreateLayer("Samples")
            legend_layer = page.CreateLayer("Legend")
            boundaries_layer.MoveAbove(axes_layer)
            samples_layer.MoveAbove(boundaries_layer)
            legend_layer.MoveAbove(samples_layer)

            all_shapes = list(axes_layer.Shapes)

            # Detect all native CorelKit frames (4-line native frames, closed rects, or ternary triangles)
            detected_frames = _detect_frames(all_shapes, frame_w, frame_h)

            if not detected_frames:
                raise RuntimeError(
                    f"未在草图 CDR 中检测到 CorelKit 图框（预期矩形 {frame_w}×{frame_h} cm 或等边三角形）。"
                )

            # Assign every shape on axes_layer to its nearest frame
            for sh in all_shapes:
                cx, cy = float(sh.CenterX), float(sh.CenterY)
                best_f = None
                best_d = 999.0
                for f in detected_frames:
                    fcx = f["left"] + f["width"] / 2.0
                    fcy = f["bottom"] + f["height"] / 2.0
                    # Check expanded bounding box around frame (ticks + titles live within ~1.6 cm)
                    if f["left"] - 2.0 <= cx <= f["left"] + f["width"] + 1.5 and f["bottom"] - 1.8 <= cy <= f["bottom"] + f["height"] + 1.2:
                        d = math.hypot(cx - fcx, cy - fcy)
                        if d < best_d:
                            best_d = d
                            best_f = f
                if best_f is None:
                    continue
                best_f["members"].append(sh)
                if sh.Type == CDR_TEXT:
                    best_f["texts"].append(sh)
                elif sh is best_f["shape"]:
                    pass
                else:
                    parsed = _parse_dot_name(str(sh.Name))
                    w, h = float(sh.SizeWidth), float(sh.SizeHeight)
                    if parsed and w <= 0.65 and h <= 0.65:
                        best_f["dots"].append(sh)
                    elif sh.Type == CDR_CURVE and (w > 0.8 or h > 0.4):
                        best_f["curves"].append(sh)

            # Match each detected frame to a manifest panel ID
            remaining_pids = list(panel_specs.keys())
            assigned_frames: list[tuple[str, dict[str, Any]]] = []

            for f in detected_frames:
                best_pid = None
                best_score = -1.0
                for pid in remaining_pids:
                    ps = panel_specs[pid]
                    ptype = ps["plot_type"]
                    if ptype == "ternary" and f["kind"] != "triangle":
                        continue
                    if ptype in ("binary", "ree", "trace") and f["kind"] != "rect":
                        continue

                    lookup = {s["name"]: s for s in ps.get("samples", [])}
                    score = 0.0
                    if ptype == "binary" and f["dots"]:
                        # Score by exact coordinate match of sampled dots
                        hits = 0
                        checked = 0
                        for dsh in f["dots"][:25]:
                            parsed = _parse_dot_name(str(dsh.Name))
                            if not parsed:
                                continue
                            rec = _match_sample(parsed[0], lookup)
                            if not rec:
                                continue
                            checked += 1
                            ex, ey = _data_to_cm_binary(rec["x"], rec["y"], f["left"], f["bottom"], f["width"], f["height"], ps)
                            err = math.hypot(float(dsh.CenterX) - ex, float(dsh.CenterY) - ey)
                            if err < 0.08:
                                hits += 1
                        score = (hits / checked) * 100.0 if checked > 0 else 0.0
                    elif ptype == "ternary" and f["dots"]:
                        hits = 0
                        checked = 0
                        for dsh in f["dots"][:25]:
                            parsed = _parse_dot_name(str(dsh.Name))
                            if not parsed:
                                continue
                            rec = _match_sample(parsed[0], lookup)
                            if not rec:
                                continue
                            checked += 1
                            ex, ey = _data_to_cm_ternary(rec["frac_left"], rec["frac_right"], rec["frac_top"], f["left"], f["bottom"], f["width"], f["height"])
                            err = math.hypot(float(dsh.CenterX) - ex, float(dsh.CenterY) - ey)
                            if err < 0.12:
                                hits += 1
                        score = (hits / checked) * 100.0 if checked > 0 else 10.0
                    elif ptype in ("ree", "trace"):
                        # Match by element tick text overlap
                        elem_set = set(ps.get("elements", []))
                        txt_set = {str(t.Text.Story.Text).strip() for t in f["texts"]}
                        overlap = len(elem_set & txt_set)
                        score = overlap * 10.0 + (1.0 if f["curves"] or f["dots"] else 0.0)

                    if score > best_score:
                        best_score = score
                        best_pid = pid

                if best_pid is None and remaining_pids:
                    best_pid = remaining_pids[0]
                if best_pid is not None:
                    remaining_pids.remove(best_pid)
                    assigned_frames.append((best_pid, f))

            # Order assigned panels according to manifest panel order (or explicit layout.panel_order)
            desired_order = layout.get("panel_order") or list(panel_specs.keys())
            assigned_map = {pid: f for pid, f in assigned_frames}
            ordered_panels = [(pid, assigned_map[pid]) for pid in desired_order if pid in assigned_map]
            for pid, f in assigned_frames:
                if pid not in {p for p, _ in ordered_panels}:
                    ordered_panels.append((pid, f))

            # Compute grid coordinates
            n_panels = len(ordered_panels)
            cols = int(layout.get("cols") or (1 if n_panels == 1 else (2 if n_panels <= 6 else 3)))
            rows = int(layout.get("rows") or math.ceil(n_panels / cols))
            margin_left = float(layout.get("margin_left_cm", 1.55))
            margin_right = float(layout.get("margin_right_cm", 0.80))
            margin_top = float(layout.get("margin_top_cm", 0.80))
            legend_enabled = bool(legend_cfg.get("enabled", True))
            n_leg_cols = max(1, int(legend_cfg.get("columns", 3)))
            n_leg_rows = math.ceil(max(1, len(group_order)) / n_leg_cols)
            legend_h = (0.45 * n_leg_rows + 0.85) if legend_enabled else 0.4
            margin_bottom = float(layout.get("margin_bottom_cm", legend_h + 0.95))
            gap_x = float(layout.get("gap_x_cm", 1.90))
            gap_y = float(layout.get("gap_y_cm", 1.25))

            max_fw = max(f["width"] for _, f in ordered_panels)
            max_fh = max(f["height"] for _, f in ordered_panels)
            page_w = margin_left + cols * max_fw + (cols - 1) * gap_x + margin_right
            page_h = margin_bottom + rows * max_fh + (rows - 1) * gap_y + margin_top
            page.SetSize(page_w, page_h)

            audit_rows: list[dict[str, Any]] = []
            panel_summaries: list[dict[str, Any]] = []

            for p_idx, (pid, f) in enumerate(ordered_panels):
                ps = dict(panel_specs[pid])
                if pid in panel_overrides:
                    ps.update(panel_overrides[pid])
                ptype = ps["plot_type"]

                r_idx = p_idx // cols
                c_idx = p_idx % cols
                tx = margin_left + c_idx * (max_fw + gap_x)
                ty = page_h - margin_top - (r_idx + 1) * max_fh - r_idx * gap_y
                # Re-read live frame origin AFTER page.SetSize (which shifts page (0,0) origin!)
                cur_left = float(f["shape"].LeftX)
                cur_bottom = (
                    float(f["shape"].CenterY)
                    if str(f["shape"].Name).strip().lower() == "bottom"
                    else float(f["shape"].BottomY)
                )
                dx = tx - cur_left
                dy = ty - cur_bottom

                # Move all native shapes belonging to this panel together as a rigid unit via ShapeRange
                sr_all = app.CreateShapeRange()
                for sh in f["members"]:
                    sr_all.Add(sh)
                sr_all.Move(dx, dy)
                fw, fh = f["width"], f["height"]

                # Format native CorelKit tick & axis texts in Arial + native sub/superscripts; prevent bottom-left corner overlap
                to_delete = []
                for tsh in f["texts"]:
                    raw_t = str(tsh.Text.Story.Text).strip()
                    sh_name = str(tsh.Name).strip()
                    tcx, tcy = float(tsh.CenterX), float(tsh.CenterY)
                    # Remove CorelKit placeholder X12 / Y12 titles if we draw styled titles below
                    if (sh_name in ("X12", "Y12") or raw_t in ("X12", "Y12", "X", "Y", "Title")) and (ps.get("x_label") or ps.get("y_label")):
                        to_delete.append(tsh)
                        continue
                    # Detect logarithmic power labels like 10^-1, 10^0, 10^1, 10^2
                    if re.fullmatch(r"10\^-?\d+", raw_t):
                        apply_text_style_com(tsh, raw_t, font="Arial", pt_size=7.5, color_rgb=_rgb(app, "#231916"), auto_chem=False)
                    else:
                        apply_text_style_com(tsh, raw_t, font="Arial", pt_size=7.5, color_rgb=_rgb(app, "#231916"), auto_chem=True)

                    # Corner overlap avoidance: keep Y-axis bottom tick slightly above bottom border & X-axis leftmost tick slightly right
                    if ptype in ("binary", "ree", "trace"):
                        is_x_tick = tcy < ty - 0.08
                        is_y_tick = (not is_x_tick) and (tcx < tx - 0.05)
                        if is_y_tick and abs(tcy - ty) < 0.14:
                            tsh.BottomY = ty - 0.02
                        if is_x_tick and abs(tcx - tx) < 0.18:
                            tsh.LeftX = max(float(tsh.LeftX), tx - 0.04)

                for dsh in to_delete:
                    try:
                        dsh.Delete()
                    except Exception:
                        pass

                # Draw clean axis titles using native Arial + CorelDRAW Position=1/2 subscripts/superscripts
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
                        _add_text(axes_layer, app, str(ps["left_label"]), tx - 0.15, ty - 0.25, pt_size=8.5, bold=True, anchor="right")
                    if ps.get("right_label"):
                        _add_text(axes_layer, app, str(ps["right_label"]), tx + fw + 0.15, ty - 0.25, pt_size=8.5, bold=True, anchor="left")
                    if ps.get("top_label"):
                        _add_text(axes_layer, app, str(ps["top_label"]), tx + fw / 2.0, ty + fh + 0.25, pt_size=8.5, bold=True, anchor="center")

                # Optional panel corner letter (A, B, C...)
                corner_tag = ps.get("panel_tag") or (chr(65 + p_idx) if n_panels > 1 else "")
                if corner_tag:
                    tag_x = tx + 0.22 if ptype != "triangle" else tx + 0.10
                    tag_y = ty + fh - 0.26
                    _add_text(boundaries_layer, app, str(corner_tag), tag_x, tag_y, pt_size=10.5, bold=True, anchor="left", auto_chem=False)

                # Style & audit sample dots / spider curves
                lookup = {s["name"]: s for s in ps.get("samples", [])}
                styled_dots = 0
                styled_curves = 0
                max_err = 0.0
                z_buckets: dict[int, list] = {}

                for dsh in f["dots"]:
                    parsed = _parse_dot_name(str(dsh.Name))
                    rec = _match_sample(parsed[0], lookup) if parsed else None
                    if not rec:
                        continue
                    grp = dict(groups_by_id.get(rec["group_id"], {}))
                    # Respect sample-level symbol overrides (e.g. Excel symbol_col containing 8200 / 8201)
                    if "rotate_deg" in rec and rec["rotate_deg"]:
                        grp["rotate_deg"] = float(rec["rotate_deg"])
                    if "hollow" in rec:
                        grp["hollow"] = bool(rec["hollow"])
                    if "symbol_code" in rec:
                        grp["symbol_code"] = rec["symbol_code"]
                        if 8200 <= int(rec["symbol_code"]) <= 8299 and not grp.get("rotate_deg"):
                            grp["rotate_deg"] = 45.0
                    # Audit exact native CorelKit dot center BEFORE styling/rotation
                    pre_cx, pre_cy = float(dsh.CenterX), float(dsh.CenterY)
                    err_cm = 0.0
                    if ptype == "binary":
                        ex, ey = _data_to_cm_binary(rec["x"], rec["y"], tx, ty, fw, fh, ps)
                        err_cm = math.hypot(pre_cx - ex, pre_cy - ey)
                    elif ptype == "ternary":
                        ex, ey = _data_to_cm_ternary(rec["frac_left"], rec["frac_right"], rec["frac_top"], tx, ty, fw, fh)
                        err_cm = math.hypot(pre_cx - ex, pre_cy - ey)
                    max_err = max(max_err, err_cm)

                    dsh.MoveToLayer(samples_layer)
                    _style_marker_shape(app, dsh, grp)
                    styled_dots += 1

                    audit_rows.append({
                        "panel": pid,
                        "sample": rec["name"],
                        "group": rec["group_id"],
                        "symbol_code": grp.get("symbol_code", ""),
                        "rotate_deg": grp.get("rotate_deg", 0),
                        "actual_x_cm": round(pre_cx, 5),
                        "actual_y_cm": round(pre_cy, 5),
                        "pos_err_cm": round(err_cm, 6),
                    })
                    z = int(grp.get("z_order", 1))
                    z_buckets.setdefault(z, []).append(dsh)

                # Style spider polylines (REE / Trace)
                if ptype in ("ree", "trace"):
                    for csh in f["curves"]:
                        cname = str(csh.Name).strip()
                        rec = _match_sample(cname.split(",")[0], lookup) if cname else None
                        if not rec:
                            continue
                        grp = groups_by_id.get(rec["group_id"], {})
                        csh.MoveToLayer(samples_layer)
                        csh.Fill.ApplyNoFill()
                        csh.Outline.Width = float(grp.get("line_mm", 0.15)) / 10.0
                        csh.Outline.Color.CopyAssign(_rgb(app, grp.get("line_hex", grp.get("fill_hex", "#009E73"))))
                        if grp.get("line_dashed"):
                            try:
                                csh.Outline.Style = app.OutlineStyles.Item(2)
                            except Exception:
                                pass
                        styled_curves += 1
                        z = int(grp.get("z_order", 1))
                        z_buckets.setdefault(z, []).append(csh)

                # Enforce Z-order (higher z_order on top)
                for z in sorted(z_buckets.keys()):
                    for sh in z_buckets[z]:
                        sh.OrderToFront()

                # Apply optional overlay discrimination lines / thresholds / annotations
                for ov in overlays_by_panel.get(pid, []):
                    kind = ov.get("kind")
                    if kind == "hline" and ptype in ("binary", "ree", "trace"):
                        yv = float(ov["y"])
                        _, y_cm = _data_to_cm_binary(ps.get("xmin", 0.0), yv, tx, ty, fw, fh, ps)
                        if ty <= y_cm <= ty + fh:
                            _draw_polyline(
                                doc, boundaries_layer, app, [(tx, y_cm), (tx + fw, y_cm)],
                                stroke_hex=ov.get("color", "#231916"),
                                width_cm=float(ov.get("width_mm", 0.18)) / 10.0,
                                dashed=bool(ov.get("dashed", True)),
                            )
                    elif kind == "vline" and ptype == "binary":
                        xv = float(ov["x"])
                        x_cm, _ = _data_to_cm_binary(xv, ps.get("ymin", 0.0), tx, ty, fw, fh, ps)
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
                    "styled_dots": styled_dots,
                    "styled_curves": styled_curves,
                    "max_pos_err_cm": round(max_err, 6),
                    "origin_cm": [round(tx, 3), round(ty, 3)],
                })

            # Draw unified legend at the bottom
            if legend_enabled and group_order:
                is_spider_any = any(panel_specs[pid]["plot_type"] in ("ree", "trace") for pid, _ in ordered_panels)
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

            # Save final CDR, publish PDF, render PNG, write audit CSV
            final_cdr = output_dir / f"{output_name}.cdr"
            final_pdf = output_dir / f"{output_name}.pdf"
            final_png = output_dir / f"{output_name}.png"
            audit_csv = output_dir / f"{output_name}_audit.csv"

            save_opts = app.CreateStructSaveAsOptions()
            doc.SaveAs(str(final_cdr), save_opts)
            doc.PublishToPDF(str(final_pdf))
            doc.Close()

            # Render high-DPI PNG preview from vector PDF via PyMuPDF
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
    op = payload["op"]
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

        if op == "probe":
            data = _op_probe(app, payload)
        elif op == "extract_palette":
            data = _op_extract_palette(app, payload)
        elif op == "inspect_draft":
            data = _op_inspect_draft(app, payload)
        elif op == "postprocess":
            data = _op_postprocess(app, payload)
        else:
            raise ValueError(f"Unknown COM worker op: {op}")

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
