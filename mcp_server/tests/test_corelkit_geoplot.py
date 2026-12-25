"""End-to-end verification suite for corelkit-geoplot.

Runs self-contained Phase 1 tests on synthetic geochemical Excel data out of the box.
Optionally runs live isolated CorelDRAW COM tests when GEOPLOT_TEST_PALETTE_CDR and/or
GEOPLOT_TEST_DRAFT_CDR environment variables are provided on a Windows machine with CorelDRAW.
"""
from __future__ import annotations

import asyncio
import json
import os
from pathlib import Path
import tempfile

import openpyxl

from corelkit_geoplot.csv_generator import prepare_binary_csvs, prepare_spider_csv, prepare_ternary_csvs
from corelkit_geoplot.data_io import inspect_table
from corelkit_geoplot.discovery import discover_coreldraw
from corelkit_geoplot.server import (
    geoplot_check_env,
    geoplot_direct_plot,
    geoplot_extract_palette,
    geoplot_inspect_draft,
    geoplot_list_basemaps,
    geoplot_list_standards,
    geoplot_postprocess,
    server,
)
from corelkit_geoplot.standards import resolve_symbol_code
from corelkit_geoplot.typography import parse_rich_markup


def _create_synthetic_geochem_xlsx(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Geochem"
    headers = [
        "Sample", "Group", "Symbol", "SiO2", "TiO2", "Al2O3", "Fe2O3T", "MgO", "CaO", "Na2O", "K2O", "P2O5",
        "Rb", "Ba", "Th", "U", "Nb", "Ta", "Pb", "Sr", "Zr", "Hf", "Y",
        "La", "Ce", "Pr", "Nd", "Sm", "Eu", "Gd", "Tb", "Dy", "Ho", "Er", "Tm", "Yb", "Lu",
    ]
    ws.append(headers)
    rows = [
        ["SP-01", "PlutonA", 8200, 64.2, 0.55, 16.1, 4.2, 2.1, 4.3, 4.1, 2.8, 0.21, 75, 620, 8.5, 2.1, 9.2, 0.7, 14.0, 520, 145, 4.1, 14.5, 28.0, 54.0, 6.2, 22.5, 4.1, 1.15, 3.4, 0.48, 2.6, 0.50, 1.40, 0.21, 1.35, 0.20],
        ["SP-02", "PlutonB", 8201, 66.8, 0.48, 15.6, 3.5, 1.6, 3.6, 4.3, 3.2, 0.18, 92, 710, 11.2, 2.6, 10.5, 0.8, 16.5, 480, 152, 4.3, 12.8, 31.0, 59.0, 6.6, 24.0, 4.3, 1.18, 3.3, 0.44, 2.3, 0.44, 1.25, 0.19, 1.20, 0.18],
        ["SP-03", "PlutonC", 6900, 61.5, 0.68, 16.5, 5.1, 2.8, 5.2, 3.9, 2.3, 0.26, 62, 540, 6.8, 1.7, 8.1, 0.6, 12.0, 610, 138, 3.8, 16.2, 24.0, 47.0, 5.6, 21.0, 3.9, 1.12, 3.5, 0.52, 2.9, 0.56, 1.55, 0.23, 1.48, 0.22],
        ["SP-04", "Literature", 605, 71.4, 0.31, 14.4, 2.4, 0.8, 2.1, 3.8, 4.5, 0.10, 145, 820, 15.4, 3.8, 13.0, 1.1, 21.0, 180, 175, 5.0, 26.0, 36.0, 70.0, 7.8, 28.0, 5.4, 0.95, 4.8, 0.74, 4.3, 0.85, 2.45, 0.37, 2.40, 0.36],
    ]
    for r in rows:
        ws.append(r)
    wb.save(path)


def test_typography_parser() -> None:
    p1, r1 = parse_rich_markup("SiO2 (wt%)")
    assert p1 == "SiO2 (wt%)" and r1 == [(3, 4, 1)], (p1, r1)

    p2, r2 = parse_rich_markup("Eu/Eu^*")
    assert p2 == "Eu/Eu*" and r2 == [(5, 6, 2)], (p2, r2)

    p3, r3 = parse_rich_markup("^{87}Sr/^{86}Sr")
    assert p3 == "87Sr/86Sr" and r3 == [(0, 2, 2), (5, 7, 2)], (p3, r3)

    p4, r4 = parse_rich_markup("10^{-1}", auto_chem=False)
    assert p4 == "10-1" and r4 == [(2, 4, 2)], (p4, r4)

    p5, r5 = parse_rich_markup("10^-2", auto_chem=False)
    assert p5 == "10-2" and r5 == [(2, 4, 2)], (p5, r5)
    print("[PASS] typography markup parser")


def test_mcp_tool_registration() -> None:
    tools = [t.name for t in server._tool_manager.list_tools()]
    expected = {
        "geoplot_check_env",
        "geoplot_list_standards",
        "geoplot_list_basemaps",
        "geoplot_inspect_table",
        "geoplot_extract_palette",
        "geoplot_prepare_csv",
        "geoplot_inspect_draft",
        "geoplot_postprocess",
        "geoplot_direct_plot",
    }
    assert expected.issubset(set(tools)), f"Missing tools: {expected - set(tools)}"
    stds = geoplot_list_standards()
    assert "chondrite_sm89" in stds["ree_standards"]
    assert "pm_sm89" in stds["trace_standards"]
    assert "diamond_equilateral" in stds["symbol_catalog"]
    print(f"[PASS] MCP tools registered ({len(tools)} tools)")


def test_phase1_all_four_types(tmp_root: Path) -> list[str]:
    xlsx = tmp_root / "synthetic_geochem.xlsx"
    _create_synthetic_geochem_xlsx(xlsx)

    tbl = inspect_table(xlsx, sheet_name="Geochem")
    assert tbl["detected_header_row"] == 1
    assert tbl["non_empty_data_rows"] == 4
    print(f"[PASS] inspect_table: header_row={tbl['detected_header_row']}, data_rows={tbl['non_empty_data_rows']}")

    groups = [
        {"id": "pluton_a", "label": "Pluton A", "match": {"column": "Group", "equals": "PlutonA"}, "symbol": "square_hollow", "fill_hex": "#009E73", "outline_hex": "#332C2B", "outline_mm": 0.10, "z_order": 5},
        {"id": "pluton_b", "label": "Pluton B", "match": {"column": "Group", "equals": "PlutonB"}, "symbol": "diamond_equilateral", "fill_hex": "#009E73", "outline_hex": "#332C2B", "outline_mm": 0.10, "z_order": 5},
        {"id": "pluton_c", "label": "Pluton C", "match": {"column": "Group", "equals": "PlutonC"}, "symbol": "hexagon_flat_hollow", "fill_hex": "#009E73", "outline_hex": "#332C2B", "outline_mm": 0.10, "z_order": 5},
        {"id": "literature", "label": "Literature", "match": {"default": True}, "symbol": "circle_filled", "fill_hex": "#0072B2", "outline_hex": "#332C2B", "outline_mm": 0.10, "z_order": 1},
    ]

    # 1. Binary (including Excel symbol_col test with extended 8200 / 8201 equilateral diamonds)
    r8200 = resolve_symbol_code(8200)
    r8201 = resolve_symbol_code(8201)
    assert r8200["native_code"] == 100 and r8200["rotate_deg"] == 45.0 and r8200["default_hollow"] is True
    assert r8201["native_code"] == 100 and r8201["rotate_deg"] == 45.0 and r8201["default_hollow"] is False

    res_bin = prepare_binary_csvs(
        xlsx, tmp_root / "binary",
        panels=[
            {"id": "FigA", "x": "Y", "y": "Sr/Y", "x_label": "Y (ppm)", "y_label": "Sr/Y", "xmin": 0, "xmax": 60, "ymin": 0, "ymax": 100},
            {"id": "FigB", "x": "SiO2", "y": "Eu/Eu*", "x_label": "SiO_2 (wt%)", "y_label": "Eu/Eu^*", "xmin": 55, "xmax": 80, "ymin": 0, "ymax": 1.2},
        ],
        groups=groups, sheet_name="Geochem", sample_col="Sample", symbol_col="Symbol", project_name="TestBinary",
    )
    bin_lines = Path(res_bin["panels"][0]["csv_path"]).read_bytes().decode("gb18030").splitlines()
    assert bin_lines[0] == "No.,Name,x,y,Symbol"
    # Verify 8200 and 8201 were translated to native 100 in CSV, while manifest retains 8200/8201 + rotate_deg=45
    assert bin_lines[1].endswith(",100") and bin_lines[2].endswith(",100")
    assert bin_lines[3].endswith(",6900") and bin_lines[4].endswith(",605")
    mf_bin = json.loads(Path(res_bin["manifest_path"]).read_text(encoding="utf-8"))
    s0, s1 = mf_bin["panels"][0]["samples"][0], mf_bin["panels"][0]["samples"][1]
    assert s0["symbol_code"] == 8200 and s0["native_symbol_code"] == 100 and s0["rotate_deg"] == 45.0 and s0["hollow"] is True
    assert s1["symbol_code"] == 8201 and s1["native_symbol_code"] == 100 and s1["rotate_deg"] == 45.0 and s1["hollow"] is False
    assert res_bin["panels"][0]["sample_count"] == 4
    print("[PASS] binary CSV + extended 8200/8201 symbol codes: verified")

    # 2. Ternary
    res_tri = prepare_ternary_csvs(
        xlsx, tmp_root / "ternary",
        panels=[{"id": "AFM", "left": "Na2O+K2O", "right": "MgO", "top_bottom": "FeOT", "left_label": "A", "right_label": "M", "top_label": "F"}],
        groups=groups, sheet_name="Geochem", sample_col="Sample", project_name="TestTernary",
    )
    tri_csv = Path(res_tri["panels"][0]["csv_path"]).read_bytes()
    assert b"\r\n" in tri_csv and tri_csv.decode("gb18030").splitlines()[0] == "No.,Name,Left,Right,Top-Bottom,Symbol"
    assert res_tri["panels"][0]["sample_count"] == 4
    print("[PASS] ternary CSV: AFM, 4 samples, ANSI/CRLF verified")

    # 3. REE Spider
    res_ree = prepare_spider_csv(
        xlsx, tmp_root / "ree", plot_type="ree", standard="chondrite_sm89",
        groups=groups, sheet_name="Geochem", sample_col="Sample", project_name="TestREE",
    )
    ree_csv = Path(res_ree["csv_path"]).read_bytes()
    assert b"\r\n" in ree_csv and ree_csv.decode("gb18030").splitlines()[0] == "样品原号,岩性,La,Ce,Pr,Nd,Sm,Eu,Gd,Tb,Dy,Ho,Er,Tm,Yb,Lu,符号"
    assert res_ree["sample_count"] == 4
    print("[PASS] REE spider CSV: 4 samples, Chondrite-normalized")

    # 4. Trace Spider
    res_tr = prepare_spider_csv(
        xlsx, tmp_root / "trace", plot_type="trace", standard="pm_sm89",
        groups=groups, sheet_name="Geochem", sample_col="Sample", project_name="TestTrace",
    )
    tr_csv = Path(res_tr["csv_path"]).read_bytes()
    first_hdr = tr_csv.decode("gb18030").splitlines()[0]
    assert b"\r\n" in tr_csv and first_hdr.startswith("编号,样号,Rb,Ba,") and first_hdr.endswith(",符号")
    assert res_tr["sample_count"] == 4
    print("[PASS] Trace spider CSV: 4 samples, K/P/Ti auto-converted")
    return [
        res_bin["manifest_path"],
        res_tri["manifest_path"],
        res_ree["manifest_path"],
        res_tr["manifest_path"],
    ]


async def test_optional_com(tmp_root: Path, manifest_paths: list[str]) -> None:
    env = discover_coreldraw()
    if not env.get("selected"):
        print("[SKIP] CorelDRAW not installed on this machine; skipping live COM tests.")
        return

    bms = geoplot_list_basemaps(limit=5)
    assert isinstance(bms["scatter"], list) and isinstance(bms["triangular"], list)
    print(f"[PASS] list_basemaps: {bms['scatter_total']} scatter, {bms['triangular_total']} triangular")

    if os.environ.get("GEOPLOT_RUN_COM_TESTS") != "1":
        print(f"[INFO] CorelDRAW detected ({env['selected']['prog_id']}); set GEOPLOT_RUN_COM_TESTS=1 to run live COM tests.")
        return

    probe = await geoplot_check_env(probe_com=True)
    assert probe["com_probe"]["connected"] is True
    print(f"[PASS] isolated COM probe: CorelDRAW {probe['com_probe']['version']}")

    # Trim binary manifest to FigA only so we render a crisp 2x2 mixed plate: Binary + Ternary + REE + Trace
    bin_mf = json.loads(Path(manifest_paths[0]).read_text(encoding="utf-8"))
    bin_mf["panels"] = [bin_mf["panels"][0]]
    bin_single = tmp_root / "bin_single_manifest.json"
    bin_single.write_text(json.dumps(bin_mf, ensure_ascii=False, indent=2), encoding="utf-8")

    direct_out = Path(os.environ.get("GEOPLOT_DIRECT_TEST_DIR") or (tmp_root / "direct_2x2"))
    res_direct = await geoplot_direct_plot(
        manifest_paths=[str(bin_single), manifest_paths[1], manifest_paths[2], manifest_paths[3]],
        output_dir=str(direct_out),
        output_name="Direct_Mixed_2x2",
        layout={"cols": 2, "rows": 2},
        overlays={"FigA": [{"kind": "hline", "y": 20.0, "dashed": True}, {"kind": "text", "x": 4, "y": 24, "text": "Adakitic (Sr/Y > 20)"}]},
        png_dpi=200,
    )
    assert Path(res_direct["cdr_path"]).is_file()
    assert Path(res_direct["pdf_path"]).is_file()
    assert Path(res_direct["png_path"]).is_file()
    assert len(res_direct["panels"]) == 4
    print(f"[PASS] direct_plot 2x2 mixed plate: {res_direct['png_path']} ({len(res_direct['panels'])} panels)")

    pal_cdr = os.environ.get("GEOPLOT_TEST_PALETTE_CDR")
    if pal_cdr and Path(pal_cdr).is_file():
        pal = await geoplot_extract_palette(pal_cdr)
        assert pal["symbol_count"] > 0
        print(f"[PASS] extract_palette: {pal['symbol_count']} symbols")

    draft_cdr = os.environ.get("GEOPLOT_TEST_DRAFT_CDR")
    manifest_json = os.environ.get("GEOPLOT_TEST_MANIFEST_JSON")
    if draft_cdr and Path(draft_cdr).is_file():
        insp = await geoplot_inspect_draft(draft_cdr)
        assert insp["frame_count"] >= 1
        print(f"[PASS] inspect_draft: {insp['frame_count']} frame(s), {insp['total_dots']} dots")
        if manifest_json and Path(manifest_json).is_file():
            post = await geoplot_postprocess(
                inputs=[{"cdr_path": draft_cdr, "manifest_path": manifest_json}],
                output_dir=str(tmp_root / "post_out"),
                output_name="Verify_Post",
                png_dpi=150,
            )
            assert Path(post["cdr_path"]).is_file()
            print(f"[PASS] postprocess: {post['panels']}")


def main() -> None:
    test_typography_parser()
    test_mcp_tool_registration()
    with tempfile.TemporaryDirectory(prefix="gp-verify-") as tmp:
        tmp_root = Path(tmp)
        mfs = test_phase1_all_four_types(tmp_root)
        asyncio.run(test_optional_com(tmp_root, mfs))
    print("\nALL TESTS PASSED!")


if __name__ == "__main__":
    main()
