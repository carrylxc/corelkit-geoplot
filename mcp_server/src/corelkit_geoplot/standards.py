"""Geochemical normalization standards, CorelKit symbol catalog, and safe expression evaluator."""
from __future__ import annotations

import ast
import math
import operator
from typing import Any

# Exact 14-element REE order required by CorelKit REE spider diagram
REE_ELEMENTS: list[str] = [
    "La", "Ce", "Pr", "Nd", "Sm", "Eu", "Gd", "Tb", "Dy", "Ho", "Er", "Tm", "Yb", "Lu"
]

# Common trace element spider orders (CorelKit official sample & classic PM spider)
TRACE_ORDER_PM24: list[str] = [
    "Rb", "Ba", "Th", "U", "Nb", "Ta", "K", "La", "Ce", "Pb", "Pr", "Sr",
    "P", "Nd", "Zr", "Hf", "Sm", "Eu", "Ti", "Gd", "Tb", "Dy", "Y", "Yb", "Lu"
]
TRACE_ORDER_CORELKIT22: list[str] = [
    "Rb", "Ba", "Th", "U", "La", "Ce", "Sr", "P", "Nd", "Hf", "Zr", "Sm",
    "Eu", "Ti", "Gd", "Tb", "Dy", "Y", "Er", "Yb", "Lu"
]

# Values sourced directly from CorelKitData/SampleData/Calculate/*.xlsx (ppm)
REE_STANDARDS: dict[str, dict[str, Any]] = {
    "chondrite_sm89": {
        "label": "Chondrite (Sun & McDonough, 1989)",
        "values": {
            "La": 0.237, "Ce": 0.612, "Pr": 0.095, "Nd": 0.467, "Sm": 0.153,
            "Eu": 0.058, "Gd": 0.2055, "Tb": 0.0374, "Dy": 0.254, "Ho": 0.0566,
            "Er": 0.1655, "Tm": 0.0255, "Yb": 0.17, "Lu": 0.0254,
        },
    },
    "chondrite_boynton84": {
        "label": "Chondrite (Boynton, 1984)",
        "values": {
            "La": 0.31, "Ce": 0.808, "Pr": 0.122, "Nd": 0.6, "Sm": 0.195,
            "Eu": 0.0735, "Gd": 0.259, "Tb": 0.0474, "Dy": 0.322, "Ho": 0.0718,
            "Er": 0.21, "Tm": 0.0324, "Yb": 0.209, "Lu": 0.0332,
        },
    },
    "pm_sm89": {
        "label": "Primitive Mantle (Sun & McDonough, 1989)",
        "values": {
            "La": 0.687, "Ce": 1.775, "Pr": 0.276, "Nd": 1.354, "Sm": 0.444,
            "Eu": 0.168, "Gd": 0.596, "Tb": 0.108, "Dy": 0.737, "Ho": 0.164,
            "Er": 0.48, "Tm": 0.074, "Yb": 0.493, "Lu": 0.074,
        },
    },
    "nmorb_sm89": {
        "label": "N-MORB (Sun & McDonough, 1989)",
        "values": {
            "La": 2.5, "Ce": 7.5, "Pr": 1.32, "Nd": 7.3, "Sm": 2.63,
            "Eu": 1.02, "Gd": 3.68, "Tb": 0.67, "Dy": 4.55, "Ho": 1.01,
            "Er": 2.97, "Tm": 0.456, "Yb": 3.05, "Lu": 0.455,
        },
    },
    "emorb_sm89": {
        "label": "E-MORB (Sun & McDonough, 1989)",
        "values": {
            "La": 6.3, "Ce": 15.0, "Pr": 2.05, "Nd": 9.0, "Sm": 2.6,
            "Eu": 0.91, "Gd": 2.97, "Tb": 0.53, "Dy": 3.55, "Ho": 0.79,
            "Er": 2.31, "Tm": 0.356, "Yb": 2.37, "Lu": 0.354,
        },
    },
    "oib_sm89": {
        "label": "OIB (Sun & McDonough, 1989)",
        "values": {
            "La": 37.0, "Ce": 80.0, "Pr": 9.7, "Nd": 38.5, "Sm": 10.0,
            "Eu": 3.0, "Gd": 7.62, "Tb": 1.05, "Dy": 5.6, "Ho": 1.06,
            "Er": 2.62, "Tm": 0.35, "Yb": 2.16, "Lu": 0.3,
        },
    },
    "ucc_rg03": {
        "label": "Upper Continental Crust (Rudnick & Gao, 2003)",
        "values": {
            "La": 31.0, "Ce": 63.0, "Pr": 7.1, "Nd": 27.0, "Sm": 4.7,
            "Eu": 1.0, "Gd": 4.0, "Tb": 0.7, "Dy": 3.9, "Ho": 0.83,
            "Er": 2.3, "Tm": 0.3, "Yb": 2.0, "Lu": 0.31,
        },
    },
    "paas_mc89": {
        "label": "PAAS (McLennan, 1989)",
        "values": {
            "La": 38.2, "Ce": 79.6, "Pr": 8.83, "Nd": 33.9, "Sm": 5.55,
            "Eu": 1.08, "Gd": 4.66, "Tb": 0.774, "Dy": 4.68, "Ho": 0.991,
            "Er": 2.85, "Tm": 0.405, "Yb": 2.82, "Lu": 0.433,
        },
    },
}

TRACE_STANDARDS: dict[str, dict[str, Any]] = {
    "pm_sm89": {
        "label": "Primitive Mantle (Sun & McDonough, 1989)",
        "values": {
            "Cs": 0.0079, "Tl": 0.005, "Rb": 0.635, "Ba": 6.989, "W": 0.02,
            "Th": 0.085, "U": 0.021, "Nb": 0.713, "Ta": 0.041, "K": 250.0,
            "La": 0.687, "Ce": 1.775, "Pb": 0.071, "Pr": 0.276, "Mo": 0.063,
            "Sr": 21.1, "P": 95.0, "Nd": 1.354, "F": 26.0, "Sm": 0.444,
            "Zr": 11.2, "Hf": 0.309, "Eu": 0.168, "Sn": 0.17, "Sb": 0.005,
            "Ti": 1300.0, "Gd": 0.596, "Tb": 0.108, "Dy": 0.737, "Li": 1.6,
            "Y": 4.55, "Ho": 0.164, "Er": 0.48, "Tm": 0.074, "Yb": 0.493, "Lu": 0.074,
        },
    },
    "chondrite_sm89": {
        "label": "Chondrite (Sun & McDonough, 1989)",
        "values": {
            "Cs": 0.188, "Tl": 0.14, "Rb": 2.32, "Ba": 2.41, "W": 0.095,
            "Th": 0.029, "U": 0.008, "Nb": 0.246, "Ta": 0.014, "K": 545.0,
            "La": 0.237, "Ce": 0.612, "Pb": 2.47, "Pr": 0.095, "Mo": 0.92,
            "Sr": 7.26, "P": 1220.0, "Nd": 0.467, "F": 60.7, "Sm": 0.153,
            "Zr": 3.87, "Hf": 0.1066, "Eu": 0.058, "Sn": 1.72, "Sb": 0.16,
            "Ti": 445.0, "Gd": 0.2055, "Tb": 0.0374, "Dy": 0.254, "Li": 1.57,
            "Y": 1.57, "Ho": 0.0566, "Er": 0.1655, "Tm": 0.0255, "Yb": 0.17, "Lu": 0.0254,
        },
    },
    "nmorb_sm89": {
        "label": "N-MORB (Sun & McDonough, 1989)",
        "values": {
            "Cs": 0.007, "Tl": 0.0014, "Rb": 0.56, "Ba": 6.3, "W": 0.01,
            "Th": 0.12, "U": 0.047, "Nb": 2.33, "Ta": 0.132, "K": 600.0,
            "La": 2.5, "Ce": 7.5, "Pb": 0.3, "Pr": 1.32, "Mo": 0.31,
            "Sr": 90.0, "P": 510.0, "Nd": 7.3, "F": 210.0, "Sm": 2.63,
            "Zr": 74.0, "Hf": 2.05, "Eu": 1.02, "Sn": 1.1, "Sb": 0.01,
            "Ti": 7600.0, "Gd": 3.68, "Tb": 0.67, "Dy": 4.55, "Li": 4.3,
            "Y": 28.0, "Ho": 1.01, "Er": 2.97, "Tm": 0.456, "Yb": 3.05, "Lu": 0.455,
        },
    },
    "ucc_rg03": {
        "label": "Upper Continental Crust (Rudnick & Gao, 2003)",
        "values": {
            "Cs": 4.9, "Tl": 0.9, "Rb": 82.0, "Ba": 628.0, "W": 1.9,
            "Th": 10.5, "U": 2.7, "Nb": 12.0, "Ta": 0.9, "K": 23244.0,
            "La": 31.0, "Ce": 63.0, "Pb": 17.0, "Pr": 7.1, "Mo": 1.1,
            "Sr": 320.0, "P": 655.0, "Nd": 27.0, "F": 557.0, "Sm": 4.7,
            "Zr": 193.0, "Hf": 5.3, "Eu": 1.0, "Sn": 2.1, "Sb": 0.4,
            "Ti": 3836.0, "Gd": 4.0, "Tb": 0.7, "Dy": 3.9, "Li": 24.0,
            "Y": 21.0, "Ho": 0.83, "Er": 2.3, "Tm": 0.3, "Yb": 2.0, "Lu": 0.31,
        },
    },
    "bcc_rg03": {
        "label": "Bulk Continental Crust (Rudnick & Gao, 2003)",
        "values": {
            "Cs": 2.0, "Tl": 0.5, "Rb": 49.0, "Ba": 456.0, "W": 1.0,
            "Th": 5.6, "U": 1.3, "Nb": 8.0, "Ta": 0.7, "K": 15026.0,
            "La": 20.0, "Ce": 43.0, "Pb": 11.0, "Pr": 4.9, "Mo": 0.8,
            "Sr": 320.0, "P": 567.0, "Nd": 20.0, "F": 553.0, "Sm": 3.9,
            "Zr": 132.0, "Hf": 3.7, "Eu": 1.1, "Sn": 1.7, "Sb": 0.2,
            "Ti": 4316.0, "Gd": 3.7, "Tb": 0.6, "Dy": 3.6, "Li": 16.0,
            "Y": 19.0, "Ho": 0.77, "Er": 2.1, "Tm": 0.28, "Yb": 1.9, "Lu": 0.3,
        },
    },
}

# Oxide (wt%) to element (ppm) conversion factors for K, P, Ti in trace spider diagrams
OXIDE_TO_PPM: dict[str, tuple[str, float]] = {
    "K": ("K2O", 8301.48),    # K2O wt% * (2*39.0983 / 94.196) * 10000
    "P": ("P2O5", 4364.21),   # P2O5 wt% * (2*30.9738 / 141.9445) * 10000
    "Ti": ("TiO2", 5995.07),  # TiO2 wt% * (47.867 / 79.8658) * 10000
}

# Common CorelKit Symbol Codes (first 1-2 digits = shape, last 2 digits = color 00-99)
# Extended GeoPlot virtual codes (82xx) auto-translate to native CorelKit code 100 in Phase 1 CSV
# and auto-rotate 45 deg around exact center in Phase 2 COM post-processing.
EXTENDED_SYMBOL_CODES: dict[int, dict[str, Any]] = {
    8200: {
        "native_code": 100,
        "rotate_deg": 45.0,
        "default_hollow": True,
        "label": "空心等边菱形（GeoPlot 扩展码 → CSV 输出 100，后处理绕中心旋转 45°）",
    },
    8201: {
        "native_code": 100,
        "rotate_deg": 45.0,
        "default_hollow": False,
        "label": "实心等边菱形（GeoPlot 扩展码 → CSV 输出 100，后处理绕中心旋转 45° 并填色）",
    },
}


def resolve_symbol_code(raw_code: int | str) -> dict[str, Any]:
    """Resolve a native CorelKit symbol code (100..8199) or GeoPlot extended code (82xx)."""
    code = int(float(str(raw_code).strip()))
    if code in EXTENDED_SYMBOL_CODES:
        spec = EXTENDED_SYMBOL_CODES[code]
        return {
            "input_code": code,
            "native_code": int(spec["native_code"]),
            "rotate_deg": float(spec["rotate_deg"]),
            "default_hollow": bool(spec["default_hollow"]),
            "is_extended": True,
        }
    # Support any 8202..8299 as filled equilateral diamond (preserving last 2 digits as optional color hint)
    if 8200 <= code <= 8299:
        return {
            "input_code": code,
            "native_code": 100,
            "rotate_deg": 45.0,
            "default_hollow": (code == 8200),
            "is_extended": True,
        }
    return {
        "input_code": code,
        "native_code": code,
        "rotate_deg": 0.0,
        "default_hollow": None,
        "is_extended": False,
    }


CORELKIT_SYMBOL_CATALOG: dict[str, dict[str, Any]] = {
    "square_hollow": {"code": 100, "native_code": 100, "rotate_deg": 0, "note": "空心正方形（后处理可加填充；也是旋转45°生成等边菱形的基础符号）"},
    "square_filled": {"code": 201, "native_code": 201, "rotate_deg": 0, "note": "实心正方形"},
    "diamond_narrow": {"code": 403, "native_code": 403, "rotate_deg": 0, "note": "狭长菱形（注意：非等边，若需等边菱形请使用 8200 / 8201）"},
    "diamond_equilateral_hollow": {"code": 8200, "native_code": 100, "rotate_deg": 45, "hollow": True, "note": "空心等边菱形（扩展数字码 8200：Phase 1 自动转 100 投图，Phase 2 绕中心旋转 45°）"},
    "diamond_equilateral": {"code": 8201, "native_code": 100, "rotate_deg": 45, "hollow": False, "note": "实心等边菱形（扩展数字码 8201：Phase 1 自动转 100 投图，Phase 2 绕中心旋转 45° 并填色）"},
    "circle_hollow": {"code": 504, "native_code": 504, "rotate_deg": 0, "note": "空心圆"},
    "circle_filled": {"code": 605, "native_code": 605, "rotate_deg": 0, "note": "实心圆"},
    "triangle_up_hollow": {"code": 908, "native_code": 908, "rotate_deg": 0, "note": "空心正三角形（后处理可加填充）"},
    "triangle_up_filled": {"code": 1009, "native_code": 1009, "rotate_deg": 0, "note": "实心正三角形"},
    "triangle_down_hollow": {"code": 1312, "native_code": 1312, "rotate_deg": 0, "note": "空心倒三角形"},
    "triangle_down_filled": {"code": 1413, "native_code": 1413, "rotate_deg": 0, "note": "实心倒三角形"},
    "pentagon_hollow": {"code": 2508, "native_code": 2508, "rotate_deg": 0, "note": "空心五边形"},
    "pentagon_filled": {"code": 2609, "native_code": 2609, "rotate_deg": 0, "note": "实心五边形"},
    "star_hollow": {"code": 2912, "native_code": 2912, "rotate_deg": 0, "note": "空心五角星"},
    "star_filled": {"code": 3013, "native_code": 3013, "rotate_deg": 0, "note": "实心五角星"},
    "hexagon_flat_filled": {"code": 6805, "native_code": 6805, "rotate_deg": 0, "note": "实心平顶六边形"},
    "hexagon_flat_hollow": {"code": 6900, "native_code": 6900, "rotate_deg": 0, "note": "平顶六边形（线框00色；后处理可直接填色且保持 1:0.866 比例）"},
    "hexagon_pointy_filled": {"code": 7007, "native_code": 7007, "rotate_deg": 0, "note": "实心尖顶六边形"},
    "hexagon_pointy_hollow": {"code": 7108, "native_code": 7108, "rotate_deg": 0, "note": "空心尖顶六边形"},
    "cross_x": {"code": 1110, "native_code": 1110, "rotate_deg": 0, "note": "斜叉 ×"},
    "plus": {"code": 1211, "native_code": 1211, "rotate_deg": 0, "note": "十字 +"},
}

_BIN_OPS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
    ast.Pow: operator.pow,
}
_UNARY_OPS = {
    ast.UAdd: operator.pos,
    ast.USub: operator.neg,
}
_SAFE_FUNCS = {
    "sqrt": math.sqrt,
    "log10": math.log10,
    "ln": math.log,
    "abs": abs,
    "min": min,
    "max": max,
}


def compute_builtin_geochem(name: str, row: dict[str, float]) -> float | None:
    """Compute well-known derived geochemistry indicators if not directly in the row."""
    key = name.strip()
    if key in row and row[key] is not None and math.isfinite(row[key]):
        return float(row[key])

    norm = key.lower().replace(" ", "")
    ch = REE_STANDARDS["chondrite_sm89"]["values"]

    if norm in ("eu/eu*", "deltaeu", "δeu"):
        eu, sm, gd = row.get("Eu"), row.get("Sm"), row.get("Gd")
        if eu and sm and gd and sm > 0 and gd > 0:
            return (eu / ch["Eu"]) / math.sqrt((sm / ch["Sm"]) * (gd / ch["Gd"]))
        return None

    if norm in ("ce/ce*", "deltace", "δce"):
        ce, la, pr = row.get("Ce"), row.get("La"), row.get("Pr")
        if ce and la and pr and la > 0 and pr > 0:
            return (ce / ch["Ce"]) / math.sqrt((la / ch["La"]) * (pr / ch["Pr"]))
        return None

    if norm in ("(la/yb)n", "laybn"):
        la, yb = row.get("La"), row.get("Yb")
        if la is not None and yb and yb > 0:
            return (la / ch["La"]) / (yb / ch["Yb"])
        return None

    if norm in ("(dy/yb)n", "dyybn"):
        dy, yb = row.get("Dy"), row.get("Yb")
        if dy is not None and yb and yb > 0:
            return (dy / ch["Dy"]) / (yb / ch["Yb"])
        return None

    if norm in ("feot", "tfeo"):
        if "FeOT" in row and row["FeOT"] is not None:
            return float(row["FeOT"])
        if "TFeO" in row and row["TFeO"] is not None:
            return float(row["TFeO"])
        if "Fe2O3T" in row and row["Fe2O3T"] is not None:
            return float(row["Fe2O3T"]) * 0.8998
        if "TFe2O3" in row and row["TFe2O3"] is not None:
            return float(row["TFe2O3"]) * 0.8998
        fe2o3 = row.get("Fe2O3")
        feo = row.get("FeO")
        if fe2o3 is not None or feo is not None:
            return float(fe2o3 or 0.0) * 0.8998 + float(feo or 0.0)
        return None

    if norm in ("mg#", "mg_number"):
        mgo = row.get("MgO")
        feot = compute_builtin_geochem("FeOT", row)
        if mgo is not None and feot is not None:
            mg_mol = mgo / 40.3044
            fe_mol = feot / 71.844
            if mg_mol + fe_mol > 0:
                return 100.0 * mg_mol / (mg_mol + fe_mol)
        return None

    if norm in ("a/cnk", "acnk"):
        al, ca, na, k = row.get("Al2O3"), row.get("CaO"), row.get("Na2O"), row.get("K2O")
        if None not in (al, ca, na, k):
            denom = ca / 56.0774 + na / 61.9789 + k / 94.196
            if denom > 0:
                return (al / 101.9613) / denom
        return None

    if norm in ("a/nk", "ank"):
        al, na, k = row.get("Al2O3"), row.get("Na2O"), row.get("K2O")
        if None not in (al, na, k):
            denom = na / 61.9789 + k / 94.196
            if denom > 0:
                return (al / 101.9613) / denom
        return None

    if norm in ("na2o+k2o", "alk", "tas_y"):
        na, k = row.get("Na2O"), row.get("K2O")
        if na is not None and k is not None:
            return float(na) + float(k)
        return None

    return None


def eval_expr(expr: str, row: dict[str, float]) -> float | None:
    """Evaluate a column name, built-in geochemistry index, or safe arithmetic formula."""
    text = expr.strip()
    if not text:
        return None

    # 1. Exact column match first (handles column names containing '/' or '*' like 'Sr/Y', 'Eu/Eu*')
    if text in row:
        val = row[text]
        return float(val) if (val is not None and math.isfinite(val)) else None

    # 2. Built-in geochemistry shorthand
    builtin = compute_builtin_geochem(text, row)
    if builtin is not None:
        return builtin

    # 3. Safe AST arithmetic evaluation (e.g., "Sr/Y", "10*K2O", "Na2O + K2O", "log10(Zr/TiO2)")
    # Build extended env including computed FeOT / Mg# if referenced
    env = dict(row)
    if "FeOT" not in env:
        feot = compute_builtin_geochem("FeOT", row)
        if feot is not None:
            env["FeOT"] = feot

    try:
        tree = ast.parse(text, mode="eval")
    except SyntaxError:
        return None

    def _eval(node: ast.AST) -> float:
        if isinstance(node, ast.Expression):
            return _eval(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
            return float(node.value)
        if isinstance(node, ast.Name):
            if node.id in env and env[node.id] is not None:
                return float(env[node.id])
            raise KeyError(node.id)
        if isinstance(node, ast.UnaryOp) and type(node.op) in _UNARY_OPS:
            return float(_UNARY_OPS[type(node.op)](_eval(node.operand)))
        if isinstance(node, ast.BinOp) and type(node.op) in _BIN_OPS:
            left = _eval(node.left)
            right = _eval(node.right)
            if isinstance(node.op, ast.Div) and abs(right) < 1e-15:
                raise ZeroDivisionError("division by zero")
            return float(_BIN_OPS[type(node.op)](left, right))
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in _SAFE_FUNCS:
            args = [_eval(a) for a in node.args]
            return float(_SAFE_FUNCS[node.func.id](*args))
        raise ValueError(f"Unsupported expression node: {type(node).__name__}")

    try:
        val = _eval(tree)
        return val if math.isfinite(val) else None
    except Exception:
        return None
