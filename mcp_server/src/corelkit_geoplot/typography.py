"""Geochemical typography parser for CorelDRAW native Arial + subscript/superscript formatting.

Markup syntax supported in titles, labels, and annotations:
  - Subscript:   _2  or _{2}   or _{N}    -> CorelDRAW Position = 1 (cdrSubscriptFontPosition)
  - Superscript: ^*  or ^{87}  or ^{-1}   -> CorelDRAW Position = 2 (cdrSuperscriptFontPosition)
Examples:
  - "SiO_2 (wt%)"     -> plain "SiO2 (wt%)",      runs: [(3, 4, 1)]
  - "Na_2O + K_2O"    -> plain "Na2O + K2O",      runs: [(2, 3, 1), (8, 9, 1)]
  - "(La/Yb)_N"       -> plain "(La/Yb)N",        runs: [(7, 8, 1)]
  - "Eu/Eu^*"         -> plain "Eu/Eu*",          runs: [(5, 6, 2)]
  - "^{87}Sr/^{86}Sr" -> plain "87Sr/86Sr",       runs: [(0, 2, 2), (5, 7, 2)]
  - "10^{-1}"         -> plain "10-1",            runs: [(2, 4, 2)]
"""
from __future__ import annotations

import json
import re

# CorelDRAW cdrFontPosition enum values (verified via Corel.Interop.VGCore.dll)
CDR_POS_NORMAL = 0
CDR_POS_SUBSCRIPT = 1
CDR_POS_SUPERSCRIPT = 2

_COMMON_CHEMICAL_SUBS = [
    (re.compile(r"\bSiO2\b"), "SiO_2"),
    (re.compile(r"\bTiO2\b"), "TiO_2"),
    (re.compile(r"\bAl2O3\b"), "Al_2O_3"),
    (re.compile(r"\bFe2O3T\b"), "Fe_2O_3^T"),
    (re.compile(r"\bFe2O3\b"), "Fe_2O_3"),
    (re.compile(r"\bFeOT\b"), "FeO^T"),
    (re.compile(r"\bNa2O\b"), "Na_2O"),
    (re.compile(r"\bK2O\b"), "K_2O"),
    (re.compile(r"\bP2O5\b"), "P_2O_5"),
    (re.compile(r"\bH2O\b"), "H_2O"),
    (re.compile(r"\bCO2\b"), "CO_2"),
    (re.compile(r"\bSO3\b"), "SO_3"),
    (re.compile(r"\bCr2O3\b"), "Cr_2O_3"),
    (re.compile(r"\bfO2\b"), "fO_2"),
]


def auto_chemical_markup(text: str) -> str:
    """Upgrade common plain oxide strings (SiO2, Al2O3, etc.) to markup if not already marked."""
    if "_" in text or "^" in text:
        return text
    out = text
    for pat, repl in _COMMON_CHEMICAL_SUBS:
        out = pat.sub(repl, out)
    return out


def parse_rich_markup(text: str, auto_chem: bool = True) -> tuple[str, list[tuple[int, int, int]]]:
    """Parse `_` / `^` markup into (plain_text, [(start, end, cdr_position), ...])."""
    src = auto_chemical_markup(text) if auto_chem else text
    # Normalize unbraced scientific exponents like 10^-1 or 10^-12 -> 10^{-1}
    src = re.sub(r"\b10\^(-?\d+)\b", r"10^{\1}", src)
    plain_chars: list[str] = []
    runs: list[tuple[int, int, int]] = []
    i = 0
    n = len(src)
    while i < n:
        ch = src[i]
        if ch in ("_", "^") and i + 1 < n:
            pos_val = CDR_POS_SUBSCRIPT if ch == "_" else CDR_POS_SUPERSCRIPT
            if src[i + 1] == "{":
                close = src.find("}", i + 2)
                if close != -1:
                    seg = src[i + 2 : close]
                    start = len(plain_chars)
                    plain_chars.extend(seg)
                    end = len(plain_chars)
                    if end > start:
                        runs.append((start, end, pos_val))
                    i = close + 1
                    continue
            # Single token: one char (digit, letter, '*', '+', '-')
            seg = src[i + 1]
            start = len(plain_chars)
            plain_chars.append(seg)
            end = len(plain_chars)
            runs.append((start, end, pos_val))
            i += 2
            continue
        plain_chars.append(ch)
        i += 1
    return "".join(plain_chars), runs


def has_cjk(text: str) -> bool:
    return any("\u4e00" <= ch <= "\u9fff" for ch in text)


def apply_text_style_com(
    text_shape,
    markup_text: str | None = None,
    *,
    font: str = "Arial",
    cjk_font: str = "Microsoft YaHei",
    pt_size: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color_rgb=None,
    auto_chem: bool = True,
) -> None:
    """Apply Arial (for ASCII) + CJK font + CorelDRAW native Position=1/2 sub/superscripts."""
    story = text_shape.Text.Story
    raw_text = markup_text if markup_text is not None else str(story.Text)
    plain, runs = parse_rich_markup(raw_text, auto_chem=auto_chem)

    if markup_text is not None or runs:
        story.Text = plain

    base_font = cjk_font if has_cjk(plain) else font
    story.Font = base_font
    if pt_size is not None:
        story.Size = float(pt_size)
    if bold is not None:
        story.Bold = bool(bold)
    if italic is not None:
        story.Italic = bool(italic)
    try:
        story.Position = CDR_POS_NORMAL
    except Exception:
        pass

    # Enforce Arial on all ASCII English letters, digits, and math symbols inside CJK strings
    if base_font != font:
        for m in re.finditer(r"[A-Za-z0-9().,=\-:/+*%\[\] ]+", plain):
            if m.group(0).strip():
                try:
                    story.Range(m.start(), m.end()).Font = font
                except Exception:
                    pass

    # Apply native CorelDRAW subscript / superscript property (Properties -> Character -> X2).
    # Note: CorelDRAW 2022 COM has a bug where TextRange.Position = 2 raises "must be between 0 and 1",
    # whereas ObjectStyle.SetPropertyAsString("character", ...) sets the exact native script property
    # ("1" = native Superscript [Position=2], "2" = native Subscript [Position=1], "0" = Normal).
    for start, end, pos_val in runs:
        try:
            rng = story.Range(start, end)
            rng.VertShift = 0
            if pt_size is not None:
                rng.Size = float(pt_size)
            script_code = "2" if pos_val == CDR_POS_SUBSCRIPT else ("1" if pos_val == CDR_POS_SUPERSCRIPT else "0")
            try:
                char_json = json.loads(str(rng.ObjectStyle.GetPropertyAsString("character")))
                for sec in ("latin", "farEast", "RTL"):
                    if sec in char_json and isinstance(char_json[sec], dict):
                        char_json[sec]["script"] = script_code
                rng.ObjectStyle.SetPropertyAsString("character", json.dumps(char_json))
            except Exception:
                # Fallback to direct Position setter (works for Position=1 subscript on all versions)
                rng.Position = pos_val
        except Exception:
            pass

    if color_rgb is not None:
        text_shape.Fill.ApplyUniformFill(color_rgb)
        text_shape.Outline.SetNoOutline()
