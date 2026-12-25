"""Auto-detect installed CorelDRAW COM ProgIDs, CorelKit GMS, and CorelKitData settings."""
from __future__ import annotations

from dataclasses import asdict, dataclass
import os
from pathlib import Path
import re
import shlex
from typing import Any

try:
    import winreg
except ImportError:  # pragma: no cover - non-Windows fallback
    winreg = None


@dataclass
class CorelInstallation:
    prog_id: str
    clsid: str | None
    exe_path: str | None
    exe_exists: bool
    major_version: int | None
    is_curver: bool
    draw_dir: str | None
    corelkit_data_dir: str | None
    corelkit_gms_path: str | None

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _read_default_value(root, subkey: str, access: int) -> str | None:
    if winreg is None:
        return None
    try:
        with winreg.OpenKey(root, subkey, 0, access) as key:
            val, val_type = winreg.QueryValueEx(key, "")
            if not isinstance(val, str):
                return None
            if val_type == winreg.REG_EXPAND_SZ:
                val = os.path.expandvars(val)
            return val.strip()
    except OSError:
        return None


def _parse_exe_path(raw: str | None) -> str | None:
    if not raw:
        return None
    text = raw.strip()
    if text.startswith('"'):
        end = text.find('"', 1)
        if end > 1:
            return text[1:end].strip()
    m = re.match(r"^(.*?\.exe)(?:\s+.*)?$", text, flags=re.IGNORECASE)
    if m:
        return m.group(1).strip().strip('"')
    parts = shlex.split(text, posix=False)
    return parts[0].strip('"') if parts else None


def _major_from_progid(prog_id: str) -> int | None:
    m = re.search(r"\.(\d+)$", prog_id.strip())
    return int(m.group(1)) if m else None


def _find_corelkit_dirs(exe_path: str | None) -> tuple[str | None, str | None, str | None]:
    """Locate Draw directory, CorelKitData directory, and CorelKit.gms relative to CorelDRW.exe."""
    draw_dir: Path | None = None
    data_dir: Path | None = None
    gms_path: Path | None = None

    candidates: list[Path] = []
    if exe_path:
        p = Path(exe_path).resolve()
        # Usually <InstallRoot>\Programs64\CorelDRW.exe -> <InstallRoot>\Draw
        for parent in (p.parent, p.parent.parent, p.parent.parent.parent):
            if (parent / "Draw").is_dir():
                candidates.append(parent / "Draw")
    env_data = os.environ.get("CORELKIT_DATA_DIR", "").strip()
    if env_data and Path(env_data).is_dir():
        data_dir = Path(env_data).resolve()

    for d in candidates:
        if draw_dir is None:
            draw_dir = d
        if data_dir is None and (d / "CorelKitData").is_dir():
            data_dir = d / "CorelKitData"
        if gms_path is None and (d / "GMS" / "CorelKit.gms").is_file():
            gms_path = d / "GMS" / "CorelKit.gms"

    # Also check user AppData GMS folders
    if gms_path is None:
        appdata = os.environ.get("APPDATA")
        if appdata:
            corel_root = Path(appdata) / "Corel"
            if corel_root.is_dir():
                for hit in corel_root.rglob("CorelKit.gms"):
                    gms_path = hit
                    break

    return (
        str(draw_dir) if draw_dir else None,
        str(data_dir) if data_dir else None,
        str(gms_path) if gms_path else None,
    )


def discover_coreldraw() -> dict[str, Any]:
    """Scan Windows Registry for installed CorelDRAW COM ProgIDs and CorelKitData."""
    if winreg is None:
        return {"selected": None, "candidates": [], "error": "仅支持 Windows 平台"}

    hives = [
        (winreg.HKEY_CURRENT_USER, "SOFTWARE\\Classes\\", winreg.KEY_READ | winreg.KEY_WOW64_64KEY),
        (winreg.HKEY_LOCAL_MACHINE, "SOFTWARE\\Classes\\", winreg.KEY_READ | winreg.KEY_WOW64_64KEY),
        (winreg.HKEY_CLASSES_ROOT, "", winreg.KEY_READ),
    ]
    curver = _read_default_value(winreg.HKEY_CLASSES_ROOT, "CorelDRAW.Application\\CurVer", winreg.KEY_READ)
    seen: set[tuple[str, str]] = set()
    cands: list[CorelInstallation] = []

    for root, prefix, access in hives:
        classes_path = prefix.rstrip("\\")
        try:
            with winreg.OpenKey(root, classes_path, 0, access) as key:
                idx = 0
                while True:
                    try:
                        sub = winreg.EnumKey(key, idx)
                        idx += 1
                    except OSError:
                        break
                    low = sub.lower()
                    if low == "coreldraw.application" or low.startswith("coreldraw.application."):
                        clsid = _read_default_value(root, f"{prefix}{sub}\\CLSID", access)
                        raw_srv = _read_default_value(root, f"{prefix}CLSID\\{clsid}\\LocalServer32", access) if clsid else None
                        exe = _parse_exe_path(raw_srv)
                        exe_exists = bool(exe and Path(exe).is_file())
                        major = _major_from_progid(sub)
                        dedup = (sub.lower(), (clsid or "").upper())
                        if dedup in seen:
                            continue
                        seen.add(dedup)
                        draw_dir, data_dir, gms_path = _find_corelkit_dirs(exe)
                        cands.append(
                            CorelInstallation(
                                prog_id=sub,
                                clsid=clsid,
                                exe_path=exe,
                                exe_exists=exe_exists,
                                major_version=major,
                                is_curver=bool(curver and sub.lower() == curver.lower()),
                                draw_dir=draw_dir,
                                corelkit_data_dir=data_dir,
                                corelkit_gms_path=gms_path,
                            )
                        )
        except OSError:
            continue

    # Rank: prefer explicit CORELKIT_PROGID env, else exe_exists + versioned + has CorelKitData + is_curver + highest major
    override = os.environ.get("CORELKIT_PROGID", "").strip()
    selected: CorelInstallation | None = None
    if override:
        for c in cands:
            if c.prog_id.lower() == override.lower():
                selected = c
                break
    if selected is None and cands:
        valid = [c for c in cands if c.exe_exists]
        pool = valid or cands
        pool.sort(
            key=lambda c: (
                bool(c.corelkit_data_dir),
                c.major_version is not None,
                c.is_curver,
                c.major_version or 0,
            ),
            reverse=True,
        )
        selected = pool[0]

    settings_info = read_corelkit_settings(selected.corelkit_data_dir) if selected and selected.corelkit_data_dir else None
    basemaps = list_corelkit_basemaps(selected.corelkit_data_dir) if selected and selected.corelkit_data_dir else {"scatter": [], "triangular": []}

    return {
        "selected": selected.to_dict() if selected else None,
        "settings": settings_info,
        "basemaps_count": {k: len(v) for k, v in basemaps.items()},
        "basemaps_preview": {k: v[:15] for k, v in basemaps.items()},
        "candidates": [c.to_dict() for c in cands],
    }


def read_corelkit_settings(data_dir: str | Path) -> dict[str, Any]:
    """Read CorelKitData/Settings.txt (read-only) to learn the user's actual frame & dot sizes."""
    p = Path(data_dir) / "Settings.txt"
    if not p.is_file():
        return {"exists": False, "path": str(p), "frame_width_cm": 7.0, "frame_height_cm": 5.0, "dot_size_cm": 0.15}
    raw = p.read_bytes()
    for enc in ("gb18030", "utf-8-sig", "utf-8", "latin-1"):
        try:
            lines = [ln.strip() for ln in raw.decode(enc).splitlines() if ln.strip()]
            break
        except UnicodeDecodeError:
            continue
    else:
        lines = []
    width_cm = float(lines[0]) if len(lines) >= 1 else 7.0
    height_cm = float(lines[1]) if len(lines) >= 2 else 5.0
    dot_cm = float(lines[2]) if len(lines) >= 3 else 0.15
    lang = lines[3] if len(lines) >= 4 else ""
    return {
        "exists": True,
        "path": str(p),
        "frame_width_cm": width_cm,
        "frame_height_cm": height_cm,
        "dot_size_cm": dot_cm,
        "language": lang,
    }


def list_corelkit_basemaps(data_dir: str | Path) -> dict[str, list[str]]:
    """List built-in ScatterPlot and Triangular basemap CDR names installed in CorelKitData."""
    root = Path(data_dir)
    scatter_dir = root / "ScatterPlot-CorelDrawX6-5cm-7cm"
    tri_dir = root / "Triangular-CorelDrawX6-5cm-7cm"
    scatter = sorted(p.stem for p in scatter_dir.glob("*.cdr")) if scatter_dir.is_dir() else []
    triangular = sorted(p.stem for p in tri_dir.glob("*.cdr")) if tri_dir.is_dir() else []
    return {"scatter": scatter, "triangular": triangular}


def resolve_corelkit_basemap(name_or_path: str, plot_type: str = "binary", data_dir: str | Path | None = None) -> dict[str, Any] | None:
    """Resolve a CorelKit built-in basemap name (or explicit .cdr path) and parse its companion .txt limits."""
    raw = str(name_or_path).strip()
    if not raw:
        return None

    cdr_path: Path | None = None
    cand_p = Path(raw).expanduser()
    if cand_p.is_file() and cand_p.suffix.lower() == ".cdr":
        cdr_path = cand_p.resolve()
    else:
        if data_dir is None:
            env = discover_coreldraw()
            sel = env.get("selected") or {}
            data_dir = sel.get("corelkit_data_dir")
        if data_dir:
            root = Path(data_dir)
            subdir = "Triangular-CorelDrawX6-5cm-7cm" if plot_type == "ternary" else "ScatterPlot-CorelDrawX6-5cm-7cm"
            folder = root / subdir
            stem = raw[:-4] if raw.lower().endswith(".cdr") else raw
            exact = folder / f"{stem}.cdr"
            if exact.is_file():
                cdr_path = exact.resolve()
            elif folder.is_dir():
                low = stem.lower()
                for p in sorted(folder.glob("*.cdr")):
                    if p.stem.lower() == low or low in p.stem.lower():
                        cdr_path = p.resolve()
                        break

    if cdr_path is None:
        return None

    info: dict[str, Any] = {"name": cdr_path.stem, "cdr_path": str(cdr_path)}
    txt_path = cdr_path.with_suffix(".txt")
    if txt_path.is_file():
        raw_bytes = txt_path.read_bytes()
        lines: list[str] = []
        for enc in ("gb18030", "utf-8-sig", "utf-8", "latin-1"):
            try:
                lines = raw_bytes.decode(enc).splitlines()
                break
            except UnicodeDecodeError:
                continue

        def _f(idx: int) -> float | None:
            if idx < len(lines):
                try:
                    return float(lines[idx].strip())
                except ValueError:
                    return None
            return None

        def _b(idx: int) -> bool:
            return idx < len(lines) and lines[idx].strip().lower() == "true"

        xmin, xmax, ymin, ymax = _f(1), _f(2), _f(3), _f(4)
        if None not in (xmin, xmax, ymin, ymax):
            info["xmin"] = xmin
            info["xmax"] = xmax
            info["ymin"] = ymin
            info["ymax"] = ymax
        if len(lines) > 13 and lines[13].strip():
            info["x_label"] = lines[13].strip()
        if len(lines) > 18 and lines[18].strip():
            info["y_label"] = lines[18].strip()
        if len(lines) > 26:
            info["x_log"] = _b(25)
            info["y_log"] = _b(26)
        info["txt_path"] = str(txt_path)
    return info
