"""Local file handling: uploads, settings and Excel read/write. No network access."""
from __future__ import annotations

import io
import json
import os
import re
import shutil
import time
from pathlib import Path

import pandas as pd

DATA = Path(os.environ.get("EXCEL_MANAGER_DATA") or Path(__file__).resolve().parent.parent / "data")
DIRS = {
    "master": DATA / "master",
    "current": DATA / "uploads" / "current",
    "single": DATA / "uploads" / "single",
    "extra": DATA / "uploads" / "extra",
}
SETTINGS_FILE = DATA / "settings.json"
ALLOWED = {".xlsx", ".xlsm", ".xls", ".csv"}
MAX_EXCEL_ROWS = 1_048_575


def ensure_dirs() -> None:
    for d in DIRS.values():
        d.mkdir(parents=True, exist_ok=True)


# ---------------------------------------------------------------- settings
def load_settings() -> dict:
    try:
        return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_settings(s: dict) -> None:
    DATA.mkdir(parents=True, exist_ok=True)
    SETTINGS_FILE.write_text(json.dumps(s, indent=2, ensure_ascii=False), encoding="utf-8")


def update_settings(**kw) -> dict:
    s = load_settings()
    s.update(kw)
    save_settings(s)
    return s


# ---------------------------------------------------------------- uploads
def store_upload(kind: str, name: str, data: bytes) -> Path:
    """Save an uploaded file into the app's local data folder (a copy; the original is never touched)."""
    ensure_dirs()
    ext = Path(name).suffix.lower()
    if ext not in ALLOWED:
        raise ValueError(f"Unsupported file type '{ext}'. Use .xlsx, .xls, .xlsm or .csv")
    d = DIRS[kind]
    if kind == "master":
        backup = d / "backup"
        for old in d.glob("master.*"):
            backup.mkdir(exist_ok=True)
            shutil.move(str(old), str(backup / f"{time.strftime('%Y%m%d_%H%M%S')}_{old.name}"))
    else:
        for f in d.iterdir():
            if f.is_file():
                f.unlink()
    target = d / f"{kind}{ext}"
    target.write_bytes(data)
    return target


def stored_path(kind: str) -> Path | None:
    ensure_dirs()
    files = sorted(DIRS[kind].glob(f"{kind}.*"))
    return files[0] if files else None


def delete_temp_uploads() -> int:
    """Delete current/single/extra uploaded files. Returns number of files removed."""
    n = 0
    for k in ("current", "single", "extra"):
        for f in DIRS[k].glob("*"):
            if f.is_file():
                f.unlink()
                n += 1
    s = load_settings()
    for k in ("current", "single", "extra"):
        s.pop(k, None)
    save_settings(s)
    return n


def delete_master(include_backups: bool = True) -> int:
    n = 0
    for f in DIRS["master"].glob("master.*"):
        f.unlink()
        n += 1
    if include_backups and (DIRS["master"] / "backup").exists():
        n += len(list((DIRS["master"] / "backup").glob("*")))
        shutil.rmtree(DIRS["master"] / "backup")
    s = load_settings()
    s.pop("master", None)
    save_settings(s)
    return n


# ---------------------------------------------------------------- reading
def read_sheets(path: str | Path, header_row: int = 1) -> dict[str, pd.DataFrame]:
    """Read every sheet as text (keeps leading zeros / exact values). Blank rows are dropped."""
    path = Path(path)
    h = max(int(header_row), 1) - 1
    if path.suffix.lower() == ".csv":
        raw = {"Sheet1": pd.read_csv(path, dtype=str, keep_default_na=False, header=h, encoding_errors="replace")}
    else:
        raw = pd.read_excel(path, sheet_name=None, header=h, dtype=str, keep_default_na=False)
    out = {}
    for name, df in raw.items():
        df.columns = [str(c) for c in df.columns]
        df = df.loc[(df != "").any(axis=1)].reset_index(drop=True)
        out[str(name)] = df
    return out


def combine(sheets: dict[str, pd.DataFrame], names: list[str]) -> pd.DataFrame:
    """One table from the chosen sheets. Adds a 'Source Sheet' column only when >1 sheet is combined."""
    names = [n for n in names if n in sheets]
    if not names:
        return pd.DataFrame()
    if len(names) == 1:
        return sheets[names[0]].copy()
    parts = [sheets[n].assign(**{"Source Sheet": n}) for n in names]
    return pd.concat(parts, ignore_index=True, sort=False).fillna("")


# ---------------------------------------------------------------- writing
def _safe_sheet(name: str, used: set) -> str:
    base = re.sub(r"[\[\]:*?/\\]", "_", str(name)).strip("'") or "Sheet"
    base = base[:31]
    cand, i = base, 2
    while cand.lower() in used:
        suffix = f"_{i}"
        cand = base[: 31 - len(suffix)] + suffix
        i += 1
    used.add(cand.lower())
    return cand


def to_excel_bytes(sheets: dict[str, pd.DataFrame]) -> bytes:
    """Build an .xlsx in memory. Text cells stay text, so leading zeros are preserved."""
    buf = io.BytesIO()
    used: set = set()
    with pd.ExcelWriter(buf, engine="xlsxwriter", engine_kwargs={"options": {"strings_to_numbers": False}}) as xw:
        head = xw.book.add_format({"bold": True, "bg_color": "#1F4E79", "font_color": "#FFFFFF", "border": 1})
        for name, df in sheets.items():
            if len(df) > MAX_EXCEL_ROWS:
                raise ValueError(f"Sheet '{name}' has {len(df):,} rows - more than Excel can hold in one sheet.")
            sn = _safe_sheet(name, used)
            df = df.copy()
            df.columns = [str(c) for c in df.columns]
            df.to_excel(xw, sheet_name=sn, index=False, startrow=1, header=False)
            ws = xw.sheets[sn]
            for j, c in enumerate(df.columns):
                ws.write(0, j, c, head)
                sample = df[c].head(200).astype(str).str.len().max() if len(df) else 0
                width = min(max(len(c), int(sample) if pd.notna(sample) else 0) + 2, 40)
                ws.set_column(j, j, width)
            ws.freeze_panes(1, 0)
            if len(df.columns):
                ws.autofilter(0, 0, max(len(df), 1), len(df.columns) - 1)
    return buf.getvalue()
