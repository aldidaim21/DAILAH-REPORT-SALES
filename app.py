"""
DAILAH Sales Dashboard
======================
Upload file laporan POS (Sales by Item + Summary Sales) -> dashboard otomatis.

Jalankan dashboard (Streamlit):
    pip install -r requirements.txt
    streamlit run app.py

Buat laporan HTML mobile-friendly tanpa Streamlit (CLI):
    python app.py html "LAPORAN_SALES_BY_ITEM_NOVEMBER.xlsx" "SALES_SUMMARY_NOVEMBER.xlsx" -o laporan.html
    python app.py html *.xlsx --bulan 2026-11 --bandingkan 2026-10 -o laporan.html

Aturan data
-----------
* 1 BILL = semua baris Sales by Item yang punya Transaction Date (sampai detik) SAMA, per cabang.
* Basket Size = jumlah JENIS MENU berbeda dalam 1 bill. "Porsi / Bill" (total qty) dipisah & diberi label sendiri.
* Jumlah bill dari file Summary = Net Sales / Average Sales (dicocokkan dengan jumlah bill dari detail di tab Info Data).
* Net Sales = Item Sales - Diskon Bill (diambil dari Summary bila ada, jika tidak dari baris TOTAL file detail).
"""
from __future__ import annotations

import argparse
import gzip
import inspect
import io
import re
import sys
from contextlib import contextmanager
from dataclasses import dataclass, field, replace

import numpy as np
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots

try:  # Streamlit hanya dibutuhkan untuk mode dashboard; mode CLI HTML jalan tanpa itu
    import streamlit as st
except ImportError:  # pragma: no cover
    st = None

# ════════════════════════════════════════════════════════════
# KONSTANTA
# ════════════════════════════════════════════════════════════
BG = "#F8F9FA"
C1, C2, C3, C4, C5, C6 = "#E85D04", "#FAA307", "#F4A261", "#2A9D8F", "#9B5DE5", "#F15BB5"
DEFAULT_A, DEFAULT_B = "#E85D04", "#2A9D8F"
UP, DOWN, NEUTRAL = "#2A9D8F", "#E63946", "#888888"

DAY_ORDER_ID = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
DOW_ID = dict(enumerate(DAY_ORDER_ID))
DAY_SHORT = ["Sen", "Sel", "Rab", "Kam", "Jum", "Sab", "Min"]
MONTH_ID = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]

MEAL_NAMES = ["Pagi (06-11)", "Siang (11-15)", "Sore (15-18)", "Malam (18-23)"]
MEAL_COLORS = {"Pagi (06-11)": C2, "Siang (11-15)": C4, "Sore (15-18)": C5, "Malam (18-23)": C1}

ALL_BRANCH = "Semua cabang"
DEFAULT_BRANCH = "Cabang"

# Pengelompokan kategori -> grup menu (bisa diubah di sidebar). Kunci dicocokkan tanpa beda huruf/spasi ganda.
DEFAULT_GROUPS = {
    "Minuman": ["MINUMAN", "KOPI", "ARTISAN TEA", "OTENTIK DAILAH"],
    "Makanan Protein": ["HIDANGAN AYAM BEBEK", "HIDANGAN DAGING SAPI", "HIDANGAN LAUT", "SAJIAN UTAMA",
                        "SAJIAN BERKUAH", "SAJIAN ANYAR"],
    "Pendamping": ["SAJIAN NASI", "SAJIAN SAYUR", "SAJIAN SAYUR MAYUR", "SAJIAN SAMBAL", "SAMBALAN",
                   "SAJIAN PENDAMPING", "SAJIAN KECIL", "SAJIAN SNACK"],
    "Dessert & Jajan": ["SAJIAN PENUTUP", "RUJAK PENUTUP", "JAJANAN PASAR", "SAJIAN BEKU"],
    "Paket & Event": ["SPECIAL MENU", "BUFFET MENU", "RESERVATION"],
}
GROUP_ORDER = list(DEFAULT_GROUPS) + ["Lainnya"]
GROUP_COLORS = {"Minuman": "#4361EE", "Makanan Protein": C1, "Pendamping": C4, "Dessert & Jajan": C6,
                "Paket & Event": C5, "Lainnya": "#8D99AE"}
DEFAULT_EXCLUDE = "NASI PUTIH, AIR MINERAL"

# Chart: matikan semua zoom/drag supaya aman di layar sentuh (tap = tooltip saja, tidak zoom)
PLOT_CONFIG = {"displayModeBar": False, "scrollZoom": False, "doubleClick": False, "showTips": False,
               "responsive": True, "displaylogo": False}

CARD_CSS = """
.kgrid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:14px;margin:8px 0 16px}
.kpi{background:#fff;border:1px solid #E6E8EC;border-top:5px solid #ccc;border-radius:12px;padding:14px 12px 12px;
     text-align:center;color:#2D2D2D;font-family:Arial,sans-serif;display:flex;flex-direction:column;
     align-items:center;justify-content:space-between;gap:6px;min-height:128px;
     box-shadow:0 1px 3px rgba(0,0,0,.06)}
.kpi .l{font-weight:600;font-size:.8rem;color:#555;line-height:1.3;min-height:2.1em;
        display:flex;align-items:center;justify-content:center}
.kpi .v{font-weight:800;font-size:clamp(1.15rem,1.9vw,1.6rem);white-space:nowrap;line-height:1.1}
.kpi .p{font-size:.7rem;color:#8a8f98}
.kpi .c{font-size:.75rem;color:#666}
.kpi .g{font-weight:700;font-size:.82rem}
@media(max-width:900px){.kgrid{grid-template-columns:repeat(2,minmax(0,1fr))}.kpi .v{font-size:1.15rem}}
/* tap di chart = tooltip saja; tidak ada pinch / double-tap zoom */
.js-plotly-plot,.js-plotly-plot *{touch-action:pan-y !important;-webkit-tap-highlight-color:transparent}
"""


# ════════════════════════════════════════════════════════════
# FORMAT HELPER
# ════════════════════════════════════════════════════════════
def _norm(s) -> str:
    return re.sub(r"[^a-z0-9_]+", " ", str(s).lower()).strip()


def ncat(s) -> str:
    return re.sub(r"\s+", " ", str(s)).strip().upper()


def rp(v) -> str:
    if v is None or pd.isna(v):
        v = 0
    return "Rp " + f"{int(round(v)):,}".replace(",", ".")


def num(v) -> str:
    if v is None or pd.isna(v):
        v = 0
    return f"{int(round(v)):,}".replace(",", ".")


def short_rp(v) -> str:
    v = float(v)
    if abs(v) >= 1e9:
        return f"Rp {v / 1e9:.2f} M"
    if abs(v) >= 1e6:
        return f"Rp {v / 1e6:.1f} jt"
    if abs(v) >= 1e3:
        return f"Rp {v / 1e3:.0f} rb"
    return f"Rp {v:.0f}"


def growth(cur, prev):
    if prev in (0, None) or pd.isna(prev):
        return None if (cur or 0) > 0 else 0
    return (cur - prev) / prev * 100


def rgba(hex_color, a):
    h = hex_color.lstrip("#")
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return f"rgba({r},{g},{b},{a})"


def month_label(m: str) -> str:
    y, mm = str(m).split("-")
    return f"{MONTH_ID[int(mm) - 1]} {y}"


def meal_of(h) -> str:
    h = int(h)
    if 6 <= h < 11:
        return MEAL_NAMES[0]
    if 11 <= h < 15:
        return MEAL_NAMES[1]
    if 15 <= h < 18:
        return MEAL_NAMES[2]
    return MEAL_NAMES[3]


def _num(s):
    return pd.to_numeric(s, errors="coerce").fillna(0)


def _plain(series):
    return pd.to_numeric(series, errors="coerce").fillna(0).round().astype(np.int64)


def _clean_branch(s: str) -> str:
    s = re.sub(r"\s+", " ", str(s)).strip()
    t = re.sub(r"(?i)^dailah\s*", "", s).strip()
    return (t or s).title()


# ════════════════════════════════════════════════════════════
# BACA FILE  (detail / summary / arsip) - jenis file dikenali otomatis
# ════════════════════════════════════════════════════════════
DETAIL_ALIASES = {
    "transaction date": "ts_raw", "item name": "item", "menu": "item", "category": "category",
    "item sold": "qty", "qty": "qty", "net sales": "sales", "nett sales": "sales",
    "discount bill": "disc_bill", "total": "total",
}
SUMMARY_ALIASES = {
    "date": "date_raw", "item sales": "item_sales", "net sales": "net", "nett sales": "net",
    "gross sales": "gross", "average sales": "avg", "discount bill": "disc_bill",
}


def _read_raw(data: bytes, name: str) -> pd.DataFrame:
    low = name.lower()
    if low.endswith(".gz"):
        return pd.read_csv(io.BytesIO(gzip.decompress(data)), header=None, dtype=object)
    if low.endswith((".csv", ".txt")):
        return pd.read_csv(io.BytesIO(data), header=None, dtype=object, sep=None, engine="python")
    last = None
    for eng in ("openpyxl", "xlrd"):  # .xls asli (BIFF) butuh xlrd; banyak .xls POS sebenarnya xlsx
        try:
            return pd.read_excel(io.BytesIO(data), header=None, dtype=object, sheet_name=0, engine=eng)
        except Exception as e:  # noqa: BLE001
            last = e
    raise ValueError(f"File '{name}' tidak bisa dibaca sebagai Excel ({last}). "
                     f"Untuk .xls lama, pasang paket 'xlrd' atau simpan ulang sebagai .xlsx.")


def _find_header(raw: pd.DataFrame, must: set):
    for i in range(min(40, len(raw))):
        vals = {_norm(v) for v in raw.iloc[i].tolist() if pd.notna(v)}
        if must <= vals:
            return i
    return None


def _table_from(raw: pd.DataFrame, hdr: int, aliases: dict) -> pd.DataFrame:
    cols, used = [], set()
    for j, v in enumerate(raw.iloc[hdr]):
        base = str(v).strip() if pd.notna(v) else f"col_{j}"
        k = aliases.get(_norm(base))
        if k and k not in used:
            used.add(k)
            cols.append(k)
        else:
            cols.append(base)
    df = raw.iloc[hdr + 1:].reset_index(drop=True)
    df.columns = cols
    df = df.loc[:, ~pd.Index(cols).duplicated()]
    return df.dropna(how="all")


def _meta(raw: pd.DataFrame, hdr: int) -> dict:
    meta = {}
    for i in range(min(hdr, 15)):
        for v in raw.iloc[i].tolist():
            if pd.notna(v):
                m = re.match(r"\s*cabang\s*:\s*(.+)", str(v), re.I)
                if m:
                    meta["branch"] = _clean_branch(m.group(1))
    return meta


def parse_detail(raw, hdr, name):
    df = _table_from(raw, hdr, DETAIL_ALIASES)
    for c in ("qty", "sales", "total", "disc_bill"):
        if c not in df.columns:
            df[c] = 0
    if "category" not in df.columns:
        df["category"] = "(tanpa kategori)"
    tmask = df["ts_raw"].astype(str).str.strip().str.upper().eq("TOTAL")
    tot_disc = float(_num(df.loc[tmask, "disc_bill"]).sum()) if tmask.any() else 0.0
    df = df[~tmask].copy()
    df["ts"] = pd.to_datetime(df["ts_raw"], errors="coerce")
    df = df.dropna(subset=["ts"])
    df = df[df["item"].notna()].copy()
    df["item"] = df["item"].astype(str).str.replace(r"\s+", " ", regex=True).str.strip()
    df["category"] = (df["category"].fillna("(tanpa kategori)").astype(str)
                      .str.replace(r"\s+", " ", regex=True).str.strip())
    for c in ("qty", "sales", "total", "disc_bill"):
        df[c] = _num(df[c])
    if df["total"].sum() == 0:
        df["total"] = df["sales"]
    row_disc = float(df["disc_bill"].sum())
    if row_disc > 0:
        df["disc"] = df["disc_bill"]
    else:  # diskon bill hanya ada di baris TOTAL -> bagi proporsional ke semua baris
        s = float(df["sales"].sum())
        df["disc"] = df["sales"] * (tot_disc / s) if (s > 0 and tot_disc > 0) else 0.0
    df = df[["ts", "item", "category", "qty", "sales", "total", "disc"]].reset_index(drop=True)
    return {"file": name, "kind": "detail", "df": df, "meta": _meta(raw, hdr)}


def parse_summary(raw, hdr, name):
    df = _table_from(raw, hdr, SUMMARY_ALIASES)
    df = df[~df["date_raw"].astype(str).str.upper().str.contains("TOTAL", na=False)].copy()
    df["date"] = pd.to_datetime(df["date_raw"].astype(str).str[:10], errors="coerce")
    df = df.dropna(subset=["date"])
    for c in ("item_sales", "net", "gross", "avg"):
        df[c] = _num(df[c]) if c in df.columns else 0.0
    df["bills"] = np.where(df["avg"] > 0, (df["net"] / df["avg"].where(df["avg"] > 0)).round(), 0)
    df["bills"] = pd.to_numeric(df["bills"], errors="coerce").fillna(0)
    df["disc"] = (df["item_sales"] - df["net"]).clip(lower=0)
    df = df[["date", "item_sales", "disc", "net", "gross", "bills"]].reset_index(drop=True)
    return {"file": name, "kind": "summary", "df": df, "meta": _meta(raw, hdr)}


ARCHIVE_DETAIL = ["branch", "ts", "item", "category", "qty", "sales", "total", "disc"]
ARCHIVE_SUMMARY = ["branch", "date", "item_sales", "disc", "net", "gross", "bills"]


def parse_archive(raw, hdr, name):
    df = _table_from(raw, hdr, {})
    out = []
    d = df[df["_tbl"] == "detail"].copy()
    if len(d):
        d["ts"] = pd.to_datetime(d["ts"], errors="coerce")
        d = d.dropna(subset=["ts"])
        for c in ("qty", "sales", "total", "disc"):
            d[c] = _num(d[c])
        out.append({"file": name, "kind": "detail", "df": d[ARCHIVE_DETAIL].reset_index(drop=True),
                    "meta": {"fixed": True, "branch": "(arsip)"}})
    s = df[df["_tbl"] == "summary"].copy()
    if len(s):
        s["date"] = pd.to_datetime(s["date"], errors="coerce")
        s = s.dropna(subset=["date"])
        for c in ("item_sales", "disc", "net", "gross", "bills"):
            s[c] = _num(s[c])
        out.append({"file": name, "kind": "summary", "df": s[ARCHIVE_SUMMARY].reset_index(drop=True),
                    "meta": {"fixed": True, "branch": "(arsip)"}})
    return out


def _cache(fn):
    return st.cache_data(show_spinner="Membaca & membersihkan data…")(fn) if st is not None else fn


@_cache
def load_any(name: str, data: bytes) -> list:
    """Baca 1 file -> list hasil parse (arsip bisa berisi detail + summary)."""
    raw = _read_raw(data, name)
    h = _find_header(raw, {"_tbl", "branch"})
    if h is not None:
        res = parse_archive(raw, h, name)
        if res:
            return res
    h = _find_header(raw, {"transaction date", "item name"})
    if h is not None:
        return [parse_detail(raw, h, name)]
    h = _find_header(raw, {"date", "item sales", "net sales"}) or _find_header(raw, {"date", "item sales", "nett sales"})
    if h is not None:
        return [parse_summary(raw, h, name)]
    raise ValueError(f"Format file '{name}' tidak dikenali. Butuh laporan 'Sales by Item' "
                     f"(kolom Transaction Date, Item Name) atau 'Summary Sales' (kolom Date, Item Sales, Net sales).")


def guess_branches(parsed: list) -> dict:
    """file -> nama cabang. Pakai info 'Cabang :' di file; detail tanpa info dicocokkan ke summary lewat angka Item Sales harian."""
    out = {}
    summ = [p for p in parsed if p["kind"] == "summary" and p["meta"].get("branch") and not p["meta"].get("fixed")]
    for p in parsed:
        if p["meta"].get("fixed"):
            continue
        b = p["meta"].get("branch")
        if not b and p["kind"] == "detail":
            dd = p["df"].assign(date=p["df"]["ts"].dt.normalize()).groupby("date")["sales"].sum()
            for s in summ:
                ss = s["df"].set_index("date")["item_sales"]
                common = dd.index.intersection(ss.index)
                if len(common) >= 3 and np.isclose(dd[common].values, ss[common].values, rtol=0.005, atol=1000).mean() > 0.9:
                    b = s["meta"]["branch"]
                    break
        if b:
            out[p["file"]] = b
    known = sorted(set(out.values()))
    for p in parsed:
        if p["meta"].get("fixed") or p["file"] in out:
            continue
        out[p["file"]] = known[0] if len(known) == 1 else DEFAULT_BRANCH
    return out


# ════════════════════════════════════════════════════════════
# GABUNG & TURUNAN DATA
# ════════════════════════════════════════════════════════════
def _empty_det() -> pd.DataFrame:
    return pd.DataFrame({
        "branch": pd.Series(dtype=str), "ts": pd.Series(dtype="datetime64[ns]"), "item": pd.Series(dtype=str),
        "category": pd.Series(dtype=str), "qty": pd.Series(dtype=float), "sales": pd.Series(dtype=float),
        "total": pd.Series(dtype=float), "disc": pd.Series(dtype=float), "_src": pd.Series(dtype=int),
        "date": pd.Series(dtype="datetime64[ns]"), "hour": pd.Series(dtype=int), "dow": pd.Series(dtype=int),
        "month": pd.Series(dtype=str), "meal": pd.Series(dtype=str), "bill": pd.Series(dtype=int)})


DAILY_COLS = ["branch", "date", "item_sales", "disc", "net", "gross", "bills", "qty", "src"]


@dataclass
class Data:
    det: pd.DataFrame
    bills: pd.DataFrame
    daily: pd.DataFrame
    recon: pd.DataFrame
    files: pd.DataFrame
    summ: pd.DataFrame
    branches: list = field(default_factory=list)
    months: list = field(default_factory=list)
    years: list = field(default_factory=list)
    categories: list = field(default_factory=list)


def make_bills(det: pd.DataFrame) -> pd.DataFrame:
    if det.empty:
        return pd.DataFrame({c: pd.Series(dtype=t) for c, t in [
            ("bill", int), ("branch", str), ("ts", "datetime64[ns]"), ("menus", float), ("porsi", float),
            ("sales", float), ("total", float), ("disc", float), ("date", "datetime64[ns]"), ("hour", int),
            ("dow", int), ("month", str), ("meal", str)]})
    b = det.groupby("bill", sort=True).agg(
        branch=("branch", "first"), ts=("ts", "first"), menus=("item", "nunique"), porsi=("qty", "sum"),
        sales=("sales", "sum"), total=("total", "sum"), disc=("disc", "sum")).reset_index()
    b["date"] = b["ts"].dt.normalize()
    b["hour"] = b["ts"].dt.hour
    b["dow"] = b["ts"].dt.dayofweek
    b["month"] = b["date"].dt.to_period("M").astype(str)
    b["meal"] = b["hour"].map(meal_of)
    return b


def make_daily(det: pd.DataFrame, summ: pd.DataFrame):
    if len(det):
        d = det.groupby(["branch", "date"]).agg(
            item_sales=("sales", "sum"), disc=("disc", "sum"), total=("total", "sum"),
            qty=("qty", "sum"), bills=("bill", "nunique")).reset_index()
        d["net"] = d["item_sales"] - d["disc"]
        d["gross"] = d["total"] - d["disc"]
    else:
        d = pd.DataFrame({c: pd.Series(dtype=float) for c in DAILY_COLS})
        d["branch"] = d["branch"].astype(str)
        d["date"] = pd.to_datetime(d["date"])
    recon = pd.DataFrame()
    if len(summ):
        s = summ[["branch", "date", "item_sales", "disc", "net", "gross", "bills"]].copy()
        if len(d):
            recon = d[["branch", "date", "item_sales", "bills"]].merge(
                s[["branch", "date", "item_sales", "bills"]], on=["branch", "date"], suffixes=("_detail", "_summary"))
        s["_ins"] = 1
        m = d.drop(columns=["total"], errors="ignore").merge(s, on=["branch", "date"], how="outer", suffixes=("", "_s"))
        for c in ("item_sales", "disc", "net", "gross", "bills"):
            m[c] = m[c + "_s"].where(m[c + "_s"].notna(), m[c])
            m = m.drop(columns=[c + "_s"])
        m["src"] = np.where(m["_ins"].notna(), "summary", "detail")
        d = m.drop(columns=["_ins"])
    if "qty" not in d.columns:
        d["qty"] = 0.0
    d["qty"] = d["qty"].fillna(0)
    if "src" not in d.columns:
        d["src"] = "detail"
    for c in ("item_sales", "disc", "net", "gross", "bills"):
        d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0)
    return d[DAILY_COLS].sort_values(["branch", "date"]).reset_index(drop=True), recon


def build_data(parsed: list, branch_map: dict) -> Data:
    parsed = sorted(parsed, key=lambda p: 0 if p["meta"].get("fixed") else 1)  # arsip dulu; file baru menimpa
    det_l, sum_l, files = [], [], []
    for i, p in enumerate(parsed):
        df = p["df"].copy()
        if "branch" not in df.columns:
            df["branch"] = branch_map.get(p["file"], p["meta"].get("branch") or DEFAULT_BRANCH)
        df["_src"] = i
        (det_l if p["kind"] == "detail" else sum_l).append(df)
        dates = df["ts"].dt.normalize() if p["kind"] == "detail" else df["date"]
        files.append({"File": p["file"], "Jenis": "Sales by Item" if p["kind"] == "detail" else "Summary Sales",
                      "Cabang": ", ".join(sorted(df["branch"].unique())), "Baris": len(df),
                      "Dari": dates.min().date() if len(df) else None, "Sampai": dates.max().date() if len(df) else None})
    det = pd.concat(det_l, ignore_index=True) if det_l else _empty_det()
    if len(det):
        det["date"] = det["ts"].dt.normalize()
        last = det.groupby(["branch", "date"])["_src"].transform("max")
        det = det[det["_src"] == last].copy()
        det["hour"] = det["ts"].dt.hour
        det["dow"] = det["ts"].dt.dayofweek
        det["month"] = det["date"].dt.to_period("M").astype(str)
        det["meal"] = det["hour"].map(meal_of)
        det["bill"] = det.groupby(["branch", "ts"]).ngroup()
        det = det.reset_index(drop=True)
    summ = pd.concat(sum_l, ignore_index=True) if sum_l else pd.DataFrame(
        columns=["branch", "date", "item_sales", "disc", "net", "gross", "bills", "_src"])
    if len(summ):
        summ = summ.sort_values("_src").drop_duplicates(["branch", "date"], keep="last").reset_index(drop=True)
    bills = make_bills(det)
    daily, recon = make_daily(det, summ)
    branches = sorted(set(daily["branch"]) | set(det["branch"]))
    months = sorted(daily["date"].dt.to_period("M").astype(str).unique(), reverse=True) if len(daily) else []
    years = sorted({int(m[:4]) for m in months}, reverse=True)
    cats = sorted({ncat(c) for c in det["category"]}) if len(det) else []
    return Data(det=det, bills=bills, daily=daily, recon=recon, files=pd.DataFrame(files), summ=summ,
                branches=branches, months=months, years=years, categories=cats)


def default_group_of(cat: str) -> str:
    c = ncat(cat)
    for g, lst in DEFAULT_GROUPS.items():
        if c in lst:
            return g
    return "Lainnya"


def apply_groups(det: pd.DataFrame, gmap: dict) -> pd.DataFrame:
    det = det.copy()
    det["grp"] = det["category"].map(lambda c: gmap.get(ncat(c), default_group_of(c))) if len(det) else pd.Series(dtype=str)
    return det


def export_archive(data: Data) -> bytes:
    """Gabungan semua data -> 1 file .csv.gz. Bulan depan cukup upload arsip ini + file bulan baru."""
    parts = []
    if len(data.det):
        d = data.det[ARCHIVE_DETAIL].copy()
        d.insert(0, "_tbl", "detail")
        parts.append(d)
    if len(data.summ):
        s = data.summ[ARCHIVE_SUMMARY].copy()
        s.insert(0, "_tbl", "summary")
        parts.append(s)
    df = pd.concat(parts, ignore_index=True) if parts else pd.DataFrame(columns=["_tbl"] + ARCHIVE_DETAIL)
    return gzip.compress(df.to_csv(index=False).encode("utf-8"))


# ════════════════════════════════════════════════════════════
# VIEW (data terfilter cabang + tanggal) & KPI
# ════════════════════════════════════════════════════════════
@dataclass
class View:
    label: str
    daily: pd.DataFrame
    bills: pd.DataFrame
    det: pd.DataFrame


def make_view(data: Data, det_grp: pd.DataFrame, branch: str, d0, d1, label: str) -> View:
    d0, d1 = pd.Timestamp(d0).normalize(), pd.Timestamp(d1).normalize()

    def sel(df):
        if df is None or df.empty:
            return df
        m = (df["date"] >= d0) & (df["date"] <= d1)
        if branch != ALL_BRANCH:
            m &= df["branch"] == branch
        return df[m]
    return View(label, sel(data.daily), sel(data.bills), sel(det_grp))


def _has(df) -> bool:
    return df is not None and len(df) > 0


def calc_kpis(v: View):
    d, b, det = v.daily, v.bills, v.det
    if not _has(d):
        return None
    rev, txn = float(d["net"].sum()), float(d["bills"].sum())
    k = {"revenue": rev, "txn": txn, "avg_bill": rev / txn if txn else 0.0}
    g = float(d["gross"].sum())
    k["revenue_total"] = g if g > 0 else None
    k["disc"] = float(d["disc"].sum()) if d["disc"].sum() > 0 else None
    per_day = d.groupby("date")["net"].sum()
    days = int((per_day > 0).sum())
    k["active_days"] = days or None
    k["rev_day"] = rev / days if days else None
    k["items"] = float(det["qty"].sum()) if _has(det) else None
    if _has(b):
        k["basket"] = float(b["menus"].mean())
        k["basket_med"] = float(b["menus"].median())
        k["porsi_bill"] = float(b["porsi"].mean())
        k["peak_hour"] = f"{int(b.groupby('hour').size().idxmax()):02d}:00"
    else:
        k["basket"] = k["basket_med"] = k["porsi_bill"] = k["peak_hour"] = None
    dd = d.assign(Day=d["date"].dt.dayofweek.map(DOW_ID)).groupby("Day")["bills"].sum()
    k["peak_day"] = str(dd.idxmax()) if dd.sum() > 0 else None
    return k


KPI_DEFS = {
    "revenue": ("💰 Revenue (Net Sales)", rp, C4),
    "revenue_total": ("🧾 Revenue + Service & Pajak", rp, C1),
    "txn": ("🧾 Total Transaksi (Bill)", num, C1),
    "avg_bill": ("💵 Avg / Bill", rp, C3),
    "basket": ("🛒 Basket Size (jenis menu / bill)", lambda x: f"{x:.1f}", C5),
    "basket_med": ("🛒 Basket Size — median", lambda x: f"{x:.0f}", C5),
    "porsi_bill": ("🍽️ Porsi / Bill (total qty)", lambda x: f"{x:.1f}", C2),
    "items": ("🍜 Total Item Terjual", num, C2),
    "rev_day": ("📈 Revenue / Hari Aktif", rp, "#4361EE"),
    "active_days": ("📅 Hari Aktif", lambda x: f"{int(x)} hari", C6),
    "disc": ("🏷️ Diskon Bill", rp, "#8D99AE"),
    "peak_hour": ("⏰ Jam Teramai", str, C1),
    "peak_day": ("📆 Hari Teramai", str, C4),
}
DEFAULT_KPIS = ["revenue", "revenue_total", "txn", "avg_bill", "basket", "items", "peak_hour", "active_days"]
KPI_HELP = ("Basket Size = rata-rata JENIS MENU berbeda dalam 1 bill (1 bill = semua baris dengan jam:menit:detik sama). "
            "Porsi/Bill = total qty — bisa membengkak karena pesanan katering, jadi dipisah.")


def _is_num(x):
    return isinstance(x, (int, float, np.integer, np.floating)) and not isinstance(x, bool)


def build_cards(kA, kB, cfg, la, lb):
    cards, skipped = [], []
    for key in cfg["kpis"]:
        label, fmt, color = KPI_DEFS[key]
        if kA is None or kA.get(key) is None:
            skipped.append(label)
            continue
        card = {"label": label, "value": fmt(kA[key]), "sub": la, "color": color, "cmp": None}
        if kB is not None and kB.get(key) is not None:
            card["cmp"] = f'{fmt(kB[key])} <span style="color:#999">({lb})</span>'
            if _is_num(kA[key]) and _is_num(kB[key]):
                pct = growth(kA[key], kB[key])
                if pct is None:
                    card.update(gtext="NEW DATA", gcolor=cfg["c_up"])
                elif pct > 0:
                    card.update(gtext=f"▲ {pct:.1f}%", gcolor=cfg["c_up"])
                elif pct < 0:
                    card.update(gtext=f"▼ {abs(pct):.1f}%", gcolor=cfg["c_down"])
                else:
                    card.update(gtext="— 0.0%", gcolor=NEUTRAL)
            else:
                card.update(gtext="", gcolor=NEUTRAL)
        cards.append(card)
    return cards, skipped


def cards_html(cards) -> str:
    out = ['<div class="kgrid">']
    for c in cards:
        h = f'<div class="kpi" style="border-top-color:{c["color"]}"><div class="l">{c["label"]}</div>'
        h += f'<div class="v" style="color:#2D2D2D">{c["value"]}</div><div class="p">{c["sub"]}</div>'
        if c.get("cmp") is not None:
            h += f'<div class="c">vs {c["cmp"]}</div>'
            if c.get("gtext"):
                h += f'<div class="g" style="color:{c["gcolor"]}">{c["gtext"]}</div>'
        out.append(h + "</div>")
    out.append("</div>")
    return "".join(out)


# ════════════════════════════════════════════════════════════
# CHART
# ════════════════════════════════════════════════════════════
@dataclass
class Ctx:
    ca: str = DEFAULT_A
    cb: str = DEFAULT_B
    subtitle: str = ""
    topn: int = 10
    excl: list = field(default_factory=list)
    show_ma: bool = True
    rank_by: str = "A"
    align: str = "index"


def style(fig, title, sub="", h=380, legend=True, lm=10):
    t = f"<b>{title}</b>" + (f"<br><sup>{sub}</sup>" if sub else "")
    fig.update_layout(
        title=dict(text=t, font=dict(size=14, color="#2D2D2D"), x=0.01, xanchor="left"),
        paper_bgcolor=BG, plot_bgcolor="#FFFFFF", font=dict(color="#2D2D2D", family="Arial", size=11),
        height=h, margin=dict(t=85 if sub else 55, b=70 if legend else 40, l=lm, r=14), showlegend=legend,
        legend=dict(orientation="h", yanchor="top", y=-0.15, xanchor="left", x=0),
        separators=",.", dragmode=False, hovermode="closest", autosize=True)
    fig.update_xaxes(gridcolor="#E0E0E0", zerolinecolor="#CCCCCC", color="#555", fixedrange=True, automargin=True)
    fig.update_yaxes(gridcolor="#E0E0E0", zerolinecolor="#CCCCCC", color="#555", fixedrange=True, automargin=True)
    return fig


def _pairs(A, B, c):
    out = [(A, A.label, c.ca)]
    if B is not None:
        out.append((B, B.label, c.cb))
    return out


def _uniq_label(keys, n=28):
    seen, out = set(), []
    for k in keys:
        lab = k if len(k) <= n else k[:n - 1] + "…"
        while lab in seen:
            lab += "​"
        seen.add(lab)
        out.append(lab)
    return out


# ── Harian ──
def daily_series(v: View):
    d = v.daily
    if not _has(d):
        return None
    g = d.groupby("date").agg(Revenue=("net", "sum"), Txn=("bills", "sum"))
    full = pd.date_range(g.index.min(), g.index.max())
    g = g.reindex(full, fill_value=0).rename_axis("Date").reset_index()
    g["Day"] = np.arange(1, len(g) + 1)
    g["Hover"] = g["Date"].dt.strftime("%d-%m-%Y") + " (" + g["Date"].dt.dayofweek.map(dict(enumerate(DAY_SHORT))) + ")"
    return g


def _daily(A, B, c, title, metric):
    tabs = [(daily_series(v), lab, col) for v, lab, col in _pairs(A, B, c)]
    if tabs[0][0] is None:
        return None
    idx_mode = B is not None and c.align == "index"
    money = metric == "Revenue"
    fig = go.Figure()
    for d, lab, col in tabs:
        if d is None:
            continue
        x = d["Day"] if idx_mode else d["Date"]
        fig.add_trace(go.Bar(
            x=x, y=d[metric], name=lab, marker_color=rgba(col, 0.55 if c.show_ma else 0.9), customdata=d["Hover"],
            hovertemplate=f"{lab}<br>%{{customdata}}<br>{'Rp ' if money else ''}%{{y:,.0f}}<extra></extra>"))
        if c.show_ma:
            fig.add_trace(go.Scatter(
                x=x, y=d[metric].rolling(7, min_periods=1).mean(), name=f"MA-7 {lab}", mode="lines",
                line=dict(color=col, width=2.5, dash="dot"),
                hovertemplate=f"MA-7 {lab}<br>{'Rp ' if money else ''}%{{y:,.0f}}<extra></extra>"))
    fig.update_layout(barmode="group")
    if idx_mode:
        fig.update_xaxes(title_text="Hari ke-")
    return style(fig, title, c.subtitle, 360)


def ch_daily_rev(A, B, c, t):
    return _daily(A, B, c, t, "Revenue")


def ch_daily_txn(A, B, c, t):
    return _daily(A, B, c, t, "Txn")


# ── Jam / hari / meal ──
def hour_table(v: View):
    if not _has(v.bills):
        return None
    g = v.bills.groupby("hour").agg(Revenue=("sales", "sum"), Txn=("bill", "count"))
    g.index = g.index.astype(int)
    return g


def _hour(A, B, c, title, metric):
    tabs = [(hour_table(v), lab, col) for v, lab, col in _pairs(A, B, c)]
    hrs = sorted(set().union(*[set(t.index) for t, _, _ in tabs if t is not None]))
    if not hrs:
        return None
    labels = [f"{h:02d}:00" for h in hrs]
    single = B is None
    fig = go.Figure()
    for t, lab, col in tabs:
        if t is None:
            continue
        t = t.reindex(hrs)
        if metric == "Txn":
            y = t["Txn"].fillna(0)
            colors = [MEAL_COLORS[meal_of(h)] for h in hrs] if single else col
            fig.add_trace(go.Bar(x=labels, y=y, name=lab, marker_color=colors, text=y if single else None,
                                 textposition="outside", textfont=dict(size=9),
                                 hovertemplate=f"{lab}<br>%{{x}}<br>%{{y:,.0f}} bill<extra></extra>"))
        else:
            y = t["Revenue"].fillna(0) if metric == "Revenue" else (t["Revenue"] / t["Txn"].where(t["Txn"] > 0))
            fig.add_trace(go.Scatter(x=labels, y=y, name=lab, mode="lines+markers", line=dict(color=col, width=2.5),
                                     fill="tozeroy" if single else None, fillcolor=rgba(col, 0.15),
                                     hovertemplate=f"{lab}<br>%{{x}}<br>Rp %{{y:,.0f}}<extra></extra>"))
    fig.update_layout(barmode="group")
    return style(fig, title, c.subtitle, 340)


def ch_hour_txn(A, B, c, t):
    return _hour(A, B, c, t, "Txn")


def ch_hour_rev(A, B, c, t):
    return _hour(A, B, c, t, "Revenue")


def ch_hour_avg(A, B, c, t):
    return _hour(A, B, c, t, "Avg")


def dow_table(v: View):
    if not _has(v.daily):
        return None
    d = v.daily.assign(Day=v.daily["date"].dt.dayofweek.map(DOW_ID))
    return d.groupby("Day").agg(Revenue=("net", "sum"), Txn=("bills", "sum")).reindex(DAY_ORDER_ID).fillna(0)


def _dow(A, B, c, title, metric):
    fig = go.Figure()
    single = B is None
    for v, lab, col in _pairs(A, B, c):
        g = dow_table(v)
        if g is None:
            continue
        y = g[metric]
        colors = col
        if single:
            top3 = set(y.nlargest(3).index)
            colors = [col if d in top3 else "#BBBBBB" for d in y.index]
        fig.add_trace(go.Bar(x=DAY_SHORT, y=y, name=lab, marker_color=colors, text=y if single else None,
                             textposition="outside", textfont=dict(size=9), customdata=DAY_ORDER_ID,
                             hovertemplate=f"{lab}<br>%{{customdata}}<br>{'Rp ' if metric == 'Revenue' else ''}%{{y:,.0f}}<extra></extra>"))
    if not fig.data:
        return None
    fig.update_layout(barmode="group")
    return style(fig, title, c.subtitle, 340)


def ch_dow_txn(A, B, c, t):
    return _dow(A, B, c, t, "Txn")


def ch_dow_rev(A, B, c, t):
    return _dow(A, B, c, t, "Revenue")


def meal_table(v: View):
    if not _has(v.bills):
        return None
    g = v.bills.groupby("meal").agg(Txn=("bill", "count"), Revenue=("sales", "sum")).reindex(MEAL_NAMES).fillna(0)
    g["Avg"] = g["Revenue"] / g["Txn"].where(g["Txn"] > 0)
    return g


def ch_meal(A, B, c, title):
    fig = go.Figure()
    for v, lab, col in _pairs(A, B, c):
        g = meal_table(v)
        if g is None:
            continue
        pct = g["Txn"] / g["Txn"].sum() * 100 if g["Txn"].sum() else g["Txn"]
        fig.add_trace(go.Bar(
            x=MEAL_NAMES, y=g["Txn"], name=lab, marker_color=[MEAL_COLORS[m] for m in MEAL_NAMES] if B is None else col,
            text=[f"{p:.0f}%" for p in pct] if B is None else None, textposition="outside", textfont=dict(size=10),
            customdata=g["Avg"].fillna(0),
            hovertemplate=f"{lab}<br>%{{x}}<br>%{{y:,.0f}} bill<br>Avg/bill Rp %{{customdata:,.0f}}<extra></extra>"))
    if not fig.data:
        return None
    fig.update_layout(barmode="group")
    return style(fig, title, c.subtitle, 340, legend=B is not None)


def ch_heatmap(A, B, c, title):
    items = [(v.bills, lab) for v, lab, _ in _pairs(A, B, c) if _has(v.bills)]
    if not items:
        return None
    pivs = []
    for b, lab in items:
        p = b.assign(Day=b["dow"].map(DOW_ID)).groupby(["Day", "hour"])["bill"].count().unstack(fill_value=0)
        pivs.append(p)
    hrs = sorted(set().union(*[set(int(h) for h in p.columns) for p in pivs]))
    pivs = [p.rename(columns=int).reindex(index=DAY_ORDER_ID, columns=hrs, fill_value=0) for p in pivs]
    zmax = max(float(p.values.max()) for p in pivs)
    n = len(pivs)
    fig = make_subplots(rows=n, cols=1, subplot_titles=[lab for _, lab in items] if n > 1 else None,
                        vertical_spacing=0.12)
    for i, p in enumerate(pivs, start=1):
        fig.add_trace(go.Heatmap(
            z=p.values, x=[f"{h:02d}" for h in hrs], y=DAY_SHORT, zmin=0, zmax=zmax,
            colorscale=[[0, BG], [0.3, C3], [0.7, C2], [1, C1]], showscale=(i == n), xgap=1, ygap=1,
            text=p.values.astype(int), texttemplate="%{text}", textfont=dict(size=9),
            hovertemplate="%{y} jam %{x}:00<br>%{z} bill<extra></extra>"), row=i, col=1)
    fig.update_yaxes(autorange="reversed")
    return style(fig, title, c.subtitle, 280 * n + 40, legend=False)


def ch_basket(A, B, c, title):
    fig = go.Figure()
    cap = 20
    pct_mode = B is not None
    for v, lab, col in _pairs(A, B, c):
        if not _has(v.bills):
            continue
        n = v.bills["menus"].clip(upper=cap)
        dist = n.value_counts().sort_index()
        y = dist / dist.sum() * 100 if pct_mode else dist
        fig.add_trace(go.Bar(x=dist.index, y=y.values, name=lab, marker_color=col,
                             hovertemplate=f"{lab}<br>%{{x}} jenis menu / bill<br>%{{y:,.1f}}{'%' if pct_mode else ' bill'}<extra></extra>"))
    if not fig.data:
        return None
    fig.update_layout(barmode="group")
    fig.update_xaxes(title_text="Jenis menu per bill (20 = 20 atau lebih)", dtick=2)
    fig.update_yaxes(title_text="% bill" if pct_mode else "Jumlah bill")
    return style(fig, title, c.subtitle, 340, legend=pct_mode)


def ch_groups(A, B, c, title):
    tabs = []
    for v, lab, _ in _pairs(A, B, c):
        if _has(v.det):
            g = v.det.groupby("grp")["sales"].sum()
            tabs.append((g[g > 0], lab))
    if not tabs:
        return None
    n = len(tabs)
    fig = make_subplots(rows=n, cols=1, specs=[[{"type": "domain"}]] * n,
                        subplot_titles=[lab for _, lab in tabs] if n > 1 else None)
    for i, (g, lab) in enumerate(tabs, start=1):
        fig.add_trace(go.Pie(labels=list(g.index), values=list(g.values), hole=0.45, name=lab, sort=False,
                             marker_colors=[GROUP_COLORS.get(k, "#8D99AE") for k in g.index],
                             textinfo="label+percent", textposition="inside",
                             hovertemplate=f"{lab}<br>%{{label}}<br>Rp %{{value:,.0f}}<extra></extra>"), row=i, col=1)
    return style(fig, title, c.subtitle, 330 * n, legend=True)


# ── Menu ──
def _excl_mask(s: pd.Series, terms) -> pd.Series:
    m = pd.Series(False, index=s.index)
    for t in terms:
        m |= s.str.upper().str.contains(t.upper(), regex=False, na=False)
    return m


def _menu_base(v: View, group, excl):
    d = v.det
    if not _has(d):
        return None
    if group not in (None, "(Semua)"):
        d = d[d["grp"] == group]
    if excl:
        d = d[~_excl_mask(d["item"], excl)]
    return d if len(d) else None


def _menu_series(v, group, by, excl):
    d = _menu_base(v, group, excl)
    if d is None:
        return None
    return d.groupby("item")["sales" if by == "Revenue" else "qty"].sum()


def menu_table(v: View, group, by, topn, excl, asc=False):
    d = _menu_base(v, group, excl)
    if d is None:
        return None
    g = d.groupby("item").agg(Qty=("qty", "sum"), Revenue=("sales", "sum"), Bill=("bill", "nunique"))
    tot = g["Revenue"].sum()
    g["Pct"] = (g["Revenue"] / tot * 100).round(1) if tot else 0.0
    key = "Revenue" if by == "Revenue" else "Qty"
    g = g.sort_values([key, "Revenue"], ascending=[asc, asc]).head(topn)
    ph = d.groupby(["item", "hour"])["qty"].sum().reset_index()
    ph = ph.loc[ph.groupby("item")["qty"].idxmax()].set_index("item")["hour"]
    g["Jam"] = [f"{int(ph.get(k, 0)):02d}:00" for k in g.index]
    g = g.reset_index().rename(columns={"item": "Menu", "Bill": "Muncul di Bill", "Pct": "% Grup", "Jam": "Jam Puncak"})
    g["Qty"], g["Revenue"], g["Muncul di Bill"] = _plain(g["Qty"]), _plain(g["Revenue"]), _plain(g["Muncul di Bill"])
    g.insert(0, "#", np.arange(1, len(g) + 1))
    return g


def _hbar_data(A, B, c, group, by, asc=False):
    sa = _menu_series(A, group, by, c.excl)
    sb = _menu_series(B, group, by, c.excl) if B is not None else None
    if sa is None or sa.empty:
        return None
    base = sa if (sb is None or c.rank_by == "A") else sa.add(sb, fill_value=0)
    keys = base.sort_values(ascending=asc).head(c.topn).index.tolist()
    return keys, sa, sb


def ch_top(A, B, c, title, group, by, asc=False):
    r = _hbar_data(A, B, c, group, by, asc)
    if r is None:
        return None
    keys, sa, sb = r
    labels = _uniq_label(keys)
    money = by == "Revenue"
    fig = go.Figure()
    for s, lab, col in [(sa, A.label, c.ca), (sb, B.label if B is not None else "", c.cb)]:
        if s is None:
            continue
        y = s.reindex(keys).fillna(0)
        fig.add_trace(go.Bar(
            y=labels, x=y.values, orientation="h", name=lab, marker_color=col, customdata=keys,
            text=[short_rp(x) if money else num(x) for x in y.values], textposition="auto", textfont=dict(size=10),
            hovertemplate=f"{lab}<br>%{{customdata}}<br>{'Rp ' if money else ''}%{{x:,.0f}}{'' if money else ' porsi'}<extra></extra>"))
    fig.update_layout(barmode="group")
    fig.update_yaxes(autorange="reversed", tickfont=dict(size=10))
    h = 110 + len(keys) * (26 if B is None else 44)
    return style(fig, title, c.subtitle, max(h, 300), legend=B is not None)


def compare_menu_table(A, B, c, group, by, asc=False):
    r = _hbar_data(A, B, c, group, by, asc)
    if r is None:
        return None
    keys, sa, sb = r
    df = pd.DataFrame({"Menu": keys, A.label: _plain(sa.reindex(keys)).values})
    if sb is not None:
        lb = B.label if B.label != A.label else B.label + " (2)"
        df[lb] = _plain(sb.reindex(keys)).values
    return df


def meal_group_table(v: View, group, topn, excl, by="Qty"):
    d = _menu_base(v, group, excl)
    if d is None:
        return None
    col = "qty" if by == "Qty" else "sales"
    cols = {}
    for mp in MEAL_NAMES:
        s = d[d["meal"] == mp].groupby("item")[col].sum().sort_values(ascending=False).head(topn)
        cells = [f"{k} ({num(x)})" if by == "Qty" else f"{k} ({short_rp(x)})" for k, x in s.items()]
        cols[mp] = cells + [""] * (topn - len(cells))
    out = pd.DataFrame(cols)
    out.insert(0, "#", np.arange(1, topn + 1))
    return out


def ch_menu_meal_heat(A, c, title, group, excl, n=12):
    d = _menu_base(A, group, excl)
    if d is None:
        return None
    top = d.groupby("item")["qty"].sum().sort_values(ascending=False).head(n).index.tolist()
    p = d[d["item"].isin(top)].groupby(["item", "meal"])["qty"].sum().unstack(fill_value=0)
    p = p.reindex(index=top, columns=MEAL_NAMES, fill_value=0)
    fig = go.Figure(go.Heatmap(
        z=p.values, x=["Pagi", "Siang", "Sore", "Malam"], y=_uniq_label(top, 26), customdata=np.array([top] * 4).T,
        colorscale=[[0, BG], [0.3, C3], [0.7, C2], [1, C1]], xgap=1, ygap=1, showscale=False,
        text=p.values.astype(int), texttemplate="%{text}", textfont=dict(size=10),
        hovertemplate="%{customdata}<br>%{x}<br>%{z} porsi<extra></extra>"))
    fig.update_yaxes(autorange="reversed", tickfont=dict(size=10))
    return style(fig, title, c.subtitle, 110 + len(top) * 28, legend=False)


# ── Tahunan ──
def monthly_frame(v: View, year: int) -> pd.DataFrame:
    months = [f"{year}-{m:02d}" for m in range(1, 13)]
    out = pd.DataFrame(index=months)
    if _has(v.daily):
        d = v.daily.assign(month=v.daily["date"].dt.to_period("M").astype(str))
        g = d.groupby("month").agg(Revenue=("net", "sum"), Txn=("bills", "sum"), Gross=("gross", "sum"))
        per_day = d.groupby(["month", "date"])["net"].sum()  # hari aktif = tanggal unik (bukan cabang-hari)
        g["Days"] = (per_day > 0).groupby(level=0).sum()
        out = out.join(g)
    for c in ("Revenue", "Txn", "Gross", "Days"):
        if c not in out.columns:
            out[c] = np.nan
    if _has(v.bills):
        out = out.join(v.bills.groupby("month").agg(Basket=("menus", "mean"), Porsi=("porsi", "mean")))
    if _has(v.det):
        out = out.join(v.det.groupby("month")["qty"].sum().rename("Items"))
    for c in ("Basket", "Porsi", "Items"):
        if c not in out.columns:
            out[c] = np.nan
    out["Avg"] = out["Revenue"] / out["Txn"].where(out["Txn"] > 0)
    out["RevDay"] = out["Revenue"] / out["Days"].where(out["Days"] > 0)
    prev = out["Revenue"].shift(1)
    out["MoM"] = np.where((prev > 0) & (out["Revenue"] > 0), (out["Revenue"] - prev) / prev * 100, np.nan)
    out["has"] = out["Revenue"].fillna(0) > 0
    return out


def monthly_display(m: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for i, (idx, r) in enumerate(m.iterrows()):
        if not r["has"]:
            rows.append({"Bulan": MONTH_ID[i], "Revenue": "", "Transaksi": "", "Avg / Bill": "", "Basket Size": "",
                         "Item": "", "Hari Aktif": "", "Rev / Hari": "", "vs Bln Lalu": ""})
            continue
        rows.append({
            "Bulan": MONTH_ID[i], "Revenue": int(round(r["Revenue"])), "Transaksi": int(round(r["Txn"])),
            "Avg / Bill": int(round(r["Avg"])) if pd.notna(r["Avg"]) else "",
            "Basket Size": round(float(r["Basket"]), 1) if pd.notna(r["Basket"]) else "",
            "Item": int(round(r["Items"])) if pd.notna(r["Items"]) else "",
            "Hari Aktif": int(r["Days"]), "Rev / Hari": int(round(r["RevDay"])),
            "vs Bln Lalu": f"{r['MoM']:+.1f}%" if pd.notna(r["MoM"]) else ""})
    return pd.DataFrame(rows)


def _year_bar(m, col, title, c, money=True, fmt=None):
    ok = m[m["has"]]
    if ok.empty:
        return None
    xs = [MONTH_ID[int(i[-2:]) - 1] for i in ok.index]
    ys = ok[col]
    if fmt is None:
        fmt = (lambda x: f"{x / 1e6:.0f}jt") if money else (lambda x: f"{x:,.0f}".replace(",", "."))
    fig = go.Figure(go.Bar(x=xs, y=ys, marker_color=c.ca, text=[fmt(x) for x in ys], textposition="outside",
                           textfont=dict(size=9), hovertemplate=f"%{{x}}<br>{'Rp ' if money else ''}%{{y:,.0f}}<extra></extra>"))
    fig.update_xaxes(categoryorder="array", categoryarray=MONTH_ID)
    return style(fig, title, c.subtitle, 320, legend=False)


def _year_line(m, col, title, c, dec=0, money=False):
    ok = m[m["has"] & m[col].notna()]
    if ok.empty:
        return None
    xs = [MONTH_ID[int(i[-2:]) - 1] for i in ok.index]
    fig = go.Figure(go.Scatter(x=xs, y=ok[col], mode="lines+markers+text", line=dict(color=c.ca, width=2.5),
                               text=[(f"{x:.{dec}f}" if not money else f"{x / 1e3:.0f}rb") for x in ok[col]],
                               textposition="top center", textfont=dict(size=9),
                               hovertemplate=f"%{{x}}<br>{'Rp ' if money else ''}%{{y:,.{dec}f}}<extra></extra>"))
    fig.update_xaxes(categoryorder="array", categoryarray=MONTH_ID)
    return style(fig, title, c.subtitle, 320, legend=False)


def ch_year_mix(v: View, year, c, title):
    if not _has(v.det):
        return None
    g = v.det.groupby(["month", "grp"])["sales"].sum().unstack(fill_value=0)
    if g.empty:
        return None
    fig = go.Figure()
    xs = [MONTH_ID[int(i[-2:]) - 1] for i in g.index]
    for grp in [x for x in GROUP_ORDER if x in g.columns]:
        fig.add_trace(go.Bar(x=xs, y=g[grp], name=grp, marker_color=GROUP_COLORS.get(grp, "#8D99AE"),
                             hovertemplate=f"{grp}<br>%{{x}}<br>Rp %{{y:,.0f}}<extra></extra>"))
    fig.update_layout(barmode="stack", barnorm="percent")
    fig.update_xaxes(categoryorder="array", categoryarray=MONTH_ID)
    return style(fig, title, c.subtitle, 360)


def ch_year_branch(v: View, year, c, title):
    d = v.daily
    if not _has(d) or d["branch"].nunique() < 2:
        return None
    g = d.assign(month=d["date"].dt.to_period("M").astype(str)).groupby(["month", "branch"])["net"].sum().unstack(fill_value=0)
    fig = go.Figure()
    xs = [MONTH_ID[int(i[-2:]) - 1] for i in g.index]
    for i, b in enumerate(g.columns):
        fig.add_trace(go.Bar(x=xs, y=g[b], name=b, marker_color=[C1, C4, C5, C2, C6][i % 5],
                             hovertemplate=f"{b}<br>%{{x}}<br>Rp %{{y:,.0f}}<extra></extra>"))
    fig.update_layout(barmode="group")
    fig.update_xaxes(categoryorder="array", categoryarray=MONTH_ID)
    return style(fig, title, c.subtitle, 340)


def top_by_month(v: View, groups, excl, year, by="Qty") -> pd.DataFrame | None:
    if not _has(v.det):
        return None
    col = "qty" if by == "Qty" else "sales"
    rows = []
    for mi in range(1, 13):
        mkey = f"{year}-{mi:02d}"
        dm = v.det[v.det["month"] == mkey]
        if dm.empty:
            continue
        row = {"Bulan": MONTH_ID[mi - 1]}
        for g in groups:
            d = dm[dm["grp"] == g]
            if excl:
                d = d[~_excl_mask(d["item"], excl)]
            if d.empty:
                row[g] = ""
                continue
            s = d.groupby("item")[col].sum().sort_values(ascending=False)
            row[g] = f"{s.index[0]} ({num(s.iloc[0]) if by == 'Qty' else short_rp(s.iloc[0])})"
        rows.append(row)
    return pd.DataFrame(rows) if rows else None


def ch_menu_month_heat(v: View, year, c, title, group, excl, n=15):
    d = _menu_base(v, group, excl)
    if d is None:
        return None
    d = d[d["month"].str.startswith(str(year))]
    if d.empty:
        return None
    top = d.groupby("item")["qty"].sum().sort_values(ascending=False).head(n).index.tolist()
    p = d[d["item"].isin(top)].groupby(["item", "month"])["qty"].sum().unstack(fill_value=0)
    months = [f"{year}-{m:02d}" for m in range(1, 13)]
    p = p.reindex(index=top, columns=months, fill_value=0)
    fig = go.Figure(go.Heatmap(
        z=p.values, x=MONTH_ID, y=_uniq_label(top, 24), customdata=np.array([top] * 12).T,
        colorscale=[[0, BG], [0.3, C3], [0.7, C2], [1, C1]], xgap=1, ygap=1, showscale=False,
        text=p.values.astype(int), texttemplate="%{text}", textfont=dict(size=8),
        hovertemplate="%{customdata}<br>%{x}<br>%{z} porsi<extra></extra>"))
    fig.update_yaxes(autorange="reversed", tickfont=dict(size=10))
    return style(fig, title, c.subtitle, 120 + len(top) * 26, legend=False)


# ════════════════════════════════════════════════════════════
# UI (Streamlit & HTML memakai fungsi render yang SAMA)
# ════════════════════════════════════════════════════════════
def show_fig(fig, key):
    kw = dict(theme=None, key=key, config=PLOT_CONFIG)
    if "width" in inspect.signature(st.plotly_chart).parameters:
        st.plotly_chart(fig, width="stretch", **kw)
    else:
        st.plotly_chart(fig, use_container_width=True, **kw)


def show_table(df, key):
    with st.expander("📋 Tabel angka (copy ke Canva / Excel)"):
        cfgs = {c_: st.column_config.NumberColumn(format="%d") for c_ in df.columns
                if pd.api.types.is_integer_dtype(df[c_])}
        st.dataframe(df, hide_index=True, column_config=cfgs)
        st.caption("Angka polos tanpa 'Rp'. Klik ikon copy di pojok kotak di bawah lalu paste ke Canva / Excel.")
        st.code(df.to_csv(sep="\t", index=False), language=None)


class StUI:
    interactive = True

    def __init__(self, names, tables=True):
        self.tabs = dict(zip(names, st.tabs(names)))
        self.tables = tables

    @contextmanager
    def section(self, name, **_):
        with self.tabs[name]:
            yield

    def h3(self, text):
        st.subheader(text)

    def note(self, text):
        st.caption(text)

    def cards(self, cards):
        st.markdown(cards_html(cards), unsafe_allow_html=True)

    def fig(self, fig, key, table=None):
        show_fig(fig, key)
        if table is not None and self.tables and len(table):
            show_table(table, key)

    def table(self, df, key):
        st.dataframe(df, hide_index=True)

    def pick_multi(self, label, options, default, key):
        return st.multiselect(label, options, default, key=key)

    def pick_one(self, label, options, default, key):
        return st.radio(label, options, index=options.index(default), horizontal=True, key=key)

    def pick_hours(self, label, lo, hi, default, key):
        return st.slider(label, lo, hi, default, key=key)

    def pick_year(self, years, key):
        return st.selectbox("Tahun", years, key=key)


class HtmlUI:
    interactive = False

    def __init__(self, title, offline=False):
        self.title, self.parts, self.nav, self.first, self.offline = title, [], [], True, offline

    @contextmanager
    def section(self, name, open_=True):
        sid = "s%d" % len(self.nav)
        self.nav.append((sid, name))
        self.parts.append(f'<section id="{sid}"><details {"open" if open_ else ""}><summary>{name}</summary>')
        yield
        self.parts.append("</details></section>")

    def h3(self, text):
        self.parts.append(f"<h3>{text}</h3>")

    def note(self, text):
        self.parts.append(f'<p class="note">{text}</p>')

    def cards(self, cards):
        self.parts.append(cards_html(cards))

    def fig(self, fig, key, table=None):
        inc = (True if self.offline else "cdn") if self.first else False
        self.first = False
        h = getattr(fig.layout, "height", None) or 360
        self.parts.append(fig.to_html(full_html=False, include_plotlyjs=inc, config=PLOT_CONFIG,
                                      default_height=f"{h}px", default_width="100%"))
        if table is not None and len(table):
            self.table(table, key)

    def table(self, df, key):
        self.parts.append('<div class="tw">' + df.to_html(index=False, border=0, classes="tbl", escape=True) + "</div>")

    def pick_multi(self, label, options, default, key):
        return default

    def pick_one(self, label, options, default, key):
        return default

    def pick_hours(self, label, lo, hi, default, key):
        return default

    def pick_year(self, years, key):
        return years[0]

    def html(self, subtitle=""):
        nav = "".join(f'<option value="{i}">{n}</option>' for i, n in self.nav)
        css = (CARD_CSS + "body{font-family:Arial,sans-serif;background:%s;margin:0;padding:10px 12px 40px;color:#2D2D2D;"
               "-webkit-text-size-adjust:100%%}h1{font-size:1.3rem;margin:8px 0 2px}h3{font-size:1rem;margin:18px 0 6px}"
               ".sub{color:#777;font-size:.8rem;margin:0 0 8px}.note{color:#777;font-size:.78rem}"
               "summary{font-weight:700;font-size:1.05rem;padding:10px 0;cursor:pointer;border-bottom:2px solid #ddd}"
               "section{margin-top:6px}.nav{position:sticky;top:0;background:%s;padding:6px 0;z-index:5}"
               ".nav select{width:100%%;padding:8px;font-size:15px;border-radius:8px;border:1px solid #ccc}"
               ".tw{overflow-x:auto;margin:6px 0 14px}.tbl{border-collapse:collapse;font-size:.78rem;width:100%%;background:#fff}"
               ".tbl th{background:#2E5090;color:#fff;padding:5px 7px;text-align:left;white-space:nowrap}"
               ".tbl td{padding:4px 7px;border-bottom:1px solid #eee}") % (BG, BG)
        js = ("document.getElementById('nav').onchange=function(){var e=document.getElementById(this.value);"
              "if(e){e.querySelector('details').open=true;e.scrollIntoView({behavior:'smooth'});}};")
        return (f"<!doctype html><html lang='id'><head><meta charset='utf-8'>"
                f"<meta name='viewport' content='width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no'>"
                f"<title>{self.title}</title><style>{css}</style></head><body>"
                f"<h1>{self.title}</h1><p class='sub'>{subtitle}</p>"
                f"<div class='nav'><select id='nav'><option>Loncat ke bagian…</option>{nav}</select></div>"
                f"{''.join(self.parts)}<script>{js}</script></body></html>")


# ════════════════════════════════════════════════════════════
# RENDER (dipakai Streamlit & HTML)
# ════════════════════════════════════════════════════════════
def _uk(prefix, *parts):
    return prefix + "_" + "_".join(re.sub(r"[^A-Za-z0-9]+", "", str(p)) for p in parts)


def render_summary(ui, A, B, c, cfg, p):
    with ui.section("📊 Ringkasan"):
        kA = calc_kpis(A)
        kB = calc_kpis(B) if B is not None else None
        if kA is None:
            ui.note("Tidak ada data pada periode ini.")
            return
        cards, skipped = build_cards(kA, kB, cfg, A.label, B.label if B is not None else "")
        ui.cards(cards)
        ui.note("ℹ️ " + KPI_HELP)
        if skipped:
            ui.note("KPI dilewati (data tidak tersedia di file ini): " + ", ".join(skipped))
        if B is not None and kB is None:
            ui.note("Data periode pembanding kosong — menampilkan periode utama saja.")
        for key, title, fn in [("drev", "📈 Revenue Harian", ch_daily_rev), ("dtxn", "📅 Transaksi (Bill) per Hari", ch_daily_txn),
                               ("grp", "🍽️ Revenue per Grup Menu", ch_groups),
                               ("basket", "🛒 Basket Size — Jenis Menu per Bill", ch_basket)]:
            have = _has(A.daily) if key in ("drev", "dtxn") else (_has(A.det) if key == "grp" else _has(A.bills))
            f = fn(A, B, c, title) if have else None
            if f is None:
                ui.note(f"{title}: data tidak tersedia (butuh file Sales by Item).")
                continue
            tbl = None
            if key in ("drev", "dtxn"):
                da = daily_series(A)
                tbl = pd.DataFrame({"Tanggal": da["Date"].dt.strftime("%d-%m-%Y"),
                                    A.label: _plain(da["Revenue" if key == "drev" else "Txn"]).values})
            ui.fig(f, _uk(p, key), tbl)


def render_time(ui, A, B, c, cfg, p):
    with ui.section("⏰ Waktu"):
        if not _has(A.bills) and not _has(A.daily):
            ui.note("Tidak ada data.")
            return
        specs = [("meal", "🍽️ Transaksi per Meal Period", ch_meal), ("htxn", "⏰ Transaksi per Jam", ch_hour_txn),
                 ("hrev", "💰 Revenue per Jam", ch_hour_rev),
                 ("havg", "💵 Avg Bill per Jam (sebelum diskon bill)", ch_hour_avg),
                 ("wtxn", "📆 Transaksi per Hari dalam Seminggu", ch_dow_txn),
                 ("wrev", "📆 Revenue per Hari dalam Seminggu", ch_dow_rev),
                 ("heat", "🗓️ Heatmap Jam × Hari (jumlah bill)", ch_heatmap)]
        for key, title, fn in specs:
            have = _has(A.daily) if key in ("wtxn", "wrev") else _has(A.bills)
            f = fn(A, B, c, title) if have else None
            if f is None:
                ui.note(f"{title}: butuh data detail per transaksi (file Sales by Item).")
                continue
            tbl = None
            if key == "meal":
                g = meal_table(A)
                tbl = pd.DataFrame({"Meal Period": MEAL_NAMES, "Bill": _plain(g["Txn"]).values,
                                    "% Bill": (g["Txn"] / g["Txn"].sum() * 100).round(1).values,
                                    "Revenue": _plain(g["Revenue"]).values,
                                    "Avg / Bill": _plain(g["Avg"]).values})
            elif key in ("htxn", "hrev", "havg"):
                t = hour_table(A)
                val = (t["Txn"] if key == "htxn" else t["Revenue"] if key == "hrev" else t["Revenue"] / t["Txn"].where(t["Txn"] > 0))
                tbl = pd.DataFrame({"Jam": [f"{h:02d}:00" for h in t.index], A.label: _plain(val).values})
            elif key in ("wtxn", "wrev"):
                t = dow_table(A)
                tbl = pd.DataFrame({"Hari": DAY_ORDER_ID, A.label: _plain(t["Txn" if key == "wtxn" else "Revenue"]).values})
            ui.fig(f, _uk(p, key), tbl)


def render_menu(ui, A, B, c, cfg, p):
    with ui.section("🍽️ Menu"):
        if not _has(A.det):
            ui.note("Top menu butuh file Sales by Item (detail per item).")
            return
        present = [g for g in GROUP_ORDER if (A.det["grp"] == g).any()]
        groups = ui.pick_multi("Grup menu yang ditampilkan", present, [g for g in cfg["groups"] if g in present] or present, _uk(p, "mg"))
        by = ui.pick_one("Ranking berdasarkan", ["Revenue", "Qty"], "Revenue", _uk(p, "by"))
        bys = [by] if ui.interactive else ["Revenue", "Qty"]
        if c.excl:
            ui.note("Dikecualikan dari daftar top/bottom: " + ", ".join(c.excl) + " (tetap dihitung di Ringkasan & total).")
        for g in groups:
            ui.h3(f"{g}")
            for by_ in bys:
                f = ch_top(A, B, c, f"🏆 Top {c.topn} {g} — by {by_}", g, by_)
                if f is None:
                    continue
                tbl = menu_table(A, g, by_, c.topn, c.excl) if B is None else compare_menu_table(A, B, c, g, by_)
                ui.fig(f, _uk(p, "top", g, by_), tbl)
                if cfg["bottom"]:
                    fb = ch_top(A, B, c, f"📉 Bottom {c.topn} {g} — by {by_}", g, by_, asc=True)
                    if fb is not None:
                        tb = menu_table(A, g, by_, c.topn, c.excl, asc=True) if B is None else compare_menu_table(A, B, c, g, by_, True)
                        ui.fig(fb, _uk(p, "bot", g, by_), tb)
        if c.excl:
            ex = A.det[_excl_mask(A.det["item"], c.excl)]
            if len(ex):
                t = ex.groupby("item").agg(Qty=("qty", "sum"), Revenue=("sales", "sum")).reset_index().rename(columns={"item": "Menu"})
                t["Qty"], t["Revenue"] = _plain(t["Qty"]), _plain(t["Revenue"])
                ui.h3("Menu yang dikecualikan (tetap dihitung di total)")
                ui.table(t, _uk(p, "excl"))


def render_menu_hours(ui, A, B, c, cfg, p):
    with ui.section("🕒 Menu per Jam"):
        if not _has(A.det):
            ui.note("Butuh file Sales by Item (detail per item).")
            return
        present = [g for g in GROUP_ORDER if (A.det["grp"] == g).any()]
        ui.h3("Top menu tiap grup di setiap Meal Period")
        by = ui.pick_one("Tampilkan berdasarkan", ["Qty", "Revenue"], "Qty", _uk(p, "mhby"))
        topn = min(c.topn, 8)
        for g in present:
            t = meal_group_table(A, g, topn, c.excl, by)
            if t is None:
                continue
            ui.h3(g)
            ui.table(t, _uk(p, "mg", g))
            f = ch_menu_meal_heat(A, c, f"🔥 {g}: menu × meal period (porsi)", g, c.excl)
            if f is not None:
                ui.fig(f, _uk(p, "mh", g))
        if ui.interactive:
            ui.h3("Cek menu per jam tertentu")
            hrs = A.det["hour"]
            lo, hi = int(hrs.min()), int(hrs.max())
            if lo < hi:
                h0, h1 = ui.pick_hours("Rentang jam", lo, hi, (lo, min(lo + 2, hi)), _uk(p, "hrs"))
                gs = ui.pick_multi("Grup", present, present[:2] or present, _uk(p, "hrsg"))
                sub = replace(A, det=A.det[(A.det["hour"] >= h0) & (A.det["hour"] <= h1)])
                for g in gs:
                    ui.h3(f"{g} · jam {h0:02d}:00–{h1:02d}:59")
                    t = menu_table(sub, g, "Qty", c.topn, c.excl)
                    if t is None:
                        ui.note("Tidak ada penjualan pada rentang jam ini.")
                        continue
                    f = ch_top(sub, None, c, f"Top {c.topn} {g} jam {h0:02d}-{h1:02d}", g, "Qty")
                    ui.fig(f, _uk(p, "hrsfig", g, h0, h1), t)


def render_year(ui, data, det_grp, cfg, p):
    with ui.section("📅 Tahunan"):
        if not data.years:
            ui.note("Belum ada data.")
            return
        years = list(data.years) if not ui.interactive else data.years
        year_list = [ui.pick_year(years, _uk(p, "yr"))] if ui.interactive else list(data.years)
        for year in year_list:
            v = make_view(data, det_grp, cfg["branch"], f"{year}-01-01", f"{year}-12-31", f"Tahun {year}")
            c = Ctx(ca=cfg["ca"], cb=cfg["cb"], subtitle=f"{cfg['branch']} | {year}", topn=cfg["topn"], excl=cfg["excl"])
            m = monthly_frame(v, year)
            ui.h3(f"Ringkasan 12 bulan — {year}")
            if not m["has"].any():
                ui.note("Belum ada data untuk tahun ini.")
                continue
            ui.table(monthly_display(m), _uk(p, "mt", year))
            ui.note(f"{int(m['has'].sum())} dari 12 bulan sudah ada datanya. Basket Size & Item hanya terisi untuk bulan yang punya file Sales by Item.")
            for key, f in [("rev", _year_bar(m, "Revenue", "💰 Revenue per Bulan", c)),
                           ("txn", _year_bar(m, "Txn", "🧾 Transaksi (Bill) per Bulan", c, money=False)),
                           ("avg", _year_line(m, "Avg", "💵 Avg / Bill per Bulan", c, 0, True)),
                           ("bsk", _year_line(m, "Basket", "🛒 Basket Size per Bulan (jenis menu / bill)", c, 1)),
                           ("mix", ch_year_mix(v, year, c, "🍽️ Komposisi Revenue per Grup Menu (%)")),
                           ("br", ch_year_branch(v, year, c, "🏪 Revenue per Cabang"))]:
                if f is not None:
                    ui.fig(f, _uk(p, "y", key, year))
            present = [g for g in GROUP_ORDER if _has(v.det) and (v.det["grp"] == g).any()]
            if present:
                ui.h3("Menu terlaris tiap bulan (by qty)")
                t = top_by_month(v, present, cfg["excl"], year)
                if t is not None:
                    ui.table(t, _uk(p, "tbm", year))
                g = ui.pick_one("Heatmap menu × bulan untuk grup", present, present[min(1, len(present) - 1)], _uk(p, "hg", year))
                f = ch_menu_month_heat(v, year, c, f"🔥 Top menu {g} sepanjang {year} (porsi)", g, cfg["excl"])
                if f is not None:
                    ui.fig(f, _uk(p, "hm", year))


def render_all(ui, data, det_grp, cfg, A, B, c, prefix="m"):
    render_summary(ui, A, B, c, cfg, prefix)
    render_time(ui, A, B, c, cfg, prefix)
    render_menu(ui, A, B, c, cfg, prefix)
    render_menu_hours(ui, A, B, c, cfg, prefix)
    render_year(ui, data, det_grp, cfg, prefix)


TAB_NAMES = ["📊 Ringkasan", "⏰ Waktu", "🍽️ Menu", "🕒 Menu per Jam", "📅 Tahunan", "📋 Info Data"]


# ════════════════════════════════════════════════════════════
# EXPORT EXCEL
# ════════════════════════════════════════════════════════════
def build_xlsx(data, det_grp, cfg, A, B, c) -> bytes:
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as xw:
        kA = calc_kpis(A) or {}
        rows = [{"KPI": KPI_DEFS[k][0], "Nilai": (kA[k] if kA.get(k) is not None else "")} for k in KPI_DEFS if k in kA]
        pd.DataFrame(rows).to_excel(xw, sheet_name="Ringkasan", index=False)
        ms = []
        for y in data.years:
            v = make_view(data, det_grp, cfg["branch"], f"{y}-01-01", f"{y}-12-31", str(y))
            md = monthly_display(monthly_frame(v, y))
            md.insert(0, "Tahun", y)
            ms.append(md[md["Revenue"] != ""])
        if ms:
            pd.concat(ms).to_excel(xw, sheet_name="Per Bulan", index=False)
        if _has(A.det):
            tops = []
            for g in [x for x in GROUP_ORDER if (A.det["grp"] == x).any()]:
                for by in ("Revenue", "Qty"):
                    t = menu_table(A, g, by, c.topn, c.excl)
                    if t is not None:
                        t.insert(0, "Ranking by", by)
                        t.insert(0, "Grup", g)
                        tops.append(t)
            if tops:
                pd.concat(tops).to_excel(xw, sheet_name="Top Menu", index=False)
            mg = []
            for g in [x for x in GROUP_ORDER if (A.det["grp"] == x).any()]:
                t = meal_group_table(A, g, min(c.topn, 8), c.excl, "Qty")
                if t is not None:
                    t.insert(0, "Grup", g)
                    mg.append(t)
            if mg:
                pd.concat(mg).to_excel(xw, sheet_name="Menu per Meal Period", index=False)
        mt = meal_table(A)
        if mt is not None:
            mt.reset_index().rename(columns={"meal": "Meal Period"}).to_excel(xw, sheet_name="Meal Period", index=False)
        ht = hour_table(A)
        if ht is not None:
            ht.reset_index().rename(columns={"hour": "Jam"}).to_excel(xw, sheet_name="Per Jam", index=False)
        for ws in xw.book.worksheets:
            for col in ws.columns:
                w = max(len(str(cell.value)) if cell.value is not None else 0 for cell in col)
                ws.column_dimensions[col[0].column_letter].width = min(max(10, w + 2), 48)
    return bio.getvalue()


# ════════════════════════════════════════════════════════════
# STREAMLIT APP
# ════════════════════════════════════════════════════════════
def _as_range(v):
    if isinstance(v, (tuple, list)):
        return (v[0], v[1]) if len(v) >= 2 else ((v[0], v[0]) if v else None)
    return v, v


@_cache
def build_data_cached(files: tuple, branch_items: tuple) -> Data:
    parsed = []
    for name, data in files:
        parsed += load_any(name, data)
    return build_data(parsed, dict(branch_items))


def collect_config(data: Data, det_raw: pd.DataFrame):
    sb = st.sidebar
    sb.title("⚙️ Pengaturan")
    cfg = {}
    with sb.expander("Tampilan", expanded=False):
        cfg["title"] = st.text_input("Judul dashboard", "🍜 DAILAH — Sales Dashboard")
        cfg["topn"] = st.slider("Jumlah Top / Bottom N", 3, 25, 10)
        cfg["excl"] = st.text_input("Kecualikan menu dari Top/Bottom (pisah koma)", DEFAULT_EXCLUDE,
                                    help="Cocok bila nama menu mengandung teks ini (huruf besar/kecil tidak dibedakan).")
        cfg["bottom"] = st.checkbox("Tampilkan juga Bottom N menu", False)
        cfg["show_ma"] = st.checkbox("Garis MA-7 di chart harian", True)
        cfg["tables"] = st.checkbox("Tabel angka (copy-able) di bawah chart", True)
        cfg["kpis"] = st.multiselect("KPI yang ditampilkan", list(KPI_DEFS), DEFAULT_KPIS,
                                     format_func=lambda k: KPI_DEFS[k][0], help=KPI_HELP)
        cfg["ca"] = st.color_picker("Warna periode utama", DEFAULT_A)
        cfg["cb"] = st.color_picker("Warna pembanding", DEFAULT_B)
        cfg["c_up"], cfg["c_down"] = UP, DOWN
    gmap = {}
    with sb.expander("Pengelompokan kategori → grup menu", expanded=False):
        st.caption("Atur kategori POS ke grup (Minuman, Makanan Protein, Pendamping, dll). "
                   "Kategori yang tidak dipilih masuk 'Lainnya'.")
        cats = data.categories
        sig = abs(hash(tuple(cats))) % 10 ** 6
        for g in DEFAULT_GROUPS:
            dflt = [x for x in cats if default_group_of(x) == g]
            chosen = st.multiselect(g, cats, dflt, key=f"grp_{g}_{sig}")
            for x in chosen:
                gmap.setdefault(x, g)
        rest = [x for x in cats if x not in gmap]
        if rest:
            st.caption("Masuk 'Lainnya': " + ", ".join(rest))
    cfg["gmap"] = gmap
    cfg["excl"] = [t.strip() for t in cfg["excl"].split(",") if t.strip()]
    cfg["groups"] = GROUP_ORDER
    return cfg


def main():
    st.set_page_config(page_title="DAILAH Dashboard", page_icon="🍜", layout="wide", initial_sidebar_state="collapsed")
    st.markdown(f"<style>{CARD_CSS}</style>", unsafe_allow_html=True)
    st.title("🍜 DAILAH — Sales Dashboard")

    files = st.file_uploader(
        "📂 Tarik & lepas SEMUA file di sini (Sales by Item, Summary Sales, atau arsip .csv.gz) — "
        "jenis file & cabang dikenali otomatis", type=["xlsx", "xls", "csv", "gz"], accept_multiple_files=True)
    if not files:
        st.info("Mulai: upload file laporan POS. Boleh banyak file sekaligus & campur bulan/cabang. "
                "Untuk melihat 12 bulan, upload semua bulannya (atau cukup arsip gabungan + file bulan baru).")
        return

    file_tuple = tuple((f.name, f.getvalue()) for f in files)
    errors, parsed = [], []
    for name, data in file_tuple:
        try:
            parsed += load_any(name, data)
        except Exception as e:  # noqa: BLE001
            errors.append(str(e))
    for e in errors:
        st.error(e)
    if not parsed:
        return

    guessed = guess_branches(parsed)
    bf = pd.DataFrame([{"File": n, "Cabang": b} for n, b in guessed.items()])
    with st.expander("🏪 Cabang tiap file (koreksi bila salah)", expanded=len(set(guessed.values())) > 1 or DEFAULT_BRANCH in guessed.values()):
        edited = st.data_editor(bf, hide_index=True, disabled=["File"], key="bf_" + str(abs(hash(file_tuple)) % 10 ** 6))
    branch_map = {r["File"]: (str(r["Cabang"]).strip() or DEFAULT_BRANCH) for _, r in edited.iterrows()}
    data = build_data_cached(file_tuple, tuple(sorted(branch_map.items())))
    if not len(data.daily):
        st.warning("Tidak ada data transaksi yang terbaca.")
        return

    cfg = collect_config(data, data.det)
    det_grp = apply_groups(data.det, cfg["gmap"])

    # ── filter utama (di halaman, bukan sidebar → mudah di HP)
    f1, f2, f3 = st.columns(3)
    cfg["branch"] = f1.selectbox("Cabang", [ALL_BRANCH] + data.branches) if len(data.branches) > 1 else (data.branches[0] if data.branches else ALL_BRANCH)
    mode = f2.radio("Periode", ["Per bulan", "Rentang tanggal"], horizontal=True)
    compare = f3.checkbox("Bandingkan dengan periode lain", False)

    dmin, dmax = data.daily["date"].min().date(), data.daily["date"].max().date()
    if mode == "Per bulan":
        ma = st.selectbox("Bulan", data.months, format_func=month_label)
        d0a = pd.Timestamp(ma + "-01")
        d1a = d0a + pd.offsets.MonthEnd(0)
        la = month_label(ma)
        d0b = d1b = lb = None
        if compare:
            opts = [m for m in data.months if m != ma] or data.months
            mb = st.selectbox("Bulan pembanding", opts, format_func=month_label)
            d0b = pd.Timestamp(mb + "-01")
            d1b = d0b + pd.offsets.MonthEnd(0)
            lb = month_label(mb)
    else:
        ra = _as_range(st.date_input("Rentang tanggal utama", value=(dmin, dmax), min_value=dmin, max_value=dmax))
        d0a, d1a = pd.Timestamp(ra[0]), pd.Timestamp(ra[1])
        la = f"{d0a:%d %b} – {d1a:%d %b %Y}"
        d0b = d1b = lb = None
        if compare:
            rb = _as_range(st.date_input("Rentang tanggal pembanding", value=(dmin, dmax), min_value=dmin, max_value=dmax))
            d0b, d1b = pd.Timestamp(rb[0]), pd.Timestamp(rb[1])
            lb = f"{d0b:%d %b} – {d1b:%d %b %Y}"
            if lb == la:
                lb += " (2)"

    A = make_view(data, det_grp, cfg["branch"], d0a, d1a, la)
    B = make_view(data, det_grp, cfg["branch"], d0b, d1b, lb) if compare and d0b is not None else None
    if B is not None and not _has(B.daily):
        st.info("Data periode pembanding kosong — menampilkan periode utama saja.")
        B = None
    sub = f"{cfg['branch']} | {la}" + (f" vs {lb}" if B is not None else "")
    c = Ctx(ca=cfg["ca"], cb=cfg["cb"], subtitle=sub, topn=cfg["topn"], excl=cfg["excl"], show_ma=cfg["show_ma"])

    ui = StUI(TAB_NAMES, tables=cfg["tables"])
    render_all(ui, data, det_grp, cfg, A, B, c)

    with ui.section("📋 Info Data"):
        st.subheader("File yang terbaca")
        st.dataframe(data.files, hide_index=True)
        st.caption(f"Total: {num(len(data.det))} baris item → {num(len(data.bills))} bill unik "
                   f"(1 bill = timestamp yang sama sampai detik, per cabang).")
        if len(data.recon):
            r = data.recon.copy()
            r["bulan"] = r["date"].dt.to_period("M").astype(str)
            g = r.groupby(["branch", "bulan"]).agg(
                item_detail=("item_sales_detail", "sum"), item_summary=("item_sales_summary", "sum"),
                bill_detail=("bills_detail", "sum"), bill_summary=("bills_summary", "sum")).reset_index()
            g["Cocok?"] = np.where((g["item_detail"] - g["item_summary"]).abs() <= 1000, "✅", "⚠️")
            g["Cocok? "] = np.where(g["bill_detail"] == g["bill_summary"], "✅", "⚠️")
            g = g.rename(columns={"branch": "Cabang", "bulan": "Bulan", "item_detail": "Item Sales (detail)",
                                  "item_summary": "Item Sales (summary)", "bill_detail": "Bill (detail)",
                                  "bill_summary": "Bill (summary)", "Cocok?": "Sales cocok", "Cocok? ": "Bill cocok"})
            st.subheader("Cek kecocokan detail vs summary")
            st.dataframe(g, hide_index=True)
        st.caption("Net Sales dihitung dari Summary bila tersedia; jika hanya ada detail, Net = Item Sales − diskon bill (baris TOTAL).")

    sb = st.sidebar
    sb.markdown("---")
    sb.markdown("**💾 Simpan & unduh**")
    sb.download_button("⬇️ Arsip data gabungan (.csv.gz)", export_archive(data), file_name="arsip_dailah.csv.gz",
                       mime="application/gzip", help="Bulan depan upload arsip ini + file bulan baru saja.")
    if sb.checkbox("📦 Siapkan Excel ringkasan"):
        sb.download_button("⬇️ Download Excel", build_xlsx(data, det_grp, cfg, A, B, c), file_name="ringkasan_dailah.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if sb.checkbox("📱 Siapkan laporan HTML (mobile-friendly)"):
        offline = sb.checkbox("Sertakan Plotly di dalam file (offline, ±4 MB)", False)
        sb.download_button("⬇️ Download laporan (.html)", html_report(data, det_grp, cfg, A, B, c, offline),
                           file_name="laporan_dailah.html", mime="text/html")


def html_report(data, det_grp, cfg, A, B, c, offline=False) -> str:
    ui = HtmlUI(cfg.get("title", "DAILAH — Sales Dashboard"), offline=offline)
    render_all(ui, data, det_grp, cfg, A, B, c, prefix="h")
    return ui.html(c.subtitle)


# ════════════════════════════════════════════════════════════
# CLI: python app.py html file1 file2 ... -o laporan.html
# ════════════════════════════════════════════════════════════
def cli(argv):
    ap = argparse.ArgumentParser(prog="app.py html", description="Buat laporan HTML mobile-friendly dari file POS")
    ap.add_argument("files", nargs="+")
    ap.add_argument("-o", "--out", default="laporan_dailah.html")
    ap.add_argument("--bulan", help="YYYY-MM (default: bulan terakhir)")
    ap.add_argument("--bandingkan", help="YYYY-MM pembanding")
    ap.add_argument("--cabang", default=ALL_BRANCH)
    ap.add_argument("--topn", type=int, default=10)
    ap.add_argument("--exclude", default=DEFAULT_EXCLUDE)
    ap.add_argument("--offline", action="store_true", help="sertakan plotly.js di dalam file")
    a = ap.parse_args(argv)
    parsed = []
    for f in a.files:
        with open(f, "rb") as fh:
            parsed += load_any(f.split("/")[-1], fh.read())
    data = build_data(parsed, guess_branches(parsed))
    if not len(data.daily):
        raise SystemExit("Tidak ada data terbaca.")
    cfg = {"title": "🍜 DAILAH — Sales Dashboard", "topn": a.topn, "excl": [t.strip() for t in a.exclude.split(",") if t.strip()],
           "bottom": False, "show_ma": True, "tables": True, "kpis": DEFAULT_KPIS, "ca": DEFAULT_A, "cb": DEFAULT_B,
           "c_up": UP, "c_down": DOWN, "gmap": {x: default_group_of(x) for x in data.categories}, "groups": GROUP_ORDER,
           "branch": a.cabang}
    det_grp = apply_groups(data.det, cfg["gmap"])
    ma = a.bulan or data.months[0]
    d0 = pd.Timestamp(ma + "-01")
    A = make_view(data, det_grp, a.cabang, d0, d0 + pd.offsets.MonthEnd(0), month_label(ma))
    B = None
    if a.bandingkan:
        d0b = pd.Timestamp(a.bandingkan + "-01")
        B = make_view(data, det_grp, a.cabang, d0b, d0b + pd.offsets.MonthEnd(0), month_label(a.bandingkan))
    c = Ctx(ca=DEFAULT_A, cb=DEFAULT_B, subtitle=f"{a.cabang} | {A.label}" + (f" vs {B.label}" if B else ""),
            topn=a.topn, excl=cfg["excl"])
    html = html_report(data, det_grp, cfg, A, B, c, a.offline)
    with open(a.out, "w", encoding="utf-8") as fh:
        fh.write(html)
    print(f"OK → {a.out} ({len(html) / 1024:.0f} KB)")


if __name__ == "__main__":
    if sys.argv[1:2] == ["html"]:
        cli(sys.argv[2:])
    elif st is not None:
        main()
    else:
        print("Streamlit belum terpasang. Jalankan: pip install -r requirements.txt  lalu  streamlit run app.py")
