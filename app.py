"""
DAILAH Sales Dashboard - web app (FastAPI), siap deploy ke Vercel.

Lokal :  uvicorn app:app --reload   ->  http://127.0.0.1:8000
Vercel:  `app` di file ini dikenali otomatis sebagai entrypoint.

Server tidak menyimpan data ke disk/database. Alurnya:
  1. /api/parse   : 1 file POS -> "part" (data bersih yang dipadatkan), disimpan di memori browser.
  2. /api/dataset : semua part -> info cabang, bulan, kategori + id dataset.
  3. /api/tab, /api/export/* : cukup kirim id. Bila instance ini belum punya datanya -> 409,
     lalu browser mengulang request dengan menyertakan semua part.
"""
from __future__ import annotations

import base64
import hashlib
import json
import re
import threading
import zlib
from collections import OrderedDict
from pathlib import Path
from typing import Literal

import pandas as pd
import plotly.graph_objects as go
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.gzip import GZipMiddleware
from fastapi.responses import HTMLResponse, Response, StreamingResponse
from plotly.utils import PlotlyJSONEncoder
from pydantic import BaseModel, Field, ValidationError

import dailah as core
import report

app = FastAPI(title="DAILAH Sales Dashboard", docs_url=None, redoc_url=None, openapi_url=None)
app.add_middleware(GZipMiddleware, minimum_size=1000)

MAX_RAW = 100 * 1024 * 1024
HEX = r"^#[0-9a-fA-F]{6}$"


# ── Model ──
class Cfg(BaseModel):
    title: str = "🍜 DAILAH — Sales Dashboard"
    branch: str = core.ALL_BRANCH
    mode: Literal["bulan", "rentang"] = "bulan"
    compare: bool = False
    month: str | None = None
    month_b: str | None = None
    d0: str | None = None
    d1: str | None = None
    d0b: str | None = None
    d1b: str | None = None
    topn: int = Field(10, ge=3, le=25)
    excl: str = core.DEFAULT_EXCLUDE
    bottom: bool = False
    show_ma: bool = True
    kpis: list[str] = core.DEFAULT_KPIS
    ca: str = Field(core.DEFAULT_A, pattern=HEX)
    cb: str = Field(core.DEFAULT_B, pattern=HEX)
    gmap: dict[str, str] = {}


class Req(BaseModel):
    id: str | None = None
    names: list[str] = []            # nama tiap part, urut sama dengan `parts`
    branch_map: dict[str, str] = {}  # koreksi cabang oleh pengguna: nama file -> cabang
    cfg: Cfg = Cfg()
    tab: str = "ringkasan"
    picks: dict = {}
    offline: bool = False
    snap: dict | None = None         # isi template report (hasil /api/parse), untuk pratinjau


def _json(obj) -> Response:
    return Response(json.dumps(obj, cls=PlotlyJSONEncoder), media_type="application/json")


# ── Cache dataset di memori instance (hanya mempercepat; boleh hilang kapan saja) ──
_cache: OrderedDict[str, tuple[core.Data, dict]] = OrderedDict()
_lock = threading.Lock()
CACHE_MAX = 4


def _parse_req(payload: str) -> Req:
    try:
        return Req.model_validate_json(payload)
    except ValidationError as e:
        raise HTTPException(422, "Pengaturan tidak valid: " + "; ".join(x["msg"] for x in e.errors())) from e


def _dataset(req: Req, parts: list[UploadFile]) -> tuple[str, core.Data, dict]:
    if not parts:
        with _lock:
            if req.id in _cache:
                _cache.move_to_end(req.id)
                return req.id, *_cache[req.id]
        raise HTTPException(409, "need_parts")
    if len(req.names) != len(parts):
        raise HTTPException(422, "Daftar file tidak lengkap.")
    blobs = [p.file.read() for p in parts]
    h = hashlib.sha256(json.dumps([req.names, sorted(req.branch_map.items())]).encode())
    for b in blobs:
        h.update(hashlib.sha256(b).digest())
    did = h.hexdigest()
    with _lock:
        if did in _cache:
            _cache.move_to_end(did)
            return did, *_cache[did]
    try:
        parsed = [core.unpack(b) for b in blobs]
    except Exception as e:  # noqa: BLE001
        raise HTTPException(422, "Data di browser rusak. Muat ulang halaman lalu upload ulang file.") from e
    for p, name in zip(parsed, req.names):
        p["file"] = name
    branch_map = core.guess_branches(parsed)
    for f in branch_map:
        branch_map[f] = req.branch_map.get(f, "").strip() or branch_map[f]
    data = core.build_data(parsed, branch_map)
    if not len(data.daily):
        raise HTTPException(422, "Tidak ada data transaksi yang terbaca.")
    with _lock:
        _cache[did] = (data, branch_map)
        while len(_cache) > CACHE_MAX:
            _cache.popitem(last=False)
    return did, data, branch_map


def _day(s: str | None, fallback) -> pd.Timestamp:
    try:
        return pd.Timestamp(s) if s else pd.Timestamp(fallback)
    except ValueError as e:
        raise HTTPException(422, f"Tanggal tidak valid: {s}") from e


def _range_label(a, b) -> str:
    m = core.MONTH_ID
    return f"{a.day:02d} {m[a.month - 1]} {a.year} – {b.day:02d} {m[b.month - 1]} {b.year}"


def _context(data: core.Data, q: Cfg):
    """Pengaturan dari browser -> argumen untuk fungsi render."""
    cfg = q.model_dump()
    cfg["excl"] = [t.strip() for t in q.excl.split(",") if t.strip()]
    cfg["kpis"] = [k for k in q.kpis if k in core.KPI_DEFS]
    cfg["groups"] = core.GROUP_ORDER
    cfg["c_up"], cfg["c_down"] = core.UP, core.DOWN
    if q.branch not in data.branches:
        cfg["branch"] = core.ALL_BRANCH if len(data.branches) != 1 else data.branches[0]
    gmap = {k: v for k, v in q.gmap.items() if v in core.GROUP_ORDER}
    det = core.apply_groups(data.det, gmap)

    def month_view(m):
        d0 = pd.Timestamp(m + "-01")
        return core.make_view(data, det, cfg["branch"], d0, d0 + pd.offsets.MonthEnd(0), core.month_label(m))

    def range_view(a, b):
        a, b = _day(a, data.daily["date"].min()), _day(b, data.daily["date"].max())
        if a > b:
            a, b = b, a
        return core.make_view(data, det, cfg["branch"], a, b, _range_label(a, b))

    B = None
    if q.mode == "bulan":
        month = q.month if q.month in data.months else data.months[0]
        A = month_view(month)
        if q.compare:
            others = [m for m in data.months if m != month] or data.months
            B = month_view(q.month_b if q.month_b in data.months else others[0])
    else:
        A = range_view(q.d0, q.d1)
        if q.compare:
            B = range_view(q.d0b, q.d1b)
    warn = None
    if B is not None and not len(B.daily):
        B, warn = None, "Data periode pembanding kosong — menampilkan periode utama saja."
    if B is not None and B.label == A.label:
        B.label += " (2)"
    sub = f"{cfg['branch']} | {A.label}" + (f" vs {B.label}" if B is not None else "")
    c = core.Ctx(ca=q.ca, cb=q.cb, subtitle=sub, topn=q.topn, excl=cfg["excl"], show_ma=q.show_ma)
    return det, cfg, A, B, c, warn


def _report_args(data: core.Data, req: Req, snap: dict | None) -> tuple:
    """Argumen untuk report.plan / report.render. Bulan mengikuti template bila ada."""
    q = req.cfg
    det, cfg, *_ = _context(data, q)
    month = snap["month"] if snap else (q.month if q.mode == "bulan" and q.month in data.months else data.months[0])
    return data, det, cfg["branch"], month, cfg["excl"], snap


# ── Halaman ──
def _index() -> str:
    # Tag <script> plotly.js diambil dari paket plotly supaya versinya selalu cocok dengan server
    tag = re.search(r"<script[^>]*\ssrc=[^>]*></script>", go.Figure().to_html(include_plotlyjs="cdn")).group(0)
    boot = {
        "tabs": {**{k: v[0] for k, v in core.TABS.items()}, "report": "📄 Isi Report"},
        "kpis": {k: v[0] for k, v in core.KPI_DEFS.items()}, "kpiHelp": core.KPI_HELP,
        "groups": core.GROUP_ORDER, "allBranch": core.ALL_BRANCH, "defaultBranch": core.DEFAULT_BRANCH,
        "plotConfig": core.PLOT_CONFIG, "cfg": Cfg().model_dump(),
    }
    html = (Path(__file__).parent / "templates" / "index.html").read_text(encoding="utf-8")
    for key, val in {"<!--PLOTLY-->": tag, "/*CARD_CSS*/": core.CARD_CSS,
                     "/*BOOT*/null": json.dumps(boot, ensure_ascii=False).replace("<", "\\u003c")}.items():
        html = html.replace(key, val)
    return html


INDEX = _index()


@app.get("/", response_class=HTMLResponse)
def index():
    return INDEX


@app.get("/favicon.ico", include_in_schema=False)
def favicon():
    return Response(status_code=204)


# ── API ──
@app.post("/api/parse")
def parse(file: UploadFile = File(...), name: str = Form(...), gz: bool = Form(False)):
    raw = file.file.read()
    try:
        if gz:  # browser memadatkan .csv/.xls supaya muat di batas 4,5 MB Vercel
            d = zlib.decompressobj(31)
            raw = d.decompress(raw, MAX_RAW)
            if not d.eof:
                raise ValueError(f"File '{name}' terlalu besar atau rusak.")
        if name.lower().endswith((".xlsx", ".xlsm")) and report.is_template(raw):
            return _json([{"kind": "template", "snap": report.read_template(raw)}])
        parsed = core.load_any(name, raw)
    except Exception as e:  # noqa: BLE001 - tampilkan alasan gagal baca ke pengguna
        msg = str(e) if isinstance(e, ValueError) else f"File '{name}' tidak bisa dibaca ({type(e).__name__})."
        raise HTTPException(422, msg) from e
    parsed = [p for p in parsed if len(p["df"])]
    if not parsed:
        raise HTTPException(422, f"File '{name}' tidak berisi transaksi.")
    return _json([{"kind": p["kind"], "fixed": bool(p["meta"].get("fixed")), "rows": len(p["df"]),
                   "blob": base64.b64encode(core.pack(p)).decode()} for p in parsed])


@app.post("/api/dataset")
def dataset(payload: str = Form(...), parts: list[UploadFile] = File([])):
    did, data, branch_map = _dataset(_parse_req(payload), parts)
    return _json({
        "id": did, "branchMap": branch_map, "branches": data.branches,
        "months": [[m, core.month_label(m)] for m in data.months],
        "dmin": f"{data.daily['date'].min():%Y-%m-%d}", "dmax": f"{data.daily['date'].max():%Y-%m-%d}",
        "categories": {c: core.default_group_of(c) for c in data.categories},
    })


@app.post("/api/tab")
def tab(payload: str = Form(...), parts: list[UploadFile] = File([])):
    req = _parse_req(payload)
    if req.tab not in core.TABS and req.tab != "report":
        raise HTTPException(404, "Tab tidak dikenal.")
    did, data, _ = _dataset(req, parts)
    if req.tab == "report":
        ui, args = core.JsonUI(), _report_args(data, req, req.snap)
        report.render(ui, *args)
        return _json({"id": did, "subtitle": f"{args[2]} | {core.month_label(args[3])}", "warn": None, "blocks": ui.blocks})
    det, cfg, A, B, c, warn = _context(data, req.cfg)
    blocks = core.render_tab(req.tab, req.picks, data, det, cfg, A, B, c)
    return _json({"id": did, "subtitle": c.subtitle, "warn": warn, "blocks": blocks})


@app.post("/api/export/{kind}")
def export(kind: Literal["arsip", "excel", "html", "report"], payload: str = Form(...),
           parts: list[UploadFile] = File([]), template: UploadFile | None = File(None)):
    req = _parse_req(payload)
    _, data, _ = _dataset(req, parts)
    if kind == "report":
        if template is None:
            raise HTTPException(422, "Upload dulu file template report (.xlsx).")
        raw = template.file.read()
        try:
            args = _report_args(data, req, report.read_template(raw))
            _, writes, _, err = report.plan(*args)
            if err:
                raise ValueError(err)
            body = report.fill(raw, writes)
        except ValueError as e:
            raise HTTPException(422, str(e)) from e
        name = f"REPORT_DAILAH_{args[3]}.xlsx"
        mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    elif kind == "arsip":
        body, name, mime = core.export_archive(data), "arsip_dailah.csv.gz", "application/gzip"
    else:
        det, cfg, A, B, c, _ = _context(data, req.cfg)
        if kind == "excel":
            body, name = core.build_xlsx(data, det, cfg, A, B, c), "ringkasan_dailah.xlsx"
            mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        else:
            body = core.html_report(data, det, cfg, A, B, c, req.offline).encode("utf-8")
            name, mime = "laporan_dailah.html", "text/html; charset=utf-8"
    # Streaming: respons biasa di Vercel dibatasi 4,5 MB
    chunks = (body[i:i + 65536] for i in range(0, len(body), 65536))
    return StreamingResponse(chunks, media_type=mime, headers={"Content-Disposition": f'attachment; filename="{name}"'})
