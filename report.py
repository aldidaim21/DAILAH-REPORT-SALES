"""
Isi template Excel "REPORT PERFORMANCE SALES OUTLET" dari data POS.

read_template(file)  -> peta sel input + isinya sekarang (dikirim ke browser untuk pratinjau)
plan(...)            -> daftar sel yang akan diisi + peringatan
fill(file, writes)   -> file Excel baru

Sel ditulis langsung ke XML di dalam .xlsx, bukan lewat openpyxl.save(): hanya sel input yang berubah,
jadi chart, logo, foto, komentar, dan format buatan pengguna tetap utuh.
"""
from __future__ import annotations

import io
import posixpath
import re
import zipfile
from datetime import datetime
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

import openpyxl
import pandas as pd
from openpyxl.utils import column_index_from_string

import dailah as core
import rumus

MONTHS = ["JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER",
          "NOVEMBER", "DESEMBER"]
MAX_UNZIPPED = 150 * 1024 * 1024
NEW_CATEGORY = "SAJIAN ANYAR"  # anyar = baru -> tabel "Update penjualan new product"

# kunci -> awalan label di kolom B sheet SALES
SALES_ROWS = {"net": "Net Sales", "gross": "Gross Sales", "bills": "Number of Bill", "disc": "Bill Discount",
              "void": "Cancelled / Void", "meal0": "Pagi", "meal1": "Siang", "meal2": "Sore", "meal3": "Malam"}
# kunci -> (sheet, awalan judul tabel)
TABLES = {"food": ("PRODUCT", "TOP 10 MENU FAVORIT (MAKANAN)"), "drink": ("PRODUCT", "TOP 10 MINUMAN FAVORIT"),
          "new": ("SUMMARY", "UPDATE PENJUALAN NEW PRODUCT")}
TABLE_LABEL = {"food": "Top makanan", "drink": "Top minuman", "new": "New product"}


# ── Baca template ──
def is_template(data: bytes) -> bool:
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            return {"SUMMARY", "SALES", "PRODUCT"} <= set(_sheet_paths(z))
    except (zipfile.BadZipFile, KeyError, ET.ParseError):
        return False


def _month_of(v) -> str | None:
    if isinstance(v, datetime):
        return f"{v:%Y-%m}"
    m = re.match(r"\s*([A-Z]+)\s+(\d{4})\s*$", str(v or "").upper())
    return f"{m.group(2)}-{MONTHS.index(m.group(1)) + 1:02d}" if m and m.group(1) in MONTHS else None


def _find(ws, text, col=None):
    for row in ws.iter_rows(min_col=col, max_col=col):
        for c in row:
            if isinstance(c.value, str) and c.value.strip().upper().startswith(text.upper()):
                return c
    return None


def read_template(data: bytes) -> dict:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        if sum(i.file_size for i in z.infolist()) > MAX_UNZIPPED:
            raise ValueError("Template report terlalu besar.")
    wb = openpyxl.load_workbook(io.BytesIO(data))
    ws = wb["SALES"]
    snap = {"month": None, "sales": {}, "tables": {}, "values": {}, "days": None, "days_note": None}

    def slot(sheet, cell):
        addr, v = f"{sheet}!{cell.coordinate}", cell.value
        if cell.data_type == "f":
            raise ValueError(f"Sel {addr} di template berisi rumus, padahal seharusnya sel input. "
                             "Kembalikan sel itu menjadi angka/kosong lalu upload lagi.")
        snap["values"][addr] = v if v is None or isinstance(v, (int, float, str)) else str(v)
        return addr

    c = _find(wb["SUMMARY"], "BULAN LAPORAN")
    if c is not None:
        snap["month"] = _month_of(wb["SUMMARY"].cell(c.row, c.column + 1).value)
    if not snap["month"]:
        raise ValueError("Bulan laporan di sheet SUMMARY tidak terbaca. Isi dengan format seperti: DESEMBER 2026")

    head = _find(ws, "Week 1")
    if head is None:
        raise ValueError("Judul kolom 'Week 1' tidak ditemukan di sheet SALES.")
    for key, label in SALES_ROWS.items():
        c = _find(ws, label, 2)
        if c is None:
            raise ValueError(f"Baris '{label}' tidak ditemukan di sheet SALES.")
        snap["sales"][key] = [slot("SALES", ws.cell(c.row, head.column + i)) for i in range(5)]
    c = _find(ws, "Hari aktif MTD", 2)
    if c is not None:
        snap["days"] = slot("SALES", ws.cell(c.row, 3))
        note = ws.cell(c.row, 4)
        if str(note.value or "").startswith("← jumlah hari"):
            snap["days_note"] = slot("SALES", note)

    for key, (sheet, title) in TABLES.items():
        t = wb[sheet]
        c = _find(t, title)
        if c is None:
            continue
        cols = {}
        for col in range(c.column, t.max_column + 1):
            cols.setdefault(str(t.cell(c.row + 1, col).value or "").strip().upper(), col)
        if not {"NO", "NAMA PRODUCT", "QTY", "HARGA"} <= set(cols):
            continue
        rows, r = [], c.row + 2
        while isinstance(t.cell(r, cols["NO"]).value, (int, float)):
            rows.append([slot(sheet, t.cell(r, cols[k])) for k in ("NAMA PRODUCT", "QTY", "HARGA")])
            r += 1
        snap["tables"][key] = rows
    return snap


# ── Angka per minggu ──
def _int(v):
    return None if v is None or pd.isna(v) else int(round(float(v)))


def month_days(month: str) -> int:
    return pd.Timestamp(month + "-01").days_in_month


def week_days(month: str, w: int) -> list:
    first = pd.Timestamp(month + "-01")
    return [first + pd.Timedelta(days=d - 1) for d in range(7 * w - 6, min(7 * w, month_days(month)) + 1)]


def weekly(data: core.Data, branch: str, month: str) -> dict:
    """minggu (1..5) -> angka. Minggu tanpa data tidak dimuat."""
    out = {}

    def sel(df, days):
        m = df["date"].isin(days)
        return df[m] if branch == core.ALL_BRANCH else df[m & (df["branch"] == branch)]
    for w in range(1, 6):
        days = week_days(month, w)
        d, t = (sel(data.daily, days), sel(data.det, days)) if days else (data.daily.iloc[:0], data.det.iloc[:0])
        if not len(d):
            continue
        k = {c: _int(d[c].sum()) for c in ("item_sales", "disc", "net", "gross", "bills")}
        # rincian (meal period, menu) hanya sah bila Sales by Item lengkap untuk minggu itu
        k["detail_ok"] = len(t) > 0 and abs(t["sales"].sum() - d["item_sales"].sum()) < 1
        k["qty"] = _int(t["qty"].sum()) if k["detail_ok"] else None
        meal = t.groupby("meal")["sales"].sum()
        for i, name in enumerate(core.MEAL_NAMES):
            k[f"meal{i}"] = _int(meal.get(name, 0)) if k["detail_ok"] else None
        for c in core.EXTRA:
            k[c] = _int(t[c].sum()) if k["detail_ok"] and t[c].notna().all() else None
        summ = set(zip(d.loc[d["src"] == "summary", "branch"], d.loc[d["src"] == "summary", "date"]))
        spread = t[(t["est"].fillna(1) > 0) & (t["disc"] > 0)]
        k["est"] = any(x not in summ for x in zip(spread["branch"], spread["date"]))
        brs = d["branch"].unique()
        k["gap"] = [x for x in days if not any((b, x) in data.covered for b in brs)]
        k["days"] = len(days) - len(k["gap"])
        out[w] = k
    return out


def _rank(det: pd.DataFrame) -> pd.DataFrame:
    """Qty, sales, harga efektif per menu; urut qty lalu sales."""
    if not len(det):
        return pd.DataFrame(columns=["item", "category", "qty", "sales", "price"])
    d = det.assign(_k=det["item"].str.upper())
    g = d.groupby("_k").agg(item=("item", "first"), category=("category", "first"), qty=("qty", "sum"), sales=("sales", "sum"))
    g = g[g["qty"] > 0].sort_values(["qty", "sales", "item"], ascending=[False, False, True]).reset_index(drop=True)
    g["price"] = g["sales"] / g["qty"]
    return g


def _month_det(det, branch, month):
    d = det[det["month"] == month]
    return d if branch == core.ALL_BRANCH else d[d["branch"] == branch]


def _day_list(days) -> str:
    return ", ".join(str(d.day) for d in days)


# ── Rencana pengisian ──
def plan(data: core.Data, det: pd.DataFrame, branch: str, month: str, excl: list, snap: dict | None):
    """-> (weeks, writes, warnings, error). `det` sudah punya kolom grp. snap=None: tanpa template."""
    weeks, writes, warn = weekly(data, branch, month), [], []
    label = f"{MONTHS[int(month[5:]) - 1].title()} {month[:4]}"
    if branch == core.ALL_BRANCH and len(data.branches) > 1:
        return weeks, [], [], "Template ini untuk 1 outlet. Pilih dulu cabangnya di filter Cabang."
    if not weeks:
        have = ", ".join(core.month_label(m) for m in data.months)
        return weeks, [], [], f"Report ini untuk {label}, tetapi data yang di-upload hanya untuk {have}."

    if len(data.checks) and (data.checks["Hasil"] != "✅").any():
        warn.append("Ada cek file yang tidak cocok. Lihat tabel 'Cek isi file' di bawah sebelum memakai angkanya.")
    for w, k in weeks.items():
        if k["gap"]:
            warn.append(f"Week {w}: belum ada data untuk tanggal {_day_list(k['gap'])}. Kalau outlet buka, upload file yang lengkap.")
        if k["est"]:
            warn.append(f"Week {w}: diskon bill hanya perkiraan, karena 1 file memuat beberapa minggu dan POS hanya menulis total "
                        "diskonnya. Supaya persis, upload file per minggu atau tambahkan file Summary Sales.")
        if not k["detail_ok"]:
            warn.append(f"Week {w}: rincian Sales by Item tidak lengkap, jadi meal period dan menu tidak diisi.")
    if snap is None:
        return weeks, [], warn, None

    vals = snap["values"]

    def put(what, addr, new):
        old = vals.get(addr)
        writes.append({"addr": addr, "what": what, "old": old, "new": new})

    names = {"net": "Net Sales", "gross": "Gross Sales", "bills": "Number of Bill", "disc": "Bill Discount",
             "void": "Void Sales", **{f"meal{i}": n for i, n in enumerate(core.MEAL_NAMES)}}
    for w, k in weeks.items():
        for key, name in names.items():
            if k[key] is not None:
                put(f"Week {w} · {name}", snap["sales"][key][w - 1], k[key])

    kept = [w for w in range(1, 6) if w not in weeks and vals.get(snap["sales"]["net"][w - 1]) not in (None, "", 0)]
    if kept:
        warn.append(f"Week {', '.join(map(str, kept))} tidak ada di data upload: angka yang sudah ada di template dibiarkan.")
    days = sum(k["days"] for k in weeks.values()) + sum(len(week_days(month, w)) for w in kept)
    if snap["days"]:
        put("Hari aktif MTD", snap["days"], days)
    if snap["days_note"]:
        ws = " + ".join(f"W{w}" for w in sorted([*weeks, *kept]))
        put("Keterangan hari aktif", snap["days_note"], f"← jumlah hari yang sudah terinput ({ws} = {days} hari)")

    # Top 10 & new product adalah angka MTD: hanya sah bila semua minggu di report ada rinciannya
    lack = kept + [w for w, k in weeks.items() if not k["detail_ok"]]
    if lack:
        warn.append(f"Tabel Top 10 dan New Product tidak diisi: butuh Sales by Item Week {', '.join(map(str, sorted(lack)))} "
                    "juga, karena tabel itu dihitung dari total sebulan berjalan.")
        return weeks, writes, warn, None
    d = _month_det(det, branch, month)
    base = d[~core._excl_mask(d["item"], excl)]
    other = sorted(base.loc[base["grp"] == "Lainnya", "category"].unique())
    if other:
        warn.append(f"Kategori {', '.join(other)} belum dikelompokkan dan dihitung sebagai makanan. Ubah di Pengelompokan kategori bila salah.")
    new = _rank(d[d["category"].map(core.ncat) == NEW_CATEGORY])
    lists = {"food": _rank(base[~base["grp"].isin(["Minuman", "Paket & Event"])]), "drink": _rank(base[base["grp"] == "Minuman"]),
             "new": new}
    for key, rows in snap["tables"].items():
        g = lists[key]
        if key == "new":
            old = {str(vals[r[0]]).upper() for r in rows if vals.get(r[0])}
            if not len(g):
                continue
            if not old <= set(new["item"].str.upper()):
                warn.append("Tabel New Product di SUMMARY sudah berisi menu lain, jadi dibiarkan.")
                continue
            if len(g) > len(rows):
                warn.append(f"Ada {len(g)} menu di kategori Sajian Anyar; tabel New Product hanya memuat {len(rows)} teratas.")
        for i, (a_name, a_qty, a_price) in enumerate(rows):
            x = g.iloc[i] if i < len(g) else None
            if x is None and vals.get(a_name) in (None, "") and vals.get(a_qty) in (None, ""):
                continue
            t = f"{TABLE_LABEL[key]} {i + 1}"
            put(t + " · Nama", a_name, None if x is None else x["item"])
            put(t + " · Qty", a_qty, None if x is None else _int(x["qty"]))
            # harga efektif = sales / qty, supaya rumus QTY x HARGA di template persis sama dengan sales POS
            put(t + " · Harga", a_price, None if x is None else (_int(x["price"]) if float(x["price"]).is_integer() else float(x["price"])))
    return weeks, writes, warn, None


# ── Tampilan tab ──
ROWS = [("Net Sales", "net"), ("Gross Sales (+ service & pajak)", "gross"), ("Jumlah bill", "bills"), ("Rata-rata per bill", "avg"),
        ("Porsi terjual", "qty"), ("Diskon bill", "disc"), ("Diskon item", "disc_item"), ("Void", "void"),
        ("Service", "service"), ("Pajak", "tax"), *[(n, f"meal{i}") for i, n in enumerate(core.MEAL_NAMES)],
        ("Hari tercakup", "days")]


def _weekly_table(weeks: dict) -> pd.DataFrame:
    rows = []
    for name, key in ROWS:
        if key == "avg":
            v = [_int(k["net"] / k["bills"]) if k["bills"] else None for k in weeks.values()]
            n = sum(k["bills"] for k in weeks.values())
            mtd = _int(sum(k["net"] for k in weeks.values()) / n) if n else None
        else:
            v = [k[key] for k in weeks.values()]
            mtd = None if None in v else sum(v)
        rows.append([name, *v, mtd])
    return pd.DataFrame(rows, columns=["Keterangan", *[f"Week {w}" for w in weeks], "MTD"], dtype=object)


def _pivot(d: pd.DataFrame, by: list, weeks: dict, net: float) -> pd.DataFrame:
    d = d.assign(week=core.week_of(d["date"]))
    g = d.groupby(by).agg(qty=("qty", "sum"), sales=("sales", "sum"))
    q = d.pivot_table(index=by, columns="week", values="qty", aggfunc="sum", fill_value=0)
    g = g.sort_values(["sales", "qty"], ascending=False)
    out = g.index.to_frame(index=False).rename(columns={"item": "Menu", "category": "Kategori"})
    for w in weeks:
        out[f"Qty W{w}"] = core._plain(q[w].reindex(g.index)).values if w in q.columns else 0
    out["Qty MTD"], out["Sales MTD"] = core._plain(g["qty"]).values, core._plain(g["sales"]).values
    out["Kontribusi %"] = (g["sales"] / net * 100).round(2).values if net else 0.0
    return out


def _same(a, b) -> bool:
    if a in (None, "") or b in (None, ""):
        return a in (None, "") and b in (None, "")
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) < 0.005
    return str(a) == str(b)


def render(ui, data, det, branch, month, excl, snap):
    weeks, writes, warn, err = plan(data, det, branch, month, excl, snap)
    ui.h3(f"Report {MONTHS[int(month[5:]) - 1].title()} {month[:4]}")
    if err:
        ui._add("warn", text=err)
    for w in warn:
        ui._add("warn", text=w)
    ui._add("report", ready=bool(writes), template=snap is not None)
    if weeks:
        ui.h3("Angka per minggu")
        ui.table(_weekly_table(weeks), "weekly")
        ui.note("Meal period dan sales menu dihitung sebelum diskon bill, jadi jumlahnya = Net Sales + diskon bill.")
    if writes:
        rank = {"BERUBAH": 0, "baru": 1, "sama": 2}
        st = ["sama" if _same(x["old"], x["new"]) else "baru" if x["old"] in (None, "") else "BERUBAH" for x in writes]
        ui.h3(f"Sel yang diisi: {st.count('baru')} baru, {st.count('BERUBAH')} berubah, {st.count('sama')} sudah sama")
        ui.table(pd.DataFrame({"Sel": [x["addr"].replace("!", " ") for x in writes], "Keterangan": [x["what"] for x in writes],
                               "Isi sekarang": [x["old"] for x in writes], "Dari POS": [x["new"] for x in writes],
                               "Status": st}, dtype=object).sort_values("Status", key=lambda s: s.map(rank), kind="stable"), "writes")
    if len(data.checks):
        ui.h3("Cek isi file")
        ui.table(data.checks, "checks")
    d = _month_det(det, branch, month)
    if len(d) and weeks:
        net = sum(k["net"] for k in weeks.values())
        ui.h3("Rekap kategori")
        ui.table(_pivot(d, ["category"], weeks, net), "cat")
        ui.h3("Rekap semua menu")
        ui.table(_pivot(d, ["item", "category"], weeks, net), "items")
    ui.note("Tidak ada di file POS, tetap diisi manual: target sales, pax, channel (dine in, take away, GoFood, konsinyasi), "
            "menu engineering, complain, people, maintenance, budget, RAB, issue.")


# ── Tulis ke .xlsx ──
_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
       "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


def _sheet_paths(z: zipfile.ZipFile) -> dict:
    rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
    out = {}
    for s in ET.fromstring(z.read("xl/workbook.xml")).findall("m:sheets/m:sheet", _NS):
        t = rels[s.get(f"{{{_NS['r']}}}id")]
        out[s.get("name")] = t.lstrip("/") if t.startswith("/") else posixpath.normpath("xl/" + t)
    return out


def _cell_xml(ref: str, attrs: str, v) -> str:
    style = re.search(r'\bs="\d+"', attrs)
    head = f'<c r="{ref}"' + (f" {style.group(0)}" if style else "")
    if v is None:
        return head + "/>"
    if isinstance(v, str):
        return f'{head} t="inlineStr"><is><t xml:space="preserve">{escape(v)}</t></is></c>'
    return f"{head}><v>{v!r}</v></c>"


def _set_cell(xml: str, ref: str, v) -> str:
    m = re.search(rf'<c\b(?=[^>]*\sr="{ref}")([^>]*?)(?:/>|>.*?</c>)', xml, re.S)
    if m:
        return xml[:m.start()] + _cell_xml(ref, m.group(1), v) + xml[m.end():]
    if v is None:
        return xml
    col, row = re.match(r"([A-Z]+)(\d+)", ref).groups()
    m = re.search(rf'(<row\b(?=[^>]*\sr="{row}")[^>]*?)(?:/>|>(.*?)</row>)', xml, re.S)
    if not m:
        raise ValueError(f"Baris {row} tidak ditemukan di template.")
    body, pos = m.group(2) or "", None
    for c in re.finditer(r'<c\b[^>]*?\sr="([A-Z]+)\d+"', body):
        if column_index_from_string(c.group(1)) > column_index_from_string(col):
            pos = c.start()
            break
    pos = len(body) if pos is None else pos
    return xml[:m.start()] + m.group(1) + ">" + body[:pos] + _cell_xml(ref, "", v) + body[pos:] + "</row>" + xml[m.end():]


def _force_recalc(xml: str) -> str:
    m = re.search(r"<calcPr\b[^>]*?(/?)>", xml)
    if m:
        tag = re.sub(r'\s(fullCalcOnLoad|calcMode)="[^"]*"', "", m.group(0))
        return xml[:m.start()] + tag.replace("<calcPr", '<calcPr fullCalcOnLoad="1"', 1) + xml[m.end():]
    for end in (r"</definedNames>|<definedNames\s*/>", r"</externalReferences>", r"</functionGroups>", r"</sheets>"):
        m = re.search(end, xml)
        if m:
            return xml[:m.end()] + '<calcPr fullCalcOnLoad="1"/>' + xml[m.end():]
    raise ValueError("Struktur template tidak dikenali.")


def _store_results(xml: str, res: dict) -> str:
    """Simpan hasil rumus ke sel, supaya angka langsung tampil di pratinjau HP yang tidak menghitung rumus."""
    def put(m):
        ref = re.search(r'\sr="([A-Z]+\d+)"', m.group(1))
        v = res.get(ref.group(1)) if ref else None
        if v is None:
            return m.group(0)
        attrs = re.sub(r'\st="[^"]*"', "", m.group(1))
        kind = ' t="b"' if isinstance(v, bool) else ' t="str"' if isinstance(v, str) else ""
        text = escape(v) if isinstance(v, str) else repr(int(v) if isinstance(v, bool) else v)
        return f"<c{attrs}{kind}>{m.group(2)}<v>{text}</v></c>"
    return re.sub(r"<c\b([^>]*)(?<!/)>\s*(<f\b(?:[^>]*/>|[^>]*>[^<]*</f>))\s*</c>", put, xml)


def fill(data: bytes, writes: list) -> bytes:
    """Isi sel input, lalu hitung ulang semua rumus yang bergantung padanya."""
    body = _write_cells(data, writes)
    res, out = rumus.Book(body).results(), io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(body)) as zi, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        paths = {p: n for n, p in _sheet_paths(zi).items()}
        for item in zi.infolist():
            b = zi.read(item.filename)
            if item.filename in paths:
                b = _store_results(b.decode("utf-8"), res.get(paths[item.filename], {})).encode("utf-8")
            zo.writestr(item, b, zipfile.ZIP_DEFLATED)
    return out.getvalue()


def _write_cells(data: bytes, writes: list) -> bytes:
    by_sheet = {}
    for x in writes:
        sheet, ref = x["addr"].split("!")
        by_sheet.setdefault(sheet, []).append((ref, x["new"]))
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as zi, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        paths = {p: n for n, p in _sheet_paths(zi).items()}
        for item in zi.infolist():
            body = zi.read(item.filename)
            if item.filename in paths:
                xml = body.decode("utf-8")
                for ref, v in by_sheet.get(paths[item.filename], []):
                    xml = _set_cell(xml, ref, v)
                # buang hasil rumus lama; yang baru dihitung di fill()
                xml = re.sub(r"(</f>|<f\b[^>]*/>)\s*<v>[^<]*</v>", r"\1", xml)
                body = xml.encode("utf-8")
            elif item.filename == "xl/workbook.xml":
                body = _force_recalc(body.decode("utf-8")).encode("utf-8")
            zo.writestr(item, body, zipfile.ZIP_DEFLATED)
    return out.getvalue()
