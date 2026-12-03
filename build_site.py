import csv
import html
import json
import math
import os
import re
import shutil
import zipfile
from collections import Counter
from datetime import date, datetime
from pathlib import Path
from urllib.parse import quote

import openpyxl

BASE = Path(__file__).resolve().parent
OUT = Path(os.environ.get("SITE_OUT", BASE)).resolve()
WORKBOOK = Path(os.environ.get("WORKBOOK", BASE.parent / "CPNS_2026_Formasi_Terverifikasi.xlsx")).resolve()
DATA = OUT / "data"
DOWNLOADS = OUT / "downloads"
SHEETS_DIR = DATA / "sheets"
for folder in (DATA, DOWNLOADS, SHEETS_DIR):
    folder.mkdir(parents=True, exist_ok=True)

META_PATH = Path(os.environ.get("SITE_META", BASE / "data" / "meta.json"))
META = {
    "formation_as_of": "2026-12-02",
    "formation_date_label": "2 Desember 2026",
    "applicant_as_of": "2026-12-01",
    "applicant_date_label": "1 Desember 2026",
}
if META_PATH.exists():
    META.update(json.loads(META_PATH.read_text(encoding="utf-8")))

SHEETS = [
    ("Ringkasan", "ringkasan"),
    ("Alokasi Nasional", "alokasi-nasional"),
    ("Formasi Instansi", "formasi-instansi"),
    ("Formasi CPNS 2026", "formasi-cpns-2026"),
    ("Ringkasan Instansi 2026", "ringkasan-instansi-2026"),
    ("Statistik Instansi 2026", "statistik-instansi-2026"),
    ("Statistik 2024", "statistik-2024"),
    ("Tracker Pelamar Formasi 2026", "tracker-pelamar-formasi-2026"),
    ("Riwayat Pelamar Instansi 2026", "riwayat-pelamar-instansi-2026"),
    ("Metodologi & Sumber", "metodologi-sumber"),
    ("Data Belum Tersedia", "data-belum-tersedia"),
    ("Sumber", "sumber"),
    ("Gaji & TUKIN", "gaji-tukin"),
    ("BPKP 2026", "bpkp-2026"),
]

FIELD_SLUGS = [
    "no", "instansi", "jenis_pengadaan", "jenis_formasi", "nama_jabatan",
    "lokasi_formasi", "nama_pendidikan", "jumlah", "usia_min", "usia_max",
    "penghasilan_min", "penghasilan_max", "estimasi_penghasilan", "kode_jabatan",
    "event", "id", "pelamar_instansi", "submit_instansi", "quota_instansi",
    "rasio_pelamar_instansi", "rasio_submit_instansi", "tanggal_data_instansi",
    "pelamar_formasi", "submit_formasi", "ms_formasi", "tanggal_data_formasi",
    "catatan_formasi",
]


def clean(value):
    if isinstance(value, str):
        value = value.replace("\ufffd", " - ").replace("\u2013", " - ").replace("\u2014", " - ")
        value = re.sub(r"[ \t]+", " ", value).strip()
        return value
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    return value


def read(ws, row, column):
    return clean(ws.cell(row, column).value)


def rows_for(ws, start=1, end=None, max_col=None):
    end = end or ws.max_row
    max_col = max_col or ws.max_column
    return [[read(ws, row, column) for column in range(1, max_col + 1)] for row in range(start, end + 1)]


def nonempty(row):
    return any(value not in (None, "") for value in row)


def as_int(value):
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return int(value)
    try:
        return int(str(value).replace(".", "").replace(",", ""))
    except ValueError:
        return None


def as_float(value):
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).replace(".", "").replace(",", "."))
    except ValueError:
        return None


def fmt_num(value):
    number = as_int(value)
    if number is None:
        return "" if value in (None, "") else html.escape(str(value))
    return f"{number:,}".replace(",", ".")


def fmt_ratio(value):
    number = as_float(value)
    if number is None:
        return ""
    return f"{number:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_ratio_short(value):
    number = as_float(value)
    if number is None:
        return ""
    return f"{number:.1f}".replace(".", ",") + "×"


def fmt_percent(value):
    number = as_float(value)
    if number is None:
        return ""
    return f"{number:.1f}".replace(".", ",") + "%"


def log_meter(value, maximum, label="", markers=()):
    value = max(0.0, as_float(value) or 0.0)
    maximum = max(1.0, as_float(maximum) or 1.0)
    denominator = math.log10(1 + maximum) or 1.0
    width = max(0.0, min(100.0, math.log10(1 + value) / denominator * 100))
    marker_html = "".join(
        f'<span class="meter-marker" style="left:{max(0.0, min(100.0, math.log10(1 + marker) / denominator * 100)):.1f}%"></span>'
        for marker in markers
    )
    title = f' aria-label="{esc(label)}"' if label else ""
    return f'<span class="meter meter--log"{title} aria-hidden="true"><span style="width:{width:.1f}%"></span>{marker_html}</span>'


def percent_meter(value, label=""):
    value = max(0.0, min(100.0, as_float(value) or 0.0))
    title = f' aria-label="{esc(label)}"' if label else ""
    return f'<span class="meter meter--percent"{title} aria-hidden="true"><span style="width:{value:.1f}%"></span></span>'


def fmt_money(value):
    number = as_int(value)
    if number is None:
        return ""
    return "Rp" + f"{number:,}".replace(",", ".")


def esc(value):
    return html.escape("" if value is None else str(value), quote=True)


def instansi_link(value):
    name = clean(value)
    return f'<a href="formasi.html?instansi={quote(name, safe="")}">{esc(name)}</a>'


def short(value, limit=96):
    value = clean(value)
    if len(value) <= limit:
        return esc(value)
    cut = value[:limit]
    split = cut.rsplit(" ", 1)[0] if " " in cut else cut
    return esc(split.rstrip(" ,;|") + "…")


def list_parts(value):
    return [part.strip() for part in clean(value).split("|") if part.strip()]


def summary_list(value, count=2):
    parts = list_parts(value)
    if not parts:
        return ""
    text = " / ".join(parts[:count])
    if len(parts) > count:
        text += f" · +{len(parts) - count}"
    return short(text, 100)


def unit_path(value, parent="", limit=90):
    parts = list_parts(value)
    if len(parts) > 1 and parts[0] == clean(parent):
        parts = parts[1:]
    return short(" | ".join(parts), limit)


def display_text(value):
    value = clean(value)
    if isinstance(value, str):
        return value.replace(" - ", ", ")
    return value

HEADER_CASE = {
    "UMUM": "Umum",
    "PENYANDANG DISABILITAS": "Penyandang disabilitas",
    "PUTRA/PUTRI PAPUA": "Putra/putri Papua",
    "LULUSAN TERBAIK": "Lulusan terbaik",
    "TUKIN": "Tukin",
}


def display_header(value):
    value = display_text(value)
    if isinstance(value, str):
        return HEADER_CASE.get(value, value)
    return value




def meter(value, maximum, label=None):
    value = as_float(value) or 0
    maximum = as_float(maximum) or 1
    percent = max(0, min(100, value / maximum * 100))
    title = f' aria-label="{esc(label)}"' if label else ""
    return f'<span class="meter"{title} aria-hidden="true"><span style="width:{percent:.1f}%"></span></span>'


def table(headers, rows, numeric_columns=(), caption="", header_attrs=None, raw_headers=False, table_attrs=""):
    head = []
    for index, header in enumerate(headers):
        attrs = f" {header_attrs[index]}" if header_attrs and index < len(header_attrs) and header_attrs[index] else ""
        content = header if raw_headers else esc(header)
        head.append(f'<th scope="col" class="{"num" if index in numeric_columns else ""}"{attrs}>{content}</th>')
    body = []
    for row in rows:
        cells = []
        for index, value in enumerate(row):
            if isinstance(value, tuple):
                content, is_numeric = value
            else:
                content, is_numeric = value, index in numeric_columns
            cells.append(f'<td class="{"num" if is_numeric else ""}">{content}</td>')
        body.append("<tr>" + "".join(cells) + "</tr>")
    caption_html = f'<caption class="visually-hidden">{esc(caption)}</caption>' if caption else ""
    table_attr = f" {table_attrs}" if table_attrs else ""
    return (
        '<div class="table-scroll">'
        f'<table class="data"{table_attr}>{caption_html}<thead><tr>{"".join(head)}</tr></thead>'
        f'<tbody>{"".join(body)}</tbody></table></div>'
    )


def kv_table(rows, headers=("Field", "Nilai")):
    head = "".join(f"<th scope=\"col\">{esc(header)}</th>" for header in headers)
    body = []
    for row in rows:
        label, value = row
        if label is None and value is None:
            continue
        if value is None:
            body.append(f'<tr class="section-row"><th scope="rowgroup" colspan="2">{esc(label)}</th></tr>')
        else:
            body.append(f'<tr><th scope="row">{esc(label)}</th><td>{esc(value)}</td></tr>')
    return (
        '<div class="table-scroll">'
        f'<table class="data kv"><thead><tr>{head}</tr></thead><tbody>{"".join(body)}</tbody></table></div>'
    )


def page_head(title, lead, actions):
    links = "".join(
        f'<a class="btn{" btn--primary" if primary else ""}" href="{esc(href)}">{esc(label)}</a>'
        for label, href, primary in actions
    )
    return (
        '<header class="page-head">'
        f'<div><h1>{esc(title)}</h1><p class="lead">{esc(lead)}</p></div>'
        f'<div class="actions">{links}</div>'
        "</header>"
    )


def stat_row(items):
    cells = "".join(
        f'<li><span class="figure">{esc(figure)}</span><span class="stat-label">{esc(label)}</span></li>'
        for figure, label in items
    )
    return f'<ul class="stats" aria-label="Angka kunci">{cells}</ul>'


def section(identifier, title, intro, content):
    intro_html = f'<p class="lead">{esc(intro)}</p>' if intro else ""
    return (
        f'<section class="section" id="{esc(identifier)}">'
        f'<div class="section-head"><h2>{esc(title)}</h2>{intro_html}</div>'
        f"{content}</section>"
    )


def page(title, description, active, main, script=""):
    nav_items = [
        ("index.html", "Ikhtisar"),
        ("formasi.html", "Formasi"),
        ("instansi.html", "Instansi"),
        ("analisis.html", "Analisis"),
        ("historis.html", "2024"),
        ("gaji.html", "Gaji"),
        ("data.html", "Data"),
    ]
    nav = "".join(
        f'<a href="{href}"{" aria-current=\"page\"" if href == active else ""}>{label}</a>'
        for href, label in nav_items
    )
    extra_script = f'<script src="{script}" defer></script>' if script else ""
    return f"""<!doctype html>
<html lang="id">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{esc(title)} - Register CPNS 2026</title>
<meta name="description" content="{esc(description)}">
<link rel="icon" href="assets/favicon.svg" type="image/svg+xml">
<meta name="theme-color" content="#c7c8cb">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Hanken+Grotesk:wght@500;600&family=Newsreader:ital,opsz,wght@0,6..72,400;0,6..72,500;1,6..72,400&family=IBM+Plex+Mono:wght@400;500&display=swap" rel="stylesheet">
<link rel="stylesheet" href="assets/tokens.css">
<link rel="stylesheet" href="assets/base.css">
<link rel="stylesheet" href="assets/styles.css">
</head>
<body>
<a class="skip-link" href="#main">Lewati ke konten</a>
<header class="topbar">
  <div class="container topbar-inner">
    <a class="wordmark" href="index.html" aria-label="Register CPNS 2026, beranda">Register CPNS 2026</a>
    <button class="nav-toggle" type="button" aria-expanded="false" aria-controls="site-nav">Menu</button>
    <nav class="nav" id="site-nav" aria-label="Navigasi utama">{nav}</nav>
  </div>
</header>
<main id="main" class="container">
{main}
</main>
<footer class="site-footer">
  <div class="container footer-grid">
    <div>
      <p class="footer-title">Register CPNS 2026</p>
      <p>Data dari API SSCASN, BKN, PANRB, dan rekap resmi instansi. Bukan pengganti pengumuman resmi.</p>
    </div>
    <div>
      <p class="footer-label">Formasi per <time datetime="{META["formation_as_of"]}">{esc(META["formation_date_label"])}</time> · Pelamar per <time datetime="{META["applicant_as_of"]}">{esc(META["applicant_date_label"])}</time></p>
      <p><a href="data.html">Semua sheet dan sumber</a></p>
    </div>
  </div>
</footer>
<script src="assets/app.js" defer></script>
{extra_script}
</body>
</html>"""


wb = openpyxl.load_workbook(WORKBOOK, data_only=True)

# Core data
ws_stats = wb["Statistik Instansi 2026"]
stats_2026 = []
for row in range(6, ws_stats.max_row + 1):
    instansi = read(ws_stats, row, 2)
    if not instansi or str(instansi).strip().upper() == "TOTAL":
        continue
    stats_2026.append({
        "no": as_int(read(ws_stats, row, 1)),
        "instansi": instansi,
        "pelamar": as_int(read(ws_stats, row, 3)),
        "submit": as_int(read(ws_stats, row, 4)),
        "quota": as_int(read(ws_stats, row, 5)),
        "ratio_pelamar": as_float(read(ws_stats, row, 6)),
        "ratio_submit": as_float(read(ws_stats, row, 7)),
        "tanggal": read(ws_stats, row, 8),
        "sumber": read(ws_stats, row, 9),
        "catatan": read(ws_stats, row, 10),
    })
stats_by_name = {row["instansi"]: row for row in stats_2026}

ws_summary = wb["Ringkasan Instansi 2026"]
summary_2026 = []
for row in range(6, ws_summary.max_row + 1):
    summary_instansi = read(ws_summary, row, 2)
    if not summary_instansi or str(summary_instansi).strip().upper() == "TOTAL":
        continue
    summary_2026.append({
        "no": as_int(read(ws_summary, row, 1)),
        "instansi": read(ws_summary, row, 2),
        "formasi": as_int(read(ws_summary, row, 3)),
        "baris": as_int(read(ws_summary, row, 4)),
        "jabatan": as_int(read(ws_summary, row, 5)),
        "umum": as_int(read(ws_summary, row, 6)),
        "disabilitas": as_int(read(ws_summary, row, 7)),
        "papua": as_int(read(ws_summary, row, 8)),
        "lulusan": as_int(read(ws_summary, row, 9)),
        "gaji_min": as_int(read(ws_summary, row, 10)),
        "gaji_max": as_int(read(ws_summary, row, 11)),
        "rata_min": as_int(read(ws_summary, row, 12)),
        "rata_max": as_int(read(ws_summary, row, 13)),
        "tukin": read(ws_summary, row, 14),
        "catatan": read(ws_summary, row, 15),
        "pelamar": as_int(read(ws_summary, row, 16)),
        "submit": as_int(read(ws_summary, row, 17)),
        "ratio_pelamar": as_float(read(ws_summary, row, 18)),
        "ratio_submit": as_float(read(ws_summary, row, 19)),
        "tanggal": read(ws_summary, row, 20),
    })

ws_2024 = wb["Statistik 2024"]
stats_2024 = []
for row in range(6, 28):
    stats_2024.append({
        "no": as_int(read(ws_2024, row, 1)),
        "instansi_2026": read(ws_2024, row, 2),
        "instansi_2024": read(ws_2024, row, 3),
        "formasi": as_int(read(ws_2024, row, 4)),
        "pendaftar": as_int(read(ws_2024, row, 5)),
        "submit": as_int(read(ws_2024, row, 6)),
        "ms": as_int(read(ws_2024, row, 7)),
        "tms": as_int(read(ws_2024, row, 8)),
        "belum": as_int(read(ws_2024, row, 9)),
        "ratio_pendaftar": as_float(read(ws_2024, row, 10)),
        "ratio_submit": as_float(read(ws_2024, row, 11)),
        "ratio_ms": as_float(read(ws_2024, row, 12)),
        "status": read(ws_2024, row, 13),
        "catatan": read(ws_2024, row, 14),
        "ratio_2026": as_float(read(ws_2024, row, 15)),
        "ratio_submit_2026": as_float(read(ws_2024, row, 16)),
    })

ws_history = wb["Riwayat Pelamar Instansi 2026"]
history = []
for row in range(5, 27):
    history.append({
        "tanggal": read(ws_history, row, 1),
        "instansi": read(ws_history, row, 2),
        "pelamar": as_int(read(ws_history, row, 3)),
        "submit": as_int(read(ws_history, row, 4)),
        "quota": as_int(read(ws_history, row, 5)),
        "ratio_pelamar": as_float(read(ws_history, row, 6)),
        "ratio_submit": as_float(read(ws_history, row, 7)),
        "sumber": read(ws_history, row, 8),
    })

ws_alloc = wb["Alokasi Nasional"]
allocation = []
for row in range(5, 19):
    allocation.append({
        "no": as_int(read(ws_alloc, row, 1)),
        "kelompok": read(ws_alloc, row, 2),
        "bidang": read(ws_alloc, row, 3),
        "jumlah": as_int(read(ws_alloc, row, 4)),
    })

ws_bpkp = wb["BPKP 2026"]
bpkp = []
for row in range(6, 27):
    bpkp.append({
        "no": as_int(read(ws_bpkp, row, 1)),
        "kode": read(ws_bpkp, row, 2),
        "jabatan": read(ws_bpkp, row, 3),
        "jenjang": read(ws_bpkp, row, 4),
        "jenis": read(ws_bpkp, row, 5),
        "jumlah": as_int(read(ws_bpkp, row, 6)),
        "gaji_min": as_int(read(ws_bpkp, row, 7)),
        "gaji_max": as_int(read(ws_bpkp, row, 8)),
        "kisaran": read(ws_bpkp, row, 9),
        "tukin": read(ws_bpkp, row, 10),
        "kualifikasi": read(ws_bpkp, row, 11),
        "lokasi": read(ws_bpkp, row, 12),
        "sumber": read(ws_bpkp, row, 13),
    })

ws_gaji = wb["Gaji & TUKIN"]
salary_rows = []
for row in range(7, 13):
    salary_rows.append({
        "no": as_int(read(ws_gaji, row, 1)),
        "instansi": read(ws_gaji, row, 2),
        "formasi": as_int(read(ws_gaji, row, 3)),
        "gaji_min": as_int(read(ws_gaji, row, 4)),
        "gaji_max": as_int(read(ws_gaji, row, 5)),
        "status": read(ws_gaji, row, 6),
        "sumber": read(ws_gaji, row, 7),
    })

ws_ring = wb["Ringkasan"]
timeline = [{"label": read(ws_ring, row, 1), "date": read(ws_ring, row, 2)} for row in range(5, 13)]
ring_notes = [read(ws_ring, row, 1) for row in range(23, 28) if read(ws_ring, row, 1)]
api_notes = [{"label": read(ws_ring, row, 1), "value": read(ws_ring, row, 2)} for row in range(39, 49)]

ws_formasi_instansi = wb["Formasi Instansi"]
formasi_instansi_rows = []
for row in range(5, 17):
    formasi_instansi_rows.append([read(ws_formasi_instansi, row, column) for column in range(1, 12)])
formasi_instansi_headers = [read(ws_formasi_instansi, 4, column) for column in range(1, 12)]

ws_pending = wb["Data Belum Tersedia"]
pending_rows = [[read(ws_pending, row, column) for column in range(1, 4)] for row in range(5, 16)]
pending_headers = [read(ws_pending, 4, column) for column in range(1, 4)]
pending_variant = [[read(ws_pending, row, column) for column in range(1, 4)] for row in range(19, 24)]

ws_sources = wb["Sumber"]
source_rows = [[read(ws_sources, row, column) for column in range(1, 5)] for row in range(5, 27)]
source_headers = [read(ws_sources, 4, column) for column in range(1, 5)]

ws_tracker = wb["Tracker Pelamar Formasi 2026"]
tracker_headers = [read(ws_tracker, 5, column) for column in range(1, 15)]
tracker_sources = [[read(ws_tracker, row, column) for column in range(1, 5)] for row in range(11, 15)]

# Formations
ws_form = wb["Formasi CPNS 2026"]
formation_labels = [read(ws_form, 3, column) for column in range(1, 28)]
formation_rows = []
for row in range(4, ws_form.max_row + 1):
    values = [read(ws_form, row, column) for column in range(1, 28)]
    if nonempty(values):
        formation_rows.append(values)

formation_payload = {
    "fields": FIELD_SLUGS,
    "labels": formation_labels,
    "rows": formation_rows,
    "source": f"API SSCASN, diperiksa {META['formation_date_label']}",
}
with open(DATA / "formations.json", "w", encoding="utf-8") as handle:
    json.dump(formation_payload, handle, ensure_ascii=False, separators=(",", ":"))

# Raw sheets + downloads
raw_sheets = {}
manifest = []
for title, slug in SHEETS:
    if title == "Formasi CPNS 2026":
        csv_path = DOWNLOADS / f"{slug}.csv"
        with open(csv_path, "w", encoding="utf-8", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(formation_labels)
            writer.writerows(formation_rows)
        manifest.append({
            "sheet": title,
            "slug": slug,
            "rows": len(formation_rows),
            "csv": f"downloads/{slug}.csv",
            "json": "data/formations.json",
        })
        continue
    ws = wb[title]
    rows = rows_for(ws)
    raw_sheets[title] = rows
    nonempty_count = sum(1 for row in rows if nonempty(row))
    csv_path = DOWNLOADS / f"{slug}.csv"
    with open(csv_path, "w", encoding="utf-8", newline="") as handle:
        csv.writer(handle).writerows(rows)
    json_path = DOWNLOADS / f"{slug}.json"
    with open(json_path, "w", encoding="utf-8") as handle:
        json.dump({"sheet": title, "rows": rows}, handle, ensure_ascii=False, separators=(",", ":"))
    manifest.append({
        "sheet": title,
        "slug": slug,
        "rows": nonempty_count,
        "csv": f"downloads/{slug}.csv",
        "json": f"downloads/{slug}.json",
    })

with open(DOWNLOADS / "manifest.json", "w", encoding="utf-8") as handle:
    json.dump(manifest, handle, ensure_ascii=False, indent=2)

with zipfile.ZipFile(DOWNLOADS / "all-data.zip", "w", zipfile.ZIP_DEFLATED) as archive:
    for item in manifest:
        archive.write(OUT / item["csv"], f"{item['slug']}.csv")
        if item["json"].startswith("downloads/"):
            archive.write(OUT / item["json"], f"{item['slug']}.json")
    archive.write(DATA / "formations.json", "formasi-cpns-2026.json")

# Overview figures
total_national = sum(row["jumlah"] or 0 for row in allocation)
phtc = sum(row["jumlah"] or 0 for row in allocation if row["kelompok"].startswith("PHTC"))
sector = total_national - phtc
api_quota = sum(row["quota"] or 0 for row in stats_2026)
pelamar = sum(row["pelamar"] or 0 for row in stats_2026)
submit = sum(row["submit"] or 0 for row in stats_2026)
salary_min = min(row["gaji_min"] for row in summary_2026 if row["gaji_min"] is not None)
salary_max = max(row["gaji_max"] for row in summary_2026 if row["gaji_max"] is not None)
missing_salary = sum(1 for row in formation_rows if row[10] is None or row[11] is None)

site_data = {
    "meta": {
        "generated": META["formation_as_of"],
        "formation_as_of": META["formation_as_of"],
        "applicant_as_of": META["applicant_as_of"],
        "sources": ["API SSCASN", "BKN", "PANRB", "rekap instansi"],
    },
    "overview": {
        "national": total_national,
        "phtc": phtc,
        "sector": sector,
        "api_quota": api_quota,
        "pelamar": pelamar,
        "submit": submit,
        "instansi": len(stats_2026),
        "formation_rows": len(formation_rows),
        "missing_salary": missing_salary,
        "salary_min": salary_min,
        "salary_max": salary_max,
    },
    "stats_2026": stats_2026,
    "summary_2026": summary_2026,
    "stats_2024": stats_2024,
    "history": history,
    "allocation": allocation,
    "bpkp": bpkp,
    "salary_rows": salary_rows,
    "timeline": timeline,
    "api_notes": api_notes,
}
with open(DATA / "site.json", "w", encoding="utf-8") as handle:
    json.dump(site_data, handle, ensure_ascii=False, indent=2)

# Shared fragments
STATS_2026 = stats_2026
SUMMARY_2026 = summary_2026
STATS_2024 = stats_2024
HISTORY = history
ALLOCATION = allocation
BPKP = bpkp
SALARY_ROWS = salary_rows

# Helpers for page tables
def stats_table():
    ordered = sorted(STATS_2026, key=lambda row: row["pelamar"] or 0, reverse=True)
    max_ratio = max((row["ratio_pelamar"] or 0) for row in ordered) or 1
    national_ratio = (sum(row["pelamar"] or 0 for row in ordered) / sum(row["quota"] or 0 for row in ordered)) if ordered else 0
    rows = []
    for row in ordered:
        ratio = row["ratio_pelamar"] or 0
        pelamar = row["pelamar"] or 0
        submit = row["submit"] or 0
        percent = (submit / pelamar * 100) if pelamar else 0
        rows.append([
            instansi_link(row["instansi"]),
            (fmt_num(pelamar), True),
            (fmt_num(submit), True),
            (f'{fmt_percent(percent)}{percent_meter(percent, "Persentase submit")}', True),
            (fmt_num(row["quota"]), True),
            (f'{fmt_ratio_short(ratio)}{log_meter(ratio, max_ratio, "Pelamar per kuota", (1, national_ratio))}', True),
        ])
    return table(
        [
            '<button class="sort-button" type="button" data-sort="name">Instansi</button>',
            '<button class="sort-button" type="button" data-sort="pelamar">Pelamar</button>',
            '<button class="sort-button" type="button" data-sort="submit">Submit</button>',
            '<button class="sort-button" type="button" data-sort="percent">% submit</button>',
            '<button class="sort-button" type="button" data-sort="quota">Kuota</button>',
            '<button class="sort-button" type="button" data-sort="ratio">Pelamar per kuota</button>',
        ],
        rows,
        numeric_columns=(1, 2, 3, 4, 5),
        caption="Statistik pelamar dan submit per instansi 2026",
        header_attrs=["", 'aria-sort="descending"', "", "", "", ""],
        raw_headers=True,
        table_attrs='data-sort-table="instansi"',
    )


def summary_table():
    rows = []
    for row in SUMMARY_2026:
        rows.append([
            instansi_link(row["instansi"]),
            (fmt_num(row["formasi"]), True),
            (fmt_num(row["baris"]), True),
            (fmt_num(row["jabatan"]), True),
            (f'{fmt_money(row["gaji_min"])} - {fmt_money(row["gaji_max"])}', True),
            esc(row["tukin"]),
        ])
    return table(
        ["Instansi", "Formasi", "Baris", "Jabatan", "Gaji min - max", "TUKIN"],
        rows,
        numeric_columns=(1, 2, 3, 4),
        caption="Formasi dan gaji per instansi 2026",
    )


def history_table():
    rows = []
    for row in HISTORY:
        rows.append([
            esc(row["tanggal"]),
            esc(row["instansi"]),
            (fmt_num(row["pelamar"]), True),
            (fmt_num(row["submit"]), True),
            (fmt_num(row["quota"]), True),
            (fmt_ratio(row["ratio_pelamar"]), True),
            (fmt_ratio(row["ratio_submit"]), True),
        ])
    return table(
        ["Tanggal", "Instansi", "Pelamar", "Submit", "Quota", "Pelamar / quota", "Submit / quota"],
        rows,
        numeric_columns=(2, 3, 4, 5, 6),
        caption="Riwayat pelamar per instansi 2026",
    )


def stats_2024_table():
    max_2024 = max((row["ratio_pendaftar"] or 0) for row in STATS_2024) or 1
    max_2026 = max((row["ratio_2026"] or 0) for row in STATS_2024) or 1
    rows = []
    for row in STATS_2024:
        rows.append([
            instansi_link(row["instansi_2026"]),
            esc(row["instansi_2024"]),
            (fmt_num(row["formasi"]), True),
            (fmt_num(row["pendaftar"]), True),
            (fmt_num(row["submit"]), True),
            (fmt_num(row["ms"]), True),
            (f'{fmt_ratio(row["ratio_pendaftar"])}{meter(row["ratio_pendaftar"], max_2024, "Rasio 2024")}', True),
            (f'{fmt_ratio(row["ratio_2026"])}{meter(row["ratio_2026"], max_2026, "Rasio 2026")}', True),
            esc(row["status"]),
        ])
    return table(
        ["Instansi 2026", "Instansi 2024", "Formasi 2024", "Pendaftar 2024", "Submit 2024", "MS 2024", "Pendaftar / formasi 2024", "Pelamar / quota 2026", "Mapping"],
        rows,
        numeric_columns=(2, 3, 4, 5, 6, 7),
        caption="Statistik historis 2024 per instansi",
    )


def allocation_table():
    maximum = max((row["jumlah"] or 0) for row in ALLOCATION) or 1
    rows = []
    for row in ALLOCATION:
        rows.append([
            esc(row["bidang"]),
            esc(row["kelompok"]),
            (fmt_num(row["jumlah"]), True),
            (meter(row["jumlah"], maximum, "Porsi alokasi"), True),
        ])
    return table(
        ["Bidang", "Kelompok", "Formasi", "Porsi"],
        rows,
        numeric_columns=(2,),
        caption="Alokasi nasional per bidang",
    )


def bpkp_table():
    rows = []
    for row in BPKP:
        rows.append([
            esc(row["kode"]),
            esc(row["jabatan"]),
            esc(row["jenjang"]),
            esc(row["jenis"]),
            (fmt_num(row["jumlah"]), True),
            (f'{fmt_money(row["gaji_min"])} - {fmt_money(row["gaji_max"])}', True),
            esc(row["tukin"]),
        ])
    return table(
        ["Kode", "Jabatan", "Jenjang", "Jenis", "Jumlah", "Gaji min - max", "TUKIN"],
        rows,
        numeric_columns=(4, 5),
        caption="Rincian formasi dan gaji BPKP 2026",
    )


def salary_summary_table():
    rows = []
    for row in SALARY_ROWS:
        rows.append([
            instansi_link(row["instansi"]),
            (fmt_num(row["formasi"]), True),
            (fmt_money(row["gaji_min"]), True),
            (fmt_money(row["gaji_max"]), True),
            esc(row["status"]),
        ])
    return table(
        ["Instansi", "Formasi", "Gaji min", "Gaji max", "Status TUKIN"],
        rows,
        numeric_columns=(1, 2, 3),
        caption="Kisaran gaji per instansi 2026",
    )


# Analytics page
TYPE_LABELS = {
    "UMUM": "Umum",
    "PENYANDANG DISABILITAS": "Penyandang disabilitas",
    "PUTRA/PUTRI PAPUA": "Putra/putri Papua",
    "LULUSAN TERBAIK": "Lulusan terbaik",
}
LEVEL_ORDER = ["S-3", "S-2", "S-1", "D-IV", "D-III", "D-II", "D-I", "SLTA", "SMA", "SMK", "PROFESI"]
LEVEL_LABELS = {"PROFESI": "Profesi"}


def title_label(value):
    value = clean(value)
    return value.title() if value.isupper() else value


def education_levels(value):
    found = set(re.findall(r"(S-3|S-2|S-1|D-IV|D-III|D-II|D-I|SLTA|SMA|SMK|PROFESI)", str(value or "").upper()))
    return [level for level in LEVEL_ORDER if level in found]


def chart_bar(title, intro, items, *, detail_label="Kuota", link=False, note=""):
    maximum = max((item["value"] for item in items), default=0) or 1
    rows = []
    for item in items:
        label = instansi_link(item["label"]) if link else esc(item["label"])
        width = max(0, min(100, item["value"] / maximum * 100))
        detail = f'<span class="chart-detail">{esc(item["detail"])}</span>' if item.get("detail") else ""
        rows.append(
            f'<div class="chart-row"><span class="chart-label">{label}</span>'
            f'<span class="chart-track"><span class="chart-bar" style="width:{width:.1f}%"></span></span>'
            f'<span class="chart-value">{fmt_num(item["value"])}</span>{detail}</div>'
        )
    aria = "; ".join(f"{item['label']}: {fmt_num(item['value'])}" for item in items)
    fallback_rows = [[esc(item["label"]), (fmt_num(item["value"]), True), esc(item.get("detail", ""))] for item in items]
    fallback = table(["Label", detail_label, "Keterangan"], fallback_rows, numeric_columns=(1,), caption=title)
    note_html = f'<p class="chart-note">{esc(note)}</p>' if note else ""
    return f'''<figure class="chart">
      <figcaption><h3>{esc(title)}</h3><p>{esc(intro)}</p></figcaption>
      <div class="chart-rows" role="img" aria-label="{esc(aria)}">{"".join(rows)}</div>
      {note_html}
      <details class="chart-data"><summary>Lihat angka</summary>{fallback}</details>
    </figure>'''


def scatter_chart(points):
    width, height = 760, 340
    left, right, top, bottom = 58, 20, 18, 42
    max_quota = max((point["quota"] for point in points), default=1) * 1.08
    max_pelamar = max((point["pelamar"] for point in points), default=1) * 1.08
    plot_width = width - left - right
    plot_height = height - top - bottom

    def x(value):
        return left + (value / max_quota) * plot_width

    def y(value):
        return height - bottom - (value / max_pelamar) * plot_height

    circles = []
    for point in points:
        ratio = point.get("ratio") or 0
        title = f'{point["instansi"]}: {fmt_num(point["quota"])} kuota, {fmt_num(point["pelamar"])} pelamar, rasio {fmt_ratio(ratio)}'
        circles.append(
            f'<circle class="scatter-point" cx="{x(point["quota"]):.1f}" cy="{y(point["pelamar"]):.1f}" r="4.5">'
            f'<title>{esc(title)}</title></circle>'
        )
    grid = []
    for step in range(1, 5):
        gx = left + plot_width * step / 5
        gy = height - bottom - plot_height * step / 5
        grid.append(f'<line class="scatter-grid" x1="{gx:.1f}" y1="{top}" x2="{gx:.1f}" y2="{height - bottom}"></line>')
        grid.append(f'<line class="scatter-grid" x1="{left}" y1="{gy:.1f}" x2="{width - right}" y2="{gy:.1f}"></line>')
    fallback_rows = [
        [instansi_link(point["instansi"]), (fmt_num(point["quota"]), True), (fmt_num(point["pelamar"]), True), (fmt_ratio(point["ratio"]), True)]
        for point in points
    ]
    fallback = table(["Instansi", "Kuota", "Pelamar", "Pelamar / kuota"], fallback_rows, numeric_columns=(1, 2, 3), caption="Quota dan pelamar per instansi")
    return f'''<figure class="chart chart--wide">
      <figcaption><h3>Quota dan pelamar per instansi</h3><p>Satu titik untuk setiap instansi. Angka pelamar adalah snapshot per instansi, bukan per formasi.</p></figcaption>
      <svg class="scatter" viewBox="0 0 {width} {height}" role="img" aria-label="Sebaran kuota dan pelamar untuk {len(points)} instansi">
        <line class="scatter-axis" x1="{left}" y1="{height - bottom}" x2="{width - right}" y2="{height - bottom}"></line>
        <line class="scatter-axis" x1="{left}" y1="{top}" x2="{left}" y2="{height - bottom}"></line>
        {"".join(grid)}
        <text class="scatter-label" x="{left + plot_width / 2:.1f}" y="{height - 10}">Kuota</text>
        <text class="scatter-label" x="14" y="{top + plot_height / 2:.1f}" transform="rotate(-90 14 {top + plot_height / 2:.1f})">Pelamar</text>
        {"".join(circles)}
      </svg>
      <p class="chart-note">Rasio pelamar per kuota adalah statistik tingkat instansi; bukan probabilitas kelulusan.</p>
      <details class="chart-data"><summary>Lihat angka</summary>{fallback}</details>
    </figure>'''


def salary_range_chart(rows):
    valid = [row for row in rows if row.get("gaji_min") is not None and row.get("gaji_max") is not None]
    if not valid:
        return ""
    minimum = min(row["gaji_min"] for row in valid)
    maximum = max(row["gaji_max"] for row in valid)
    span = max(1, maximum - minimum)
    rendered = []
    for row in sorted(valid, key=lambda item: item["gaji_min"]):
        left = (row["gaji_min"] - minimum) / span * 100
        width = max(0.8, (row["gaji_max"] - row["gaji_min"]) / span * 100)
        rendered.append(
            f'<div class="chart-row chart-row--range"><span class="chart-label">{instansi_link(row["instansi"])}</span>'
            f'<span class="chart-track"><span class="chart-range" style="left:{left:.1f}%;width:{width:.1f}%"></span></span>'
            f'<span class="chart-value">{fmt_money(row["gaji_min"])} - {fmt_money(row["gaji_max"])}</span></div>'
        )
    fallback_rows = [
        [instansi_link(row["instansi"]), (fmt_money(row["gaji_min"]), True), (fmt_money(row["gaji_max"]), True)]
        for row in sorted(valid, key=lambda item: item["gaji_min"])
    ]
    fallback = table(["Instansi", "Gaji minimum", "Gaji maksimum"], fallback_rows, numeric_columns=(1, 2), caption="Rentang estimasi penghasilan per instansi")
    return f'''<figure class="chart chart--wide">
      <figcaption><h3>Rentang estimasi penghasilan</h3><p>Garis menunjukkan batas minimum dan maksimum yang dicantumkan API untuk setiap instansi.</p></figcaption>
      <div class="chart-rows chart-rows--ranges" role="img" aria-label="Rentang gaji per instansi">{"".join(rendered)}</div>
      <p class="chart-note">Estimasi penghasilan bukan rincian gaji pokok dan TUKIN.</p>
      <details class="chart-data"><summary>Lihat angka</summary>{fallback}</details>
    </figure>'''


type_rows = Counter()
type_quota = Counter()
for row in formation_rows:
    key = clean(row[3]).upper() or "TIDAK DISEBUTKAN"
    type_rows[key] += 1
    type_quota[key] += int(row[7] or 0)
type_items = [
    {
        "label": TYPE_LABELS.get(key, key.title()),
        "value": count,
        "detail": f"{fmt_num(type_quota[key])} kuota",
    }
    for key, count in sorted(type_rows.items(), key=lambda item: item[1], reverse=True)
]

level_rows = Counter()
level_quota = Counter()
for row in formation_rows:
    for level in education_levels(row[6]):
        level_rows[level] += 1
        level_quota[level] += int(row[7] or 0)
level_items = [
    {"label": LEVEL_LABELS.get(level, level), "value": level_rows[level], "detail": f"{fmt_num(level_quota[level])} kuota"}
    for level in LEVEL_ORDER if level_rows[level]
]

salary_bands = [
    ("Di bawah Rp5 juta", 0, 5_000_000),
    ("Rp5 sampai Rp7,5 juta", 5_000_000, 7_500_000),
    ("Rp7,5 sampai Rp10 juta", 7_500_000, 10_000_000),
    ("Rp10 sampai Rp12,5 juta", 10_000_000, 12_500_000),
    ("Rp12,5 sampai Rp15 juta", 12_500_000, 15_000_000),
    ("Rp15 juta ke atas", 15_000_000, float("inf")),
]
band_rows = Counter()
band_quota = Counter()
for row in formation_rows:
    salary = int(row[10] or 0)
    for label, low, high in salary_bands:
        if low <= salary < high:
            band_rows[label] += 1
            band_quota[label] += int(row[7] or 0)
            break
band_items = [
    {"label": label, "value": band_rows[label], "detail": f"{fmt_num(band_quota[label])} kuota"}
    for label, _, _ in salary_bands if band_rows[label]
]

job_quota = Counter()
job_rows = Counter()
for row in formation_rows:
    key = clean(row[4])
    job_quota[key] += int(row[7] or 0)
    job_rows[key] += 1
job_items = [
    {"label": title_label(key), "value": job_quota[key], "detail": f"{fmt_num(job_rows[key])} baris"}
    for key, _ in job_quota.most_common(10)
]

top_quota = sorted(summary_2026, key=lambda row: row["formasi"] or 0, reverse=True)[:10]
top_pelamar = sorted(stats_2026, key=lambda row: row["pelamar"] or 0, reverse=True)[:10]
quota_items = [{"label": row["instansi"], "value": row["formasi"] or 0, "detail": f"{fmt_num(row['baris'])} baris"} for row in top_quota]
pelamar_items = [{"label": row["instansi"], "value": row["pelamar"] or 0, "detail": f"rasio {fmt_ratio(row['ratio_pelamar'])}"} for row in top_pelamar]

scatter_points = [
    {
        "instansi": row["instansi"],
        "quota": row["quota"] or 0,
        "pelamar": row["pelamar"] or 0,
        "ratio": row["ratio_pelamar"] or 0,
    }
    for row in stats_2026 if row["quota"]
]

comparison_rows = sorted(
    [row for row in stats_2024 if row.get("ratio_2026") is not None],
    key=lambda row: row["ratio_2026"],
    reverse=True,
)[:10]
comparison_table_rows = [
    [
        instansi_link(row["instansi_2026"]),
        esc(row["instansi_2024"]),
        (fmt_ratio(row["ratio_pendaftar"]), True),
        (fmt_ratio(row["ratio_2026"]), True),
        esc(row["status"]),
    ]
    for row in comparison_rows
]
comparison_html = table(
    ["Instansi 2026", "Padanan 2024", "Pendaftar / formasi 2024", "Pelamar / kuota 2026", "Mapping"],
    comparison_table_rows,
    numeric_columns=(2, 3),
    caption="Perbandingan rasio 2024 dan 2026",
)

analytics_payload = {
    "meta": META,
    "formation_types": type_items,
    "education_levels": level_items,
    "salary_bands": band_items,
    "top_jobs": job_items,
    "instansi_quota": quota_items,
    "instansi_pelamar": pelamar_items,
    "scatter": scatter_points,
}
with open(DATA / "analytics.json", "w", encoding="utf-8") as handle:
    json.dump(analytics_payload, handle, ensure_ascii=False, indent=2)

analisis_main = page_head(
    "Apa yang bisa dibaca dari data.",
    "Komposisi, peringkat, sebaran, dan rentang gaji dari 21.429 formasi CPNS 2026.",
    [("Buka formasi", "formasi.html", True), ("Unduh analitik JSON", "data/analytics.json", False)],
) + stat_row([
    (fmt_num(len(formation_rows)), "Baris formasi"),
    (fmt_num(api_quota), "Kuota API"),
    (fmt_num(len(stats_2026)), "Instansi"),
    (fmt_num(len(set(clean(row[4]) for row in formation_rows))), "Jabatan"),
    (fmt_num(len(level_rows)), "Jenjang"),
]) + section(
    "komposisi",
    "Komposisi formasi",
    "Distribusi jumlah formasi menurut jenis dan jenjang pendidikan.",
    '<div class="chart-grid">'
    + chart_bar("Jenis formasi", "Jumlah formasi per jenis formasi.", type_items, detail_label="Kuota")
    + chart_bar("Jenjang pendidikan", "Formasi yang mencantumkan setiap jenjang; satu formasi dapat mencantumkan beberapa jenjang.", level_items, detail_label="Kuota")
    + "</div>",
) + section(
    "peringkat",
    "Peringkat instansi",
    "Sepuluh instansi dengan formasi dan pelamar terbesar.",
    '<div class="chart-grid">'
    + chart_bar("Kuota terbesar", "Jumlah kebutuhan formasi per instansi.", quota_items, detail_label="Baris data", link=True)
    + chart_bar("Pelamar terbesar", "Snapshot pelamar per instansi; bukan angka final.", pelamar_items, detail_label="Rasio", link=True)
    + "</div>",
) + section(
    "jabatan",
    "Jabatan dengan kuota terbesar",
    "Sepuluh nama jabatan dengan total kebutuhan terbesar di seluruh instansi.",
    chart_bar("Kuota per jabatan", "Jumlah kebutuhan pada sepuluh jabatan teratas.", job_items, detail_label="Baris data"),
) + section(
    "sebaran",
    "Sebaran pelamar dan kuota",
    "Membandingkan besar kuota dengan jumlah pelamar pada tingkat instansi.",
    scatter_chart(scatter_points),
) + section(
    "gaji",
    "Rentang gaji",
    "Estimasi penghasilan minimum dan maksimum per instansi.",
    salary_range_chart(summary_2026),
) + section(
    "historis",
    "2024 dan 2026",
    "Perbandingan rasio pada instansi dengan padanan 2024. Baca status mapping sebelum membandingkan.",
    comparison_html + '<p class="section-link"><a href="historis.html">Buka analisis 2024 lengkap</a></p>',
) + section(
    "catatan",
    "Catatan data",
    "",
    '<ul class="notes"><li>Angka pelamar dan submit adalah per instansi, bukan per formasi.</li><li>Data pelamar masih snapshot 1 Desember 2026; angka dapat berubah sampai pendaftaran ditutup.</li><li>Rasio adalah statistik deskriptif, bukan probabilitas kelulusan.</li><li>Gaji adalah estimasi; TUKIN tidak dipisahkan di sumber.</li></ul>',
)

# Overview page
composition = f"""
<section class="composition" aria-labelledby="composition-title">
  <div class="composition-head">
    <h3 id="composition-title">PHTC dan sektor prioritas</h3>
    <p class="num">{fmt_num(total_national)} formasi</p>
  </div>
  <div class="composition-bar" role="img" aria-label="Komposisi alokasi nasional: {fmt_num(phtc)} formasi PHTC dan {fmt_num(sector)} formasi sektor prioritas lain">
    <span class="composition-seg" style="width:{(phtc / total_national * 100):.1f}%"></span>
    <span class="composition-seg composition-seg--other" style="width:{(sector / total_national * 100):.1f}%"></span>
  </div>
  <div class="composition-legend">
    <p><span class="legend-mark"></span>PHTC dan prioritas presiden <span class="num">{fmt_num(phtc)}</span></p>
    <p><span class="legend-mark legend-mark--other"></span>Sektor prioritas lain <span class="num">{fmt_num(sector)}</span></p>
  </div>
</section>
"""

overview_main = page_head(
    "CPNS 2026, dalam tabel.",
    "Formasi, pelamar, gaji, dan catatan sumber dalam satu register.",
    [("Jelajahi formasi", "formasi.html", True), ("Unduh CSV", "downloads/formasi-cpns-2026.csv", False)],
) + stat_row([
    (fmt_num(total_national), "Formasi nasional"),
    (fmt_num(api_quota), "Formasi di API"),
    (fmt_num(pelamar), "Pelamar per 1 Desember"),
    (fmt_num(submit), "Submit per 1 Desember"),
    (fmt_num(len(stats_2026)), "Instansi di API"),
]) + section(
    "alokasi",
    "Alokasi nasional",
    "154.052 formasi dibagi ke program prioritas dan sektor lain.",
    composition + allocation_table(),
) + section(
    "cakupan",
    "Cakupan API",
    "API SSCASN memuat 21.429 baris dan 132.498 kebutuhan dari 22 instansi.",
    table(
        ["Ukuran", "Nilai"],
        [
            ["Baris formasi", (fmt_num(len(formation_rows)), True)],
            ["Kebutuhan di API", (fmt_num(api_quota), True)],
            ["Total nasional PANRB", (fmt_num(total_national), True)],
            ["Selisih cakupan", (fmt_num(total_national - api_quota), True)],
            ["Instansi di API", (fmt_num(len(stats_2026)), True)],
            ["Baris tanpa angka gaji", (fmt_num(missing_salary), True)],
            ["Rentang gaji", (f"{fmt_money(salary_min)} - {fmt_money(salary_max)}", True)],
        ],
        numeric_columns=(1,),
        caption="Cakupan data API",
    )
    + '<p class="section-link"><a href="instansi.html">Buka statistik per instansi</a></p>',
) + section(
    "jadwal",
    "Jadwal seleksi",
    "",
    table(
        ["Tahap", "Tanggal"],
        [[esc(item["label"]), esc(item["date"])] for item in timeline],
        caption="Jadwal seleksi CPNS 2026",
    ),
) + section(
    "catatan",
    "Catatan",
    "",
    f"""<ul class="notes">
<li>Angka pelamar dan submit adalah per instansi, bukan per formasi. BKN belum merilis angka per formasi.</li>
<li>Data 2024 adalah rekap per instansi. Instansi yang dipecah atau digabung pada 2026 ditandai di halaman 2024.</li>
<li>Gaji adalah estimasi dari API atau dokumen instansi. TUKIN tidak dipisahkan di sumber.</li>
</ul>
<p class="section-link"><a href="data.html">Buka semua sheet dan sumber</a></p>""",
)

# Formasi page
static_rows = []
max_quota = max((row[7] or 0) for row in formation_rows) or 1
for index, row in enumerate(formation_rows[:40]):
    static_rows.append([
        esc(row[1]),
        short(row[4], 60),
        unit_path(row[5], row[1], 80),
        summary_list(row[6], 2),
        esc(row[3]),
        (fmt_num(row[7]), True),
        (f'{fmt_num(row[8])} - {fmt_num(row[9])}', True),
        (esc(row[12]), True),
        ("", False),
    ])
static_form_table = table(
    ["Instansi", "Jabatan", "Lokasi", "Pendidikan", "Jenis", "Jumlah", "Usia", "Gaji", ""],
    static_rows,
    numeric_columns=(5, 6, 7),
    caption="Formasi CPNS 2026, 40 baris pertama",
)

formasi_main = page_head(
    "Formasi, baris demi baris.",
    f"{fmt_num(len(formation_rows))} baris dari API SSCASN, dengan filter dan detail per baris.",
    [("Unduh CSV", "downloads/formasi-cpns-2026.csv", False), ("Buka data", "data.html", False)],
) + f"""
<form class="filters" data-formation-filters method="get" action="formasi.html">
  <div class="field field--wide">
    <label for="q">Cari</label>
    <input id="q" name="q" type="search" placeholder="Jabatan, instansi, lokasi" autocomplete="off">
  </div>
  <div class="field">
    <label for="instansi">Instansi</label>
    <select id="instansi" name="instansi"><option value="">Semua instansi</option></select>
  </div>
  <div class="field">
    <label for="jenis">Jenis formasi</label>
    <select id="jenis" name="jenis"><option value="">Semua jenis</option></select>
  </div>
  <div class="field">
    <label for="pendidikan">Pendidikan</label>
    <input id="pendidikan" name="pendidikan" type="search" placeholder="S-1, D-III, jurusan" autocomplete="off">
  </div>
  <div class="field">
    <label for="lokasi">Lokasi</label>
    <input id="lokasi" name="lokasi" type="search" placeholder="Kota atau unit" autocomplete="off">
  </div>
  <details class="filter-advanced">
    <summary>Filter angka</summary>
    <div class="filter-advanced-grid">
      <div class="field">
        <label for="jenjang">Jenjang pendidikan</label>
        <select id="jenjang" name="jenjang"><option value="">Semua jenjang</option></select>
      </div>
      <div class="field">
        <label for="quota_min">Kuota minimum</label>
        <input id="quota_min" name="quota_min" type="number" min="0" step="1" inputmode="numeric" placeholder="0">
      </div>
      <div class="field">
        <label for="gaji_min">Gaji minimum (juta)</label>
        <input id="gaji_min" name="gaji_min" type="number" min="0" step="0.1" inputmode="decimal" placeholder="0">
      </div>
      <div class="field">
        <label for="usia">Usia pelamar</label>
        <input id="usia" name="usia" type="number" min="17" max="60" step="1" inputmode="numeric" placeholder="contoh: 25">
      </div>
    </div>
  </details>
  <div class="filter-actions">
    <button class="btn btn--primary" type="submit">Terapkan</button>
    <button class="btn" type="reset">Reset</button>
  </div>
</form>
<div class="result-bar">
  <p class="table-status" role="status" data-formation-status>Memuat data penuh</p>
  <div class="result-actions">
    <label for="sort">Urutkan</label>
    <select id="sort" name="sort">
      <option value="source">Urutan sumber</option>
      <option value="instansi">Instansi A-Z</option>
      <option value="jabatan">Jabatan A-Z</option>
      <option value="quota">Kuota terbesar</option>
      <option value="salary">Gaji terbesar</option>
      <option value="age">Usia maksimal terendah</option>
    </select>
    <button class="btn" type="button" data-formation-export>Unduh hasil filter</button>
    <button class="btn" type="button" data-formation-copy>Salin tautan</button>
  </div>
</div>
<div class="result-summary" data-formation-summary hidden></div>
<div class="filter-chips" data-formation-chips hidden></div>
<p class="scroll-hint">Geser tabel untuk melihat kolom lainnya.</p>
<div data-formation-results>
{static_form_table}
</div>
<nav class="pager" aria-label="Halaman formasi" data-formation-pager hidden>
  <button class="btn" type="button" data-page-prev>Sebelumnya</button>
  <span class="pager-label" data-page-label></span>
  <button class="btn" type="button" data-page-next>Berikutnya</button>
</nav>
<noscript><p class="state">Menampilkan 40 baris pertama. Unduh CSV untuk seluruh {fmt_num(len(formation_rows))} baris.</p></noscript>
<dialog class="detail-dialog" data-formation-dialog aria-labelledby="detail-title">
  <div class="dialog-head">
    <h2 id="detail-title">Detail formasi</h2>
    <button class="btn" type="button" data-dialog-close>Tutup</button>
  </div>
  <div data-formation-detail></div>
</dialog>
"""

# Instansi page
instansi_main = page_head(
    "Pelamar dan quota per instansi.",
    "Pelamar, submit, dan quota dari rilis BKN per 1 Desember 2026. Urutkan berdasarkan pelamar, submit, atau rasio.",
    [("Unduh CSV", "downloads/statistik-instansi-2026.csv", True), ("Buka 2024", "historis.html", False)],
) + stat_row([
    (fmt_num(len(stats_2026)), "Instansi"),
    (fmt_num(pelamar), "Pelamar"),
    (fmt_num(submit), "Submit"),
    (fmt_num(api_quota), "Quota"),
    (f"{fmt_ratio(pelamar / api_quota)}×", "Pelamar per quota"),
]) + section(
    "statistik-instansi",
    "Statistik instansi",
    "Persentase submit adalah submit dibagi pelamar. Rasio pelamar per kuota memakai skala log agar perbedaan ekstrem tetap terbaca.",
    '<div class="table-tools"><label for="filter-instansi">Cari instansi</label><input id="filter-instansi" type="search" placeholder="Nama instansi" data-table-search="#stats-table"><label for="sort-instansi">Urutkan</label><select id="sort-instansi" data-sort-select="instansi"><option value="pelamar">Pelamar terbanyak</option><option value="submit">Submit terbanyak</option><option value="percent">% submit tertinggi</option><option value="quota">Kuota terbesar</option><option value="ratio">Pelamar per kuota tertinggi</option><option value="name">Nama instansi A-Z</option></select></div>'
    + '<p class="table-legend"><span class="legend-line"></span><b>1×</b> berarti satu pelamar per kuota. Tanda kedua adalah rata-rata nasional <b>2,24×</b>. Bar pelamar/kuota memakai skala log. Angka pelamar masih snapshot 1 Desember 2026 dan bukan angka final.</p>'
    + f'<div id="stats-table">{stats_table()}</div>',
) + section(
    "formasi-gaji",
    "Formasi dan gaji",
    "Jumlah formasi, baris, jabatan, dan kisaran gaji per instansi.",
    summary_table(),
) + section(
    "riwayat",
    "Riwayat snapshot",
    "Snapshot pelamar dan submit per 1 Desember 2026. Tambahkan rilis BKN berikutnya di sheet Riwayat.",
    history_table(),
)

# Historis page
historis_main = page_head(
    "Jejak seleksi 2024.",
    "Rekap final BKN 2024, dipetakan ke instansi yang sama pada 2026.",
    [("Buka 2026", "instansi.html", True), ("Unduh CSV", "downloads/statistik-2024.csv", False)],
) + stat_row([
    ("3.963.832", "Pendaftar 2024"),
    ("3.572.414", "Submit 2024"),
    ("2.855.597", "MS 2024"),
    ("599.528", "TMS 2024"),
    ("247.237", "Formasi di rekap"),
]) + section(
    "tabel-2024",
    "Statistik per instansi",
    "Baris bertanda Predecessor memakai instansi gabungan 2024 yang dipecah pada 2026.",
    stats_2024_table(),
) + section(
    "rujukan-2024",
    "Rujukan total",
    "Angka nasional 2024 dan total 22 instansi pada 2026.",
    table(
        ["Ukuran", "2024", "2026"],
        [
            ["Formasi", ("247.237", True), (fmt_num(api_quota), True)],
            ["Pendaftar / pelamar", ("3.963.832", True), (fmt_num(pelamar), True)],
            ["Submit", ("3.572.414", True), (fmt_num(submit), True)],
            ["MS", ("2.855.597", True), ("", True)],
            ["TMS", ("599.528", True), ("", True)],
        ],
        numeric_columns=(1, 2),
        caption="Rujukan total 2024 dan 2026",
    )
    + '<p class="section-link"><a href="data.html">Buka sheet 2024 dan sumber</a></p>',
)

# Gaji page
gaji_main = page_head(
    "Gaji, apa yang tertulis.",
    "Kisaran penghasilan BPKP dan API, dengan catatan TUKIN.",
    [("Buka formasi", "formasi.html", True), ("Unduh CSV", "downloads/bpkp-2026.csv", False)],
) + stat_row([
    (f"{fmt_money(7700000)} - {fmt_money(11500000)}", "BPKP, Lampiran I"),
    (fmt_num(2007), "Formasi BPKP"),
    (f"{fmt_money(salary_min)} - {fmt_money(salary_max)}", "API, semua instansi"),
    (fmt_num(missing_salary), "Baris tanpa gaji"),
    ("Tidak dirinci", "TUKIN di sumber"),
]) + section(
    "bpkp",
    "BPKP 2026",
    "Kisaran penghasilan per jabatan dari Lampiran I BPKP.",
    bpkp_table(),
) + section(
    "gaji-instansi",
    "Kisaran gaji per instansi",
    "Angka API adalah estimasi penghasilan, bukan rincian gaji pokok dan TUKIN.",
    salary_summary_table(),
) + section(
    "catatan-gaji",
    "Catatan",
    "",
    '<ul class="notes"><li>BPKP mencantumkan kisaran penghasilan, bukan komponen TUKIN terpisah.</li><li>API SSCASN memuat estimasi penghasilan minimum dan maksimum per baris.</li><li>Jangan menambahkan TUKIN lagi tanpa tabel resmi.</li></ul>',
)

# Data page
download_rows = [
    [esc(item["sheet"]), (fmt_num(item["rows"]), True), f'<a href="{item["csv"]}">CSV</a>', f'<a href="{item["json"]}">JSON</a>']
    for item in manifest
]
shutil.copyfile(WORKBOOK, DOWNLOADS / "register-cpns-2026.xlsx")
download_rows.append(["Workbook (XLSX)", (fmt_num(len(formation_rows)), True), '<a href="downloads/register-cpns-2026.xlsx">XLSX</a>', ""])
data_main = page_head(
    "Semua sheet dan sumbernya.",
    "Setiap sheet, unduhan CSV, dan metode yang dipakai.",
    [("Unduh semua data", "downloads/all-data.zip", True), ("Buka metodologi", "#metode", False)],
) + section(
    "unduhan",
    "Unduhan",
    f"Data mentah per sheet dalam CSV dan JSON, termasuk {fmt_num(len(formation_rows))} baris formasi.",
    table(["Sheet", "Baris", "CSV", "JSON"], download_rows, numeric_columns=(1,), caption="Daftar unduhan"),
) + section(
    "metode",
    "Metode",
    "Definisi dan batas data yang perlu dibaca sebelum membandingkan angka.",
    '<dl class="method-list"><dt>Pelamar</dt><dd>Orang yang memilih formasi. Belum tentu submit.</dd><dt>Submit</dt><dd>Pelamar yang menyelesaikan pendaftaran.</dd><dt>MS</dt><dd>Memenuhi syarat setelah verifikasi administrasi.</dd><dt>Quota</dt><dd>Jumlah kebutuhan pada formasi.</dd><dt>Rasio</dt><dd>Pelamar atau submit dibagi quota. Bukan probabilitas kelulusan.</dd></dl>'
    '<p class="section-link"><a href="downloads/metodologi-sumber.csv">Unduh sheet Metodologi &amp; Sumber</a></p>',
)


def raw_section(title, rows, header_row, start, end, max_cols=None, note=""):
    header = rows[header_row - 1] if 0 < header_row <= len(rows) else []
    data = rows[start - 1:end]
    max_cols = max_cols or max((len(row) for row in data), default=len(header))
    header = (header + [""] * max_cols)[:max_cols]
    display_headers = [display_header(header[i]) or f"Kolom {i + 1}" for i in range(max_cols)]
    display_rows = []
    for row in data:
        if not nonempty(row[:max_cols]):
            continue
        cells = []
        for index in range(max_cols):
            value = row[index] if index < len(row) else ""
            if isinstance(value, float) and abs(value) < 1000:
                cells.append((fmt_ratio(value), True))
            elif isinstance(value, (int, float)):
                cells.append((fmt_num(value), True))
            else:
                cells.append(esc(display_text(value)))
        display_rows.append(cells)
    content = table(display_headers, display_rows, caption=title)
    if note:
        content += f'<p class="table-note">{esc(note)}</p>'
    return f'<details class="raw-sheet"><summary><span>{esc(title)}</span><span>{fmt_num(len(display_rows))} baris</span></summary>{content}</details>'


def raw_kv_section(title, rows):
    pairs = []
    for row in rows:
        label = row[0] if row else None
        value = row[1] if len(row) > 1 else None
        if label in (None, "") or value in (None, ""):
            continue
        pairs.append((display_text(label), display_text(value)))
    return f'<details class="raw-sheet"><summary><span>{esc(title)}</span><span>{fmt_num(len(pairs))} baris</span></summary>{kv_table(pairs)}</details>'


raw_sections = [
    raw_kv_section("Ringkasan", raw_sheets["Ringkasan"]),
    raw_section("Alokasi Nasional", raw_sheets["Alokasi Nasional"], 4, 5, 23, 4),
    raw_section("Formasi Instansi", raw_sheets["Formasi Instansi"], 4, 5, 20, 11),
    raw_section("Ringkasan Instansi 2026", raw_sheets["Ringkasan Instansi 2026"], 5, 6, 33, 20),
    raw_section("Statistik Instansi 2026", raw_sheets["Statistik Instansi 2026"], 5, 6, 28, 10),
    raw_section("Statistik 2024", raw_sheets["Statistik 2024"], 5, 6, 43, 16),
    raw_section("Riwayat Pelamar Instansi 2026", raw_sheets["Riwayat Pelamar Instansi 2026"], 4, 5, 26, 8),
    raw_section("BPKP 2026", raw_sheets["BPKP 2026"], 5, 6, 33, 13),
    raw_section("Data Belum Tersedia", raw_sheets["Data Belum Tersedia"], 4, 5, 24, 3),
    raw_section("Tracker Pelamar Formasi 2026", raw_sheets["Tracker Pelamar Formasi 2026"], 5, 6, 14, 14),
    raw_kv_section("Metodologi & Sumber", raw_sheets["Metodologi & Sumber"]),
    raw_section("Sumber", raw_sheets["Sumber"], 4, 5, 26, 4),
]

data_main += section(
    "semua-sheet",
    "Semua sheet",
    "Tabel mentah dari workbook. Untuk formasi lengkap, gunakan halaman Formasi atau CSV.",
    f'<details class="raw-sheet"><summary><span>Formasi CPNS 2026</span><span>{fmt_num(len(formation_rows))} baris</span></summary><p class="table-note">Tabel penuh ada di <a href="formasi.html">halaman Formasi</a>. Unduh <a href="downloads/formasi-cpns-2026.csv">CSV</a> atau <a href="data/formations.json">JSON</a>.</p></details>'
    + "".join(raw_sections),
) + section(
    "sumber",
    "Sumber",
    "",
    table(source_headers, [[esc(display_text(value)) for value in row] for row in source_rows], caption="Sumber resmi"),
)

# Write pages
(OUT / "index.html").write_text(page(
    "CPNS 2026, dalam tabel",
    "Register data formasi, pelamar, gaji, dan sumber CPNS 2026.",
    "index.html",
    overview_main,
), encoding="utf-8")
(OUT / "formasi.html").write_text(page(
    "Formasi CPNS 2026",
    f"Jelajahi {fmt_num(len(formation_rows))} baris formasi dari API SSCASN dengan filter dan detail.",
    "formasi.html",
    formasi_main,
    script="assets/formasi.js",
), encoding="utf-8")
(OUT / "instansi.html").write_text(page(
    "Statistik instansi CPNS 2026",
    "Pelamar, submit, quota, formasi, dan gaji per instansi.",
    "instansi.html",
    instansi_main,
), encoding="utf-8")
(OUT / "analisis.html").write_text(page(
    "Analisis CPNS 2026",
    "Komposisi, peringkat, sebaran, dan rentang gaji formasi CPNS 2026.",
    "analisis.html",
    analisis_main,
), encoding="utf-8")
(OUT / "historis.html").write_text(page(
    "Statistik CPNS 2024",
    "Rekap final BKN 2024 per instansi dan perbandingan dengan 2026.",
    "historis.html",
    historis_main,
), encoding="utf-8")
(OUT / "gaji.html").write_text(page(
    "Gaji CPNS 2026",
    "Kisaran penghasilan BPKP dan API SSCASN, dengan catatan TUKIN.",
    "gaji.html",
    gaji_main,
), encoding="utf-8")
(OUT / "data.html").write_text(page(
    "Data dan sumber CPNS 2026",
    "Semua sheet, unduhan CSV dan JSON, metodologi, serta sumber resmi.",
    "data.html",
    data_main,
), encoding="utf-8")

# Simple 404
(OUT / "404.html").write_text(page(
    "Halaman tidak ditemukan",
    "Halaman yang diminta tidak ada. Kembali ke ikhtisar.",
    "",
    page_head("Halaman tidak ditemukan.", "Alamat ini tidak ada dalam register.", [("Kembali ke ikhtisar", "index.html", True)]),
), encoding="utf-8")

if OUT != BASE:
    shutil.copytree(BASE / "assets", OUT / "assets", dirs_exist_ok=True)
    (OUT / ".nojekyll").write_text("", encoding="utf-8")

print("SITE BUILT")
print("formations", len(formation_rows), "stats", len(stats_2026), "manifest", len(manifest))
print("files", [p.name for p in sorted(OUT.glob("*.html"))])
