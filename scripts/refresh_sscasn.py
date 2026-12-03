#!/usr/bin/env python3
"""Refresh the SSCASN formation snapshot and update the base workbook.

The workbook is a seed/input, not a published artifact. The daily workflow
writes an updated copy into the runner workspace and deploys generated files.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import time
import urllib.error
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

import openpyxl

API_BASE = "https://api-rekrutmen.bkn.go.id"
DEFAULT_EVENT_ID = "01a1f6d0-b9de-7098-8ffc-ea929f5ad285"
EVENT_NAME = "Seleksi CASN Nasional 2026"
USER_AGENT = "cpns-register/1.0 (+https://erlaneffendy.github.io/cpns-2026-register/)"
WIB = timezone(timedelta(hours=7))

MONTHS = [
    "Januari", "Februari", "Maret", "April", "Mei", "Juni",
    "Juli", "Agustus", "September", "Oktober", "November", "Desember",
]
MONTH_ALIASES = {
    "jan": 1, "januari": 1,
    "feb": 2, "februari": 2,
    "mar": 3, "maret": 3,
    "apr": 4, "april": 4,
    "mei": 5,
    "jun": 6, "juni": 6,
    "jul": 7, "juli": 7,
    "agu": 8, "ags": 8, "agustus": 8,
    "sep": 9, "september": 9,
    "okt": 10, "oktober": 10,
    "nov": 11, "november": 11,
    "des": 12, "desember": 12,
}


def log(message: str) -> None:
    print(message, flush=True)


def fetch_json(url: str, attempts: int = 3, timeout: int = 180) -> dict:
    last_error: Exception | None = None
    for attempt in range(1, attempts + 1):
        try:
            request = urllib.request.Request(
                url,
                headers={"Accept": "application/json", "User-Agent": USER_AGENT},
            )
            with urllib.request.urlopen(request, timeout=timeout) as response:
                payload = response.read()
            data = json.loads(payload)
            if not isinstance(data, dict):
                raise ValueError("API response is not a JSON object")
            return data
        except (urllib.error.URLError, TimeoutError, ValueError, json.JSONDecodeError) as error:
            last_error = error
            if attempt < attempts:
                wait = attempt * 3
                log(f"Fetch attempt {attempt} failed ({error}); retrying in {wait}s")
                time.sleep(wait)
    raise RuntimeError(f"Unable to fetch {url}: {last_error}")


def clean(value) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def fmt_int(value: int | float | None) -> str:
    if value is None:
        return ""
    return f"{int(round(value)):,}".replace(",", ".")


def fmt_money(value: int | float | None) -> str:
    if value is None:
        return ""
    return "Rp" + fmt_int(value)


def date_label(value: datetime) -> str:
    return f"{value.day} {MONTHS[value.month - 1]} {value.year}"


def parse_indonesian_date(value: str) -> datetime | None:
    match = re.search(r"(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})", value or "")
    if not match:
        return None
    month = MONTH_ALIASES.get(match.group(2).lower())
    if not month:
        return None
    try:
        return datetime(int(match.group(3)), month, int(match.group(1)))
    except ValueError:
        return None


def discover_event(event_id: str | None) -> tuple[str, str]:
    if event_id:
        return event_id, EVENT_NAME
    payload = fetch_json(f"{API_BASE}/portal/api/event", timeout=60)
    if payload.get("error") is not False or not isinstance(payload.get("data"), list):
        raise RuntimeError(f"Event API returned an error: {payload.get('message')}")
    events = [row for row in payload["data"] if isinstance(row, dict)]
    for row in events:
        if clean(row.get("nama_event")) == EVENT_NAME:
            return clean(row["event_id"]), EVENT_NAME
    for row in events:
        if "cpns" in clean(row.get("nama_event")).lower() and "2026" in clean(row.get("nama_event")):
            return clean(row["event_id"]), clean(row.get("nama_event"))
    raise RuntimeError(f"CPNS 2026 event not found in {events}")


def get_stats(ws_stats) -> tuple[list[dict], dict[str, dict]]:
    stats = []
    for row in range(6, ws_stats.max_row + 1):
        name = clean(ws_stats.cell(row, 2).value)
        if not name or name.upper() == "TOTAL":
            continue
        stats.append({
            "row": row,
            "no": ws_stats.cell(row, 1).value,
            "instansi": name,
            "pelamar": ws_stats.cell(row, 3).value,
            "submit": ws_stats.cell(row, 4).value,
            "quota": ws_stats.cell(row, 5).value,
            "tanggal": clean(ws_stats.cell(row, 8).value),
            "sumber": clean(ws_stats.cell(row, 9).value),
            "catatan": clean(ws_stats.cell(row, 10).value),
        })
    return stats, {row["instansi"]: row for row in stats}


def aggregate(rows: list[dict]) -> dict[str, dict]:
    grouped: dict[str, list[dict]] = {}
    for row in rows:
        grouped.setdefault(clean(row.get("instansi")), []).append(row)

    result = {}
    for instansi, items in grouped.items():
        quotas = [int(item.get("jumlah") or 0) for item in items]
        salary_min = [int(item["penghasilan_min"]) for item in items if item.get("penghasilan_min") is not None]
        salary_max = [int(item["penghasilan_max"]) for item in items if item.get("penghasilan_max") is not None]
        jenis = [clean(item.get("jenis_formasi")).upper() for item in items]
        result[instansi] = {
            "rows": len(items),
            "quota": sum(quotas),
            "jabatan": len({clean(item.get("nama_jabatan")) for item in items}),
            "umum": sum(q for q, j in zip(quotas, jenis) if j == "UMUM"),
            "disabilitas": sum(q for q, j in zip(quotas, jenis) if j == "PENYANDANG DISABILITAS"),
            "papua": sum(q for q, j in zip(quotas, jenis) if j in {"PUTRA/PUTRI PAPUA", "PUTRA/PUTRI PAPUA"}),
            "lulusan": sum(q for q, j in zip(quotas, jenis) if j == "LULUSAN TERBAIK"),
            "gaji_min": min(salary_min) if salary_min else None,
            "gaji_max": max(salary_max) if salary_max else None,
            "rata_min": round(sum(salary_min) / len(salary_min)) if salary_min else None,
            "rata_max": round(sum(salary_max) / len(salary_max)) if salary_max else None,
        }
    return result


def update_stats(ws_stats, stats: list[dict], by_instansi: dict[str, dict], api_stats: dict[str, dict]) -> None:
    for row in stats:
        item = by_instansi[row["instansi"]]
        agg = api_stats[row["instansi"]]
        quota = agg["quota"]
        ws_stats.cell(row["row"], 5, quota)
        pelamar = row["pelamar"]
        submit = row["submit"]
        row["quota"] = quota
        ws_stats.cell(row["row"], 6, (pelamar / quota) if quota and pelamar is not None else None)
        ws_stats.cell(row["row"], 7, (submit / quota) if quota and submit is not None else None)


def update_summary(ws_summary, stats_by_instansi: dict[str, dict], api_stats: dict[str, dict], date_text: str) -> None:
    for row in range(6, ws_summary.max_row + 1):
        instansi = clean(ws_summary.cell(row, 2).value)
        if not instansi or instansi.upper() == "TOTAL":
            continue
        agg = api_stats[instansi]
        stat = stats_by_instansi[instansi]
        quota = agg["quota"]
        pelamar = stat["pelamar"]
        submit = stat["submit"]
        values = [
            ws_summary.cell(row, 1).value,
            instansi,
            quota,
            agg["rows"],
            agg["jabatan"],
            agg["umum"],
            agg["disabilitas"],
            agg["papua"],
            agg["lulusan"],
            agg["gaji_min"],
            agg["gaji_max"],
            agg["rata_min"],
            agg["rata_max"],
            "Tidak dirinci di API",
            f"API SSCASN {date_text}",
            pelamar,
            submit,
            (pelamar / quota) if quota and pelamar is not None else None,
            (submit / quota) if quota and submit is not None else None,
            stat["tanggal"],
        ]
        for column, value in enumerate(values, start=1):
            ws_summary.cell(row, column, value)


def formation_values(item: dict, number: int, stat: dict | None, date_text: str) -> list:
    salary_min = item.get("penghasilan_min")
    salary_max = item.get("penghasilan_max")
    if salary_min is not None and salary_max is not None:
        estimasi = f"{fmt_money(salary_min)} - {fmt_money(salary_max)}"
    elif salary_min is not None or salary_max is not None:
        estimasi = f"{fmt_money(salary_min or salary_max)}"
    else:
        estimasi = "Tidak tersedia"
    quota = int(stat.get("quota") or 0) if stat else 0
    pelamar = stat.get("pelamar") if stat else None
    submit = stat.get("submit") if stat else None
    return [
        number,
        clean(item.get("instansi")),
        clean(item.get("jenis_pengadaan")),
        clean(item.get("jenis_formasi")),
        clean(item.get("nama_jabatan")),
        clean(item.get("lokasi_formasi")),
        clean(item.get("nama_pendidikan")),
        int(item.get("jumlah") or 0),
        item.get("usia_min"),
        item.get("usia_max"),
        salary_min,
        salary_max,
        estimasi,
        clean(item.get("jabatan_kode")),
        clean(item.get("nama_event")),
        clean(item.get("id")),
        pelamar,
        submit,
        quota,
        (pelamar / quota) if quota and pelamar is not None else None,
        (submit / quota) if quota and submit is not None else None,
        stat.get("tanggal") if stat else "",
        None,
        None,
        None,
        None,
        "Belum dirilis per formasi",
    ]


def update_formations(ws_form, items: list[dict], stats_by_instansi: dict[str, dict], date_text: str) -> list[dict]:
    old_max = ws_form.max_row
    for index, item in enumerate(items, start=1):
        values = formation_values(item, index, stats_by_instansi.get(clean(item.get("instansi"))), date_text)
        row = index + 3
        for column, value in enumerate(values, start=1):
            ws_form.cell(row, column, value)
    for row in range(4 + len(items), old_max + 1):
        for column in range(1, 28):
            ws_form.cell(row, column).value = None
    return items


def update_totals(ws_stats, ws_summary, stats: list[dict], api_stats: dict[str, dict], items: list[dict], date_text: str) -> None:
    stats_total = next((row for row in range(6, ws_stats.max_row + 1) if clean(ws_stats.cell(row, 2).value).upper() == "TOTAL"), None)
    if stats_total:
        quota = sum((row.get("quota") or 0) for row in stats)
        pelamar = sum((row.get("pelamar") or 0) for row in stats)
        submit = sum((row.get("submit") or 0) for row in stats)
        ws_stats.cell(stats_total, 5, quota)
        ws_stats.cell(stats_total, 6, (pelamar / quota) if quota else None)
        ws_stats.cell(stats_total, 7, (submit / quota) if quota else None)
        ws_stats.cell(stats_total, 10, f"{len(stats)} instansi")

    summary_total = next((row for row in range(6, ws_summary.max_row + 1) if clean(ws_summary.cell(row, 2).value).upper() == "TOTAL"), None)
    if summary_total:
        total_quota = sum(int(item.get("jumlah") or 0) for item in items)
        total_rows = len(items)
        total_jabatan = len({clean(item.get("nama_jabatan")) for item in items})
        total_umum = sum(int(item.get("jumlah") or 0) for item in items if clean(item.get("jenis_formasi")).upper() == "UMUM")
        total_disabilitas = sum(int(item.get("jumlah") or 0) for item in items if clean(item.get("jenis_formasi")).upper() == "PENYANDANG DISABILITAS")
        total_papua = sum(int(item.get("jumlah") or 0) for item in items if clean(item.get("jenis_formasi")).upper() == "PUTRA/PUTRI PAPUA")
        total_lulusan = sum(int(item.get("jumlah") or 0) for item in items if clean(item.get("jenis_formasi")).upper() == "LULUSAN TERBAIK")
        mins = [int(item["penghasilan_min"]) for item in items if item.get("penghasilan_min") is not None]
        maxs = [int(item["penghasilan_max"]) for item in items if item.get("penghasilan_max") is not None]
        pelamar = sum((row.get("pelamar") or 0) for row in stats)
        submit = sum((row.get("submit") or 0) for row in stats)
        values = [
            ws_summary.cell(summary_total, 1).value, "TOTAL", total_quota, total_rows, total_jabatan,
            total_umum, total_disabilitas, total_papua, total_lulusan,
            min(mins) if mins else None, max(maxs) if maxs else None,
            round(sum(mins) / len(mins)) if mins else None,
            round(sum(maxs) / len(maxs)) if maxs else None,
            "Tidak dirinci", f"API SSCASN {date_text}", pelamar, submit,
            (pelamar / total_quota) if total_quota else None,
            (submit / total_quota) if total_quota else None,
            stats[0]["tanggal"] if stats else "",
        ]
        for column, value in enumerate(values, start=1):
            ws_summary.cell(summary_total, column, value)


def update_notes(ws_ring, ws_sources, ws_metode, ws_formasi_instansi, ws_ringkasan_instansi, ws_pending, rows: int, quota: int, instansi: int, salary_min, salary_max, missing: int, date_text: str, event_id: str) -> None:
    upper_date = date_text.upper()
    ws_ring["A2"] = (
        "Hasil verifikasi sumber resmi - disusun 27 November 2026, 12.30 WIB; "
        f"diperbarui {date_text} dengan data API SSCASN ({fmt_int(rows)} baris, {instansi} instansi). "
        "File ini bukan pengganti pengumuman resmi instansi."
    )
    ws_ring["A23"] = (
        f"Data formasi per {date_text}; data pelamar/submit per 1 Desember 2026. "
        "Statistik pelamar per formasi belum dirilis BKN."
    )
    ws_ring["A38"] = f"DATA API SSCASN - {upper_date}"
    ws_ring["B39"] = f"{fmt_int(rows)} baris"
    ws_ring["B40"] = f"{fmt_int(quota)} formasi"
    ws_ring["B41"] = f"{instansi} instansi"
    ws_ring["B42"] = f"{fmt_money(salary_min)} - {fmt_money(salary_max)}"
    ws_ring["B43"] = f"{missing} baris (Kementerian HAM, Kepolisian Negara)" if missing else "0 baris"
    ws_ring["B44"] = "154.052 formasi (pembanding)"
    ws_ring["B45"] = f"API {fmt_int(quota)} vs nasional 154.052; selisih karena cakupan/instansi yang belum masuk API. Jangan menjumlahkan keduanya."
    ws_ring["B46"] = "Tidak dirinci di API. Estimasi penghasilan per formasi tersedia; jangan menambahkan TUKIN lagi tanpa tabel resmi."
    ws_ring["B47"] = f"Sheet 'Formasi CPNS 2026' ({fmt_int(rows)} baris) dan 'Ringkasan Instansi 2026' ({instansi} instansi)."
    ws_ring["B48"] = f"https://api-rekrutmen.bkn.go.id/portal/api/spf/{event_id}"

    ws_sources["D19"] = f"{fmt_int(rows)} baris; estimasi penghasilan per formasi; ditarik {date_text}."
    ws_sources["A2"] = (
        f"Semua tautan diakses {date_text}; data API ditarik {date_text}; "
        "statistik pelamar/submit BKN per 1 Desember 2026; rekap 2024 per 17 September 2024."
    )

    for row in range(6, ws_metode.max_row + 1):
        if clean(ws_metode.cell(row, 1).value) == "Formasi CPNS 2026":
            ws_metode.cell(row, 3, f"API SSCASN {date_text} + BKN per instansi")
            break

    ws_formasi_instansi["A2"] = (
        "Data per 27 November 2026, 12.30 WIB; "
        f"diperbarui {date_text} dengan data API SSCASN. "
        "Tabel ini mempertahankan rincian historis; data terbaru ada di sheet "
        "'Formasi CPNS 2026' dan 'Ringkasan Instansi 2026'."
    )
    ws_formasi_instansi["A20"] = (
        f"Data API {date_text}: {fmt_int(rows)} baris, {instansi} instansi, {fmt_int(quota)} kebutuhan "
        "(pembanding nasional 154.052). Lihat sheet 'Formasi CPNS 2026' dan 'Ringkasan Instansi 2026'."
    )
    ws_ringkasan_instansi["A2"] = (
        f"Data API SSCASN ditarik {date_text}; {instansi} instansi; {fmt_int(rows)} baris; "
        f"{fmt_int(quota)} kebutuhan. Estimasi penghasilan dari API; komposisi gaji pokok/TUKIN tidak dirinci. "
        "Total nasional PANRB 154.052 (pembanding; cakupan API berbeda)."
    )
    ws_pending["A2"] = (
        "Status per 27 November 2026 (historis); "
        f"pembaruan API {date_text} tersedia di sheet 'Formasi CPNS 2026' dan 'Ringkasan Instansi 2026'. "
        "'Belum ditemukan' berarti belum ada pengumuman resmi yang dapat diverifikasi pada 27 November 2026."
    )


def write_meta(path: Path, *, formation_at: datetime, rows: int, quota: int, instansi: int,
               event_id: str, event_name: str, data_sha: str, stats: list[dict]) -> None:
    applicant_source = next((row["tanggal"] for row in stats if row.get("tanggal")), "")
    applicant_dt = parse_indonesian_date(applicant_source)
    applicant_as_of = applicant_dt.date().isoformat() if applicant_dt else "2026-12-01"
    applicant_label = date_label(applicant_dt) if applicant_dt else "1 Desember 2026"
    payload = {
        "formation_as_of": formation_at.date().isoformat(),
        "formation_date_label": date_label(formation_at),
        "applicant_as_of": applicant_as_of,
        "applicant_date_label": applicant_label,
        "checked_at": formation_at.isoformat(),
        "rows": rows,
        "quota": quota,
        "instansi": instansi,
        "event_id": event_id,
        "event_name": event_name,
        "data_sha256": data_sha,
        "source": f"{API_BASE}/portal/api/spf/{event_id}",
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--workbook", default="source/CPNS_2026_Formasi_Terverifikasi.xlsx")
    parser.add_argument("--output", required=True)
    parser.add_argument("--meta-output", required=True)
    parser.add_argument("--event-id")
    args = parser.parse_args()

    workbook_path = Path(args.workbook).resolve()
    output_path = Path(args.output).resolve()
    meta_path = Path(args.meta_output).resolve()
    if not workbook_path.exists():
        raise SystemExit(f"Workbook not found: {workbook_path}")

    now = datetime.now(WIB)
    event_id, event_name = discover_event(args.event_id)
    log(f"Event: {event_name} ({event_id})")
    payload = fetch_json(f"{API_BASE}/portal/api/spf/{event_id}")
    if payload.get("error") is not False or not isinstance(payload.get("data"), list):
        raise SystemExit(f"Formation API error: {payload.get('message')}")
    items = [item for item in payload["data"] if isinstance(item, dict)]
    if not items:
        raise SystemExit("Formation API returned no rows")

    required = ("id", "instansi", "nama_jabatan", "jenis_formasi", "jumlah")
    for item in items:
        missing = [key for key in required if item.get(key) in (None, "")]
        if missing:
            raise SystemExit(f"Formation row is missing {missing}: {item.get('id')}")
    ids = [clean(item["id"]) for item in items]
    if len(ids) != len(set(ids)):
        raise SystemExit("Formation API returned duplicate IDs")

    rows = len(items)
    quota = sum(int(item.get("jumlah") or 0) for item in items)
    instansi_set = {clean(item["instansi"]) for item in items}
    if not 15000 <= rows <= 30000:
        raise SystemExit(f"Unexpected formation row count: {rows}")
    if quota <= 0:
        raise SystemExit("Formation API returned zero quota")

    wb = openpyxl.load_workbook(workbook_path)
    ws_stats = wb["Statistik Instansi 2026"]
    ws_summary = wb["Ringkasan Instansi 2026"]
    ws_form = wb["Formasi CPNS 2026"]
    stats, stats_by_instansi = get_stats(ws_stats)
    if not stats:
        raise SystemExit("No applicant statistics found in workbook")
    if set(stats_by_instansi) != instansi_set:
        missing = sorted(set(stats_by_instansi) - instansi_set)
        extra = sorted(instansi_set - set(stats_by_instansi))
        raise SystemExit(f"Instansi set changed; missing={missing} extra={extra}")

    api_stats = aggregate(items)
    date_text = date_label(now)
    update_stats(ws_stats, stats, stats_by_instansi, api_stats)
    update_summary(ws_summary, stats_by_instansi, api_stats, date_text)
    update_totals(ws_stats, ws_summary, stats, api_stats, items, date_text)
    ws_form["A1"] = f"FORMASI CPNS 2026 - DATA API SSCASN ({date_text})"
    ws_form["A2"] = (
        f"Data API SSCASN ditarik {date_text}: {fmt_int(rows)} baris; {fmt_int(quota)} kebutuhan; {len(instansi_set)} instansi. "
        "Kolom pelamar/submit/quota instansi berasal dari BKN per 1 Desember 2026; kolom pelamar/submit/MS per formasi masih kosong karena BKN belum merilis angka per formasi. "
        "Total nasional PANRB 154.052 (pembanding). Kolom pelamar/submit/quota instansi diulang pada setiap baris formasi sebagai referensi; jangan menjumlahkan kolom instansi tersebut."
    )
    update_formations(ws_form, items, stats_by_instansi, date_text)
    missing_salary = sum(1 for item in items if item.get("penghasilan_min") is None or item.get("penghasilan_max") is None)
    salary_min = min((int(item["penghasilan_min"]) for item in items if item.get("penghasilan_min") is not None), default=None)
    salary_max = max((int(item["penghasilan_max"]) for item in items if item.get("penghasilan_max") is not None), default=None)
    update_notes(
        wb["Ringkasan"], wb["Sumber"], wb["Metodologi & Sumber"],
        wb["Formasi Instansi"], wb["Ringkasan Instansi 2026"], wb["Data Belum Tersedia"],
        rows, quota, len(instansi_set), salary_min, salary_max, missing_salary, date_text, event_id,
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()

    data_sha = hashlib.sha256(
        json.dumps(items, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    ).hexdigest()
    write_meta(
        meta_path,
        formation_at=now,
        rows=rows,
        quota=quota,
        instansi=len(instansi_set),
        event_id=event_id,
        event_name=event_name,
        data_sha=data_sha,
        stats=stats,
    )

    log(f"Rows: {rows:,}; quota: {quota:,}; instansi: {len(instansi_set)}")
    log(f"Workbook: {output_path}")
    log(f"Meta: {meta_path}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (RuntimeError, urllib.error.URLError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        raise SystemExit(1)
