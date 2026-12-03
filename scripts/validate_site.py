#!/usr/bin/env python3
"""Fail closed if the generated site is incomplete or internally inconsistent."""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
from pathlib import Path


def fail(message: str) -> None:
    print(f"FAIL: {message}", file=sys.stderr)
    raise SystemExit(1)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--site", default="dist")
    parser.add_argument("--meta", default=".work/meta.json")
    args = parser.parse_args()

    site = Path(args.site).resolve()
    meta_path = Path(args.meta).resolve()
    if not site.exists():
        fail(f"site directory does not exist: {site}")

    required = [
        "index.html", "formasi.html", "instansi.html", "analisis.html", "historis.html",
        "gaji.html", "data.html", "404.html",
        "data/formations.json", "data/site.json", "data/analytics.json",
        "downloads/all-data.zip", "downloads/register-cpns-2026.xlsx",
        "assets/styles.css", "assets/formasi.js", "assets/favicon.svg",
    ]
    for relative in required:
        if not (site / relative).exists():
            fail(f"missing generated file: {relative}")

    payload = json.loads((site / "data" / "formations.json").read_text(encoding="utf-8"))
    rows = payload.get("rows")
    if not isinstance(rows, list) or len(rows) < 15000:
        fail(f"formation row count is implausible: {len(rows) if isinstance(rows, list) else rows}")
    if len(rows) != len({row[15] for row in rows}):
        fail("formation IDs are not unique")
    if not all(row[1] and row[4] and row[7] is not None for row in rows):
        fail("formation rows contain missing required values")

    site_data = json.loads((site / "data" / "site.json").read_text(encoding="utf-8"))
    overview = site_data.get("overview", {})
    if overview.get("formation_rows") != len(rows):
        fail("overview formation count does not match formations.json")
    if not overview.get("instansi"):
        fail("overview has no instansi count")
    if len(site_data.get("stats_2026", [])) < 20:
        fail("applicant statistics are incomplete")

    if meta_path.exists():
        meta = json.loads(meta_path.read_text(encoding="utf-8"))
        if meta.get("rows") != len(rows):
            fail("meta row count does not match formations.json")
        if meta.get("quota") != overview.get("api_quota"):
            fail("meta quota does not match overview")

    index = (site / "index.html").read_text(encoding="utf-8")
    if "Formasi per" not in index or "Pelamar per" not in index:
        fail("index footer does not expose per-layer dates")
    if "register-cpns-2026.xlsx" not in (site / "data.html").read_text(encoding="utf-8"):
        fail("data page does not link the workbook")
    analytics = json.loads((site / "data" / "analytics.json").read_text(encoding="utf-8"))
    if not analytics.get("formation_types") or not analytics.get("scatter"):
        fail("analytics payload is incomplete")
    analysis_html = (site / "analisis.html").read_text(encoding="utf-8")
    if 'class="chart' not in analysis_html or "data/analytics.json" not in analysis_html:
        fail("analisis page is incomplete")
    explorer_html = (site / "formasi.html").read_text(encoding="utf-8")
    for marker in ("data-formation-export", "data-formation-copy", "quota_min", "gaji_min"):
        if marker not in explorer_html:
            fail(f"formation explorer is missing {marker}")
    instansi_html = (site / "instansi.html").read_text(encoding="utf-8")
    for marker in ('data-sort-table="instansi"', "meter--log", "% submit", "table-legend"):
        if marker not in instansi_html:
            fail(f"instansi page is missing {marker}")
    if "undefined" in index:
        fail("index contains an undefined placeholder")

    with zipfile.ZipFile(site / "downloads" / "all-data.zip") as archive:
        names = set(archive.namelist())
        if "formasi-cpns-2026.json" not in names:
            fail("all-data.zip is missing formasi-cpns-2026.json")

    print(f"OK: {len(rows):,} formation rows; {overview.get('instansi')} instansi; {overview.get('api_quota'):,} quota")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
