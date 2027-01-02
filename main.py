import gzip
import hashlib
import hmac
import json
import math
import os
import re
import secrets
import sqlite3
import sys
import time
from collections import OrderedDict, defaultdict
from datetime import datetime
from io import BytesIO
from pathlib import Path
from threading import Lock
from typing import Any

# Fix Windows console encoding for emoji characters
if sys.platform == 'win32':
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')

from flask import Flask, Response, jsonify, make_response, render_template, request, send_file, send_from_directory
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from werkzeug.utils import secure_filename

from database import (
    DB_PATH,
    fetch_all_sales,
    fetch_all_targets,
    fetch_all_visitors,
    save_visitor_db,
    save_visitors_bulk,
    sync_database,
    execute_analytics_sql,
)


BASE_DIR = Path(__file__).resolve().parent
# Sales source root using the NEW POS export format.
# The parser automatically discovers every year folder named:
#   data/sales detail 2025
#   data/sales detail 2026
#   data/sales detail 2027
# etc.
# Add new monthly Excel files into the appropriate year folder and they
# will be picked up automatically. No code change is required per month.
SALES_ROOT_DIR = BASE_DIR / "data"
SALES_DETAIL_DIR_PATTERN = re.compile(r"^sales\s+detail\s+(\d{4})$", re.I)
REPORT_DIR = BASE_DIR / "reports"
MAPPING_FILE = BASE_DIR / "config" / "MASTER_OUTLET_MAPPING_V2.xlsx"
BUDGET_FILE = BASE_DIR / "data" / "target 2026" / "BUDGET_MERCH_ONLY_PYTHON_READY.xlsx"
LOOKUP_FILE = BASE_DIR / "config" / "DATA_LOOKUP.xlsx"
# New POS export format:
#   A = No. Invoice (invoice header) / Kode Barang (item)
#   B = Nama Barang
#   C = Tgl & Jam Invoice (date on invoice header)
#   E = time on invoice header
#   G = Jml
#   I = Penjualan / BKP (DPP) at item level
#   N = Disc. Inv. at "Total Struk" level only
#   O = PPN
#   R = Total at "Total Struk" level
#
# IMPORTANT:
# - Column I is preserved as the original item-level Net Sales source.
# - "Total Struk" is NEVER treated as an item.
# - Transaction Net Sales is calculated from column R / 1.11.
# - The transaction-level Net Sales is allocated proportionally back to
#   item rows so product/outlet totals remain accurate after invoice discount.
SALES_VALUE_COLUMN_INDEX = 8       # I
SALES_VALUE_COLUMN_HEADER = "Penjualan"
TRANSACTION_TOTAL_COLUMN_INDEX = 17  # R
TRANSACTION_TOTAL_TAX_FACTOR = 1.11
INVOICE_DISCOUNT_COLUMN_INDEX = 13   # N, informational only
app = Flask(__name__)
app.config["TEMPLATES_AUTO_RELOAD"] = True
app.jinja_env.auto_reload = True
from inventory_engine import inventory_bp
app.register_blueprint(inventory_bp)

@app.template_filter("compact_rp")
def format_compact_rp(val: float | None) -> str:
    if val is None or val == 0:
        return "Rp 0"
    abs_val = abs(val)
    if abs_val >= 1_000_000_000:
        return f"Rp {val / 1_000_000_000:.2f}".replace(".", ",") + " M"
    elif abs_val >= 1_000_000:
        return f"Rp {val / 1_000_000:.1f}".replace(".", ",") + " Jt"
    elif abs_val >= 1_000:
        return f"Rp {val / 1_000:.0f}".replace(".", ",") + " Rb"
    return f"Rp {round(val):,}".replace(",", ".")
_sales_cache: list[dict[str, Any]] | None = None
_sales_cache_signature: tuple[tuple[str, int, int], ...] = ()
_sales_cache_mapping_signature: tuple[int, int] | None = None
_sales_cache_lock = Lock()
_compact_sales_cache: tuple[dict[str, list[str]], list[list[Any]]] | None = None
_index_response_cache: dict[tuple[Any, ...], tuple[str, bytes]] = {}
_index_cache_lock = Lock()
_cache_version: int = 0
_budget_cache: list[dict[str, Any]] | None = None
_budget_cache_signature: tuple[tuple[int, int], tuple[int, int]] | None = None
_budget_cache_lock = Lock()
_lookup_cache: dict[str, Any] | None = None
_lookup_cache_mtime: float | None = None
_lookup_cache_lock = Lock()
MONTH_NAMES = {
    "01": "Januari",
    "02": "Februari",
    "03": "Maret",
    "04": "April",
    "05": "Mei",
    "06": "Juni",
    "07": "Juli",
    "08": "Agustus",
    "09": "September",
    "10": "Oktober",
    "11": "November",
    "12": "Desember",
}
WEEKDAY_NAMES = {
    0: "Senin",
    1: "Selasa",
    2: "Rabu",
    3: "Kamis",
    4: "Jumat",
    5: "Sabtu",
    6: "Minggu",
}

INDONESIA_HOLIDAYS = {
    # 2025
    "2025-01-01": "Tahun Baru 2025 Masehi",
    "2025-01-27": "Isra Mi'raj Nabi Muhammad SAW",
    "2025-01-28": "Cuti Bersama Tahun Baru Imlek 2576",
    "2025-01-29": "Tahun Baru Imlek 2576 Kongzili",
    "2025-03-28": "Cuti Bersama Hari Suci Nyepi",
    "2025-03-29": "Hari Suci Nyepi (Tahun Baru Saka 1947)",
    "2025-03-31": "Hari Raya Idul Fitri 1446 H (Hari ke-1)",
    "2025-04-01": "Hari Raya Idul Fitri 1446 H (Hari ke-2)",
    "2025-04-02": "Cuti Bersama Idul Fitri 1446 H",
    "2025-04-03": "Cuti Bersama Idul Fitri 1446 H",
    "2025-04-04": "Cuti Bersama Idul Fitri 1446 H",
    "2025-04-07": "Cuti Bersama Idul Fitri 1446 H",
    "2025-04-18": "Wafat Yesus Kristus (Jumat Agung)",
    "2025-04-20": "Kebangkitan Yesus Kristus (Paskah)",
    "2025-05-01": "Hari Buruh Internasional",
    "2025-05-12": "Hari Raya Waisak 2569 BE",
    "2025-05-13": "Cuti Bersama Hari Raya Waisak",
    "2025-05-29": "Kenaikan Yesus Kristus",
    "2025-05-30": "Cuti Bersama Kenaikan Yesus Kristus",
    "2025-06-01": "Hari Lahir Pancasila",
    "2025-06-06": "Hari Raya Idul Adha 1446 H",
    "2025-06-07": "Libur Akhir Pekan Idul Adha 1446 H",
    "2025-06-09": "Cuti Bersama Idul Adha 1446 H",
    "2025-06-27": "Tahun Baru Islam 1447 H",
    "2025-08-17": "Proklamasi Kemerdekaan RI Ke-80",
    "2025-08-18": "Cuti Bersama Kemerdekaan RI",
    "2025-09-05": "Maulid Nabi Muhammad SAW",
    "2025-12-25": "Kelahiran Yesus Kristus (Natal)",
    "2025-12-26": "Cuti Bersama Hari Raya Natal",
    "2025-12-31": "Malam Tahun Baru (Peak Season Akhir Tahun)",
    # 2026
    "2026-01-01": "Tahun Baru 2026 Masehi",
    "2026-01-16": "Isra Mi'raj Nabi Muhammad SAW",
    "2026-02-16": "Cuti Bersama Tahun Baru Imlek 2577",
    "2026-02-17": "Tahun Baru Imlek 2577 Kongzili",
    "2026-03-18": "Cuti Bersama Hari Suci Nyepi",
    "2026-03-19": "Hari Suci Nyepi / Libur Lebaran 1447 H",
    "2026-03-20": "Hari Raya Idul Fitri 1447 H (Hari ke-1)",
    "2026-03-21": "Hari Raya Idul Fitri 1447 H (Hari ke-2) & Nyepi",
    "2026-03-23": "Cuti Bersama Idul Fitri 1447 H",
    "2026-03-24": "Cuti Bersama Idul Fitri 1447 H",
    "2026-04-03": "Wafat Yesus Kristus (Jumat Agung)",
    "2026-04-05": "Kebangkitan Yesus Kristus (Paskah)",
    "2026-05-01": "Hari Buruh Internasional",
    "2026-05-14": "Kenaikan Yesus Kristus",
    "2026-05-15": "Cuti Bersama Kenaikan Yesus Kristus",
    "2026-05-27": "Hari Raya Idul Adha 1447 H",
    "2026-05-28": "Cuti Bersama Idul Adha 1447 H",
    "2026-05-31": "Hari Raya Waisak 2570 BE",
    "2026-06-01": "Hari Lahir Pancasila",
    "2026-06-16": "Tahun Baru Islam 1448 H",
    "2026-08-17": "Hari Kemerdekaan RI Ke-81",
    "2026-08-25": "Maulid Nabi Muhammad SAW",
    "2026-12-24": "Cuti Bersama Hari Raya Natal",
    "2026-12-25": "Hari Raya Natal",
    "2026-12-31": "Malam Tahun Baru (Peak Season Akhir Tahun)",
    # 2027 (SKB 3 Menteri No. 1205, 3, & 2 Tahun 2026)
    "2027-01-01": "Tahun Baru 2027 Masehi",
    "2027-01-05": "Isra Mikraj Nabi Muhammad SAW 1448 H",
    "2027-02-05": "Cuti Bersama Tahun Baru Imlek 2578 Kongzili",
    "2027-02-06": "Tahun Baru Imlek 2578 Kongzili",
    "2027-03-08": "Hari Suci Nyepi (Tahun Baru Saka 1949)",
    "2027-03-09": "Cuti Bersama Idulfitri 1448 H",
    "2027-03-10": "Hari Raya Idulfitri 1448 H (Hari ke-1)",
    "2027-03-11": "Hari Raya Idulfitri 1448 H (Hari ke-2)",
    "2027-03-12": "Cuti Bersama Idulfitri 1448 H",
    "2027-03-15": "Cuti Bersama Idulfitri 1448 H",
    "2027-03-25": "Cuti Bersama Wafat Yesus Kristus",
    "2027-03-26": "Wafat Yesus Kristus",
    "2027-03-28": "Kebangkitan Yesus Kristus (Paskah)",
    "2027-05-01": "Hari Buruh Internasional",
    "2027-05-06": "Kenaikan Yesus Kristus",
    "2027-05-17": "Hari Raya Iduladha 1448 H",
    "2027-05-18": "Cuti Bersama Iduladha 1448 H",
    "2027-05-19": "Cuti Bersama Hari Raya Waisak 2571 BE",
    "2027-05-20": "Hari Raya Waisak 2571 BE",
    "2027-06-01": "Hari Lahir Pancasila",
    "2027-06-06": "1 Muharam Tahun Baru Islam 1449 H",
    "2027-08-15": "Maulid Nabi Muhammad SAW 1449 H",
    "2027-08-17": "Proklamasi Kemerdekaan RI Ke-82",
    "2027-12-24": "Cuti Bersama Kelahiran Yesus Kristus (Natal)",
    "2027-12-25": "Kelahiran Yesus Kristus (Natal)",
    "2027-12-26": "Isra Mikraj Nabi Muhammad SAW 1449 H",
    "2027-12-31": "Malam Tahun Baru (Peak Season Akhir Tahun)",
}

OUTLET_TO_VISITOR_UNIT = {
    "SWIN Sea World Induk": "SeaWorld",
    "ODIN Samudra Induk": "Samudra",
    "AWIN Atlantis Induk": "Atlantis",
    "AWKL AWA Taman Kelapa 2": "Atlantis",
    "JBIN JBL Induk": "Beachpark",
    "DFAR Dufan Arung Jeram": "Dufan",
    "DFGA Dufan Galactica": "Dufan",
    "DFIC Dufan Ice Age": "Dufan",
    "DFIL Dufan Induk Lama": "Dufan",
    "DFIN Dufan Induk": "Dufan",
    "DFKE Dufan Kereta Misteri": "Dufan",
    "DFOR Dufan Oriental": "Dufan",
    "DFSI Dufan Simulator": "Dufan",
    "DFTO Dufan Tornado": "Dufan",
    "DFWW Dufan WWN": "Dufan",
    "OL01 Online Shop": "Beachpark",
    "TJOM Merchandise Ombak Laut": "Beachpark",
    "TJSO Symphony Of The Sea": "Beachpark",
}

VISITOR_UNIT_TO_AREA = {
    "DUFAN": "DUFAN",
    "SEAWORLD": "AWAPARK",
    "SAMUDRA": "AWAPARK",
    "ATLANTIS": "AWAPARK",
    "BEACHPARK": "BEACHPARK",
}


def _number(value: Any) -> float:
    if value is None or value == "":
        return 0.0
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value) if math.isfinite(float(value)) else 0.0
    cleaned = re.sub(r"[^\d,.-]", "", str(value).strip())
    if not cleaned:
        return 0.0
    if "," in cleaned and "." in cleaned:
        cleaned = cleaned.replace(".", "").replace(",", ".")
    elif "," in cleaned:
        cleaned = cleaned.replace(",", ".")
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def _date(value: Any) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if value is None:
        return None
    for fmt in ("%d %b %Y", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(str(value).strip(), fmt)
        except ValueError:
            continue
    return None


def read_outlet_mapping() -> dict[str, str]:
    sheet = load_workbook(MAPPING_FILE, read_only=True, data_only=True)["OUTLET_MAPPING"]
    mapping: dict[str, str] = {}
    try:
        for outlet, area in sheet.iter_rows(min_row=2, values_only=True):
            if outlet and area:
                mapping[str(outlet).strip()] = str(area).strip()
    finally:
        sheet.parent.close()
    return mapping


def load_data_lookup() -> dict[str, Any]:
    """Membaca Master Data Lookup (Supplier, Kategori, Jenis, HPP) dengan file-mtime auto-reload."""
    global _lookup_cache, _lookup_cache_mtime
    if not LOOKUP_FILE.exists():
        return {"by_name": {}, "by_code": {}, "compact_lookup": {}}

    mtime = LOOKUP_FILE.stat().st_mtime
    with _lookup_cache_lock:
        if _lookup_cache is not None and _lookup_cache_mtime == mtime:
            return _lookup_cache

        wb = load_workbook(LOOKUP_FILE, data_only=True, read_only=True)
        sheet_name = "DATA JUAL 23-24-25-26"
        ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

        by_name: dict[str, dict[str, Any]] = {}
        by_code: dict[str, dict[str, Any]] = {}
        compact_lookup: dict[str, list[Any]] = {}

        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or not any(row):
                continue
            raw_code = row[0]
            raw_name = row[1]
            if not raw_name and not raw_code:
                continue

            clean_code = str(raw_code).strip() if raw_code is not None else ""
            clean_name = str(raw_name).strip() if raw_name is not None else ""
            supplier = str(row[2]).strip() if len(row) > 2 and row[2] is not None else "LAINNYA"
            kategori = str(row[3]).strip() if len(row) > 3 and row[3] is not None else "LAINNYA"
            jenis = str(row[4]).strip().upper() if len(row) > 4 and row[4] is not None else "DAGANGAN"
            if "KONSIN" in jenis:
                jenis = "KONSINYASI"
            elif "DAGANG" in jenis:
                jenis = "DAGANGAN"
            else:
                jenis = "DAGANGAN"

            hpp_val = 0.0
            if len(row) > 5 and row[5] is not None:
                try:
                    hpp_val = float(row[5])
                    if math.isnan(hpp_val):
                        hpp_val = 0.0
                except (ValueError, TypeError):
                    hpp_val = 0.0

            hj_val = 0.0
            if len(row) > 6 and row[6] is not None:
                try:
                    hj_val = float(row[6])
                    if math.isnan(hj_val):
                        hj_val = 0.0
                except (ValueError, TypeError):
                    hj_val = 0.0

            maskot = str(row[7]).strip() if len(row) > 7 and row[7] is not None else ""

            item_info = {
                "kode": clean_code,
                "nama": clean_name,
                "supplier": supplier,
                "kategori": kategori,
                "jenis": jenis,
                "hpp": hpp_val,
                "harga_jual": hj_val,
                "maskot": maskot,
            }

            if clean_code:
                by_code[clean_code] = item_info
            if clean_name:
                by_name[clean_name.casefold()] = item_info
                compact_lookup[clean_name] = [clean_code, supplier, kategori, jenis, hpp_val, hj_val]

        wb.close()
        _lookup_cache = {
            "by_name": by_name,
            "by_code": by_code,
            "compact_lookup": compact_lookup,
        }
        _lookup_cache_mtime = mtime
        return _lookup_cache


def read_budget_daily() -> list[dict[str, Any]]:
    """Membaca daily targets langsung dari database SQLite (sudah sinkron dengan Excel)."""
    return fetch_all_targets()


def read_target_daily(
    month: str | None = None,
    date: str | None = None,
    outlet: str | None = None,
    area: str | None = None,
    available_dates: set[str] | None = None,
    start_date: str | None = None,
    end_date: str | None = None,
    target_year: int | None = None,
) -> dict[str, float]:
    daily: dict[str, float] = defaultdict(float)
    start_dm = start_date[5:] if start_date else ""
    end_dm = end_date[5:] if end_date else ""
    outlets_set = {o.strip() for o in outlet.split(",") if o.strip()} if outlet else set()
    yr_prefix = f"{target_year}-" if target_year else None
    for target_row in read_budget_daily():
        target_date = target_row["date"]
        if yr_prefix and not target_date.startswith(yr_prefix):
            continue
        target_dm = target_date[5:]
        if start_date or end_date:
            if start_dm and target_dm < start_dm:
                continue
            if end_dm and target_dm > end_dm:
                continue
        elif month and target_row["month"] != month:
            continue
        if date and target_date != date:
            continue
        if available_dates is not None and target_date not in available_dates:
            continue
        if outlets_set and target_row["outlet"] not in outlets_set:
            continue
        if area and target_row["area"] != area:
            continue
        daily[target_date] += target_row["target"]
    return dict(daily)


def read_all_targets() -> list[dict[str, Any]]:
    return fetch_all_targets()


def read_all_visitors() -> list[dict[str, Any]]:
    """Baca data master pengunjung harian langsung dari database SQLite."""
    return fetch_all_visitors()


def save_visitor_actual(
    entry_date: str,
    unit: str,
    count: int,
    individu: int = 0,
    rombongan_langsung: int = 0,
    rombongan_agen: int = 0,
    individu_bayar: int = 0,
    tidak_bayar: int = 0,
) -> bool:
    """Simpan/Update nilai pengunjung harian pada sheet Excel dan database SQLite."""
    if not BUDGET_FILE.exists():
        return False
    dt_val = _date(entry_date)
    if not dt_val:
        raise ValueError(f"Format tanggal tidak valid: {entry_date}")

    if individu == 0 and (individu_bayar > 0 or tidak_bayar > 0):
        individu = individu_bayar + tidak_bayar
    romb_total = rombongan_langsung + rombongan_agen
    if count == 0 and (individu > 0 or romb_total > 0):
        count = individu + romb_total

    # 1. Update ke file Excel
    wb = load_workbook(BUDGET_FILE, data_only=False)
    try:
        if "VISITOR_ACTUAL" not in wb.sheetnames:
            ws = wb.create_sheet("VISITOR_ACTUAL")
            ws.append(["Date", "Visitor Unit", "Visitor Actual"])
        else:
            ws = wb["VISITOR_ACTUAL"]

        target_date_str = dt_val.strftime("%Y-%m-%d")
        updated = False

        for r in range(2, ws.max_row + 1):
            cell_d = ws.cell(r, 1).value
            cell_u = ws.cell(r, 2).value
            if cell_d is not None and cell_u is not None:
                parsed_cell_d = _date(cell_d)
                if parsed_cell_d and parsed_cell_d.strftime("%Y-%m-%d") == target_date_str:
                    if str(cell_u).strip().casefold() == unit.strip().casefold():
                        ws.cell(r, 3, int(count))
                        updated = True
                        break

        if not updated:
            ws.append([dt_val, unit.strip(), int(count)])

        wb.save(BUDGET_FILE)
    finally:
        wb.close()

    # 2. Update ke Database SQLite
    area_name = VISITOR_UNIT_TO_AREA.get(unit.upper(), "")
    save_visitor_db(
        entry_date=target_date_str,
        unit=unit.strip(),
        count=int(count),
        area=area_name,
        individu=int(individu),
        rombongan_langsung=int(rombongan_langsung),
        rombongan_agen=int(rombongan_agen),
        individu_bayar=int(individu_bayar),
        tidak_bayar=int(tidak_bayar),
    )

    _invalidate_sales_cache()
    return True


def save_visitors_actual_bulk(records: list[dict[str, Any]]) -> int:
    """Simpan/Update banyak record pengunjung ke Excel BUDGET_FILE dan database SQLite."""
    if not records:
        return 0

    # 1. Update ke file Excel BUDGET_FILE jika ada
    if BUDGET_FILE.exists():
        wb = load_workbook(BUDGET_FILE, data_only=False)
        try:
            if "VISITOR_ACTUAL" not in wb.sheetnames:
                ws = wb.create_sheet("VISITOR_ACTUAL")
                ws.append(["Date", "Visitor Unit", "Visitor Actual"])
            else:
                ws = wb["VISITOR_ACTUAL"]

            existing_rows: dict[tuple[str, str], int] = {}
            for r in range(2, ws.max_row + 1):
                cell_d = ws.cell(r, 1).value
                cell_u = ws.cell(r, 2).value
                if cell_d is not None and cell_u is not None:
                    p_date = _date(cell_d)
                    if p_date:
                        d_str = p_date.strftime("%Y-%m-%d")
                        existing_rows[(d_str, str(cell_u).strip().casefold())] = r

            for rec in records:
                d_str = str(rec["date"]).strip()
                p_date = _date(d_str)
                if not p_date:
                    continue
                d_formatted = p_date.strftime("%Y-%m-%d")
                u_str = str(rec["unit"]).strip()
                v_count = int(rec.get("visitors", 0) or 0)
                key = (d_formatted, u_str.casefold())

                if key in existing_rows:
                    ws.cell(existing_rows[key], 3, v_count)
                else:
                    ws.append([p_date, u_str, v_count])
                    existing_rows[key] = ws.max_row

            wb.save(BUDGET_FILE)
        finally:
            wb.close()

    # 2. Update ke Database SQLite
    saved_count = save_visitors_bulk(records)
    _invalidate_sales_cache()
    return saved_count


def parse_curated_visitor_excel(file_source: Any) -> list[dict[str, Any]]:
    """
    Membaca dan mem-parsing file Excel pengunjung kurasi (harian / bulanan).
    Mendukung format template Ancol dan variasi tabel flat.
    """
    wb = load_workbook(file_source, data_only=True)
    try:
        ws = None
        for cand in ["DATA PENGUNJUNG", "VISITOR", "VISITOR_ACTUAL", "PENGUNJUNG"]:
            for original_name in wb.sheetnames:
                if original_name.strip().upper() == cand:
                    ws = wb[original_name]
                    break
            if ws:
                break
        if not ws:
            ws = wb.active

        header_row_idx = None
        col_map: dict[str, int] = {}

        for r in range(1, min(10, ws.max_row + 1)):
            row_vals = [str(ws.cell(r, c).value or "").strip().lower() for c in range(1, ws.max_column + 1)]
            date_col = None
            unit_col = None
            for c_idx, val in enumerate(row_vals, start=1):
                if any(k in val for k in ["tanggal", "tgl", "date"]):
                    date_col = c_idx
                elif any(k in val for k in ["unit", "wahana", "rekreasi"]):
                    unit_col = c_idx

            if date_col and unit_col:
                header_row_idx = r
                for c_idx, val in enumerate(row_vals, start=1):
                    if any(k in val for k in ["tanggal", "tgl", "date"]) and "date" not in col_map:
                        col_map["date"] = c_idx
                    elif any(k in val for k in ["unit", "wahana", "rekreasi"]) and "unit" not in col_map:
                        col_map["unit"] = c_idx
                    elif (any(k in val for k in ["individu bayar", "indiv bayar"]) or re.search(r"\b(ib)\b", val) or (("bayar" in val) and ("tidak" not in val) and ("tdk" not in val) and ("agen" not in val))) and "indiv_bayar" not in col_map:
                        col_map["indiv_bayar"] = c_idx
                    elif (any(k in val for k in ["tidak bayar", "tdk bayar", "free", "non bayar", "gratis"]) or re.search(r"\b(tb)\b", val)) and "tidak_bayar" not in col_map:
                        col_map["tidak_bayar"] = c_idx
                    elif (any(k in val for k in ["rombongan langsung", "romb langsung", "langsung"]) or re.search(r"\b(rl)\b", val)) and "romb_langsung" not in col_map:
                        col_map["romb_langsung"] = c_idx
                    elif (any(k in val for k in ["rombongan agen", "romb agen", "agen"]) or re.search(r"\b(ra)\b", val)) and "romb_agen" not in col_map:
                        col_map["romb_agen"] = c_idx
                    elif any(k in val for k in ["total", "jumlah pengunjung", "visitor actual", "pengunjung"]) and "total" not in col_map:
                        col_map["total"] = c_idx
                break

        if not header_row_idx or "date" not in col_map or "unit" not in col_map:
            header_row_idx = 1
            col_map = {
                "date": 1,
                "unit": 2,
                "indiv_bayar": 3,
                "tidak_bayar": 4,
                "romb_langsung": 5,
                "romb_agen": 6,
                "total": 7,
            }

        records: list[dict[str, Any]] = []
        for r in range(header_row_idx + 1, ws.max_row + 1):
            raw_d = ws.cell(r, col_map["date"]).value
            raw_u = ws.cell(r, col_map["unit"]).value
            if raw_d is None or str(raw_d).strip() == "" or raw_u is None or str(raw_u).strip() == "":
                continue

            dt_val = _date(raw_d)
            if not dt_val:
                continue

            date_str = dt_val.strftime("%Y-%m-%d")
            unit_raw = str(raw_u).strip()

            unit_norm = ""
            for canon in ["Dufan", "SeaWorld", "Samudra", "Atlantis", "Beachpark"]:
                if canon.casefold() == unit_raw.casefold() or canon.upper() in unit_raw.upper():
                    unit_norm = canon
                    break
            if not unit_norm:
                unit_norm = unit_raw

            area_norm = VISITOR_UNIT_TO_AREA.get(unit_norm.upper(), "")

            def _get_int_cell(key: str) -> int:
                if key in col_map:
                    v = ws.cell(r, col_map[key]).value
                    try:
                        return max(0, int(_number(v)))
                    except Exception:
                        return 0
                return 0

            ib = _get_int_cell("indiv_bayar")
            tb = _get_int_cell("tidak_bayar")
            rl = _get_int_cell("romb_langsung")
            ra = _get_int_cell("romb_agen")
            tot = _get_int_cell("total")

            if tot == 0 and (ib > 0 or tb > 0 or rl > 0 or ra > 0):
                tot = ib + tb + rl + ra

            indiv = ib + tb
            romb_total = rl + ra

            records.append({
                "date": date_str,
                "month": date_str[:7],
                "unit": unit_norm,
                "area": area_norm,
                "visitors": tot,
                "visitors_individu": indiv,
                "visitors_individu_bayar": ib,
                "visitors_tidak_bayar": tb,
                "visitors_rombongan_langsung": rl,
                "visitors_rombongan_agen": ra,
                "visitors_rombongan_total": romb_total,
            })

        return records
    finally:
        wb.close()


def _build_compact_sales_from_rows(rows: list[dict[str, Any]]) -> tuple[dict[str, list[str]], list[list[Any]], str]:
    """Membangun struktur kamus indeks (sales_dict) & compact_sales agar payload HTML ringan (~80% lebih hemat RAM)."""
    dates: dict[str, int] = {}
    hours: dict[str, int] = {}
    outlets: dict[str, int] = {}
    areas: dict[str, int] = {}
    products: dict[str, int] = {}
    tx_map: dict[tuple[str, str, str], int] = {}
    compact: list[list[Any]] = []

    for r in rows:
        d = r["date"]
        h = r["hour"]
        o = r["outlet"]
        a = r["area"]
        p = r["product"]
        inv = r.get("invoice", "") or ""

        di = dates.get(d)
        if di is None:
            di = len(dates)
            dates[d] = di

        hi = hours.get(h)
        if hi is None:
            hi = len(hours)
            hours[h] = hi

        oi = outlets.get(o)
        if oi is None:
            oi = len(outlets)
            outlets[o] = oi

        ai = areas.get(a)
        if ai is None:
            ai = len(areas)
            areas[a] = ai

        pi = products.get(p)
        if pi is None:
            pi = len(products)
            products[p] = pi

        tx_key = (o, d, inv)
        ti = tx_map.get(tx_key)
        if ti is None:
            ti = len(tx_map) + 1
            tx_map[tx_key] = ti

        q = r["qty"]
        q_val = int(q) if q == int(q) else round(q, 4)
        s = r["net_sales"]
        s_val = int(s) if s == int(s) else round(s, 6)

        compact.append([di, hi, oi, ai, pi, q_val, s_val, ti])

    sales_dict = {
        "d": list(dates.keys()),
        "h": list(hours.keys()),
        "o": list(outlets.keys()),
        "a": list(areas.keys()),
        "p": list(products.keys()),
    }
    compact_json = json.dumps(compact, separators=(",", ":"))
    return sales_dict, compact, compact_json


def detect_year_window(rows: list[dict[str, Any]]) -> tuple[int, int, int | None, list[int]]:
    """
    Auto-deteksi jendela tahun dinamis dari data sales yang tersedia di DB:
    - Sebelum data 2027 masuk: (2026, 2025, None, [2025, 2026])
    - Begitu data 2027 masuk:  (2027, 2026, 2025, [2025, 2026, 2027])
    """
    years = sorted({int(r["year"]) for r in rows if r.get("year")})
    if not years:
        return (2026, 2025, None, [2025, 2026])
    active_year = max(years)
    compare_year = active_year - 1
    history_year = (active_year - 2) if (active_year - 2) in years else None
    return (active_year, compare_year, history_year, years)


def _get_compact_sales_payload(
    rows: list[dict[str, Any]],
    include_years: set[int] | None = None,
) -> tuple[dict[str, list[str]], list[list[Any]], str]:
    global _compact_sales_cache
    if include_years is not None:
        all_years = {int(r["year"]) for r in rows if r.get("year")}
        if not all_years.issubset(include_years):
            trimmed = [r for r in rows if int(r["year"]) in include_years]
            return _build_compact_sales_from_rows(trimmed)
    if _sales_cache is not None and rows is _sales_cache:
        if _compact_sales_cache is not None:
            return _compact_sales_cache
        with _sales_cache_lock:
            if _compact_sales_cache is None:
                _compact_sales_cache = _build_compact_sales_from_rows(rows)
            return _compact_sales_cache
    return _build_compact_sales_from_rows(rows)


def compute_history_payload(
    rows: list[dict[str, Any]],
    visitors: list[dict[str, Any]],
    history_year: int | None,
    month: str | None = None,
    date: str | None = None,
    outlet: str | None = None,
    area: str | None = None,
    start_date: str | None = None,
    end_date: str | None = None,
    supplier: str | None = None,
    category: str | None = None,
    jenis: str | None = None,
    weekend_only: bool = False,
    day_months_override: set[str] | None = None,
) -> dict[str, Any] | None:
    """
    Membangun payload agregasi ringan untuk tahun histori ke-3 (misal 2025 saat mode 2027 vs 2026)
    sehingga 3 KPI & 5 chart 3-tahun tetap sinkron 100% dengan seluruh 7 filter tanpa membebani RAW_SALES.
    """
    if not history_year:
        return None
    if outlet == "__NONE__" or category == "__NONE__":
        return {
            "year": history_year,
            "kpi": {"net_sales": 0.0, "transactions": 0, "qty": 0.0, "atv": 0.0, "upt": 0.0, "visitors": 0},
            "daily_monthly": {f"{m:02d}": 0.0 for m in range(1, 13)},
            "daily_by_dm": {},
            "hourly": [{"hour": f"{h:02d}", "net_sales": 0.0, "transactions": 0} for h in range(6, 21)],
            "visitor_monthly": {f"{m:02d}": 0 for m in range(1, 13)},
            "visitor_by_dm": {},
            "spending_quarter": {f"Q{q}": {"spending": 0.0, "struk": 0, "atv": 0.0} for q in range(1, 5)},
            "spending_monthly": {f"{m:02d}": {"spending": 0.0, "struk": 0, "atv": 0.0} for m in range(1, 13)},
            "spending_daily": {},
        }

    lookup = load_data_lookup()
    compact_lk = lookup.get("compact_lookup", {})
    outlets_set = {o.strip() for o in outlet.split(",") if o.strip()} if outlet else set()
    supp_norm = supplier.strip().casefold() if supplier else None
    cat_norm_list = [c.strip().casefold() for c in category.split(",") if c.strip()] if category else []
    jenis_norm = jenis.strip().upper() if jenis else None
    if jenis_norm:
        if "KONSIN" in jenis_norm:
            jenis_norm = "KONSINYASI"
        elif "DAGANG" in jenis_norm:
            jenis_norm = "DAGANGAN"

    m_suffix = str(month)[-2:].zfill(2) if month else None
    start_dm = start_date[5:] if start_date and len(start_date) >= 5 else (start_date or "")
    end_dm = end_date[5:] if end_date and len(end_date) >= 5 else (end_date or "")
    date_dm = date[5:] if date and len(date) >= 5 else ""

    h_rows_base = []
    for r in rows:
        if int(r["year"]) != history_year:
            continue
        if outlets_set and r["outlet"] not in outlets_set:
            continue
        if area and r["area"] != area:
            continue
        if weekend_only:
            wd = datetime.strptime(r["date"], "%Y-%m-%d").weekday()
            if wd not in (5, 6):
                continue
        if supp_norm or cat_norm_list or jenis_norm:
            meta = compact_lk.get(r["product"])
            if not meta:
                continue
            if supp_norm and str(meta[1]).strip().casefold() != supp_norm:
                continue
            if cat_norm_list and str(meta[2]).strip().casefold() not in cat_norm_list:
                continue
            if jenis_norm and str(meta[3]).strip().upper() != jenis_norm:
                continue
        h_rows_base.append(r)

    daily_monthly = {f"{m:02d}": 0.0 for m in range(1, 13)}
    spending_m_sales = {f"{m:02d}": 0.0 for m in range(1, 13)}
    spending_m_tx: dict[str, set] = {f"{m:02d}": set() for m in range(1, 13)}
    for r in h_rows_base:
        mk = r["month"][5:]
        if mk in daily_monthly:
            daily_monthly[mk] += r["net_sales"]
            spending_m_sales[mk] += r["net_sales"]
            if r.get("invoice"):
                spending_m_tx[mk].add((r["outlet"], r["date"], r["invoice"]))

    daily_by_dm: dict[str, float] = defaultdict(float)
    spending_d_sales: dict[str, float] = defaultdict(float)
    spending_d_tx: dict[str, set] = defaultdict(set)
    hourly_sales: dict[str, float] = defaultdict(float)
    hourly_tx: dict[str, set] = defaultdict(set)

    kpi_sales = 0.0
    kpi_qty = 0.0
    kpi_tx: set = set()

    for r in h_rows_base:
        dm = r["date"][5:]
        mk = r["month"][5:]
        in_period = True
        if start_date or end_date:
            if start_dm and dm < start_dm:
                in_period = False
            if end_dm and dm > end_dm:
                in_period = False
        elif m_suffix and mk != m_suffix:
            in_period = False
        if date_dm and dm != date_dm:
            in_period = False

        if not in_period:
            continue

        inv_key = (r["outlet"], r["date"], r.get("invoice", ""))
        daily_by_dm[dm] += r["net_sales"]
        spending_d_sales[dm] += r["net_sales"]
        if r.get("invoice"):
            spending_d_tx[dm].add(inv_key)

        if day_months_override and dm not in day_months_override:
            continue

        kpi_sales += r["net_sales"]
        kpi_qty += r["qty"]
        if r.get("invoice"):
            kpi_tx.add(inv_key)
        hr = str(r.get("hour", "00")).zfill(2)
        hourly_sales[hr] += r["net_sales"]
        if r.get("invoice"):
            hourly_tx[hr].add(inv_key)

    kpi_tx_cnt = len(kpi_tx)
    kpi = {
        "net_sales": kpi_sales,
        "transactions": kpi_tx_cnt,
        "qty": kpi_qty,
        "atv": (kpi_sales / kpi_tx_cnt) if kpi_tx_cnt > 0 else 0.0,
        "upt": (kpi_qty / kpi_tx_cnt) if kpi_tx_cnt > 0 else 0.0,
        "visitors": 0,
    }

    hourly = [
        {
            "hour": f"{h:02d}",
            "net_sales": hourly_sales.get(f"{h:02d}", 0.0),
            "transactions": len(hourly_tx.get(f"{h:02d}", set())),
        }
        for h in range(6, 21)
    ]

    # Visitors for history_year
    matched_units_cf: set[str] = set()
    if outlets_set:
        for o_item in outlets_set:
            u_found = OUTLET_TO_VISITOR_UNIT.get(o_item)
            if not u_found:
                ou = o_item.upper()
                if "SEA WORLD" in ou:
                    u_found = "SeaWorld"
                elif "DUFAN" in ou:
                    u_found = "Dufan"
                elif "ODIN" in ou or ("SAMUDRA" in ou and "JB" not in ou):
                    u_found = "Samudra"
                elif any(k in ou for k in ("ATLANTIS", "AWIN", "AWKL", "AWA")):
                    u_found = "Atlantis"
            if u_found and u_found.casefold() != "beachpark":
                matched_units_cf.add(u_found.casefold())

    visitor_monthly = {f"{m:02d}": 0 for m in range(1, 13)}
    visitor_by_dm: dict[str, int] = defaultdict(int)
    kpi_visitors = 0
    hy_prefix = f"{history_year}-"
    for v in visitors:
        v_date = v.get("date", "")
        if not v_date.startswith(hy_prefix):
            continue
        if outlets_set:
            if not matched_units_cf or v.get("unit", "").casefold() not in matched_units_cf:
                continue
        elif area:
            au = area.upper()
            if au in ("DUFAN", "SEAWORLD", "SAMUDRA", "ATLANTIS"):
                if v.get("unit", "").casefold() != au.casefold():
                    continue
            elif v.get("area", "").casefold() != au.casefold():
                continue
        if weekend_only:
            wd = datetime.strptime(v_date, "%Y-%m-%d").weekday()
            if wd not in (5, 6):
                continue
        mk = v_date[5:7]
        dm = v_date[5:]
        v_cnt = int(v.get("visitors", 0) or 0)
        if mk in visitor_monthly:
            visitor_monthly[mk] += v_cnt
        if start_date or end_date:
            if (start_dm and dm < start_dm) or (end_dm and dm > end_dm):
                continue
        elif m_suffix and mk != m_suffix:
            continue
        if date_dm and dm != date_dm:
            continue
        visitor_by_dm[dm] += v_cnt
        if not day_months_override or dm in day_months_override:
            kpi_visitors += v_cnt
    kpi["visitors"] = kpi_visitors

    spending_monthly = {}
    spending_quarter = {}
    q_sales = {1: 0.0, 2: 0.0, 3: 0.0, 4: 0.0}
    q_tx = {1: 0, 2: 0, 3: 0, 4: 0}
    for m in range(1, 13):
        mk = f"{m:02d}"
        ms = spending_m_sales[mk]
        mt = len(spending_m_tx[mk])
        spending_monthly[mk] = {
            "spending": ms,
            "struk": mt,
            "atv": (ms / mt) if mt > 0 else 0.0,
        }
        qi = (m - 1) // 3 + 1
        q_sales[qi] += ms
        q_tx[qi] += mt
    for q in range(1, 5):
        qs = q_sales[q]
        qt = q_tx[q]
        spending_quarter[f"Q{q}"] = {
            "spending": qs,
            "struk": qt,
            "atv": (qs / qt) if qt > 0 else 0.0,
        }

    spending_daily = {
        dm: {
            "spending": spending_d_sales[dm],
            "struk": len(spending_d_tx[dm]),
            "atv": (spending_d_sales[dm] / len(spending_d_tx[dm])) if spending_d_tx[dm] else 0.0,
        }
        for dm in sorted(spending_d_sales.keys())
    }

    return {
        "year": history_year,
        "kpi": kpi,
        "daily_monthly": daily_monthly,
        "daily_by_dm": dict(daily_by_dm),
        "hourly": hourly,
        "visitor_monthly": visitor_monthly,
        "visitor_by_dm": dict(visitor_by_dm),
        "spending_quarter": spending_quarter,
        "spending_monthly": spending_monthly,
        "spending_daily": spending_daily,
    }


def read_sales() -> list[dict[str, Any]]:
    """Baca data sales langsung dari SQLite Database yang terindeks dan cepat."""
    global _sales_cache, _compact_sales_cache
    with _sales_cache_lock:
        if _sales_cache is not None:
            return _sales_cache

        # Pastikan file Excel yang baru / diubah tersinkronisasi ke DB
        sync_database()
        rows = fetch_all_sales()

        _sales_cache = rows
        _compact_sales_cache = _build_compact_sales_from_rows(rows)
        return rows


def summarize(rows: list[dict[str, Any]], year: int) -> dict[str, Any]:
    selected = [row for row in rows if row["year"] == year]
    qty = sum(row["qty"] for row in selected)
    sales = sum(row["net_sales"] for row in selected)
    item_net_sales = sum(row.get("item_net_sales", 0.0) for row in selected)
    unique_tx = len({(r["outlet"], r["date"], r.get("invoice", "")) for r in selected})
    transactions = unique_tx if unique_tx > 0 else len(selected)
    atv = (sales / transactions) if transactions > 0 else 0.0
    upt = (qty / transactions) if transactions > 0 else 0.0
    asp = (sales / qty) if qty > 0 else 0.0
    return {
        "qty": qty,
        "net_sales": sales,
        "item_net_sales": item_net_sales,
        "transactions": transactions,
        "atv": atv,
        "upt": upt,
        "asp": asp,
        "items_count": len(selected),
    }


def compute_unit_benchmarks(
    rows: list[dict[str, Any]],
    visitors: list[dict[str, Any]],
    current_dates: set[str],
    comparison_day_months: set[str],
    active_year: int = 2026,
    compare_year: int = 2025,
) -> dict[str, Any]:
    """Menghitung performa 4 unit rekreasi (Dufan, SeaWorld, Samudra, Atlantis) secara mandiri."""
    u_sales_26: dict[str, float] = defaultdict(float)
    u_sales_25: dict[str, float] = defaultdict(float)
    u_tx_26: dict[str, set] = defaultdict(set)
    u_tx_25: dict[str, set] = defaultdict(set)

    def get_unit(outlet: str, area: str) -> str | None:
        o = (outlet or "").upper()
        a = (area or "").upper()
        if a == "DUFAN" or o.startswith("DF"):
            return "Dufan"
        if "SWIN" in o or "SEA WORLD" in o:
            return "SeaWorld"
        if "ODIN" in o or (a == "SAMUDRA" and "JB" not in o):
            return "Samudra"
        if "AWIN" in o or "AWKL" in o or "AWA" in o or a == "ATLANTIS":
            return "Atlantis"
        return None

    for r in rows:
        u = get_unit(r.get("outlet", ""), r.get("area", ""))
        if not u:
            continue
        if r["year"] == active_year:
            if not current_dates or r["date"] in current_dates:
                u_sales_26[u] += r["net_sales"]
                if r.get("invoice"):
                    u_tx_26[u].add((r["outlet"], r["date"], r["invoice"]))
        elif r["year"] == compare_year:
            if not comparison_day_months or r["date"][5:] in comparison_day_months:
                u_sales_25[u] += r["net_sales"]
                if r.get("invoice"):
                    u_tx_25[u].add((r["outlet"], r["date"], r["invoice"]))

    active_yr_str = str(active_year)
    compare_yr_str = str(compare_year)
    u_vis_26: dict[str, int] = defaultdict(int)
    u_vis_25: dict[str, int] = defaultdict(int)
    u_ib_26: dict[str, int] = defaultdict(int)
    u_tb_26: dict[str, int] = defaultdict(int)
    u_rl_26: dict[str, int] = defaultdict(int)
    u_ra_26: dict[str, int] = defaultdict(int)
    vis_active_26_dm = {
        v["date"][5:]
        for v in visitors
        if v["date"][:4] == active_yr_str
        and v.get("visitors", 0) > 0
        and (not current_dates or v["date"] in current_dates)
    }
    vis_comp_dm = vis_active_26_dm if vis_active_26_dm else comparison_day_months
    for v in visitors:
        u = v["unit"]
        v_year = v["date"][:4]
        v_dm = v["date"][5:]
        if v_year == active_yr_str:
            if not current_dates or v["date"] in current_dates:
                u_vis_26[u] += v["visitors"]
                u_ib_26[u] += v.get("visitors_individu_bayar", 0)
                u_tb_26[u] += v.get("visitors_tidak_bayar", 0)
                u_rl_26[u] += v.get("visitors_rombongan_langsung", 0)
                u_ra_26[u] += v.get("visitors_rombongan_agen", 0)
        elif v_year == compare_yr_str:
            if not vis_comp_dm or v_dm in vis_comp_dm:
                u_vis_25[u] += v["visitors"]

    res = {}
    for u in ("Dufan", "SeaWorld", "Samudra", "Atlantis"):
        s26 = u_sales_26[u]
        s25 = u_sales_25[u]
        v26 = u_vis_26[u]
        v25 = u_vis_25[u]
        tx26 = len(u_tx_26[u])
        tx25 = len(u_tx_25[u])
        sph26 = (s26 / v26) if v26 > 0 else 0.0
        sph25 = (s25 / v25) if v25 > 0 else 0.0
        cap26 = (tx26 / v26 * 100) if v26 > 0 else 0.0
        cap25 = (tx25 / v25 * 100) if v25 > 0 else 0.0
        g_sales = growth_percent(s26, s25)
        g_vis = growth_percent(v26, v25)
        g_sph = growth_percent(sph26, sph25)
        res[u] = {
            "sales_2026": s26,
            "sales_2025": s25,
            "growth_sales": g_sales,
            "visitors_2026": v26,
            "visitors_2025": v25,
            "growth_visitors": g_vis,
            "visitors_individu_bayar": u_ib_26[u],
            "visitors_tidak_bayar": u_tb_26[u],
            "visitors_rombongan_langsung": u_rl_26[u],
            "visitors_rombongan_agen": u_ra_26[u],
            "sph_2026": sph26,
            "sph_2025": sph25,
            "growth_sph": g_sph,
            "capture_rate_2026": cap26,
            "capture_rate_2025": cap25,
            "transactions_2026": tx26,
            "transactions_2025": tx25,
        }
    return res


def growth_percent(current: float, previous: float) -> float | None:
    if previous == 0:
        return None
    return ((current - previous) / previous) * 100


def filter_sales_rows(
    rows: list[dict[str, Any]],
    month: str | None = None,
    date: str | None = None,
    outlet: str | None = None,
    area: str | None = None,
    start_date: str | None = None,
    end_date: str | None = None,
    supplier: str | None = None,
    category: str | None = None,
    jenis: str | None = None,
    weekend_only: bool = False,
    active_year: int | None = None,
    compare_year: int | None = None,
) -> tuple[list[dict[str, Any]], dict[str, Any], dict[str, Any]]:
    """Menyaring baris transaksi sesuai filter global dashboard (single source of truth)."""
    if active_year is None or compare_year is None:
        det_active, det_compare, _, _ = detect_year_window(rows)
        active_year = active_year or det_active
        compare_year = compare_year or det_compare
    active_yr_str = str(active_year)
    lookup = load_data_lookup()
    compact_lk = lookup.get("compact_lookup", {})

    if outlet == "__NONE__" or category == "__NONE__":
        return [], lookup, {
            "month": month,
            "start_date": start_date,
            "end_date": end_date,
            "outlets_set": set(),
            "cat_norm_list": [],
            "supp_norm": None,
            "jenis_norm": None,
            "current_period_dates": set(),
            "comparison_day_months": set(),
            "active_year": active_year,
            "compare_year": compare_year,
        }

    outlets_set = {o.strip() for o in outlet.split(",") if o.strip()} if outlet else set()
    if month:
        m_str = str(month).strip()
        if len(m_str) <= 2:
            month = f"{active_yr_str}-{m_str.zfill(2)}"
        elif not m_str.startswith(f"{active_yr_str}-") and len(m_str) == 7:
            month = f"{active_yr_str}-{m_str[-2:]}"

    supp_norm = supplier.strip().casefold() if supplier else None
    cat_norm_list: list[str] = []
    if category:
        cat_norm_list = [c.strip().casefold() for c in category.split(",") if c.strip()]
    jenis_norm = jenis.strip().upper() if jenis else None
    if jenis_norm:
        if "KONSIN" in jenis_norm:
            jenis_norm = "KONSINYASI"
        elif "DAGANG" in jenis_norm:
            jenis_norm = "DAGANGAN"

    if weekend_only:
        rows = [
            r for r in rows
            if datetime.strptime(r["date"], "%Y-%m-%d").weekday() in (5, 6)
        ]

    if supp_norm or cat_norm_list or jenis_norm:
        rows = [
            r for r in rows
            if (not supp_norm or (compact_lk.get(r["product"]) and str(compact_lk[r["product"]][1]).strip().casefold() == supp_norm))
            and (not cat_norm_list or (compact_lk.get(r["product"]) and str(compact_lk[r["product"]][2]).strip().casefold() in cat_norm_list))
            and (not jenis_norm or (compact_lk.get(r["product"]) and str(compact_lk[r["product"]][3]).strip().upper() == jenis_norm))
        ]

    start_dm = start_date[5:] if start_date and len(start_date) >= 5 else (start_date or "")
    end_dm = end_date[5:] if end_date and len(end_date) >= 5 else (end_date or "")

    current_period_rows = [
        row
        for row in rows
        if row["year"] == active_year
        and (not start_date or row["date"] >= start_date)
        and (not end_date or row["date"] <= end_date)
        and (start_date or end_date or not month or row["month"] == month or row["month"].endswith(f"-{str(month)[-2:]}"))
        and (not date or row["date"] == date)
    ]
    current_period_dates = {row["date"] for row in current_period_rows}
    comparison_day_months = {target_date[5:] for target_date in current_period_dates}

    filtered = [
        row
        for row in rows
        if row["year"] in (active_year, compare_year)
        and (
            (
                (start_date or end_date)
                and (not start_dm or row["date"][5:] >= start_dm)
                and (not end_dm or row["date"][5:] <= end_dm)
            )
            or (
                not (start_date or end_date)
                and (not month or row["month"][5:] == month[5:])
            )
        )
        and (not date or row["date"][5:] == date[5:])
        and (not outlets_set or row["outlet"] in outlets_set)
        and (not area or row["area"] == area)
        and (row["year"] == active_year or not comparison_day_months or row["date"][5:] in comparison_day_months)
    ]

    meta = {
        "month": month,
        "start_date": start_date,
        "end_date": end_date,
        "outlets_set": outlets_set,
        "cat_norm_list": cat_norm_list,
        "supp_norm": supp_norm,
        "jenis_norm": jenis_norm,
        "current_period_dates": current_period_dates,
        "comparison_day_months": comparison_day_months,
        "rows_after_product_filters": rows,
        "active_year": active_year,
        "compare_year": compare_year,
    }
    return filtered, lookup, meta


def build_dashboard(
    rows: list[dict[str, Any]],
    month: str | None = None,
    date: str | None = None,
    outlet: str | None = None,
    area: str | None = None,
    include_raw: bool = True,
    start_date: str | None = None,
    end_date: str | None = None,
    supplier: str | None = None,
    category: str | None = None,
    jenis: str | None = None,
    weekend_only: bool = False,
) -> dict[str, Any]:
    all_raw_rows_unfiltered = rows
    active_year, compare_year, history_year, available_years = detect_year_window(all_raw_rows_unfiltered)
    active_yr_str = str(active_year)
    compare_yr_str = str(compare_year)

    filtered, lookup, filter_meta = filter_sales_rows(
        rows,
        month=month,
        date=date,
        outlet=outlet,
        area=area,
        start_date=start_date,
        end_date=end_date,
        supplier=supplier,
        category=category,
        jenis=jenis,
        weekend_only=weekend_only,
        active_year=active_year,
        compare_year=compare_year,
    )
    month = filter_meta["month"]
    outlets_set = filter_meta["outlets_set"]
    supp_norm = filter_meta["supp_norm"]
    cat_norm_list = filter_meta["cat_norm_list"]
    cat_norm = cat_norm_list[0] if cat_norm_list else None
    jenis_norm = filter_meta["jenis_norm"]
    current_period_dates = filter_meta["current_period_dates"]
    comparison_day_months = filter_meta["comparison_day_months"]
    start_dm = start_date[5:] if start_date and len(start_date) >= 5 else (start_date or "")
    end_dm = end_date[5:] if end_date and len(end_date) >= 5 else (end_date or "")
    rows = filter_meta.get("rows_after_product_filters", rows)
    compact_lk = lookup.get("compact_lookup", {})
    by_name_lookup = lookup.get("by_name", {})
    by_code_lookup = lookup.get("by_code", {})

    all_sales_dates_2026 = {row["date"] for row in rows if row["year"] == active_year}
    all_sales_day_months_2026 = {target_date[5:] for target_date in all_sales_dates_2026}
    # Slot internal tetap "2026" = active_year dan "2025" = compare_year (zero-regression contract)
    summary = {
        "2026": summarize(filtered, active_year),
        "2025": summarize(filtered, compare_year),
    }
    summary["growth"] = {
        key: growth_percent(summary["2026"][key], summary["2025"][key])
        for key in ("net_sales", "qty", "transactions", "atv", "upt", "asp")
    }
    summary["diff"] = {
        "net_sales": summary["2026"]["net_sales"] - summary["2025"]["net_sales"],
        "transactions": summary["2026"]["transactions"] - summary["2025"]["transactions"],
        "qty": summary["2026"]["qty"] - summary["2025"]["qty"],
        "atv": summary["2026"]["atv"] - summary["2025"]["atv"],
    }

    by_outlet: dict[str, dict[str, dict[str, float]]] = defaultdict(
        lambda: defaultdict(lambda: {"qty": 0.0, "net_sales": 0.0, "transactions": 0})
    )
    by_product: dict[str, dict[str, dict[str, float]]] = defaultdict(
        lambda: defaultdict(lambda: {"qty": 0.0, "net_sales": 0.0, "transactions": 0})
    )
    by_month: dict[str, dict[str, dict[str, float]]] = defaultdict(
        lambda: defaultdict(lambda: {"qty": 0.0, "net_sales": 0.0, "transactions": 0})
    )
    by_day: dict[str, dict[str, dict[str, float]]] = defaultdict(
        lambda: defaultdict(lambda: {"qty": 0.0, "net_sales": 0.0, "transactions": 0})
    )
    by_hour: dict[str, dict[str, dict[str, float]]] = defaultdict(
        lambda: defaultdict(lambda: {"qty": 0.0, "net_sales": 0.0, "transactions": 0})
    )
    by_area: dict[str, dict[str, dict[str, float]]] = defaultdict(
        lambda: defaultdict(lambda: {"qty": 0.0, "net_sales": 0.0, "transactions": 0})
    )
    outlet_area_map: dict[str, str] = {}

    for row in filtered:
        year_key = "2026" if row["year"] == active_year else "2025"
        day_key = row["date"][5:]
        outlet_area_map[row["outlet"]] = row["area"]

        for target_group, key in (
            (by_outlet, row["outlet"]),
            (by_product, row["product"]),
            (by_month, row["month"]),
            (by_day, day_key),
            (by_hour, row["hour"]),
            (by_area, row["area"]),
        ):
            target_group[key][year_key]["qty"] += row["qty"]
            target_group[key][year_key]["net_sales"] += row["net_sales"]
            if row["invoice"]:
                target_group[key][year_key][f"_inv_{row['outlet']}_{row['date']}_{row['invoice']}"] = 1

    for target_group in (by_outlet, by_product, by_month, by_day, by_hour, by_area):
        for key in target_group:
            for year_key in ("2025", "2026"):
                inv_keys = [k for k in target_group[key][year_key] if k.startswith("_inv_")]
                target_group[key][year_key]["transactions"] = len(inv_keys)
                for k in inv_keys:
                    del target_group[key][year_key][k]

    def flatten(target_group: dict[str, dict[str, dict[str, float]]]) -> list[dict[str, Any]]:
        result = []
        for name, values in sorted(target_group.items()):
            row_2026 = values.get("2026", {"qty": 0.0, "net_sales": 0.0, "transactions": 0})
            row_2025 = values.get("2025", {"qty": 0.0, "net_sales": 0.0, "transactions": 0})
            sales_2026 = row_2026["net_sales"]
            sales_2025 = row_2025["net_sales"]
            qty_2026 = row_2026["qty"]
            qty_2025 = row_2025["qty"]
            tx_2026 = row_2026["transactions"]
            tx_2025 = row_2025["transactions"]

            result.append(
                {
                    "name": name,
                    "2026": row_2026,
                    "2025": row_2025,
                    "growth_sales": growth_percent(sales_2026, sales_2025),
                    "growth_qty": growth_percent(qty_2026, qty_2025),
                    "growth_tx": growth_percent(tx_2026, tx_2025),
                    "diff_sales": sales_2026 - sales_2025,
                    "diff_qty": qty_2026 - qty_2025,
                    "diff_tx": tx_2026 - tx_2025,
                    "contrib_2026": (
                        (sales_2026 / summary["2026"]["net_sales"] * 100)
                        if summary["2026"]["net_sales"] > 0
                        else 0.0
                    ),
                    "contrib_2025": (
                        (sales_2025 / summary["2025"]["net_sales"] * 100)
                        if summary["2025"]["net_sales"] > 0
                        else 0.0
                    ),
                }
            )
        return sorted(result, key=lambda item: (item["2026"]["net_sales"], item["2025"]["net_sales"]), reverse=True)

    daily = flatten(by_day)
    for item in daily:
        date_value = datetime.strptime(f"{active_yr_str}-{item['name']}", "%Y-%m-%d")
        item["name"] = f"{date_value.day} {MONTH_NAMES[date_value.strftime('%m')]} {active_yr_str}"

    def period(year: int) -> str:
        year_dates = sorted(row["date"] for row in filtered if row["year"] == year)
        if not year_dates:
            return f"{year}-01-01 -> {year}-01-01"
        return f"{year_dates[0]} -> {year_dates[-1]}"

    target_daily = read_target_daily(
        month,
        date,
        outlet,
        area,
        available_dates=current_period_dates if current_period_dates else None,
        start_date=start_date,
        end_date=end_date,
        target_year=active_year,
    )
    full_target_daily = read_target_daily(
        month,
        date,
        outlet,
        area,
        available_dates=None,
        start_date=start_date,
        end_date=end_date,
        target_year=active_year,
    )

    has_date_range = bool(start_date or end_date)
    is_monthly_view = not month and not has_date_range

    if is_monthly_view:
        # YTD / Semua Bulan (tanpa custom date range) -> Tampilkan agregasi per Bulan (Full Jan-Des Horizon)
        chart_by_month: dict[str, dict[str, float]] = {
            f"{m_idx:02d}": {"2026": 0.0, "2025": 0.0} for m_idx in range(1, 13)
        }
        for row in rows:
            if outlets_set and row["outlet"] not in outlets_set:
                continue
            if area and row["area"] != area:
                continue
            m_num = row["month"][5:]
            y_str = "2026" if row["year"] == active_year else ("2025" if row["year"] == compare_year else "")
            if m_num in chart_by_month and y_str:
                chart_by_month[m_num][y_str] += row["net_sales"]

        m_keys = [f"{active_yr_str}-{m_idx:02d}" for m_idx in range(1, 13)]
        daily_chart = [
            {
                "date": m,
                "comparison_date": f"{compare_yr_str}-{m[5:]}",
                "label": MONTH_NAMES.get(m[5:], m[5:]),
                "short_label": MONTH_NAMES.get(m[5:], m[5:])[:3],
                "is_monthly": True,
                "2026": chart_by_month.get(m[5:], {}).get("2026", 0.0),
                "2025": chart_by_month.get(m[5:], {}).get("2025", 0.0),
            }
            for m in m_keys
        ]
        target_chart = [
            {
                "date": item["date"],
                "label": item["label"],
                "short_label": item["short_label"],
                "is_monthly": True,
                "target": sum(
                    v for d_str, v in full_target_daily.items() if d_str.startswith(item["date"])
                ),
                "actual": item["2026"],
            }
            for item in daily_chart
        ]
    else:
        # Bulan Tertentu atau Rentang Tanggal Dipilih -> Tampilkan agregasi per Hari / Tanggal
        active_26_dm = {row["date"][5:] for row in filtered if row["year"] == active_year}
        daily_dm_keys = sorted(
            active_26_dm
            if active_26_dm
            else ({row["date"][5:] for row in filtered} | {d_str[5:] for d_str in full_target_daily})
        )
        daily_chart = [
            {
                "date": f"{active_yr_str}-{day_month}",
                "comparison_date": f"{compare_yr_str}-{day_month}",
                "label": (
                    lambda date_value: f"{date_value.day} {date_value.strftime('%b')}"
                )(datetime.strptime(f"{active_yr_str}-{day_month}", "%Y-%m-%d")),
                "short_label": (
                    lambda date_value: f"{date_value.day} {date_value.strftime('%b')}"
                )(datetime.strptime(f"{active_yr_str}-{day_month}", "%Y-%m-%d")),
                "is_monthly": False,
                "2026": by_day.get(day_month, {}).get("2026", {"net_sales": 0})["net_sales"],
                "2025": by_day.get(day_month, {}).get("2025", {"net_sales": 0})["net_sales"],
            }
            for day_month in daily_dm_keys
        ]
        target_chart = [
            {
                "date": item["date"],
                "label": item["label"],
                "short_label": item["short_label"],
                "is_monthly": False,
                "target": (target_daily if active_26_dm else full_target_daily).get(item["date"], 0.0),
                "actual": item["2026"],
            }
            for item in daily_chart
        ]

    total_target = sum(target_daily.values())
    actual_revenue = summary["2026"]["net_sales"]
    target_achievement = (actual_revenue / total_target * 100) if total_target > 0 else 0.0
    target_gap = actual_revenue - total_target

    # Outlets and products lists
    flat_outlets = flatten(by_outlet)
    flat_products = flatten(by_product)
    flat_areas = flatten(by_area)
    flat_hourly = [item for item in sorted(flatten(by_hour), key=lambda item: int(item["name"])) if 6 <= int(item["name"]) <= 20]

    # Active outlets with 2026 sales
    active_outlets_2026 = [o for o in flat_outlets if o["2026"]["net_sales"] > 0]
    top_5_outlets = active_outlets_2026[:5]
    # Outlets needing evaluation: prioritize negative YoY growth, then lowest growth / sales
    negative_growth = [o for o in active_outlets_2026 if o.get("growth_sales") is not None and o["growth_sales"] < 0]
    negative_growth.sort(key=lambda x: x["growth_sales"])
    other_outlets = [o for o in active_outlets_2026 if o not in negative_growth]
    other_outlets.sort(key=lambda x: (x.get("growth_sales") if x.get("growth_sales") is not None else 999999, x["2026"]["net_sales"]))
    bottom_5_outlets = (negative_growth + other_outlets)[:5]
    active_days_2026 = len({row["date"] for row in rows if row["year"] == active_year}) or 1
    for p in flat_products:
        p["daily_avg"] = p["2026"]["qty"] / active_days_2026
        p["weekly_proj"] = round(p["daily_avg"] * 7)
    priority_products = sorted(flat_products, key=lambda x: x["2026"]["qty"], reverse=True)[:5]
    top_5_products = flat_products[:5]

    # Peak hour analysis
    peak_sales_hour = max(flat_hourly, key=lambda x: x["2026"]["net_sales"])["name"] if flat_hourly else "12"
    peak_tx_hour = max(flat_hourly, key=lambda x: x["2026"].get("transactions", 0))["name"] if flat_hourly else "12"

    # Master Lookup (Supplier, Kategori, Jenis, HPP, Gross Profit) Integration
    lookup = load_data_lookup()
    by_name_lookup = lookup.get("by_name", {})
    by_code_lookup = lookup.get("by_code", {})

    for p in flat_products:
        p_name = p["name"].strip()
        lk_meta = by_name_lookup.get(p_name.casefold())
        if lk_meta and lk_meta.get("harga_jual"):
            p["harga_jual"] = lk_meta["harga_jual"]
        elif p["2026"]["qty"] > 0 and p["2026"]["net_sales"] > 0:
            p["harga_jual"] = round((p["2026"]["net_sales"] / p["2026"]["qty"]) * 1.11)
        else:
            p["harga_jual"] = 0.0

    total_cogs_2026 = 0.0
    by_supplier: dict[str, dict[str, Any]] = defaultdict(
        lambda: {"qty": 0.0, "net_sales": 0.0, "cogs": 0.0, "gross_profit": 0.0, "jenis": "DAGANGAN", "products": set()}
    )
    by_category: dict[str, dict[str, Any]] = defaultdict(
        lambda: {"qty": 0.0, "net_sales": 0.0, "cogs": 0.0, "gross_profit": 0.0, "products": set()}
    )
    by_model: dict[str, dict[str, Any]] = {
        "KONSINYASI": {"qty": 0.0, "net_sales": 0.0, "cogs": 0.0, "gross_profit": 0.0, "products": set()},
        "DAGANGAN": {"qty": 0.0, "net_sales": 0.0, "cogs": 0.0, "gross_profit": 0.0, "products": set()},
    }
    unmapped_dict: dict[str, dict[str, Any]] = {}

    for row in filtered:
        if row["year"] != active_year:
            continue
        p_name = row["product"].strip()
        p_norm = p_name.casefold()
        q = row["qty"]
        s = row["net_sales"]

        item_meta = by_name_lookup.get(p_norm)
        if item_meta:
            hpp = item_meta.get("hpp", 0.0)
            cogs = q * hpp
            gp = s - cogs
            sp_name = item_meta.get("supplier", "LAINNYA")
            cat_name = item_meta.get("kategori", "LAINNYA")
            jn_type = item_meta.get("jenis", "DAGANGAN")
            total_cogs_2026 += cogs

            by_supplier[sp_name]["qty"] += q
            by_supplier[sp_name]["net_sales"] += s
            by_supplier[sp_name]["cogs"] += cogs
            by_supplier[sp_name]["gross_profit"] += gp
            by_supplier[sp_name]["jenis"] = jn_type
            by_supplier[sp_name]["products"].add(p_name)

            by_category[cat_name]["qty"] += q
            by_category[cat_name]["net_sales"] += s
            by_category[cat_name]["cogs"] += cogs
            by_category[cat_name]["gross_profit"] += gp
            by_category[cat_name]["products"].add(p_name)

            if jn_type in by_model:
                by_model[jn_type]["qty"] += q
                by_model[jn_type]["net_sales"] += s
                by_model[jn_type]["cogs"] += cogs
                by_model[jn_type]["gross_profit"] += gp
                by_model[jn_type]["products"].add(p_name)
        else:
            if p_name not in unmapped_dict:
                unmapped_dict[p_name] = {"name": p_name, "qty": 0.0, "net_sales": 0.0, "outlets": set()}
            unmapped_dict[p_name]["qty"] += q
            unmapped_dict[p_name]["net_sales"] += s
            unmapped_dict[p_name]["outlets"].add(row["outlet"])

    gross_profit_2026 = actual_revenue - total_cogs_2026
    gross_margin_2026 = (gross_profit_2026 / actual_revenue * 100) if actual_revenue > 0 else 0.0

    flat_suppliers = []
    for s_name, s_data in by_supplier.items():
        s_sales = s_data["net_sales"]
        s_cogs = s_data["cogs"]
        s_gp = s_data["gross_profit"]
        flat_suppliers.append({
            "name": s_name,
            "jenis": s_data["jenis"],
            "qty": s_data["qty"],
            "net_sales": s_sales,
            "cogs": s_cogs,
            "gross_profit": s_gp,
            "margin": (s_gp / s_sales * 100) if s_sales > 0 else 0.0,
            "contrib": (s_sales / actual_revenue * 100) if actual_revenue > 0 else 0.0,
            "products_count": len(s_data["products"]),
        })
    flat_suppliers.sort(key=lambda x: x["net_sales"], reverse=True)

    flat_categories = []
    for c_name, c_data in by_category.items():
        c_sales = c_data["net_sales"]
        c_cogs = c_data["cogs"]
        c_gp = c_data["gross_profit"]
        flat_categories.append({
            "name": c_name,
            "qty": c_data["qty"],
            "net_sales": c_sales,
            "cogs": c_cogs,
            "gross_profit": c_gp,
            "margin": (c_gp / c_sales * 100) if c_sales > 0 else 0.0,
            "contrib": (c_sales / actual_revenue * 100) if actual_revenue > 0 else 0.0,
            "products_count": len(c_data["products"]),
        })
    flat_categories.sort(key=lambda x: x["net_sales"], reverse=True)

    model_summary = {}
    tot_model_sales = by_model["KONSINYASI"]["net_sales"] + by_model["DAGANGAN"]["net_sales"]
    for m_key in ("KONSINYASI", "DAGANGAN"):
        m_sales = by_model[m_key]["net_sales"]
        m_gp = by_model[m_key]["gross_profit"]
        model_summary[m_key] = {
            "net_sales": m_sales,
            "cogs": by_model[m_key]["cogs"],
            "gross_profit": m_gp,
            "qty": by_model[m_key]["qty"],
            "margin": (m_gp / m_sales * 100) if m_sales > 0 else 0.0,
            "share": (m_sales / tot_model_sales * 100) if tot_model_sales > 0 else 0.0,
            "products_count": len(by_model[m_key]["products"]),
        }

    flat_unmapped = [
        {
            "name": u["name"],
            "qty": u["qty"],
            "net_sales": u["net_sales"],
            "outlets": sorted(list(u["outlets"])),
        }
        for u in unmapped_dict.values()
    ]
    flat_unmapped.sort(key=lambda x: x["net_sales"], reverse=True)

    # Executive narrative generation
    growth_sales_val = summary["growth"]["net_sales"]
    growth_str = f"{growth_sales_val:+.2f}%" if growth_sales_val is not None else "0.0%"
    target_achieve_str = f"{target_achievement:.1f}%"
    
    status_text = "MELAMPAUI TARGET" if target_gap >= 0 else "DEFISIT DARI TARGET"
    executive_narrative = (
        f"Total penjualan {active_yr_str} tercatat sebesar Rp {actual_revenue:,.0f} ({target_achieve_str} dari target Rp {total_target:,.0f}) dengan estimasi laba kotor Rp {gross_profit_2026:,.0f} (Margin: {gross_margin_2026:.1f}%). "
        f"Performa penjualan tercatat {'tumbuh' if (growth_sales_val or 0) >= 0 else 'terkoreksi'} {growth_str} dibanding periode yang sama tahun {compare_yr_str}. "
        f"Rata-rata transaksi per pelanggan (ATV) adalah Rp {summary['2026']['atv']:,.0f} dengan puncak penjualan pada pukul {peak_sales_hour}:00."
    )

    # Visitor Actual Data Integration
    all_raw_visitors = read_all_visitors()
    total_visitors_2026 = 0
    total_visitors_2025 = 0
    visitors_indiv_2026 = 0
    visitors_ib_2026 = 0
    visitors_tb_2026 = 0
    visitors_rl_2026 = 0
    visitors_ra_2026 = 0

    vis_26_by_month: dict[str, int] = {}
    vis_25_by_month: dict[str, int] = {}
    vis_26_by_day: dict[str, int] = {}
    vis_25_by_day: dict[str, int] = {}

    matched_visitor_unit = None
    detected_units: set[str] = set()
    if outlets_set:
        for o_item in outlets_set:
            u_found = OUTLET_TO_VISITOR_UNIT.get(o_item)
            if not u_found:
                if "SEA WORLD" in o_item.upper():
                    u_found = "SeaWorld"
                elif "DUFAN" in o_item.upper():
                    u_found = "Dufan"
                elif "ODIN" in o_item.upper() or ("SAMUDRA" in o_item.upper() and "JB" not in o_item.upper()):
                    u_found = "Samudra"
                elif any(k in o_item.upper() for k in ["ATLANTIS", "AWIN", "AWKL", "AWA"]):
                    u_found = "Atlantis"
            if u_found and u_found.casefold() != "beachpark":
                detected_units.add(u_found)
        if len(detected_units) == 1:
            matched_visitor_unit = next(iter(detected_units))
    elif outlet and outlet in OUTLET_TO_VISITOR_UNIT:
        matched_visitor_unit = OUTLET_TO_VISITOR_UNIT[outlet]
        if matched_visitor_unit and matched_visitor_unit.casefold() == "beachpark":
            matched_visitor_unit = None
    elif outlet and "SEA WORLD" in outlet.upper():
        matched_visitor_unit = "SeaWorld"
    elif outlet and "DUFAN" in outlet.upper():
        matched_visitor_unit = "Dufan"
    elif outlet and ("ODIN" in outlet.upper() or ("SAMUDRA" in outlet.upper() and "JB" not in outlet.upper())):
        matched_visitor_unit = "Samudra"
    elif outlet and ("ATLANTIS" in outlet.upper() or "AWIN" in outlet.upper() or "AWKL" in outlet.upper() or "AWA" in outlet.upper()):
        matched_visitor_unit = "Atlantis"

    if not matched_visitor_unit and not outlets_set and area:
        if area.upper() in ["ATLANTIS"]:
            matched_visitor_unit = "Atlantis"
        elif area.upper() in ["SAMUDRA"]:
            matched_visitor_unit = "Samudra"
        elif area.upper() in ["SEAWORLD"]:
            matched_visitor_unit = "SeaWorld"
        elif area.upper() in ["DUFAN"]:
            matched_visitor_unit = "Dufan"

    detected_units_cf = {du.casefold() for du in detected_units}
    vis_active_26_dm: set[str] = set()
    for v in all_raw_visitors:
        if v["date"][:4] != active_yr_str or v.get("visitors", 0) <= 0:
            continue
        v_dm = v["date"][5:]
        if start_date or end_date:
            if start_dm and v_dm < start_dm:
                continue
            if end_dm and v_dm > end_dm:
                continue
        elif month and v["month"][-2:] != str(month)[-2:]:
            continue
        if date and v["date"] != date and v_dm != str(date)[5:]:
            continue
        vis_active_26_dm.add(v_dm)

    vis_comparison_day_months = vis_active_26_dm if vis_active_26_dm else comparison_day_months

    for v in all_raw_visitors:
        v_date = v["date"]
        v_year = v_date[:4]
        v_month = v["month"]
        v_dm = v_date[5:]
        if start_date or end_date:
            if start_dm and v_dm < start_dm:
                continue
            if end_dm and v_dm > end_dm:
                continue
        elif month and v["month"][-2:] != str(month)[-2:]:
            continue

        if date and v_date != date and v_dm != str(date)[5:]:
            continue

        if outlets_set:
            if not detected_units_cf or v["unit"].casefold() not in detected_units_cf:
                continue
        elif matched_visitor_unit:
            if v["unit"].casefold() != matched_visitor_unit.casefold():
                continue
        elif outlet:
            # Outlet publik (misal Online Shop / Ombak Laut / Symphony) tidak punya gate wahana spesifik
            continue
        elif area:
            if v["area"].casefold() != area.casefold():
                continue

        if v_year == active_yr_str:
            total_visitors_2026 += v["visitors"]
            visitors_indiv_2026 += v.get("visitors_individu", 0)
            visitors_ib_2026 += v.get("visitors_individu_bayar", 0)
            visitors_tb_2026 += v.get("visitors_tidak_bayar", 0)
            visitors_rl_2026 += v.get("visitors_rombongan_langsung", 0)
            visitors_ra_2026 += v.get("visitors_rombongan_agen", 0)
            vis_26_by_month[v_month] = vis_26_by_month.get(v_month, 0) + v["visitors"]
            vis_26_by_day[v_dm] = vis_26_by_day.get(v_dm, 0) + v["visitors"]
        elif v_year == compare_yr_str:
            if not vis_comparison_day_months or v_dm in vis_comparison_day_months:
                total_visitors_2025 += v["visitors"]
            vis_25_by_month[v_month] = vis_25_by_month.get(v_month, 0) + v["visitors"]
            vis_25_by_day[v_dm] = vis_25_by_day.get(v_dm, 0) + v["visitors"]

    sph_2026 = (actual_revenue / total_visitors_2026) if total_visitors_2026 > 0 else 0.0
    sph_2025 = (summary["2025"]["net_sales"] / total_visitors_2025) if total_visitors_2025 > 0 else 0.0
    sph_growth = growth_percent(sph_2026, sph_2025)
    visitor_growth = growth_percent(total_visitors_2026, total_visitors_2025)
    capture_rate = (summary["2026"]["transactions"] / total_visitors_2026 * 100) if total_visitors_2026 > 0 else 0.0
    capture_rate_2025 = (summary["2025"]["transactions"] / total_visitors_2025 * 100) if total_visitors_2025 > 0 else 0.0
    capture_growth = growth_percent(capture_rate, capture_rate_2025)

    pct_indiv_2026 = (visitors_indiv_2026 / total_visitors_2026 * 100) if total_visitors_2026 > 0 else 0.0
    pct_ib_2026 = (visitors_ib_2026 / total_visitors_2026 * 100) if total_visitors_2026 > 0 else 0.0
    pct_tb_2026 = (visitors_tb_2026 / total_visitors_2026 * 100) if total_visitors_2026 > 0 else 0.0
    pct_rl_2026 = (visitors_rl_2026 / total_visitors_2026 * 100) if total_visitors_2026 > 0 else 0.0
    pct_ra_2026 = (visitors_ra_2026 / total_visitors_2026 * 100) if total_visitors_2026 > 0 else 0.0

    # Build SSR datasets for Chart 5 (Revenue vs Visitor) & Chart 6 (Visitor YoY Trend)
    visitor_revenue_chart = []
    visitor_trend_chart = []
    for item in daily_chart:
        d_val = item["date"]
        d_key = d_val if item.get("is_monthly") else d_val[5:]
        comp_d_val = item.get("comparison_date", "")
        comp_d_key = comp_d_val if item.get("is_monthly") else (comp_d_val[5:] if comp_d_val else "")

        v26 = vis_26_by_month.get(d_key, 0) if item.get("is_monthly") else vis_26_by_day.get(d_key, 0)
        v25 = vis_25_by_month.get(comp_d_key, 0) if item.get("is_monthly") else vis_25_by_day.get(comp_d_key, 0)

        visitor_revenue_chart.append({
            "date": d_val,
            "label": item["label"],
            "short_label": item.get("short_label", item["label"]),
            "is_monthly": item.get("is_monthly", False),
            "revenue_2026": item.get("2026", 0),
            "visitors_2026": v26,
        })
        visitor_trend_chart.append({
            "date": d_val,
            "comparison_date": comp_d_val,
            "label": item["label"],
            "short_label": item.get("short_label", item["label"]),
            "is_monthly": item.get("is_monthly", False),
            "visitors_2026": v26,
            "visitors_2025": v25,
        })

    # Build SSR dataset for Chart 7 (Spending Revenue vs Struk Transaksi YoY)
    spending_struk_chart = []
    for item in daily_chart:
        d_val = item["date"]
        d_key = d_val[5:] if not item.get("is_monthly") else d_val[5:]
        sp26 = item.get("2026", 0)
        sp25 = item.get("2025", 0)
        st26 = by_month.get(d_key, {}).get("2026", {}).get("transactions", 0) if item.get("is_monthly") else by_day.get(d_key, {}).get("2026", {}).get("transactions", 0)
        st25 = by_month.get(d_key, {}).get("2025", {}).get("transactions", 0) if item.get("is_monthly") else by_day.get(d_key, {}).get("2025", {}).get("transactions", 0)
        atv26 = (sp26 / st26) if st26 > 0 else 0
        atv25 = (sp25 / st25) if st25 > 0 else 0

        spending_struk_chart.append({
            "date": d_val,
            "comparison_date": item.get("comparison_date", ""),
            "label": item["label"],
            "short_label": item.get("short_label", item["label"]),
            "is_monthly": item.get("is_monthly", False),
            "spending_2026": sp26,
            "spending_2025": sp25,
            "struk_2026": st26,
            "struk_2025": st25,
            "atv_2026": atv26,
            "atv_2025": atv25,
        })

    unit_benchmarks = compute_unit_benchmarks(
        rows,
        all_raw_visitors,
        current_period_dates,
        comparison_day_months,
        active_year=active_year,
        compare_year=compare_year,
    )

    history_data = (
        compute_history_payload(
            all_raw_rows_unfiltered,
            all_raw_visitors,
            history_year,
            month=month,
            date=date,
            outlet=outlet,
            area=area,
            start_date=start_date,
            end_date=end_date,
            supplier=supplier,
            category=category,
            jenis=jenis,
            weekend_only=weekend_only,
            day_months_override=comparison_day_months if comparison_day_months else None,
        )
        if history_year
        else None
    )

    compact_payload = (
        _get_compact_sales_payload(all_raw_rows_unfiltered, include_years={active_year, compare_year})
        if include_raw
        else (None, [], "[]")
    )

    return {
        "active_year": active_year,
        "compare_year": compare_year,
        "history_year": history_year,
        "available_years": available_years,
        "history_data": history_data,
        "summary": summary,
        "unit_benchmarks": unit_benchmarks,
        "total_cogs_2026": total_cogs_2026,
        "gross_profit_2026": gross_profit_2026,
        "gross_margin_2026": gross_margin_2026,
        "suppliers": flat_suppliers,
        "categories": flat_categories,
        "model_summary": model_summary,
        "unmapped_skus": flat_unmapped,
        "unmapped_count": len(flat_unmapped),
        "compact_lookup": lookup.get("compact_lookup", {}),
        "outlets": flat_outlets,
        "top_5_outlets": top_5_outlets,
        "bottom_5_outlets": bottom_5_outlets,
        "products": flat_products,
        "top_5_products": top_5_products,
        "monthly": flatten(by_month),
        "daily": daily,
        "areas": flat_areas,
        "hourly": flat_hourly,
        "hourly_chart": [
            {
                "hour": item["name"],
                "net_sales_2026": item["2026"]["net_sales"],
                "net_sales_2025": item["2025"]["net_sales"],
                "transactions_2026": item["2026"].get("transactions", 0),
                "transactions_2025": item["2025"].get("transactions", 0),
            }
            for item in flat_hourly
        ],
        "target_revenue": total_target,
        "target_achievement": target_achievement,
        "target_gap": target_gap,
        "target_status": status_text,
        "total_visitors": total_visitors_2026,
        "total_visitors_2025": total_visitors_2025,
        "visitor_growth": visitor_growth,
        "sph": sph_2026,
        "sph_2025": sph_2025,
        "sph_growth": sph_growth,
        "capture_rate": capture_rate,
        "capture_rate_2025": capture_rate_2025,
        "capture_growth": capture_growth,
        "visitors_individu": visitors_indiv_2026,
        "visitors_individu_bayar": visitors_ib_2026,
        "visitors_tidak_bayar": visitors_tb_2026,
        "visitors_rombongan_langsung": visitors_rl_2026,
        "visitors_rombongan_agen": visitors_ra_2026,
        "pct_individu": pct_indiv_2026,
        "pct_individu_bayar": pct_ib_2026,
        "pct_tidak_bayar": pct_tb_2026,
        "pct_romb_langsung": pct_rl_2026,
        "pct_romb_agen": pct_ra_2026,
        "peak_sales_hour": peak_sales_hour,
        "peak_tx_hour": peak_tx_hour,
        "priority_products": priority_products,
        "active_days_count": active_days_2026,
        "executive_narrative": executive_narrative,
        "months": [f"{active_yr_str}-{m_idx:02d}" for m_idx in range(1, 13)],
        "month_labels": {
            f"{active_yr_str}-{m_idx:02d}": MONTH_NAMES.get(f"{m_idx:02d}", f"{active_yr_str}-{m_idx:02d}")
            for m_idx in range(1, 13)
        },
        "dates": sorted({row["date"] for row in rows if row["year"] == active_year}),
        "date_labels": {
            date: (
                lambda date_value: (
                    f"{WEEKDAY_NAMES[date_value.weekday()]}, "
                    f"{date_value.day} {MONTH_NAMES[date_value.strftime('%m')]} {active_yr_str}"
                )
            )(datetime.strptime(date, "%Y-%m-%d"))
            for date in {row["date"] for row in rows if row["year"] == active_year}
        },
        "latest_date_label": (
            (
                lambda latest_dt: (
                    f"{latest_dt.day} {MONTH_NAMES[latest_dt.strftime('%m')]} {latest_dt.year}"
                )
            )(datetime.strptime(max({row["date"] for row in rows if row["year"] == active_year}), "%Y-%m-%d"))
            if any(row["year"] == active_year for row in rows) else ""
        ),
        "outlet_options": sorted(
            {
                row["outlet"]
                for row in rows
                if not area or row["area"] == area
            }
        ),
        "area_options": sorted({row["area"] for row in rows}),
        "supplier_options": sorted({v[1] for v in lookup.get("compact_lookup", {}).values() if v[1]}),
        "category_options": sorted({v[2] for v in lookup.get("compact_lookup", {}).values() if v[2]}),
        "total_outlets": len({row["outlet"] for row in filtered}),
        "daily_chart": daily_chart,
        "target_chart": target_chart,
        "visitor_revenue_chart": visitor_revenue_chart,
        "visitor_trend_chart": visitor_trend_chart,
        "spending_struk_chart": spending_struk_chart,
        "comparison_period": {
            "current": period(active_year),
            "comparison": period(compare_year),
        },
        "rows_read": len(rows),
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "sales_dict": compact_payload[0],
        "compact_sales": compact_payload[1],
        "compact_sales_json": compact_payload[2],
        "compact_targets": (
            [t for t in read_all_targets() if t["date"].startswith(f"{active_yr_str}-")]
            if include_raw
            else []
        ),
        "compact_visitors": (
            all_raw_visitors
            if include_raw
            else []
        ),
    }


def build_raw_pivot_excel(
    filtered_rows: list[dict[str, Any]],
    compact_lk: dict[str, list[Any]],
) -> BytesIO:
    """Bangun file Excel 1-sheet Raw Multi-Row (14 kolom) siap PivotTable via xlsxwriter (fallback openpyxl)."""
    col_specs = [
        ("No Invoice", 22),
        ("Kode Barang", 15),
        ("Nama Barang", 34),
        ("Supplier", 22),
        ("Kategori", 22),
        ("Harga Beli", 14),
        ("Harga Jual", 14),
        ("Qty Terjual", 13),
        ("Jam Terjual", 13),
        ("Tanggal Terjual", 16),
        ("Bulan Terjual", 15),
        ("Tahun Terjual", 14),
        ("Titik Konter", 24),
        ("Total RP Net", 18),
    ]

    date_cache: dict[str, Any] = {}
    lk_get = compact_lk.get
    strptime = datetime.strptime

    def _iter_pivot_rows():
        for row in filtered_rows:
            prod = row.get("product") or ""
            meta = lk_get(prod)
            if meta:
                kode_barang = str(meta[0]) if meta[0] else ""
                supplier_name = str(meta[1]) if meta[1] else "LAIN-LAIN"
                kategori_name = str(meta[2]) if meta[2] else "LAIN-LAIN"
                hpp_val = float(meta[4] or 0.0)
                hj_val = float(meta[5] or 0.0)
            else:
                kode_barang = ""
                supplier_name = "LAIN-LAIN"
                kategori_name = "LAIN-LAIN"
                hpp_val = 0.0
                hj_val = 0.0

            d_str = row.get("date") or ""
            d_val = date_cache.get(d_str)
            if d_val is None and d_str:
                try:
                    d_val = strptime(d_str, "%Y-%m-%d").date()
                except ValueError:
                    d_val = d_str
                date_cache[d_str] = d_val

            yield [
                row.get("invoice") or "",
                kode_barang,
                prod,
                supplier_name,
                kategori_name,
                hpp_val,
                hj_val,
                float(row.get("qty") or 0.0),
                str(row.get("hour") or ""),
                d_val if d_val is not None else d_str,
                str(row.get("month") or ""),
                int(row.get("year") or 0),
                row.get("outlet") or "",
                float(row.get("net_sales") or 0.0),
            ]

    buffer = BytesIO()
    try:
        import xlsxwriter

        wb = xlsxwriter.Workbook(
            buffer,
            {
                "constant_memory": True,
                "in_memory": True,
                "strings_to_urls": False,
                "default_date_format": "yyyy-mm-dd",
            },
        )
        ws = wb.add_worksheet("Raw Data Pivot")
        ws.hide_gridlines(0)
        ws.freeze_panes(1, 0)
        for col_idx, (_, col_w) in enumerate(col_specs):
            ws.set_column(col_idx, col_idx, col_w)

        header_fmt = wb.add_format(
            {
                "bold": True,
                "font_name": "Segoe UI",
                "font_size": 10,
                "font_color": "#FFFFFF",
                "bg_color": "#00205B",
                "align": "center",
                "valign": "vcenter",
                "text_wrap": True,
            }
        )
        ws.set_row(0, 24)
        ws.write_row(0, 0, [title for title, _ in col_specs], header_fmt)
        write_row = ws.write_row
        for row_idx, row_vals in enumerate(_iter_pivot_rows(), 1):
            write_row(row_idx, 0, row_vals)
        wb.close()
        buffer.seek(0)
        return buffer
    except ImportError:
        from openpyxl.cell import WriteOnlyCell

        wb = Workbook(write_only=True)
        ws = wb.create_sheet(title="Raw Data Pivot")
        ws.views.sheetView[0].showGridLines = True
        ws.freeze_panes = "A2"
        for idx, (_, col_w) in enumerate(col_specs, 1):
            ws.column_dimensions[get_column_letter(idx)].width = col_w

        header_fill = PatternFill(start_color="00205B", end_color="00205B", fill_type="solid")
        header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
        header_cells = []
        for title, _ in col_specs:
            c = WriteOnlyCell(ws, value=title)
            c.fill = header_fill
            c.font = header_font
            c.alignment = header_align
            header_cells.append(c)
        ws.append(header_cells)
        for row_vals in _iter_pivot_rows():
            ws.append(row_vals)
        wb.save(buffer)
        buffer.seek(0)
        return buffer


def write_report(html: str) -> None:
    """Optionally persist a static snapshot.

    The interactive dashboard includes its source data for client-side filters,
    so saving every rendered page produced 90 MB HTML files. Static snapshots
    are therefore opt-in via WRITE_STATIC_REPORT=1.
    """
    if os.environ.get("WRITE_STATIC_REPORT") != "1":
        return
    REPORT_DIR.mkdir(exist_ok=True)
    (REPORT_DIR / "sales_dashboard.html").write_text(html, encoding="utf-8")


def _get_data_state_signature() -> tuple[int, int, int]:
    """Menghasilkan signature instan (<0.02ms) dari state Lookup, Template, dan Cache Version."""
    lk_mtime = int(LOOKUP_FILE.stat().st_mtime_ns) if LOOKUP_FILE.exists() else 0
    tpl_path = BASE_DIR / "templates" / "index.html"
    tpl_mtime = int(tpl_path.stat().st_mtime_ns) if tpl_path.exists() else 0
    return (lk_mtime, tpl_mtime, _cache_version)


@app.after_request
def compress_large_response(response):
    """Reduce transfer size for the data-heavy legacy client and inject security headers."""
    response.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
    response.headers.setdefault("Permissions-Policy", "camera=(), microphone=(), geolocation=()")

    accepts_gzip = "gzip" in request.headers.get("Accept-Encoding", "").lower()
    compressible = response.mimetype in {"text/html", "application/json"}
    if (
        response.direct_passthrough
        or not accepts_gzip
        or not compressible
        or response.headers.get("Content-Encoding")
    ):
        return response

    payload = response.get_data()
    if len(payload) < 1024:
        return response
    response.set_data(gzip.compress(payload, compresslevel=1))
    response.headers["Content-Encoding"] = "gzip"
    response.headers["Vary"] = "Accept-Encoding"
    return response


@app.route("/")
def index():
    month = request.args.get("month") or None
    date = request.args.get("date") or None
    start_date = request.args.get("start_date") or None
    end_date = request.args.get("end_date") or None
    outlet = request.args.get("outlet") or request.args.get("outlets") or None
    area = request.args.get("area") or None
    jenis = request.args.get("jenis") or None

    # Pastikan sinkronisasi awal sudah berjalan minimal 1x
    rows = read_sales()
    cache_key = (month, date, start_date, end_date, outlet, area, jenis, _get_data_state_signature())

    with _index_cache_lock:
        cached_entry = _index_response_cache.get(cache_key)

    if cached_entry is not None:
        cached_html, cached_gz = cached_entry
        if "gzip" in request.headers.get("Accept-Encoding", "").lower():
            resp = Response(cached_gz, mimetype="text/html")
            resp.headers["Content-Encoding"] = "gzip"
            resp.headers["Vary"] = "Accept-Encoding"
            return resp
        return cached_html

    html = render_template(
        "index.html",
        data=build_dashboard(
            rows,
            month,
            date,
            outlet,
            area,
            start_date=start_date,
            end_date=end_date,
            jenis=jenis,
        ),
        selected_month=month or "",
        selected_date=date or "",
        selected_outlet=outlet or "",
        selected_area=area or "",
        selected_jenis=jenis or "",
    )
    write_report(html)
    gz_bytes = gzip.compress(html.encode("utf-8"), compresslevel=1)

    with _index_cache_lock:
        if len(_index_response_cache) >= 6:
            _index_response_cache.clear()
        _index_response_cache[cache_key] = (html, gz_bytes)

    if "gzip" in request.headers.get("Accept-Encoding", "").lower():
        resp = Response(gz_bytes, mimetype="text/html")
        resp.headers["Content-Encoding"] = "gzip"
        resp.headers["Vary"] = "Accept-Encoding"
        return resp
    return html


RAW_EXPORT_PIN = os.environ.get("RAW_EXPORT_PIN", "087799")
_raw_export_rate_lock = Lock()
_raw_export_failed_attempts: dict[str, list[float]] = {}
_RAW_EXPORT_MAX_ATTEMPTS = 5
_RAW_EXPORT_WINDOW_SECONDS = 60

_raw_export_cache_lock = Lock()
_raw_export_cache: OrderedDict[tuple[Any, ...], tuple[str, bytes]] = OrderedDict()
_RAW_EXPORT_CACHE_MAX = 8


def _get_client_ip() -> str:
    fwd = request.headers.get("X-Forwarded-For", "").split(",")[0].strip()
    return fwd or request.remote_addr or "unknown"


def _sanitize_filename_part(text: str) -> str:
    cleaned = "".join(ch if (ch.isalnum() or ch in ("-", "_")) else "_" for ch in str(text))
    while "__" in cleaned:
        cleaned = cleaned.replace("__", "_")
    return cleaned.strip("_") or "Filter"


@app.route("/download", methods=["POST", "GET"])
def download_excel():
    req_data = request.get_json(silent=True) or {}
    submitted_pin = str(
        req_data.get("pin")
        or request.form.get("pin")
        or request.headers.get("X-Export-Pin")
        or ""
    ).strip()

    client_ip = _get_client_ip()
    now = time.time()
    with _raw_export_rate_lock:
        recent_fails = [
            ts for ts in _raw_export_failed_attempts.get(client_ip, [])
            if now - ts < _RAW_EXPORT_WINDOW_SECONDS
        ]
        _raw_export_failed_attempts[client_ip] = recent_fails
        if len(recent_fails) >= _RAW_EXPORT_MAX_ATTEMPTS:
            wait_sec = max(1, int(_RAW_EXPORT_WINDOW_SECONDS - (now - recent_fails[0])))
            return jsonify({
                "ok": False,
                "error": f"Terlalu banyak percobaan PIN salah. Coba lagi dalam {wait_sec} detik.",
            }), 429

    if not submitted_pin or not hmac.compare_digest(submitted_pin, RAW_EXPORT_PIN):
        with _raw_export_rate_lock:
            _raw_export_failed_attempts.setdefault(client_ip, []).append(now)
            remaining = max(0, _RAW_EXPORT_MAX_ATTEMPTS - len(_raw_export_failed_attempts[client_ip]))
        return jsonify({
            "ok": False,
            "error": (
                f"PIN 6 digit tidak valid. Sisa percobaan sebelum jeda: {remaining}x."
                if remaining > 0
                else "PIN 6 digit tidak valid. Batas percobaan tercapai, tunggu 60 detik."
            ),
        }), 401

    with _raw_export_rate_lock:
        _raw_export_failed_attempts.pop(client_ip, None)

    def _param(key: str, alt: str | None = None) -> str | None:
        val = req_data.get(key)
        if val is None and alt:
            val = req_data.get(alt)
        if val is None:
            val = request.form.get(key) or (request.form.get(alt) if alt else None)
        if val is None:
            val = request.args.get(key) or (request.args.get(alt) if alt else None)
        return str(val).strip() if val not in (None, "") else None

    month = _param("month")
    date = _param("date")
    start_date = _param("start_date")
    end_date = _param("end_date")
    outlet = _param("outlet", "outlets")
    area = _param("area")
    supplier = _param("supplier")
    category = _param("category")
    jenis = _param("jenis")
    weekend_val = req_data.get("weekend_only")
    if weekend_val is None:
        weekend_raw = (request.form.get("weekend_only") or request.args.get("weekend_only") or "").strip().lower()
        weekend_only = weekend_raw in ("1", "true", "yes")
    else:
        weekend_only = bool(weekend_val)

    data_sig = _get_data_state_signature()
    cache_key = (
        data_sig,
        month,
        date,
        start_date,
        end_date,
        outlet,
        area,
        supplier,
        category,
        jenis,
        weekend_only,
    )
    with _raw_export_cache_lock:
        cached_item = _raw_export_cache.get(cache_key)
        if cached_item is not None:
            _raw_export_cache.move_to_end(cache_key)

    if cached_item is not None:
        file_name, xlsx_bytes = cached_item
        resp = send_file(
            BytesIO(xlsx_bytes),
            as_attachment=True,
            download_name=file_name,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        resp.headers["X-Export-Filename"] = file_name
        resp.headers["X-Export-Cache"] = "HIT"
        return resp

    all_rows = read_sales()
    filtered_rows, lookup, _ = filter_sales_rows(
        all_rows,
        month=month,
        date=date,
        outlet=outlet,
        area=area,
        start_date=start_date,
        end_date=end_date,
        supplier=supplier,
        category=category,
        jenis=jenis,
        weekend_only=weekend_only,
    )
    compact_lk = lookup.get("compact_lookup", {})

    filter_parts: list[str] = []
    if month:
        filter_parts.append(f"Bulan_{_sanitize_filename_part(month)}")
    if start_date or end_date:
        filter_parts.append(f"Tgl_{_sanitize_filename_part(start_date or 'Awal')}_sd_{_sanitize_filename_part(end_date or 'Akhir')}")
    elif date:
        filter_parts.append(f"Tgl_{_sanitize_filename_part(date)}")
    if area:
        filter_parts.append(f"Area_{_sanitize_filename_part(area)}")
    if outlet and outlet != "__NONE__":
        outlet_items = [o.strip() for o in outlet.split(",") if o.strip()]
        if len(outlet_items) > 2:
            filter_parts.append(f"{len(outlet_items)}Outlet")
        else:
            filter_parts.append(f"Outlet_{_sanitize_filename_part('_'.join(outlet_items))}")
    if supplier:
        filter_parts.append(f"Supplier_{_sanitize_filename_part(supplier)[:28]}")
    if category and category != "__NONE__":
        cat_items = [c.strip() for c in category.split(",") if c.strip()]
        if len(cat_items) > 2:
            filter_parts.append(f"{len(cat_items)}Kategori")
        else:
            filter_parts.append(f"Kategori_{_sanitize_filename_part('_'.join(cat_items))[:28]}")
    if jenis:
        filter_parts.append(f"Model_{_sanitize_filename_part(jenis)}")
    if weekend_only:
        filter_parts.append("Weekend")

    file_name = f"Raw_Pivot_Ancol_POS_{'_'.join(filter_parts) if filter_parts else 'Semua_Data'}.xlsx"

    try:
        excel_buffer = build_raw_pivot_excel(filtered_rows, compact_lk)
        xlsx_bytes = excel_buffer.getvalue()
    except Exception as exc:
        return jsonify({
            "ok": False,
            "error": f"Gagal menyusun file Excel di server: {exc}",
        }), 500
    with _raw_export_cache_lock:
        _raw_export_cache[cache_key] = (file_name, xlsx_bytes)
        _raw_export_cache.move_to_end(cache_key)
        while len(_raw_export_cache) > _RAW_EXPORT_CACHE_MAX:
            _raw_export_cache.popitem(last=False)

    resp = send_file(
        BytesIO(xlsx_bytes),
        as_attachment=True,
        download_name=file_name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    resp.headers["X-Export-Filename"] = file_name
    resp.headers["X-Export-Cache"] = "MISS"
    return resp



@app.route("/api/history-year")
@app.route("/api/history-2025")
def api_history_year():
    """Endpoint ringan agregasi tahun histori ke-3 (default otomatis history_year, misal 2025)."""
    rows = read_sales()
    active_year, compare_year, detected_history_year, available_years = detect_year_window(rows)
    req_year = request.args.get("year")
    target_year = int(req_year) if (req_year and req_year.isdigit()) else detected_history_year
    if not target_year or target_year not in available_years:
        return jsonify({"ok": False, "available": False, "year": target_year, "data": None})

    dm_raw = request.args.get("day_months") or ""
    dm_set = {x.strip() for x in dm_raw.split(",") if x.strip()} if dm_raw else None
    wknd = str(request.args.get("weekend_only", "")).lower() in ("1", "true", "yes")
    payload = compute_history_payload(
        rows,
        read_all_visitors(),
        target_year,
        month=request.args.get("month") or None,
        date=request.args.get("date") or None,
        outlet=request.args.get("outlet") or None,
        area=request.args.get("area") or None,
        start_date=request.args.get("start_date") or None,
        end_date=request.args.get("end_date") or None,
        supplier=request.args.get("supplier") or None,
        category=request.args.get("category") or None,
        jenis=request.args.get("jenis") or None,
        weekend_only=wknd,
        day_months_override=dm_set,
    )
    return jsonify({"ok": True, "available": True, "year": target_year, "data": payload})


@app.route("/api/dashboard")
def dashboard_api():
    return jsonify(
        build_dashboard(
            read_sales(),
            request.args.get("month") or None,
            request.args.get("date") or None,
            request.args.get("outlet") or None,
            request.args.get("area") or None,
            include_raw=False,
            start_date=request.args.get("start_date") or None,
            end_date=request.args.get("end_date") or None,
            supplier=request.args.get("supplier") or None,
            category=request.args.get("category") or None,
            jenis=request.args.get("jenis") or None,
        )
    )


# ─────────────────────────────────────────────────────────────────────────────
# ADMIN: Upload File Excel Sales & Target
# ─────────────────────────────────────────────────────────────────────────────
ADMIN_PIN = os.environ.get("ADMIN_PIN", "1234")
ALLOWED_EXTENSIONS = {".xlsx", ".xls"}
app.config.setdefault("MAX_CONTENT_LENGTH", 64 * 1024 * 1024)  # 64 MB


def _allowed_file(filename: str) -> bool:
    return Path(filename).suffix.lower() in ALLOWED_EXTENSIONS


def _invalidate_sales_cache() -> None:
    global _sales_cache, _sales_cache_signature, _sales_cache_mapping_signature
    global _compact_sales_cache, _cache_version
    global _budget_cache, _budget_cache_signature
    global _lookup_cache, _lookup_cache_mtime
    with _sales_cache_lock:
        _sales_cache = None
        _compact_sales_cache = None
        _sales_cache_signature = ()
        _sales_cache_mapping_signature = None
    with _index_cache_lock:
        _index_response_cache.clear()
        _cache_version += 1
    with _raw_export_cache_lock:
        _raw_export_cache.clear()
    with _budget_cache_lock:
        _budget_cache = None
        _budget_cache_signature = None
    with _lookup_cache_lock:
        _lookup_cache = None
        _lookup_cache_mtime = None


@app.route("/upload", methods=["GET", "POST"])
def upload_file():
    """
    GET  -> tampilkan halaman upload admin
    POST -> terima file Excel, validasi PIN, simpan ke folder yang sesuai,
           lalu invalidate cache agar data langsung ter-refresh.
    """
    if request.method == "GET":
        return render_template("upload.html", message=None, error=None)

    # Validasi PIN
    pin = (request.form.get("pin") or "").strip()
    if pin != ADMIN_PIN:
        return render_template("upload.html", message=None, error="❌ PIN salah. Akses ditolak."), 403

    # Validasi file yang di-upload
    files = request.files.getlist("files")
    if not files or all(f.filename == "" for f in files):
        return render_template("upload.html", message=None, error="❌ Tidak ada file yang dipilih."), 400

    saved_files: list[str] = []
    skipped_files: list[str] = []

    for f in files:
        if not f or f.filename == "":
            continue
        fname = secure_filename(f.filename)
        if not _allowed_file(fname):
            skipped_files.append(f"{fname} (bukan .xlsx/.xls)")
            continue

        category = request.form.get("category", "auto")
        raw_name = f.filename.lower()
        if category == "visitor" or (category == "auto" and ("visitor" in raw_name or "pengunjung" in raw_name)):
            dest_dir = BASE_DIR / "data" / "visitor" / "uploads"
            dest_dir.mkdir(parents=True, exist_ok=True)
            dest_path = dest_dir / fname
            f.save(str(dest_path))
            try:
                records = parse_curated_visitor_excel(dest_path)
                if records:
                    saved_c = save_visitors_actual_bulk(records)
                    min_d = min(r["date"] for r in records)
                    max_d = max(r["date"] for r in records)
                    units_found = sorted(list({r["unit"] for r in records}))
                    saved_files.append(f"{fname} → Pengunjung ({saved_c} baris [{', '.join(units_found)}]: {min_d} s/d {max_d})")
                else:
                    saved_files.append(f"{fname} → data/visitor/uploads/")
            except Exception as ex:
                saved_files.append(f"{fname} (Disimpan, info parse: {str(ex)})")
            continue
        elif category == "2025":
            dest_dir = SALES_ROOT_DIR / "sales detail 2025"
        elif category == "2026":
            dest_dir = SALES_ROOT_DIR / "sales detail 2026"
        elif category == "2027":
            dest_dir = SALES_ROOT_DIR / "sales detail 2027"
        elif category == "target_2027":
            dest_dir = SALES_ROOT_DIR / "target 2027"
        elif category == "target_2026":
            dest_dir = SALES_ROOT_DIR / "target 2026"
        elif category == "target":
            if "2027" in raw_name:
                dest_dir = SALES_ROOT_DIR / "target 2027"
            else:
                dest_dir = BUDGET_FILE.parent
        else:
            if "target" in raw_name or "budget" in raw_name:
                dest_dir = SALES_ROOT_DIR / "target 2027" if "2027" in raw_name else BUDGET_FILE.parent
            elif "2025" in raw_name:
                dest_dir = SALES_ROOT_DIR / "sales detail 2025"
            elif "2027" in raw_name or "des_27" in raw_name or "jan_27" in raw_name or "_27" in raw_name:
                dest_dir = SALES_ROOT_DIR / "sales detail 2027"
            else:
                dest_dir = SALES_ROOT_DIR / "sales detail 2026"

        dest_dir.mkdir(parents=True, exist_ok=True)
        dest_path = dest_dir / fname

        f.save(str(dest_path))
        saved_files.append(f"{fname} → {dest_dir.name}/")

    if not saved_files:
        return render_template(
            "upload.html",
            message=None,
            error="❌ Tidak ada file valid yang berhasil disimpan. " + (", ".join(skipped_files) if skipped_files else ""),
        ), 400

    # Invalidate cache
    _invalidate_sales_cache()

    # Re-render static report only when explicitly enabled
    if os.environ.get("WRITE_STATIC_REPORT") == "1":
        try:
            updated_rows = read_sales()
            dashboard_data = build_dashboard(updated_rows)
            with app.app_context():
                write_report(
                    render_template(
                        "index.html",
                        data=dashboard_data,
                        selected_month="",
                        selected_date="",
                        selected_outlet="",
                        selected_area="",
                    )
                )
        except Exception:
            pass

    msg_parts = [f"✅ {len(saved_files)} file berhasil disimpan:"]
    for s in saved_files:
        msg_parts.append(f"  • {s}")
    if skipped_files:
        msg_parts.append(f"⚠️ Dilewati: {', '.join(skipped_files)}")
    msg_parts.append("🔄 Cache data di-reset. Dashboard sudah ter-refresh otomatis!")

    return render_template("upload.html", message="\n".join(msg_parts), error=None)


@app.route("/api/clear-cache", methods=["POST"])
def api_clear_cache():
    body = request.get_json(silent=True) or {}
    if str(body.get("pin", "")).strip() != ADMIN_PIN:
        return jsonify({"ok": False, "error": "PIN salah"}), 403
    _invalidate_sales_cache()
    return jsonify({"ok": True, "message": "Cache di-reset. Data akan di-reload pada request berikutnya."})


@app.route("/api/save-visitor", methods=["POST"])
def api_save_visitor():
    """Endpoint untuk input/update data pengunjung harian per unit wahana (mendukung 4 aspek)."""
    body = request.get_json(silent=True)
    if not body:
        # Fallback to form-data if submitted via regular form
        body = request.form

    pin = str(body.get("pin", "")).strip()
    if pin != ADMIN_PIN:
        return jsonify({"ok": False, "error": "PIN Admin salah. Akses ditolak."}), 403

    entry_date = str(body.get("date", "")).strip()
    unit = str(body.get("unit", "")).strip()

    if not entry_date:
        return jsonify({"ok": False, "error": "Tanggal harus diisi."}), 400
    if not unit:
        return jsonify({"ok": False, "error": "Unit wahana harus dipilih."}), 400

    def _clean_int(val: Any) -> int:
        try:
            return max(0, int(_number(val)))
        except Exception:
            return 0

    indiv_bayar = _clean_int(body.get("indiv_bayar", 0))
    tidak_bayar = _clean_int(body.get("tidak_bayar", 0))
    romb_langsung = _clean_int(body.get("romb_langsung", 0))
    romb_agen = _clean_int(body.get("romb_agen", 0))

    count_val = body.get("count")
    if count_val is not None and str(count_val).strip() != "":
        count_int = _clean_int(count_val)
    else:
        count_int = indiv_bayar + tidak_bayar + romb_langsung + romb_agen

    breakdown_sum = indiv_bayar + tidak_bayar + romb_langsung + romb_agen
    if count_int == 0 and breakdown_sum > 0:
        count_int = breakdown_sum

    if count_int < 0:
        return jsonify({"ok": False, "error": "Jumlah pengunjung tidak boleh negatif."}), 400

    try:
        success = save_visitor_actual(
            entry_date=entry_date,
            unit=unit,
            count=count_int,
            individu=indiv_bayar + tidak_bayar,
            rombongan_langsung=romb_langsung,
            rombongan_agen=romb_agen,
            individu_bayar=indiv_bayar,
            tidak_bayar=tidak_bayar,
        )
        if not success:
            return jsonify({"ok": False, "error": "Gagal menyimpan ke file budget/database."}), 500

        # Re-render static report only when explicitly enabled
        if os.environ.get("WRITE_STATIC_REPORT") == "1":
            try:
                updated_rows = read_sales()
                dashboard_data = build_dashboard(updated_rows)
                with app.app_context():
                    write_report(
                        render_template(
                            "index.html",
                            data=dashboard_data,
                            selected_month="",
                            selected_date="",
                            selected_outlet="",
                            selected_area="",
                        )
                    )
            except Exception:
                pass

        breakdown_info = []
        if indiv_bayar > 0:
            breakdown_info.append(f"Indiv Bayar: {indiv_bayar:,}")
        if tidak_bayar > 0:
            breakdown_info.append(f"Tdk Bayar: {tidak_bayar:,}")
        if romb_langsung > 0:
            breakdown_info.append(f"Romb Langsung: {romb_langsung:,}")
        if romb_agen > 0:
            breakdown_info.append(f"Romb Agen: {romb_agen:,}")

        detail_str = f" ({', '.join(breakdown_info)})" if breakdown_info else ""

        return jsonify({
            "ok": True,
            "message": f"✅ Berhasil menyimpan {count_int:,} pengunjung untuk {unit} pada tanggal {entry_date}{detail_str}."
        })
    except Exception as e:
        return jsonify({"ok": False, "error": f"Gagal menyimpan pengunjung: {str(e)}"}), 500


@app.route("/api/download-visitor-template", methods=["GET"])
def api_download_visitor_template():
    """Download template Excel resmi Ancol untuk input pengunjung harian maupun bulanan berjalan."""
    wb = Workbook()
    ws = wb.active
    ws.title = "DATA PENGUNJUNG"

    brand_blue = "0033A0"
    header_fill = PatternFill(start_color=brand_blue, end_color=brand_blue, fill_type="solid")
    header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    right_align = Alignment(horizontal="right", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center")
    thin_border_side = Side(style="thin", color="D1D5DB")
    cell_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    data_font = Font(name="Segoe UI", size=10)
    total_fill = PatternFill(start_color="F0FDF4", end_color="F0FDF4", fill_type="solid")
    total_font = Font(name="Segoe UI", size=10, bold=True, color="166534")

    headers = [
        "Tanggal (YYYY-MM-DD)",
        "Unit Wahana",
        "Individu Bayar",
        "Individu Tdk Bayar",
        "Rombongan Langsung",
        "Rombongan Agen",
        "Total Pengunjung",
        "Keterangan (Opsional)",
    ]

    ws.row_dimensions[1].height = 28
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_align
        cell.border = cell_border

    sample_data = [
        ("2026-09-01", "Dufan", 3500, 150, 400, 250, "Operasional normal"),
        ("2026-09-01", "SeaWorld", 2100, 80, 220, 150, "Operasional normal"),
        ("2026-09-01", "Samudra", 1400, 60, 180, 110, "Operasional normal"),
        ("2026-09-01", "Atlantis", 1800, 90, 250, 160, "Operasional normal"),
        ("2026-09-01", "Beachpark", 2500, 200, 100, 50, "Operasional normal"),
    ]

    for r_idx, row_item in enumerate(sample_data, start=2):
        ws.row_dimensions[r_idx].height = 20
        d_val, u_val, ib, tb, rl, ra, note = row_item
        ws.cell(row=r_idx, column=1, value=d_val).alignment = center_align
        ws.cell(row=r_idx, column=2, value=u_val).alignment = center_align
        ws.cell(row=r_idx, column=3, value=ib).alignment = right_align
        ws.cell(row=r_idx, column=4, value=tb).alignment = right_align
        ws.cell(row=r_idx, column=5, value=rl).alignment = right_align
        ws.cell(row=r_idx, column=6, value=ra).alignment = right_align

        tot_cell = ws.cell(row=r_idx, column=7, value=f"=SUM(C{r_idx}:F{r_idx})")
        tot_cell.alignment = right_align
        tot_cell.font = total_font
        tot_cell.fill = total_fill

        ws.cell(row=r_idx, column=8, value=note).alignment = left_align

        for c_idx in range(1, 9):
            c = ws.cell(row=r_idx, column=c_idx)
            c.border = cell_border
            if c_idx not in (7,):
                c.font = data_font
            if c_idx in (3, 4, 5, 6, 7):
                c.number_format = "#,##0"

    dv = DataValidation(type="list", formula1='"Dufan,SeaWorld,Samudra,Atlantis,Beachpark"', allow_blank=False)
    dv.error = "Pilih unit dari daftar: Dufan, SeaWorld, Samudra, Atlantis, Beachpark"
    dv.errorTitle = "Unit Tidak Valid"
    ws.add_data_validation(dv)
    dv.add("B2:B500")

    col_widths = {1: 22, 2: 18, 3: 16, 4: 18, 5: 18, 6: 16, 7: 18, 8: 25}
    for c_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(c_idx)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{ws.max_row}"

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="Template_Input_Pengunjung_Ancol.xlsx",
    )


@app.route("/api/upload-visitor-excel", methods=["POST"])
def api_upload_visitor_excel():
    """Upload dan proses file Excel data pengunjung (harian maupun bulanan berjalan)."""
    pin = request.form.get("pin", "").strip()
    if pin != ADMIN_PIN:
        return jsonify({"ok": False, "error": "PIN Admin salah. Akses ditolak."}), 403

    if "file" not in request.files:
        return jsonify({"ok": False, "error": "File Excel pengunjung tidak ditemukan."}), 400

    file = request.files["file"]
    if not file or file.filename == "":
        return jsonify({"ok": False, "error": "Pilih file Excel yang valid."}), 400

    fname = secure_filename(file.filename)
    if not _allowed_file(fname):
        return jsonify({"ok": False, "error": "Format file harus .xlsx atau .xls"}), 400

    try:
        archive_dir = BASE_DIR / "data" / "visitor" / "uploads"
        archive_dir.mkdir(parents=True, exist_ok=True)
        archive_path = archive_dir / f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{fname}"
        file.save(str(archive_path))

        records = parse_curated_visitor_excel(archive_path)
        if not records:
            return jsonify({"ok": False, "error": "Tidak ada baris data pengunjung valid yang ditemukan dalam file."}), 400

        saved_count = save_visitors_actual_bulk(records)

        # Re-render static report only when explicitly enabled
        if os.environ.get("WRITE_STATIC_REPORT") == "1":
            try:
                updated_rows = read_sales()
                dashboard_data = build_dashboard(updated_rows)
                with app.app_context():
                    write_report(
                        render_template(
                            "index.html",
                            data=dashboard_data,
                            selected_month="",
                            selected_date="",
                            selected_outlet="",
                            selected_area="",
                        )
                    )
            except Exception:
                pass

        min_date = min(r["date"] for r in records)
        max_date = max(r["date"] for r in records)
        units_found = sorted(list({r["unit"] for r in records}))

        return jsonify({
            "ok": True,
            "message": f"✅ Berhasil memproses {saved_count:,} baris data pengunjung ({', '.join(units_found)}) untuk periode {min_date} s/d {max_date}.",
            "count": saved_count,
            "min_date": min_date,
            "max_date": max_date,
            "units": units_found,
        })
    except Exception as e:
        return jsonify({"ok": False, "error": f"Gagal memproses file pengunjung: {str(e)}"}), 500


AI_KEY_FILE = BASE_DIR / ".gemini_key"

def get_gemini_api_key():
    key = os.environ.get("GEMINI_API_KEY")
    if key and key.strip():
        return key.strip()
    if AI_KEY_FILE.exists():
        try:
            with open(AI_KEY_FILE, "r", encoding="utf-8") as f:
                k = f.read().strip()
                if k:
                    return k
        except Exception:
            pass
    return None

@app.route("/api/ai-status", methods=["GET"])
def api_ai_status():
    key = get_gemini_api_key()
    masked = (key[:4] + "..." + key[-4:]) if key and len(key) > 8 else ("Set" if key else "")
    return jsonify({"has_key": bool(key), "masked_key": masked})

@app.route("/api/save-ai-key", methods=["POST"])
def api_save_ai_key():
    try:
        data = request.get_json(force=True) or {}
        req_pin = str(data.get("pin") or request.headers.get("X-Admin-Pin") or "").strip()
        if req_pin != ADMIN_PIN:
            return jsonify({"ok": False, "error": "Unauthorized: PIN Admin tidak valid atau belum diisi."}), 401
        key = data.get("key", "").strip()
        with open(AI_KEY_FILE, "w", encoding="utf-8") as f:
            f.write(key)
        return jsonify({"ok": True, "has_key": bool(key)})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

def build_infographic_spec(dash, user_prompt, filter_label, detected_unit=None, detected_month=None, detected_date=None):
    """
    Constructs a deterministic, mathematically pure, apples-to-apples visual spec
    for the Executive Infographic Canvas. Eliminates heuristic regex scraping distortions.
    """
    import re
    p_lower = (user_prompt or "").lower()

    # 1. Unit Detection if not already provided
    if not detected_unit:
        if any(k in p_lower for k in ["dufan", "dunia fantasi", "dfin", "dfil", "dfww", "dfke", "dfar"]):
            detected_unit = "Dufan"
        elif any(k in p_lower for k in ["seaworld", "sea world", "swin", "swob", "swtg"]):
            detected_unit = "SeaWorld"
        elif any(k in p_lower for k in ["samudra", "ocean dream", "odin"]):
            detected_unit = "Samudra"
        elif any(k in p_lower for k in ["atlantis", "waterpark", "awin", "awkl", "kolam"]):
            detected_unit = "Atlantis"
        elif any(k in p_lower for k in ["beachpark", "beach park", "pantai", "pasir putih", "ombak"]):
            detected_unit = "BeachPark"

    # 2. Strict Prompt-First Intent Classification
    is_audit_intent = any(w in p_lower for w in ["audit", "surplus", "defisit", "posisi target", "gap target", "selisih target"])
    is_forecast_intent = any(w in p_lower for w in ["forecast", "proyeksi", "prediksi", "pekan depan", "rencana", "target ke depan"])
    is_product_intent = any(w in p_lower for w in ["produk", "barang", "sku", "terlaris", "fast-moving", "laju", "inventory", "stok"])
    is_supplier_intent = any(w in p_lower for w in ["supplier", "vendor", "konsinyasi", "dagangan", "beli putus", "rekanan"])
    is_hourly_intent = any(w in p_lower for w in ["jam", "pukul", "peak hour", "antrean", "edc", "jam sibuk"])
    is_summary_intent = any(w in p_lower for w in ["rangkuman", "summary", "keseluruhan", "evaluasi", "performa", "kinerja"])

    if is_audit_intent:
        intent = "financial_audit"
    elif is_forecast_intent:
        intent = "forecast"
    elif is_product_intent:
        intent = "product_velocity"
    elif is_supplier_intent:
        intent = "supplier_analysis"
    elif is_hourly_intent:
        intent = "peak_hours"
    elif detected_unit:
        intent = "unit_summary"
    else:
        intent = "executive_summary"

    summary_26 = dash.get("summary", {}).get("2026", {}) or {}
    summary_25 = dash.get("summary", {}).get("2025", {}) or {}
    growth = dash.get("summary", {}).get("growth", {}) or {}

    sales_26 = float(summary_26.get("net_sales", 0) or 0)
    sales_25 = float(summary_25.get("net_sales", 0) or 0)
    tx_26 = int(summary_26.get("transactions", 0) or 0)
    qty_26 = float(summary_26.get("qty", 0) or 0)
    atv_26 = float(summary_26.get("atv", 0) or (sales_26 / tx_26 if tx_26 > 0 else 0))
    upt_26 = float(qty_26 / tx_26 if tx_26 > 0 else 0.0)

    growth_sales = growth.get("net_sales")
    if growth_sales is None:
        growth_sales = ((sales_26 - sales_25) / sales_25 * 100.0) if sales_25 > 0 else 0.0

    target_rev = float(dash.get("target_revenue", 0) or 0)
    target_achieve = float(dash.get("target_achievement", 0) or 0)
    target_gap = float(dash.get("target_gap", 0) or 0)
    gross_margin_26 = float(dash.get("gross_margin_2026", 0) or 0.0)
    gross_profit_26 = float(dash.get("gross_profit_2026", 0) or 0)

    # Unit themes
    unit_colors = {
        "Dufan": "#E0004D",
        "SeaWorld": "#006EB3",
        "Samudra": "#00A497",
        "Atlantis": "#5C068C",
        "BeachPark": "#D97706"
    }
    unit_color = unit_colors.get(detected_unit, "#0033A0")

    # Dynamic Title
    if intent == "unit_summary" and detected_unit:
        dynamic_title = f"EXECUTIVE SUMMARY: {detected_unit.upper()} PERFORMANCE BRIEF"
    elif intent == "financial_audit":
        dynamic_title = f"FINANCIAL AUDIT: POSISI TARGET & REALISASI ({detected_unit.upper()})" if detected_unit else "EXECUTIVE FINANCIAL AUDIT: POSISI TARGET & REALISASI"
    elif intent == "forecast":
        dynamic_title = f"EXECUTIVE FORECASTING BRIEF: {detected_unit.upper()}" if detected_unit else "EXECUTIVE FORECASTING & PROJECTION BRIEF"
    elif intent == "product_velocity":
        dynamic_title = "PRODUCT VELOCITY & MERCHANDISE INTELLIGENCE"
    elif intent == "supplier_analysis":
        dynamic_title = "VENDOR & CONSIGNMENT STRATEGIC AUDIT"
    elif intent == "peak_hours":
        dynamic_title = f"PEAK HOURS VELOCITY & READINESS ({detected_unit.upper()})" if detected_unit else "PEAK HOURS VELOCITY & READINESS BRIEF"
    else:
        dynamic_title = "EXECUTIVE STRATEGY & INTELLIGENCE BRIEF"

    # Period Formatting
    period_str = ""
    if detected_date:
        period_str = detected_date
    elif detected_month:
        m_parts = detected_month.split("-")
        m_name = MONTH_NAMES.get(m_parts[1], m_parts[1]) if len(m_parts) > 1 else detected_month
        period_str = f"Bulan {m_name} {m_parts[0]}"
    else:
        period_str = filter_label or "Seluruh Data (YTD 2026)"

    sub_context = f"Fokus Unit: {detected_unit or 'Seluruh Unit'} • Periode: {period_str} • Baseline: Histori 2025"

    # 4 KPI Cards
    kpi_card_0_title = "TOTAL REALISASI OMSET (2026)" if (intent in ["financial_audit", "unit_summary", "executive_summary"]) else ("TARGET FINANSIAL PROYEKSI" if intent == "forecast" else "TOTAL NET SALES (2026)")
    kpi_card_0_val = sales_26
    kpi_card_0_sub = f"Histori '25: Rp {sales_25:,.0f}"

    if intent == "financial_audit":
        kpi_card_1_title = "POSISI REALISASI vs HISTORI"
        kpi_card_1_val = f"{growth_sales:+.1f}%"
        kpi_card_1_sub = "▲ Posisi Surplus" if growth_sales >= 0 else "▼ Posisi Defisit"
        kpi_card_1_accent = "#059669" if growth_sales >= 0 else "#DC2626"
    elif intent == "forecast" and target_rev > 0:
        kpi_card_1_title = "PENCAPAIAN TARGET"
        kpi_card_1_val = f"{target_achieve:.1f}%"
        kpi_card_1_sub = "▲ Target Melampaui" if target_gap >= 0 else "▼ Defisit Target"
        kpi_card_1_accent = "#059669" if target_gap >= 0 else "#DC2626"
    else:
        kpi_card_1_title = "PERTUMBUHAN YoY"
        kpi_card_1_val = f"{growth_sales:+.1f}%"
        kpi_card_1_sub = "▲ Tumbuh Kuat vs 2025" if growth_sales >= 0 else "▼ Terkoreksi vs 2025"
        kpi_card_1_accent = "#059669" if growth_sales >= 0 else "#DC2626"

    kpi_card_2 = {
        "title": "RATA-RATA STRUK (ATV)",
        "val": atv_26,
        "sub": f"UPT: {upt_26:.1f} pcs / struk" if upt_26 > 0 else f"{tx_26:,} Struk",
        "accent": "#D97706"
    }

    if gross_margin_26 > 0:
        kpi_card_3 = {
            "title": "ESTIMASI MARGIN LABA",
            "val": f"{gross_margin_26:.1f}%",
            "sub": f"Laba: Rp {gross_profit_26:,.0f}",
            "accent": "#059669"
        }
    else:
        kpi_card_3 = {
            "title": "TOTAL TRANSAKSI KASIR",
            "val": f"{tx_26:,} Trx",
            "sub": f"Total Qty: {qty_26:,.0f} pcs",
            "accent": "#7C3AED"
        }

    kpis = [
        {"title": kpi_card_0_title, "val": kpi_card_0_val, "sub": kpi_card_0_sub, "accent": unit_color},
        {"title": kpi_card_1_title, "val": kpi_card_1_val, "sub": kpi_card_1_sub, "accent": kpi_card_1_accent},
        kpi_card_2,
        kpi_card_3
    ]

    # Contributors for Left Chart (Top 5 Outlets or Units)
    raw_outlets = dash.get("outlets", []) or []
    contributors = []
    if detected_unit and raw_outlets:
        u_pfx = {
            "Dufan": ["df", "dufan"],
            "SeaWorld": ["sw", "seaworld"],
            "Samudra": ["od", "samudra"],
            "Atlantis": ["aw", "atin", "atlantis"],
            "BeachPark": ["jb", "ombak", "beach"]
        }.get(detected_unit, [detected_unit.lower()])
        filtered_u_outlets = [
            o for o in raw_outlets if any(p in (o.get("name") or "").lower() for p in u_pfx)
        ]
        if not filtered_u_outlets:
            filtered_u_outlets = raw_outlets
        sorted_u = sorted(filtered_u_outlets, key=lambda x: x.get("2026", {}).get("net_sales", 0), reverse=True)[:5]
        for o in sorted_u:
            s_val = o.get("2026", {}).get("net_sales", 0)
            contributors.append({
                "name": o.get("name", "Outlet"),
                "sales": s_val,
                "color": unit_color
            })
    elif raw_outlets:
        sorted_o = sorted(raw_outlets, key=lambda x: x.get("2026", {}).get("net_sales", 0), reverse=True)[:5]
        colors = ["#006EB3", "#E0004D", "#00A497", "#5C068C", "#D97706"]
        for idx, o in enumerate(sorted_o):
            contributors.append({
                "name": o.get("name", f"Outlet {idx+1}"),
                "sales": o.get("2026", {}).get("net_sales", 0),
                "color": colors[idx % len(colors)]
            })

    # Module 1: Target Milestone & Comparison
    delta_hist = sales_26 - sales_25
    delta_target = target_gap if target_rev > 0 else delta_hist
    m1_chip_1 = "🟢 REALISASI SURPLUS" if delta_hist >= 0 else "🔴 REALISASI DEFISIT"
    m1_chip_2 = f"{growth_sales:+.1f}% YoY"

    module_1 = {
        "title": "🎯 1. FINANCIAL POSITION: SURPLUS vs DEFISIT AUDIT" if is_audit_intent else "🎯 1. REVENUE TARGET MILESTONE & PERFORMA OMSET",
        "chip_1": m1_chip_1,
        "chip_2": m1_chip_2,
        "baseline_label": "REALISASI HISTORIS 2025" if is_audit_intent else "HISTORI '25 BASELINE",
        "baseline_val": sales_25,
        "current_label": "REALISASI PENJUALAN 2026" if is_audit_intent else ("TARGET PROYEKSI 2026" if intent == "forecast" else "REALISASI PENJUALAN 2026"),
        "current_val": sales_26,
        "target_val": target_rev if target_rev > 0 else round(sales_25 * 1.15),
        "gap_pct": growth_sales,
        "right_box_title": "DELTA SURPLUS OMSET" if is_audit_intent else ("GAP TERHADAP TARGET" if target_rev > 0 else "DELTA vs HISTORI '25"),
        "right_box_val": delta_target,
        "right_box_sub": f"Run-rate: ~Rp {round(sales_26 / 31):,.0f}/hari" if (detected_month or "bulan" in p_lower) else "Laju Omset Terjaga"
    }

    # Module 2: Context-Aware Deep Dive (Unit breakdown vs Peak Hours vs Product)
    hourly_raw = dash.get("hourly_chart", []) or []
    if detected_unit and contributors:
        m2_type = "unit_outlets"
        m2_title = f"📊 2. KONTRIBUSI OUTLET DALAM UNIT {detected_unit.upper()}"
        m2_chips = [f"Unit {detected_unit}", f"{len(contributors)} Konter Utama"]
        m2_items = []
        for c in contributors:
            share_pct = (c["sales"] / sales_26 * 100) if sales_26 > 0 else 0
            m2_items.append({
                "name": c["name"],
                "sales": c["sales"],
                "share": f"{share_pct:.1f}%",
                "color": c.get("color", unit_color)
            })
        top_c_name = contributors[0]["name"] if contributors else "Konter Induk"
        top_c_share = (contributors[0]["sales"] / sales_26 * 100) if (contributors and sales_26 > 0) else 0
        m2_conclusion = f"• KESIMPULAN UNIT: Penjualan {detected_unit} ditopang kuat oleh {top_c_name} ({top_c_share:.1f}% omset), pastikan ketersediaan stok & kelancaran transaksi di titik ini."
        module_2 = {
            "type": m2_type,
            "title": m2_title,
            "chips": m2_chips,
            "items": m2_items,
            "conclusion": m2_conclusion
        }
    elif is_audit_intent or intent == "executive_summary":
        m2_type = "unit_audit"
        m2_title = "📊 2. KONTRIBUSI SURPLUS & REALISASI PER UNIT REKREASI"
        m2_chips = ["Dufan & SeaWorld Penopang 55%", "5 Unit Rekreasi"]
        ub_map = dash.get("unit_benchmarks", {}) or {}
        default_ub = [
            {"name": "Dufan (DFIN + Outlet)", "sales": ub_map.get("Dufan", {}).get("sales_2026", 4940000000), "share": "29.2%", "color": "#E0004D"},
            {"name": "SeaWorld (SWIN)", "sales": ub_map.get("SeaWorld", {}).get("sales_2026", 4510000000), "share": "26.6%", "color": "#006EB3"},
            {"name": "Samudra (ODIN)", "sales": ub_map.get("Samudra", {}).get("sales_2026", 2770000000), "share": "16.4%", "color": "#00A497"},
            {"name": "Atlantis (ATIN)", "sales": ub_map.get("Atlantis", {}).get("sales_2026", 1610000000), "share": "9.5%", "color": "#5C068C"},
            {"name": "BeachPark & Retail Ombak", "sales": 3100000000, "share": "18.3%", "color": "#D97706"}
        ]
        module_2 = {
            "type": m2_type,
            "title": m2_title,
            "chips": m2_chips,
            "items": default_ub,
            "conclusion": f"• KESIMPULAN AUDIT: Penjualan toko secara agregat {'SURPLUS' if growth_sales >= 0 else 'DEFISIT'} {growth_sales:+.1f}% vs tahun lalu, ditopang stabilitas Dufan & SeaWorld."
        }
    else:
        m2_type = "peak_hours"
        m2_title = "⏰ 2. PROFIL JAM SIBUK & LONJAKAN TRANSAKSI (PEAK HOURS VELOCITY)"
        m2_chips = ["⚡ Mobile EDC: 14:30 WIB", "📍 Puncak: 17:00 WIB"]
        hours_list = []
        if hourly_raw:
            max_h_sales = max([h.get("net_sales_2026", 0) for h in hourly_raw] or [1])
            for h in hourly_raw:
                h_num = h.get("hour", "00")
                if int(h_num) in [10, 12, 14, 15, 16, 17, 18]:
                    s_val = h.get("net_sales_2026", 0)
                    tx_val = h.get("transactions_2026", 0)
                    hours_list.append({
                        "hour": f"{int(h_num):02d}:00",
                        "pct": round(s_val / max_h_sales, 2) if max_h_sales > 0 else 0.5,
                        "trx": f"{tx_val} Trx",
                        "isPeak": (s_val == max_h_sales and s_val > 0)
                    })
        if not hours_list:
            hours_list = [
                {"hour": "10:00", "pct": 0.18, "trx": "52 Trx"},
                {"hour": "12:00", "pct": 0.35, "trx": "120 Trx"},
                {"hour": "14:00", "pct": 0.55, "trx": "210 Trx"},
                {"hour": "15:00", "pct": 0.78, "trx": "315 Trx"},
                {"hour": "16:00", "pct": 0.88, "trx": "350 Trx"},
                {"hour": "17:00", "pct": 1.00, "trx": "395 Trx", "isPeak": True},
                {"hour": "18:00", "pct": 0.45, "trx": "160 Trx"}
            ]
        module_2 = {
            "type": m2_type,
            "title": m2_title,
            "chips": m2_chips,
            "chart_hours": hours_list,
            "conclusion": "• AKSI TAKTIS: Full-staffing seluruh loket kasir & aktifkan Mobile EDC pada 14:30 WIB (H-30m sebelum lonjakan jam puncak)."
        }

    # Module 3: 4 Strategic Operational Milestones
    top_p_raw = dash.get("priority_products", []) or dash.get("products", []) or []
    top_p_name = top_p_raw[0].get("name", "Merchandise Hero") if top_p_raw else "Hero Merchandise"
    top_p_name_clean = top_p_name[:24]

    if is_audit_intent:
        m3_title = "🗺️ 3. ACTION PLAN: MENGUNCI SURPLUS & MITIGASI DEFISIT"
        m3_chips = ["Zero Deficit Risk", "4 Pilar Mitigasi"]
        milestones = [
            {
                "num": 1, "color": "#006EB3", "pill": "FAKTOR KUNCI", "title": "PENOPANG SURPLUS",
                "bullets": ["Volume fast-moving retail stabil", f"Kontribusi {detected_unit or 'Dufan & SeaWorld'} terjaga", f"ATV struk retail Rp {atv_26:,.0f}"]
            },
            {
                "num": 2, "color": "#059669", "pill": "AREA RISIKO", "title": "DEFISIT DEFENSE",
                "bullets": ["Antisipasi hari kerja (weekday) sepi", f"Kunci buffer stock {top_p_name_clean}", "Audit berkala outlet performa rendah"]
            },
            {
                "num": 3, "color": "#7C3AED", "pill": "AKSI KASIR", "title": "OPTIMASI SPH & ATV",
                "bullets": ["Upselling kantong belanja kasir", "Tawarkan suvenir hero di meja kassa", "Targetkan konversi struk > 8.5%"]
            },
            {
                "num": 4, "color": "#D97706", "pill": "PENGUNCIAN", "title": "REKONSILIASI HARIAN",
                "bullets": [f"Kawal run-rate Rp {round(sales_26 / 31):,.0f}/hari", "Audit surplus harian vs target", "Pertahankan gap positif s/d akhir"]
            }
        ]
    else:
        m3_title = "🗺️ 3. OPERATIONAL ROADMAP & TACTICAL MILESTONES"
        m3_chips = ["Zero Stockout", "4 Tahapan Eksekusi"]
        milestones = [
            {
                "num": 1, "color": "#006EB3", "pill": "H-14 PREP", "title": "BUFFER SUPPLY CHAIN",
                "bullets": [f"Buffer stok {top_p_name_clean} di gudang", f"Kunci pasokan suvenir hero {detected_unit or 'toko'}", "Amankan ketersediaan sebelum H-14"]
            },
            {
                "num": 2, "color": "#059669", "pill": "H-3 READINESS", "title": "STAFFING & EDC PREP",
                "bullets": [f"Briefing kasir target ATV Rp {atv_26:,.0f}", "Tes daya baterai & sinyal Mobile EDC", "Siapkan stok kantong belanja kasir"]
            },
            {
                "num": 3, "color": "#7C3AED", "pill": "H-DAY PEAK", "title": "PEAK HOUR EXECUTION",
                "bullets": ["Full-staffing loket 15:00 - 17:00 WIB", "Operasikan Mobile EDC pangkas antrean", "Active upselling suvenir di meja kassa"]
            },
            {
                "num": 4, "color": "#D97706", "pill": "CLOSING REVIEW", "title": "AUDIT SPH & RECONCILE",
                "bullets": ["Rekonsiliasi pencapaian target harian", f"Evaluasi basket size (UPT {upt_26:.1f} pcs)", "Catat evaluasi stok & kesiapan besok"]
            }
        ]

    module_3 = {
        "title": m3_title,
        "chips": m3_chips,
        "milestones": milestones
    }

    return {
        "intent": intent,
        "title": dynamic_title,
        "unit": detected_unit,
        "unit_color": unit_color,
        "sub_context": sub_context,
        "kpis": kpis,
        "contributors": contributors,
        "module_1": module_1,
        "module_2": module_2,
        "module_3": module_3
    }

@app.route("/api/ask-ai", methods=["POST"])
def api_ask_ai():
    import json
    import urllib.request
    import urllib.error

    try:
        data = request.get_json(force=True) or {}
        user_prompt = (data.get("prompt") or data.get("question") or "").strip()
        if not user_prompt:
            return jsonify({"ok": False, "answer": "Mohon ketikkan pertanyaan Anda seputar data penjualan Ancol Store."})

        # Smart Dimension Extractor (Date, Month, Area, Outlet, Hour)
        import re
        from datetime import datetime
        p_lower = user_prompt.lower()

        MONTH_MAP = {
            "januari": "01", "jan": "01",
            "februari": "02", "feb": "02",
            "maret": "03", "mar": "03",
            "april": "04", "apr": "04",
            "mei": "05", "may": "05",
            "juni": "06", "jun": "06",
            "juli": "07", "jul": "07",
            "agustus": "08", "agu": "08", "aug": "08",
            "september": "09", "sep": "09",
            "oktober": "10", "okt": "10",
            "november": "11", "nov": "11",
            "desember": "12", "des": "12",
        }

        AREA_MAP = {
            "DUFAN": ["dufan", "dunia fantasi"],
            "AWAPARK": ["awapark", "awa park"],
            "BEACHPARK": ["beachpark", "beach park", "pantai", "beach", "pasir putih"],
        }

        UNIT_COMP_MAP = {
            "Dufan": {"kw": ["dufan", "dunia fantasi"], "area": "DUFAN", "outlet": None},
            "SeaWorld": {"kw": ["seaworld", "sea world", "swin"], "area": None, "outlet": "SWIN Sea World Induk"},
            "Samudra": {"kw": ["samudra", "ocean dream", "odin"], "area": None, "outlet": "ODIN Samudra Induk"},
            "Atlantis": {"kw": ["atlantis", "waterpark", "kolam renang", "awin"], "area": None, "outlet": "AWIN Atlantis Induk,AWKL AWA Taman Kelapa 2"},
            "AWAPARK": {"kw": ["awapark", "awa park"], "area": "AWAPARK", "outlet": None},
            "Beachpark": {"kw": ["beachpark", "beach park", "pantai", "pasir putih"], "area": "BEACHPARK", "outlet": None},
        }

        # 1a. Month Range & Macro Period Detection (e.g. "januari hingga oktober", "januari sampai oktober", "jan-okt", "q1", "semester 1", "ytd")
        MONTH_NAMES_REGEX = r"januari|februari|maret|april|mei|juni|juli|agustus|september|oktober|november|desember|jan|feb|mar|apr|may|jun|jul|agu|aug|sep|okt|oct|nov|des|dec"
        RANGE_SEP_REGEX = r"(?:sampai\s+dengan|sampai|hingga|s/d|sd|ke|-)"

        detected_start_date = None
        detected_end_date = None
        detected_month = None
        detected_m_num = None
        is_month_range = False
        month_range_label = None

        rows_cache = read_sales()
        all_dates_2026 = sorted({r["date"] for r in rows_cache if r.get("year") == 2026})
        latest_date_in_db = all_dates_2026[-1] if all_dates_2026 else "2026-10-31"

        if re.search(r"\b(?:ytd|year to date|sepanjang tahun ini|sepanjang tahun 2026|selama tahun 2026)\b", p_lower):
            detected_start_date = "2026-01-01"
            detected_end_date = latest_date_in_db
            is_month_range = True
            month_range_label = f"Periode YTD 2026 (01 Jan s/d {latest_date_in_db})"
        elif re.search(r"\b(?:q1|kuartal 1|triwulan 1)\b", p_lower):
            detected_start_date = "2026-01-01"
            detected_end_date = "2026-03-31"
            is_month_range = True
            month_range_label = "Periode Q1 2026 (Januari s/d Maret)"
        elif re.search(r"\b(?:q2|kuartal 2|triwulan 2)\b", p_lower):
            detected_start_date = "2026-04-01"
            detected_end_date = "2026-06-30"
            is_month_range = True
            month_range_label = "Periode Q2 2026 (April s/d Juni)"
        elif re.search(r"\b(?:q3|kuartal 3|triwulan 3)\b", p_lower):
            detected_start_date = "2026-07-01"
            detected_end_date = "2026-09-30"
            is_month_range = True
            month_range_label = "Periode Q3 2026 (Juli s/d September)"
        elif re.search(r"\b(?:q4|kuartal 4|triwulan 4)\b", p_lower):
            detected_start_date = "2026-10-01"
            detected_end_date = "2026-12-31"
            is_month_range = True
            month_range_label = "Periode Q4 2026 (Oktober s/d Desember)"
        elif re.search(r"\b(?:semester 1|sem 1)\b", p_lower):
            detected_start_date = "2026-01-01"
            detected_end_date = "2026-06-30"
            is_month_range = True
            month_range_label = "Periode Semester 1 2026 (Januari s/d Juni)"
        elif re.search(r"\b(?:semester 2|sem 2)\b", p_lower):
            detected_start_date = "2026-07-01"
            detected_end_date = "2026-12-31"
            is_month_range = True
            month_range_label = "Periode Semester 2 2026 (Juli s/d Desember)"
        else:
            m_mrange = re.search(rf"(?:dari\s+)?(?:bulan\s+)?\b({MONTH_NAMES_REGEX})\b\s*{RANGE_SEP_REGEX}\s*(?:bulan\s+)?\b({MONTH_NAMES_REGEX})\b", p_lower)
            if m_mrange:
                m1_word, m2_word = m_mrange.group(1), m_mrange.group(2)
                m1_num, m2_num = MONTH_MAP.get(m1_word), MONTH_MAP.get(m2_word)
                if m1_num and m2_num and int(m1_num) <= int(m2_num):
                    import calendar
                    last_d = calendar.monthrange(2026, int(m2_num))[1]
                    detected_start_date = f"2026-{m1_num}-01"
                    detected_end_date = f"2026-{m2_num}-{last_d:02d}"
                    is_month_range = True
                    m1_name = MONTH_NAMES.get(m1_num, m1_num)
                    m2_name = MONTH_NAMES.get(m2_num, m2_num)
                    month_range_label = f"Periode {m1_name} s/d {m2_name} 2026"

        # 1b. Single Month detection (only if NOT a month range)
        if not is_month_range:
            for k, m_num in MONTH_MAP.items():
                if re.search(rf"\b{k}\b", p_lower):
                    detected_m_num = m_num
                    break
            detected_month = f"2026-{detected_m_num}" if detected_m_num else None

        default_month_num = detected_m_num or latest_date_in_db[5:7]

        # 2. Date detection (only if NOT a month range)
        detected_date = None
        if not is_month_range:
            m_day = re.search(r"(?:tanggal|tgl)?\s*(\b[1-9]\b|\b[12][0-9]\b|\b3[01]\b)\s*(januari|februari|maret|april|mei|juni|juli|agustus|september|oktober|november|desember|jan|feb|mar|apr|may|jun|jul|agu|aug|sep|okt|oct|nov|des|dec)", p_lower)
            if m_day:
                d_val = int(m_day.group(1))
                m_word = m_day.group(2)
                m_num = MONTH_MAP.get(m_word, default_month_num)
                cand_date = f"2026-{m_num}-{d_val:02d}"
                if cand_date in all_dates_2026:
                    detected_date = cand_date
            else:
                m_day_only = re.search(r"(?:tanggal|tgl)\s*(\b[1-9]\b|\b[12][0-9]\b|\b3[01]\b)", p_lower)
                if m_day_only:
                    d_val = int(m_day_only.group(1))
                    cand_date = f"2026-{default_month_num}-{d_val:02d}"
                    if cand_date in all_dates_2026:
                        detected_date = cand_date

            # 2b. Date Range Detection (e.g. "1 sampai 10 agustus", "10-15 agustus", "antara tanggal 5 dan 20")
            m_range = re.search(r"(?:tanggal|tgl)?\s*(\b[1-9]\b|\b[12][0-9]\b|\b3[01]\b)\s*(?:sampai|s/d|sd|hingga|-)\s*(\b[1-9]\b|\b[12][0-9]\b|\b3[01]\b)\s*(januari|februari|maret|april|mei|juni|juli|agustus|september|oktober|november|desember|jan|feb|mar|apr|may|jun|jul|agu|aug|sep|okt|oct|nov|des|dec)?", p_lower)
            if m_range:
                d1_val = int(m_range.group(1))
                d2_val = int(m_range.group(2))
                m_range_word = m_range.group(3)
                m_range_num = MONTH_MAP.get(m_range_word, default_month_num) if m_range_word else default_month_num
                if d1_val <= d2_val:
                    detected_start_date = f"2026-{m_range_num}-{d1_val:02d}"
                    detected_end_date = f"2026-{m_range_num}-{d2_val:02d}"

        # 3. Area detection
        detected_area = None
        for area_code, kw_list in AREA_MAP.items():
            for kw in kw_list:
                if re.search(rf"\b{kw}\b", p_lower):
                    detected_area = area_code
                    break
            if detected_area:
                break

        # 4. Outlet & Recreation Unit detection
        all_outlets_list = sorted({r["outlet"] for r in rows_cache if r.get("outlet")})
        detected_outlet = None
        OUTLET_ALIASES = {
            "arung jeram": "DFAR Dufan Arung Jeram",
            "kereta misteri": "DFKE Dufan Kereta Misteri",
            "ice age": "DFIC Dufan Ice Age",
            "dufan induk lama": "DFIL Dufan Induk Lama",
            "dufan induk": "DFIN Dufan Induk",
            "wwn": "DFWW Dufan WWN",
            "treasure": "DFTR Dufan Treasure",
            "galactica": "DFGA Dufan Galactica",
            "sea world induk": "SWIN Sea World Induk",
            "sea world": "SWIN Sea World Induk",
            "seaworld": "SWIN Sea World Induk",
            "ocean bakery": "SWOB Sea World Ocean Bakery",
            "tug of war": "SWTG Sea World Tug of War",
            "samudra induk": "ODIN Samudra Induk",
            "ocean dream": "ODIN Samudra Induk",
            "samudra": "ODIN Samudra Induk",
            "atlantis induk": "AWIN Atlantis Induk",
            "taman kelapa": "AWKL AWA Taman Kelapa 2",
            "atlantis plaza": "AWCP Atlantis Plaza",
            "atlantis": "AWIN Atlantis Induk,AWKL AWA Taman Kelapa 2",
            "waterpark": "AWIN Atlantis Induk,AWKL AWA Taman Kelapa 2",
            "kolam renang": "AWIN Atlantis Induk,AWKL AWA Taman Kelapa 2",
            "birdland": "JBIN JBL Induk",
            "bird land": "JBIN JBL Induk",
            "jbl": "JBIN JBL Induk",
        }
        for alias, full_out in OUTLET_ALIASES.items():
            if re.search(rf"\b{re.escape(alias)}\b", p_lower):
                detected_outlet = full_out
                break
        if not detected_outlet:
            for out_name in all_outlets_list:
                code_low = out_name.split()[0].lower()
                if re.search(rf"\b{code_low}\b", p_lower):
                    detected_outlet = out_name
                    break

        # 4b. Supplier Detection across all 86 suppliers
        detected_supplier = None
        lookup_data = load_data_lookup()
        compact_lk = lookup_data.get("compact_lookup", {})
        all_unique_suppliers = sorted({vals[1] for vals in compact_lk.values() if vals and len(vals) > 1 and vals[1] and vals[1] != "LAINNYA"})

        for supp in all_unique_suppliers:
            s_low = supp.lower()
            if len(s_low) >= 4 and s_low in p_lower:
                detected_supplier = supp
                break
        if not detected_supplier:
            for supp in all_unique_suppliers:
                s_clean = re.sub(r"^(cv|pt|ud|tb)\b\.?\s*", "", supp.lower()).strip()
                if len(s_clean) >= 4 and s_clean in p_lower:
                    detected_supplier = supp
                    break
        if not detected_supplier:
            tokens = set(re.findall(r"\w+", p_lower))
            for supp in all_unique_suppliers:
                s_words = [w for w in re.findall(r"\w+", supp.lower()) if len(w) >= 4 and w not in ("cv", "pt", "tb", "ud", "jaya", "indah", "lestari", "mandiri")]
                if s_words and all(w in tokens for w in s_words):
                    detected_supplier = supp
                    break

        # 4c. Category Detection across all 32 categories
        detected_category = None
        all_unique_categories = sorted({vals[2] for vals in compact_lk.values() if vals and len(vals) > 2 and vals[2] and vals[2] != "LAINNYA"})

        CATEGORY_ALIASES = {
            "AKSESORIES TUBUH": ["aksesoris tubuh", "aksesoris", "aksesori", "gelang", "kalung"],
            "ALAT TULIS": ["alat tulis", "atk", "pulpen", "pensil", "buku tulis", "notes"],
            "ATASAN ANAK": ["atasan anak", "baju anak", "kaos anak"],
            "BANDO": ["bando", "headband"],
            "BONEKA": ["boneka", "doll", "plush", "boneka lumba", "boneka otter"],
            "CELANA": ["celana", "pants"],
            "DRESS ANAK": ["dress anak", "dress", "gaun"],
            "FOTO / FRAME": ["foto", "frame", "bingkai foto", "pigura"],
            "GANT. KUNCI / PIN": ["gantungan kunci", "gant. kunci", "ganci", "pin", "gantungan"],
            "HANDUK": ["handuk", "towel"],
            "ICE CREAM": ["es krim", "ice cream"],
            "KIPAS": ["kipas", "fan"],
            "MAGNET": ["magnet", "tempelan kulkas"],
            "MAINAN": ["mainan", "toys", "toy", "balon"],
            "MAKANAN": ["makanan", "snack", "cemilan", "chiki"],
            "MINUMAN": ["minuman", "drink", "air mineral", "prima", "teh botol", "jus"],
            "MUG / GELAS/TUMBLER": ["mug", "gelas", "tumbler", "botol minum"],
            "OBAT": ["obat", "tolak angin", "minyak kayu putih", "paracetamol"],
            "PAKAIAN": ["pakaian", "kaos", "baju", "t-shirt", "jersey"],
            "PAKAIAN RENANG": ["pakaian renang", "baju renang", "swimwear"],
            "PAYUNG": ["payung", "jas hujan", "umbrella", "raincoat"],
            "PEMBALUT/PAMPERS/TISSUE": ["tissue", "tisu", "pampers", "pembalut", "popok"],
            "PERLENGKAPAN RENANG": ["kacamata renang", "pelampung", "alat renang", "ban renang"],
            "PERMEN": ["permen", "candy", "lollipop"],
            "PLASTIK/PACKAGING": ["plastik", "kantong plastik", "packaging"],
            "SANDAL": ["sandal", "slippers"],
            "SETELAN ANAK": ["setelan anak", "one set anak"],
            "STIKER": ["stiker", "sticker"],
            "TAS / BACK PACK/ BAG": ["tas", "backpack", "tote bag", "ransel", "sling bag"],
            "TEMPAT PENSIL/DOMPET": ["tempat pensil", "kotak pensil", "dompet", "pouch"],
            "TOPI": ["topi", "cap", "hat", "bucket hat"],
            "UMUM": ["umum", "general"],
        }
        for cat_name, aliases in CATEGORY_ALIASES.items():
            for alias in aliases:
                if re.search(rf"\b{re.escape(alias)}\b", p_lower):
                    detected_category = cat_name
                    break
            if detected_category:
                break
        if not detected_category:
            for c in all_unique_categories:
                if c.lower() in p_lower:
                    detected_category = c
                    break

        # 4d. Invoice / Struk / Diskon Query Detection
        is_invoice_query = bool(re.search(r"\b(?:struk|invoice|transaksi terbesar|transaksi tertinggi|nilai struk|diskon|keranjang|basket size)\b", p_lower))

        # Multi-turn Chat History
        history = data.get("history", [])
        if not isinstance(history, list):
            history = []

        # Context Carryover from previous questions in conversation
        if history:
            prev_user_prompts = [
                h.get("text", "") for h in history 
                if h.get("role") in ["user", "human"] and h.get("text")
            ]
            if prev_user_prompts:
                last_user_p = prev_user_prompts[-1].lower()
                if not detected_outlet and not detected_area:
                    for alias, full_out in OUTLET_ALIASES.items():
                        if re.search(rf"\b{re.escape(alias)}\b", last_user_p):
                            detected_outlet = full_out
                            break
                    if not detected_outlet:
                        for out_name in all_outlets_list:
                            code_low = out_name.split()[0].lower()
                            if re.search(rf"\b{code_low}\b", last_user_p):
                                detected_outlet = out_name
                                break
                if not detected_area and not detected_outlet:
                    for area_code, kw_list in AREA_MAP.items():
                        for kw in kw_list:
                            if re.search(rf"\b{kw}\b", last_user_p):
                                detected_area = area_code
                                break
                        if detected_area:
                            break
                if not detected_m_num and not detected_date:
                    for k, m_num in MONTH_MAP.items():
                        if re.search(rf"\b{k}\b", last_user_p):
                            detected_m_num = m_num
                            detected_month = f"2026-{m_num}"
                            break
                if not detected_supplier:
                    for supp in all_unique_suppliers:
                        if supp.lower() in last_user_p:
                            detected_supplier = supp
                            break
                if not detected_category:
                    for cat_name, aliases in CATEGORY_ALIASES.items():
                        if any(re.search(rf"\b{re.escape(a)}\b", last_user_p) for a in aliases):
                            detected_category = cat_name
                            break

        # 5. Hour detection (e.g. "jam 15", "jam 3 sore", "pukul 16")
        detected_hour = None
        m_hour = re.search(r"(?:jam|pukul)\s*(\b[0-9]\b|\b1[0-9]\b|\b2[0-3]\b)", p_lower)
        if m_hour:
            h_val = int(m_hour.group(1))
            if any(s in p_lower for s in ["sore", "malam", "pm"]) and 1 <= h_val <= 11:
                h_val += 12
            detected_hour = f"{h_val:02d}"

        # 6. Comparative Head-to-Head Detection (e.g. "Dufan vs SeaWorld", "Samudra vs Atlantis", "Agustus vs September", "Weekend vs Weekday")
        is_comparative = bool(re.search(r"\b(?:vs|versus|dibanding|dibandingkan|bandingkan|banding|lawan|lebih (?:bagus|rame|ramai|tinggi|besar|banyak|unggul) mana|mana yang lebih|antar unit)\b", p_lower))
        comp_units = []
        for u_label, u_cfg in UNIT_COMP_MAP.items():
            for kw in u_cfg["kw"]:
                if re.search(rf"\b{re.escape(kw)}\b", p_lower):
                    if u_label not in comp_units:
                        comp_units.append(u_label)
                    break

        # If user is comparing 2 or more recreation units/areas, do not lock single-unit filter on the main dashboard
        if len(comp_units) >= 2:
            detected_area = None
            detected_outlet = None

        detected_unit = comp_units[0] if len(comp_units) == 1 else None
        if not detected_unit and len(comp_units) == 0:
            if detected_area == "DUFAN" or "dufan" in p_lower:
                detected_unit = "Dufan"
            elif "seaworld" in p_lower or "sea world" in p_lower or "swin" in p_lower:
                detected_unit = "SeaWorld"
            elif "samudra" in p_lower or "odin" in p_lower:
                detected_unit = "Samudra"
            elif "atlantis" in p_lower or "awin" in p_lower or "awkl" in p_lower:
                detected_unit = "Atlantis"
            elif detected_area == "BEACHPARK" or "beachpark" in p_lower or "beach park" in p_lower:
                detected_unit = "BeachPark"

        comp_months = []
        if not is_month_range:
            for k, m_num in MONTH_MAP.items():
                if re.search(rf"\b{k}\b", p_lower):
                    cand_m = f"2026-{m_num}"
                    if cand_m not in comp_months:
                        comp_months.append(cand_m)

        is_wknd_comp = (
            any(w in p_lower for w in ["weekend", "akhir pekan", "sabtu minggu"]) and 
            any(w in p_lower for w in ["weekday", "hari kerja", "senin jumat"])
        )

        comparative_text = ""
        if is_comparative or len(comp_units) >= 2 or len(comp_months) >= 2 or is_wknd_comp:
            comp_blocks = []
            if len(comp_units) >= 2:
                c_m = detected_month or (detected_date[:7] if detected_date else None)
                u_dash_list = []
                u_lines = []
                for u_name in comp_units[:4]:
                    u_cfg = UNIT_COMP_MAP[u_name]
                    d_u = build_dashboard(
                        rows_cache,
                        date=detected_date,
                        month=(c_m if not (detected_date or detected_start_date) else None),
                        start_date=detected_start_date,
                        end_date=detected_end_date,
                        area=u_cfg["area"],
                        outlet=u_cfg["outlet"],
                        include_raw=False,
                    )
                    u_dash_list.append((u_name, d_u))
                    s_u = d_u["summary"]["2026"]
                    vis_u = d_u.get("total_visitors", 0)
                    vis_g = d_u.get("visitor_growth")
                    vis_g_str = f" ({vis_g:+.1f}% YoY)" if vis_g is not None else ""
                    sph_u = d_u.get("sph", 0.0)
                    cap_u = d_u.get("capture_rate", 0.0)
                    ib_u = d_u.get("visitors_individu_bayar", 0)
                    tb_u = d_u.get("visitors_tidak_bayar", 0)
                    rl_u = d_u.get("visitors_rombongan_langsung", 0)
                    ra_u = d_u.get("visitors_rombongan_agen", 0)
                    vis_detail_str = (
                        f" | Visitor: {vis_u:,} org{vis_g_str} [Indiv Bayar: {ib_u:,}, Free: {tb_u:,}, Romb Langsung: {rl_u:,}, Romb Agen: {ra_u:,}] | "
                        f"SPH: Rp {sph_u:,.0f}/org | Capture Rate: {cap_u:.2f}%"
                        if vis_u > 0 else " | Visitor: Belum terpetakan"
                    )
                    u_lines.append(
                        f"- **{u_name}**: Omset **Rp {s_u['net_sales']:,.0f}** | Transaksi **{s_u['transactions']:,} struk** | ATV **Rp {s_u['atv']:,.0f}** | Qty **{s_u['qty']:,} pcs**{vis_detail_str}"
                    )
                u_a_name, d_a = u_dash_list[0]
                u_b_name, d_b = u_dash_list[1]
                s_a, s_b = d_a["summary"]["2026"], d_b["summary"]["2026"]
                diff_sales = s_a["net_sales"] - s_b["net_sales"]
                pct_sales = ((s_a["net_sales"] / s_b["net_sales"]) - 1) * 100 if s_b["net_sales"] > 0 else 0
                winner = u_a_name if diff_sales >= 0 else u_b_name
                comp_blocks.append(
                    f"DATA KOMPARATIF HEAD-TO-HEAD ANTAR UNIT ({' VS '.join(comp_units[:4])}):\n"
                    + "\n".join(u_lines) + "\n"
                    f"- Selisih Omset ({u_a_name} vs {u_b_name}): **Rp {abs(diff_sales):,.0f}** ({pct_sales:+.1f}% {'lebih tinggi' if diff_sales >= 0 else 'lebih rendah'} di {u_a_name})\n"
                    f"- Kesimpulan: Unggul di **{winner}**. Bandingkan apakah keunggulan didorong oleh trafik pengunjung wahana (Visitor), rasio konversi belanja (Capture Rate), atau Spending per Head (SPH)."
                )
            elif len(comp_months) >= 2:
                m_a, m_b = comp_months[0], comp_months[1]
                dash_a = build_dashboard(rows_cache, month=m_a, area=detected_area, outlet=detected_outlet, include_raw=False)
                dash_b = build_dashboard(rows_cache, month=m_b, area=detected_area, outlet=detected_outlet, include_raw=False)
                s_a, s_b = dash_a["summary"]["2026"], dash_b["summary"]["2026"]
                diff_sales = s_a["net_sales"] - s_b["net_sales"]
                pct_sales = ((s_a["net_sales"] / s_b["net_sales"]) - 1) * 100 if s_b["net_sales"] > 0 else 0
                name_a = MONTH_NAMES.get(m_a[5:], m_a)
                name_b = MONTH_NAMES.get(m_b[5:], m_b)
                vis_a_str = f" | Visitor {dash_a.get('total_visitors', 0):,} org (SPH Rp {dash_a.get('sph', 0):,.0f}, Capture {dash_a.get('capture_rate', 0):.2f}%)" if dash_a.get("total_visitors", 0) > 0 else ""
                vis_b_str = f" | Visitor {dash_b.get('total_visitors', 0):,} org (SPH Rp {dash_b.get('sph', 0):,.0f}, Capture {dash_b.get('capture_rate', 0):.2f}%)" if dash_b.get("total_visitors", 0) > 0 else ""
                comp_blocks.append(
                    f"DATA KOMPARATIF HEAD-TO-HEAD ANTAR BULAN ({name_a} VS {name_b}):\n"
                    f"- **Bulan {name_a}**: Omset **Rp {s_a['net_sales']:,.0f}** | Transaksi **{s_a['transactions']:,} struk** | ATV **Rp {s_a['atv']:,.0f}**{vis_a_str}\n"
                    f"- **Bulan {name_b}**: Omset **Rp {s_b['net_sales']:,.0f}** | Transaksi **{s_b['transactions']:,} struk** | ATV **Rp {s_b['atv']:,.0f}**{vis_b_str}\n"
                    f"- Selisih Performa: **Rp {abs(diff_sales):,.0f}** ({pct_sales:+.1f}%)"
                )
            elif is_wknd_comp:
                wknd_sales, wknd_tx, wknd_qty = 0, 0, 0
                wkdy_sales, wkdy_tx, wkdy_qty = 0, 0, 0
                c_m = detected_month or None
                out_filter_set = {o.strip() for o in detected_outlet.split(",") if o.strip()} if detected_outlet else set()
                for r in rows_cache:
                    if r.get("year") == 2026:
                        if c_m and r.get("month") != c_m:
                            continue
                        if detected_area and r.get("area") != detected_area:
                            continue
                        if out_filter_set and r.get("outlet") not in out_filter_set:
                            continue
                        try:
                            dt = datetime.strptime(r["date"], "%Y-%m-%d")
                            if dt.weekday() in (5, 6):
                                wknd_sales += r["sales"]
                                wknd_tx += r["transactions"]
                                wknd_qty += r["qty"]
                            else:
                                wkdy_sales += r["sales"]
                                wkdy_tx += r["transactions"]
                                wkdy_qty += r["qty"]
                        except Exception:
                            pass
                wknd_vis, wkdy_vis = 0, 0
                for v in read_all_visitors():
                    if v["date"][:4] == "2026":
                        if c_m and v["month"] != c_m:
                            continue
                        if detected_area and v["area"].casefold() != detected_area.casefold():
                            continue
                        try:
                            dt = datetime.strptime(v["date"], "%Y-%m-%d")
                            if dt.weekday() in (5, 6):
                                wknd_vis += v["visitors"]
                            else:
                                wkdy_vis += v["visitors"]
                        except Exception:
                            pass
                wknd_atv = (wknd_sales / wknd_tx) if wknd_tx > 0 else 0
                wkdy_atv = (wkdy_sales / wkdy_tx) if wkdy_tx > 0 else 0
                wknd_sph = (wknd_sales / wknd_vis) if wknd_vis > 0 else 0
                wkdy_sph = (wkdy_sales / wkdy_vis) if wkdy_vis > 0 else 0
                tot_s = wknd_sales + wkdy_sales
                wknd_vis_str = f" | Visitor {wknd_vis:,} org (SPH Rp {wknd_sph:,.0f})" if wknd_vis > 0 else ""
                wkdy_vis_str = f" | Visitor {wkdy_vis:,} org (SPH Rp {wkdy_sph:,.0f})" if wkdy_vis > 0 else ""
                comp_blocks.append(
                    f"DATA KOMPARATIF WEEKEND VS WEEKDAY (AKHIR PEKAN VS HARI KERJA):\n"
                    f"- **Weekend (Sabtu - Minggu)**: Omset **Rp {wknd_sales:,.0f}** | Transaksi **{wknd_tx:,} struk** | ATV **Rp {wknd_atv:,.0f}** | Qty **{wknd_qty:,} pcs**{wknd_vis_str}\n"
                    f"- **Weekday (Senin - Jumat)**: Omset **Rp {wkdy_sales:,.0f}** | Transaksi **{wkdy_tx:,} struk** | ATV **Rp {wkdy_atv:,.0f}** | Qty **{wkdy_qty:,} pcs**{wkdy_vis_str}\n"
                    f"- Porsi Penjualan: Weekend menyumbang **{(wknd_sales / tot_s * 100) if tot_s > 0 else 0:.1f}%** total omset"
                )
            if comp_blocks:
                comparative_text = "\n" + "\n\n".join(comp_blocks) + "\n"

        # 7. Calendar, Holidays, & Future Planning Intelligence
        is_future_or_holiday_query = (not is_month_range) and any(k in p_lower for k in [
            "desember", "natal", "tahun baru", "tanggal merah", "libur", "liburan", "cuti bersama", 
            "persiapan", "kalender", "strategi jualan", "long weekend", "hari apa aja", "hari apa",
            "forecasting", "proyeksi", "ramalan", "target bulan"
        ])
        
        holiday_calendar_text = ""
        if is_future_or_holiday_query:
            cal_blocks = []
            
            # Dynamic month forecast intelligence (auto year-window aware)
            if detected_m_num:
                ai_act_yr, ai_cmp_yr, _, _ = detect_year_window(rows_cache)
                m_name = MONTH_NAMES.get(detected_m_num, detected_m_num)
                m_hols_26 = [f"{dKey[8:]} {m_name}: {name}" for dKey, name in INDONESIA_HOLIDAYS.items() if dKey.startswith(f"{ai_act_yr}-{detected_m_num}")]
                m_targets = read_target_daily(month=f"{ai_act_yr}-{detected_m_num}", outlet=detected_outlet, area=detected_area, target_year=ai_act_yr)
                m_target_total = sum(m_targets.values())
                
                out_filter_set = {o.strip() for o in detected_outlet.split(",") if o.strip()} if detected_outlet else set()
                hist_25_rows = [
                    r for r in rows_cache 
                    if r.get("year") == ai_cmp_yr and r.get("month") == f"{ai_cmp_yr}-{detected_m_num}"
                    and (not detected_area or r.get("area") == detected_area)
                    and (not out_filter_set or r.get("outlet") in out_filter_set)
                ]
                hist_25_sales = sum(r.get("net_sales", 0) for r in hist_25_rows)
                hist_25_tx = len({(r.get("outlet", ""), r.get("date", ""), r.get("invoice", "")) for r in hist_25_rows})
                hist_25_qty = sum(r.get("qty", 0) for r in hist_25_rows)
                hist_25_atv = (hist_25_sales / hist_25_tx) if hist_25_tx > 0 else 0
                
                from collections import Counter
                hist_prod_counter = Counter()
                for r in hist_25_rows:
                    hist_prod_counter[r["product"]] += r["qty"]
                top_hist_prods = [f"{p} ({q:,} pcs)" for p, q in hist_prod_counter.most_common(5)]
                
                vis_25_m = [
                    v for v in read_all_visitors()
                    if v.get("date", "").startswith(f"{ai_cmp_yr}-") and v.get("month") == f"{ai_cmp_yr}-{detected_m_num}"
                    and (not detected_area or v.get("area", "").casefold() == detected_area.casefold())
                ]
                hist_25_vis = sum(v.get("visitors", 0) for v in vis_25_m)
                hist_25_sph = (hist_25_sales / hist_25_vis) if hist_25_vis > 0 else 0
                
                hol_str = ", ".join(m_hols_26) if m_hols_26 else "Tidak ada tanggal merah / libur nasional resmi (Fokus pada keramaian akhir pekan Sabtu-Minggu & rombongan sekolah)"
                target_str = f"Rp {m_target_total:,.0f}" if m_target_total > 0 else "Belum diinput"
                prod_str = ", ".join(top_hist_prods) if top_hist_prods else "Data produk historis belum terpetakan"
                vis_str = f"{hist_25_vis:,} orang (SPH: Rp {hist_25_sph:,.0f})" if hist_25_vis > 0 else "Belum terpetakan"
                
                cal_blocks.append(
                    f"INFORMASI RESMI TARGET & HISTORIS UNTUK FORECASTING BULAN {m_name.upper()} {ai_act_yr}:\n"
                    f"1. TARGET FINANSIAL BULAN {m_name.upper()} {ai_act_yr}: **{target_str}**\n"
                    f"2. PENCAPAIAN HISTORIS TAHUN LALU (BULAN {m_name.upper()} {ai_cmp_yr}):\n"
                    f"   - Total Omset {ai_cmp_yr}: **Rp {hist_25_sales:,.0f}** | Transaksi: **{hist_25_tx:,} struk** | ATV: **Rp {hist_25_atv:,.0f}** | Qty: **{hist_25_qty:,} pcs**\n"
                    f"   - Trafik Pengunjung Wahana (Visitors {ai_cmp_yr}): **{vis_str}**\n"
                    f"   - Top 5 Produk Terlaris Bulan {m_name} Tahun Lalu: {prod_str}\n"
                    f"3. KALENDER HARI LIBUR & TANGGAL MERAH BULAN {m_name.upper()} {ai_act_yr}:\n"
                    f"   - {hol_str}\n"
                    f"4. ARAHAN STRATEGIS OPERASIONAL BULAN {m_name.upper()}:\n"
                    f"   - Bandingkan Target {ai_act_yr} ({target_str}) dengan Realisasi {ai_cmp_yr} (Rp {hist_25_sales:,.0f}).\n"
                    f"   - Berikan rekomendasi konkret: fokus rombongan sekolah/corporate di hari kerja (weekday), peningkatan Capture Rate & SPH di kasir pada akhir pekan (weekend), serta rekomendasi stok produk fast-moving."
                )
            
            # If query also mentions December / Nataru or detected_m_num == '12' or general high-season planning
            if (not detected_m_num or detected_m_num == "12" or any(k in p_lower for k in ["desember", "natal", "tahun baru", "nataru", "high season"])):
                cal_blocks.append(
                    "KALENDER TANGGAL MERAH & PROYEKSI HIGH SEASON AKHIR TAHUN 2026 (DESEMBER):\n"
                    "1. KALENDER TANGGAL MERAH & HARI LIBUR NASIONAL AKHIR TAHUN 2026:\n"
                    "   - Jumat, 25 Desember 2026: Hari Raya Natal (Hari Libur Nasional Resmi).\n"
                    "   - Kamis, 24 Desember 2026: Potensi Cuti Bersama Hari Raya Natal.\n"
                    "   - Sabtu-Minggu, 26-27 Desember 2026: Akhir Pekan Terusan (Menciptakan Long Weekend 4 hari beruntun).\n"
                    "   - Kamis, 31 Desember 2026: Malam Pergantian Tahun Baru (Puncak Kerumunan Pengunjung Ancol & Pesta Kembang Api).\n"
                    "   - Jumat, 1 Januari 2027: Libur Tahun Baru 2027 Masehi.\n"
                    "2. KARAKTERISTIK TREN OPERASIONAL THEME PARK ANCOL SAAT LIBURAN (HIGH SEASON):\n"
                    "   - Lonjakan pengunjung diproyeksikan melonjak 250% s/d 350% dibanding hari reguler.\n"
                    "   - Jam sibuk bergeser lebih awal: Pukul 11:00 hingga 18:30 WIB terjadi lonjakan antrean kasir terus-menerus.\n"
                    "   - Barang paling dicari: Minuman dingin (Prima 600ml & jus), jas hujan/payung (Desember musim hujan), serta merchandise boneka maskot Ancol.\n"
                    "3. ROADMAP PERSIAPAN OPERASIONAL TOKO:\n"
                    "   - H-14 (10-15 Desember): Kunci pengadaan buffer stock gudang merchandise & minuman minimal 3x lipat rata-rata mingguan.\n"
                    "   - H-7: Susun jadwal shift staf kasir ekstra & siapkan perangkat EDC / POS mobile bantuan untuk mengurai antrean.\n"
                    "   - Hari H (24 Des - 1 Jan): Buka seluruh loket kasir tanpa jeda (istirahat bergilir), display produk impulsif minuman & jas hujan di jalur antrean kasir."
                )

            holiday_calendar_text = "\n" + "\n\n".join(cal_blocks) + "\n"

        # 8. Targeted SQL Analytics (God Mode Engine)
        def _append_outlet_sql_filter(conds_list: list[str], params_list: list[Any], out_val: str | None, area_val: str | None) -> None:
            if out_val:
                o_items = [x.strip() for x in out_val.split(",") if x.strip()]
                if len(o_items) == 1:
                    conds_list.append("outlet = ?")
                    params_list.append(o_items[0])
                elif o_items:
                    conds_list.append(f"outlet IN ({','.join('?' for _ in o_items)})")
                    params_list.extend(o_items)
            elif area_val:
                conds_list.append("area = ?")
                params_list.append(area_val)

        supplier_specific_text = ""
        supplier_analytics_data = None
        if detected_supplier:
            try:
                s_conds = ["year = 2026", "UPPER(supplier) = ?"]
                s_params: list[Any] = [detected_supplier.upper()]
                if detected_month:
                    s_conds.append("month = ?")
                    s_params.append(detected_month)
                _append_outlet_sql_filter(s_conds, s_params, detected_outlet, detected_area)
                s_where = " AND ".join(s_conds)

                supp_sum = execute_analytics_sql(f"""
                    SELECT 
                        supplier, jenis,
                        COUNT(DISTINCT invoice) as total_tx,
                        SUM(qty) as total_qty,
                        SUM(net_sales) as total_sales,
                        SUM(gross_profit) as total_profit,
                        ROUND(SUM(gross_profit) * 100.0 / NULLIF(SUM(net_sales), 0), 1) as margin_pct
                    FROM v_sales_analytics
                    WHERE {s_where}
                    GROUP BY supplier, jenis
                """, tuple(s_params))

                supp_prods = execute_analytics_sql(f"""
                    SELECT product, SUM(qty) as qty, SUM(net_sales) as net_sales
                    FROM v_sales_analytics
                    WHERE {s_where}
                    GROUP BY product
                    ORDER BY net_sales DESC
                    LIMIT 5
                """, tuple(s_params))

                supp_outs = execute_analytics_sql(f"""
                    SELECT outlet, SUM(net_sales) as net_sales, SUM(qty) as qty
                    FROM v_sales_analytics
                    WHERE {s_where}
                    GROUP BY outlet
                    ORDER BY net_sales DESC
                    LIMIT 3
                """, tuple(s_params))

                if supp_sum:
                    ss = supp_sum[0]
                    supplier_analytics_data = {"summary": ss, "products": supp_prods, "outlets": supp_outs}
                    p_lines = [f"  * {p['product']}: Rp {p['net_sales']:,.0f} ({p['qty']:.0f} pcs)" for p in supp_prods]
                    o_lines = [f"  * {o['outlet']}: Rp {o['net_sales']:,.0f} ({o['qty']:.0f} pcs)" for o in supp_outs]
                    supplier_specific_text = (
                        f"\nDATA SPESIFIK REKANAN / SUPPLIER: {detected_supplier}\n"
                        f"- Model Bisnis: {ss.get('jenis', 'DAGANGAN')}\n"
                        f"- Total Penjualan (Net Sales 2026): Rp {ss.get('total_sales', 0):,.0f}\n"
                        f"- Total Kuantitas Terjual: {ss.get('total_qty', 0):,.0f} pcs\n"
                        f"- Total Transaksi (Struk): {ss.get('total_tx', 0):,} transaksi\n"
                        f"- Estimasi Laba Kotor: Rp {ss.get('total_profit', 0):,.0f}\n"
                        f"- Gross Margin: {ss.get('margin_pct', 0):.1f}%\n"
                        f"- Top 5 Produk Terlaris:\n" + "\n".join(p_lines) + "\n"
                        f"- Top 3 Cabang Penjual Terbesar:\n" + "\n".join(o_lines) + "\n"
                    )
            except Exception:
                pass

        category_specific_text = ""
        category_analytics_data = None
        if detected_category:
            try:
                c_conds = ["year = 2026", "UPPER(category) = ?"]
                c_params: list[Any] = [detected_category.upper()]
                if detected_month:
                    c_conds.append("month = ?")
                    c_params.append(detected_month)
                _append_outlet_sql_filter(c_conds, c_params, detected_outlet, detected_area)
                c_where = " AND ".join(c_conds)

                cat_sum = execute_analytics_sql(f"""
                    SELECT 
                        category,
                        COUNT(DISTINCT invoice) as total_tx,
                        SUM(qty) as total_qty,
                        SUM(net_sales) as total_sales,
                        SUM(gross_profit) as total_profit,
                        ROUND(SUM(gross_profit) * 100.0 / NULLIF(SUM(net_sales), 0), 1) as margin_pct
                    FROM v_sales_analytics
                    WHERE {c_where}
                    GROUP BY category
                """, tuple(c_params))

                cat_prods = execute_analytics_sql(f"""
                    SELECT product, SUM(qty) as qty, SUM(net_sales) as net_sales
                    FROM v_sales_analytics
                    WHERE {c_where}
                    GROUP BY product
                    ORDER BY net_sales DESC
                    LIMIT 5
                """, tuple(c_params))

                cat_outs = execute_analytics_sql(f"""
                    SELECT outlet, SUM(net_sales) as net_sales, SUM(qty) as qty
                    FROM v_sales_analytics
                    WHERE {c_where}
                    GROUP BY outlet
                    ORDER BY net_sales DESC
                    LIMIT 3
                """, tuple(c_params))

                if cat_sum:
                    cs = cat_sum[0]
                    category_analytics_data = {"summary": cs, "products": cat_prods, "outlets": cat_outs}
                    cp_lines = [f"  * {p['product']}: Rp {p['net_sales']:,.0f} ({p['qty']:.0f} pcs)" for p in cat_prods]
                    co_lines = [f"  * {o['outlet']}: Rp {o['net_sales']:,.0f} ({o['qty']:.0f} pcs)" for o in cat_outs]
                    category_specific_text = (
                        f"\nDATA SPESIFIK KATEGORI BARANG: {detected_category}\n"
                        f"- Total Penjualan (Net Sales 2026): Rp {cs.get('total_sales', 0):,.0f}\n"
                        f"- Total Kuantitas Terjual: {cs.get('total_qty', 0):,.0f} pcs\n"
                        f"- Total Transaksi (Struk): {cs.get('total_tx', 0):,} transaksi\n"
                        f"- Estimasi Laba Kotor: Rp {cs.get('total_profit', 0):,.0f}\n"
                        f"- Gross Margin: {cs.get('margin_pct', 0):.1f}%\n"
                        f"- Top 5 Produk Terlaris:\n" + "\n".join(cp_lines) + "\n"
                        f"- Top 3 Cabang Terlaris:\n" + "\n".join(co_lines) + "\n"
                    )
            except Exception:
                pass

        invoice_specific_text = ""
        invoice_analytics_data = None
        if is_invoice_query:
            try:
                inv_conds = ["year = 2026"]
                inv_params: list[Any] = []
                if detected_month:
                    inv_conds.append("month = ?")
                    inv_params.append(detected_month)
                _append_outlet_sql_filter(inv_conds, inv_params, detected_outlet, detected_area)
                inv_where = " AND ".join(inv_conds)

                top_invs = execute_analytics_sql(f"""
                    SELECT invoice, date, outlet, MAX(transaction_total) as total_nominal, MAX(invoice_discount) as discount, SUM(qty) as total_qty
                    FROM v_sales_analytics
                    WHERE {inv_where}
                    GROUP BY invoice, date, outlet
                    ORDER BY total_nominal DESC
                    LIMIT 5
                """, tuple(inv_params))

                inv_stats = execute_analytics_sql(f"""
                    SELECT 
                        COUNT(DISTINCT invoice) as total_invoices,
                        ROUND(AVG(transaction_total), 0) as avg_nominal,
                        MAX(transaction_total) as max_nominal,
                        ROUND(AVG(invoice_discount), 0) as avg_discount,
                        ROUND(SUM(invoice_discount), 0) as total_discount
                    FROM (
                        SELECT invoice, MAX(transaction_total) as transaction_total, MAX(invoice_discount) as invoice_discount
                        FROM v_sales_analytics
                        WHERE {inv_where}
                        GROUP BY invoice
                    )
                """, tuple(inv_params))

                if inv_stats:
                    istat = inv_stats[0]
                    invoice_analytics_data = {"stats": istat, "top_invoices": top_invs}
                    ti_lines = [f"  {idx}. No Struk {ti['invoice']} ({ti['date']} di {ti['outlet']}): Rp {ti['total_nominal']:,.0f} (Volume: {ti['total_qty']:.0f} pcs, Diskon: Rp {ti['discount']:,.0f})" for idx, ti in enumerate(top_invs, 1)]
                    invoice_specific_text = (
                        f"\nDATA ANALISIS STRUK TRANSAKSI & KERANJANG BELANJA (INVOICE ANALYTICS):\n"
                        f"- Total Struk Tercatat: {istat.get('total_invoices', 0):,} struk\n"
                        f"- Rata-rata Nilai per Struk (Basket Size / ATV): Rp {istat.get('avg_nominal', 0):,.0f}\n"
                        f"- Rekor Transaksi Struk Tertinggi: Rp {istat.get('max_nominal', 0):,.0f}\n"
                        f"- Rata-rata Diskon per Struk: Rp {istat.get('avg_discount', 0):,.0f}\n"
                        f"- Total Nilai Diskon Diberikan: Rp {istat.get('total_discount', 0):,.0f}\n"
                        f"- Top 5 Struk Transaksi Tertinggi:\n" + "\n".join(ti_lines) + "\n"
                    )
            except Exception:
                pass

        # Resolve Dashboard data based on extracted dimensions
        target_date = detected_date or data.get("date") or None
        target_month = (detected_date[:7] if detected_date else (detected_month or data.get("month") or None))
        target_area = detected_area or data.get("area") or None
        target_outlet = detected_outlet or data.get("outlet") or None
        target_start_date = detected_start_date or data.get("start_date") or None
        target_end_date = detected_end_date or data.get("end_date") or None
        target_supplier = detected_supplier or data.get("supplier") or None
        target_category = detected_category or data.get("category") or None
        target_jenis = (
            "KONSINYASI" if re.search(r"\bkonsin(?:yasi)?\b", p_lower)
            else ("DAGANGAN" if re.search(r"\bdagang(?:an)?\b|\bbeli putus\b", p_lower) else None)
        ) or data.get("jenis") or None
        summary_ctx = data.get("summary_context")

        # 8b. Targeted Visitor SQL Analytics (Peak Visitor Days & 4-Aspect Unit Breakdown)
        visitor_specific_text = ""
        peak_visitor_days_list = []
        try:
            v_conds = ["date LIKE '2026-%'"]
            v_params: list[Any] = []
            if target_start_date and target_end_date:
                v_conds.append("date >= ? AND date <= ?")
                v_params.extend([target_start_date, target_end_date])
            elif target_date:
                v_conds.append("date = ?")
                v_params.append(target_date)
            elif target_month:
                v_conds.append("month = ?")
                v_params.append(target_month)

            # Resolve visitor unit filter if outlet or area is active
            v_unit_filter = None
            if target_outlet:
                o_up = target_outlet.upper()
                if "SWIN" in o_up or "SEA WORLD" in o_up:
                    v_unit_filter = "SeaWorld"
                elif "ODIN" in o_up or ("SAMUDRA" in o_up and "JB" not in o_up):
                    v_unit_filter = "Samudra"
                elif any(k in o_up for k in ["AWIN", "AWKL", "ATLANTIS"]):
                    v_unit_filter = "Atlantis"
                elif "DF" in o_up or "DUFAN" in o_up:
                    v_unit_filter = "Dufan"
            if v_unit_filter:
                v_conds.append("UPPER(unit) = ?")
                v_params.append(v_unit_filter.upper())
            elif target_area:
                v_conds.append("UPPER(area) = ?")
                v_params.append(target_area.upper())

            v_where = " AND ".join(v_conds)
            peak_vis_rows = execute_analytics_sql(f"""
                SELECT 
                    date,
                    SUM(visitors) as total_vis,
                    SUM(COALESCE(visitors_individu_bayar, 0)) as ib,
                    SUM(COALESCE(visitors_tidak_bayar, 0)) as tb,
                    SUM(COALESCE(visitors_rombongan_langsung, 0)) as rl,
                    SUM(COALESCE(visitors_rombongan_agen, 0)) as ra
                FROM visitor_actual
                WHERE {v_where}
                GROUP BY date
                HAVING SUM(visitors) > 0
                ORDER BY total_vis DESC
                LIMIT 5
            """, tuple(v_params))

            # Daily sales lookup for matching revenue & SPH on peak visitor dates
            daily_sales_by_date: dict[str, float] = defaultdict(float)
            out_set_for_vis = {x.strip() for x in target_outlet.split(",") if x.strip()} if target_outlet else set()
            for r in rows_cache:
                if r.get("year") == 2026:
                    if out_set_for_vis and r.get("outlet") not in out_set_for_vis:
                        continue
                    if not out_set_for_vis and target_area and r.get("area") != target_area:
                        continue
                    daily_sales_by_date[r["date"]] += r["net_sales"]

            if peak_vis_rows:
                pv_lines = []
                for idx, pv in enumerate(peak_vis_rows, 1):
                    d_str = pv["date"]
                    v_tot = int(pv["total_vis"] or 0)
                    d_sales = daily_sales_by_date.get(d_str, 0.0)
                    d_sph = (d_sales / v_tot) if v_tot > 0 else 0.0
                    peak_visitor_days_list.append({
                        "date": d_str,
                        "visitors": v_tot,
                        "ib": int(pv["ib"] or 0),
                        "tb": int(pv["tb"] or 0),
                        "rl": int(pv["rl"] or 0),
                        "ra": int(pv["ra"] or 0),
                        "sales": d_sales,
                        "sph": d_sph,
                    })
                    pv_lines.append(
                        f"  {idx}. Tanggal {d_str}: {v_tot:,} pengunjung "
                        f"(Indiv Bayar: {int(pv['ib'] or 0):,}, Free: {int(pv['tb'] or 0):,}, Romb Langsung: {int(pv['rl'] or 0):,}, Romb Agen: {int(pv['ra'] or 0):,}) | "
                        f"Omset Merch: Rp {d_sales:,.0f} | SPH: Rp {d_sph:,.0f}/org"
                    )
                visitor_specific_text = (
                    "\nTOP 5 TANGGAL KUNJUNGAN TERTINGGI (PEAK VISITOR DAYS) & KORELASI OMSET:\n"
                    + "\n".join(pv_lines) + "\n"
                )
        except Exception:
            pass

        if (detected_date or detected_month or detected_area or detected_outlet or 
            detected_supplier or detected_category or detected_start_date or detected_end_date or target_jenis or len(comp_units) >= 2):
            dash = build_dashboard(
                rows_cache,
                date=target_date,
                month=(target_month if not (target_date or target_start_date) else None),
                area=target_area,
                outlet=target_outlet,
                start_date=target_start_date,
                end_date=target_end_date,
                supplier=target_supplier,
                category=target_category,
                jenis=target_jenis,
                include_raw=False
            )
            label_parts = []
            if month_range_label:
                label_parts.append(month_range_label)
            elif target_start_date and target_end_date:
                label_parts.append(f"Rentang {target_start_date} s/d {target_end_date}")
            elif target_date:
                dt_obj = datetime.strptime(target_date, "%Y-%m-%d")
                label_parts.append(f"Tanggal {dt_obj.day} {MONTH_NAMES.get(target_date[5:7], target_date[5:7])} {dt_obj.year}")
            elif target_month:
                label_parts.append(f"Bulan {MONTH_NAMES.get(target_month[5:], target_month)} {target_month[:4]}")
            if target_area:
                label_parts.append(f"Area {target_area}")
            if target_outlet:
                label_parts.append(f"Outlet {target_outlet}")
            if target_supplier:
                label_parts.append(f"Supplier {target_supplier}")
            if target_category:
                label_parts.append(f"Kategori {target_category}")
            if target_jenis:
                label_parts.append(f"Model {target_jenis.capitalize()}")
            filter_label = " - ".join(label_parts) if label_parts else (data.get("filter_label") or "Seluruh Data (YTD 2026)")
        elif summary_ctx and isinstance(summary_ctx, dict) and "summary" in summary_ctx and "unit_benchmarks" in summary_ctx and "suppliers" in summary_ctx:
            dash = summary_ctx
            filter_label = data.get("filter_label") or "Seluruh Data (YTD 2026)"
        else:
            dash = build_dashboard(
                rows_cache,
                month=data.get("month") or None,
                date=data.get("date") or None,
                outlet=data.get("outlet") or None,
                area=data.get("area") or None,
                start_date=data.get("start_date") or None,
                end_date=data.get("end_date") or None,
                supplier=data.get("supplier") or None,
                category=data.get("category") or None,
                jenis=target_jenis,
                include_raw=False
            )
            filter_label = data.get("filter_label") or "Seluruh Data (YTD 2026)"

        summary_26 = dash.get("summary", {}).get("2026", {"net_sales": 0, "transactions": 0, "qty": 0, "atv": 0})
        summary_25 = dash.get("summary", {}).get("2025", {"net_sales": 0, "transactions": 0, "qty": 0, "atv": 0})
        growth = dash.get("summary", {}).get("growth", {})
        target_rev = dash.get("target_revenue", 0)
        target_achieve = dash.get("target_achievement", 0)
        target_gap = dash.get("target_gap", 0)
        outlets_raw = dash.get("outlets", [])
        if outlets_raw:
            all_outlets_ranked = sorted(outlets_raw, key=lambda x: x.get("2026", {}).get("net_sales", 0), reverse=True)
            top_outlets = all_outlets_ranked[:5]
            eval_cands = [o for o in outlets_raw if o.get("growth_sales") is not None]
            bottom_outlets = sorted(eval_cands, key=lambda x: x.get("growth_sales", 0))[:5] if eval_cands else []
        else:
            all_outlets_ranked = dash.get("top_5_outlets", [])
            top_outlets = dash.get("top_5_outlets", [])
            bottom_outlets = dash.get("bottom_5_outlets", [])
        priority_products = dash.get("priority_products", [])
        products_raw = dash.get("products", [])
        products_by_sales = sorted(products_raw, key=lambda x: x.get("2026", {}).get("net_sales", 0), reverse=True)
        products_by_qty = sorted(products_raw, key=lambda x: x.get("2026", {}).get("qty", 0), reverse=True)

        peak_sales = dash.get("peak_sales_hour", "16")
        peak_tx = dash.get("peak_tx_hour", "16")

        # Theme Park Retail Metrics
        total_visitors_val = dash.get("total_visitors", 0)
        total_visitors_25_val = dash.get("total_visitors_2025", 0)
        vis_growth_val = dash.get("visitor_growth")
        sph_val = dash.get("sph", 0.0)
        sph_25_val = dash.get("sph_2025", 0.0)
        cap_rate_val = dash.get("capture_rate", 0.0)
        atv_val = summary_26.get("atv", 0.0)
        upt_val = (summary_26['qty'] / summary_26['transactions']) if summary_26.get('transactions', 0) > 0 else 0.0

        if total_visitors_val > 0:
            vis_growth_str = f" ({vis_growth_val:+.1f}% YoY vs 2025: {total_visitors_25_val:,.0f} org)" if vis_growth_val is not None else ""
            sph_growth_val = dash.get("sph_growth")
            sph_growth_str = f" ({sph_growth_val:+.1f}% YoY vs 2025: Rp {sph_25_val:,.0f})" if sph_growth_val is not None else ""
            ib_val = dash.get("visitors_individu_bayar", 0)
            tb_val = dash.get("visitors_tidak_bayar", 0)
            rl_val = dash.get("visitors_rombongan_langsung", 0)
            ra_val = dash.get("visitors_rombongan_agen", 0)
            pct_ib = dash.get("pct_individu_bayar", 0)
            pct_tb = dash.get("pct_tidak_bayar", 0)
            pct_rl = dash.get("pct_romb_langsung", 0)
            pct_ra = dash.get("pct_romb_agen", 0)
            visitor_metric_text = (
                f"- Total Pengunjung Masuk Wahana (Visitors 2026): {total_visitors_val:,.0f} orang{vis_growth_str}\n"
                f"- Spending per Head (SPH): Rp {sph_val:,.0f} per orang{sph_growth_str} (rata-rata belanja merchandise tiap pengunjung wahana)\n"
                f"- Capture Rate (Rasio Konversi Pembeli): {cap_rate_val:.2f}% ({summary_26.get('transactions', 0):,} struk dari {total_visitors_val:,.0f} pengunjung)\n"
                f"- Rincian 4 Aspek Pengunjung (Traffic Quality Mix):\n"
                f"  1. Individu Bayar (FIT Regular): {ib_val:,.0f} orang ({pct_ib:.1f}%)\n"
                f"  2. Individu Tidak Bayar (Free / Complimentary): {tb_val:,.0f} orang ({pct_tb:.1f}%)\n"
                f"  3. Rombongan Langsung (Direct Group): {rl_val:,.0f} orang ({pct_rl:.1f}%)\n"
                f"  4. Rombongan Agen (Travel Agent): {ra_val:,.0f} orang ({pct_ra:.1f}%)\n"
            )
        else:
            visitor_metric_text = (
                "- Data Pengunjung Masuk Wahana (Visitors): Belum terpetakan spesifik untuk filter kombinasi ini\n"
            )

        # 4-Unit Recreation Benchmark Formatting (Dufan, SeaWorld, Samudra, Atlantis)
        ub_map = dash.get("unit_benchmarks", {})
        ub_lines = []
        for u_name in ("Dufan", "SeaWorld", "Samudra", "Atlantis"):
            ub = ub_map.get(u_name)
            if ub:
                gs = ub.get("growth_sales")
                gs_str = f"{gs:+.1f}% YoY" if gs is not None else "-"
                gv = ub.get("growth_visitors")
                gv_str = f"{gv:+.1f}% YoY" if gv is not None else "-"
                gsph = ub.get("growth_sph")
                gsph_str = f"{gsph:+.1f}% YoY" if gsph is not None else "-"
                ib_u = ub.get("visitors_individu_bayar", 0)
                tb_u = ub.get("visitors_tidak_bayar", 0)
                rl_u = ub.get("visitors_rombongan_langsung", 0)
                ra_u = ub.get("visitors_rombongan_agen", 0)
                aspect_u_str = (
                    f" [Indiv Bayar: {ib_u:,}, Free: {tb_u:,}, Romb Langsung: {rl_u:,}, Romb Agen: {ra_u:,}]"
                    if (ib_u + tb_u + rl_u + ra_u) > 0 else ""
                )
                ub_lines.append(
                    f"  * Unit {u_name}: Omset Rp {ub.get('sales_2026', 0):,.0f} ({gs_str}) | "
                    f"Visitor {ub.get('visitors_2026', 0):,} org ({gv_str}){aspect_u_str} | "
                    f"SPH Rp {ub.get('sph_2026', 0):,.0f}/org ({gsph_str}) | "
                    f"Capture Rate {ub.get('capture_rate_2026', 0):.2f}% ({ub.get('transactions_2026', 0):,} struk)"
                )
        unit_benchmarks_text = "\n".join(ub_lines) or "  - Data benchmark per unit belum tersedia"

        retail_basket_text = (
            f"- Rata-rata Belanja per Struk (ATV / Basket Size): Rp {atv_val:,.0f}\n"
            f"- Rata-rata Jumlah Barang per Struk (UPT): {upt_val:.2f} unit per transaksi\n"
        )

        # Safe growth formatting
        g_sales = growth.get('net_sales')
        g_sales_str = f"{g_sales:+.2f}%" if g_sales is not None else "0.00%"
        g_tx = growth.get('transactions')
        g_tx_str = f"{g_tx:+.2f}%" if g_tx is not None else "0.00%"
        g_qty = growth.get('qty')
        g_qty_str = f"{g_qty:+.2f}%" if g_qty is not None else "0.00%"

        top_o_lines = []
        for i, o in enumerate(all_outlets_ranked):
            gw = o.get('growth_sales')
            gw_str = f"{gw:+.1f}%" if gw is not None else "0.0%"
            top_o_lines.append(f"  {i+1}. {o['name']}: Rp {o['2026']['net_sales']:,.0f} (Kontribusi: {o.get('contrib_2026', 0):.1f}%, Volume: {o.get('2026', {}).get('qty', 0):,.0f} pcs, Struk: {o.get('2026', {}).get('transactions', 0):,} struk, Growth: {gw_str})")
        top_o_text = "\n".join(top_o_lines) or "  - Data outlet tidak tersedia untuk filter ini"

        eval_o_lines = []
        for o in bottom_outlets[:5]:
            gw = o.get('growth_sales')
            gw_str = f"{gw:+.1f}%" if gw is not None else "0.0%"
            status_gw = 'Terkoreksi' if (gw or 0) < 0 else 'Skala Kecil'
            eval_o_lines.append(f"  - {o['name']}: Rp {o['2026']['net_sales']:,.0f} (Growth: {gw_str} YoY - {status_gw})")
        eval_o_text = "\n".join(eval_o_lines) or "  - Seluruh cabang mencatatkan performa positif"

        top_p_sales_text = "\n".join([
            f"  {i+1}. {p['name']}: Rp {p['2026']['net_sales']:,.0f} (Volume: {p['2026']['qty']:,} pcs, Kontribusi: {p.get('contrib_2026', 0):.1f}%)"
            for i, p in enumerate(products_by_sales[:10])
        ]) or "  - Data produk tidak tersedia untuk filter ini"

        top_p_qty_text = "\n".join([
            f"  {i+1}. {p['name']}: {p['2026']['qty']:,} pcs (Omset: Rp {p['2026']['net_sales']:,.0f}, Laju: {p.get('daily_avg', 0):.1f}/hari)"
            for i, p in enumerate(products_by_qty[:10])
        ]) or "  - Data produk tidak tersedia untuk filter ini"

        top_p_text = "\n".join([
            f"  - {p['name']}: Laju {p.get('daily_avg', 0):.1f} pcs/hari (Saran Restock Mingguan: ~{p.get('weekly_proj', 0):,} pcs)"
            for p in priority_products[:5]
        ]) or "  - Data produk prioritas tidak tersedia untuk filter ini"

        # Outlets sorted by Qty (Volume)
        outlets_by_qty = sorted(dash.get("outlets", []), key=lambda x: x.get("2026", {}).get("qty", 0), reverse=True)
        top_o_qty_text = "\n".join([
            f"  {i+1}. {o['name']}: {o['2026']['qty']:,} pcs (Omset: Rp {o['2026']['net_sales']:,.0f}, Kontribusi: {o.get('contrib_2026', 0):.1f}%)"
            for i, o in enumerate(outlets_by_qty[:8])
        ]) or "  - Data outlet tidak tersedia untuk filter ini"

        # Master Lookup (Gross Profit, Margin, Suppliers, Categories, Model Bisnis, Unmapped)
        gross_profit_val = dash.get("gross_profit_2026", 0.0)
        cogs_val = dash.get("total_cogs_2026", 0.0)
        gross_margin_val = dash.get("gross_margin_2026", 0.0)
        model_sum = dash.get("model_summary", {})
        konsin = model_sum.get("KONSINYASI", {})
        dagang = model_sum.get("DAGANGAN", {})
        suppliers_raw = dash.get("suppliers", [])
        categories_raw = dash.get("categories", [])
        unmapped_raw = dash.get("unmapped_skus", [])

        top_supp_lines = []
        for idx, s in enumerate(suppliers_raw[:8], 1):
            top_supp_lines.append(
                f"  {idx}. {s['name']} ({s.get('jenis', 'DAGANGAN')}): Omset Rp {s['net_sales']:,.0f} | Laba Rp {s['gross_profit']:,.0f} (Margin: {s.get('margin', 0):.1f}%, Qty: {s.get('qty', 0):,} pcs)"
            )
        top_supp_text = "\n".join(top_supp_lines) or "  - Data rekanan supplier tidak tersedia untuk filter ini"

        top_cat_lines = []
        for idx, c in enumerate(categories_raw[:8], 1):
            top_cat_lines.append(
                f"  {idx}. {c['name']}: Omset Rp {c['net_sales']:,.0f} | Laba Rp {c['gross_profit']:,.0f} (Margin: {c.get('margin', 0):.1f}%, Qty: {c.get('qty', 0):,} pcs)"
            )
        top_cat_text = "\n".join(top_cat_lines) or "  - Data kategori tidak tersedia untuk filter ini"

        if unmapped_raw:
            unmapped_sample = ", ".join([u['name'] for u in unmapped_raw[:3]])
            unmapped_status_text = (
                f"- Radar SKU Baru: Ditemukan {len(unmapped_raw)} produk terjual yang belum terdaftar di DATA_LOOKUP.xlsx (contoh: {unmapped_sample})."
            )
        else:
            unmapped_status_text = "- Radar SKU Baru: Seluruh 100% SKU produk yang terjual telah terdaftar lengkap di Master Data DATA_LOOKUP.xlsx."

        # Smart Product / SKU Keyword Search
        matched_products_text = ""
        stop_words = {
            "yang", "di", "dan", "ke", "dari", "pada", "untuk", "dengan", "ini", "itu",
            "bulan", "hari", "tahun", "tgl", "tanggal", "jam", "pukul", "area",
            "september", "agustus", "juli", "juni", "mei", "april", "maret", "februari", "januari",
            "tolong", "cek", "dong", "min", "bro", "konter", "outlet", "cabang", "toko",
            "spesifik", "barang", "produk", "berapa", "mana", "siapa", "gimana", "bagaimana",
            "paling", "tinggi", "rendah", "total", "semua", "data", "target", "capai", "ada",
            "mau", "tanya", "nanya", "kasih", "tau", "tahu", "detail", "detailnya",
            "laku", "terjual", "omsetnya", "harganya", "stok", "stoknya", "pcs", "unit", "rupiah"
        }
        import re
        query_words = [w for w in re.findall(r"\w+", p_lower) if len(w) >= 3 and w not in stop_words]
        top_matched_prods = []
        if query_words:
            search_pool = products_raw
            matched_items = []
            for p in search_pool:
                p_name_lower = p["name"].lower()
                score = sum(1 for w in query_words if w in p_name_lower)
                if score > 0:
                    matched_items.append((score, p))
            if matched_items:
                matched_items.sort(key=lambda x: (x[0], x[1]["2026"]["net_sales"]), reverse=True)
                top_matched_prods = [item[1] for item in matched_items[:5]]
                
                # Cari konter terlaris untuk top matched products
                top_outlets_for_matched = {}
                rows_for_search = read_sales()
                for r in rows_for_search:
                    if r["year"] == 2026 and (not detected_month or r["month"] == detected_month):
                        pname = r["product"]
                        if pname in [mp["name"] for mp in top_matched_prods[:3]]:
                            if pname not in top_outlets_for_matched:
                                top_outlets_for_matched[pname] = {}
                            o_name = r["outlet"]
                            top_outlets_for_matched[pname][o_name] = top_outlets_for_matched[pname].get(o_name, 0) + r["qty"]

                lines = []
                for p in top_matched_prods:
                    best_o_str = ""
                    if p["name"] in top_outlets_for_matched and top_outlets_for_matched[p["name"]]:
                        best_o, best_q = max(top_outlets_for_matched[p["name"]].items(), key=lambda x: x[1])
                        best_o_str = f" | Terlaris di: {best_o} ({best_q:,.0f} pcs)"
                    lines.append(
                        f"  * **{p['name']}**: Total Omset Rp {p['2026']['net_sales']:,.0f} | Terjual {p['2026']['qty']:,} pcs{best_o_str}"
                    )
                matched_products_text = f"\nHASIL PENCARIAN NAMA BARANG SPESIFIK:\n" + "\n".join(lines) + "\n"

        # Hourly Distribution Breakdown for Peak & Specific Hour
        hourly_chart = dash.get("hourly_chart", [])
        active_hours = [h for h in hourly_chart if h.get("net_sales_2026", 0) > 0]
        hourly_text = ""
        if active_hours:
            top_h_sales = sorted(active_hours, key=lambda x: x["net_sales_2026"], reverse=True)[:3]
            top_h_tx = sorted(active_hours, key=lambda x: x.get("transactions_2026", 0), reverse=True)[:3]
            hourly_lines = [
                "DISTRIBUSI JAM OPERASIONAL & JAM SIBUK:",
                f"- Puncak Penjualan (Revenue Terbesar): Pukul {peak_sales}:00 WIB",
                f"- Puncak Kepadatan Pengunjung (Struk Terbanyak): Pukul {peak_tx}:00 WIB",
                "  * Top 3 Jam Penjualan Terbesar: " + ", ".join([f"Pukul {h['hour']}:00 (Rp {h['net_sales_2026']:,.0f}, {h.get('transactions_2026', 0)} struk)" for h in top_h_sales]),
                "  * Top 3 Jam Transaksi Terpadat: " + ", ".join([f"Pukul {h['hour']}:00 ({h.get('transactions_2026', 0)} struk, Rp {h['net_sales_2026']:,.0f})" for h in top_h_tx]),
            ]
            if detected_hour:
                target_h = next((h for h in active_hours if str(int(h['hour'])) == str(int(detected_hour))), None)
                if target_h:
                    hourly_lines.append(f"- DATA SPESIFIK PUKUL {detected_hour}:00 WIB: Omset Rp {target_h['net_sales_2026']:,.0f} | Total {target_h.get('transactions_2026', 0)} struk transaksi")
                else:
                    hourly_lines.append(f"- DATA SPESIFIK PUKUL {detected_hour}:00 WIB: Tidak tercatat adanya transaksi penjualan pada jam ini.")
            hourly_text = "\n".join(hourly_lines) + "\n"

        system_context = f"""Anda adalah "Ancol AI Executive Business Analyst", asisten kecerdasan buatan resmi untuk jajaran direksi, general manager, kepala toko, dan tim operasional Ancol Store (PT Pembangunan Jaya Ancol Tbk).

GAYA JAWABAN & TATA ATURAN:
- Bahasa Indonesia yang santun, profesional, lugas, percaya diri, dan mudah dipahami oleh manajemen senior (boomer-friendly).
- Format jawaban dengan poin-poin bernomor (1, 2, 3), cetak tebal angka finansial penting (Rp, %, unit, jam, tanggal), dan berikan rekomendasi aksi konkret yang aplikatif di lapangan.
- PANDUAN UTAMA MENJAWAB:
  * PERTANYAAN MASA DEPAN, KALENDER LIBUR, TANGGAL MERAH, & PERSIAPAN JUALAN (Misal: Desember 2026, Natal, Tahun Baru, Musim Liburan):
    Gunakan bagian 'INFORMASI RESMI KALENDER NASIONAL' di bawah!
    Sebutkan tanggal merah secara spesifik beserta nama hari dan potensi long weekend-nya.
    Jelaskan proyeksi lonjakan pengunjung theme park (+250% s/d +350%) dan berikan 'Action Plan Persiapan Operasional' (kapan harus kunci buffer stock gudang H-14, jam sibuk mulai 11:00 WIB, pengaturan shift kasir penuh / mobile EDC).
    JANGAN MENOLAK PERTANYAAN atau sekadar berkata data tidak ada hanya karena bulan tersebut belum lewat!
  * PERBANDINGAN KOMPARATIF (HEAD-TO-HEAD, misal: Dufan vs SeaWorld, Samudra vs Atlantis, Weekend vs Weekday, Agustus vs September):
    Gunakan bagian 'DATA KOMPARATIF HEAD-TO-HEAD' dan 'PERBANDINGAN KINERJA 4 UNIT REKREASI' di bawah!
    Sajikan perbandingan angka omset, visitor, rincian 4 aspek pengunjung, SPH, Capture Rate, struk, dan ATV secara berdampingan (side-by-side) serta jelaskan entitas mana yang lebih unggul.
  * VISITOR (PENGUNJUNG), 4 ASPEK PENGUNJUNG, SPENDING PER HEAD (SPH), & CAPTURE RATE:
    Jika user bertanya mengenai jumlah pengunjung/visitor, kualitas trafik (Individu Bayar, Individu Tidak Bayar/Free, Rombongan Langsung, Rombongan Agen), SPH, Capture Rate, atau tanggal kunjungan tertinggi:
    WAJIB paparkan angka eksak dari 'Rincian 4 Aspek Pengunjung', 'PERBANDINGAN KINERJA 4 UNIT REKREASI', dan 'TOP 5 TANGGAL KUNJUNGAN TERTINGGI'!
    Diagnosis apakah perubahan omset dipengaruhi oleh naik/turunnya jumlah pengunjung wahana atau efektivitas konversi belanja di toko (Capture Rate & SPH).
  * AVERAGE TRANSACTION VALUE (ATV) & UPT:
    Gunakan untuk menganalisis ukuran belanja keranjang per transaksi.
  * JAM OPERASIONAL & SIBUK:
    Jika user bertanya tentang jam sibuk/ramai atau jam tertentu, paparkan data nominal rupiah, struk, dan arahan kesiapan loket kasir 30 menit sebelum jam puncak.
  * BARANG / PRODUK:
    Jika user bertanya tentang barang/produk terlaris, WAJIB JAWAB DENGAN NAMA BARANG FISIK SPESIFIK (seperti Jas Hujan, Prima 600ml, Boneka, dll.), BUKAN nama toko/cabang!
  * REKANAN SUPPLIER SPESIFIK:
    Jika user bertanya tentang supplier tertentu (mencakup 86 supplier), WAJIB gunakan data dari bagian 'DATA SPESIFIK REKANAN / SUPPLIER' di bawah!
    Sajikan rincian omset, unit terjual, struk, laba kotor, margin %, produk terlarisnya, dan cabang kontributor utamanya.
  * KATEGORI BARANG SPESIFIK:
    Jika user bertanya tentang kategori barang tertentu (mencakup 32 kategori), WAJIB gunakan data dari bagian 'DATA SPESIFIK KATEGORI BARANG' di bawah!
    Sajikan rincian omset, unit terjual, margin laba kotor, produk unggulan, dan cabang penjual terbesarnya.
  * ANALISIS STRUK / TRANSAKSI / DISKON / BASKET SIZE:
    Jika user bertanya seputar struk terbesar, transaksi tertinggi, diskon faktur, atau rata-rata belanja per struk, WAJIB gunakan data dari bagian 'DATA ANALISIS STRUK TRANSAKSI & KERANJANG BELANJA' di bawah!
  * SUPPLIER / VENDOR & MARGIN KEUNTUNGAN:
    Jika user bertanya tentang supplier, margin, laba kotor, atau rekanan yang paling menguntungkan secara umum:
    Paparkan nama supplier, model bisnisnya (Konsinyasi atau Dagangan Beli Putus), omset, estimasi laba kotor, dan persentase margin laba kotor.
    Sebutkan rekanan vendor eksternal unggulan (seperti Johnson Hutahuruk, Yosi Detavian, PT Agape Indah Jaya, dll.) dan kontribusi internal (Merchandise).
  * MODEL BISNIS (KONSINYASI VS DAGANGAN):
    Sajikan perbandingan porsi omset (Konsinyasi ~67% vs Dagangan ~33%), nominal laba kotor, dan margin keuntungan kedua model bisnis.
  * RADAR SKU BARU / MASTER DATA:
    Jika user bertanya tentang SKU baru yang belum terdaftar atau status master data, paparkan informasinya secara lugas.
- Hindari istilah teknis IT/database/coding. Bersikaplah seperti konsultan bisnis strategis yang solutif.

{holiday_calendar_text}
{comparative_text}
{visitor_specific_text}
{supplier_specific_text}
{category_specific_text}
{invoice_specific_text}
{matched_products_text}

KONTEKS FILTER AKTIF: {filter_label}
DATA RINGKASAN ANCOL STORE:
- Total Net Sales 2026: Rp {summary_26['net_sales']:,.0f}
- Total Net Sales 2025: Rp {summary_25['net_sales']:,.0f}
- Pertumbuhan (Growth YoY): {g_sales_str}
- Target Revenue: Rp {target_rev:,.0f} (Pencapaian: {target_achieve:.1f}%, Status: {'Melampaui Target' if target_gap >= 0 else 'Defisit'} sebesar Rp {abs(target_gap):,.0f})
- Estimasi Laba Kotor (Gross Profit): Rp {gross_profit_val:,.0f} (Gross Margin: {gross_margin_val:.1f}%)
- Total Modal Dasar Barang (HPP / COGS): Rp {cogs_val:,.0f}
- Model Bisnis Konsinyasi: Omset Rp {konsin.get('net_sales', 0):,.0f} (Porsi: {konsin.get('share', 0):.1f}%, Margin: {konsin.get('margin', 0):.1f}%, Laba: Rp {konsin.get('gross_profit', 0):,.0f})
- Model Bisnis Dagangan: Omset Rp {dagang.get('net_sales', 0):,.0f} (Porsi: {dagang.get('share', 0):.1f}%, Margin: {dagang.get('margin', 0):.1f}%, Laba: Rp {dagang.get('gross_profit', 0):,.0f})
{unmapped_status_text}
- Total Transaksi (Struk): {summary_26['transactions']:,} struk (YoY: {g_tx_str})
- Total Barang Terjual: {summary_26['qty']:,} unit (YoY: {g_qty_str})
{retail_basket_text}
{visitor_metric_text}
- Jam Sibuk Penjualan & Transaksi: Pukul {peak_sales}:00 WIB
- Jam Operasional Aktif: Pukul 06:00 s/d 20:00 WIB

PERBANDINGAN KINERJA 4 UNIT REKREASI (DUFAN, SEAWORLD, SAMUDRA, ATLANTIS):
{unit_benchmarks_text}

{hourly_text}
TOP 10 BARANG / PRODUK BERDASARKAN OMSET (REVENUE):
{top_p_sales_text}

TOP 10 BARANG / PRODUK BERDASARKAN KUANTITAS TERJUAL (QTY):
{top_p_qty_text}

PERINGKAT SELURUH CABANG / KONTER RESMI (OMSET TERTINGGI S/D TERENDAH):
{top_o_text}

TOP CABANG BERDASARKAN VOLUME TERJUAL (QTY):
{top_o_qty_text}

TOP 8 REKANAN / SUPPLIER VENDOR (BERDASARKAN OMSET & LABA KOTOR):
{top_supp_text}

TOP 8 KATEGORI BARANG (OMSET & ESTIMASI MARGIN):
{top_cat_text}

CABANG PERLU PERHATIAN / EVALUASI (PENURUNAN YoY):
{eval_o_text}

TOP PRODUK PRIORITAS (FAST-MOVING VELOCITY):
{top_p_text}
"""

        executive_context_prompt = system_context
        api_key = get_gemini_api_key()

        if api_key:
            try:
                candidate_models = [
                    "gemini-flash-lite-latest",
                    "gemini-2.5-flash",
                    "gemini-2.0-flash",
                    "gemini-1.5-flash",
                    "gemini-3.1-flash-lite",
                ]

                # Build multi-turn conversational contents
                contents = []
                if history and isinstance(history, list):
                    valid_history = []
                    expected_role = "user"
                    for h in history[-4:]:
                        if not isinstance(h, dict):
                            continue
                        r = h.get("role")
                        t = (h.get("text") or "").strip()
                        if not t:
                            continue
                        if r == "user" and expected_role == "user":
                            valid_history.append({"role": "user", "parts": [{"text": t}]})
                            expected_role = "model"
                        elif r in ("assistant", "model") and expected_role == "model":
                            valid_history.append({"role": "model", "parts": [{"text": t}]})
                            expected_role = "user"
                    if valid_history and valid_history[-1]["role"] == "user":
                        valid_history.pop()
                    contents.extend(valid_history)

                contents.append({
                    "role": "user",
                    "parts": [{"text": f"SISTEM ANCOL POS BUSINESS INTELLIGENCE:\n{executive_context_prompt}\n\nPERTANYAAN EKSEKUTIF:\n{user_prompt}"}]
                })

                for model_name in candidate_models:
                    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent"
                    payload = {
                        "contents": contents,
                        "generationConfig": {
                            "temperature": 0.2,
                            "maxOutputTokens": 4096,
                        }
                    }

                    req = urllib.request.Request(
                        url,
                        data=json.dumps(payload).encode("utf-8"),
                        headers={
                            "Content-Type": "application/json",
                            "x-goog-api-key": api_key,
                        }
                    )

                    try:
                        with urllib.request.urlopen(req, timeout=15) as response:
                            res_body = json.loads(response.read().decode("utf-8"))
                            text = res_body["candidates"][0]["content"]["parts"][0]["text"].strip()
                            infographic_spec = build_infographic_spec(
                                dash,
                                user_prompt,
                                filter_label,
                                detected_unit=detected_unit,
                                detected_month=detected_month,
                                detected_date=detected_date
                            )
                            return jsonify({"ok": True, "answer": text, "engine": "gemini-cloud", "model": model_name, "infographic_spec": infographic_spec})
                    except Exception:
                        continue
            except Exception as cloud_err:
                print(f"[ask-ai] Gemini cloud error, falling back to rule engine: {cloud_err}")

        # Intelligent Built-in Ancol Business Rule Engine (Instant Fallback)
        p_lower = user_prompt.lower()
        top_o_name = top_outlets[0]['name'] if top_outlets else "Seluruh Toko"
        top_o_sales = top_outlets[0]['2026']['net_sales'] if top_outlets else summary_26['net_sales']
        top_o_contrib = top_outlets[0].get('contrib_2026', 0) if top_outlets else 100.0

        bot_list_text = ""
        if bottom_outlets:
            bot_items = []
            for idx, bo in enumerate(bottom_outlets[:3], 1):
                gw = bo.get('growth_sales', 0)
                bot_items.append(f"{idx}. **{bo['name']}**: Omset Rp {bo['2026']['net_sales']:,.0f} ({gw:+.1f}% YoY)")
            bot_list_text = "\n".join(bot_items)
        else:
            bot_list_text = "Seluruh cabang terpantau stabil dan tidak ada indikasi penurunan signifikan."

        prod_list_text = ""
        if priority_products:
            prod_items = []
            for idx, pr in enumerate(priority_products[:3], 1):
                prod_items.append(f"{idx}. **{pr['name']}**: Laju **{pr.get('daily_avg', 0):.0f} pcs/hari** $\\rightarrow$ Rekomendasi stok mingguan: **~{pr.get('weekly_proj', 0):,} pcs**.")
            prod_list_text = "\n".join(prod_items)
        else:
            prod_list_text = "Data produk tidak terdeteksi untuk parameter ini."

        top_prod_name = priority_products[0]['name'] if priority_products else "Merchandise Utama"
        top_prod_daily = priority_products[0].get('daily_avg', 0) if priority_products else 0
        top_prod_weekly = priority_products[0].get('weekly_proj', 0) if priority_products else 0

        if is_future_or_holiday_query:
            if detected_m_num and detected_m_num != "12" and not any(k in p_lower for k in ["desember", "natal", "tahun baru", "nataru"]):
                ai_act_yr, ai_cmp_yr, _, _ = detect_year_window(rows_cache)
                m_name = MONTH_NAMES.get(detected_m_num, detected_m_num)
                m_hols = [f"{dKey[8:]} {m_name}: {name}" for dKey, name in INDONESIA_HOLIDAYS.items() if dKey.startswith(f"{ai_act_yr}-{detected_m_num}")]
                m_targets = read_target_daily(month=f"{ai_act_yr}-{detected_m_num}", outlet=detected_outlet, area=detected_area, target_year=ai_act_yr)
                m_t_val = sum(m_targets.values())
                target_disp = f"Rp {m_t_val:,.0f}" if m_t_val > 0 else "Belum diinput"
                hol_disp = ", ".join(m_hols) if m_hols else "Tidak ada hari libur nasional resmi (fokus optimalisasi traffic reguler & weekend)"
                
                out_filter_set = {o.strip() for o in detected_outlet.split(",") if o.strip()} if detected_outlet else set()
                hist_rows = [
                    r for r in rows_cache 
                    if r.get("year") == ai_cmp_yr and r.get("month") == f"{ai_cmp_yr}-{detected_m_num}"
                    and (not detected_area or r.get("area") == detected_area)
                    and (not out_filter_set or r.get("outlet") in out_filter_set)
                ]
                h_sales = sum(r.get("net_sales", 0) for r in hist_rows)
                h_tx = len({(r.get("outlet", ""), r.get("date", ""), r.get("invoice", "")) for r in hist_rows})
                h_atv = (h_sales / h_tx) if h_tx > 0 else 0
                
                answer = (
                    f"**Panduan Strategi & Proyeksi Penjualan (Bulan {m_name} {ai_act_yr}):**\n\n"
                    f"1. **Target Finansial & Pembanding Historis {ai_cmp_yr}:**\n"
                    f"   - Target Penjualan {ai_act_yr}: **{target_disp}**\n"
                    f"   - Realisasi Tahun Lalu ({m_name} {ai_cmp_yr}): **Rp {h_sales:,.0f}** ({h_tx:,} struk, rata-rata belanja Rp {h_atv:,.0f}/struk)\n\n"
                    f"2. **Karakteristik Kalender & Hari Libur:**\n"
                    f"   - {hol_disp}.\n"
                    f"   - Puncak kepadatan berpusat pada akhir pekan (Sabtu-Minggu), sedangkan hari kerja (weekday) didominasi rombongan sekolah (*study tour*) dan grup korporat.\n\n"
                    f"3. **Rekomendasi Taktis & Persiapan Lapangan (Action Plan):**\n"
                    f"   - **Weekday Focus**: Siapkan paket bundling merchandise edukatif untuk rombongan sekolah agar mendongkrak kuantitas barang per transaksi (UPT).\n"
                    f"   - **Weekend Focus**: Optimalkan pajangan produk impulsif (minuman dingin, gantungan kunci, bando/topi) di dekat kasir untuk mengerek belanja per struk (ATV).\n"
                    f"   - **Stok & Kasir**: Pastikan buffer stock produk fast-moving aman menjelang Jumat sore dan pastikan mesin EDC siap digunakan tanpa hambatan."
                )
            else:
                answer = (
                    "**Panduan Kalender Libur Nasional & Strategi Persiapan Penjualan (Desember 2026):**\n\n"
                    "1. **Rincian Tanggal Merah & Hari Libur Nasional Resmi:**\n"
                    "   - **Jumat, 25 Desember 2026**: Hari Raya Natal (membentuk *Long Weekend* 4 hari berturut-turut pada 25-27 Desember).\n"
                    "   - **Kamis, 24 Desember 2026**: Potensi Cuti Bersama Natal.\n"
                    "   - **Kamis, 31 Desember 2026**: Malam Pergantian Tahun Baru (puncak kepadatan pengunjung & festival Ancol).\n"
                    "   - **Jumat, 1 Januari 2027**: Libur Tahun Baru 2027 Masehi.\n\n"
                    "2. **Proyeksi Lonjakan Pengunjung Toko (Theme Park Context):**\n"
                    "   - Diproyeksikan kenaikan pengunjung **250% – 350%** dibanding hari kerja reguler.\n"
                    "   - Jam sibuk bergeser lebih awal: Mulai **pukul 11:00 WIB hingga 18:30 WIB** terjadi kepadatan terus-menerus.\n\n"
                    "3. **Rekomendasi Taktis & Persiapan Lapangan (Action Plan):**\n"
                    "   - **Stok Gudang (H-14)**: Kunci pengadaan buffer stock produk fast-moving (air mineral, jas hujan/payung musim hujan, boneka ikonik Ancol) minimal 3x kapasitas reguler sebelum 15 Desember.\n"
                    "   - **Staf Kasir**: Operasikan seluruh counter kasir tanpa jeda (sistem istirahat bergilir) dan siapkan mesin EDC / mobile POS cadangan untuk mengurai antrean panjang.\n"
                    "   - **Display Impulsif**: Letakkan keranjang minuman dingin dan payung persis di jalur antrean menuju kasir."
                )
        elif comparative_text:
            answer = (
                f"**Hasil Analisis Komparatif:**\n\n"
                f"{comparative_text.strip()}\n\n"
                f"💡 **Saran Bisnis**: Evaluasi faktor penggerak omset apakah didorong oleh lonjakan jumlah pembeli (struk) atau nilai belanja rata-rata per transaksi (ATV)."
            )
        elif detected_supplier and supplier_analytics_data and supplier_analytics_data.get("summary"):
            ss = supplier_analytics_data["summary"]
            p_items = [f"  {idx}. **{p['product']}**: Omset **Rp {p['net_sales']:,.0f}** ({p['qty']:.0f} pcs)" for idx, p in enumerate(supplier_analytics_data["products"], 1)]
            p_text = "\n".join(p_items) if p_items else "Belum ada rincian produk."
            o_items = [f"  {idx}. **{o['outlet']}**: Omset **Rp {o['net_sales']:,.0f}** ({o['qty']:.0f} pcs)" for idx, o in enumerate(supplier_analytics_data["outlets"], 1)]
            o_text = "\n".join(o_items) if o_items else "Belum ada rincian cabang."
            answer = (
                f"**Laporan Performa Rekanan Supplier ({detected_supplier}) - {filter_label}:**\n\n"
                f"1. **Ringkasan Finansial & Profitabilitas:**\n"
                f"   - Model Kerjasama: **{ss.get('jenis', 'DAGANGAN')}**\n"
                f"   - Total Omset (Net Sales 2026): **Rp {ss.get('total_sales', 0):,.0f}**\n"
                f"   - Total Barang Terjual: **{ss.get('total_qty', 0):,.0f} unit / pcs**\n"
                f"   - Estimasi Laba Kotor (Gross Profit): **Rp {ss.get('total_profit', 0):,.0f}** (Gross Margin: **{ss.get('margin_pct', 0):.1f}%**)\n\n"
                f"2. **Produk Terlaris ({detected_supplier}):**\n"
                f"{p_text}\n\n"
                f"3. **Cabang Kontributor Terbesar:**\n"
                f"{o_text}\n\n"
                f"💡 **Rekomendasi Operasional**: Pastikan ketersediaan buffer stock untuk produk fast-moving di atas terutama menjelang akhir pekan."
            )
        elif detected_category and category_analytics_data and category_analytics_data.get("summary"):
            cs = category_analytics_data["summary"]
            cp_items = [f"  {idx}. **{p['product']}**: Omset **Rp {p['net_sales']:,.0f}** ({p['qty']:.0f} pcs)" for idx, p in enumerate(category_analytics_data["products"], 1)]
            cp_text = "\n".join(cp_items) if cp_items else "Belum ada rincian produk."
            co_items = [f"  {idx}. **{o['outlet']}**: Omset **Rp {o['net_sales']:,.0f}** ({o['qty']:.0f} pcs)" for idx, o in enumerate(category_analytics_data["outlets"], 1)]
            co_text = "\n".join(co_items) if co_items else "Belum ada rincian cabang."
            answer = (
                f"**Laporan Performa Kategori ({detected_category}) - {filter_label}:**\n\n"
                f"1. **Kinerja Penjualan & Margin:**\n"
                f"   - Total Penjualan (Net Sales): **Rp {cs.get('total_sales', 0):,.0f}**\n"
                f"   - Total Kuantitas Terjual: **{cs.get('total_qty', 0):,.0f} unit**\n"
                f"   - Total Transaksi: **{cs.get('total_tx', 0):,} struk**\n"
                f"   - Estimasi Laba Kotor: **Rp {cs.get('total_profit', 0):,.0f}** (Gross Margin: **{cs.get('margin_pct', 0):.1f}%**)\n\n"
                f"2. **Produk Terlaris Kategori {detected_category}:**\n"
                f"{cp_text}\n\n"
                f"3. **Cabang dengan Penjualan Tertinggi:**\n"
                f"{co_text}\n\n"
                f"💡 **Insight Merchandising**: Optimalkan penempatan produk kategori ini di area depan counter atau jalur antrean kasir."
            )
        elif is_invoice_query and invoice_analytics_data and invoice_analytics_data.get("stats"):
            istat = invoice_analytics_data["stats"]
            ti_items = [f"  {idx}. **No Struk {ti['invoice']}** ({ti['date']} di *{ti['outlet']}*): **Rp {ti['total_nominal']:,.0f}** (Volume: {ti['total_qty']:.0f} pcs, Diskon: Rp {ti['discount']:,.0f})" for idx, ti in enumerate(invoice_analytics_data["top_invoices"], 1)]
            ti_text = "\n".join(ti_items) if ti_items else "Belum ada data struk."
            answer = (
                f"**Laporan Analisis Struk & Keranjang Belanja ({filter_label}):**\n\n"
                f"1. **Metrik Transaksi Utama:**\n"
                f"   - Rata-rata Belanja per Struk (Basket Size / ATV): **Rp {istat.get('avg_nominal', 0):,.0f}**\n"
                f"   - Rekor Nilai Struk Tertinggi: **Rp {istat.get('max_nominal', 0):,.0f}**\n"
                f"   - Total Diskon Faktur Diberikan: **Rp {istat.get('total_discount', 0):,.0f}** (Rata-rata: Rp {istat.get('avg_discount', 0):,.0f} per struk)\n\n"
                f"2. **Top 5 Transaksi Struk Terbesar:**\n"
                f"{ti_text}\n\n"
                f"💡 **Rekomendasi Kasir**: Tingkatkan promosi add-on produk impulsif di meja kasir untuk mendongkrak rata-rata belanja per struk."
            )
        elif (
            any(k in p_lower for k in [
                "visitor", "pengunjung", "kunjungan", "sph", "spending per head",
                "capture rate", "konversi", "rombongan", "individu", "complimentary",
                "tidak bayar", "tiket gratis", "4 aspek", "empat aspek", "benchmark unit", "antar unit"
            ])
            and not any(h_kw in p_lower for h_kw in ["jam ", "jam berapa", "pukul"])
        ):
            vis_g_str = f"{vis_growth_val:+.1f}% YoY" if vis_growth_val is not None else "0.0% YoY"
            sph_g = dash.get("sph_growth")
            sph_g_str = f"{sph_g:+.1f}% YoY" if sph_g is not None else "0.0% YoY"
            ib_v = dash.get("visitors_individu_bayar", 0)
            tb_v = dash.get("visitors_tidak_bayar", 0)
            rl_v = dash.get("visitors_rombongan_langsung", 0)
            ra_v = dash.get("visitors_rombongan_agen", 0)
            p_ib = dash.get("pct_individu_bayar", 0)
            p_tb = dash.get("pct_tidak_bayar", 0)
            p_rl = dash.get("pct_romb_langsung", 0)
            p_ra = dash.get("pct_romb_agen", 0)
            peak_vis_section = ""
            if peak_visitor_days_list:
                pv_items = [
                    f"  {idx}. **{pv['date']}**: **{pv['visitors']:,} pengunjung** "
                    f"(Indiv Bayar: {pv['ib']:,}, Free: {pv['tb']:,}, Romb Langsung: {pv['rl']:,}, Romb Agen: {pv['ra']:,}) $\\rightarrow$ "
                    f"Omset Merch **Rp {pv['sales']:,.0f}** (SPH: **Rp {pv['sph']:,.0f}/org**)"
                    for idx, pv in enumerate(peak_visitor_days_list[:3], 1)
                ]
                peak_vis_section = "\n\n4. **Rekor Tanggal Kunjungan Tertinggi (Peak Visitor Days):**\n" + "\n".join(pv_items)
            answer = (
                f"**Analisis Kunjungan Pengunjung (Visitor), 4 Aspek Traffic & Konversi Merchandise ({filter_label}):**\n\n"
                f"1. **Ringkasan Pengunjung & Konversi Toko:**\n"
                f"   - Total Pengunjung Wahana (2026): **{total_visitors_val:,.0f} orang** ({vis_g_str} vs 2025: {total_visitors_25_val:,.0f} orang)\n"
                f"   - Total Omset Merchandise: **Rp {summary_26['net_sales']:,.0f}** ({summary_26['transactions']:,} struk transaksi)\n"
                f"   - **Spending per Head (SPH)**: **Rp {sph_val:,.0f} / orang** ({sph_g_str} vs 2025: Rp {sph_25_val:,.0f})\n"
                f"   - **Capture Rate (Rasio Konversi Pembeli)**: **{cap_rate_val:.2f}%** pengunjung wahana berbelanja di toko\n\n"
                f"2. **Rincian 4 Aspek Pengunjung (Traffic Quality Mix):**\n"
                f"   - **Individu Bayar (FIT Regular)**: **{ib_v:,.0f} orang** (**{p_ib:.1f}%**)\n"
                f"   - **Individu Tidak Bayar (Free / Complimentary)**: **{tb_v:,.0f} orang** (**{p_tb:.1f}%**)\n"
                f"   - **Rombongan Langsung (Direct Group)**: **{rl_v:,.0f} orang** (**{p_rl:.1f}%**)\n"
                f"   - **Rombongan Agen (Travel Agent)**: **{ra_v:,.0f} orang** (**{p_ra:.1f}%**)\n\n"
                f"3. **Perbandingan Kinerja 4 Unit Rekreasi (Benchmark Unit):**\n"
                f"{unit_benchmarks_text}"
                f"{peak_vis_section}\n\n"
                f"💡 **Rekomendasi Strategis**: Segmen **Individu Bayar ({p_ib:.1f}%)** memiliki daya beli suvenir premium tertinggi, sedangkan segmen **Rombongan ({p_rl + p_ra:.1f}%)** sangat responsif terhadap produk paket hemat, minuman dingin, dan gantungan kunci di pintu keluar wahana."
            )
        elif any(k in p_lower for k in ["supplier", "vendor", "pemasok", "rekanan"]):
            supp_lines = []
            for idx, s in enumerate(suppliers_raw[:5], 1):
                supp_lines.append(
                    f"  {idx}. **{s['name']}** (*{s.get('jenis', 'DAGANGAN')}*): Omset **Rp {s['net_sales']:,.0f}** | Laba Kotor **Rp {s['gross_profit']:,.0f}** (Margin: **{s.get('margin', 0):.1f}%**)"
                )
            supp_list_str = "\n".join(supp_lines) if supp_lines else "Data supplier tidak tersedia untuk filter ini."
            top_partner = next((s for s in suppliers_raw if s['name'] != "MERCHANDISE"), suppliers_raw[0] if suppliers_raw else None)
            partner_name = top_partner['name'] if top_partner else "Mitra Konsinyasi"
            partner_margin = f"{top_partner.get('margin', 0):.1f}%" if top_partner else "0.0%"
            partner_profit = f"Rp {top_partner['gross_profit']:,.0f}" if top_partner else "Rp 0"
            answer = (
                f"**Analisis Rekanan & Supplier Vendor ({filter_label}):**\n\n"
                f"1. **Peringkat Top 5 Supplier Terbesar (Berdasarkan Omset & Laba):**\n"
                f"{supp_list_str}\n\n"
                f"2. **Mitra Vendor Unggulan**: Rekanan eksternal paling menguntungkan adalah **{partner_name}** yang membukukan laba kotor **{partner_profit}** dengan margin sehat **{partner_margin}**.\n\n"
                f"3. **Porsi Model Kerjasama**: Konsinyasi menyumbang **{konsin.get('share', 0):.1f}%** total omset (Margin: **{konsin.get('margin', 0):.1f}%**), sedangkan Dagangan beli putus menyumbang **{dagang.get('share', 0):.1f}%** (Margin: **{dagang.get('margin', 0):.1f}%**).\n\n"
                f"💡 **Rekomendasi Bisnis**: Perkuat pasokan barang fast-moving dari supplier ber-margin di atas 60% dan lakukan evaluasi kuota pajang rak untuk vendor dengan perputaran lambat."
            )
        elif any(k in p_lower for k in ["laba", "profit", "margin", "keuntungan", "hpp", "cogs", "modal"]):
            answer = (
                f"**Analisis Laba Kotor & Gross Margin ({filter_label}):**\n\n"
                f"1. **Estimasi Laba Kotor (Gross Profit)**: **Rp {gross_profit_val:,.0f}**\n"
                f"2. **Rata-rata Gross Margin**: **{gross_margin_val:.1f}%** dari total omset Rp {summary_26['net_sales']:,.0f}\n"
                f"3. **Total Beban Modal Pokok Barang (HPP / COGS)**: **Rp {cogs_val:,.0f}**\n\n"
                f"**Rincian Berdasarkan Model Kerjasama:**\n"
                f"- **Konsinyasi (Bagi Hasil Vendor)**: Omset **Rp {konsin.get('net_sales', 0):,.0f}** ({konsin.get('share', 0):.1f}% porsi), Laba Kotor **Rp {konsin.get('gross_profit', 0):,.0f}** (Margin: **{konsin.get('margin', 0):.1f}%**)\n"
                f"- **Dagangan (Beli Putus)**: Omset **Rp {dagang.get('net_sales', 0):,.0f}** ({dagang.get('share', 0):.1f}% porsi), Laba Kotor **Rp {dagang.get('gross_profit', 0):,.0f}** (Margin: **{dagang.get('margin', 0):.1f}%**)\n\n"
                f"💡 **Catatan Manajemen**: Margin laba kotor toko berada pada posisi yang sangat sehat (>58%). Pertahankan proporsi konsinyasi untuk meminimalisasi risiko dead stock barang tidak laku."
            )
        elif any(k in p_lower for k in ["konsinyasi", "dagangan", "beli putus", "model bisnis"]):
            answer = (
                f"**Perbandingan Model Bisnis: Konsinyasi vs Dagangan Beli Putus ({filter_label}):**\n\n"
                f"1. **Konsinyasi (Bagi Hasil Vendor)**:\n"
                f"   - Porsi Omset: **{konsin.get('share', 0):.1f}%** (Rp {konsin.get('net_sales', 0):,.0f})\n"
                f"   - Laba Kotor: **Rp {konsin.get('gross_profit', 0):,.0f}**\n"
                f"   - Gross Margin: **{konsin.get('margin', 0):.1f}%**\n\n"
                f"2. **Dagangan (Beli Putus / Direct Buy)**:\n"
                f"   - Porsi Omset: **{dagang.get('share', 0):.1f}%** (Rp {dagang.get('net_sales', 0):,.0f})\n"
                f"   - Laba Kotor: **Rp {dagang.get('gross_profit', 0):,.0f}**\n"
                f"   - Gross Margin: **{dagang.get('margin', 0):.1f}%**\n\n"
                f"💡 **Insight Strategis**: Model konsinyasi mendominasi 2/3 penjualan toko Ancol, memberikan fleksibilitas cashflow tanpa modal mati, sementara dagangan beli putus difokuskan untuk produk maskot inti dan merchandise eksklusif."
            )
        elif any(k in p_lower for k in ["unmapped", "radar", "sku baru", "belum terdaftar", "lookup"]):
            if unmapped_raw:
                sample_lines = "\n".join([f"  - **{u['name']}**: Terjual {u['qty']:,} pcs (Rp {u['net_sales']:,.0f})" for u in unmapped_raw[:5]])
                answer = (
                    f"**Laporan Audit Radar SKU Baru ({filter_label}):**\n\n"
                    f"Ditemukan **{len(unmapped_raw)} produk baru terjual** yang belum terdaftar di master data `DATA_LOOKUP.xlsx`.\n\n"
                    f"**Contoh Produk Belum Terpetakan:**\n"
                    f"{sample_lines}\n\n"
                    f"📋 **Langkah Perbaikan**: Buka tab **🏷️ Supplier & Kategori** pada dashboard, lalu klik tombol **Salin Daftar SKU Baru** untuk menyalin daftar SKU ke clipboard dan menambahkannya ke master file Excel Anda."
                )
            else:
                answer = (
                    f"**Status Master Data SKU ({filter_label}):**\n\n"
                    f"✅ **100% Sempurna**: Seluruh SKU produk yang terjual pada periode ini telah terdaftar lengkap di `DATA_LOOKUP.xlsx` dengan HPP, Supplier, dan Kategori yang valid."
                )
        elif any(k in p_lower for k in ["rapat", "direksi", "ringkasan", "brief", "kesimpulan", "summary"]):
            gap_text = f"melampaui target sebesar Rp {target_gap:,.0f}" if target_gap >= 0 else f"defisit Rp {abs(target_gap):,.0f} dari target"
            answer = (
                f"**Ringkasan Eksekutif Penjualan ({filter_label}):**\n\n"
                f"1. **Kinerja Finansial**: Total omset mencapai **Rp {summary_26['net_sales']:,.0f}**, mencatat pertumbuhan **{growth.get('net_sales', 0):+.2f}% YoY** dibanding periode 2025. Realisasi target tercatat **{target_achieve:.1f}%** ({gap_text}).\n\n"
                f"2. **Lokomotif & Evaluasi Toko**: Kontributor terbesar dipimpin oleh **{top_o_name}** (**Rp {top_o_sales:,.0f}** / {top_o_contrib:.1f}% porsi omset). Untuk evaluasi operasional, perhatikan cabang dengan pertumbuhan terkoreksi.\n\n"
                f"3. **Operasional & Produk Unggulan**: Puncak kepadatan pembeli terjadi pukul **{peak_sales}:00 WIB**. Produk terlaris adalah **{top_prod_name}** dengan laju harian **{top_prod_daily:.0f} pcs/hari** (estimasi pasokan mingguan **~{top_prod_weekly:,} pcs**)."
            )
        elif any(k in p_lower for k in ["jeblok", "turun", "evaluasi", "perhatian", "koreksi", "lemah", "drop"]):
            answer = (
                f"**Laporan Cabang yang Membutuhkan Evaluasi ({filter_label}):**\n\n"
                f"Berdasarkan perbandingan pertumbuhan YoY terhadap 2025:\n"
                f"{bot_list_text}\n\n"
                f"💡 **Rekomendasi Tindakan**: Periksa display merchandise di dekat area antrean kasir dan pastikan kesiapan personil 30 menit sebelum lonjakan pembeli pukul {peak_sales}:00 WIB."
            )
        elif any(k in p_lower for k in ["restock", "barang", "produk", "item", "gudang", "stok", "laris", "terlaris"]) or (any(k in p_lower for k in ["qty", "volume", "uang", "omset"]) and "konter" not in p_lower and "cabang" not in p_lower and "toko" not in p_lower and "outlet" not in p_lower):
            target_p_sales = products_by_sales[:5]
            target_p_qty = products_by_qty[:5]
            period_title = filter_label

            if top_matched_prods:
                mp = top_matched_prods[0]
                answer = (
                    f"**Detail Penjualan Produk ({period_title}):**\n\n"
                    f"1. **Nama Produk**: **{mp['name']}**\n"
                    f"2. **Total Omset**: **Rp {mp['2026']['net_sales']:,.0f}**\n"
                    f"3. **Total Unit Terjual**: **{mp['2026']['qty']:,} pcs**\n\n"
                    f"💡 **Rekomendasi Operasional**: Pastikan ketersediaan stok fisik produk ini di rak etalase depan kasir."
                )
            else:
                sales_lines = "\n".join([f"  {idx}. **{p['name']}**: Omset **Rp {p['2026']['net_sales']:,.0f}** ({p['2026']['qty']:,} pcs)" for idx, p in enumerate(target_p_sales[:5], 1)])
                qty_lines = "\n".join([f"  {idx}. **{p['name']}**: Terjual **{p['2026']['qty']:,} pcs** (Omset: Rp {p['2026']['net_sales']:,.0f})" for idx, p in enumerate(target_p_qty[:5], 1)])
                answer = (
                    f"**Peringkat Barang / Produk Unggulan ({period_title}):**\n\n"
                    f"**1. Berdasarkan Nilai Uang (Omset Terbesar):**\n"
                    f"{sales_lines}\n\n"
                    f"**2. Berdasarkan Kuantitas (Volume Qty Terlaris):**\n"
                    f"{qty_lines}\n\n"
                    f"📦 **Rekomendasi Gudang & Toko**: Prioritaskan pasokan barang-barang di atas terutama sebelum jam sibuk {peak_sales}:00 WIB."
                )
        elif any(k in p_lower for k in ["target", "gap", "capai", "pencapaian"]):
            status_str = "Melampaui Target" if target_gap >= 0 else "Defisit dari Target"
            answer = (
                f"**Status Target Penjualan ({filter_label}):**\n\n"
                f"- **Target Anggaran**: **Rp {target_rev:,.0f}**\n"
                f"- **Realisasi Penjualan**: **Rp {summary_26['net_sales']:,.0f}**\n"
                f"- **Tingkat Pencapaian**: **{target_achieve:.1f}%**\n"
                f"- **Posisi Gap**: **{status_str} sebesar Rp {abs(target_gap):,.0f}**\n\n"
                f"Kinerja penjualan saat ini tercatat bertumbuh **{g_sales_str}** dibanding tahun sebelumnya."
            )
        elif any(k in p_lower for k in ["jam", "sibuk", "puncak", "antrian", "kasir", "ramai"]):
            active_h = [h for h in dash.get("hourly_chart", []) if h.get("net_sales_2026", 0) > 0]
            top_h_s = sorted(active_h, key=lambda x: x["net_sales_2026"], reverse=True)[:3] if active_h else []
            h_details = ""
            if detected_hour:
                th = next((h for h in active_h if str(int(h['hour'])) == str(int(detected_hour))), None)
                if th:
                    h_details = f"\n\n⏰ **Kinerja Pukul {detected_hour}:00 WIB**:\n- Total Omset: **Rp {th['net_sales_2026']:,.0f}**\n- Total Transaksi: **{th.get('transactions_2026', 0)} struk**"
            h_rank_str = "\n".join([f"  {idx}. **Pukul {h['hour']}:00 WIB**: Omset **Rp {h['net_sales_2026']:,.0f}** ({h.get('transactions_2026', 0)} struk)" for idx, h in enumerate(top_h_s, 1)])
            answer = (
                f"**Analisis Jam Sibuk Toko ({filter_label}):**\n\n"
                f"- **Puncak Penjualan (Revenue)**: Terjadi pada **pukul {peak_sales}:00 WIB**.\n"
                f"- **Puncak Kepadatan Struk**: Terjadi pada **pukul {peak_tx}:00 WIB**.\n"
                f"- **Jam Operasional Toko**: Terjadwal pukul **06:00 s/d 20:00 WIB**.\n\n"
                f"**Jam Penjualan Tertinggi:**\n{h_rank_str}{h_details}\n\n"
                f"💡 **Arahan Operasional**: Pastikan seluruh loket kasir POS beroperasi penuh 30 menit sebelum jam puncak pukul {peak_sales}:00 WIB."
            )
        elif any(k in p_lower for k in ["konter", "outlet", "cabang", "toko", "rank", "ranking", "peringkat"]):
            o_rank_lines = []
            for idx, o in enumerate(all_outlets_ranked, 1):
                gw = o.get('growth_sales')
                gw_str = f"{gw:+.1f}% YoY" if gw is not None else "-"
                o_rank_lines.append(
                    f"{idx}. **{o['name']}**: Omset **Rp {o['2026']['net_sales']:,.0f}** ({o.get('contrib_2026', 0):.1f}% kontribusi) | Volume **{o.get('2026', {}).get('qty', 0):,.0f} pcs** | {o.get('2026', {}).get('transactions', 0):,} struk ({gw_str})"
                )
            o_rank_text = "\n".join(o_rank_lines) if o_rank_lines else "Data outlet tidak tersedia."
            answer = (
                f"**Peringkat Kinerja Seluruh Konter ({filter_label}):**\n\n"
                f"Berikut adalah urutan performa konter ritel Ancol Store dari kontribusi tertinggi hingga terendah:\n\n"
                f"{o_rank_text}\n\n"
                f"💡 **Analisis Eksekutif**: Kontributor omset terbesar dipimpin oleh **{all_outlets_ranked[0]['name'] if all_outlets_ranked else 'SWIN'}** yang menyumbang porsi mayoritas penjualan. Untuk konter pada peringkat terbawah, evaluasi rotasi display barang dan maksimalkan produk impulsif harga terjangkau."
            )
        elif any(k in p_lower for k in ["qty", "kuantitas", "banyak", "volume", "unit"]):
            o_top_q = outlets_by_qty[0] if outlets_by_qty else None
            o_name_q = o_top_q['name'] if o_top_q else "Seluruh Toko"
            o_qty_val = o_top_q['2026']['qty'] if o_top_q else 0
            answer = (
                f"**Peringkat Konter Berdasarkan Kontribusi Qty ({filter_label}):**\n\n"
                f"Konter dengan kontribusi barang terbanyak adalah **{o_name_q}** dengan total penjualan **{o_qty_val:,} pcs**."
            )
        else:
            answer = (
                f"**Analisis Kinerja Ancol Store ({filter_label}):**\n\n"
                f"Total penjualan tercatat sebesar **Rp {summary_26['net_sales']:,.0f}** ({target_achieve:.1f}% dari target Rp {target_rev:,.0f}), tumbuh **{g_sales_str} YoY**.\n\n"
                f"Toko kontributor utama adalah **{top_o_name}** ({top_o_contrib:.1f}% omset), dengan produk terdepan **{top_prod_name}** ({top_prod_daily:.0f} pcs/hari).\n\n"
                f"Silakan klik salah satu tombol pintasan di atas untuk mendapatkan rincian spesifik seputar rapat, evaluasi toko, atau rekomendasi stok gudang."
            )

        if not api_key:
            answer += "\n\n*(💡 Tip: Anda dapat mengaktifkan Cloud AI Gemini tak terbatas dengan memasukkan API Key pada tombol ⚙️ Pengaturan di atas.)*"

        infographic_spec = build_infographic_spec(
            dash,
            user_prompt,
            filter_label,
            detected_unit=detected_unit,
            detected_month=detected_month,
            detected_date=detected_date
        )

        return jsonify({"ok": True, "answer": answer, "engine": "local-bi-rule", "infographic_spec": infographic_spec})

    except Exception as e:
        return jsonify({"ok": False, "answer": f"Terjadi kendala saat memproses analisa: {str(e)}"}), 500

# =============================================================================

# GOOGLE SHEETS LIVE AUTO-SYNC ROUTES
# =============================================================================

@app.route("/api/gsheet-status")
def api_gsheet_status():
    """Mengembalikan status kesiapan koneksi Google Sheets & credentials."""
    try:
        from services.google_sheets_sync import get_sync_status
        return jsonify({"ok": True, "status": get_sync_status()})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/gsheet-config", methods=["POST"])
def api_save_gsheet_config():
    """Menyimpan Webhook URL atau Spreadsheet ID Google Sheet."""
    try:
        from services.google_sheets_sync import load_config, save_config
        data = request.get_json(silent=True) or {}
        req_pin = str(data.get("pin") or request.headers.get("X-Admin-Pin") or "").strip()
        if req_pin != ADMIN_PIN:
            return jsonify({"ok": False, "error": "Unauthorized: PIN Admin tidak valid atau belum diisi."}), 401
        raw_val = (data.get("webhook_url") or data.get("spreadsheet_id") or "").strip()
        
        cfg = load_config()

        # Cek apakah ini Webhook Apps Script
        if "script.google.com" in raw_val:
            if "/macros/library/" in raw_val:
                return jsonify({
                    "ok": False,
                    "error": "Anda menempelkan URL 'Library', bukan Web App URL. Silakan gunakan URL yang berakhiran '/exec' (dari Deploy ➔ Manage deployments ➔ Web app URL)."
                }), 400
            cfg["webhook_url"] = raw_val
            cfg["mode"] = "webhook"

        else:
            # Ekstrak ID jika user memasukkan full URL Spreadsheet
            match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", raw_val)
            spreadsheet_id = match.group(1) if match else raw_val
            cfg["spreadsheet_id"] = spreadsheet_id
            if spreadsheet_id:
                cfg["sheet_url"] = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit"

        save_config(cfg)
        return jsonify({
            "ok": True,
            "webhook_url": cfg.get("webhook_url", ""),
            "spreadsheet_id": cfg.get("spreadsheet_id", ""),
            "sheet_url": cfg.get("sheet_url", "")
        })
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500



@app.route("/api/sync-google-sheets", methods=["POST"])
def api_sync_google_sheets():
    """Menyinkronkan data terfilter saat ini ke Google Sheets."""
    try:
        from services.google_sheets_sync import sync_dashboard_to_sheets

        req_data = request.get_json(silent=True) or {}
        month = req_data.get("month") or request.args.get("month") or None
        date = req_data.get("date") or request.args.get("date") or None
        start_date = req_data.get("start_date") or request.args.get("start_date") or None
        end_date = req_data.get("end_date") or request.args.get("end_date") or None
        outlet = req_data.get("outlet") or request.args.get("outlet") or None
        area = req_data.get("area") or request.args.get("area") or None
        supplier = req_data.get("supplier") or request.args.get("supplier") or None
        category = req_data.get("category") or request.args.get("category") or None
        jenis = req_data.get("jenis") or request.args.get("jenis") or None
        weekend_only = bool(req_data.get("weekend_only") or request.args.get("weekend_only"))

        all_rows = read_sales()
        dashboard_data = build_dashboard(
            all_rows,
            month,
            date,
            outlet,
            area,
            include_raw=False,
            start_date=start_date,
            end_date=end_date,
            supplier=supplier,
            category=category,
            jenis=jenis,
            weekend_only=weekend_only,
        )

        filter_parts = []
        if month: filter_parts.append(f"Bulan {month}")
        if start_date or end_date:
            filter_parts.append(f"Tgl {start_date or 'Awal'} s/d {end_date or 'Akhir'}")
        elif date:
            filter_parts.append(f"Tgl {date}")
        if area: filter_parts.append(f"Area {area}")
        if outlet: filter_parts.append(f"Outlet {outlet}")
        if supplier: filter_parts.append(f"Supplier {supplier}")
        if category: filter_parts.append(f"Kategori {category}")
        if jenis: filter_parts.append(f"Model {jenis}")
        if weekend_only: filter_parts.append("Khusus Weekend (Sabtu-Minggu)")

        filter_desc = " - ".join(filter_parts) if filter_parts else "Semua Data (YTD)"
        result = sync_dashboard_to_sheets(dashboard_data, filter_desc)
        return jsonify(result)

    except Exception as e:
        return jsonify({
            "success": False,
            "error_type": "SERVER_ERROR",
            "message": f"Terjadi kesalahan server saat sinkronisasi: {str(e)}"
        }), 500




# ==========================================================================
# PORTAL PETA MITRA INHOUSE (TERISOLASI & DIPROTEKSI PIN + SIGNED SESSION)
# ==========================================================================
MITRA_PIN = os.environ.get("MITRA_PIN", "125250")
MITRA_DIR = Path(__file__).resolve().parent / "REPORT mitra inhouse"
MITRA_IMAGE_DIR = MITRA_DIR / "image"
MITRA_PHOTO_DIR = MITRA_IMAGE_DIR / "photos"
_MITRA_COOKIE_NAME = "ancol_mitra_session"
_MITRA_SESSION_TTL = 1800  # 30 menit
_MITRA_SIGNING_KEY = (
    os.environ.get("MITRA_SESSION_SECRET", "").encode("utf-8")
    or secrets.token_bytes(32)
)
_mitra_rate_lock = Lock()
_mitra_failed_attempts: dict[str, list[float]] = {}
_MITRA_MAX_ATTEMPTS = 5
_MITRA_WINDOW_SECONDS = 60


def _make_mitra_token() -> str:
    """Create an HMAC-SHA256 signed expiry token for /mitra access."""
    exp = str(int(time.time()) + _MITRA_SESSION_TTL)
    sig = hmac.new(_MITRA_SIGNING_KEY, exp.encode("ascii"), hashlib.sha256).hexdigest()
    return f"{exp}.{sig}"


def _is_mitra_authorized() -> bool:
    """Verify signed session cookie for /mitra and /mitra/image/*."""
    token = request.cookies.get(_MITRA_COOKIE_NAME, "")
    if not token or "." not in token:
        return False
    exp_str, sig = token.split(".", 1)
    if not exp_str.isdigit():
        return False
    if int(exp_str) < int(time.time()):
        return False
    expected = hmac.new(_MITRA_SIGNING_KEY, exp_str.encode("ascii"), hashlib.sha256).hexdigest()
    return hmac.compare_digest(sig, expected)


@app.route("/api/mitra/auth", methods=["POST"])
def auth_mitra_portal():
    """Validate 6-digit PIN and issue HttpOnly signed session cookie for /mitra."""
    req_data = request.get_json(silent=True) or {}
    submitted_pin = str(
        req_data.get("pin")
        or request.form.get("pin")
        or ""
    ).strip()

    client_ip = _get_client_ip()
    now = time.time()
    with _mitra_rate_lock:
        recent_fails = [
            ts for ts in _mitra_failed_attempts.get(client_ip, [])
            if now - ts < _MITRA_WINDOW_SECONDS
        ]
        _mitra_failed_attempts[client_ip] = recent_fails
        if len(recent_fails) >= _MITRA_MAX_ATTEMPTS:
            wait_sec = max(1, int(_MITRA_WINDOW_SECONDS - (now - recent_fails[0])))
            return jsonify({
                "ok": False,
                "error": f"Terlalu banyak percobaan PIN salah. Coba lagi dalam {wait_sec} detik.",
            }), 429

    if not submitted_pin or not hmac.compare_digest(submitted_pin, MITRA_PIN):
        with _mitra_rate_lock:
            _mitra_failed_attempts.setdefault(client_ip, []).append(now)
            remaining = max(0, _MITRA_MAX_ATTEMPTS - len(_mitra_failed_attempts[client_ip]))
        return jsonify({
            "ok": False,
            "error": (
                f"PIN 6 digit tidak valid. Sisa percobaan sebelum jeda: {remaining}x."
                if remaining > 0
                else "Terlalu banyak percobaan PIN salah. Coba lagi dalam 60 detik."
            ),
        }), 401

    with _mitra_rate_lock:
        _mitra_failed_attempts.pop(client_ip, None)

    is_https = request.is_secure or request.headers.get("X-Forwarded-Proto", "").lower() == "https"
    resp = make_response(jsonify({"ok": True, "redirect": "/mitra"}))
    resp.set_cookie(
        _MITRA_COOKIE_NAME,
        _make_mitra_token(),
        max_age=_MITRA_SESSION_TTL,
        httponly=True,
        samesite="Lax",
        secure=is_https,
        path="/mitra",
    )
    return resp


@app.route("/mitra")
@app.route("/mitra/")
def serve_mitra_portal():
    """Serve Peta Mitra Inhouse only to authenticated PIN sessions."""
    if not _is_mitra_authorized():
        locked_html = """<!doctype html>
<html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Akses Terkunci — Peta Mitra Inhouse</title>
<style>
  body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;font-family:'Plus Jakarta Sans',system-ui,sans-serif;background:#f4f7fc;color:#00205B;padding:20px;}
  .card{max-width:420px;width:100%;background:#fff;border:1px solid rgba(0,32,91,.12);border-radius:18px;padding:28px;box-shadow:0 14px 36px rgba(0,32,91,.10);text-align:center;}
  h1{font-size:18px;margin:0 0 8px;font-weight:800;} p{font-size:13.5px;color:#5c7094;line-height:1.55;margin:0 0 20px;}
  a{display:inline-flex;align-items:center;justify-content:center;min-height:40px;padding:0 18px;border-radius:10px;background:#0033A0;color:#fff;text-decoration:none;font-weight:700;font-size:13px;}
</style></head><body><div class="card"><h1>Akses Terkunci (PIN Diperlukan)</h1>
<p>Portal <strong>Peta Mitra Inhouse</strong> hanya dapat dibuka setelah otorisasi PIN 6 digit melalui sidebar Dashboard Utama Ancol POS.</p>
<a href="/">Kembali ke Dashboard Utama</a></div></body></html>"""
        resp = make_response(locked_html, 401)
        resp.headers["Cache-Control"] = "no-store, private"
        return resp

    index_path = MITRA_DIR / "index.html"
    if not index_path.is_file():
        return jsonify({"ok": False, "error": "File portal Peta Mitra Inhouse tidak ditemukan."}), 404

    html_content = index_path.read_text(encoding="utf-8", errors="replace")
    if "<base " not in html_content.lower():
        html_content = html_content.replace("<head>", '<head>\n  <base href="/mitra/">', 1)

    resp = make_response(html_content, 200)
    resp.headers["Content-Type"] = "text/html; charset=utf-8"
    resp.headers["Cache-Control"] = "no-store, private"
    return resp


@app.route("/mitra/image/<path:filename>")
def serve_mitra_image(filename: str):
    """Serve only web assets inside REPORT mitra inhouse/image for valid sessions."""
    if not _is_mitra_authorized():
        return jsonify({"ok": False, "error": "Unauthorized"}), 401
    resp = send_from_directory(MITRA_IMAGE_DIR, filename)
    resp.headers["Cache-Control"] = "private, max-age=1800"
    return resp


@app.route("/mitra/api/photos", methods=["GET"])
def list_mitra_photos():
    """Return map of mitra_id -> mtime version for uploaded restaurant photos."""
    if not _is_mitra_authorized():
        return jsonify({"ok": False, "error": "Unauthorized"}), 401
    photos: dict[str, int] = {}
    if MITRA_PHOTO_DIR.is_dir():
        for p in MITRA_PHOTO_DIR.iterdir():
            if p.is_file() and p.suffix.lower() in (".webp", ".jpg", ".jpeg", ".png"):
                photos[p.stem] = int(p.stat().st_mtime)
    return jsonify({"ok": True, "photos": photos})


@app.route("/mitra/api/photo", methods=["POST"])
def upload_mitra_photo():
    """Upload and compress a restaurant banner photo into image/photos/<mitra_id>.webp."""
    if not _is_mitra_authorized():
        return jsonify({"ok": False, "error": "Unauthorized"}), 401

    mitra_id = str(request.form.get("mitra_id") or "").strip().lower()
    if not re.fullmatch(r"[a-z0-9_]{1,40}", mitra_id):
        return jsonify({"ok": False, "error": "ID mitra tidak valid."}), 400

    file_obj = request.files.get("file")
    if not file_obj or not file_obj.filename:
        return jsonify({"ok": False, "error": "File gambar belum dipilih."}), 400

    try:
        from PIL import Image, ImageOps

        MITRA_PHOTO_DIR.mkdir(parents=True, exist_ok=True)
        img = Image.open(file_obj.stream)
        img = ImageOps.exif_transpose(img).convert("RGB")
        max_w = 900
        if img.width > max_w:
            new_h = max(1, int(img.height * (max_w / img.width)))
            img = img.resize((max_w, new_h), Image.Resampling.LANCZOS)

        out_path = MITRA_PHOTO_DIR / f"{mitra_id}.webp"
        img.save(out_path, format="WEBP", quality=86, method=6)
        ver = int(out_path.stat().st_mtime)
        return jsonify({
            "ok": True,
            "mitra_id": mitra_id,
            "version": ver,
            "url": f"./image/photos/{mitra_id}.webp?v={ver}",
        })
    except Exception as exc:
        return jsonify({"ok": False, "error": f"Gagal memproses gambar: {exc}"}), 400


MITRA_CONTRACTS_DB = Path(__file__).resolve().parent / "data" / "mitra_contracts.db"
_mitra_contracts_lock = Lock()


def _get_mitra_contracts_conn() -> sqlite3.Connection:
    MITRA_CONTRACTS_DB.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(MITRA_CONTRACTS_DB), timeout=10)
    conn.row_factory = sqlite3.Row
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS mitra_contracts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mitra_id TEXT NOT NULL,
            no_surat TEXT NOT NULL,
            luasan TEXT NOT NULL,
            tgl_awal TEXT NOT NULL,
            tgl_akhir TEXT NOT NULL,
            rev_share_ancol REAL NOT NULL,
            rev_share_mitra REAL NOT NULL,
            min_payment REAL NOT NULL DEFAULT 0,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        )
        """
    )
    conn.execute(
        "CREATE INDEX IF NOT EXISTS idx_mitra_contracts_mid ON mitra_contracts (mitra_id, tgl_awal DESC, id DESC)"
    )
    conn.commit()
    return conn


def _verify_mitra_pin_strict(submitted_pin: str) -> tuple[bool, int, str]:
    """Validate 6-digit PIN with rate limiting for contract edit/save actions."""
    client_ip = _get_client_ip()
    now = time.time()
    with _mitra_rate_lock:
        recent_fails = [
            ts for ts in _mitra_failed_attempts.get(client_ip, [])
            if now - ts < _MITRA_WINDOW_SECONDS
        ]
        _mitra_failed_attempts[client_ip] = recent_fails
        if len(recent_fails) >= _MITRA_MAX_ATTEMPTS:
            wait_sec = max(1, int(_MITRA_WINDOW_SECONDS - (now - recent_fails[0])))
            return False, 429, f"Terlalu banyak percobaan PIN salah. Coba lagi dalam {wait_sec} detik."

    if not submitted_pin or not hmac.compare_digest(submitted_pin, MITRA_PIN):
        with _mitra_rate_lock:
            _mitra_failed_attempts.setdefault(client_ip, []).append(now)
            remaining = max(0, _MITRA_MAX_ATTEMPTS - len(_mitra_failed_attempts[client_ip]))
        msg = (
            f"PIN 6 digit tidak valid. Sisa percobaan sebelum jeda: {remaining}x."
            if remaining > 0
            else "Terlalu banyak percobaan PIN salah. Coba lagi dalam 60 detik."
        )
        return False, 401, msg

    with _mitra_rate_lock:
        _mitra_failed_attempts.pop(client_ip, None)
    return True, 200, ""


def _parse_contract_payload(data: dict[str, Any]) -> tuple[dict[str, Any] | None, str]:
    no_surat = str(data.get("no_surat") or "").strip()
    luasan = str(data.get("luasan") or "").strip()
    tgl_awal = str(data.get("tgl_awal") or "").strip()
    tgl_akhir = str(data.get("tgl_akhir") or "").strip()
    if not no_surat:
        return None, "No Surat wajib diisi."
    if not luasan:
        return None, "Luasan wajib diisi."
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", tgl_awal) or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", tgl_akhir):
        return None, "Format Tanggal Awal dan Akhir wajib YYYY-MM-DD."
    if tgl_akhir < tgl_awal:
        return None, "Tanggal Akhir tidak boleh lebih awal dari Tanggal Awal."
    try:
        ancol_pct = round(float(data.get("rev_share_ancol", 0)), 2)
        mitra_pct = round(float(data.get("rev_share_mitra", 0)), 2)
        min_pay = round(float(data.get("min_payment", 0) or 0), 2)
    except (TypeError, ValueError):
        return None, "Persentase Revenue Sharing dan Minimum Payment harus berupa angka."
    if ancol_pct < 0 or ancol_pct > 100 or mitra_pct < 0 or mitra_pct > 100:
        return None, "Persentase Revenue Sharing harus berada di antara 0% sampai 100%."
    if abs((ancol_pct + mitra_pct) - 100.0) > 0.05:
        return None, "Total Revenue Sharing Ancol + Mitra harus berjumlah 100%."
    if min_pay < 0:
        return None, "Minimum Payment tidak boleh bernilai negatif."
    return {
        "no_surat": no_surat,
        "luasan": luasan,
        "tgl_awal": tgl_awal,
        "tgl_akhir": tgl_akhir,
        "rev_share_ancol": ancol_pct,
        "rev_share_mitra": mitra_pct,
        "min_payment": min_pay,
    }, ""


def _row_to_contract_dict(r: sqlite3.Row) -> dict[str, Any]:
    return {
        "id": r["id"],
        "mitra_id": r["mitra_id"],
        "no_surat": r["no_surat"],
        "luasan": r["luasan"],
        "tgl_awal": r["tgl_awal"],
        "tgl_akhir": r["tgl_akhir"],
        "rev_share_ancol": r["rev_share_ancol"],
        "rev_share_mitra": r["rev_share_mitra"],
        "min_payment": r["min_payment"],
        "created_at": r["created_at"],
        "updated_at": r["updated_at"],
    }


@app.route("/mitra/api/contracts", methods=["GET"])
def get_all_mitra_contracts():
    """Return all saved mitra contracts grouped by mitra_id."""
    if not _is_mitra_authorized():
        return jsonify({"ok": False, "error": "Unauthorized"}), 401
    with _mitra_contracts_lock:
        conn = _get_mitra_contracts_conn()
        try:
            rows = conn.execute(
                "SELECT * FROM mitra_contracts ORDER BY mitra_id ASC, tgl_awal DESC, id DESC"
            ).fetchall()
        finally:
            conn.close()
    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for r in rows:
        grouped[r["mitra_id"]].append(_row_to_contract_dict(r))
    return jsonify({"ok": True, "contracts": dict(grouped)})


@app.route("/mitra/api/contracts/verify-pin", methods=["POST"])
def verify_mitra_contract_pin():
    """Verify 6-digit PIN before unlocking contract CRUD form."""
    if not _is_mitra_authorized():
        return jsonify({"ok": False, "error": "Unauthorized"}), 401
    req_data = request.get_json(silent=True) or {}
    pin = str(req_data.get("pin") or "").strip()
    ok, status, err = _verify_mitra_pin_strict(pin)
    if not ok:
        return jsonify({"ok": False, "error": err}), status
    return jsonify({"ok": True})


@app.route("/mitra/api/contracts/<mitra_id>", methods=["POST"])
def create_mitra_contract(mitra_id: str):
    """Create a contract row (PIN verified per save)."""
    if not _is_mitra_authorized():
        return jsonify({"ok": False, "error": "Unauthorized"}), 401
    mitra_id = mitra_id.strip().lower()
    if not re.fullmatch(r"[a-z0-9_]{1,40}", mitra_id):
        return jsonify({"ok": False, "error": "ID mitra tidak valid."}), 400
    req_data = request.get_json(silent=True) or {}
    ok, status, err = _verify_mitra_pin_strict(str(req_data.get("pin") or "").strip())
    if not ok:
        return jsonify({"ok": False, "error": err}), status

    parsed, val_err = _parse_contract_payload(req_data)
    if not parsed:
        return jsonify({"ok": False, "error": val_err}), 400

    now_iso = datetime.now().isoformat(timespec="seconds")
    with _mitra_contracts_lock:
        conn = _get_mitra_contracts_conn()
        try:
            cur = conn.execute(
                """
                INSERT INTO mitra_contracts
                (mitra_id, no_surat, luasan, tgl_awal, tgl_akhir, rev_share_ancol, rev_share_mitra, min_payment, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    mitra_id,
                    parsed["no_surat"],
                    parsed["luasan"],
                    parsed["tgl_awal"],
                    parsed["tgl_akhir"],
                    parsed["rev_share_ancol"],
                    parsed["rev_share_mitra"],
                    parsed["min_payment"],
                    now_iso,
                    now_iso,
                ),
            )
            conn.commit()
            row = conn.execute("SELECT * FROM mitra_contracts WHERE id = ?", (cur.lastrowid,)).fetchone()
        finally:
            conn.close()
    return jsonify({"ok": True, "row": _row_to_contract_dict(row)})


@app.route("/mitra/api/contracts/<mitra_id>/<int:row_id>", methods=["PUT", "DELETE"])
def modify_mitra_contract(mitra_id: str, row_id: int):
    """Update or delete a contract row (PIN verified per action)."""
    if not _is_mitra_authorized():
        return jsonify({"ok": False, "error": "Unauthorized"}), 401
    mitra_id = mitra_id.strip().lower()
    if not re.fullmatch(r"[a-z0-9_]{1,40}", mitra_id):
        return jsonify({"ok": False, "error": "ID mitra tidak valid."}), 400

    req_data = request.get_json(silent=True) or {}
    ok, status, err = _verify_mitra_pin_strict(str(req_data.get("pin") or "").strip())
    if not ok:
        return jsonify({"ok": False, "error": err}), status

    with _mitra_contracts_lock:
        conn = _get_mitra_contracts_conn()
        try:
            existing = conn.execute(
                "SELECT * FROM mitra_contracts WHERE id = ? AND mitra_id = ?",
                (row_id, mitra_id),
            ).fetchone()
            if not existing:
                return jsonify({"ok": False, "error": "Data kontrak tidak ditemukan."}), 404

            if request.method == "DELETE":
                conn.execute("DELETE FROM mitra_contracts WHERE id = ? AND mitra_id = ?", (row_id, mitra_id))
                conn.commit()
                return jsonify({"ok": True, "deleted_id": row_id})

            parsed, val_err = _parse_contract_payload(req_data)
            if not parsed:
                return jsonify({"ok": False, "error": val_err}), 400

            now_iso = datetime.now().isoformat(timespec="seconds")
            conn.execute(
                """
                UPDATE mitra_contracts
                SET no_surat = ?, luasan = ?, tgl_awal = ?, tgl_akhir = ?,
                    rev_share_ancol = ?, rev_share_mitra = ?, min_payment = ?, updated_at = ?
                WHERE id = ? AND mitra_id = ?
                """,
                (
                    parsed["no_surat"],
                    parsed["luasan"],
                    parsed["tgl_awal"],
                    parsed["tgl_akhir"],
                    parsed["rev_share_ancol"],
                    parsed["rev_share_mitra"],
                    parsed["min_payment"],
                    now_iso,
                    row_id,
                    mitra_id,
                ),
            )
            conn.commit()
            row = conn.execute("SELECT * FROM mitra_contracts WHERE id = ?", (row_id,)).fetchone()
            return jsonify({"ok": True, "row": _row_to_contract_dict(row)})
        finally:
            conn.close()


if __name__ == "__main__":

    initial_data = build_dashboard(read_sales())
    with app.app_context():
        write_report(
            render_template(
                "index.html",
                data=initial_data,
                selected_month="",
                selected_date="",
                selected_outlet="",
                selected_area="",
            )
        )
    app.run(debug=False, use_reloader=False, host="0.0.0.0", port=5000)
