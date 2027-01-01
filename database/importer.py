import calendar
import math
import os
import re
import sqlite3
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

# Fix Windows console encoding for emoji characters
if sys.platform == 'win32':
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        sys.stderr.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

from openpyxl import load_workbook

from database.db_config import BASE_DIR, get_connection, init_db

SALES_ROOT_DIR = BASE_DIR / "data"
SALES_DETAIL_DIR_PATTERN = re.compile(r"^sales\s+detail\s+(\d{4})$", re.I)
TARGET_DIR_PATTERN = re.compile(r"^target\s+(\d{4})$", re.I)
MAPPING_FILE = BASE_DIR / "config" / "MASTER_OUTLET_MAPPING_V2.xlsx"
BUDGET_FILE = BASE_DIR / "data" / "target 2026" / "BUDGET_MERCH_ONLY_PYTHON_READY.xlsx"
LOOKUP_FILE = BASE_DIR / "config" / "DATA_LOOKUP.xlsx"
VISITOR_ROOT_DIR = BASE_DIR / "data" / "visitor"


SALES_VALUE_COLUMN_INDEX = 8         # Column I (DPP Barang)
TRANSACTION_TOTAL_COLUMN_INDEX = 17  # Column R (Total Struk)
TRANSACTION_TOTAL_TAX_FACTOR = 1.11
INVOICE_DISCOUNT_COLUMN_INDEX = 13   # Column N (Diskon Faktur)

VISITOR_UNIT_TO_AREA = {
    "SEAWORLD": "AWAPARK",
    "SAMUDRA": "AWAPARK",
    "ATLANTIS": "AWAPARK",
    "BEACHPARK": "BEACHPARK",
    "DUFAN": "DUFAN",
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


MAPPING_FILE_CANDIDATES = [
    BASE_DIR / "config" / "MASTER_OUTLET_MAPPING_V2.xlsx",
    BASE_DIR / "config" / "MASTER_OUTLET_MAPPING.xlsx",
    BASE_DIR / "Porto" / "docs" / "MASTER_OUTLET_MAPPING.xlsx",
    BASE_DIR / "docs" / "MASTER_OUTLET_MAPPING.xlsx",
]

BUDGET_FILE_CANDIDATES = [
    BASE_DIR / "data" / "target 2026" / "BUDGET_MERCH_ONLY_PYTHON_READY.xlsx",
    BASE_DIR / "data" / "target 2026" / "MASTER_TARGET_VISITOR_TEMPLATE_V3.xlsx",
    BASE_DIR / "Porto" / "docs" / "MASTER_TARGET_VISITOR_TEMPLATE_V3.xlsx",
    BASE_DIR / "docs" / "MASTER_TARGET_VISITOR_TEMPLATE_V3.xlsx",
]


def _get_active_mapping_file() -> Path | None:
    for p in MAPPING_FILE_CANDIDATES:
        if p.exists():
            return p
    return None


def _get_all_budget_files() -> list[tuple[int, Path]]:
    """Menemukan seluruh file budget tahunan di data/target YYYY/ tanpa saling menimpa antar tahun."""
    found: dict[int, Path] = {}
    if SALES_ROOT_DIR.exists():
        for d in sorted(SALES_ROOT_DIR.iterdir()):
            if not d.is_dir():
                continue
            m = TARGET_DIR_PATTERN.match(d.name)
            if not m:
                continue
            yr = int(m.group(1))
            primary = d / "BUDGET_MERCH_ONLY_PYTHON_READY.xlsx"
            fallback = d / "MASTER_TARGET_VISITOR_TEMPLATE_V3.xlsx"
            if primary.exists():
                found[yr] = primary
            elif fallback.exists():
                found[yr] = fallback
            else:
                xlsx_files = sorted(p for p in d.glob("*.xlsx") if not p.name.startswith("~$") and "BUDGET" in p.name.upper())
                if xlsx_files:
                    found[yr] = xlsx_files[0]
    if not found:
        legacy = _get_active_budget_file()
        if legacy and legacy.exists():
            m = TARGET_DIR_PATTERN.match(legacy.parent.name)
            found[int(m.group(1)) if m else 2026] = legacy
    return sorted(found.items(), key=lambda x: x[0])


def _get_active_budget_file() -> Path | None:
    for p in BUDGET_FILE_CANDIDATES:
        if p.exists():
            return p
    return None


def read_outlet_mapping() -> dict[str, str]:
    mapping: dict[str, str] = {
        # Default Known Ancol Retail Outlets Fallback
        "DFIN Dufan Induk": "DUFAN",
        "DFIL Dufan Induk Lama": "DUFAN",
        "DFKE Dufan Kereta Misteri": "DUFAN",
        "DFAR Dufan Arung Jeram": "DUFAN",
        "DFTO Dufan Tornado": "DUFAN",
        "DFHL Dufan Halilintar": "DUFAN",
        "DFOP Dufan Ontang Anting": "DUFAN",
        "DFHY Dufan Hysteria": "DUFAN",
        "DFBI Dufan Bianglala": "DUFAN",
        "DFIC Dufan Ice Cream": "DUFAN",
        "SWIN Sea World Induk": "AWAPARK",
        "SWTG Sea World Touchpool": "AWAPARK",
        "ODIN Samudra Induk": "AWAPARK",
        "ATIN Atlantis Induk": "AWAPARK",
        "AWKL AWA Taman Kelapa 2": "AWAPARK",
        "TJOM Merchandise Ombak Laut": "BEACHPARK",
        "JBIN JBL Induk": "BEACHPARK",
        "OL01 Online Shop": "BEACHPARK",
    }
    
    mapping_path = _get_active_mapping_file()
    if not mapping_path:
        return mapping

    try:
        wb = load_workbook(mapping_path, read_only=True, data_only=True)
        sheet = wb["OUTLET_MAPPING"] if "OUTLET_MAPPING" in wb.sheetnames else wb.active
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if row and len(row) >= 2 and row[0] and row[1]:
                outlet_name = str(row[0]).strip()
                area_name = str(row[1]).strip().upper()
                mapping[outlet_name] = area_name
        wb.close()
    except Exception as e:
        print(f"⚠️ Warning saat membaca outlet mapping: {e}")
    
    return mapping


def _budget_day_type(day: datetime, holidays: dict[str, tuple[str, float | None]]) -> tuple[str, float | None]:
    holiday = holidays.get(day.strftime("%Y-%m-%d"))
    if holiday:
        return holiday
    if day.weekday() == 5:
        return "SATURDAY", None
    if day.weekday() == 6:
        return "SUNDAY", None
    return "WEEKDAY", None


def _budget_outlet_name(code: Any, name: Any, outlet_mapping: dict[str, str]) -> str:
    code_text = str(code).strip() if code else ""
    name_text = str(name).strip() if name else ""
    prefix = f"{code_text} "
    matched = next((outlet for outlet in outlet_mapping if outlet.startswith(prefix)), None)
    return matched or f"{code_text} {name_text}".strip()


def parse_sales_file(path: Path, outlet_mapping: dict[str, str]) -> list[dict[str, Any]]:
    """Parse single sales detail Excel file using transaction-level Net Sales allocation."""
    year_match = SALES_DETAIL_DIR_PATTERN.match(path.parent.name)
    file_year = int(year_match.group(1)) if year_match else None
    if file_year not in (2025, 2026, 2027, 2028):
        return []

    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
    except Exception as e:
        print(f"⚠️ Gagal membuka file {path.name}: {e}")
        return []

    rows: list[dict[str, Any]] = []
    try:
        for sheet in workbook.worksheets:
            outlet: str | None = None
            header_seen = False
            current_invoice: str | None = None
            current_date: datetime | None = None
            current_hour = "00"
            current_items: list[dict[str, Any]] = []

            def finalize_transaction(total_value: Any, invoice_discount: Any = 0) -> None:
                nonlocal current_items
                if not current_items:
                    return

                total_struk = _number(total_value)
                discount_invoice = _number(invoice_discount)
                transaction_net_sales = total_struk / TRANSACTION_TOTAL_TAX_FACTOR
                item_i_total = sum(item["item_net_sales"] for item in current_items)

                if item_i_total != 0:
                    for item in current_items:
                        item["net_sales"] = (
                            transaction_net_sales
                            * item["item_net_sales"]
                            / item_i_total
                        )
                else:
                    share = (
                        transaction_net_sales / len(current_items)
                        if current_items
                        else 0.0
                    )
                    for item in current_items:
                        item["net_sales"] = share

                for item in current_items:
                    item["transaction_total"] = total_struk
                    item["invoice_discount"] = discount_invoice

                rows.extend(current_items)
                current_items = []

            for row_number, values in enumerate(sheet.iter_rows(values_only=True), start=1):
                cells = list(values)
                first = str(cells[0]).strip() if cells and cells[0] is not None else ""

                if (
                    first
                    and first not in {
                        "Penjualan Cabang (POS)",
                        "Tanggal :",
                        "Kasir :",
                        "No. Invoice",
                        "Kode Barang",
                        "Total Struk",
                        "Total Per Cabang",
                        "Grand Total",
                    }
                    and not first.startswith("Total ")
                    and all(value is None for value in cells[1:7])
                ):
                    if current_items:
                        finalize_transaction(None)
                    outlet = first
                    header_seen = False
                    current_invoice = None
                    current_date = None
                    current_hour = "00"
                    continue

                if first == "No. Invoice":
                    header_seen = True
                    continue

                if not header_seen or not outlet:
                    continue

                if first.startswith("Total "):
                    if first == "Total Struk":
                        total_struk_val = (
                            cells[TRANSACTION_TOTAL_COLUMN_INDEX]
                            if len(cells) > TRANSACTION_TOTAL_COLUMN_INDEX
                            else None
                        )
                        disc_val = (
                            cells[INVOICE_DISCOUNT_COLUMN_INDEX]
                            if len(cells) > INVOICE_DISCOUNT_COLUMN_INDEX
                            else 0
                        )
                        finalize_transaction(total_struk_val, disc_val)
                        current_invoice = None
                    continue

                product = str(cells[1]).strip() if len(cells) > 1 and cells[1] is not None else ""

                # Jika product kosong, ini adalah baris Header Struk/Invoice kasir
                if not product:
                    if first and not first.startswith("Total "):
                        current_invoice = first

                    if len(cells) > 2 and cells[2] is not None:
                        parsed_date = _date(cells[2])
                        if parsed_date:
                            current_date = parsed_date

                    if len(cells) > 4 and cells[4] is not None:
                        time_text = str(cells[4]).strip()
                        if ":" in time_text:
                            current_hour = time_text.split(":")[0].zfill(2)
                    continue

                # Jika baris item tetapi current_invoice belum terisi (format single-row), fallback ke first
                if not current_invoice and first and not first.startswith("Total "):
                    current_invoice = first

                qty = _number(cells[6]) if len(cells) > 6 else 0.0
                sales_raw = (
                    _number(cells[SALES_VALUE_COLUMN_INDEX])
                    if len(cells) > SALES_VALUE_COLUMN_INDEX
                    else 0.0
                )

                if current_date is None:
                    continue

                date_str = current_date.strftime("%Y-%m-%d")
                row_year = current_date.year
                if row_year != file_year:
                    continue

                area = outlet_mapping.get(outlet)
                if not area:
                    # Fuzzy / Prefix Fallback based on standard Ancol Store codes
                    out_upper = str(outlet).strip().upper()
                    if out_upper.startswith("DF") or "DUFAN" in out_upper:
                        area = "DUFAN"
                    elif out_upper.startswith(("SW", "OD", "AT", "AW")) or any(k in out_upper for k in ("SEA WORLD", "SAMUDRA", "ATLANTIS", "AWA")):
                        area = "AWAPARK"
                    elif out_upper.startswith(("TJ", "JB", "OL")) or any(k in out_upper for k in ("OMBAK", "JBL", "ONLINE", "BEACH")):
                        area = "BEACHPARK"
                    else:
                        area = "DUFAN"  # Default to Dufan if unrecognized retail counter

                current_items.append({
                    "file_source": path.name,
                    "year": row_year,
                    "date": date_str,
                    "month": current_date.strftime("%Y-%m"),
                    "hour": current_hour,
                    "invoice": current_invoice or "",
                    "outlet": outlet,
                    "area": area,
                    "product": product,
                    "qty": qty,
                    "item_net_sales": sales_raw,
                    "net_sales": sales_raw,
                    "transaction_total": 0.0,
                    "invoice_discount": 0.0,
                })

            if current_items:
                finalize_transaction(None)
    finally:
        workbook.close()

    return rows


def parse_budget_and_visitor(budget_path: Path, mapping_path: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Parse master budget file for daily target rows and visitor actuals."""
    if not budget_path.exists():
        return [], []

    outlet_mapping = read_outlet_mapping()
    wb = load_workbook(budget_path, read_only=True, data_only=True)
    daily_targets: list[dict[str, Any]] = []
    visitors: list[dict[str, Any]] = []

    try:
        # 1. Budget Targets dari sheet TARGET_REVENUE, DAY_WEIGHTS, dan HOLIDAYS
        if "TARGET_REVENUE" in wb.sheetnames and "DAY_WEIGHTS" in wb.sheetnames:
            weights: dict[str, float] = {}
            for day_type, weight, *_ in wb["DAY_WEIGHTS"].iter_rows(min_row=4, values_only=True):
                if day_type:
                    weights[str(day_type).strip().upper()] = _number(weight)

            holidays: dict[str, tuple[str, float | None]] = {}
            if "HOLIDAYS" in wb.sheetnames:
                for holiday_date, _, day_type, weight_override in wb["HOLIDAYS"].iter_rows(min_row=4, values_only=True):
                    parsed_date = _date(holiday_date)
                    if parsed_date:
                        override = _number(weight_override) if weight_override not in (None, "") else None
                        holidays[parsed_date.strftime("%Y-%m-%d")] = (
                            str(day_type or "HOLIDAY").strip().upper(),
                            override,
                        )

            monthly_rows: list[tuple[datetime, Any, Any, float]] = []
            for month_value, outlet_code, outlet_name, monthly_target in wb["TARGET_REVENUE"].iter_rows(min_row=4, values_only=True):
                parsed_month = _date(month_value)
                if parsed_month and outlet_code:
                    monthly_rows.append((parsed_month, outlet_code, outlet_name, _number(monthly_target)))

            from calendar import monthrange
            for month_value, outlet_code, outlet_name, monthly_target in monthly_rows:
                days_in_month = monthrange(month_value.year, month_value.month)[1]
                daily_plan: list[tuple[datetime, str, float]] = []
                for day_number in range(1, days_in_month + 1):
                    current_day = datetime(month_value.year, month_value.month, day_number)
                    day_type, override = _budget_day_type(current_day, holidays)
                    daily_plan.append((current_day, day_type, override if override is not None else weights.get(day_type, 1.0)))

                total_weight = sum(w for _, _, w in daily_plan)
                resolved_outlet = _budget_outlet_name(outlet_code, outlet_name, outlet_mapping)
                for current_day, day_type, weight in daily_plan:
                    daily_targets.append({
                        "date": current_day.strftime("%Y-%m-%d"),
                        "month": current_day.strftime("%Y-%m"),
                        "outlet": resolved_outlet,
                        "area": outlet_mapping.get(resolved_outlet, "Tidak terpetakan"),
                        "target": monthly_target * weight / total_weight if total_weight else 0.0,
                    })

        # 2. Visitor Actuals
        if "VISITOR_ACTUAL" in wb.sheetnames:
            ws_vis = wb["VISITOR_ACTUAL"]
            for row in ws_vis.iter_rows(min_row=2, values_only=True):
                if not row or row[0] is None:
                    continue
                dt_val = _date(row[0])
                if not dt_val:
                    continue
                unit_name = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
                visitor_count = _number(row[2]) if len(row) > 2 else 0.0
                area_name = VISITOR_UNIT_TO_AREA.get(unit_name.upper(), "")
                visitors.append({
                    "date": dt_val.strftime("%Y-%m-%d"),
                    "month": dt_val.strftime("%Y-%m"),
                    "unit": unit_name,
                    "area": area_name,
                    "visitors": int(visitor_count),
                })
    finally:
        wb.close()

    return daily_targets, visitors


def sync_lookup_data(conn: sqlite3.Connection, force: bool = False) -> int:
    """Sinkronisasi data master produk/supplier/kategori dari DATA_LOOKUP.xlsx ke SQLite."""
    if not LOOKUP_FILE.exists():
        return 0
    l_stat = LOOKUP_FILE.stat()
    l_key = str(LOOKUP_FILE.resolve())
    l_mtime = int(l_stat.st_mtime_ns)
    l_size = int(l_stat.st_size)

    cursor = conn.execute(
        "SELECT file_mtime, file_size FROM sync_meta WHERE file_path = ?", (l_key,)
    )
    l_meta = cursor.fetchone()

    cur_count = 0
    try:
        cur_count = conn.execute("SELECT COUNT(*) FROM product_lookup").fetchone()[0]
    except Exception:
        cur_count = 0

    if force or cur_count == 0 or not l_meta or l_meta["file_mtime"] != l_mtime or l_meta["file_size"] != l_size:
        wb = load_workbook(LOOKUP_FILE, data_only=True, read_only=True)
        sheet_name = "DATA JUAL 23-24-25-26"
        ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

        rows_to_insert = []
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

            hpp_val = _number(row[5]) if len(row) > 5 else 0.0
            hj_val = _number(row[6]) if len(row) > 6 else 0.0
            maskot = str(row[7]).strip() if len(row) > 7 and row[7] is not None else ""

            if clean_name:
                rows_to_insert.append((clean_name, clean_code, supplier, kategori, jenis, hpp_val, hj_val, maskot))

        wb.close()

        conn.execute("BEGIN TRANSACTION;")
        conn.executemany(
            """
            INSERT OR REPLACE INTO product_lookup (product, code, supplier, category, jenis, hpp, harga_jual, maskot)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            rows_to_insert,
        )
        conn.execute(
            """
            INSERT OR REPLACE INTO sync_meta (file_path, file_type, file_mtime, file_size, last_synced)
            VALUES (?, 'lookup', ?, ?, ?)
            """,
            (l_key, l_mtime, l_size, datetime.now().isoformat()),
        )
        conn.commit()
        return len(rows_to_insert)
    return 0


def parse_dufan_visitor_file(file_path: Path, year: int, max_month: int = 12) -> list[dict[str, Any]]:
    """
    Parser universal untuk file Rekap Harian Dufan (2025, 2026, dst).
    Menggunakan Dynamic Label Matching untuk menemukan letak baris tanpa hardcode row index.
    """
    wb = load_workbook(file_path, data_only=True)
    results: list[dict[str, Any]] = []

    month_aliases = {
        1: ['JANUARI', 'JAN'], 2: ['FEBRUARI', 'FEB'], 3: ['MARET', 'MAR'],
        4: ['APRIL', 'APR'], 5: ['MEI'], 6: ['JUNI', 'JUN'],
        7: ['JULI', 'JUL'], 8: ['AGUSTUS', 'AGUST', 'AGT'], 9: ['SEPTEMBER', 'SEPT', 'SEP'],
        10: ['OKTOBER', 'OKT'], 11: ['NOVEMBER', 'NOV'], 12: ['DESEMBER', 'DES']
    }

    try:
        for m in range(1, max_month + 1):
            target_sheet = None
            for alias in month_aliases.get(m, []):
                for sname in wb.sheetnames:
                    if sname.strip().upper() == alias:
                        target_sheet = wb[sname]
                        break
                if target_sheet:
                    break
            if not target_sheet:
                continue

            ws = target_sheet
            row_map: dict[str, int] = {}
            for r in range(1, min(65, ws.max_row + 1)):
                val = str(ws.cell(r, 2).value or '').strip().upper()
                if 'JUMLAH INDIVIDU (A+B+C+D)' in val:
                    row_map['INDIV'] = r
                elif 'PENGUNJUNG TIDAK BAYAR' in val:
                    row_map['TDK_BYR'] = r
                elif 'ROMBONGAN LANGSUNG UMUM' in val:
                    row_map['RL1'] = r
                elif 'ROMBONGAN LANGSUNG PELAJAR' in val:
                    row_map['RL2'] = r
                elif 'ROMBONGAN DIRECT DAERAH UMUM' in val:
                    row_map['RL3'] = r
                elif 'ROMBONGAN DIRECT DAERAH PELAJAR' in val:
                    row_map['RL4'] = r
                elif 'ROMBONGAN AGEN UMUM' in val:
                    row_map['RA1'] = r
                elif 'ROMBONGAN AGEN PELAJAR' in val:
                    row_map['RA2'] = r

            if 'INDIV' not in row_map:
                continue

            _, days_in_m = calendar.monthrange(year, m)
            for d in range(1, days_in_m + 1):
                col = 2 + d
                date_str = f"{year}-{m:02d}-{d:02d}"

                cell_indiv = ws.cell(row_map['INDIV'], col).value if 'INDIV' in row_map else 0
                cell_tdk_byr = ws.cell(row_map['TDK_BYR'], col).value if 'TDK_BYR' in row_map else 0
                indiv_byr = int(_number(cell_indiv))
                tdk_byr = int(_number(cell_tdk_byr))
                indiv = indiv_byr + tdk_byr

                rl_keys = ['RL1', 'RL2', 'RL3', 'RL4']
                rl = sum(int(_number(ws.cell(row_map[k], col).value)) for k in rl_keys if k in row_map)

                ra_keys = ['RA1', 'RA2']
                ra = sum(int(_number(ws.cell(row_map[k], col).value)) for k in ra_keys if k in row_map)

                tot = indiv + rl + ra

                results.append({
                    'date': date_str,
                    'month': f"{year}-{m:02d}",
                    'unit': 'Dufan',
                    'area': 'DUFAN',
                    'visitors_individu': indiv,
                    'visitors_individu_bayar': indiv_byr,
                    'visitors_tidak_bayar': tdk_byr,
                    'visitors_rombongan_langsung': rl,
                    'visitors_rombongan_agen': ra,
                    'visitors_rombongan_total': rl + ra,
                    'visitors': tot
                })
    finally:
        wb.close()
    return results


def parse_seaworld_visitor_file(file_path: Path, year: int, max_month: int = 12) -> list[dict[str, Any]]:
    """
    Parser universal untuk file Rekap Harian SeaWorld (.xls) (2025, 2026, dst).
    Menggunakan Dynamic Label Matching dan Column Scanning untuk membaca data harian secara presisi.
    Formula:
      - visitor_individu = Baris JUMLAI PENGUNJUNG INDIVIDU + Baris JUMLAI PENGUNJUNG TIDAK BAYAR
      - visitors_rombongan_langsung = Baris JumlAI Pengunjung Romb. Langsung
      - visitors_rombongan_agen = Baris JumlAI Pengunjung Romb. Agen
      - visitors_rombongan_total = Langsung + Agen
      - visitors = visitor_individu + visitors_rombongan_total
    """
    import xlrd
    wb = xlrd.open_workbook(str(file_path))
    results: list[dict[str, Any]] = []

    month_aliases = {
        1: ['JANUARI', 'JAN'], 2: ['FEBRUARI', 'FEB'], 3: ['MARET', 'MAR'],
        4: ['APRIL', 'APR'], 5: ['MEI'], 6: ['JUNI', 'JUN'],
        7: ['JULI', 'JUL'], 8: ['AGUSTUS', 'AGUST', 'AGT'], 9: ['SEPTEMBER', 'SEPT', 'SEP'],
        10: ['OKTOBER', 'OKT'], 11: ['NOVEMBER', 'NOV'], 12: ['DESEMBER', 'DES']
    }

    try:
        for m in range(1, max_month + 1):
            target_sheet = None
            aliases = month_aliases.get(m, [])
            for sname in wb.sheet_names():
                if sname.strip().upper() in aliases:
                    target_sheet = wb.sheet_by_name(sname)
                    break
            if not target_sheet:
                continue

            sh = target_sheet
            # Dynamic Label Matching across columns 0..4
            row_map: dict[str, int] = {}
            for r in range(min(70, sh.nrows)):
                row_txt = ' '.join(str(sh.cell_value(r, c)).strip().upper() for c in range(min(5, sh.ncols)))
                if 'JUMLA' in row_txt and 'INDIVIDU' in row_txt:
                    row_map['INDIV'] = r
                elif 'JUMLA' in row_txt and 'TIDAK BAYAR' in row_txt:
                    row_map['TDK_BYR'] = r
                elif 'JUMLA' in row_txt and 'LANGSUNG' in row_txt and 'ROMB' in row_txt:
                    row_map['RL'] = r
                elif 'JUMLA' in row_txt and 'AGEN' in row_txt and 'ROMB' in row_txt:
                    row_map['RA'] = r

            if 'INDIV' not in row_map:
                continue

            # Dynamic Column Matching for Days 1..31
            day_cols: dict[int, int] = {}
            for r in range(1, 6):
                cols: dict[int, int] = {}
                for c in range(sh.ncols):
                    val = sh.cell_value(r, c)
                    try:
                        if isinstance(val, (int, float)) and int(val) == val and 1 <= int(val) <= 31:
                            cols[int(val)] = c
                    except Exception:
                        pass
                if 1 in cols and 2 in cols:
                    day_cols = cols
                    break

            _, days_in_m = calendar.monthrange(year, m)
            for d in range(1, days_in_m + 1):
                if d not in day_cols:
                    continue
                col = day_cols[d]
                date_str = f"{year}-{m:02d}-{d:02d}"

                cell_indiv = sh.cell_value(row_map['INDIV'], col) if 'INDIV' in row_map else 0
                cell_tdk_byr = sh.cell_value(row_map['TDK_BYR'], col) if 'TDK_BYR' in row_map else 0
                indiv_byr = int(_number(cell_indiv))
                tdk_byr = int(_number(cell_tdk_byr))
                indiv = indiv_byr + tdk_byr

                cell_rl = sh.cell_value(row_map['RL'], col) if 'RL' in row_map else 0
                rl = int(_number(cell_rl))

                cell_ra = sh.cell_value(row_map['RA'], col) if 'RA' in row_map else 0
                ra = int(_number(cell_ra))

                tot = indiv + rl + ra

                results.append({
                    'date': date_str,
                    'month': f"{year}-{m:02d}",
                    'unit': 'SeaWorld',
                    'area': 'AWAPARK',
                    'visitors_individu': indiv,
                    'visitors_individu_bayar': indiv_byr,
                    'visitors_tidak_bayar': tdk_byr,
                    'visitors_rombongan_langsung': rl,
                    'visitors_rombongan_agen': ra,
                    'visitors_rombongan_total': rl + ra,
                    'visitors': tot
                })
    finally:
        pass

    return results


def parse_samudra_visitor_file(file_path: Path, year: int, max_month: int = 12) -> list[dict[str, Any]]:
    """
    Parser universal untuk file Rekap Harian Samudra (.xlsx) (2025, 2026, dst).
    Menggunakan Dynamic Label Matching dan Column Scanning untuk membaca data harian secara presisi.
    Formula:
      - visitor_individu = Baris JUMLAH PENGUNJUNG INDIVIDU + Baris JUMLAH PENGUNJUNG TIDAK BAYAR
      - visitors_rombongan_langsung = Baris Jumlah Pengunjung Romb. Langsung
      - visitors_rombongan_agen = Baris Jumlah Pengunjung Romb. Agen
      - visitors_rombongan_total = Langsung + Agen
      - visitors = visitor_individu + visitors_rombongan_total
    """
    wb = load_workbook(file_path, data_only=True)
    results: list[dict[str, Any]] = []

    month_aliases = {
        1: ['JANUARI', 'JAN'], 2: ['FEBRUARI', 'FEB'], 3: ['MARET', 'MAR'],
        4: ['APRIL', 'APR'], 5: ['MEI'], 6: ['JUNI', 'JUN'],
        7: ['JULI', 'JUL'], 8: ['AGUSTUS', 'AGUST', 'AGT'], 9: ['SEPTEMBER', 'SEPT', 'SEP'],
        10: ['OKTOBER', 'OKT'], 11: ['NOVEMBER', 'NOV'], 12: ['DESEMBER', 'DES']
    }

    try:
        for m in range(1, max_month + 1):
            target_sheet = None
            aliases = month_aliases.get(m, [])
            for sname in wb.sheetnames:
                if sname.strip().upper() in aliases:
                    target_sheet = wb[sname]
                    break
            if not target_sheet:
                continue

            ws = target_sheet
            # Dynamic Label Matching across columns 1..6
            row_map: dict[str, int] = {}
            for r in range(1, min(75, ws.max_row + 1)):
                row_txt = " ".join(str(ws.cell(r, c).value or "").strip().upper() for c in range(1, min(6, ws.max_column + 1)))
                if "JUMLAH PENGUNJUNG INDIVIDU" in row_txt or ("JUMLAH" in row_txt and "INDIVIDU" in row_txt and "PENGUNJUNG" in row_txt):
                    if "INDIV" not in row_map: row_map["INDIV"] = r
                elif "TIDAK BAYAR" in row_txt and "JUMLAH" in row_txt:
                    if "TDK_BYR" not in row_map: row_map["TDK_BYR"] = r
                elif "ROMB" in row_txt and "LANGSUNG" in row_txt and ("JUMLAH" in row_txt or "PENGUNJUNG" in row_txt):
                    if "RL" not in row_map: row_map["RL"] = r
                elif "ROMB" in row_txt and "AGEN" in row_txt and ("JUMLAH" in row_txt or "PENGUNJUNG" in row_txt):
                    if "RA" not in row_map: row_map["RA"] = r

            if "INDIV" not in row_map:
                continue

            # Dynamic Column Matching for Days 1..31
            day_cols: dict[int, int] = {}
            for r in range(3, 8):
                cols: dict[int, int] = {}
                for c in range(1, ws.max_column + 1):
                    val = ws.cell(r, c).value
                    try:
                        if isinstance(val, (int, float)) and int(val) == val and 1 <= int(val) <= 31:
                            cols[int(val)] = c
                    except Exception:
                        pass
                if 1 in cols and 2 in cols:
                    day_cols = cols
                    break

            _, days_in_m = calendar.monthrange(year, m)
            for d in range(1, days_in_m + 1):
                if d not in day_cols:
                    continue
                col = day_cols[d]
                date_str = f"{year}-{m:02d}-{d:02d}"

                cell_indiv = ws.cell(row_map['INDIV'], col).value if 'INDIV' in row_map else 0
                cell_tdk_byr = ws.cell(row_map['TDK_BYR'], col).value if 'TDK_BYR' in row_map else 0
                indiv_byr = int(_number(cell_indiv))
                tdk_byr = int(_number(cell_tdk_byr))
                indiv = indiv_byr + tdk_byr

                cell_rl = ws.cell(row_map['RL'], col).value if 'RL' in row_map else 0
                rl = int(_number(cell_rl))

                cell_ra = ws.cell(row_map['RA'], col).value if 'RA' in row_map else 0
                ra = int(_number(cell_ra))

                tot = indiv + rl + ra

                results.append({
                    'date': date_str,
                    'month': f"{year}-{m:02d}",
                    'unit': 'Samudra',
                    'area': 'AWAPARK',
                    'visitors_individu': indiv,
                    'visitors_individu_bayar': indiv_byr,
                    'visitors_tidak_bayar': tdk_byr,
                    'visitors_rombongan_langsung': rl,
                    'visitors_rombongan_agen': ra,
                    'visitors_rombongan_total': rl + ra,
                    'visitors': tot
                })
    finally:
        wb.close()

    return results


def parse_atlantis_visitor_file(file_path: Path, year: int, max_month: int = 12) -> list[dict[str, Any]]:
    """
    Parser universal untuk file Rekap Harian Atlantis (.xlsx) (2025, 2026, dst).
    Menggunakan Dynamic Label Matching dan Column Scanning untuk membaca data harian secara presisi.
    Formula:
      - visitor_individu = Baris JUMLAH PENGUNJUNG INDIVIDU BAYAR + Baris JUMLAH PENGUNJUNG TIDAK BAYAR
      - visitors_rombongan_langsung = Baris JUMLAH PENGUNJUNG JABODETABEK
      - visitors_rombongan_agen = Baris JUMLAH PENGUNJUNG ROMB. AGEN
      - visitors_rombongan_total = Langsung + Agen
      - visitors = visitor_individu + visitors_rombongan_total
    """
    wb = load_workbook(file_path, data_only=True)
    results: list[dict[str, Any]] = []

    month_aliases = {
        1: ['JAN', 'JAN WD', 'JANUARI'], 2: ['FEB', 'FEB WD', 'FEBRUARI'], 3: ['MARET', 'MARET WD', 'MAR'],
        4: ['APRIL', 'APRIL WD', 'APR'], 5: ['MEI', 'MEI WD'], 6: ['JUNI', 'JUN', 'JUN WD'],
        7: ['JULI', 'JULI WD', 'JUL'], 8: ['AGUST', 'AGUST WD', 'AGUSTUS', 'AGT'], 9: ['SEPT', 'SEPT WD', 'SEPTEMBER', 'SEP'],
        10: ['OKT', 'OKT WD', 'OKTOBER'], 11: ['NOV', 'NOV WD', 'NOVEMBER'], 12: ['DES', 'DES WD', 'DESEMBER']
    }

    try:
        for m in range(1, max_month + 1):
            target_sheet = None
            aliases = month_aliases.get(m, [])
            for sname in wb.sheetnames:
                if sname.strip().upper() in aliases:
                    target_sheet = wb[sname]
                    break
            if not target_sheet:
                continue

            ws = target_sheet
            # Dynamic Label Matching across columns 1..6
            row_map: dict[str, int] = {}
            for r in range(1, min(75, ws.max_row + 1)):
                row_txt = " ".join(str(ws.cell(r, c).value or "").strip().upper() for c in range(1, min(6, ws.max_column + 1)))
                if "JUMLAH PENGUNJUNG INDIVIDU BAYAR" in row_txt or ("INDIVIDU" in row_txt and "BAYAR" in row_txt and "JUMLAH" in row_txt):
                    if "INDIV_BYR" not in row_map: row_map["INDIV_BYR"] = r
                elif "TIDAK BAYAR" in row_txt and "JUMLAH" in row_txt:
                    if "TDK_BYR" not in row_map: row_map["TDK_BYR"] = r
                elif "JUMLAH" in row_txt and "JABODETABEK" in row_txt:
                    if "RL" not in row_map: row_map["RL"] = r
                elif "JUMLAH" in row_txt and "AGEN" in row_txt and ("ROMB" in row_txt or "PENGUNJUNG" in row_txt):
                    if "RA" not in row_map: row_map["RA"] = r

            if "INDIV_BYR" not in row_map:
                continue

            # Dynamic Column Matching for Days 1..31
            day_cols: dict[int, int] = {}
            for r in range(3, 8):
                cols: dict[int, int] = {}
                for c in range(1, ws.max_column + 1):
                    val = ws.cell(r, c).value
                    try:
                        if isinstance(val, (int, float)) and int(val) == val and 1 <= int(val) <= 31:
                            cols[int(val)] = c
                        elif isinstance(val, str) and val.strip().isdigit() and 1 <= int(val.strip()) <= 31:
                            cols[int(val.strip())] = c
                    except Exception:
                        pass
                if 1 in cols and 2 in cols:
                    day_cols = cols
                    break

            _, days_in_m = calendar.monthrange(year, m)
            for d in range(1, days_in_m + 1):
                if d not in day_cols:
                    continue
                col = day_cols[d]
                date_str = f"{year}-{m:02d}-{d:02d}"

                cell_indiv = ws.cell(row_map['INDIV_BYR'], col).value if 'INDIV_BYR' in row_map else 0
                cell_tdk_byr = ws.cell(row_map['TDK_BYR'], col).value if 'TDK_BYR' in row_map else 0
                indiv_byr = int(_number(cell_indiv))
                tdk_byr = int(_number(cell_tdk_byr))
                indiv = indiv_byr + tdk_byr

                cell_rl = ws.cell(row_map['RL'], col).value if 'RL' in row_map else 0
                rl = int(_number(cell_rl))

                cell_ra = ws.cell(row_map['RA'], col).value if 'RA' in row_map else 0
                ra = int(_number(cell_ra))

                tot = indiv + rl + ra

                results.append({
                    'date': date_str,
                    'month': f"{year}-{m:02d}",
                    'unit': 'Atlantis',
                    'area': 'AWAPARK',
                    'visitors_individu': indiv,
                    'visitors_individu_bayar': indiv_byr,
                    'visitors_tidak_bayar': tdk_byr,
                    'visitors_rombongan_langsung': rl,
                    'visitors_rombongan_agen': ra,
                    'visitors_rombongan_total': rl + ra,
                    'visitors': tot
                })
    finally:
        wb.close()

    return results


def sync_visitor_data(conn: sqlite3.Connection, force: bool = False) -> int:
    """
    Sinkronisasi data pengunjung terkurasi dari folder data/visitor/ ke tabel visitor_actual.
    Mendukung unit: DUFAN, SEAWORLD, SAMUDRA, dan ATLANTIS (2025 & 2026).
    """
    if not VISITOR_ROOT_DIR.exists():
        return 0

    total_synced = 0
    visitor_jobs: list[tuple[str, Path, int]] = []

    # Scan seluruh folder tahun (2025, 2026, 2027, dst.) secara dinamis
    for year_dir in sorted(VISITOR_ROOT_DIR.iterdir()):
        if not year_dir.is_dir() or not re.fullmatch(r"\d{4}", year_dir.name):
            continue
        yr = int(year_dir.name)
        for p in year_dir.glob("*DUFAN*.xls*"):
            if not p.name.startswith("~$"):
                visitor_jobs.append(("Dufan", p, yr))
        for p in year_dir.glob("*SEAWORLD*.xls*"):
            if not p.name.startswith("~$"):
                visitor_jobs.append(("SeaWorld", p, yr))
        for p in year_dir.glob("*SAMUDRA*.xls*"):
            if not p.name.startswith("~$"):
                visitor_jobs.append(("Samudra", p, yr))
        for p in year_dir.glob("*ATLANTIS*.xls*"):
            if not p.name.startswith("~$"):
                visitor_jobs.append(("Atlantis", p, yr))

    try:
        conn.execute("ALTER TABLE visitor_actual ADD COLUMN visitors_individu_bayar INTEGER DEFAULT 0;")
    except Exception:
        pass
    try:
        conn.execute("ALTER TABLE visitor_actual ADD COLUMN visitors_tidak_bayar INTEGER DEFAULT 0;")
    except Exception:
        pass

    for unit, f_path, year in visitor_jobs:
        f_stat = f_path.stat()
        f_key = str(f_path.resolve())
        f_mtime = int(f_stat.st_mtime_ns)
        f_size = int(f_stat.st_size)

        cursor = conn.execute(
            "SELECT file_mtime, file_size FROM sync_meta WHERE file_path = ?", (f_key,)
        )
        v_meta = cursor.fetchone()

        db_count = conn.execute(
            "SELECT COUNT(*) FROM visitor_actual WHERE unit = ? AND date LIKE ?",
            (unit, f"{year}%")
        ).fetchone()[0]

        if force or db_count == 0 or not v_meta or v_meta["file_mtime"] != f_mtime or v_meta["file_size"] != f_size:
            print(f"🔄 Sinkronisasi pengunjung {unit} {year} ({f_path.name}) ke DB ...")
            if unit == "Dufan":
                records = parse_dufan_visitor_file(f_path, year, max_month=12)
            elif unit == "SeaWorld":
                records = parse_seaworld_visitor_file(f_path, year, max_month=12)
            elif unit == "Samudra":
                records = parse_samudra_visitor_file(f_path, year, max_month=12)
            elif unit == "Atlantis":
                records = parse_atlantis_visitor_file(f_path, year, max_month=12)
            else:
                records = []

            if records:
                conn.execute("BEGIN TRANSACTION;")
                conn.executemany(
                    """
                    INSERT INTO visitor_actual (
                        date, month, unit, area, visitors,
                        visitors_individu, visitors_individu_bayar, visitors_tidak_bayar,
                        visitors_rombongan_langsung, visitors_rombongan_agen, visitors_rombongan_total
                    )
                    VALUES (
                        :date, :month, :unit, :area, :visitors,
                        :visitors_individu, :visitors_individu_bayar, :visitors_tidak_bayar,
                        :visitors_rombongan_langsung, :visitors_rombongan_agen, :visitors_rombongan_total
                    )
                    ON CONFLICT(date, unit) DO UPDATE SET
                        month = excluded.month,
                        area = excluded.area,
                        visitors = excluded.visitors,
                        visitors_individu = excluded.visitors_individu,
                        visitors_individu_bayar = excluded.visitors_individu_bayar,
                        visitors_tidak_bayar = excluded.visitors_tidak_bayar,
                        visitors_rombongan_langsung = excluded.visitors_rombongan_langsung,
                        visitors_rombongan_agen = excluded.visitors_rombongan_agen,
                        visitors_rombongan_total = excluded.visitors_rombongan_total
                    """,
                    records,
                )
                conn.execute(
                    """
                    INSERT OR REPLACE INTO sync_meta (file_path, file_type, file_mtime, file_size, last_synced)
                    VALUES (?, 'visitor', ?, ?, ?)
                    """,
                    (f_key, f_mtime, f_size, datetime.now().isoformat()),
                )
                conn.commit()
                total_synced += len(records)

    cur_total = conn.execute("SELECT COUNT(*) FROM visitor_actual").fetchone()[0]
    return cur_total


def sync_database(force: bool = False) -> dict[str, Any]:
    """
    Sinkronisasi file Excel ke SQLite Database secara otomatis & bertahap (incremental).
    Hanya file yang baru atau memiliki perubahan mtime/size yang akan diproses.
    """
    init_db()
    conn = get_connection()
    stats = {"sales_files_synced": 0, "sales_rows_inserted": 0, "budget_synced": False, "visitors_count": 0, "lookup_synced": 0}

    try:
        # Sync Master Lookup
        stats["lookup_synced"] = sync_lookup_data(conn, force=force)

        # Cari semua file sales
        sales_files: list[Path] = []
        if SALES_ROOT_DIR.exists():
            for source_dir in sorted(SALES_ROOT_DIR.iterdir()):
                if not source_dir.is_dir() or not SALES_DETAIL_DIR_PATTERN.match(source_dir.name):
                    continue
                sales_files.extend(
                    p for p in source_dir.glob("*.xlsx") if not p.name.startswith("~$")
                )

        outlet_mapping = read_outlet_mapping()

        # 0. Clean up sales files that have been removed from disk
        existing_file_keys = {str(p.resolve()) for p in sales_files}
        cursor = conn.execute("SELECT file_path FROM sync_meta WHERE file_type = 'sales'")
        for row in cursor.fetchall():
            f_key = row["file_path"]
            if f_key not in existing_file_keys:
                f_name = Path(f_key).name
                print(f"🗑️ Membersihkan data file sales yang telah dihapus: {f_name}")
                conn.execute("BEGIN TRANSACTION;")
                conn.execute("DELETE FROM sales_items WHERE file_source = ?", (f_name,))
                conn.execute("DELETE FROM sync_meta WHERE file_path = ?", (f_key,))
                conn.commit()

        # 1. Sync Sales Files
        for s_file in sales_files:
            file_stat = s_file.stat()
            file_key = str(s_file.resolve())
            mtime = int(file_stat.st_mtime_ns)
            size = int(file_stat.st_size)

            cursor = conn.execute(
                "SELECT file_mtime, file_size FROM sync_meta WHERE file_path = ?", (file_key,)
            )
            meta = cursor.fetchone()

            if force or not meta or meta["file_mtime"] != mtime or meta["file_size"] != size:
                print(f"🔄 Sinkronisasi file sales ke DB: {s_file.name} ...")
                rows = parse_sales_file(s_file, outlet_mapping)

                conn.execute("BEGIN TRANSACTION;")
                conn.execute("DELETE FROM sales_items WHERE file_source = ?", (s_file.name,))
                conn.executemany(
                    """
                    INSERT INTO sales_items (
                        file_source, year, date, month, hour, invoice,
                        outlet, area, product, qty, item_net_sales,
                        net_sales, transaction_total, invoice_discount
                    ) VALUES (
                        :file_source, :year, :date, :month, :hour, :invoice,
                        :outlet, :area, :product, :qty, :item_net_sales,
                        :net_sales, :transaction_total, :invoice_discount
                    )
                    """,
                    rows,
                )

                conn.execute(
                    """
                    INSERT OR REPLACE INTO sync_meta (file_path, file_type, file_mtime, file_size, last_synced)
                    VALUES (?, 'sales', ?, ?, ?)
                    """,
                    (file_key, mtime, size, datetime.now().isoformat()),
                )
                conn.commit()
                stats["sales_files_synced"] += 1
                stats["sales_rows_inserted"] += len(rows)

        # 2. Sync Budget Targets per tahun (2026, 2027, dst.) tanpa saling menghapus
        active_m_file = _get_active_mapping_file() or MAPPING_FILE
        budget_files = _get_all_budget_files()
        for b_year, active_b_file in budget_files:
            if not active_b_file.exists():
                continue
            b_stat = active_b_file.stat()
            b_key = str(active_b_file.resolve())
            b_mtime = int(b_stat.st_mtime_ns)
            b_size = int(b_stat.st_size)

            cursor = conn.execute(
                "SELECT file_mtime, file_size FROM sync_meta WHERE file_path = ?", (b_key,)
            )
            b_meta = cursor.fetchone()
            yr_rows_cnt = conn.execute(
                "SELECT COUNT(*) FROM budget_daily WHERE substr(date, 1, 4) = ?", (str(b_year),)
            ).fetchone()[0]

            if force or yr_rows_cnt == 0 or not b_meta or b_meta["file_mtime"] != b_mtime or b_meta["file_size"] != b_size:
                print(f"🔄 Sinkronisasi file Budget {b_year} ({active_b_file.name}) ke DB ...")
                targets, _ = parse_budget_and_visitor(active_b_file, active_m_file)
                if targets:
                    years_in_file = sorted({t["date"][:4] for t in targets})
                    conn.execute("BEGIN TRANSACTION;")
                    for y_str in years_in_file:
                        conn.execute("DELETE FROM budget_daily WHERE substr(date, 1, 4) = ?;", (y_str,))
                    conn.executemany(
                        """
                        INSERT INTO budget_daily (date, month, outlet, area, target)
                        VALUES (:date, :month, :outlet, :area, :target)
                        """,
                        targets,
                    )

                    conn.execute(
                        """
                        INSERT OR REPLACE INTO sync_meta (file_path, file_type, file_mtime, file_size, last_synced)
                        VALUES (?, 'budget', ?, ?, ?)
                        """,
                        (b_key, b_mtime, b_size, datetime.now().isoformat()),
                    )
                    conn.commit()
                    stats["budget_synced"] = True

        # 3. Sync Curated Visitor Data (Dufan 2025 & 2026, dst)
        stats["visitors_count"] = sync_visitor_data(conn, force=force)

        # 4. Clean-up: Pastikan tidak ada sisa transaksi dengan area UNKNOWN di database
        conn.execute("""
            UPDATE sales_items
            SET area = CASE
                WHEN UPPER(outlet) LIKE 'DF%' OR UPPER(outlet) LIKE '%DUFAN%' THEN 'DUFAN'
                WHEN UPPER(outlet) LIKE 'SW%' OR UPPER(outlet) LIKE 'OD%' OR UPPER(outlet) LIKE 'AT%' OR UPPER(outlet) LIKE 'AW%' 
                     OR UPPER(outlet) LIKE '%SEA WORLD%' OR UPPER(outlet) LIKE '%SAMUDRA%' OR UPPER(outlet) LIKE '%ATLANTIS%' THEN 'AWAPARK'
                WHEN UPPER(outlet) LIKE 'TJ%' OR UPPER(outlet) LIKE 'JB%' OR UPPER(outlet) LIKE 'OL%' 
                     OR UPPER(outlet) LIKE '%OMBAK%' OR UPPER(outlet) LIKE '%JBL%' OR UPPER(outlet) LIKE '%ONLINE%' THEN 'BEACHPARK'
                ELSE 'DUFAN'
            END
            WHERE area = 'UNKNOWN' OR area IS NULL;
        """)
        conn.commit()
    finally:
        conn.close()

    return stats


if __name__ == "__main__":
    res = sync_database(force=True)
    print("Hasil ETL Database Sync:", res)
