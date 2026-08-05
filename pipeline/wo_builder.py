"""Build WO and KQBD sheets based on Checklist steps 45 onwards.

VERIFIED DATA STRUCTURE (from file mẫu MxLoader_20 máy...):
  - Macro_nháp row i  <-> Condition row i (1-1 positional alignment, 105 rows each)
  - Each (assetnum, inspformnum) has N Macro rows and N rounds (maintenance events)
  - Import WO: 1 WO per (assetnum, inspformnum, round_idx)
    * WO ACTSTART = MAX date across all Macro rows for that (assetnum, inspformnum, round)
  - KQBD thông số: for Macro row i / Condition row i / round j:
    * WONUM = WO for (assetnum, inspformnum, round_idx=j)
    * ENTEREDDATE = Macro_row_i[round_j] (each row's OWN date, may differ from WO date)
  - assetnum -> inspformnum: from Import PM via JPNUM matching Condition INSPFORMNUM
"""
from __future__ import annotations

from collections import Counter, defaultdict
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet


def parse_date(value: Any) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if isinstance(value, (int, float)):
        try:
            from openpyxl.utils.datetime import from_excel
            return from_excel(value)
        except Exception:
            pass
    if isinstance(value, str):
        # Clean up the string for better parsing
        val_raw = value.strip()
        if not val_raw:
            return None
            
        # Handle +00:00 or .000 etc for ISO-like strings
        val_str = val_raw.split("+")[0].split(".")[0].strip() if "+" in val_raw else val_raw
        
        # Comprehensive list of formats to handle almost any reasonable Excel text date
        extended_formats = (
            # 4-digit year formats (Vietnam/Euro priority)
            "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%m-%d-%Y", "%d.%m.%Y", "%m.%d.%Y",
            "%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d",
            "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S",
            "%b %Y", "%b-%Y", "%b.%Y", "%Y %b", "%Y-%b", 
            "%d %b %Y", "%d-%b-%Y", "%d.%b.%Y", "%d/%b/%Y", "%b %d %Y",
            "%d%b%Y", "%d%b.%Y", "%d.%b%Y",
            
            # 2-digit year formats (Vietnam/Euro priority)
            "%d/%m/%y", "%m/%d/%y", "%d-%m-%y", "%m-%d-%y", "%d.%m.%y", "%m.%d.%y",
            "%y-%m-%d", "%y/%m/%d", "%y.%m.%d",
            "%b %y", "%b-%y", "%b.%y", "%y %b", "%y-%b",
            "%d %b %y", "%d-%b-%y", "%d.%b.%y", "%d/%b/%y", "%b %d %y",
            "%d%b%y", "%d%b.%y", "%d.%b%y",
            
            # Formats with full month names
            "%d %B %Y", "%d-%B-%Y", "%B %d %Y",
            "%d %B %y", "%d-%B-%y", "%B %d %y",
        )
        
        # First try parsing the cleaned ISO string
        for fmt in extended_formats:
            try:
                return datetime.strptime(val_str, fmt)
            except ValueError:
                continue
                
        # If that fails, try parsing the raw string (handles cases where dot-stripping messed up dd.Mon.yy)
        for fmt in extended_formats:
            try:
                return datetime.strptime(val_raw, fmt)
            except ValueError:
                continue
    return None



def smart_filter_date(dates: list) -> datetime | None:
    """Chọn ngày đại diện tốt nhất từ danh sách (có thể chứa None).

    Bước 1: Lọc bỏ None. Nếu rỗng → None (không tạo WO).
    Bước 2: Lọc ngày tương lai bất hợp lý (> hôm nay + 30 ngày).
            Vì kết quả bảo dưỡng đã xảy ra, ngày tương lai xa là lỗi gõ nhầm.
            Nếu sau lọc vẫn còn ngày → dùng tập đã lọc.
            Nếu tất cả đều bị lọc → fallback về tập Bước 1 (không mất WO).
    Bước 3: MODE – lấy ngày xuất hiện nhiều nhất.
    Bước 4: MAX – phân xử khi hòa, lấy ngày lớn nhất.
    """
    # Bước 1
    valid = [d for d in dates if d is not None]
    if not valid:
        return None

    # Bước 2
    cutoff = datetime.now() + timedelta(days=30)
    reasonable = [d for d in valid if d <= cutoff]
    pool = reasonable if reasonable else valid

    # Bước 3 + 4
    freq = Counter(pool)
    max_count = max(freq.values())
    candidates = [d for d, c in freq.items() if c == max_count]
    return max(candidates)


def format_iso(dt: datetime) -> str:
    return dt.strftime("%Y-%m-%dT00:00:00+00:00")


def format_ddmmyyyy(dt: datetime) -> str:
    return dt.strftime("%d/%m/%Y")


def _get_headers(ws: Worksheet, header_row: int = 1) -> list[str]:
    for r in ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True):
        return [str(c).strip() if c else "" for c in r]
    return []


def normalize_name(s: str) -> str:
    import re
    import unicodedata
    s = str(s)
    s = unicodedata.normalize('NFC', s)
    # Bước 1: Strip newline, tab và các whitespace đặc biệt
    s = s.replace("\n", " ").replace("\r", " ").replace("\t", " ")
    s = s.strip().lower()
    # Bước 2: Chuẩn hóa tiền tố "kế hoạch" ↔ "hướng dẫn" (khác nhau giữa file)
    s = s.replace("kế hoạch", "hướng dẫn")
    s = s.replace("kế  hoạch", "hướng dẫn")
    # Bước 3: Xóa khoảng trắng thừa (kể cả khoảng trắng sau dấu _ do newline gây ra)
    s = re.sub(r'_\s+', '_', s)   # "_  MÁY" → "_MÁY"
    s = re.sub(r'_+', '_', s)    # "__" → "_"
    s = re.sub(r'\s+', ' ', s)    # nhiều khoảng trắng → 1
    return s


def _fuzzy_match(macro_name: str, pm_desc: str) -> bool:
    """Fuzzy matching that strictly enforces frequency suffix but allows punctuation/spacing typos in the base name."""
    if macro_name == pm_desc:
        return True
    
    m_parts = macro_name.split("_")
    p_parts = pm_desc.split("_")
    
    # Must have frequency suffix and it must match exactly
    if len(m_parts) >= 2 and len(p_parts) >= 2:
        if m_parts[-1] != p_parts[-1]:
            return False

    def clean_words(s):
        import re
        s = s.replace('_', ' ')
        s = re.sub(r'[^\w\s]', ' ', s)
        words = set(s.split())
        noise = {"pscm", "part", "center", "dlg"}
        return words - noise

    # Compare the base name (everything except the last frequency part)
    m_base = "_".join(m_parts[:-1]) if len(m_parts) >= 2 else macro_name
    p_base = "_".join(p_parts[:-1]) if len(p_parts) >= 2 else pm_desc
    
    if m_base == p_base or m_base.startswith(p_base) or p_base.startswith(m_base):
        return True
        
    m_w = clean_words(m_base)
    p_w = clean_words(p_base)
    if m_w.issubset(p_w) or p_w.issubset(m_w):
        return True
        
    # Flat string comparison (ignoring spaces and punctuation entirely)
    import re
    m_flat = re.sub(r'[\W_]+', '', m_base)
    p_flat = re.sub(r'[\W_]+', '', p_base)
    # Remove noise words from flat string as well
    for noise in ["pscm", "part", "center", "dlg"]:
        m_flat = m_flat.replace(noise, "")
        p_flat = p_flat.replace(noise, "")
    
    if m_flat == p_flat or (m_flat and p_flat and (m_flat in p_flat or p_flat in m_flat)):
        return True
        
    return False


def clean_asset(s: str) -> str:
    import re
    s = str(s).upper()
    return re.sub(r'^(PTF-FM-PEG-|EG-|PTF-)', '', s)

def resolve_inspform(asset: str, macro_name: str, inspform_lookup: dict[tuple, str]) -> tuple[str, str, str]:
    """Resolves inspformnum using exact match first, then fuzzy match. Returns (inspformnum, matched_pm_name, matched_asset)."""
    norm_m = normalize_name(macro_name)
    if (asset, norm_m) in inspform_lookup:
        return inspform_lookup[(asset, norm_m)], norm_m, asset
    
    # Fuzzy match Asset AND Name
    asset_c = clean_asset(asset)
    for (a, pm_desc), jp in inspform_lookup.items():
        if clean_asset(a) == asset_c:
            if norm_m == pm_desc or _fuzzy_match(norm_m, pm_desc):
                return jp, pm_desc, a
                
    return "", "", ""


def _build_inspform_lookup(wb: openpyxl.Workbook) -> dict[tuple, str]:
    """
    Returns: (assetnum, norm_name) -> inspformnum (JPNUM that exists in Condition sheet).
    When multiple PM rows match same (asset, name), picks the one whose JPNUM is in Condition.
    """
    pm_ws = wb["Import PM"]
    pm_headers = _get_headers(pm_ws, 1)
    pm_col = {h: i for i, h in enumerate(pm_headers)}

    # Collect all inspformnums in Condition sheet
    cond_ws = wb["Condition"]
    cond_headers = _get_headers(cond_ws, 2)
    inspf_col_cond = cond_headers.index("INSPFORMNUM") if "INSPFORMNUM" in cond_headers else 0
    valid_inspformnums: set[str] = set()
    for r in cond_ws.iter_rows(min_row=3, values_only=True):
        if not any(r):
            continue
        v = str(r[inspf_col_cond]).strip() if r[inspf_col_cond] else ""
        if v:
            valid_inspformnums.add(v)

    # Build (asset, norm_name) -> inspformnum
    lookup: dict[tuple, str] = {}
    pm_info_lookup: dict[tuple, dict] = {}
    for r in pm_ws.iter_rows(min_row=2, values_only=True):
        if not any(r):
            continue

        def get(col: str) -> str:
            i = pm_col.get(col, -1)
            return str(r[i]).strip() if i >= 0 and r[i] is not None else ""

        asset = get("ASSETNUM")
        desc = get("DESCRIPTION")
        jp = get("JPNUM")
        if not asset or not jp:
            continue

        norm_name = normalize_name(desc)
        key = (asset, norm_name)

        # Prefer JPNUM that exists in Condition
        if key not in lookup:
            lookup[key] = jp
            pm_info_lookup[key] = {
                "inspformnum": jp,
                "pmnum": get("PMNUM"),
                "freq": get("ZATT_CHUKI"),
                "pmtype": get("ZATT_PMTYPE"),
                "description": desc,
            }
        elif jp in valid_inspformnums and lookup[key] not in valid_inspformnums:
            lookup[key] = jp
            pm_info_lookup[key] = {
                "inspformnum": jp,
                "pmnum": get("PMNUM"),
                "freq": get("ZATT_CHUKI"),
                "pmtype": get("ZATT_PMTYPE"),
                "description": desc,
            }

    return lookup, pm_info_lookup


def _build_macro_nhap(wb_in: openpyxl.Workbook, wb_out: openpyxl.Workbook) -> None:
    """Tự động tạo sheet Macro_nháp trong wb_out từ sheet Macro gốc trong wb_in.
    
    Theo checklist bước 1 của 'Import WO ghi nhận KQBD':
      - Lọc tất cả dòng có FIELDTYPE = 'SE' từ sheet Macro
      - Copy sang Macro_nháp: Mã tài sản, NAME, KQ lần 1..12, Ngày lần 1..12, Ghi chú
    Mỗi dòng SE trong Macro → 1 dòng riêng trong Macro_nháp (giữ nguyên, không gộp)
    vì mỗi dòng là 1 hạng mục đo lường khác nhau.
    """
    macro_sheet_name = None
    for name in ["Macro", "Tổng hợp Macro", "Tổng hợp Macro máy"]:
        if name in wb_in.sheetnames:
            macro_sheet_name = name
            break
        # Tìm sheet bị thừa khoảng trắng ở đầu/cuối
        for actual in wb_in.sheetnames:
            if actual.strip() == name:
                macro_sheet_name = actual
                break
        if macro_sheet_name:
            break
            
    if not macro_sheet_name:
        print("  ⚠ Không tìm thấy sheet 'Macro' hay 'Tổng hợp Macro' trong file. Bỏ qua bước tạo Macro_nháp.")
        return

    macro_ws = wb_in[macro_sheet_name]
    macro_headers = [str(c) if c else "" for c in next(macro_ws.iter_rows(min_row=1, max_row=1, values_only=True))]

    # Tìm cột FIELDTYPE (thường col 5)
    fieldtype_col = next(
        (i for i, h in enumerate(macro_headers) if "FIELDTYPE" in h.upper()),
        5
    )
    # Tìm cột bắt đầu của 'Kết quả bảo dưỡng lần 1'
    kq_start_col = next(
        (i for i, h in enumerate(macro_headers) if "KẾT QUẢ" in h.upper() and "1" in h),
        14
    )

    # Tạo/xóa sheet Macro_nháp trong wb_out
    nhap_name = "Macro_nháp"
    if nhap_name in wb_out.sheetnames:
        del wb_out[nhap_name]
    nhap_ws = wb_out.create_sheet(nhap_name)

    # Ghi header
    nhap_headers = ["Mã tài sản", "NAME"]
    for i in range(1, 13):
        nhap_headers += [f"Kết quả bảo dưỡng lần {i}", f"Ngày bảo dưỡng lần {i}", "Ghi chú"]
    for col_idx, h in enumerate(nhap_headers, 1):
        nhap_ws.cell(row=1, column=col_idx, value=h)

    # Lọc dòng SE và ghi vào Macro_nháp
    current_row = 2
    for r in macro_ws.iter_rows(min_row=2, values_only=True):
        ft = str(r[fieldtype_col]).strip().upper() if r[fieldtype_col] else ""
        if ft != "SE":
            continue

        nhap_ws.cell(row=current_row, column=1, value=r[0])  # Mã tài sản
        nhap_ws.cell(row=current_row, column=2, value=r[1])  # NAME

        for i in range(12):
            src_kq   = kq_start_col + i * 3
            src_ngay = kq_start_col + i * 3 + 1
            src_ghi  = kq_start_col + i * 3 + 2
            dest_col = 3 + i * 3
            nhap_ws.cell(row=current_row, column=dest_col,     value=r[src_kq]   if src_kq   < len(r) else None)
            nhap_ws.cell(row=current_row, column=dest_col + 1, value=r[src_ngay] if src_ngay < len(r) else None)
            nhap_ws.cell(row=current_row, column=dest_col + 2, value=r[src_ghi]  if src_ghi  < len(r) else None)

        current_row += 1

    print(f"  → Đã tạo Macro_nháp với {current_row - 2} dòng (từ sheet Macro, lọc FIELDTYPE=SE).")


def _read_macro_rows(wb: openpyxl.Workbook, inspform_lookup: dict[tuple, str], macro_wb: openpyxl.Workbook | None = None) -> list[dict]:
    """Read Macro_nháp rows in order.
    
    Each row: {assetnum, inspformnum, date_kq list}
    date_kq = list of (col_idx, datetime, kq_value) where col_idx is the ABSOLUTE
    column position (0-11) matching the round_idx keys used in wo_mapping.
    """
    src = macro_wb if macro_wb is not None else wb
    macro_ws = src["Macro_nháp"] if "Macro_nháp" in src.sheetnames else src["Macro_nhap"]
    
    headers = [str(c).upper() for c in next(macro_ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    offset = 3 if len(headers) > 2 and "FREQUENCY" in headers[2] else 0

    rows = []
    for r in macro_ws.iter_rows(min_row=2, values_only=True):
        if not any(r):
            continue
        assetnum = str(r[0]).strip() if r[0] else ""
        name = str(r[1]).strip() if r[1] else ""
        if not assetnum:
            continue
        inspformnum, matched_pm, matched_asset = resolve_inspform(assetnum, name, inspform_lookup)

        date_kq: list[tuple] = []   # [(col_idx, datetime, kq_value), ...]
        for i in range(1, 13):
            kq_idx = 2 + offset + (i - 1) * 3
            date_idx = 3 + offset + (i - 1) * 3
            if date_idx >= len(r):
                break
            dt = parse_date(r[date_idx])
            if dt:
                kq = r[kq_idx]
                col_idx = i - 1  # vị trí cột tuyệt đối (0-11)
                date_kq.append((col_idx, dt, kq))

        rows.append({
            "assetnum": assetnum,
            "name": name,
            "inspformnum": inspformnum,
            "date_kq": date_kq,
        })
    return rows


def _read_existing_wo_dates(wb: openpyxl.Workbook) -> tuple[dict[tuple, set[datetime]], dict[str, datetime]]:
    """
    Read existing Import WO entries from the input file.
    Returns:
      - dict: (assetnum, inspformnum) -> set of ACTSTART dates already processed.
      - dict: assetnum -> minimum ACTSTART date found for that asset.
    """
    existing_dates: dict[tuple, set[datetime]] = defaultdict(set)
    min_dates: dict[str, datetime] = {}

    if "Import WO" not in wb.sheetnames:
        return dict(existing_dates), min_dates

    wo_ws = wb["Import WO"]
    headers = _get_headers(wo_ws, 1)
    col = {h: i for i, h in enumerate(headers)}
    ac = col.get("ASSETNUM", -1)
    ic = col.get("INSPFORMNUM", -1)
    dc = col.get("ACTSTART", -1)
    
    for r in wo_ws.iter_rows(min_row=3, values_only=True):
        if not any(r):
            continue
        asset = str(r[ac]).strip() if ac >= 0 and r[ac] else ""
        inspf = str(r[ic]).strip() if ic >= 0 and r[ic] else ""
        dt = parse_date(r[dc]) if dc >= 0 and r[dc] else None
        if asset and dt:
            if inspf:
                existing_dates[(asset, inspf)].add(dt)
            if asset not in min_dates or dt < min_dates[asset]:
                min_dates[asset] = dt

    return dict(existing_dates), min_dates


def build_import_wo(
    wb: openpyxl.Workbook,
    start_wonum: int,
    site_id: str,
    wo_ws: Worksheet,
    inspform_lookup: dict[tuple, str],
    pm_info_lookup: dict[tuple, dict],
    macro_wb: openpyxl.Workbook | None = None,
) -> dict[tuple, dict]:
    """
    Returns wo_mapping: (assetnum, inspformnum, round_idx) -> {wonum, max_date}

    Logic (checklist bước 45):
      - Đọc Macro_nháp, dùng NAME làm key để xoá duplicate.
      - Mỗi unique (assetnum, NAME) → đếm số cột ngày có dữ liệu → tạo số WO tương ứng.
      - WO ACTSTART = ngày của cột ngày tương ứng (lấy MAX trong nhóm các row cùng NAME).
      - Không skip gì cả: 3 sheet đã được xóa trắng trước khi gọi hàm này.
    """
    src = macro_wb if macro_wb is not None else wb
    macro_name = "Macro_nháp" if "Macro_nháp" in src.sheetnames else "Macro_nhap"
    macro_ws = src[macro_name]

    # Bước 1: Đọc Macro_nháp, deduplicate theo (assetnum, NAME)
    # Mỗi unique (assetnum, NAME) → danh sách các ngày theo từng lượt bảo dưỡng
    # Nếu nhiều row cùng NAME → lấy MAX date tại mỗi vị trí
    name_date_groups: dict[tuple, list[list]] = defaultdict(list)

    headers = [str(c).upper() for c in next(macro_ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    offset = 3 if len(headers) > 2 and "FREQUENCY" in headers[2] else 0

    for r in macro_ws.iter_rows(min_row=2, values_only=True):
        if not any(r):
            continue
        assetnum = str(r[0]).strip() if r[0] else ""
        name = str(r[1]).strip() if r[1] else ""
        if not assetnum or not name:
            continue

        # Lấy danh sách ngày (giữ None cho cột trống để giữ đúng vị trí round)
        dates_for_row: list = []
        for i in range(1, 13):
            date_idx = 3 + offset + (i - 1) * 3
            if date_idx >= len(r):
                break
            dt = parse_date(r[date_idx])
            dates_for_row.append(dt)  # dt hoặc None

        key = (assetnum, name)
        name_date_groups[key].append(dates_for_row)

    # Bước 2: Xây dựng danh sách WO cần tạo
    # Thứ tự: theo thứ tự xuất hiện của unique (assetnum, NAME) trong Macro_nháp
    seen_keys: list[tuple] = []
    seen_set: set[tuple] = set()
    for r in macro_ws.iter_rows(min_row=2, values_only=True):
        if not any(r): continue
        a = str(r[0]).strip() if r[0] else ""
        n = str(r[1]).strip() if r[1] else ""
        if a and n and (a, n) not in seen_set:
            seen_set.add((a, n))
            seen_keys.append((a, n))

    wo_keys: list[tuple] = []
    wo_key_date: dict[tuple, datetime] = {}
    wo_key_pm: dict[tuple, str] = {}  # (assetnum, inspformnum, round_idx) -> matched_pm
    wo_key_asset: dict[tuple, str] = {}  # (assetnum, inspformnum, round_idx) -> matched_asset
    unmatched_names: list[tuple[str, str]] = []  # (assetnum, name) không tìm được PM

    for (assetnum, name) in seen_keys:
        inspformnum, matched_pm, matched_asset = resolve_inspform(assetnum, name, inspform_lookup)

        date_lists = name_date_groups[(assetnum, name)]
        max_cols = max(len(dl) for dl in date_lists) if date_lists else 0

        for round_idx in range(max_cols):
            # Lấy TẤT CẢ ngày (kể cả None) tại vị trí round_idx từ các row cùng NAME
            dates_for_round = [
                dl[round_idx] for dl in date_lists
                if round_idx < len(dl)
            ]
            if not dates_for_round:
                continue

            # Smart Filter: lọc None → lọc tương lai → MODE → MAX
            # Chỉ cần ít nhất 1 dòng có ngày là tạo WO
            mode_date = smart_filter_date(dates_for_round)
            if mode_date is None:
                # Không có dòng nào có ngày → không tạo WO cho lần này
                continue

            wo_key = (assetnum, inspformnum, round_idx)
            wo_keys.append(wo_key)
            wo_key_date[wo_key] = mode_date
            wo_key_pm[wo_key] = matched_pm  # Lưu matched_pm để tra cứu pm_info sau
            wo_key_asset[wo_key] = matched_asset
            
            # Cảnh báo nếu không tìm được PM match nhưng lại CÓ tạo WO (do có ngày)
            if not inspformnum and (assetnum, name) not in unmatched_names:
                unmatched_names.append((assetnum, name))

    # In cảnh báo sau khi xử lý xong tất cả
    if unmatched_names:
        print(f"\n  ⚠️  CảNH BÁO: {len(unmatched_names)} NAME trong Macro_nháp không tìm được PM tương ứng.")
        print("  Các cột DESCRIPTION, INSPFORMNUM, JPNUM, PMNUM, ZATT_FREQUENCY, ZATT_WOTYPE sẽ bị TRỐNG cho các dòng sau:")
        for asset, nm in unmatched_names:
            print(f"    - Asset [{asset}] | NAME: \"{nm}\"")
        print("  → Kiểm tra lại DESCRIPTION trong sheet 'Import PM' có khớp với NAME trên không.\n")

    # Bước 3: Ghi WO vào sheet
    wo_headers = _get_headers(wo_ws, 1)
    col_map = {}
    for idx, h in enumerate(wo_headers):
        if h and h not in col_map:
            col_map[h] = idx + 1

    wo_mapping: dict[tuple, dict] = {}
    current_wonum = start_wonum
    current_row = 2  # rows 1 là headers, ghi bắt đầu từ row 2

    for wo_key in wo_keys:
        assetnum, inspformnum, round_idx = wo_key
        max_date = wo_key_date[wo_key]
        iso = format_iso(max_date)

        # Dùng matched_pm đã lưu sẵn khi build wo_keys (tránh reverse-lookup fragile)
        matched_pm = wo_key_pm.get(wo_key, "")
        matched_asset = wo_key_asset.get(wo_key, assetnum)
        pm_info = pm_info_lookup.get((matched_asset, matched_pm), {})

        row_dict = {
            "ASSETNUM": assetnum,
            "DESCRIPTION": pm_info.get("description", "").replace("Kế hoạch", "Kết quả"),
            "INSPFORMNUM": inspformnum,
            "JPNUM": inspformnum,
            "ORGID": "HVN",
            "PMNUM": inspformnum,
            "SITEID": site_id,
            "STATUS": "WSCH",
            "WONUM": str(current_wonum),
            "ZATT_FREQUENCY": pm_info.get("freq", ""),
            "ZATT_WOTYPE": pm_info.get("pmtype", ""),
            "ACTSTART": iso,
            "ACTFINISH": iso,
            "REPORTDATE": iso,
        }

        for col_name, val in row_dict.items():
            if col_name in col_map:
                wo_ws.cell(row=current_row, column=col_map[col_name], value=val)

        wo_mapping[wo_key] = {
            "wonum": str(current_wonum),
            "inspformnum": inspformnum,
            "max_date": max_date,
        }
        current_wonum += 1
        current_row += 1  # Mỗi WO 1 dòng, không có dòng trống

    print(f"  → Đã tạo {len(wo_mapping)} WO entries.")
    return wo_mapping


def build_kqbd_thong_so(
    wb: openpyxl.Workbook,
    wo_mapping: dict[tuple, dict],
    site_id: str,
    kqbd_ws: Worksheet,
    inspform_lookup: dict[tuple, str],
    macro_wb: openpyxl.Workbook | None = None,
) -> None:
    """
    Macro_nháp row i <-> Condition row i (1-1 positional alignment).
    For each aligned pair (macro_row_i, cond_row_i), for each round j:
      - WONUM = wo_mapping[(assetnum, inspformnum, round_j)]["wonum"]
      - ENTEREDDATE = macro_row_i's date at position j (may differ from WO date)
    """
    macro_rows = _read_macro_rows(wb, inspform_lookup, macro_wb=macro_wb)

    cond_ws = wb["Condition"]
    cond_headers = _get_headers(cond_ws, 2)
    cond_col = {h: i for i, h in enumerate(cond_headers)}
    inspf_col = cond_col.get("INSPFORMNUM", 0)
    srcq_col = cond_col.get("INSPCASCADEOPTION.SRCQUESTION", -1)
    srcf_col = cond_col.get("INSPCASCADEOPTION.SRCFIELD", -1)

    cond_rows: list[dict] = []
    for r in cond_ws.iter_rows(min_row=3, values_only=True):
        if not any(r):
            continue
        inspf = str(r[inspf_col]).strip() if r[inspf_col] else ""
        srcq = str(r[srcq_col]).strip() if srcq_col >= 0 and r[srcq_col] else ""
        srcf = str(r[srcf_col]).strip() if srcf_col >= 0 and r[srcf_col] else ""
        cond_rows.append({
            "inspformnum": inspf,
            "question_num": srcq,
            "field_num": srcf,
        })



    kq_headers = _get_headers(kqbd_ws, 2)
    col_map = {h: idx + 1 for idx, h in enumerate(kq_headers)}
    current_row = 3

    for macro, cond in zip(macro_rows, cond_rows):
        assetnum = macro["assetnum"]
        inspformnum = macro["inspformnum"]
        question_num = cond["question_num"]
        field_num = cond["field_num"]
        cond_inspformnum = cond["inspformnum"]

        if not question_num:
            continue

        for (col_idx, dt, kq) in macro["date_kq"]:
            # Lookup WO bằng vị trí cột tuyệt đối (col_idx) → khớp với key trong wo_mapping
            mapping_info = wo_mapping.get((assetnum, inspformnum, col_idx))
            if not mapping_info:
                continue
            wonum = mapping_info["wonum"]

            num_response = str(kq) if kq is not None else ""

            row_dict = {
                "ASSET": assetnum,
                "INSPFORMNUM": cond_inspformnum or inspformnum,
                "REFERENCEOBJECT": "WORKORDER",
                "REFERENCEOBJECTID": wonum,
                "ORGID": "HVN",
                "SITEID": site_id,
                "RESULTNUM": "",
                "INSPFIELDRESULT.TXTRESPONSE": "",
                "INSPFIELDRESULT.INSPFIELDNUM": field_num,
                "INSPFIELDRESULT.INSPQUESTIONNUM": question_num,
                "INSPFIELDRESULT.INSPFORMNUM": cond_inspformnum or inspformnum,
                "INSPFIELDRESULT.NUMRESPONSE": num_response,
                "INSPFIELDRESULT.ENTEREDBY": "MAXADMIN",
                "INSPFIELDRESULT.ENTEREDDATE": format_ddmmyyyy(dt),
            }

            for col_name, val in row_dict.items():
                if col_name in col_map:
                    kqbd_ws.cell(row=current_row, column=col_map[col_name], value=val)
            current_row += 1


def build_kqbd_ng_ok(
    wb: openpyxl.Workbook,
    wo_mapping: dict[tuple, dict],
    site_id: str,
    kqbd_ws: Worksheet,
) -> None:
    """For each WO (round), find all OK options from ND and write KQBD NG OK rows."""
    nd_ws = wb["ND"]
    nd_headers = _get_headers(nd_ws, 2)
    nd_col = {h: i for i, h in enumerate(nd_headers)}

    inspf_col = nd_col.get("INSPFORMNUM", 0)
    q_num_col = nd_col.get("INSPQUESTION.INSPQUESTIONNUM", -1)

    # Auto-detect the column containing "OK"/"NG" (ND data is offset from headers)
    ok_col = -1
    for r in nd_ws.iter_rows(min_row=3, max_row=100, values_only=True):
        if not any(r):
            continue
        for i, c in enumerate(r):
            if str(c).strip().upper() in ("OK", "NG"):
                ok_col = i
                break
        if ok_col >= 0:
            break

    # Auto-detect INSPFIELDNUM column
    q_field_col_hdr = nd_col.get("INSPQUESTION.INSPFIELD.INSPFIELDNUM", -1)
    q_field_col = -1
    if q_field_col_hdr >= 0:
        for r in nd_ws.iter_rows(min_row=3, max_row=5, values_only=True):
            if not any(r):
                continue
            val0 = str(r[q_field_col_hdr]).strip() if r[q_field_col_hdr] else ""
            val1 = str(r[q_field_col_hdr + 1]).strip() if q_field_col_hdr + 1 < len(r) and r[q_field_col_hdr + 1] else ""
            if val0.isdigit():
                q_field_col = q_field_col_hdr
            elif val1.isdigit():
                q_field_col = q_field_col_hdr + 1
            break

    print(f"  ND: ok_col={ok_col}, q_field_col={q_field_col}")

    # inspformnum -> list of unique OK rows
    ok_by_inspform: dict[str, list[dict]] = defaultdict(list)
    seen_ok: set[tuple] = set()

    for r in nd_ws.iter_rows(min_row=3, values_only=True):
        if not any(r):
            continue
        inspf = str(r[inspf_col]).strip() if r[inspf_col] else ""
        q_num = str(r[q_num_col]).strip() if q_num_col >= 0 and r[q_num_col] else ""
        q_field = str(r[q_field_col]).strip() if q_field_col >= 0 and r[q_field_col] else ""
        q_opt = str(r[ok_col]).strip() if ok_col >= 0 and r[ok_col] else ""

        if inspf and q_num and q_opt.upper() == "OK":
            key = (inspf, q_num, q_field)
            if key not in seen_ok:
                seen_ok.add(key)
                ok_by_inspform[inspf].append({
                    "question_num": q_num,
                    "field_num": q_field,
                    "inspformnum": inspf,
                })

    kq_headers = _get_headers(kqbd_ws, 2)
    col_map = {h: idx + 1 for idx, h in enumerate(kq_headers)}
    current_row = 3

    # For each (assetnum, inspformnum, round_idx) in wo_mapping, write OK rows
    for (assetnum, inspformnum, round_idx), mapping_info in wo_mapping.items():
        ok_rows = ok_by_inspform.get(inspformnum, [])
        wonum = mapping_info["wonum"]
        max_date = mapping_info["max_date"]

        for ok in ok_rows:
            row_dict = {
                "ASSET": assetnum,
                "INSPFORMNUM": inspformnum,
                "REFERENCEOBJECT": "WORKORDER",
                "REFERENCEOBJECTID": wonum,
                "ORGID": "HVN",
                "SITEID": site_id,
                "RESULTNUM": "",
                "INSPFIELDRESULT.TXTRESPONSE": "OK",
                "INSPFIELDRESULT.INSPFIELDNUM": ok["field_num"],
                "INSPFIELDRESULT.INSPQUESTIONNUM": ok["question_num"],
                "INSPFIELDRESULT.INSPFORMNUM": inspformnum,
                "INSPFIELDRESULT.NUMRESPONSE": "",
                "INSPFIELDRESULT.ENTEREDBY": "MAXADMIN",
                "INSPFIELDRESULT.ENTEREDDATE": format_ddmmyyyy(max_date),
            }
            for col_name, val in row_dict.items():
                if col_name in col_map:
                    kqbd_ws.cell(row=current_row, column=col_map[col_name], value=val)
            current_row += 1


def _clear_sheet_data(ws: Worksheet, keep_rows: int = 2) -> None:
    """Xóa tất cả dữ liệu từ row (keep_rows+1) trở đi, giữ lại phần header."""
    rows_to_delete = []
    for row in ws.iter_rows(min_row=keep_rows + 1):
        for cell in row:
            cell.value = None


def _resolve_sheet_name(wb: openpyxl.Workbook, canonical: str) -> str:
    """Tìm tên sheet thực tế dựa theo prefix. VD: 'Import WO (Chưa)' → 'Import WO'."""
    if canonical in wb.sheetnames:
        return canonical
    prefix = canonical.lower()
    for name in wb.sheetnames:
        if name.lower().startswith(prefix):
            return name
    return canonical  # Không tìm thấy → sẽ tạo mới


def process_wo_sheets(
    input_path: Path,
    output_path: Path,
    start_wonum: int,
    site_id: str,
    progress_callback = None,
    cancel_check = None,
) -> None:
    import shutil

    def status(msg: str):
        print(msg)
        if progress_callback:
            progress_callback(msg)
        if cancel_check and cancel_check():
            raise InterruptedError("Người dùng đã hủy tiến trình.")

    status("Đang copy file...")
    shutil.copy2(str(input_path), str(output_path))

    status("Đang mở file output...")
    wb_out = openpyxl.load_workbook(str(output_path))

    # Đổi tên các sheet về chuẩn (VD: 'Import WO (Chưa)' → 'Import WO')
    CANONICAL_SHEETS = ["Import WO", "KQBD thông số", "KQBD NG OK"]
    for canonical in CANONICAL_SHEETS:
        actual = _resolve_sheet_name(wb_out, canonical)
        if actual != canonical and actual in wb_out.sheetnames:
            wb_out[actual].title = canonical
            print(f"  Đổi tên sheet '{actual}' → '{canonical}'")

    status("Xóa dữ liệu cũ trong 3 sheet...")
    for sheet_name in CANONICAL_SHEETS:
        if sheet_name in wb_out.sheetnames:
            ws = wb_out[sheet_name]
            start_row = 2 if sheet_name == "Import WO" else 3
            for row in ws.iter_rows(min_row=start_row):
                for cell in row:
                    cell.value = None
        else:
            ws = wb_out.create_sheet(sheet_name)
            if sheet_name == "Import WO":
                ws.append(["ASSETNUM", "DESCRIPTION", "INSPFORMNUM", "JPNUM", "ORGID", "PMNUM", "SITEID", "STATUS", "STATUSDATE", "WONUM", "ZATT_FREQUENCY", "ZATT_WOTYPE", "ACTSTART", "ACTFINISH", "REPORTDATE", "RESULTNUM"])
            elif sheet_name in ["KQBD thông số", "KQBD NG OK"]:
                ws.append(["MXAPIINSPRESULT", "INSPECTIONRESULT", "Query", 'ASSET IN ["PTF-FM-PEG-DC-68"]'] + [None]*14 + ["INSPFORMNUM", "ASSETNUM", "WONUM"])
                ws.append(["ASSET", "INSPFORMNUM", "REFERENCEOBJECT", "REFERENCEOBJECTID", "ORGID", "SITEID", "RESULTNUM", "INSPFIELDRESULT.TXTRESPONSE", "INSPFIELDRESULT.INSPFIELDNUM", "INSPFIELDRESULT.INSPQUESTIONNUM", "INSPFIELDRESULT.INSPFORMNUM", "INSPFIELDRESULT.NUMRESPONSE", "INSPFIELDRESULT.ENTEREDBY", "INSPFIELDRESULT.ENTEREDDATE"])

    status("Đang đọc dữ liệu từ file...")
    wb_in = openpyxl.load_workbook(str(input_path), read_only=True, data_only=True)
    if cancel_check and cancel_check():
        wb_in.close()
        wb_out.close()
        raise InterruptedError("Người dùng đã hủy tiến trình.")

    status("Đang tạo Macro_nháp từ sheet Macro...")
    _build_macro_nhap(wb_in, wb_out)

    inspform_lookup, pm_info_lookup = _build_inspform_lookup(wb_in)

    ws_wo = wb_out["Import WO"]
    ws_thong_so = wb_out["KQBD thông số"]
    ws_ng_ok = wb_out["KQBD NG OK"]

    status("Đang xây dựng Import WO...")
    wo_mapping = build_import_wo(wb_in, start_wonum, site_id, ws_wo, inspform_lookup, pm_info_lookup, macro_wb=wb_out)

    status("Đang xây dựng KQBD thông số...")
    build_kqbd_thong_so(wb_in, wo_mapping, site_id, ws_thong_so, inspform_lookup, macro_wb=wb_out)

    status("Đang xây dựng KQBD NG OK...")
    build_kqbd_ng_ok(wb_in, wo_mapping, site_id, ws_ng_ok)

    wb_in.close()

    status("Xóa các sheet không cần thiết...")
    keep_sheets = {"Import WO", "KQBD thông số", "KQBD NG OK"}
    to_delete = [s for s in wb_out.sheetnames if s not in keep_sheets]
    for sheet_name in to_delete:
        del wb_out[sheet_name]

    status("Đang lưu file...")
    wb_out.save(str(output_path))
    wb_out.close()
    status("✅ Hoàn tất!")
    
    return len(wo_mapping)

