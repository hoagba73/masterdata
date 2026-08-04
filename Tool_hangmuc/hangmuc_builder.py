"""
hangmuc_builder.py  (v2 – fixed)
Tool Hạng Mục: Đọc raw checklist Excel → xuất 8-sheet MxLoader file (steps 1-44)

Fix v2:
- SE items now generate 4 rows: SE + SO/OK + SO/NG + TR
- q_num / f_num reset per form (not global)
- HM q_num remains global (5000+)
- Macro sorted by form_name then asset_code
- q_num included in NHAP rows
"""
from __future__ import annotations
from pathlib import Path
from collections import defaultdict
from datetime import datetime
import openpyxl

# ─── Frequency mapping ────────────────────────────────────────────────────────
FREQ_MAP: dict[int, dict] = {
    9:  {'label': 'Hàng ngày', 'freq': 1, 'unit': 'DAYS',   'chuki': 'HÀNG NGÀY'},
    10: {'label': 'Hàng tuần', 'freq': 1, 'unit': 'WEEKS',  'chuki': 'HÀNG TUẦN'},
    11: {'label': '1 tháng',   'freq': 1, 'unit': 'MONTHS', 'chuki': '1 THÁNG'},
    12: {'label': '2 tháng',   'freq': 2, 'unit': 'MONTHS', 'chuki': '2 THÁNG'},
    13: {'label': '3 tháng',   'freq': 3, 'unit': 'MONTHS', 'chuki': '3 THÁNG'},
    14: {'label': '4 tháng',   'freq': 4, 'unit': 'MONTHS', 'chuki': '4 THÁNG'},
    15: {'label': '6 tháng',   'freq': 6, 'unit': 'MONTHS', 'chuki': '6 THÁNG'},
    16: {'label': '1 năm',     'freq': 1, 'unit': 'YEARS',  'chuki': '1 NĂM'},
    17: {'label': '2 năm',     'freq': 2, 'unit': 'YEARS',  'chuki': '2 NĂM'},
    18: {'label': '3 năm',     'freq': 3, 'unit': 'YEARS',  'chuki': '3 NĂM'},
}
FREQ_COL_ORDER = [9, 10, 11, 12, 13, 14, 15, 16, 17, 18]
# Result cols: (value, date, note) for 12 rounds
RESULT_COLS = [(19 + 3 * i, 20 + 3 * i, 21 + 3 * i) for i in range(12)]


# ─── Helpers ──────────────────────────────────────────────────────────────────
def _s(v) -> str:
    return str(v).strip() if v is not None else ''

def _is_check(v) -> bool:
    return _s(v).lower() in ('v', 'x', '✓', '✗', '1', 'true') if v is not None else False

def _num(v):
    if v is None:
        return None
    try:
        return float(str(v).strip().replace(',', '.'))
    except Exception:
        return None

def _fmt_date(v) -> str:
    if v is None:
        return ''
    if isinstance(v, datetime):
        return v.strftime('%Y-%m-%dT%H:%M:%S+00:00')
    s = str(v).strip()
    for fmt in ('%Y-%m-%d %H:%M:%S', '%d/%m/%Y', '%Y-%m-%d', '%m/%d/%Y'):
        try:
            dt = datetime.strptime(s[:19] if len(s) > 19 else s, fmt)
            return dt.strftime('%Y-%m-%dT%H:%M:%S+00:00')
        except Exception:
            continue
    return s

def _fmt_thresh(v) -> str:
    """Format threshold number: 0 → '0', 0.06 → '0.06', 4.0 → '4'"""
    if v is None or _s(v) == '':
        return ''
    try:
        f = float(v)
        # If it's a whole number, show without decimal; otherwise show as-is
        return str(int(f)) if f == int(f) else str(f)
    except ValueError:
        return _s(v)


def _is_date_val(x) -> bool:
    if x is None or _s(x) == '': return False
    if isinstance(x, datetime): return True
    s = str(x).strip().lower()
    for m in ('jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'):
        if m in s: return True
    import re
    if re.search(r'\d{1,4}[-/]\d{1,2}[-/]\d{1,4}', s): return True
    return False


# ─── Data classes ─────────────────────────────────────────────────────────────
class ItemData:
    __slots__ = ['no', 'section', 'content', 'method', 'standard',
                 'lower', 'upper', 'unit', 'freq_cols', 'results']
    def __init__(self):
        self.no: int = 0
        self.section: str = ''
        self.content: str = ''
        self.method: str = ''
        self.standard: str = ''
        self.lower = None
        self.upper = None
        self.unit: str = ''
        self.freq_cols: list[int] = []
        self.results: list[tuple] = []   # 12 tuples (value, date, note)

    @property
    def fieldtype(self) -> str:
        return 'SE' if (self.lower is not None or self.upper is not None) else 'SO'

    def std_text(self) -> str:
        """Tiêu chuẩn text for SO rows inside SE item."""
        lo = _fmt_thresh(self.lower)
        hi = _fmt_thresh(self.upper)
        u = self.unit or ''
        if lo and hi:
            return f'{lo} {u} ~ {hi} {u}'.strip()
        return (lo or hi).strip()

    def se_desc(self) -> str:
        """Row 1 SE description: 'Thông số đo (mm)'"""
        u = self.unit or ''
        return f'Thông số đo ({u})' if u else 'Thông số đo'

    def so_desc_in_se(self) -> str:
        """DESCRIPTION for SO rows inside SE item."""
        std = self.std_text()
        base = f'Phương pháp kiểm tra: {self.method}' if self.method else 'Phương pháp kiểm tra'
        return f'{base}_Tiêu chuẩn: {std}' if std else base

    def so_desc(self) -> str:
        """DESCRIPTION for SO rows of plain SO item."""
        base = f'Phương pháp kiểm tra: {self.method}' if self.method else 'Phương pháp kiểm tra'
        std = self.standard
        return f'{base}_Tiêu chuẩn: {std}' if std else base


class MachineData:
    __slots__ = ['machine_name', 'asset_code', 'field_type', 'items']
    def __init__(self):
        self.machine_name: str = ''
        self.asset_code: str = ''
        self.field_type: str = ''
        self.items: list[ItemData] = []


class FormData:
    """1 cặp (máy × tần suất) = 1 INSPFORMNUM."""
    __slots__ = ['inspformnum', 'machine', 'freq_col', 'items']
    def __init__(self, inspformnum: int, machine: MachineData, freq_col: int):
        self.inspformnum = inspformnum
        self.machine = machine
        self.freq_col = freq_col
        self.items: list[ItemData] = [it for it in machine.items if freq_col in it.freq_cols]

    @property
    def freq_info(self) -> dict:
        return FREQ_MAP[self.freq_col]

    @property
    def form_name(self) -> str:
        ft = self.machine.field_type or 'Cơ'
        return (f"Hướng dẫn kiểm tra định kì {ft}_"
                f"{self.machine.machine_name}_{self.freq_info['label']}")

    @property
    def pm_name(self) -> str:
        ft = self.machine.field_type or 'Cơ'
        return (f"Kế hoạch kiểm tra định kì {ft}_"
                f"{self.machine.machine_name}_{self.freq_info['label']}")

    @property
    def zatt_pmtype(self) -> str:
        return _s(self.machine.field_type).upper()


# ─── Smart column detection helpers ──────────────────────────────────────────
# Tên cột chuẩn và các alias có thể gặp trong thực tế (case-insensitive, strip)
_COL_ALIASES: dict[str, list[str]] = {
    'field':   ['field', 'loại', 'fieldtype'],
    'no':      ['no', 'stt', 'số thứ tự', 'số tt', '#'],
    'section': ['section', 'hạng mục kiểm tra', 'hạng mục lớn', 'mục kiểm tra', 'items', 'nhóm', 'danh mục'],
    'content': ['content', 'nội dung kiểm tra', 'nội dung', 'mô tả', 'description'],
    'method':  ['method', 'phương pháp kiểm tra', 'phương pháp', 'pp kiểm tra'],
    'standard':['standard', 'tiêu chuẩn', 'tc', 'tiêu chuan'],
    'lower':   ['lower', 'ngưỡng dưới', 'min', 'giới hạn dưới', 'gtnn'],
    'upper':   ['upper', 'ngưỡng trên', 'max', 'giới hạn trên', 'gtln'],
    'unit':    ['unit', 'đơn vị', 'don vi', 'đvt', 'thông số đo'],
}

# Pattern nhận dạng mã tài sản (mở rộng hơn, không giới hạn prefix cứng)
import re as _re
_ASSET_PATTERN = _re.compile(
    r'^(?:PTF|NBF|HVN|AE|FM|MC|PE|GN|AO|DG)[-_].+',
    _re.IGNORECASE
)

# Độ dài tối đa của 1 ô để xem là header (tránh match vào ô mô tả dài)
_MAX_HEADER_CELL_LEN = 40


def _find_col(header_row: tuple, key: str) -> int:
    """
    Tìm index cột trong header_row khớp với key (dựa trên _COL_ALIASES).
    Chỉ xét các ô ngắn (≤ _MAX_HEADER_CELL_LEN) để tránh match nhầm
    vào ô mô tả dài chứa substring trùng.
    Với ô dài nhiều dòng, chỉ kiểm tra DÒNG ĐẦU TIÊN.
    Ưu tiên: exact match > startswith > substring > first-line match.
    Trả về -1 nếu không tìm thấy.
    """
    aliases = _COL_ALIASES.get(key, [key])

    # Pass 1: exact match (sau khi strip/lower) — chỉ ô ngắn
    for idx, cell in enumerate(header_row):
        s = str(cell).strip().lower() if cell is not None else ''
        if len(s) > _MAX_HEADER_CELL_LEN or not s:
            continue
        for alias in aliases:
            if s == alias:
                return idx

    # Pass 2: startswith match — chỉ ô ngắn
    for idx, cell in enumerate(header_row):
        s = str(cell).strip().lower() if cell is not None else ''
        if len(s) > _MAX_HEADER_CELL_LEN or not s:
            continue
        for alias in aliases:
            if s.startswith(alias):
                return idx

    # Pass 3: substring match — chỉ ô ngắn
    for idx, cell in enumerate(header_row):
        s = str(cell).strip().lower() if cell is not None else ''
        if len(s) > _MAX_HEADER_CELL_LEN or not s:
            continue
        for alias in aliases:
            if alias in s:
                return idx

    # Pass 4: ô DÀI nhiều dòng — chỉ kiểm tra dòng đầu tiên
    # (Ví dụ: "Ngưỡng dưới \n (Thông số đo mốc ở dưới)\n(Max-Min <2000)")
    for idx, cell in enumerate(header_row):
        s = str(cell).strip().lower() if cell is not None else ''
        if len(s) <= _MAX_HEADER_CELL_LEN or not s:
            continue  # ô ngắn đã xử lý ở trên
        first_line = s.split('\n')[0].strip()
        if not first_line:
            continue
        for alias in aliases:
            if first_line.startswith(alias):
                return idx

    return -1


# Các label tần suất dùng để nhận diện dòng frequency header
_FREQ_LABELS = {'hàng ngày', 'hàng tuần', '1 tháng', '2 tháng', '3 tháng',
                '4 tháng', '6 tháng', '1 năm', '2 năm', '3 năm'}


def _detect_columns_multirow(rows: list[tuple], search_up_to: int = 6):
    """
    Dò tìm vị trí cột trên NHIỀU dòng header (multi-row header).
    File thực tế thường có header phức tạp:
      Row 1: Field, No, Items, ..., Ngưỡng dưới, Ngưỡng trên, Thông số đo
      Row 2: ..., Hạng mục kiểm tra, Nội dung kiểm tra, Phương pháp kiểm tra, Tiêu chuẩn
      Row 3: ..., Hàng ngày, Hàng tuần, 1 tháng, ...

    Trả về dict {key: col_index} và data_start (dòng đầu tiên của data).
    """
    keys = ['field', 'no', 'section', 'content', 'method', 'standard', 'lower', 'upper', 'unit']
    col_map: dict[str, int] = {}
    last_header_row = -1

    for ri, r in enumerate(rows[:search_up_to]):
        if r is None:
            continue
        for key in keys:
            if key in col_map:
                continue  # Đã tìm thấy rồi, skip
            col_idx = _find_col(r, key)
            if col_idx >= 0:
                col_map[key] = col_idx
                if ri > last_header_row:
                    last_header_row = ri

    # Cũng scan dòng tần suất (Hàng ngày, 1 tháng...) để xác định data_start chính xác
    for ri, r in enumerate(rows[:search_up_to]):
        if r is None:
            continue
        for cell in r:
            s = str(cell).strip().lower() if cell is not None else ''
            if s in _FREQ_LABELS:
                if ri > last_header_row:
                    last_header_row = ri
                break  # Tìm thấy 1 label là đủ cho dòng này

    # data_start: dòng ngay sau dòng header cuối cùng
    data_start = last_header_row + 1 if last_header_row >= 0 else 4

    return col_map, data_start


def _detect_machine_info(rows: list[tuple], search_up_to: int = 5):
    """
    Dò tìm tên máy và mã tài sản trong các dòng đầu file.
    Hỗ trợ:
      - Format 'Tên máy: ...' / 'Mã máy: ...' (có thể ở bất kỳ dòng nào trong search_up_to)
      - Format tự do: ô đầu tiên = tên máy, dò cột khác cho mã tài sản
    Trả về (machine_name, asset_code) hoặc ('', '') nếu không tìm được.
    """
    machine_name = ''
    asset_code = ''


    # Pass 1: Tìm dạng "Tên máy: ..." và "Mã máy: ..."
    for r in rows[:search_up_to]:
        if r is None:
            continue
        for cell in r:
            if cell is None:
                continue
            s = str(cell).strip()
            sl = s.lower()
            if ('tên máy' in sl or 'ten may' in sl or 'tên thiết bị' in sl or 'ten thiet bi' in sl) and ':' in s and not machine_name:
                machine_name = s.split(':', 1)[-1].strip()
            if ('mã máy' in sl or 'ma may' in sl or 'mã tài sản' in sl or 'asset' in sl or 'mã số quản lý' in sl or 'ma so quan ly' in sl) and ':' in s and not asset_code:
                candidate = s.split(':', 1)[-1].strip()
                if candidate:
                    asset_code = candidate


    if machine_name and asset_code:
        return machine_name, asset_code

    # Pass 2: Dò tự do — tìm ô match asset pattern, lấy ô đầu cùng dòng làm tên
    for r in rows[:search_up_to]:
        if r is None:
            continue
        found_asset = ''
        for cell in r:
            s = _s(cell)
            if _ASSET_PATTERN.match(s):
                found_asset = s
                break
        if found_asset:
            # Lấy ô đầu tiên không rỗng và không phải mã tài sản làm tên máy
            candidate_name = ''
            for cell in r:
                s = _s(cell)
                if s and not _ASSET_PATTERN.match(s) and 'tên' not in s.lower():
                    candidate_name = s
                    break
            if not machine_name and candidate_name:
                machine_name = candidate_name
            if not asset_code:
                asset_code = found_asset
            if machine_name and asset_code:
                return machine_name, asset_code

    # Pass 3: Dò toàn bộ ô trong search_up_to dòng cho asset code nếu vẫn chưa có
    if not asset_code:
        for r in rows[:search_up_to]:
            if r is None:
                continue
            for cell in r:
                s = _s(cell)
                if _ASSET_PATTERN.match(s):
                    asset_code = s
                    break
            if asset_code:
                break

    return machine_name, asset_code


# ─── Parse raw sheet ──────────────────────────────────────────────────────────
def parse_raw_sheet(ws) -> MachineData | None:
    machine = MachineData()
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 3:
        return None

    # ── Nhận diện tên máy & mã máy (thông minh, dò nhiều dòng) ────────────────
    machine.machine_name, machine.asset_code = _detect_machine_info(rows, search_up_to=5)
    if not machine.machine_name or not machine.asset_code:
        return None

    # ── Tìm vị trí cột trên nhiều dòng header ────────────────────────────────
    col_map, data_start = _detect_columns_multirow(rows, search_up_to=6)

    col_field   = col_map.get('field', -1)
    col_no      = col_map.get('no', -1)
    col_section = col_map.get('section', -1)
    col_content = col_map.get('content', -1)
    col_method  = col_map.get('method', -1)
    col_std     = col_map.get('standard', -1)
    col_lower   = col_map.get('lower', -1)
    col_upper   = col_map.get('upper', -1)
    col_unit    = col_map.get('unit', -1)

    # Fallback: nếu hầu hết cột không tìm thấy, dùng index cứng
    found_count = sum(1 for v in col_map.values() if v >= 0)
    if found_count < 3:
        col_field, col_no, col_section = 0, 1, 2
        col_content, col_method, col_std = 3, 4, 5
        col_lower, col_upper, col_unit = 6, 7, 8
        data_start = 4


    def _get(row, col, fallback=None):
        """Lấy giá trị ô an toàn theo cột đã detect."""
        if col < 0 or len(row) <= col:
            return fallback
        return row[col]

    last_section = ""
    for row_idx in range(data_start, len(rows)):
        r = rows[row_idx]
        if not r or len(r) < 2:
            continue

        field   = _s(_get(r, col_field))
        no_val  = _get(r, col_no)
        raw_sec = _s(_get(r, col_section))

        if raw_sec:
            last_section = raw_sec
            section = raw_sec
        else:
            section = last_section

        content = _s(_get(r, col_content))
        method  = _s(_get(r, col_method))
        std     = _s(_get(r, col_std))
        lower   = _num(_get(r, col_lower))
        upper   = _num(_get(r, col_upper))
        unit    = _s(_get(r, col_unit))

        if not section and not content:
            continue
        if field in ('Field', 'field', '') and not content:
            continue
        if not machine.field_type and field and field not in ('Field', ''):
            machine.field_type = field

        freq_cols = [c for c in FREQ_COL_ORDER if len(r) > c and _is_check(r[c])]
        if not freq_cols:
            continue

        results = []
        for (vc, dc, nc) in RESULT_COLS:
            v_raw = r[vc] if len(r) > vc else None
            d_raw = r[dc] if len(r) > dc else None
            n = _s(r[nc]) if len(r) > nc else ''

            v_is_d = _is_date_val(v_raw)
            d_is_d = _is_date_val(d_raw)

            if v_is_d and not d_is_d:
                # swap: ngày lọt vào cột giá trị, giá trị lọt vào cột ngày
                v_final = _s(d_raw)
                d_final = _fmt_date(v_raw)
            else:
                v_final = _s(v_raw)
                d_final = _fmt_date(d_raw) if d_raw else ''

            results.append((v_final, d_final, n))

        item = ItemData()
        try:
            item.no = int(float(str(no_val))) if no_val is not None else 0
        except Exception:
            item.no = 0
        item.section   = section
        item.content   = content
        item.method    = method
        item.standard  = std
        item.lower     = lower
        item.upper     = upper
        item.unit      = unit
        item.freq_cols = freq_cols
        item.results   = results
        machine.items.append(item)

    # ── Deduplicate: chỉ gộp các dòng trùng nhau mà CỘT KẾT QUẢ TRỐNG ─────────
    # Phân biệt 2 trường hợp:
    #   A) Trùng key + dòng sau CÓ kết quả   → 3 hạng mục THẬT (3 máy khác nhau) → GIỮ tất cả
    #   B) Trùng key + dòng sau KHÔNG có kết quả → quên merge ô → BỎ qua dòng dư
    def _item_key(it: ItemData):
        return (
            it.section, it.content, it.method, it.standard,
            it.lower, it.upper, it.unit,
            tuple(sorted(it.freq_cols)),
        )

    def _has_any_result(results: list) -> bool:
        """Trả về True nếu bất kỳ slot nào trong results có giá trị hoặc ngày."""
        return any(v or d for (v, d, n) in results)

    deduped: list[ItemData] = []
    for item in machine.items:
        if deduped and _item_key(item) == _item_key(deduped[-1]):
            if _has_any_result(item.results):
                # Dòng dư CÓ kết quả thật → là hạng mục riêng biệt, giữ lại
                deduped.append(item)
            # else: dòng dư KHÔNG có kết quả → quên merge → bỏ qua (không append)
        else:
            deduped.append(item)
    machine.items = deduped


    return machine if machine.items else None




def _is_excluded_file(filename: str) -> bool:
    """Trả về True nếu file cần bỏ qua (file đánh dấu không thuộc dự án)."""
    name_lower = filename.lower()
    for kw in ('ko thuộc', 'không thuộc', '(ko)', '(không)'):
        if kw in name_lower:
            return True
    return False


def collect_input_files(paths: list[str]) -> list[Path]:
    result: list[Path] = []
    seen: set[Path] = set()
    for p in paths:
        path = Path(p)
        if path.is_file() and path.suffix.lower() == '.xlsx':
            if path not in seen and not path.name.startswith('~$') and not _is_excluded_file(path.name):
                result.append(path); seen.add(path)
        elif path.is_dir():
            for f in sorted(path.rglob('*.xlsx')):
                if f not in seen and not f.name.startswith('~$') and not _is_excluded_file(f.name):
                    result.append(f); seen.add(f)
    return result


def parse_all_inputs(paths: list[str],
                     progress_callback=None,
                     cancel_check=None) -> list[MachineData]:
    files = collect_input_files(paths)
    all_machines: list[MachineData] = []
    for fpath in files:
        if cancel_check and cancel_check():
            raise InterruptedError('Người dùng đã hủy.')
        if progress_callback:
            progress_callback(f'Đang đọc: {fpath.name}')
        try:
            wb = openpyxl.load_workbook(str(fpath), read_only=True, data_only=True)
            for sh in wb.sheetnames:
                m = parse_raw_sheet(wb[sh])
                if m:
                    all_machines.append(m)
            wb.close()
        except Exception as e:
            if progress_callback:
                progress_callback(f'  ⚠ Lỗi: {fpath.name}: {e}')
    return all_machines


def build_forms(machines: list[MachineData],
                start_inspformnum: int) -> list[FormData]:
    """Build forms list (chưa sắp xếp, INSPFORMNUM sẽ được gán sau khi sort)."""
    import re
    def natural_key(s):
        return [int(t) if t.isdigit() else t.lower() for t in re.split(r'(\d+)', s)]

    # Sort machines trước khi gán số: theo mã tài sản (asset_code) A-Z, rồi tên máy A-Z
    sorted_machines = sorted(machines, key=lambda m: (natural_key(m.asset_code), natural_key(m.machine_name)))

    forms: list[FormData] = []
    counter = start_inspformnum
    for machine in sorted_machines:
        used_freqs = sorted(
            {fc for it in machine.items for fc in it.freq_cols},
            key=lambda c: natural_key(FREQ_MAP.get(c, {}).get('label', ''))
        )
        for fc in used_freqs:
            form = FormData(counter, machine, fc)
            if form.items:
                forms.append(form)
                counter += 1
    return forms


# ─── Helper: base columns (cols 0-7) ─────────────────────────────────────────
def _form_base(form: FormData, site_id: str) -> list:
    return [
        form.inspformnum,
        form.form_name,
        '',                      # DESCRIPTION_LONGDESCRIPTION
        'DRAFT',
        1,                       # REVISION
        'Condition Assessment',
        site_id,
        'HVN',
    ]


# ─── Helper: per-form numbering ───────────────────────────────────────────────
def _sections_and_groupmap(form: FormData):
    sections = list(dict.fromkeys(it.section for it in form.items if it.section))
    group_map = {s: i + 1 for i, s in enumerate(sections)}
    return sections, group_map


# ─── Sheet: Macro ─────────────────────────────────────────────────────────────
_MACRO_HEADERS = [
    'Mã tài sản', 'NAME', 'Hạng mục kiểm tra',
    'INSPQUESTION.DESCRIPTION',
    'INSPQUESTION.INSPFIELD.DESCRIPTION',
    'INSPQUESTION.INSPFIELD.FIELDTYPE',
    'INSPQUESTION.INSPFIELD.INSPFIELDOPTION.DESCRIPTION',
    'Operator 1', 'NUMBER 1', 'Operator 2', 'NUMBER 2',
    'FREQUENCY', 'FREQUNIT', 'ZATT_CHUKI',
] + [col for i in range(1, 13)
     for col in [f'Kết quả bảo dưỡng lần {i}',
                 f'Ngày bảo dưỡng lần {i}',
                 'Ghi chú']]


def _build_macro(ws, forms: list[FormData]) -> None:
    ws.append(_MACRO_HEADERS)

    for form in forms:
        fi = form.freq_info
        for item in form.items:
            base = [
                form.machine.asset_code,
                form.pm_name,  # MUST match Import PM description for wo_builder matching
                f'Hạng mục kiểm tra: {item.section}',
                f'Nội dung kiểm tra: {item.content}',
            ]
            # 12 rounds: flatten (value, date, note)
            result_data: list = []
            for (v, d, n) in item.results:
                result_data.extend([v, d, n])

            tail = [fi['freq'], fi['unit'], fi['chuki']]
            empty_result = [''] * 36

            ft = item.fieldtype
            if ft == 'SE':
                op1 = '>' if item.lower is not None else ''
                num1 = _fmt_thresh(item.lower)
                op2 = '<' if item.upper is not None else ''
                num2 = _fmt_thresh(item.upper)
                # Row 1: SE với operators và kết quả thực tế
                ws.append(base + [item.se_desc(), 'SE', '',
                                   op1, num1, op2, num2] + tail + result_data)
                # Rows 2-3: SO/OK, SO/NG (không có kết quả)
                so_desc = item.so_desc_in_se()
                ws.append(base + [so_desc, 'SO', 'OK', '', '', '', ''] + tail + empty_result)
                ws.append(base + [so_desc, 'SO', 'NG', '', '', '', ''] + tail + empty_result)
                # Row 4: TR
                ws.append(base + ['Cách thức giải quyết', 'TR', '', '', '', '', ''] + tail + empty_result)
            else:  # SO
                so_desc = item.so_desc()
                ws.append(base + [so_desc, 'SO', 'OK', '', '', '', ''] + tail + result_data)
                ws.append(base + [so_desc, 'SO', 'NG', '', '', '', ''] + tail + result_data)
                ws.append(base + ['Cách thức giải quyết', 'TR', '', '', '', '', ''] + tail + result_data)


# ─── Sheet: Macro_nhap ────────────────────────────────────────────────────────
def _build_macro_nhap(ws, forms: list[FormData]) -> None:
    ws.append(['Mã tài sản', 'NAME', 'FREQUENCY', 'FREQUNIT', 'ZATT_CHUKI'])
    seen: set[str] = set()
    for form in forms:
        fi = form.freq_info
        key = f'{form.machine.asset_code}|{form.form_name}'
        if key not in seen:
            ws.append([form.machine.asset_code, form.form_name,
                       fi['freq'], fi['unit'], fi['chuki']])
            seen.add(key)


# ─── Common headers for Nháp / HM / ND / Condition ───────────────────────────
_BASE12 = [
    'INSPFORMNUM', 'NAME', 'DESCRIPTION_LONGDESCRIPTION', 'STATUS', 'REVISION',
    'TYPE', 'SITEID', 'ORGID',
    'INSPQUESTION.INSPQUESTIONNUM', 'INSPQUESTION.GROUPID',
    'INSPQUESTION.SEQUENCE', 'INSPQUESTION.GROUPSEQ',
]
_FIELD_COLS = [
    'INSPQUESTION.INSPFIELD.INSPFIELDNUM',
    'INSPQUESTION.INSPFIELD.REQUIRED',
    'INSPQUESTION.INSPFIELD.VISIBLE',
    'INSPQUESTION.INSPFIELD.SEQUENCE',
    'INSPQUESTION.INSPFIELD.FIELDTYPE',
    'INSPQUESTION.INSPFIELD.DESCRIPTION',
    'INSPQUESTION.INSPFIELD.INSPFIELDOPTION.DESCRIPTION',
    'INSPQUESTION.INSPFIELD.INSPFIELDOPTION.SEQUENCE',
    'INSPQUESTION.INSPFIELD.INSPFIELDOPTION.REQUIREACTION',
    'INSPQUESTION.INSPFIELD.INSPFIELDOPTION.ICON',
    'INSPQUESTION.INSPFIELD.INSPFIELDOPTION.COLOR',
]
_CASCADE_COLS = [
    'INSPCASCADEOPTION.INSPCASCADEOPTIONNUM',
    'INSPCASCADEOPTION.SRCQUESTION',
    'INSPCASCADEOPTION.SRCFIELD',
    'INSPCASCADEOPTION.SRCTEXTRESPONSE',
    'INSPCASCADEOPTION.TGTQUESTION',
    'INSPCASCADEOPTION.TGTFIELD',
    'INSPCASCADEOPTION.VISIBLE',
    'INSPCASCADEOPTION.REQUIRED',
    'INSPCASCADEOPTION.INSPECTORFEEDBACK',
    'INSPCASCADEOPTION.SHOWMESSAGE',
    'INSPCASCADEOPTION.OPERATOR1',
    'INSPCASCADEOPTION.NUMBER1',
    'INSPCASCADEOPTION.OPERATOR2',
    'INSPCASCADEOPTION.NUMBER2',
]

# NHAP: col 12 = unlabeled (hạng mục sub-desc), col 13 = INSPQUESTION.DESCRIPTION
_NHAP_ROW2 = _BASE12 + [''] + ['INSPQUESTION.DESCRIPTION'] + _FIELD_COLS + _CASCADE_COLS
# HM/ND: col 12 = INSPQUESTION.DESCRIPTION
_HM_ROW2 = _BASE12 + ['INSPQUESTION.DESCRIPTION'] + _FIELD_COLS + _CASCADE_COLS
_ND_ROW2 = _HM_ROW2


def _row1(first_num) -> list:
    return ['Z_INSPECTIONFORM', 'INSPECTIONFORM', 'AddChange', f'INSPFORMNUM={first_num}']


# ─── Sheet: Nháp ──────────────────────────────────────────────────────────────
def _build_nhap(ws, forms: list[FormData], site_id: str) -> None:
    first_num = forms[0].inspformnum if forms else ''
    ws.append(_row1(first_num))
    ws.append(_NHAP_ROW2)

    for form in forms:
        base = _form_base(form, site_id)
        _, group_map = _sections_and_groupmap(form)
        seq_in_group: dict[str, int] = defaultdict(int)

        q_num = 100    # reset per form
        f_num = 1000   # reset per form

        for item in form.items:
            gid = group_map.get(item.section, 1)
            seq_in_group[item.section] += 1
            seq = seq_in_group[item.section]
            group_seq = float(f'{gid}.{seq:03d}')
            hm_desc = f'Hạng mục kiểm tra: {item.section}'
            nd_desc = f'Nội dung kiểm tra: {item.content}'
            tr_desc = 'Cách thức giải quyết'

            # NHAP row = base(0-7) + q_num(8) + gid(9) + seq(10) + group_seq(11)
            #            + hm_desc(12 unlabeled) + nd_desc(13) + field cols...
            q_base = base + [q_num, gid, seq, group_seq, hm_desc, nd_desc]

            if item.fieldtype == 'SE':
                # Row 1: SE
                ws.append(q_base + [f_num, 1, 1, 1, 'SE', item.se_desc(), '', ''])
                # Rows 2-3: SO/OK, SO/NG
                so_d = item.so_desc_in_se()
                ws.append(q_base + [f_num + 1, 1, 1, 2, 'SO', so_d, 'OK', 1])
                ws.append(q_base + [f_num + 1, 1, 1, 2, 'SO', so_d, 'NG', 2])
                # Row 4: TR
                ws.append(q_base + [f_num + 2, 0, 1, 3, 'TR', tr_desc, '', ''])
                f_num += 3
            else:  # SO
                so_d = item.so_desc()
                ws.append(q_base + [f_num, 1, 1, 1, 'SO', so_d, 'OK', 1])
                ws.append(q_base + [f_num, 1, 1, 1, 'SO', so_d, 'NG', 2])
                ws.append(q_base + [f_num + 1, 0, 1, 2, 'TR', tr_desc, '', ''])
                f_num += 2

            q_num += 1


# ─── Sheet: HM ────────────────────────────────────────────────────────────────
def _build_hm(ws, forms: list[FormData], site_id: str,
              hm_q_start: int = 5000) -> int:
    first_num = forms[0].inspformnum if forms else ''
    ws.append(_row1(first_num))
    ws.append(_HM_ROW2)

    q_num = hm_q_start  # global counter

    for form in forms:
        base = _form_base(form, site_id)
        sections, _ = _sections_and_groupmap(form)

        for gid, sec in enumerate(sections, 1):
            ws.append(base + [q_num, gid, 0, gid,
                               f'Hạng mục kiểm tra: {sec}'])
            q_num += 1

    return q_num


# ─── Sheet: ND ────────────────────────────────────────────────────────────────
def _build_nd(ws, forms: list[FormData], site_id: str) -> dict:
    """Build ND. Returns field_lookup {(inspformnum, content): (q_num, se_or_so_f_num)}"""
    first_num = forms[0].inspformnum if forms else ''
    ws.append(_row1(first_num))
    ws.append(_ND_ROW2)

    field_lookup: dict = {}

    for form in forms:
        base = _form_base(form, site_id)
        _, group_map = _sections_and_groupmap(form)
        seq_in_group: dict[str, int] = defaultdict(int)

        q_num = 100    # reset per form
        f_num = 1000   # reset per form

        for item in form.items:
            gid = group_map.get(item.section, 1)
            seq_in_group[item.section] += 1
            seq = seq_in_group[item.section]
            group_seq = float(f'{gid}.{seq:03d}')
            nd_desc = f'Nội dung kiểm tra: {item.content}'
            tr_desc = 'Cách thức giải quyết'

            q_base = base + [q_num, gid, seq, group_seq, nd_desc]

            if item.fieldtype == 'SE':
                # Row 1: SE
                ws.append(q_base + [f_num, 1, 1, 1, 'SE', item.se_desc(), '', ''])
                # Rows 2-3: SO/OK, SO/NG
                so_d = item.so_desc_in_se()
                ws.append(q_base + [f_num + 1, 1, 1, 2, 'SO', so_d, 'OK', 1])
                ws.append(q_base + [f_num + 1, 1, 1, 2, 'SO', so_d, 'NG', 2])
                # Row 4: TR
                ws.append(q_base + [f_num + 2, 0, 1, 3, 'TR', tr_desc, '', ''])
                # Condition cần SE fieldnum (f_num)
                field_lookup[(form.inspformnum, item.content)] = (q_num, f_num)
                f_num += 3
            else:  # SO
                so_d = item.so_desc()
                ws.append(q_base + [f_num, 1, 1, 1, 'SO', so_d, 'OK', 1])
                ws.append(q_base + [f_num, 1, 1, 1, 'SO', so_d, 'NG', 2])
                ws.append(q_base + [f_num + 1, 0, 1, 2, 'TR', tr_desc, '', ''])
                f_num += 2

            q_num += 1

    return field_lookup


# ─── Sheet: Condition ─────────────────────────────────────────────────────────
_N_BLANK_BEFORE_CASCADE = 24 - 8  # cols 8-23 = 16 blank slots before cascade

def _build_condition(ws, forms: list[FormData], site_id: str) -> None:
    """
    Lọc các item SE từ mỗi form và copy INSPQUESTIONNUM / INSPFIELDNUM sang
    sheet Condition (cột SRCQUESTION / SRCFIELD).

    Chạy counter q_num / f_num độc lập, cùng thứ tự với _build_nd, để tránh
    lỗi key-collision khi nhiều item có cùng nội dung (content) trong 1 form.
    """
    first_num = forms[0].inspformnum if forms else ''
    ws.append(_row1(first_num))
    ws.append(_HM_ROW2)

    for form in forms:
        base = _form_base(form, site_id)

        q_num = 100    # reset theo từng form — giống _build_nd
        f_num = 1000   # reset theo từng form — giống _build_nd

        for item in form.items:
            if item.fieldtype == 'SE':
                # q_num / f_num tại đây khớp chính xác với INSPQUESTIONNUM /
                # INSPFIELDNUM đã ghi vào sheet ND cho item SE này.
                op1 = '>' if item.lower is not None else ''
                num1 = _fmt_thresh(item.lower)
                op2 = '<' if item.upper is not None else ''
                num2 = _fmt_thresh(item.upper)

                # Cols: 0-7 = base, 8-23 = None, 24-37 = cascade
                row = (base
                       + [None] * _N_BLANK_BEFORE_CASCADE    # cols 8-23
                       + [None,         # col 24: INSPCASCADEOPTIONNUM
                          q_num,        # col 25: SRCQUESTION  ← INSPQUESTIONNUM của SE row trong ND
                          f_num,        # col 26: SRCFIELD     ← INSPFIELDNUM  của SE row trong ND
                          None,         # col 27: SRCTEXTRESPONSE
                          None,         # col 28: TGTQUESTION
                          None,         # col 29: TGTFIELD
                          0,            # col 30: VISIBLE
                          0,            # col 31: REQUIRED
                          None,         # col 32: INSPECTORFEEDBACK
                          0,            # col 33: SHOWMESSAGE
                          op1,          # col 34: OPERATOR1
                          num1,         # col 35: NUMBER1
                          op2,          # col 36: OPERATOR2
                          num2,         # col 37: NUMBER2
                          ])
                ws.append(row)
                f_num += 3  # SE chiếm 3 field slot (SE + SO/OK + SO/NG + TR)
            else:  # SO
                f_num += 2  # SO chiếm 2 field slot (SO/OK+SO/NG + TR)

            q_num += 1


# ─── Sheet: Import JP ─────────────────────────────────────────────────────────
_JP_HEADERS = [
    'AOS', 'DESCRIPTION', 'INSPFORMNUM', 'JPDURATION', 'JPNUM',
    'LABORCODE', 'LOS', 'ORGID', 'PLUSCREVNUM', 'PRIORITY',
    'SITEID', 'STATUS', 'SUPERVISOR', 'JT_DESCRIPTION', 'JPTASK',
    'PLUSCJPREVNUM', 'PLUSCNESTEDJPREVNUM', 'TASKDURATION', 'TASKSEQUENCE',
]

def _build_import_jp(ws, forms: list[FormData], site_id: str) -> None:
    ws.append(_JP_HEADERS)
    for form in forms:
        row = [''] * len(_JP_HEADERS)
        row[1] = form.form_name
        row[2] = form.inspformnum
        row[3] = 0
        row[4] = form.inspformnum
        row[5] = ''
        row[6] = 0
        row[7] = 'HVN'
        row[10] = site_id
        row[11] = 'ACTIVE'
        ws.append(row)


# ─── Sheet: Import PM ─────────────────────────────────────────────────────────
_PM_HEADERS = [
    'ADJNEXTDUE', 'ALERTLEAD', 'AMCREW', 'ASSETNUM', 'CALENDAR', 'CHANGEBY',
    'CHANGEDATE', 'CREWID', 'CREWWORKGROUP', 'DESCRIPTION', 'FIRSTDATE',
    'FREQUENCY', 'FREQUNIT', 'FRIDAY', 'JPNUM', 'LASTCOMPDATE', 'LASTSTARTDATE',
    'LEAD', 'LEADTIME', 'LOCATION', 'MONDAY', 'NEXTDATE', 'ORGID', 'OWNER',
    'OWNERGROUP', 'PARENT', 'PMCOUNTER', 'PMNUM', 'PRIORITY', 'REQASSTDWNTIME',
    'ROUTE', 'SATURDAY', 'SITEID', 'STATUS', 'SUNDAY', 'SUPERVISOR',
    'TARGSTARTTIME', 'THURSDAY', 'TUESDAY', 'USEFREQUENCY', 'WEDNESDAY',
    'WORKTYPE', 'WOSEQUENCE', 'WOSTATUS', 'ZATT_CHUKI', 'ZATT_PMTYPE',
    'ZDO_RESOURCE',
]
_PM_COL = {h: i for i, h in enumerate(_PM_HEADERS)}

def _build_import_pm(ws, forms: list[FormData], site_id: str) -> None:
    ws.append(_PM_HEADERS)
    for form in forms:
        fi = form.freq_info
        row = [''] * len(_PM_HEADERS)
        row[_PM_COL['ASSETNUM']]   = form.machine.asset_code
        row[_PM_COL['DESCRIPTION']] = form.pm_name
        row[_PM_COL['FREQUENCY']]  = fi['freq']
        row[_PM_COL['FREQUNIT']]   = fi['unit']
        row[_PM_COL['JPNUM']]      = form.inspformnum
        row[_PM_COL['ORGID']]      = 'HVN'
        row[_PM_COL['PMNUM']]      = form.inspformnum
        row[_PM_COL['SITEID']]     = site_id
        row[_PM_COL['STATUS']]     = 'ACTIVE'
        row[_PM_COL['WORKTYPE']]   = 'PM'
        row[_PM_COL['WOSTATUS']]   = 'WSCH'
        row[_PM_COL['ZATT_CHUKI']] = fi['chuki']
        row[_PM_COL['ZATT_PMTYPE']] = form.zatt_pmtype
        is_short_cycle = form.freq_col in (9, 10, 11)  # Hàng ngày, Hàng tuần, 1 tháng
        
        mon_fri_val = 1 if is_short_cycle else 0
        sat_sun_val = 0 if is_short_cycle else 1
        
        for day in ('MONDAY', 'TUESDAY', 'WEDNESDAY', 'THURSDAY', 'FRIDAY'):
            row[_PM_COL[day]] = mon_fri_val
        row[_PM_COL['SATURDAY']] = sat_sun_val
        row[_PM_COL['SUNDAY']]   = sat_sun_val
        ws.append(row)


# ─── Main ─────────────────────────────────────────────────────────────────────
def process_hangmuc(
    input_paths: list[str],
    output_path: str,
    start_inspformnum: int,
    site_id: str,
    progress_callback=None,
    cancel_check=None,
) -> int:
    import time
    t0 = time.time()

    def status(msg: str):
        if progress_callback:
            progress_callback(f'[{time.time()-t0:4.1f}s] {msg}')
        if cancel_check and cancel_check():
            raise InterruptedError('Người dùng đã hủy.')

    status('Đang đọc file input...')
    machines = parse_all_inputs(input_paths, progress_callback, cancel_check)
    status(f'  → Đọc được {len(machines)} máy')
    if not machines:
        raise ValueError('Không tìm thấy dữ liệu hợp lệ.')

    status('Đang tạo form data...')
    forms = build_forms(machines, start_inspformnum)
    # Không cần sort lại ở đây vì build_forms đã sort machines trước khi gán số
    status(f'  → Tạo được {len(forms)} inspection forms')

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    status('Đang ghi sheet Macro...')
    _build_macro(wb.create_sheet('Macro'), forms)

    status('Đang ghi sheet Macro_nhap...')
    _build_macro_nhap(wb.create_sheet('Macro_nhap'), forms)

    status('Đang ghi sheet Nháp...')
    _build_nhap(wb.create_sheet('Nháp'), forms, site_id)

    status('Đang ghi sheet HM...')
    _build_hm(wb.create_sheet('HM'), forms, site_id, hm_q_start=5000)

    status('Đang ghi sheet ND...')
    field_lookup = _build_nd(wb.create_sheet('ND'), forms, site_id)

    status('Đang ghi sheet Condition...')
    _build_condition(wb.create_sheet('Condition'), forms, site_id)

    status('Đang ghi sheet Import JP...')
    _build_import_jp(wb.create_sheet('Import JP'), forms, site_id)

    status('Đang ghi sheet Import PM...')
    _build_import_pm(wb.create_sheet('Import PM'), forms, site_id)

    status('Đang lưu file...')
    wb.save(output_path)
    wb.close()
    status(f'✅ Lưu xong: {output_path}')
    return len(forms)
