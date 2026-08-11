import shutil
import re
from pathlib import Path
from datetime import datetime
from typing import Any
import openpyxl

def parse_date(value: Any) -> datetime | None:
    if not value:
        return None
    if isinstance(value, datetime):
        return value
    if isinstance(value, (int, float)):
        try:
            from openpyxl.utils.datetime import from_excel
            return from_excel(value)
        except Exception:
            pass
    if isinstance(value, str):
        val_str = value.split("+")[0].split(".")[0].strip() if "+" in str(value) else value.strip()
        for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%b.%Y", "%b %Y", "%b-%Y"):
            try:
                return datetime.strptime(val_str, fmt)
            except ValueError:
                continue
                
        # Regex để tìm ngày tháng ẩn trong chuỗi văn bản
        import re
        
        # 1. Tìm định dạng có tháng bằng chữ (VD: 14.Dec.22, 04.Aug.21)
        match = re.search(r'\b(\d{1,2})[ \-./]+([a-zA-Z]{3,10})[ \-./]+(\d{2,4})\b', value)
        if match:
            day_str, month_str, year_str = match.groups()
            month_map = {
                "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
                "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12
            }
            m_key = month_str.lower()[:3]
            if m_key in month_map:
                if len(year_str) == 2:
                    year_str = "20" + year_str
                try:
                    return datetime(int(year_str), month_map[m_key], int(day_str))
                except ValueError:
                    pass

        # 2. Tìm định dạng DD/MM/YYYY hoặc DD-MM-YYYY
        match = re.search(r'\b(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})\b', value)
        if match:
            day, month, year = match.groups()
            if len(year) == 2:
                year = "20" + year
            try:
                d, m = int(day), int(month)
                # Đề phòng lộn MM/DD/YYYY
                if m > 12 and d <= 12:
                    d, m = m, d
                return datetime(int(year), m, d)
            except ValueError:
                pass
                
    return None

def extract_incidents_from_file(input_file):
    # 1. Load input data
    wb_in = openpyxl.load_workbook(input_file, data_only=True)
    ws_in = wb_in.active
    
    # Mapping cột động siêu mạnh (Quét 5 dòng đầu tiên và gộp lại)
    max_cols = ws_in.max_column
    combined_headers = [""] * max_cols
    
    for r_idx in range(1, 6):
        row_vals = [str(c).strip().lower() if c else "" for c in next(ws_in.iter_rows(min_row=r_idx, max_row=r_idx, values_only=True))]
        for c_idx, val in enumerate(row_vals):
            if c_idx < max_cols:
                combined_headers[c_idx] += " " + val

    # 1. Tìm cột AssetNum
    assetnum_idx = -1
    for i, h in enumerate(combined_headers):
        if "mã số quản lý" in h or "asset" in h:
            assetnum_idx = i
            break
    if assetnum_idx == -1:
        assetnum_idx = 3 # fallback
        
    # 2. Tìm tất cả các cột "What" (để xử lý trường hợp có nhiều "Phát sinh lần 1", "lần 2"...)
    what_indices = []
    for i, h in enumerate(combined_headers):
        if "what" in h or "vấn đề" in h:
            what_indices.append(i)
            
    # Nếu không tìm thấy cột What nào, dùng mặc định
    if not what_indices:
        what_indices = [4]
        
    # 3. Tạo map cho từng lần phát sinh
    occurrences = []
    for w_idx in what_indices:
        occ = {"what": w_idx}
        for j in range(w_idx + 1, max_cols):
            h = combined_headers[j]
            # Dừng nếu gặp cột "What" tiếp theo
            if "what" in h or "vấn đề" in h:
                break
                
            if "when" in h and "when" not in occ: occ["when"] = j
            elif "who" in h and "who" not in occ: occ["who"] = j
            elif ("why" in h or "nguyên nhân" in h) and "why" not in occ: occ["why"] = j
            elif ("đối sách ngắn hạn" in h or "tức thời" in h or "tạm thời" in h) and "ds_ngan_han" not in occ: 
                occ["ds_ngan_han"] = j
            elif ("đối sách dài hạn" in h or "lâu dài" in h) and "ds_dai_han" not in occ: 
                occ["ds_dai_han"] = j
                
        # Tìm cột đánh giá nằm sau cột ngắn hạn
        ds_ngan = occ.get("ds_ngan_han", w_idx)
        ds_dai = occ.get("ds_dai_han", max_cols)
        for j in range(ds_ngan + 1, ds_dai):
            if "đánh giá" in combined_headers[j]:
                occ["danh_gia_ngan_han"] = j
                break
                
        # Fallback cho các cột bị thiếu dựa trên khoảng cách tương đối mặc định
        if "when" not in occ: occ["when"] = w_idx + 1
        if "who" not in occ: occ["who"] = w_idx + 3
        if "why" not in occ: occ["why"] = w_idx + 4
        if "ds_ngan_han" not in occ: occ["ds_ngan_han"] = w_idx + 7
        if "danh_gia_ngan_han" not in occ: occ["danh_gia_ngan_han"] = w_idx + 9
        if "ds_dai_han" not in occ: occ["ds_dai_han"] = w_idx + 10
        
        occurrences.append(occ)

    incidents = []
    last_assetnum = ""  # Nhớ AssetNum của dòng trước để xử lý trường hợp merge cell
    
    # Quét toàn bộ dữ liệu, tự động bỏ qua header
    for r in ws_in.iter_rows(min_row=2, values_only=True):
        if not any(r): continue
        assetnum_raw = str(r[assetnum_idx]).strip() if len(r) > assetnum_idx and r[assetnum_idx] else ""
        
        # Bỏ qua dòng header
        if assetnum_raw and ("mã số quản lý" in assetnum_raw.lower() or "asset" in assetnum_raw.lower()):
            continue
        
        # Nếu assetnum trống (do người nhập dùng nhiều dòng / merge cell),
        # dùng lại assetnum của dòng trước (carry-forward)
        is_continuation_row = False
        if not assetnum_raw:
            if not last_assetnum:
                continue  # Chưa có assetnum nào được ghi nhận -> bỏ qua
            assetnum = last_assetnum
            is_continuation_row = True
        else:
            assetnum = assetnum_raw
            last_assetnum = assetnum
            
        def safe_get(idx):
            if len(r) > idx and r[idx] is not None:
                return r[idx]
            return ""
            
        # Quét qua tất cả các lần phát sinh (lần 1, lần 2...) của máy này
        # Nếu là dòng tiếp theo (continuation_row - do người nhập dùng nhiều dòng),
        # chỉ đọc lần 1 vì dòng đó là 1 sự cố độc lập nằm trên 1 hàng
        occs_to_scan = [occurrences[0]] if is_continuation_row and occurrences else occurrences
        
        for occ in occs_to_scan:
            what_val = str(safe_get(occ["what"])).strip()
            
            # Kiểm tra xem có phải là 1 sự cố hợp lệ hay không
            junk_chars = ("", "none", "n/a", "-", ".", "`", "_", " ")
            
            # BẮT BUỘC: Nếu không có mô tả sự cố (What) hoặc chỉ là ghi chú rác, thì bỏ qua tài sản này
            if not what_val or what_val.lower() in junk_chars:
                continue
                
            when_val = safe_get(occ["when"])
            when_dt = parse_date(when_val)
            
            # Nếu cột When không có ngày tháng, HOẶC năm bị gõ sai thành tương lai (VD 7074)
            # Quét vòng quanh các cột (như cột "Thời gian thực hiện") để đối chiếu và lấy ngày đúng
            current_yr = datetime.now().year
            if not when_dt or when_dt.year > current_yr:
                start_c = occ["what"]
                end_c = min(len(r), start_c + 15)
                backup_dt = when_dt
                when_dt = None
                for c_idx in range(start_c, end_c):
                    dt = parse_date(r[c_idx])
                    if dt:
                        if dt.year <= current_yr:
                            when_dt = dt
                            break
                        elif not backup_dt:
                            backup_dt = dt
                if not when_dt:
                    when_dt = backup_dt
            
            # Nếu quét hết xung quanh mà vẫn chỉ có năm tương lai (do gõ sai toàn bộ)
            # Buộc phải chỉnh sửa năm về cho đúng (VD 7074 -> sửa số 7 thành 2 -> 2024)
            if when_dt and when_dt.year > current_yr:
                fixed_yr = int(str(when_dt.year).replace('7', '2').replace('3', '2').replace('8', '2'))
                if fixed_yr > current_yr:
                    fixed_yr = current_yr
                try:
                    when_dt = when_dt.replace(year=fixed_yr)
                except ValueError:
                    when_dt = when_dt.replace(year=fixed_yr, day=28) # Xử lý năm nhuận
                        
            why_val = str(safe_get(occ["why"])).strip()
            ds_ngan_han = str(safe_get(occ["ds_ngan_han"])).strip()

            incidents.append({
                "assetnum": assetnum,
                "what": what_val,
                "when_dt": when_dt,
                "who": str(safe_get(occ["who"])).strip(),
                "why": why_val,
                "ds_ngan_han": ds_ngan_han,
                "danh_gia_ngan_han": str(safe_get(occ["danh_gia_ngan_han"])).strip(),
                "ds_dai_han": str(safe_get(occ["ds_dai_han"])).strip(),
            })

        
    return incidents

def write_incidents_to_excel(incidents, template_file, output_file, start_wonum, site_id):
    # 2. Prepare output file
    shutil.copy2(template_file, output_file)
    wb_out = openpyxl.load_workbook(output_file)
    
    ws_sr = wb_out["SR_MC"]
    ws_wo = wb_out["WO_MC"]
    ws_labor = wb_out["LABOR_MC"]
    
    # Xóa dữ liệu cũ của template từ dòng 3 trở đi
    def clear_sheet(ws):
        max_row = ws.max_row
        if max_row >= 3:
            ws.delete_rows(3, max_row - 2)
            
    clear_sheet(ws_sr)
    clear_sheet(ws_wo)
    clear_sheet(ws_labor)
    
    # Get column maps (from row 2)
    def get_map(ws):
        headers = [str(c).strip() if c else "" for c in next(ws.iter_rows(min_row=2, max_row=2, values_only=True))]
        return {h: idx+1 for idx, h in enumerate(headers) if h}
        
    sr_map = get_map(ws_sr)
    wo_map = get_map(ws_wo)
    labor_map = get_map(ws_labor)
    
    r_sr = 3
    r_wo = 3
    r_labor = 3
    
    current_wonum = int(start_wonum)
    
    for inc in incidents:
        wonum_str = str(current_wonum)
        
        when_dt = inc.get("when_dt")
        # Chỉ lấy ngày tháng, format dd/mm/yyyy
        when_str = when_dt.strftime("%d/%m/%Y") if when_dt else ""
        
        # --- 1. SR_MC ---
        sr_dict = {
            "ASSETNUM": inc["assetnum"],
            "DESCRIPTION": inc["what"],
            "ZATT_SRTYPE3": "Sự cố",
            "INTERNALPRIORITY": "1",
            "REPORTDATE": when_str,
            "REPORTEDBY": "MAXADMIN",
            "CLASS": "SR",
            "TICKETID": wonum_str
        }
        for k, v in sr_dict.items():
            if k in sr_map:
                ws_sr.cell(row=r_sr, column=sr_map[k], value=v)
        r_sr += 1
        
        # --- 2. WO_MC ---
        logs = [
            ("Nguyên nhân", inc["why"]),
            ("Cách giải quyết", inc["ds_ngan_han"]),
            ("Cách giải quyết", inc["ds_dai_han"]),
            ("Kết quả", inc["danh_gia_ngan_han"])
        ]
        logs = [l for l in logs if l[1]] # Filter empty logs
        
        for idx, (log_type, log_desc) in enumerate(logs):
            wo_dict = {
                "WONUM": wonum_str,
                "ASSETNUM": inc["assetnum"],
                "DESCRIPTION": inc["what"],
                "ORGID": "HVN",
                "SITEID": site_id,
                "STATUS": "WAPPR",
                "REPORTDATE": when_str,
                "WORKLOG.LOGTYPE": log_type,
                "WORKLOG.DESCRIPTION": log_desc
            }
            for k, v in wo_dict.items():
                if k in wo_map:
                    ws_wo.cell(row=r_wo, column=wo_map[k], value=v)
            r_wo += 1
            
        if not logs: # If no logs, just write main WO row
            wo_dict = {
                "WONUM": wonum_str,
                "ASSETNUM": inc["assetnum"],
                "DESCRIPTION": inc["what"],
                "ORGID": "HVN",
                "SITEID": site_id,
                "STATUS": "WAPPR",
                "REPORTDATE": when_str,
            }
            for k, v in wo_dict.items():
                if k in wo_map:
                    ws_wo.cell(row=r_wo, column=wo_map[k], value=v)
            r_wo += 1
            
        # --- 3. LABOR_MC ---
        who_raw = inc["who"]
        # Loại bỏ các cụ từ thừa thãi (không phân biệt hoa thường)
        import re
        who_raw = re.sub(r'(?i)(nhân viên khắc phục|nhân viên sửa lỗi|người thực hiện|người xử lý|người khắc phục|pic)[\s]*[:\-]*[\s]*', '', who_raw)
        who_raw = re.sub(r'(?i)\bmr\b\.?[\s]*', '', who_raw)
        who_raw = re.sub(r'(?i)\bms\b\.?[\s]*', '', who_raw)
        who_raw = re.sub(r'(?i)\b[a-z]+\s*:', '', who_raw)
        who_raw = re.sub(r'\(.*?\)', '', who_raw)
        
        # Tách tên người bằng dấu phẩy, chấm phẩy, khoảng trắng, hoặc các ký tự đặc biệt như < > & + / -
        raw_who_list = [w.strip(" .") for w in re.split(r'[,;<>&\+/\-\s]+', who_raw) if w.strip(" .")]
        
        # Chỉ giữ lại những từ thực sự có chứa chữ cái (loại bỏ các dấu - rác)
        who_list = []
        for w in raw_who_list:
            if any(c.isalpha() for c in w) and w.lower() not in ("none", "n/a"):
                who_list.append(w)
        
        if not who_list: # If no mechanic mentioned, still create 1 labor line? Usually no.
            pass
            
        for w in who_list:
            labor_dict = {
                "WONUM": wonum_str,
                "ASSETNUM": inc["assetnum"],
                "DESCRIPTION": inc["what"],
                "LABTRANS.STARTDATE": when_str,
                "LABTRANS.LABORCODE": w,
                "ORGID": "HVN",
                "SITEID": site_id,
            }
            for k, v in labor_dict.items():
                if k in labor_map:
                    ws_labor.cell(row=r_labor, column=labor_map[k], value=v)
            r_labor += 1
            
        current_wonum += 1
        
    wb_out.save(output_file)
    return current_wonum - int(start_wonum)

def process_suco_file(input_file, template_file, output_file, start_wonum, site_id):
    incidents = extract_incidents_from_file(input_file)
    return write_incidents_to_excel(incidents, template_file, output_file, start_wonum, site_id)
