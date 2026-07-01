import re

# Keyword patterns for auto-categorization
MEASUREMENT_KEYWORDS = [
    r'\bđo\b', r'\bđo lường\b', r'\bghi lại\b', r'\bnhiệt độ\b', 
    r'\bđiện áp\b', r'\bdòng điện\b', r'\bgiá trị\b', r'\bcách điện\b'
]

def remove_accents(input_str: str) -> str:
    s1 = u'ÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚÝàáâãèéêìíòóôõùúýĂăĐđĨĩŨũƠơƯưẠạẢảẤấẦầẨẩẪẫẬậẮắẰằẲẳẴẵẶặẸẹẺẻẼẽẾếỀềỂểỄễỆệỈỉỊịỌọỎỏỐốỒồỔổỖỗỘộỚớỜờỞởỠỡỢợỤụỦủỨứỪừỬửỮữỰựỲỳỴỵỶỷỸỹ'
    s0 = u'AAAAEEEIIOOOOUUYaaaaeeeiioooouuyAaDdIiUuOoUuAaAaAaAaAaAaAaAaAaAaAaAaEeEeEeEeEeEeEeEeIiIiOoOoOoOoOoOoOoOoOoOoOoOoUuUuUuUuUuUuUuYyYyYyYy'
    s = ''
    for c in input_str:
        if c in s1:
            s += s0[s1.index(c)]
        else:
            s += c
    return s

def smart_categorize(text: str, default_type: str = "CONDITION") -> tuple[str, str]:
    """
    Phân tích ngữ nghĩa nội dung để trả về (TYPE, DATA_TYPE).
    TYPE: CONDITION | MEASUREMENT
    DATA_TYPE: ALN | NUMERIC
    """
    if not text:
        return default_type, "ALN"
    
    text_lower = text.lower()
    text_no_accents = remove_accents(text_lower)
    
    # 1. Check for Measurement keywords
    is_measurement = False
    for kw in MEASUREMENT_KEYWORDS:
        if re.search(kw, text_lower) or re.search(remove_accents(kw), text_no_accents):
            is_measurement = True
            break
            
    if is_measurement:
        return "MEASUREMENT", "NUMERIC"
        
    # Default fallback
    return "CONDITION", "ALN"

def validate_and_fix_row(row: dict, default_s: str) -> dict:
    """
    Sửa lỗi dựa trên ngữ cảnh. VD: thiếu DataType (cột S).
    """
    condition_text = str(row.get("M") or "") + " " + str(row.get("N") or "")
    ai_type, ai_datatype = smart_categorize(condition_text)
    
    # Ghi nhận log sửa chữa
    row["_ai_insights"] = []
    
    # Fix DataType (S)
    original_s = str(row.get("S") or "").strip()
    if not original_s:
        row["S"] = ai_datatype
        row["_ai_insights"].append(f"Tự động điền kiểu dữ liệu (Cột S) là {ai_datatype}")
    
    # Fix Type (F)
    row["F"] = ai_type
    
    return row
