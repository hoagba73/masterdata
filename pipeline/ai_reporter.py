import json
from pathlib import Path

def generate_insights(rows: list[dict], validation_report_path: Path = None) -> list[str]:
    """
    Sinh ra báo cáo giải thích bằng tiếng Việt về những gì AI đã tự động làm.
    """
    insights = []
    
    # 1. Đếm số lượng thay đổi từ AI
    fixed_datatypes = 0
    auto_measurements = 0
    
    for row in rows:
        ai_logs = row.get("_ai_insights", [])
        if "Tự động điền kiểu dữ liệu" in str(ai_logs):
            fixed_datatypes += 1
        
        if row.get("F") == "MEASUREMENT":
            auto_measurements += 1

    if fixed_datatypes > 0:
        insights.append(f"🤖 AI đã phát hiện và tự động điền kiểu dữ liệu (Cột S) cho {fixed_datatypes} dòng dữ liệu bị thiếu.")
        
    if auto_measurements > 0:
        insights.append(f"🧠 Dựa vào ngữ cảnh (các từ khóa như 'đo lường', 'dòng điện', 'giá trị'...), AI đã tự động phân loại {auto_measurements} dòng thành kiểu MEASUREMENT (thay vì CONDITION mặc định).")
        
    if not insights:
        insights.append("✅ Dữ liệu đầu vào khá chuẩn xác. AI không cần phải can thiệp hay sửa chữa nhiều.")

    insights.append("💡 Lời khuyên: Bạn có thể xem tab Data Overview để kiểm tra lại các giá trị MEASUREMENT và ALN/NUMERIC mà AI đã tự phân loại.")
    
    return insights
