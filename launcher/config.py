# launcher/config.py
# Cấu hình trung tâm cho tất cả các Tool trong hệ thống Master Data
import sys
from pathlib import Path

# Thư mục gốc của dự án (launcher/ nằm trong project root)
PROJECT_ROOT = Path(__file__).parent.parent

TOOLS = [
    {
        "id": "hangmuc",
        "name": "Tool Hạng Mục",
        "subtitle": "Tạo Inspection Form & PM",
        "description": (
            "Đọc file Macro Excel và tự động tổng hợp, phân loại "
            "các hạng mục bảo dưỡng theo từng máy. "
            "Xuất ra file Import Hạng Mục chuẩn EAM."
        ),
        "icon": "EmojiTabFavoritesAndRewards",   # Icon FluentUI
        "color": "#0078D4",                        # Windows Blue
        "command": [sys.executable, str(PROJECT_ROOT / "Tool_hangmuc" / "generate_hangmuc.py")],
    },
    {
        "id": "kqbd",
        "name": "Tool KQBD",
        "subtitle": "Kết Quả Bảo Dưỡng",
        "description": (
            "Đọc kết quả bảo dưỡng định kỳ từ file Macro, "
            "tự động map vào đúng WO và tạo file "
            "Import WO, KQBD Thông Số, KQBD NG/OK cho EAM."
        ),
        "icon": "CalendarCheckmark",
        "color": "#107C10",                        # Windows Green
        "command": [sys.executable, "-m", "scripts.generate_wo"],
        "cwd": str(PROJECT_ROOT),
    },
    {
        "id": "kiemdinh",
        "name": "Tool Kiểm Định",
        "subtitle": "Tạo Work Order Kiểm Định",
        "description": (
            "Xử lý dữ liệu kiểm định định kỳ (TR), "
            "tự động tính lịch tái kiểm và xuất file "
            "Import WO Kiểm Định chuẩn EAM."
        ),
        "icon": "ClipboardCheckmark",
        "color": "#CA5010",                        # Windows Orange
        "command": [sys.executable, "-m", "scripts.generate_kiemdinh"],
        "cwd": str(PROJECT_ROOT),
    },
    {
        "id": "suco",
        "name": "Tool Sự Cố",
        "subtitle": "Tổng Hợp Báo Cáo Sự Cố",
        "description": (
            "Đọc checklist sự cố, đối chiếu với danh sách máy, "
            "tự động phân loại và tổng hợp báo cáo "
            "sự cố theo từng bộ phận và loại máy."
        ),
        "icon": "Warning",
        "color": "#C50F1F",                        # Windows Red
        "command": [sys.executable, str(PROJECT_ROOT / "suco_tool.py")],
        "cwd": str(PROJECT_ROOT),
    },
]

APP_NAME = "I Love Data"
APP_VERSION = "1.0.0"
APP_SUBTITLE = "Master Data Management Toolkit"
