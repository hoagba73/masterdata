import tempfile
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent

# Lưu file tải lên và xuất kết quả vào trực tiếp thư mục dự án
OUTPUT_DIR = PROJECT_ROOT / "output"
UPLOAD_DIR = PROJECT_ROOT / "uploads"

DEFAULT_DATA_DIR = Path(r"E:\Works\Data")
DEFAULT_INPUT_DIR = DEFAULT_DATA_DIR / "MS NBF"
DEFAULT_MACRO_FILE = DEFAULT_DATA_DIR / "Macro_Honda_v1.7.xlsm"
DEFAULT_CHECKLIST_FILE = DEFAULT_DATA_DIR / "Copy of Check list làm Inspection Form_110526.xlsx"
DEFAULT_MXLOADER_TEMPLATE = DEFAULT_DATA_DIR / "MS NBF" / "MxLoader_MS NBF 25 Máy_Tho.xlsx"

MACRO_HEADERS = [
    "Mã tài sản",
    "NAME",
    "Hạng mục kiểm tra",
    "INSPQUESTION.DESCRIPTION",
    "INSPQUESTION.INSPFIELD.DESCRIPTION",
    "INSPQUESTION.INSPFIELD.FIELDTYPE",
    "INSPQUESTION.INSPFIELD.INSPFIELDOPTION.DESCRIPTION",
    "Operator 1",
    "NUMBER 1",
    "Operator 2",
    "NUMBER 2",
    "FREQUENCY",
    "FREQUNIT",
    "ZATT_CHUKI",
]

DEFAULTS = {
    "STATUS": "DRAFT",
    "REVISION": "1",
    "TYPE": "Condition Assessment",
    "ORGID": "HVN",
    "SITEID_NBF": "NBF_2R",
    "SITEID_PTF": "PTF_2R",
    "INSPFORMNUM_START": 115055,
    "INSPQUESTIONNUM_START": 100,
    "INSPFIELDNUM_START": 1000,
    "HM_QUESTIONNUM_START": 5000,
}
