# Kiến Trúc & Luồng Hoạt Động (Activity Diagrams)

Tài liệu này mô tả luồng xử lý chi tiết của từng tool trong hệ thống.

---

## 1. Tool HẠNG MỤC (`generate_hangmuc`)

**Mục đích:** Đọc file checklist Excel thô → Tạo cấu trúc Inspection Form (Job Plan) hoàn chỉnh cho Maximo (Steps 1–44).

```mermaid
flowchart TD
    START([Bắt đầu]) --> UI1["Giao diện Tkinter:\n- Chọn file(s) checklist Excel\n- Nhập INSPFORMNUM bắt đầu\n- Chọn SITEID"]
    UI1 --> VALIDATE1{File hợp lệ?}
    VALIDATE1 -- Không --> ERR1([Báo lỗi và dừng])
    VALIDATE1 -- Có --> PARSE["parse_all_inputs()\nĐọc từng file:\n- Lấy thông tin máy\n- Lấy chu kỳ bảo dưỡng\n- Lấy danh sách hạng mục SE/SO"]
    PARSE --> PARSE_FREQ["Xác định chu kỳ:\n- Cột 9-18 DAYS/WEEKS/MONTHS/YEARS\n- Xác định ngày trong tuần theo chu kỳ"]
    PARSE_FREQ --> PARSE_ITEMS["Đọc từng hạng mục:\n- SE: Cảm biến/đo lường có ngưỡng min/max\n- SO: Quan sát OK/NG"]
    PARSE_ITEMS --> BUILD["build_forms()\nGán INSPFORMNUM tăng dần\nNhóm máy theo form"]

    BUILD --> WRITE_WB["Khởi tạo Workbook Excel"]
    WRITE_WB --> MACRO["Sheet Macro\nTổng hợp dữ liệu thô"]
    MACRO --> MACRO_NHAP["Sheet Macro_nhap\nRút gọn để tham chiếu"]
    MACRO_NHAP --> NHAP["Sheet Nháp\nPreview kiểm tra"]
    NHAP --> HM["Sheet HM (Inspection Header)\nq_num bắt đầu từ 5000"]
    HM --> ND["Sheet ND (Inspection Field)\n- SE tạo 4 field rows: SE, SO/OK, SO/NG, TR\n- SO tạo 3 field rows: SO/OK, SO/NG, TR\n- q_num và f_num reset theo từng form"]
    ND --> COND["Sheet Condition\n- Lọc SE từ ND\n- SRCQUESTION = INSPQUESTIONNUM của SE\n- SRCFIELD = INSPFIELDNUM của SE\n- Counter độc lập khớp thứ tự ND"]
    COND --> JP["Sheet Import JP\nJob Plan header"]
    JP --> PM["Sheet Import PM\n- Chu kỳ ngắn ngày/tuần/tháng: Mon-Fri=1, Sat-Sun=0\n- Chu kỳ dài 2 tháng trở lên: Mon-Fri=0, Sat-Sun=1"]
    PM --> SAVE1["Lưu file .xlsx\nD:\\data chay tool\\output hang muc\\"]
    SAVE1 --> END1([Hoàn tất - Trả về số lượng forms])
```

---

## 2. Tool BẢO DƯỠNG / KQBD (`generate_wo`)

**Mục đích:** Đọc file Macro kết quả bảo dưỡng → Tạo WO + KQBD để import vào Maximo (Steps 45+).

```mermaid
flowchart TD
    START2([Bắt đầu]) --> UI2["Giao diện Tkinter:\n- Chọn file Excel đầu vào\n  có sheet Macro từ Tool Hạng Mục\n- Nhập WONUM bắt đầu\n- Chọn SITEID"]
    UI2 --> COPY["Copy file template MxLoader\nsang thư mục output"]
    COPY --> CLEAR["Xóa dữ liệu cũ trong 3 sheet:\n- Import WO từ dòng 2\n- KQBD thong so từ dòng 3\n- KQBD NG OK từ dòng 3"]
    CLEAR --> READ2["Đọc file input read_only"]
    READ2 --> MACRO_NHAP2["_build_macro_nhap()\nLọc FIELDTYPE=SE từ sheet Macro\nGhi vào sheet Macro_nhap"]
    MACRO_NHAP2 --> LOOKUP["_build_inspform_lookup()\nĐọc Import PM + Condition:\n- Lookup: asset + tên máy → INSPFORMNUM\n- Lookup: INSPFORMNUM → PMNUM, tần suất"]
    LOOKUP --> WO["build_import_wo()\nTạo WO cho mỗi asset + inspformnum + lần bảo dưỡng:\n- ACTSTART = MAX ngày trong lần đó\n- WONUM tăng dần\n- Ghi vào sheet Import WO"]
    WO --> THONG_SO["build_kqbd_thong_so()\nTạo kết quả đo lường:\n- Lặp Macro_nhap x Condition theo vị trí\n- NUMRESPONSE = giá trị đo\n- ENTEREDDATE = ngày riêng từng dòng\n- Ghi vào KQBD thong so"]
    THONG_SO --> NGOK["build_kqbd_ng_ok()\nTạo kết quả NG/OK:\n- Đọc sheet ND lọc SO/OK và SO/NG\n- Mỗi WO tạo 2 dòng OK và NG\n- Ghi vào KQBD NG OK"]
    NGOK --> CLEANUP2["Xóa sheet tạm\nChỉ giữ 3 sheet chính"]
    CLEANUP2 --> SAVE2["Lưu file .xlsx\nD:\\data chay tool\\output kqbd\\"]
    SAVE2 --> END2([Hoàn tất - Trả về số lượng WO])
```

---

## 3. Tool KIỂM ĐỊNH (`generate_kiemdinh`)

**Mục đích:** Tương tự Tool Bảo Dưỡng nhưng chỉ xử lý hạng mục `FIELDTYPE=TR`. Không có sheet thông số.

```mermaid
flowchart TD
    START3([Bắt đầu]) --> UI3["Giao diện Tkinter:\n- Chọn file Excel đầu vào\n- Nhập WONUM bắt đầu\n- Chọn SITEID"]
    UI3 --> COPY3["Copy file template\nsang thư mục output kiểm định"]
    COPY3 --> CLEAR3["Xóa dữ liệu cũ trong 2 sheet:\n- Import WO từ dòng 2\n- KQBD NG OK từ dòng 3"]
    CLEAR3 --> READ3["Đọc file input read_only"]
    READ3 --> MACRO_NHAP3["_build_macro_nhap()\nLọc FIELDTYPE=TR từ sheet Macro\nGhi vào sheet Macro_nhap\nChỉ giữ hạng mục kiểm định"]
    MACRO_NHAP3 --> LOOKUP3["_build_inspform_lookup()\nTạo lookup asset → INSPFORMNUM\ntừ Import PM + Condition"]
    LOOKUP3 --> WO3["build_import_wo()\nTạo WO cho từng\nasset + inspformnum + lần kiểm định\nGhi vào sheet Import WO"]
    WO3 --> NGOK3["build_kqbd_ng_ok()\nTạo kết quả NG/OK kiểm định:\n- Đọc sheet ND lọc TR/OK và TR/NG\n- Ghi vào sheet KQBD NG OK"]
    NGOK3 --> CLEANUP3["Xóa sheet tạm\nChỉ giữ Import WO và KQBD NG OK"]
    CLEANUP3 --> SAVE3["Lưu file .xlsx\nD:\\output kiem dinh\\"]
    SAVE3 --> END3([Hoàn tất - Trả về số lượng WO])
```

---

## 4. Tool SỰ CỐ (`suco_tool`)

**Mục đích:** Đọc file báo cáo sự cố → Trích xuất incident → Tạo SR + WO để import vào Maximo.

```mermaid
flowchart TD
    START4([Bắt đầu]) --> UI4["Giao diện Tkinter:\n- Chọn một hoặc nhiều file Excel sự cố\n- Nhập WONUM bắt đầu\n- Chọn SITEID"]
    UI4 --> VALIDATE4{Có file được chọn?}
    VALIDATE4 -- Không --> ERR4([Hủy bỏ])
    VALIDATE4 -- Có --> TEMPLATE4["Tải file template\nTemplate Su Co output.xlsx"]
    TEMPLATE4 --> EXIST4{Template tồn tại?}
    EXIST4 -- Không --> ERR4B([Báo lỗi và dừng])
    EXIST4 -- Có --> LOOP4{"Lặp qua\ntừng file input"}
    LOOP4 --> EXTRACT["extract_incidents_from_file()\nĐọc mỗi file:\n- Trích xuất thông tin sự cố\n- Mã tài sản, mô tả, ngày xảy ra\n- Loại sự cố, người báo cáo"]
    EXTRACT --> COLLECT["Gộp tất cả incidents\nvào danh sách chung"]
    COLLECT --> MORE{Còn file chưa xử lý?}
    MORE -- Có --> LOOP4
    MORE -- Không --> CHECK4{Có incident hợp lệ?}
    CHECK4 -- Không --> WARN4([Cảnh báo: Không có dữ liệu])
    CHECK4 -- Có --> WRITE4["write_incidents_to_excel()\n- Sheet SR_MC: Service Request\n- Sheet WO_MC: Work Order\n- Sheet LABOR_MC: Labor\n- WONUM tăng dần theo thứ tự"]
    WRITE4 --> SAVE4["Lưu file tổng hợp:\ntong hop su co WONUM tu X-Y.xlsx\nD:\\data chay tool\\output su co\\"]
    SAVE4 --> END4([Hoàn tất - Thông báo số WO đã tạo])
```

---

## Tóm tắt Input / Output

| Tool | File Input | Tham số bắt buộc | File Output |
|---|---|---|---|
| **Hạng Mục** | File(s) Checklist Excel thô | INSPFORMNUM bắt đầu, SITEID | MxLoader 8 sheet: Macro, Macro_nhap, Nháp, HM, ND, Condition, Import JP, Import PM |
| **Bảo Dưỡng** | File Hạng Mục (có sheet Macro) | WONUM bắt đầu, SITEID | MxLoader 3 sheet: Import WO, KQBD thông số, KQBD NG OK |
| **Kiểm Định** | File Hạng Mục (có sheet Macro) | WONUM bắt đầu, SITEID | MxLoader 2 sheet: Import WO, KQBD NG OK |
| **Sự Cố** | File(s) Báo cáo sự cố Excel | WONUM bắt đầu, SITEID | MxLoader 3 sheet: SR_MC, WO_MC, LABOR_MC |

> **Lưu ý thứ tự chạy:**
> Tool Hạng Mục phải chạy **trước**, vì file output của nó (chứa sheet Macro, Import PM, Condition)
> chính là file input của Tool Bảo Dưỡng và Tool Kiểm Định.
