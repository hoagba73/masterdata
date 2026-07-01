# Tool Xử Lý Dữ Liệu Bảo Dưỡng & Kiểm Định (Maximo MxLoader)

Dự án này chứa các công cụ tự động hóa việc tạo file Excel định dạng MxLoader (Maximo) từ các file báo cáo đầu vào (Macro). Tool giúp chuyển đổi dữ liệu, tự động ghép nối mã tài sản và sinh ra các sheet cần thiết để import trực tiếp lên hệ thống Maximo.

## Yêu cầu cài đặt (Prerequisites)
1. Cài đặt Python 3.9+ (nhớ chọn Add to PATH khi cài).
2. Mở Terminal (Command Prompt / PowerShell) và cài đặt các thư viện cần thiết bằng lệnh:
   ```bash
   pip install -r requirements.txt
   ```

---

## 🛠️ Hướng dẫn sử dụng các Tool

Hiện tại dự án cung cấp **2 công cụ (tool) độc lập** phục vụ cho 2 luồng công việc khác nhau. Bạn chỉ cần mở Terminal tại thư mục chứa code và gõ lệnh tương ứng:

### 1. Tool BẢO DƯỠNG (`generate_wo`)
- **Mục đích:** Xử lý dữ liệu bảo dưỡng (lọc các hạng mục `FIELDTYPE="SE"`).
- **Kết quả đầu ra:** 
  - Tạo ra 3 sheet: `Import WO`, `KQBD thông số`, và `KQBD NG OK`.
  - Tên file output có hậu tố: `..._Final.xlsx`.
  - Được tự động lưu vào thư mục: `D:\file output\`.
- **Câu lệnh khởi chạy:**
  ```bash
  python -m scripts.generate_wo
  ```

### 2. Tool KIỂM ĐỊNH (`generate_kiemdinh`)
- **Mục đích:** Xử lý dữ liệu kiểm định (lọc các hạng mục `FIELDTYPE="TR"`).
- **Kết quả đầu ra:** 
  - Chỉ tạo ra 2 sheet: `Import WO` và `KQBD NG OK` (bỏ qua sheet Thông số).
  - Tên file output có hậu tố: `..._KQBD kiểm định_final.xlsx`.
  - Được tự động lưu vào thư mục riêng: `D:\output kiểm định\`.
- **Câu lệnh khởi chạy:**
  ```bash
  python -m scripts.generate_kiemdinh
  ```

---

## 💡 Lưu ý chung khi sử dụng
- Khi chạy tool, một cửa sổ giao diện nhỏ (Popup) sẽ hiện lên yêu cầu bạn chọn **File Excel đầu vào**, điền **WONUM bắt đầu** và chọn **SITEID**.
- Quá trình xử lý diễn ra hoàn toàn tự động chỉ trong vài giây.
- Sau khi chạy xong, hãy chú ý màn hình Terminal đen. Nếu có **Cảnh Báo (Màu vàng/đỏ)** về việc "Tên máy không khớp", bạn cần vào file gốc để sửa lại dữ liệu cho đồng nhất rồi chạy lại tool để đảm bảo dữ liệu không bị thiếu sót!
