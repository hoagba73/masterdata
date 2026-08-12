# Tool Xử Lý Dữ Liệu Bảo Dưỡng & Kiểm Định (Maximo MxLoader)

Dự án này chứa các công cụ tự động hóa việc tạo file Excel định dạng MxLoader (Maximo) từ các file báo cáo đầu vào (Macro). Tool giúp chuyển đổi dữ liệu, tự động ghép nối mã tài sản và sinh ra các sheet cần thiết để import trực tiếp lên hệ thống Maximo.

## Yêu cầu cài đặt (Prerequisites)
1. Cài đặt Python 3.9+ (nhớ chọn Add to PATH khi cài).
2. Mở Terminal (Command Prompt / PowerShell) và cài đặt các thư viện cần thiết bằng lệnh:
   ```bash
   pip install -r requirements.txt
   ```

## 🌟 Hướng dẫn sử dụng: Bảng điều khiển trung tâm (UI Launcher)

Cách tốt nhất và nhanh nhất để chạy bất kỳ tool nào là sử dụng giao diện **Bảng Điều Khiển Trung Tâm (Launcher)**. Bảng điều khiển này gom tất cả các tool vào một giao diện đồ họa duy nhất phong cách Windows 11.

**Cách khởi chạy Launcher:**
Từ Terminal ở thư mục gốc, gõ lệnh sau để chạy thẳng giao diện:
```bash
python I_Love_Data-main/launcher/main.py
```
*(Hoặc đơn giản hơn: nhấp đúp chuột vào file `Chay_Launcher.bat` ngoài màn hình chính)*

Tại giao diện Launcher, bạn sẽ thấy danh sách 4 công cụ (Tool Hạng Mục, Tool KQBD, Tool Kiểm Định, Tool Sự Cố). Chỉ cần bấm vào nút **"Mở Tool"** tương ứng là xong.

---

## 🛠️ Hướng dẫn sử dụng từng Tool Độc Lập (Advanced)

Nếu không muốn dùng Launcher, bạn có thể chạy từng tool lẻ bằng các câu lệnh dưới đây:

### 1. Tool Hạng Mục (Tạo Form Kiểm Tra & PM)
- **Mục đích:** Đọc file Macro Excel, tổng hợp phân loại hạng mục theo máy.
- **Câu lệnh khởi chạy:**
  ```bash
  python Tool_hangmuc/generate_hangmuc.py
  ```

### 2. Tool Kết Quả Bảo Dưỡng (`generate_wo`)
- **Mục đích:** Xử lý dữ liệu bảo dưỡng định kỳ, sinh WO và map thông số (FIELDTYPE="SE").
- **Câu lệnh khởi chạy:**
  ```bash
  python -m scripts.generate_wo
  ```

### 3. Tool Kiểm Định (`generate_kiemdinh`)
- **Mục đích:** Tính lịch tái kiểm định máy móc, sinh WO kiểm định (FIELDTYPE="TR").
- **Câu lệnh khởi chạy:**
  ```bash
  python -m scripts.generate_kiemdinh
  ```

### 4. Tool Sự Cố (Tổng hợp báo cáo)
- **Mục đích:** Đọc checklist sự cố, phân loại tự động và xuất báo cáo sự cố.
- **Câu lệnh khởi chạy:**
  ```bash
  python suco_tool.py
  ```

---

## 💡 Lưu ý chung
- Các tool đều có cửa sổ Popup hiện lên yêu cầu bạn chọn **File Excel đầu vào**, điền **WONUM bắt đầu** và chọn **SITEID** (tuỳ tool).
- Quá trình xử lý diễn ra hoàn toàn tự động chỉ trong vài giây.
- Sau khi chạy xong, hãy chú ý màn hình Terminal đen (hoặc file log). Nếu có **Cảnh Báo (Màu vàng/đỏ)** về việc "Tên máy không khớp", bạn cần vào file gốc để sửa lại dữ liệu cho đồng nhất rồi chạy lại tool để đảm bảo dữ liệu chuẩn xác!
