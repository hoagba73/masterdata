#!/bin/bash
cd "$(dirname "$0")"

echo "========================================================"
echo "      CHƯƠNG TRÌNH TẠO DATA WORK ORDER EXCEL"
echo "========================================================"
echo ""

if ! command -v python3 &> /dev/null; then
    echo "[LỖI] Không tìm thấy Python3 trên máy Mac này!"
    echo "Vui lòng cài đặt Python3 hoặc chạy lệnh: brew install python"
    exit 1
fi

echo "[1/2] Đang kiểm tra thư viện openpyxl..."
pip3 install openpyxl >/dev/null 2>&1

echo "[2/2] Đang khởi động giao diện phần mềm..."
python3 -m scripts.generate_wo

if [ $? -ne 0 ]; then
    echo ""
    echo "[LỖI] Có lỗi xảy ra trong quá trình chạy."
    read -p "Nhấn Enter để đóng..."
fi
