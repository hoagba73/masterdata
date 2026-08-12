# launcher/main.py
# Entry point để chạy Launcher
import sys
import os

# Đảm bảo import đúng từ thư mục gốc project
PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from PyQt5.QtWidgets import QApplication
from PyQt5.QtCore import Qt
from qfluentwidgets import setTheme, Theme
from launcher.ui.main_window import MainWindow


def main():
    # Bật hiệu ứng high-DPI scale tốt nhất
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps)

    app = QApplication(sys.argv)
    app.setApplicationName("I Love Data")
    app.setApplicationVersion("1.0.0")
    app.setOrganizationName("PTF Master Data")

    # Chủ đề mặc định: theo hệ thống (sáng/tối tự động)
    setTheme(Theme.AUTO)

    window = MainWindow()
    window.show()

    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
