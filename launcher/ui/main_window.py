# launcher/ui/main_window.py
# Cửa sổ chính Fluent Window phong cách Windows 11
from PyQt5.QtCore import Qt, QSize
from PyQt5.QtGui import QIcon
from qfluentwidgets import (
    FluentWindow, NavigationItemPosition,
    FluentIcon, setTheme, Theme
)
from launcher.ui.home_page import HomePage
from launcher.config import APP_NAME, APP_VERSION


class MainWindow(FluentWindow):
    """Cửa sổ chính của I Love Data Launcher."""

    def __init__(self):
        super().__init__()
        self._init_window()
        self._init_navigation()

    def _init_window(self):
        self.setWindowTitle(f"{APP_NAME}  •  v{APP_VERSION}")
        self.resize(900, 680)
        self.setMinimumSize(760, 540)

        # Hiệu ứng Mica (trong suốt, mờ như Windows 11)
        self.setMicaEffectEnabled(True)

        # Căn giữa màn hình
        from PyQt5.QtWidgets import QApplication
        screen = QApplication.primaryScreen().geometry()
        self.move(
            (screen.width() - self.width()) // 2,
            (screen.height() - self.height()) // 2,
        )

    def _init_navigation(self):
        # Trang chủ
        self.home_page = HomePage(self)

        self.addSubInterface(
            interface=self.home_page,
            icon=FluentIcon.HOME,
            text="Trang Chủ",
            position=NavigationItemPosition.TOP,
        )

        # Separator
        self.navigationInterface.addSeparator()

        # Nút Toggle Theme ở dưới cùng
        self.navigationInterface.addItem(
            routeKey="themeToggle",
            icon=FluentIcon.PALETTE,
            text="Chủ đề",
            position=NavigationItemPosition.BOTTOM,
            onClick=self._toggle_theme,
        )

        self.navigationInterface.addItem(
            routeKey="about",
            icon=FluentIcon.INFO,
            text="Thông tin",
            position=NavigationItemPosition.BOTTOM,
        )

        self.navigationInterface.setCurrentItem(self.home_page.objectName())

    def _toggle_theme(self):
        from qfluentwidgets import isDarkTheme
        setTheme(Theme.LIGHT if isDarkTheme() else Theme.DARK)
