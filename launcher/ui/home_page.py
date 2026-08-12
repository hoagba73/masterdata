# launcher/ui/home_page.py
# Trang chủ - hiển thị danh sách tất cả các Tool dạng Card
from PyQt5.QtWidgets import QWidget, QVBoxLayout, QLabel
from PyQt5.QtCore import Qt
from qfluentwidgets import ScrollArea, TitleLabel, SubtitleLabel, FluentIcon
from launcher.ui.tool_card import ToolLaunchCard
from launcher.config import TOOLS, APP_SUBTITLE


class HomePage(ScrollArea):
    """Trang chủ hiển thị danh sách tất cả Tools."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("homePage")

        # Container bên trong ScrollArea
        self._container = QWidget()
        self._layout = QVBoxLayout(self._container)
        self._layout.setContentsMargins(36, 32, 36, 32)
        self._layout.setSpacing(16)

        self._setup_header()
        self._setup_tool_cards()
        self._layout.addStretch()

        self.setWidget(self._container)
        self.setWidgetResizable(True)
        self.enableTransparentBackground()

    def _setup_header(self):
        title = TitleLabel("Bảng Điều Khiển Trung Tâm")
        subtitle = SubtitleLabel(APP_SUBTITLE)
        subtitle.setStyleSheet("color: grey; margin-bottom: 8px;")

        self._layout.addWidget(title)
        self._layout.addWidget(subtitle)

        # Divider line
        divider = QLabel()
        divider.setFixedHeight(1)
        divider.setStyleSheet("background: rgba(128,128,128,0.3); margin: 8px 0;")
        self._layout.addWidget(divider)

    def _setup_tool_cards(self):
        section_label = QLabel("⚡ Các Tool Đang Hoạt Động")
        section_label.setStyleSheet(
            "font-size: 13px; font-weight: 600; color: grey; margin-top: 8px;"
        )
        self._layout.addWidget(section_label)

        for tool_cfg in TOOLS:
            card = ToolLaunchCard(tool_cfg, self)
            self._layout.addWidget(card)
