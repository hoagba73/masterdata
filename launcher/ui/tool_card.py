# launcher/ui/tool_card.py
# Widget Card hiển thị thông tin & nút mở từng Tool
import subprocess
from PyQt5.QtWidgets import QWidget, QVBoxLayout, QHBoxLayout, QLabel
from PyQt5.QtCore import Qt
from qfluentwidgets import (
    CardWidget, BodyLabel, CaptionLabel, PrimaryPushButton,
    FluentIcon, setTheme, Theme
)


class ToolLaunchCard(CardWidget):
    """Card hiển thị thông tin một Tool và nút mở."""

    def __init__(self, tool_config: dict, parent=None):
        super().__init__(parent)
        self.tool = tool_config
        self._setup_ui()
        self._connect_signals()

    def _setup_ui(self):
        self.setFixedHeight(180)

        # Layout chính
        root_layout = QHBoxLayout(self)
        root_layout.setContentsMargins(24, 20, 24, 20)
        root_layout.setSpacing(20)

        # --- Cột trái: Accent bar màu ---
        accent = QWidget()
        accent.setFixedWidth(5)
        accent.setStyleSheet(
            f"background-color: {self.tool['color']};"
            "border-radius: 3px;"
        )
        root_layout.addWidget(accent)

        # --- Cột giữa: Thông tin ---
        info_layout = QVBoxLayout()
        info_layout.setSpacing(6)

        name_label = BodyLabel(self.tool["name"])
        name_label.setStyleSheet("font-size: 16px; font-weight: 600;")

        subtitle_label = CaptionLabel(self.tool["subtitle"])
        subtitle_label.setObjectName("subtitleLabel")

        desc_label = QLabel(self.tool["description"])
        desc_label.setWordWrap(True)
        desc_label.setStyleSheet("color: grey; font-size: 12px;")

        info_layout.addWidget(name_label)
        info_layout.addWidget(subtitle_label)
        info_layout.addSpacing(4)
        info_layout.addWidget(desc_label)
        info_layout.addStretch()

        root_layout.addLayout(info_layout, stretch=1)

        # --- Cột phải: Nút mở ---
        btn_layout = QVBoxLayout()
        btn_layout.setAlignment(Qt.AlignCenter)

        self.open_btn = PrimaryPushButton("  Mở Tool  ")
        self.open_btn.setFixedWidth(110)
        self.open_btn.setStyleSheet(
            f"PrimaryPushButton {{ background-color: {self.tool['color']}; }}"
        )

        btn_layout.addWidget(self.open_btn)
        root_layout.addLayout(btn_layout)

    def _connect_signals(self):
        self.open_btn.clicked.connect(self._launch_tool)

    def _launch_tool(self):
        """Khởi động tool như một tiến trình con độc lập."""
        cmd = self.tool["command"]
        cwd = self.tool.get("cwd", None)
        try:
            subprocess.Popen(cmd, cwd=cwd)
        except Exception as e:
            from qfluentwidgets import MessageBox
            MessageBox(
                title="Lỗi khởi động Tool",
                content=f"Không thể mở {self.tool['name']}:\n{e}",
                parent=self.window()
            ).exec()
