"""Initial desktop shell. No workbook processing belongs in this module."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QLabel, QMainWindow, QVBoxLayout, QWidget


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("Excel Sheet Splitter")
        self.resize(1100, 720)
        self.setMinimumSize(820, 560)

        central = QWidget(self)
        layout = QVBoxLayout(central)
        layout.setContentsMargins(36, 32, 36, 32)
        layout.setSpacing(12)

        heading = QLabel("Excel Sheet Splitter")
        heading.setObjectName("pageTitle")
        heading.setAlignment(Qt.AlignmentFlag.AlignLeft)
        subtitle = QLabel("A focused workspace for splitting Excel workbooks.")
        subtitle.setObjectName("pageSubtitle")
        subtitle.setWordWrap(True)
        layout.addWidget(heading)
        layout.addWidget(subtitle)
        layout.addStretch(1)
        self.setCentralWidget(central)
