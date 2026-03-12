from __future__ import annotations

from pathlib import Path

from PySide6.QtWidgets import (
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from app.constants import DEFAULT_WINDOW_TITLE
from app.services.export_service import ExportService


class MainWindow(QMainWindow):
    def __init__(self, initial_path: str | None = None) -> None:
        super().__init__()
        self.setWindowTitle(DEFAULT_WINDOW_TITLE)
        self.resize(760, 520)

        self._service = ExportService()

        self.file_path_edit = QLineEdit()
        self.file_path_edit.setPlaceholderText("请选择 .pptx 文件")
        if initial_path:
            self.file_path_edit.setText(initial_path)

        self.browse_button = QPushButton("选择文件")
        self.export_button = QPushButton("开始导出")
        self.log_output = QTextEdit()
        self.log_output.setReadOnly(True)
        self.log_output.setLineWrapMode(QTextEdit.LineWrapMode.NoWrap)

        self._build_layout()
        self._bind_events()

    def _build_layout(self) -> None:
        central = QWidget(self)
        self.setCentralWidget(central)

        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(16, 16, 16, 16)
        root_layout.setSpacing(12)

        file_row = QHBoxLayout()
        file_row.addWidget(QLabel("PPTX 文件"))
        file_row.addWidget(self.file_path_edit, 1)
        file_row.addWidget(self.browse_button)
        file_row.addWidget(self.export_button)

        root_layout.addLayout(file_row)
        root_layout.addWidget(QLabel("日志输出"))
        root_layout.addWidget(self.log_output, 1)

    def _bind_events(self) -> None:
        self.browse_button.clicked.connect(self._choose_file)
        self.export_button.clicked.connect(self._export_media)

    def _choose_file(self) -> None:
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "选择 PPTX 文件",
            "",
            "PowerPoint 文件 (*.pptx)",
        )
        if file_path:
            self.file_path_edit.setText(file_path)

    def _append_log(self, message: str) -> None:
        self.log_output.append(message)
        self.log_output.moveCursor(self.log_output.textCursor().MoveOperation.End)

    def _export_media(self) -> None:
        raw_path = self.file_path_edit.text().strip()
        if not raw_path:
            QMessageBox.warning(self, "提示", "请先选择一个 .pptx 文件。")
            return

        self.export_button.setEnabled(False)
        self.log_output.clear()
        self._append_log("准备开始导出...")

        try:
            result = self._service.export_media(Path(raw_path), log_handler=self._append_log)
        except Exception as exc:
            QMessageBox.critical(self, "导出失败", str(exc))
        else:
            QMessageBox.information(
                self,
                "导出完成",
                (
                    f"导出完成。\n\n"
                    f"图片数量: {len(result.exported_images)}\n"
                    f"视频数量: {len(result.exported_videos)}\n"
                    f"音频数量: {len(result.exported_audio)}\n"
                    f"重复跳过: {result.skipped_duplicates}\n"
                    f"输出目录: {result.output_dir}"
                ),
            )
        finally:
            self.export_button.setEnabled(True)
