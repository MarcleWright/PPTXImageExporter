# PPTX Image Exporter

## 架构说明

本项目使用 Python + PySide6 开发，目标是在 Windows 上提供一个无需 PowerPoint/COM 的 `.pptx` 图片导出工具。整体采用分层结构，便于维护和扩展。

### 1. 表现层

- `app/gui/main_window.py`
  - 提供桌面界面：文件选择、开始导出、日志输出、结果提示。
- `app/main.py`
  - GUI 程序入口，支持从命令行接收 `.pptx` 路径并预填到界面。
- `app/cli.py`
  - 纯命令行入口，不依赖 PySide6，可用于批处理和服务器环境。

### 2. 应用层

- `app/services/export_service.py`
  - 负责串联校验、导出目录计算、调用解析器、组织日志和结果。
- `app/models.py`
  - 定义导出结果、图片记录等数据模型，降低模块耦合。

### 3. 领域/核心解析层

- `app/core/pptx_parser.py`
  - 直接解析 `.pptx` ZIP 包中的 `ppt/slides/*.xml`、对应 `.rels` 与 `ppt/media/*`。
  - 只提取实际被 slide 引用的图片。
  - 通过扫描 slide XML 中的图片关系引用顺序，确定“首次出现位置”。
  - 基于图片二进制内容计算 SHA-256 做去重。

### 4. 基础设施层

- `app/utils/hash_utils.py`
  - 封装 SHA-256 计算。
- `app/utils/path_utils.py`
  - 处理默认导出目录、文件名生成、路径校验等。
- `app/constants.py`
  - 放置固定路径、扩展名、右键菜单文案等常量。

### 5. 交付与部署

- `launcher.py`
  - 统一启动入口，兼容开发环境直接运行。
- `requirements.txt`
  - 依赖定义。
- `scripts/install_context_menu.reg`
  - Windows 右键菜单注册表示例。
- `scripts/remove_context_menu.reg`
  - Windows 右键菜单卸载示例。

## 目录结构

```text
PPTXImageExporter/
├─ app/
│  ├─ core/
│  │  └─ pptx_parser.py
│  ├─ cli.py
│  ├─ gui/
│  │  └─ main_window.py
│  ├─ services/
│  │  └─ export_service.py
│  ├─ utils/
│  │  ├─ hash_utils.py
│  │  └─ path_utils.py
│  ├─ __init__.py
│  ├─ constants.py
│  ├─ main.py
│  └─ models.py
├─ scripts/
│  ├─ install_context_menu.reg
│  └─ remove_context_menu.reg
├─ PPTXImageExporter.spec
├─ PPTXImageExporterCLI.spec
├─ build.bat
├─ launcher.py
├─ launcher_cli.py
├─ requirements.txt
└─ README.md
```

## 完整代码

### `requirements.txt`

```text
PySide6>=6.7,<7
```

### `app/__init__.py`

```python
"""PPTX image exporter package."""
```

### `app/constants.py`

```python
from __future__ import annotations

from pathlib import Path

SUPPORTED_SUFFIX = ".pptx"
SLIDES_DIR = "ppt/slides"
SLIDES_RELS_DIR = "ppt/slides/_rels"
MEDIA_DIR = "ppt/media"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
PRESENTATION_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
IMAGE_REL_TYPE_SUFFIX = "/image"
DEFAULT_WINDOW_TITLE = "PPT 图片导出工具"
CONTEXT_MENU_LABEL = "导出PPT图片"


def app_root() -> Path:
    return Path(__file__).resolve().parent.parent
```

### `app/models.py`

```python
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path


@dataclass(slots=True)
class SlideImageReference:
    slide_index: int
    image_index: int
    relationship_id: str
    media_path: str
    media_name: str
    content_type: str | None = None


@dataclass(slots=True)
class ExportedImage:
    sha256: str
    slide_index: int
    image_index: int
    source_media_path: str
    exported_path: Path


@dataclass(slots=True)
class ExportResult:
    source_file: Path
    output_dir: Path
    exported_images: list[ExportedImage] = field(default_factory=list)
    skipped_duplicates: int = 0
    total_references: int = 0
    log_messages: list[str] = field(default_factory=list)

    @property
    def exported_count(self) -> int:
        return len(self.exported_images)
```

### `app/utils/hash_utils.py`

```python
from __future__ import annotations

import hashlib


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()
```

### `app/utils/path_utils.py`

```python
from __future__ import annotations

from pathlib import Path

from app.constants import SUPPORTED_SUFFIX


def ensure_pptx_file(path: Path) -> Path:
    resolved = path.expanduser().resolve()
    if not resolved.exists():
        raise FileNotFoundError(f"文件不存在: {resolved}")
    if not resolved.is_file():
        raise ValueError(f"路径不是文件: {resolved}")
    if resolved.suffix.lower() != SUPPORTED_SUFFIX:
        raise ValueError("仅支持 .pptx 文件，不支持 .ppt")
    return resolved


def default_output_dir(pptx_path: Path) -> Path:
    return pptx_path.with_name(f"{pptx_path.stem}_exported_images")


def build_export_name(slide_index: int, image_index: int, suffix: str) -> str:
    normalized_suffix = suffix if suffix.startswith(".") else f".{suffix}"
    return f"slide{slide_index:03d}_img{image_index:02d}{normalized_suffix.lower()}"
```

### `app/core/pptx_parser.py`

```python
from __future__ import annotations

from dataclasses import dataclass
from pathlib import PurePosixPath
from xml.etree import ElementTree as ET
import posixpath
import zipfile

from app.constants import IMAGE_REL_TYPE_SUFFIX, REL_NS, SLIDES_DIR, SLIDES_RELS_DIR
from app.models import SlideImageReference


@dataclass(slots=True)
class ImageBinary:
    media_path: str
    file_name: str
    data: bytes


class PptxParser:
    def __init__(self, pptx_path: str) -> None:
        self.pptx_path = pptx_path

    def collect_slide_image_references(self) -> list[SlideImageReference]:
        references: list[SlideImageReference] = []
        with zipfile.ZipFile(self.pptx_path, "r") as archive:
            slide_paths = self._list_slide_paths(archive)
            for slide_number, slide_path in enumerate(slide_paths, start=1):
                rel_map = self._load_slide_relationships(archive, slide_path)
                if not rel_map:
                    continue
                slide_xml = archive.read(slide_path)
                relationship_ids = self._extract_relationship_ids(slide_xml)
                seen_in_slide: set[tuple[str, str]] = set()
                image_counter = 0
                for relationship_id in relationship_ids:
                    target = rel_map.get(relationship_id)
                    if target is None:
                        continue
                    dedupe_key = (relationship_id, target)
                    if dedupe_key in seen_in_slide:
                        continue
                    seen_in_slide.add(dedupe_key)
                    image_counter += 1
                    references.append(
                        SlideImageReference(
                            slide_index=slide_number,
                            image_index=image_counter,
                            relationship_id=relationship_id,
                            media_path=target,
                            media_name=PurePosixPath(target).name,
                        )
                    )
        return references

    def read_image_binary(self, media_path: str) -> ImageBinary:
        with zipfile.ZipFile(self.pptx_path, "r") as archive:
            data = archive.read(media_path)
        return ImageBinary(
            media_path=media_path,
            file_name=PurePosixPath(media_path).name,
            data=data,
        )

    def _list_slide_paths(self, archive: zipfile.ZipFile) -> list[str]:
        slide_paths = [
            name
            for name in archive.namelist()
            if name.startswith(f"{SLIDES_DIR}/")
            and name.endswith(".xml")
            and "/_rels/" not in name
        ]
        return sorted(slide_paths, key=self._slide_sort_key)

    def _slide_sort_key(self, slide_path: str) -> int:
        stem = PurePosixPath(slide_path).stem
        digits = "".join(ch for ch in stem if ch.isdigit())
        return int(digits) if digits else 0

    def _load_slide_relationships(
        self, archive: zipfile.ZipFile, slide_path: str
    ) -> dict[str, str]:
        slide_name = PurePosixPath(slide_path).name
        rels_path = f"{SLIDES_RELS_DIR}/{slide_name}.rels"
        if rels_path not in archive.namelist():
            return {}
        root = ET.fromstring(archive.read(rels_path))
        relationships: dict[str, str] = {}
        for relationship in root.findall(f"{{{REL_NS}}}Relationship"):
            rel_type = relationship.attrib.get("Type", "")
            if not rel_type.endswith(IMAGE_REL_TYPE_SUFFIX):
                continue
            rel_id = relationship.attrib.get("Id")
            target = relationship.attrib.get("Target")
            if not rel_id or not target:
                continue
            relationships[rel_id] = self._normalize_target(slide_path, target)
        return relationships

    def _extract_relationship_ids(self, slide_xml: bytes) -> list[str]:
        root = ET.fromstring(slide_xml)
        relationship_ids: list[str] = []
        for element in root.iter():
            for attr_name, attr_value in element.attrib.items():
                if attr_name.endswith("}embed") or attr_name.endswith("}link"):
                    relationship_ids.append(attr_value)
        return relationship_ids

    def _normalize_target(self, slide_path: str, target: str) -> str:
        slide_dir = posixpath.dirname(slide_path)
        normalized = posixpath.normpath(posixpath.join(slide_dir, target))
        return normalized.lstrip("/")
```

### `app/services/export_service.py`

```python
from __future__ import annotations

from pathlib import Path, PurePosixPath
from typing import Callable

from app.core.pptx_parser import PptxParser
from app.models import ExportResult, ExportedImage
from app.utils.hash_utils import sha256_bytes
from app.utils.path_utils import build_export_name, default_output_dir, ensure_pptx_file

LogHandler = Callable[[str], None]


class ExportService:
    def export_images(
        self,
        pptx_path: Path,
        output_dir: Path | None = None,
        log_handler: LogHandler | None = None,
    ) -> ExportResult:
        source_file = ensure_pptx_file(pptx_path)
        target_dir = output_dir or default_output_dir(source_file)
        target_dir.mkdir(parents=True, exist_ok=True)

        parser = PptxParser(str(source_file))
        result = ExportResult(source_file=source_file, output_dir=target_dir)

        def emit(message: str) -> None:
            result.log_messages.append(message)
            if log_handler is not None:
                log_handler(message)

        emit(f"开始解析: {source_file}")
        references = parser.collect_slide_image_references()
        result.total_references = len(references)
        if not references:
            emit("未找到任何被 slide 实际引用的图片。")
            return result

        emit(f"发现图片引用 {len(references)} 处，开始去重导出...")

        seen_hashes: set[str] = set()
        for reference in references:
            binary = parser.read_image_binary(reference.media_path)
            digest = sha256_bytes(binary.data)
            if digest in seen_hashes:
                result.skipped_duplicates += 1
                emit(
                    f"跳过重复图片: slide{reference.slide_index:03d} "
                    f"img{reference.image_index:02d} -> {binary.file_name}"
                )
                continue

            seen_hashes.add(digest)
            suffix = PurePosixPath(binary.file_name).suffix or ".bin"
            export_name = build_export_name(reference.slide_index, reference.image_index, suffix)
            export_path = target_dir / export_name
            export_path.write_bytes(binary.data)

            exported = ExportedImage(
                sha256=digest,
                slide_index=reference.slide_index,
                image_index=reference.image_index,
                source_media_path=reference.media_path,
                exported_path=export_path,
            )
            result.exported_images.append(exported)
            emit(
                f"已导出: slide{reference.slide_index:03d} "
                f"img{reference.image_index:02d} -> {export_name}"
            )

        emit(
            f"完成。导出 {result.exported_count} 张，"
            f"跳过重复 {result.skipped_duplicates} 张。"
        )
        return result
```

### `app/gui/main_window.py`

```python
from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt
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

        row_layout = QHBoxLayout()
        row_layout.addWidget(QLabel("PPTX 文件"))
        row_layout.addWidget(self.file_path_edit, 1)
        row_layout.addWidget(self.browse_button)
        row_layout.addWidget(self.export_button)

        root_layout.addLayout(row_layout)
        root_layout.addWidget(QLabel("日志输出"))
        root_layout.addWidget(self.log_output, 1)

    def _bind_events(self) -> None:
        self.browse_button.clicked.connect(self._choose_file)
        self.export_button.clicked.connect(self._export_images)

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

    def _export_images(self) -> None:
        raw_path = self.file_path_edit.text().strip()
        if not raw_path:
            QMessageBox.warning(self, "提示", "请先选择一个 .pptx 文件。")
            return

        self.export_button.setEnabled(False)
        self.log_output.clear()
        self._append_log("准备开始导出...")

        try:
            result = self._service.export_images(Path(raw_path), log_handler=self._append_log)
        except Exception as exc:
            QMessageBox.critical(self, "导出失败", str(exc))
        else:
            QMessageBox.information(
                self,
                "导出完成",
                (
                    f"导出完成。\n\n"
                    f"导出数量: {result.exported_count}\n"
                    f"重复跳过: {result.skipped_duplicates}\n"
                    f"输出目录: {result.output_dir}"
                ),
            )
        finally:
            self.export_button.setEnabled(True)
```

### `app/main.py`

```python
from __future__ import annotations

import argparse
import sys

def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="导出 PPTX 中被 slide 引用的原始图片")
    parser.add_argument("pptx_path", nargs="?", help="可选：直接传入 .pptx 文件路径")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    from PySide6.QtWidgets import QApplication

    from app.gui.main_window import MainWindow

    app = QApplication(sys.argv)
    window = MainWindow(initial_path=args.pptx_path)
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
```

### `app/cli.py`

```python
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from app.services.export_service import ExportService


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="命令行导出 PPTX 中被 slide 引用的原始图片")
    parser.add_argument("pptx_path", help=".pptx 文件路径")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    service = ExportService()

    try:
        result = service.export_images(
            pptx_path=Path(args.pptx_path),
            log_handler=print,
        )
    except Exception as exc:
        print(f"导出失败: {exc}", file=sys.stderr)
        return 1

    print(
        "导出完成: "
        f"{result.exported_count} 张, "
        f"重复 {result.skipped_duplicates} 张, "
        f"输出目录 {result.output_dir}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
```

### `launcher.py`

```python
from __future__ import annotations

import sys

from app.main import main


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
```

### `launcher_cli.py`

```python
from __future__ import annotations

import sys

from app.cli import main


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
```

### `scripts/install_context_menu.reg`

```reg
Windows Registry Editor Version 5.00

[HKEY_CURRENT_USER\Software\Classes\SystemFileAssociations\.pptx\shell\ExportPptImages]
@="导出PPT图片"
"Icon"="\"C:\\Program Files\\PPTXImageExporter\\PPTXImageExporter.exe\""

[HKEY_CURRENT_USER\Software\Classes\SystemFileAssociations\.pptx\shell\ExportPptImages\command]
@="\"C:\\Program Files\\PPTXImageExporter\\PPTXImageExporter.exe\" \"%1\""
```

### `scripts/remove_context_menu.reg`

```reg
Windows Registry Editor Version 5.00

[-HKEY_CURRENT_USER\Software\Classes\SystemFileAssociations\.pptx\shell\ExportPptImages]
```

## PyInstaller 打包方法

### 1. 安装依赖

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
pip install pyinstaller
```

### 2. 运行开发版

```powershell
python launcher.py
python launcher.py "D:\demo\sample.pptx"
python launcher_cli.py "D:\demo\sample.pptx"
```

### 3. 打包 EXE

```powershell
pyinstaller PPTXImageExporter.spec
pyinstaller PPTXImageExporterCLI.spec
```

生成文件通常位于：

```text
dist\PPTXImageExporter.exe
dist\PPTXImageExporterCLI.exe
```

如果你暂时不想使用 spec，也可以直接命令行打包：

```powershell
pyinstaller --name PPTXImageExporter --windowed --onefile launcher.py
```

## 注册表右键菜单方案

1. 先将打包后的 `PPTXImageExporter.exe` 放到固定路径，例如 `C:\Program Files\PPTXImageExporter\PPTXImageExporter.exe`
2. 按实际安装路径修改 `scripts/install_context_menu.reg` 中的 EXE 路径
3. 双击导入 `install_context_menu.reg`
4. 右键 `.pptx` 文件即可看到“导出PPT图片”
5. 如需卸载，导入 `remove_context_menu.reg`

## 说明

- 仅支持 `.pptx`
- 不依赖 PowerPoint，不使用 COM
- 通过解析 ZIP 包内部结构完成导出
- 只导出 slide 实际引用的图片
- 以 SHA-256 去重
- 导出文件名按首次出现位置命名，例如 `slide001_img01.png`
- 支持 `python launcher_cli.py <pptx路径>` 的无界面导出
```

### `PPTXImageExporter.spec`

```python
# -*- mode: python ; coding: utf-8 -*-

from PyInstaller.utils.hooks import collect_submodules


hiddenimports = collect_submodules("PySide6")


a = Analysis(
    ["launcher.py"],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="PPTXImageExporter",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
```

### `build.bat`

```bat
@echo off
setlocal

if not exist .venv (
    python -m venv .venv
)

call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
pip install -r requirements.txt
pip install pyinstaller
pyinstaller PPTXImageExporter.spec --noconfirm

echo.
echo Build complete: dist\PPTXImageExporter.exe
endlocal
```
