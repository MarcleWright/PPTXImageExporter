from __future__ import annotations

import zipfile
from pathlib import Path, PurePosixPath
from typing import Callable
from xml.etree.ElementTree import ParseError

from app.core.pptx_parser import PptxParser
from app.models import ExportResult, ExportedMedia
from app.utils.hash_utils import sha256_bytes
from app.utils.image_utils import get_image_size
from app.utils.path_utils import (
    build_export_name,
    default_output_dir,
    ensure_pptx_file,
    sequence_number_width,
)

LogHandler = Callable[[str], None]


class ExportService:
    def export_media(
        self,
        pptx_path: Path,
        output_dir: Path | None = None,
        media_kind: str | None = None,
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
        try:
            references = parser.collect_slide_media_references()
        except zipfile.BadZipFile as exc:
            raise ValueError("文件不是有效的 .pptx ZIP 包，无法解析。") from exc
        except ParseError as exc:
            raise ValueError("PPTX 内部 XML 解析失败，文件可能已损坏。") from exc
        except KeyError as exc:
            raise ValueError(f"PPTX 内部缺少必要条目: {exc}") from exc

        if media_kind is not None:
            references = [item for item in references if item.media_kind == media_kind]

        result.total_references = len(references)
        if not references:
            kind_text = self._kind_label(media_kind) if media_kind else "媒体"
            emit(f"未找到任何被 slide 实际引用的{kind_text}。")
            return result

        emit(f"发现媒体引用 {len(references)} 处，开始去重导出...")
        seen_hashes: set[str] = set()
        total_slides = max((reference.slide_index for reference in references), default=1)
        slide_width = sequence_number_width(total_slides)
        media_counts_by_slide_and_kind: dict[tuple[int, str], int] = {}
        for reference in references:
            key = (reference.slide_index, reference.media_kind)
            media_counts_by_slide_and_kind[key] = (
                media_counts_by_slide_and_kind.get(key, 0) + 1
            )

        for reference in references:
            try:
                binary = parser.read_media_binary(reference.media_path)
            except KeyError as exc:
                result.skipped_invalid_references += 1
                emit(f"跳过无效资源引用: {reference.media_path}")
                continue

            if self._should_skip_preview_image(reference.media_kind, reference.media_name, binary.data):
                result.skipped_preview_images += 1
                emit(f"跳过疑似预览图: {reference.media_name}")
                continue

            digest = sha256_bytes(binary.data)
            if digest in seen_hashes:
                result.skipped_duplicates += 1
                emit(
                    f"跳过重复{self._kind_label(reference.media_kind)}: "
                    f"slide{reference.slide_index:0{slide_width}d} "
                    f"{self._media_prefix(reference.media_kind)}{reference.media_index} "
                    f"-> {binary.file_name}"
                )
                continue

            seen_hashes.add(digest)
            suffix = PurePosixPath(binary.file_name).suffix or ".bin"
            export_name = build_export_name(
                reference.slide_index,
                reference.media_index,
                suffix,
                total_slides,
                media_counts_by_slide_and_kind.get(
                    (reference.slide_index, reference.media_kind),
                    1,
                ),
                self._media_prefix(reference.media_kind),
            )
            export_subdir = target_dir / self._media_folder_name(reference.media_kind)
            export_subdir.mkdir(parents=True, exist_ok=True)
            export_path = export_subdir / export_name
            export_path.write_bytes(binary.data)

            result.exported_media.append(
                ExportedMedia(
                    sha256=digest,
                    slide_index=reference.slide_index,
                    media_index=reference.media_index,
                    media_kind=reference.media_kind,
                    source_media_path=reference.media_path,
                    exported_path=export_path,
                )
            )
            emit(
                f"已导出{self._kind_label(reference.media_kind)}: "
                f"slide{reference.slide_index:0{slide_width}d} "
                f"{self._media_prefix(reference.media_kind)}{reference.media_index} "
                f"-> {export_name}"
            )

        emit(
            f"完成。导出图片 {len(result.exported_images)} 个，"
            f"视频 {len(result.exported_videos)} 个，"
            f"音频 {len(result.exported_audio)} 个，"
            f"跳过重复 {result.skipped_duplicates} 个，"
            f"无效引用 {result.skipped_invalid_references} 个，"
            f"预览图 {result.skipped_preview_images} 个。"
        )
        return result

    def export_images(
        self,
        pptx_path: Path,
        output_dir: Path | None = None,
        log_handler: LogHandler | None = None,
    ) -> ExportResult:
        return self.export_media(pptx_path, output_dir=output_dir, log_handler=log_handler)

    def _media_prefix(self, media_kind: str) -> str:
        if media_kind == "image":
            return "img"
        if media_kind == "video":
            return "vid"
        return "aud"

    def _kind_label(self, media_kind: str | None) -> str:
        if media_kind == "image":
            return "图片"
        if media_kind == "video":
            return "视频"
        if media_kind == "audio":
            return "音频"
        return "媒体"

    def _media_folder_name(self, media_kind: str) -> str:
        if media_kind == "image":
            return "images"
        if media_kind == "video":
            return "videos"
        return "audio"

    def _should_skip_preview_image(self, media_kind: str, media_name: str, data: bytes) -> bool:
        if media_kind != "image":
            return False

        normalized_name = media_name.lower()
        preview_markers = ("thumbnail", "thumb", "preview", "poster", "posterframe")
        if not any(marker in normalized_name for marker in preview_markers):
            return False

        image_size = get_image_size(data)
        if image_size is None:
            return False

        width, height = image_size
        return max(width, height) <= 512 or (width * height) <= 262144
