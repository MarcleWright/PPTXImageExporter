from __future__ import annotations

from pathlib import Path, PurePosixPath
from typing import Callable
from xml.etree.ElementTree import ParseError
import zipfile

from app.core.pptx_parser import PptxParser
from app.models import ExportResult, ExportedImage
from app.utils.hash_utils import sha256_bytes
from app.utils.path_utils import (
    build_export_name,
    default_output_dir,
    ensure_pptx_file,
    sequence_number_width,
)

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
        try:
            references = parser.collect_slide_image_references()
        except zipfile.BadZipFile as exc:
            raise ValueError("文件不是有效的 .pptx ZIP 包，无法解析。") from exc
        except ParseError as exc:
            raise ValueError("PPTX 内部 XML 解析失败，文件可能已损坏。") from exc
        except KeyError as exc:
            raise ValueError(f"PPTX 内部缺少必要条目: {exc}") from exc

        result.total_references = len(references)
        if not references:
            emit("未找到任何被 slide 实际引用的图片。")
            return result

        emit(f"发现图片引用 {len(references)} 处，开始去重导出...")
        seen_hashes: set[str] = set()
        total_slides = max((reference.slide_index for reference in references), default=1)
        slide_width = sequence_number_width(total_slides)
        image_counts_by_slide: dict[int, int] = {}
        for reference in references:
            image_counts_by_slide[reference.slide_index] = (
                image_counts_by_slide.get(reference.slide_index, 0) + 1
            )

        for reference in references:
            try:
                binary = parser.read_image_binary(reference.media_path)
            except KeyError as exc:
                emit(f"跳过缺失资源: {reference.media_path}")
                raise ValueError(f"PPTX 中缺少被引用的图片资源: {reference.media_path}") from exc
            digest = sha256_bytes(binary.data)
            if digest in seen_hashes:
                result.skipped_duplicates += 1
                emit(
                    f"跳过重复图片: slide{reference.slide_index:0{slide_width}d} "
                    f"img{reference.image_index:02d} -> {binary.file_name}"
                )
                continue

            seen_hashes.add(digest)
            suffix = PurePosixPath(binary.file_name).suffix or ".bin"
            export_name = build_export_name(
                reference.slide_index,
                reference.image_index,
                suffix,
                total_slides,
                image_counts_by_slide.get(reference.slide_index, 1),
            )
            export_path = target_dir / export_name
            export_path.write_bytes(binary.data)

            result.exported_images.append(
                ExportedImage(
                    sha256=digest,
                    slide_index=reference.slide_index,
                    image_index=reference.image_index,
                    source_media_path=reference.media_path,
                    exported_path=export_path,
                )
            )
            emit(
                f"已导出: slide{reference.slide_index:0{slide_width}d} "
                f"img{reference.image_index:02d} -> {export_name}"
            )

        emit(
            f"完成。导出 {result.exported_count} 张，"
            f"跳过重复 {result.skipped_duplicates} 张。"
        )
        return result
