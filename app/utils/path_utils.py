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


def slide_number_width(total_slides: int) -> int:
    return max(1, len(str(max(1, total_slides))))


def sequence_number_width(total_count: int) -> int:
    return max(1, len(str(max(1, total_count))))


def build_export_name(
    slide_index: int,
    image_index: int,
    suffix: str,
    total_slides: int,
    total_images_in_slide: int,
) -> str:
    normalized_suffix = suffix if suffix.startswith(".") else f".{suffix}"
    slide_width = sequence_number_width(total_slides)
    image_width = sequence_number_width(total_images_in_slide)
    return (
        f"slide{slide_index:0{slide_width}d}_"
        f"img{image_index:0{image_width}d}{normalized_suffix.lower()}"
    )
