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
