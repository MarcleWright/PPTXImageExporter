from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path


@dataclass(slots=True)
class SlideMediaReference:
    slide_index: int
    media_index: int
    relationship_id: str
    media_path: str
    media_name: str
    media_kind: str


@dataclass(slots=True)
class ExportedMedia:
    sha256: str
    slide_index: int
    media_index: int
    media_kind: str
    source_media_path: str
    exported_path: Path


@dataclass(slots=True)
class ExportResult:
    source_file: Path
    output_dir: Path
    exported_media: list[ExportedMedia] = field(default_factory=list)
    skipped_duplicates: int = 0
    skipped_invalid_references: int = 0
    skipped_preview_images: int = 0
    total_references: int = 0
    log_messages: list[str] = field(default_factory=list)

    @property
    def exported_count(self) -> int:
        return len(self.exported_media)

    @property
    def exported_images(self) -> list[ExportedMedia]:
        return [item for item in self.exported_media if item.media_kind == "image"]

    @property
    def exported_videos(self) -> list[ExportedMedia]:
        return [item for item in self.exported_media if item.media_kind == "video"]

    @property
    def exported_audio(self) -> list[ExportedMedia]:
        return [item for item in self.exported_media if item.media_kind == "audio"]
