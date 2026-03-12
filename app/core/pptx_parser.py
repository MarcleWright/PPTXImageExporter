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
                seen_targets: set[str] = set()
                image_counter = 0

                for relationship_id in relationship_ids:
                    target = rel_map.get(relationship_id)
                    if target is None or target in seen_targets:
                        continue

                    seen_targets.add(target)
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
