from __future__ import annotations

import argparse
import sys
from pathlib import Path

from app.services.export_service import ExportService

MEDIA_KIND_CHOICES = ("all", "image", "video", "audio")


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="命令行导出 PPTX 中被 slide 引用的原始图片、视频和音频")
    parser.add_argument("pptx_path", help=".pptx 文件路径")
    parser.add_argument(
        "--kind",
        choices=MEDIA_KIND_CHOICES,
        default="all",
        help="导出品类：all / image / video / audio",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    service = ExportService()

    try:
        result = service.export_media(
            pptx_path=Path(args.pptx_path),
            media_kind=None if args.kind == "all" else args.kind,
            log_handler=print,
        )
    except Exception as exc:
        print(f"导出失败: {exc}", file=sys.stderr)
        return 1

    print(
        "导出完成: "
        f"图片 {len(result.exported_images)} 个, "
        f"视频 {len(result.exported_videos)} 个, "
        f"音频 {len(result.exported_audio)} 个, "
        f"重复 {result.skipped_duplicates} 个, "
        f"输出目录 {result.output_dir}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
