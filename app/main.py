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
