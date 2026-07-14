from __future__ import annotations

import argparse
import json
from pathlib import Path

from .engine import compare_word_documents


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="word-diff",
        description="Compare two DOCX documents and return page-coordinate JSON.",
    )
    parser.add_argument("left_path")
    parser.add_argument("right_path")
    parser.add_argument("--output-dir")
    parser.add_argument("--renderer", choices=["auto", "word", "libreoffice"], default="auto")
    parser.add_argument("--dpi", type=int, default=160)
    parser.add_argument("--include-same", action="store_true")
    parser.add_argument("--no-page-images", action="store_true")
    parser.add_argument("--ocr", action="store_true", help="OCR image-only text with Tesseract")
    parser.add_argument("--ocr-languages", default="eng", help="For example: chi_sim+eng")
    parser.add_argument("--print-json", action="store_true")
    return parser


def main() -> int:
    args = build_parser().parse_args()
    result = compare_word_documents(
        args.left_path,
        args.right_path,
        output_dir=args.output_dir,
        renderer=args.renderer,
        render_dpi=args.dpi,
        render_pages=not args.no_page_images,
        include_same=args.include_same,
        ocr_enabled=args.ocr,
        ocr_languages=args.ocr_languages,
    )
    if args.print_json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(result["resultPath"])
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
