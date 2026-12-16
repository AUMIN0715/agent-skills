#!/usr/bin/env python3
"""Basic content QA for a PPTX deck."""

from __future__ import annotations

import argparse
import re
from pathlib import Path

from pptx import Presentation


PLACEHOLDERS = (
    "XXXX",
    "Lorem",
    "TODO",
    "占位符",
    "待填写",
    "undefined",
    "{{",
    "}}",
)


def iter_text(slide):
    for shape in slide.shapes:
        if shape.has_text_frame:
            text = shape.text_frame.text.strip()
            if text:
                yield text
        if shape.has_table:
            for row in shape.table.rows:
                yield " | ".join(cell.text.strip() for cell in row.cells)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--min-slides", type=int, default=1)
    parser.add_argument("--max-slides", type=int, default=60)
    parser.add_argument("--dump", type=Path, default=None)
    parser.add_argument("--verbose", action="store_true")
    args = parser.parse_args()

    if not args.pptx.exists():
        print(f"ERROR missing file: {args.pptx}")
        return 2

    prs = Presentation(args.pptx)
    slides = list(prs.slides)
    print(f"file={args.pptx}")
    print(f"slides={len(slides)} size={args.pptx.stat().st_size}")
    print(f"canvas={prs.slide_width / 914400:.3f}x{prs.slide_height / 914400:.3f} in")

    problems: list[str] = []
    if not (args.min_slides <= len(slides) <= args.max_slides):
        problems.append(
            f"slide count {len(slides)} outside {args.min_slides}-{args.max_slides}"
        )

    dump_lines: list[str] = []
    for index, slide in enumerate(slides, 1):
        texts = list(iter_text(slide))
        joined = "\n".join(texts)
        dump_lines.append(f"\n=== Slide {index} ===")
        dump_lines.extend(texts)

        if not joined.strip():
            problems.append(f"slide {index}: no text")
        for word in PLACEHOLDERS:
            if re.search(re.escape(word), joined, flags=re.IGNORECASE):
                problems.append(f"slide {index}: placeholder {word!r}")

        if args.verbose:
            preview = joined.replace("\n", " / ")[:180]
            print(f"{index:02d}: {preview}")

    if args.dump:
        args.dump.parent.mkdir(parents=True, exist_ok=True)
        args.dump.write_text("\n".join(dump_lines), encoding="utf-8")
        print(f"dump={args.dump}")

    if problems:
        print("PROBLEMS")
        for problem in problems:
            print(f"- {problem}")
        return 1

    print("OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
