#!/usr/bin/env python3
"""Convert PowerPoint files to Markdown with exported images.

This script expects python-pptx and Pillow to be installed. It walks through each
slide, captures text content (including nested bullet levels), exports images to
an adjacent folder, and emits a Markdown document referencing the saved media.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import List

try:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.enum.dml import MSO_FILL
    from pptx.oxml.ns import qn
except ImportError as exc:  # pragma: no cover - raise a friendly message
    raise SystemExit(
        "Missing dependency: python-pptx. Install with `pip install python-pptx Pillow`."
    ) from exc


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Convert PPTX to Markdown")
    parser.add_argument("--input", required=True, help="Path to the input .pptx file")
    parser.add_argument(
        "--output",
        required=True,
        help="Path to the output Markdown file (will be overwritten if it exists)",
    )
    parser.add_argument(
        "--image-dir-name",
        default=None,
        help="Optional name of the image directory relative to the Markdown file. "
        "Defaults to '<markdown_name>_images'.",
    )
    return parser.parse_args()


def ensure_output_paths(markdown_path: Path, image_dir_name: str | None) -> tuple[Path, Path]:
    markdown_path.parent.mkdir(parents=True, exist_ok=True)
    relative_dir = Path(image_dir_name) if image_dir_name else Path(f"{markdown_path.stem}_images")
    image_dir = markdown_path.parent / relative_dir
    image_dir.mkdir(parents=True, exist_ok=True)
    return image_dir, relative_dir


def sanitize_text(text: str) -> str:
    return text.replace("\r", " ").replace("\n", " ").strip()


def extract_text_from_shape(shape) -> List[str]:
    if not shape.has_text_frame:
        return []
    lines: List[str] = []
    for paragraph in shape.text_frame.paragraphs:
        text = sanitize_text("".join(run.text for run in paragraph.runs))
        if not text:
            continue
        indent = "  " * getattr(paragraph, "level", 0)
        lines.append(f"{indent}- {text}")
    return lines


def extract_table(shape) -> List[str]:
    if not shape.has_table:
        return []
    table = shape.table
    rows = []
    for row in table.rows:
        cells = [sanitize_text(cell.text) for cell in row.cells]
        rows.append(" | ".join(cells))
    if not rows:
        return []
    column_count = len(table.columns)
    divider = " | ".join(["---"] * max(1, column_count))
    return [rows[0], divider, *rows[1:]]


def export_image(
    shape, image_dir: Path, relative_dir: Path, slide_index: int, image_index: int
) -> str:
    image = shape.image
    extension = image.ext or image.content_type.split("/")[-1]
    filename = f"slide{slide_index:02d}_image{image_index:02d}.{extension}"
    image_path = image_dir / filename
    with image_path.open("wb") as f:
        f.write(image.blob)
    return (relative_dir / filename).as_posix()


def export_fill_image(fill, image_dir: Path, relative_dir: Path, slide_index: int, image_index: int) -> str | None:
    if not fill:
        return None
    try:
        if getattr(fill, "type", None) == MSO_FILL.PICTURE and getattr(fill, "picture", None):
            image = fill.picture.image
            extension = image.ext or image.content_type.split("/")[-1]
            filename = f"slide{slide_index:02d}_image{image_index:02d}.{extension}"
            image_path = image_dir / filename
            with image_path.open("wb") as f:
                f.write(image.blob)
            return (relative_dir / filename).as_posix()
    except Exception:
        return None
    return None


def export_any_blip_image(shape, image_dir: Path, relative_dir: Path, slide_index: int, image_index: int) -> str | None:
    """Fallback: extract image via underlying a:blip r:embed relationship from the shape XML."""
    try:
        el = getattr(shape, "_element", None)
        if el is None:
            return None
        # Look for any a:blip descendant
        blips = el.xpath('.//a:blip', namespaces={
            'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
            'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        })
        if not blips:
            return None
        blip = blips[0]
        r_embed = blip.get(qn('r:embed'))
        if not r_embed:
            return None
        part = shape.part.related_part(r_embed)
        blob = getattr(part, 'blob', None)
        if not blob:
            return None
        content_type = getattr(part, 'content_type', None) or ''
        extension = content_type.split('/')[-1] if '/' in content_type else 'png'
        filename = f"slide{slide_index:02d}_image{image_index:02d}.{extension}"
        image_path = image_dir / filename
        with image_path.open("wb") as f:
            f.write(blob)
        return (relative_dir / filename).as_posix()
    except Exception:
        return None


def iter_shapes_recursive(container):
    for shape in container:
        yield shape
        # Group shapes contain a .shapes collection
        inner = getattr(shape, "shapes", None)
        if inner is not None:
            yield from iter_shapes_recursive(inner)


def slide_to_markdown(slide, slide_index: int, image_dir: Path, relative_dir: Path) -> List[str]:
    lines: List[str] = []
    title = ""
    if slide.shapes.title:
        title = sanitize_text(slide.shapes.title.text or "")
    header = f"## Slide {slide_index}"
    if title:
        header += f": {title}"
    lines.append(header)

    image_count = 0
    processed_title_shape_id = slide.shapes.title.shape_id if slide.shapes.title else None

    # Export slide background image if present
    bg_fill = getattr(slide, "background", None)
    if bg_fill and getattr(bg_fill, "fill", None):
        maybe_path = export_fill_image(bg_fill.fill, image_dir, relative_dir, slide_index, image_count + 1)
        if maybe_path:
            image_count += 1
            lines.append(f"![Slide {slide_index} background]({maybe_path})")

    for shape in iter_shapes_recursive(slide.shapes):
        if processed_title_shape_id and shape.shape_id == processed_title_shape_id:
            continue

        # Direct picture or any shape exposing an image
        if getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE or hasattr(shape, "image"):
            image_count += 1
            relative_path = export_image(shape, image_dir, relative_dir, slide_index, image_count)
            alt_text = sanitize_text(getattr(shape, "name", "")) or f"Slide {slide_index} image {image_count}"
            lines.append(f"![{alt_text}]({relative_path})")
            print(f"Extracted image (direct) on slide {slide_index}: {relative_path}")
            continue

        # Shapes with picture fill (e.g., backgrounds in shapes, filled rectangles)
        fill = getattr(shape, "fill", None)
        if fill is not None:
            maybe_path = export_fill_image(fill, image_dir, relative_dir, slide_index, image_count + 1)
            if maybe_path:
                image_count += 1
                alt_text = sanitize_text(getattr(shape, "name", "")) or f"Slide {slide_index} image {image_count}"
                lines.append(f"![{alt_text}]({maybe_path})")
                print(f"Extracted image (fill) on slide {slide_index}: {maybe_path}")
                continue

        # Fallback: any blip-based image (covers picture placeholders and other embedded images)
        maybe_path = export_any_blip_image(shape, image_dir, relative_dir, slide_index, image_count + 1)
        if maybe_path:
            image_count += 1
            alt_text = sanitize_text(getattr(shape, "name", "")) or f"Slide {slide_index} image {image_count}"
            lines.append(f"![{alt_text}]({maybe_path})")
            print(f"Extracted image (blip) on slide {slide_index}: {maybe_path}")
            continue

        text_lines = extract_text_from_shape(shape)
        if text_lines:
            lines.extend(text_lines)
            continue

        table_lines = extract_table(shape)
        if table_lines:
            lines.extend(table_lines)

    lines.append("")
    return lines


def convert_pptx_to_markdown(
    input_path: Path, output_path: Path, image_dir: Path, relative_dir: Path
) -> None:
    prs = Presentation(str(input_path))
    markdown_lines: List[str] = [f"# {output_path.stem}", ""]
    for index, slide in enumerate(prs.slides, start=1):
        markdown_lines.extend(slide_to_markdown(slide, index, image_dir, relative_dir))
    output_path.write_text("\n".join(markdown_lines), encoding="utf-8")


def main() -> int:
    args = parse_args()

    input_path = Path(args.input).expanduser().resolve()
    output_path = Path(args.output).expanduser().resolve()

    if not input_path.exists():
        print(f"Input file not found: {input_path}", file=sys.stderr)
        return 1

    image_dir, relative_dir = ensure_output_paths(output_path, args.image_dir_name)

    convert_pptx_to_markdown(input_path, output_path, image_dir, relative_dir)
    print(f"Markdown written to {output_path}")
    print(f"Images saved to {image_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

