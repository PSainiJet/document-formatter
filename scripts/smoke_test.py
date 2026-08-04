"""Verify content preservation: text + images survive formatting intact."""

from __future__ import annotations

import io
import sys

sys.path.insert(0, ".")

from PIL import Image
from docx import Document
from docx.shared import Inches, Pt

from formatter import FormatMeta, STANDARDS, format_document


UNIQUE_SENTENCE = (
    "UNIQUE_MARKER_42: The café uses µ-controllers — with “quotes” and an em—dash…"
)


def build_complex_docx() -> bytes:
    doc = Document()
    doc.add_heading("1. Introduction", level=1)
    doc.add_paragraph(UNIQUE_SENTENCE)
    doc.add_paragraph("2.1 Nested section heading that must stay exact")

    img = Image.new("RGB", (1600, 900), color=(20, 90, 140))
    img_buf = io.BytesIO()
    img.save(img_buf, format="PNG")
    img_buf.seek(0)

    # Image-only paragraph
    p_img = doc.add_paragraph()
    p_img.add_run().add_picture(img_buf, width=Inches(7.5))

    doc.add_paragraph("Figure 1: Architecture overview for UNIQUE_MARKER_42")

    # Mixed: text then another image in following para
    doc.add_paragraph("See the diagram above for UNIQUE_MARKER_42 details.")

    img2 = Image.new("RGB", (400, 300), color=(180, 60, 40))
    buf2 = io.BytesIO()
    img2.save(buf2, format="PNG")
    buf2.seek(0)
    p2 = doc.add_paragraph("Inline note: ")
    p2.add_run().add_picture(buf2, width=Inches(2))
    p2.add_run(" end of mixed paragraph UNIQUE_MARKER_42.")

    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Col A"
    table.cell(0, 1).text = "Col B"
    table.cell(1, 0).text = "UNIQUE_MARKER_42 cell"
    table.cell(1, 1).text = "Value 99"

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def body_text(document: Document) -> str:
    parts = [p.text for p in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return "\n".join(parts)


def main() -> None:
    raw = build_complex_docx()
    src = Document(io.BytesIO(raw))
    src_text = body_text(src)
    src_markers = src_text.count("UNIQUE_MARKER_42")
    src_shapes = len(list(src.inline_shapes))
    assert src_markers >= 4, src_markers
    assert src_shapes >= 2, src_shapes

    meta = FormatMeta(
        project_title="Preservation Test",
        college_name="Test College",
        student_name="Tester",
        include_cover=True,
    )
    result, name, stats = format_document(
        "complex.docx", raw, STANDARDS["college_project"], meta
    )
    formatted = Document(io.BytesIO(result))
    out_text = body_text(formatted)
    out_markers = out_text.count("UNIQUE_MARKER_42")
    out_shapes = len(list(formatted.inline_shapes))

    assert UNIQUE_SENTENCE in out_text, "Exact sentence missing after format"
    assert out_markers == src_markers, f"markers {src_markers} → {out_markers}"
    assert out_shapes == src_shapes, f"images {src_shapes} → {out_shapes}"
    assert "1. Introduction" in out_text  # not uppercased away
    assert "UNIQUE_MARKER_42 cell" in out_text
    assert stats.chars_preserved > 0

    # Image scaled
    widths = [s.width.inches for s in formatted.inline_shapes]
    assert max(widths) <= 5.6, widths

    print("PRESERVATION OK")
    print(f"  markers={out_markers} images={out_shapes} stats={stats}")
    print(f"  max_image_width={max(widths):.2f}in file={name}")


if __name__ == "__main__":
    main()
