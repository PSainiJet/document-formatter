"""Verify section heading detection + flush-left body alignment."""

from __future__ import annotations

import io
import sys

sys.path.insert(0, ".")

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from formatter import FormatMeta, STANDARDS, format_document
from formatter.text_utils import detect_block_role, is_section_heading

SAMPLES = [
    ("Solution Approach and Model Development", "heading2"),
    ("ML Technique", "heading2"),
    ("Model Scoping", "heading2"),
    (
        "To address this, I developed a machine learning-based solution that predicts both price direction.",
        "body",
    ),
    (
        "The solution was built using a combination of machine learning techniques rather than relying on a single model.",
        "body",
    ),
]


def main() -> None:
    for text, expected in SAMPLES:
        if expected == "heading2":
            assert is_section_heading(text), text
        else:
            assert not is_section_heading(text), text
        assert detect_block_role(text) == expected, (text, detect_block_role(text))

    doc = Document()
    for text, _ in SAMPLES:
        doc.add_paragraph(text)
    buf = io.BytesIO()
    doc.save(buf)

    result, _, _ = format_document(
        "sample.docx",
        buf.getvalue(),
        STANDARDS["college_project"],
        FormatMeta(project_title="Demo", college_name="College", include_cover=False),
    )
    out = Document(io.BytesIO(result))
    paras = [p for p in out.paragraphs if p.text.strip()]

    # Heading then body must share the same left edge (0 indent)
    h = next(p for p in paras if p.text.startswith("Solution Approach"))
    b = next(p for p in paras if p.text.startswith("To address this"))
    assert h.alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert b.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert (h.paragraph_format.first_line_indent or 0) == 0
    assert (b.paragraph_format.first_line_indent or 0) == 0
    assert (h.paragraph_format.left_indent or 0) == 0
    assert (b.paragraph_format.left_indent or 0) == 0
    assert h.runs[0].font.bold is True
    assert h.runs[0].font.size == Pt(14)

    ml = next(p for p in paras if p.text.strip() == "ML Technique")
    assert ml.alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert ml.runs[0].font.bold is True

    print("HEADING + ALIGNMENT OK")


if __name__ == "__main__":
    main()
