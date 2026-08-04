"""Tests for multilevel list detection and layout."""

from __future__ import annotations

import io
import sys

sys.path.insert(0, ".")

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches

from formatter import FormatMeta, STANDARDS, format_document
from formatter.text_utils import detect_list_info, looks_like_list_continuation


def main() -> None:
    samples = [
        ("a.\tModel Testing Techniques:", 0, True),
        ("\tUsed walk-forward validation instead of random split", 1, True),
        ("•\tChecked performance using:", 1, True),
        ("o\tMean Squared Error (price accuracy)", 2, True),
        ("o\tDirectional Accuracy (up/down prediction)", 2, True),
        ("•\tTrain: Jan–Jun → Test: July", 1, True),
        ("Model Deployment", None, False),
    ]
    for text, level, is_list in samples:
        info = detect_list_info(text)
        assert info.is_list is is_list, (text, info)
        if is_list:
            assert info.level == level, (text, info.level, level)

    assert looks_like_list_continuation("Trained on past data, tested on future data")
    assert not looks_like_list_continuation("Example (simple)")

    doc = Document()
    doc.add_paragraph("Model Deployment")
    doc.add_paragraph("a.\tModel Testing Techniques:")
    doc.add_paragraph("\tUsed walk-forward validation instead of random split")
    doc.add_paragraph("Trained on past data, tested on future data")
    doc.add_paragraph("•\tChecked performance using:")
    doc.add_paragraph("o\tMean Squared Error (price accuracy)")
    doc.add_paragraph("o\tDirectional Accuracy (up/down prediction)")
    doc.add_paragraph("Example (simple)")
    doc.add_paragraph("•\tTrain: Jan–Jun → Test: July")
    # Image + text gap fixture
    from PIL import Image

    img = Image.new("RGB", (400, 200), color=(30, 90, 140))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    doc.add_paragraph("Before figure text about architecture.")
    p_img = doc.add_paragraph()
    p_img.add_run().add_picture(buf, width=Inches(4))
    doc.add_paragraph("Figure 1: Architecture overview")
    doc.add_paragraph("After figure continuing discussion of the system.")

    raw = io.BytesIO()
    doc.save(raw)
    result, _, _ = format_document(
        "lists.docx",
        raw.getvalue(),
        STANDARDS["college_project"],
        FormatMeta(project_title="Lists", college_name="College", include_cover=False),
    )
    out = Document(io.BytesIO(result))
    paras = [p for p in out.paragraphs if p.text.strip() or True]

    by_text = {p.text.strip(): p for p in out.paragraphs if p.text.strip()}
    a_item = by_text["a.\tModel Testing Techniques:".replace("\t", "\t")]
    # Tabs may normalize — find by startswith
    a_item = next(p for p in out.paragraphs if p.text.strip().startswith("a."))
    hollow = next(p for p in out.paragraphs if "Mean Squared" in p.text)
    cont = next(p for p in out.paragraphs if p.text.strip().startswith("Trained on past"))
    assert a_item.alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert (a_item.paragraph_format.left_indent or 0) > 0
    assert (hollow.paragraph_format.left_indent or 0) > (a_item.paragraph_format.left_indent or 0)
    assert (cont.paragraph_format.left_indent or 0) > 0
    # Glyph normalized (Word PUA  → •)
    arrow = next(p for p in out.paragraphs if "walk-forward" in p.text)
    assert "\uf0d8" not in arrow.text and "" not in arrow.text
    assert "\u2022" in arrow.text or "•" in arrow.text
    print("normalized bullet line:", repr(arrow.text[:40]))

    # Image spacing tight
    img_para = next(p for p in out.paragraphs if not p.text.strip() and p._element.xml.find("drawing") != -1)
    # find by inline shapes parent — fallback scan
    for p in out.paragraphs:
        if "w:drawing" in p._element.xml and not p.text.strip():
            assert (p.paragraph_format.space_after.pt or 0) <= 4
            break

    caption = next(p for p in out.paragraphs if p.text.startswith("Figure 1"))
    assert (caption.paragraph_format.space_before.pt or 0) <= 4

    print("LIST + IMAGE SPACING OK")


if __name__ == "__main__":
    main()
