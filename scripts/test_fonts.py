"""Verify unified font + hierarchy sizes + list/justify layout."""

from __future__ import annotations

import io
import sys
import zipfile

sys.path.insert(0, ".")

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

from formatter import FormatMeta, STANDARDS, format_document


def build_mixed_font_docx() -> bytes:
    doc = Document()
    t = doc.add_paragraph("Project Title Here")
    t.style = doc.styles["Title"]
    for r in t.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(28)

    s = doc.add_paragraph("A short subtitle line")
    s.style = doc.styles["Subtitle"]
    for r in s.runs:
        r.font.name = "Cambria"

    h1 = doc.add_heading("1. Introduction", level=1)
    for r in h1.runs:
        r.font.name = "Calibri Light"

    h2 = doc.add_heading("1.1 Objectives", level=2)
    for r in h2.runs:
        r.font.name = "Arial"

    body = doc.add_paragraph(
        "This body paragraph should become Times New Roman 12pt and justified "
        "so both the left and right edges align cleanly across the page."
    )
    for r in body.runs:
        r.font.name = "Calibri"

    doc.add_paragraph("First bullet point about the system", style="List Bullet")
    doc.add_paragraph("Second numbered-style item", style="List Number")
    doc.add_paragraph("• Plain bullet fallback that looks like a list item")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def fonts_in_docx(data: bytes) -> set[str]:
    names: set[str] = set()
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        for name in zf.namelist():
            if not (name.startswith("word/") and name.endswith(".xml")):
                continue
            if name.endswith("numbering.xml"):
                continue  # bullets may legitimately use Symbol
            xml = zf.read(name).decode("utf-8", errors="ignore")
            import re

            for m in re.finditer(r'(?:w:)?ascii="([^"]+)"', xml):
                names.add(m.group(1))
            if re.search(r'(?:w:)?asciiTheme="', xml) or re.search(r'(?:w:)?hAnsiTheme="', xml):
                names.add("__THEME_PRESENT__")
    return names


def main() -> None:
    raw = build_mixed_font_docx()
    result, _, stats = format_document(
        "mixed.docx",
        raw,
        STANDARDS["college_project"],
        FormatMeta(project_title="Font Test", college_name="College", include_cover=False),
    )

    fonts = fonts_in_docx(result)
    # Allow only Times New Roman (and maybe empty) — no Calibri/Cambria/theme
    bad = {f for f in fonts if f not in {"Times New Roman", "__THEME_PRESENT__"} and f}
    assert "__THEME_PRESENT__" not in fonts, f"Theme fonts remain: {fonts}"
    assert not bad, f"Non-report fonts remain: {bad}"

    doc = Document(io.BytesIO(result))
    roles_seen = []
    for p in doc.paragraphs:
        if not p.text.strip():
            continue
        # All runs Times New Roman
        for r in p.runs:
            if r.text.strip():
                assert r.font.name == "Times New Roman", (p.text[:40], r.font.name)
        if p.text.startswith("Project Title"):
            assert p.alignment == WD_ALIGN_PARAGRAPH.CENTER
            assert p.runs[0].font.size == Pt(18)
            roles_seen.append("title")
        elif p.text.startswith("A short subtitle"):
            # Subtitle style maps to section heading → left, H2 size
            assert p.alignment == WD_ALIGN_PARAGRAPH.LEFT
            assert p.runs[0].font.size == Pt(14)
            roles_seen.append("subtitle")
        elif p.text.startswith("1. Introduction"):
            assert p.alignment == WD_ALIGN_PARAGRAPH.LEFT
            assert p.runs[0].font.size == Pt(16)
            roles_seen.append("h1")
        elif p.text.startswith("1.1"):
            assert p.runs[0].font.size == Pt(14)
            roles_seen.append("h2")
        elif "justified" in p.text:
            assert p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
            assert p.runs[0].font.size == Pt(12)
            roles_seen.append("body")
        elif "bullet" in p.text.lower() or "numbered" in p.text.lower() or p.text.startswith("•"):
            assert p.alignment == WD_ALIGN_PARAGRAPH.LEFT
            roles_seen.append("list")

    assert "title" in roles_seen and "h1" in roles_seen and "body" in roles_seen
    print("FONT + HIERARCHY OK", roles_seen, stats)


if __name__ == "__main__":
    main()
