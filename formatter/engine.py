"""Core engine: format documents in place — one font, hierarchy sizes, justified body."""

from __future__ import annotations

import io
import re
from dataclasses import dataclass
from typing import BinaryIO, Callable

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from docx.text.paragraph import Paragraph

from formatter.standards import ReportStandard, content_width_inches
from formatter.text_utils import (
    detect_block_role,
    detect_list_info,
    light_normalize,
    looks_like_list_continuation,
    split_plain_text_blocks,
    _BULLET_NORMALIZE,
)


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_THEME_FONT_ATTRS = (
    qn("w:asciiTheme"),
    qn("w:hAnsiTheme"),
    qn("w:eastAsiaTheme"),
    qn("w:cstheme"),
)

ProgressCallback = Callable[[float, str], None]


def _report(progress: ProgressCallback | None, value: float, message: str) -> None:
    if progress is not None:
        progress(max(0.0, min(1.0, value)), message)


@dataclass
class FormatMeta:
    project_title: str = "Project Report"
    college_name: str = ""
    student_name: str = ""
    department: str = ""
    academic_year: str = ""
    include_cover: bool = True


@dataclass
class FormatStats:
    paragraphs_styled: int = 0
    images_scaled: int = 0
    tables_styled: int = 0
    chars_preserved: int = 0


def _force_rfonts(rFonts, font_name: str) -> None:
    """Set concrete font and strip theme fonts (Calibri/Cambria sources)."""
    for attr in _THEME_FONT_ATTRS:
        if attr in rFonts.attrib:
            del rFonts.attrib[attr]
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)


def _apply_run_typography(
    r_element,
    font_name: str,
    size_pt: float,
    *,
    force_bold: bool | None = None,
    force_italic: bool | None = None,
) -> None:
    """Style a raw w:r without touching text or drawings."""
    rPr = r_element.get_or_add_rPr()

    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    _force_rfonts(rFonts, font_name)

    for tag in ("w:sz", "w:szCs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set(qn("w:val"), str(int(round(size_pt * 2))))

    if force_bold is True:
        if rPr.find(qn("w:b")) is None:
            rPr.append(OxmlElement("w:b"))
        if rPr.find(qn("w:bCs")) is None:
            rPr.append(OxmlElement("w:bCs"))
    elif force_bold is False:
        for tag in ("w:b", "w:bCs"):
            el = rPr.find(qn(tag))
            if el is not None:
                rPr.remove(el)

    if force_italic is True:
        if rPr.find(qn("w:i")) is None:
            rPr.append(OxmlElement("w:i"))
        if rPr.find(qn("w:iCs")) is None:
            rPr.append(OxmlElement("w:iCs"))
    elif force_italic is False:
        for tag in ("w:i", "w:iCs"):
            el = rPr.find(qn(tag))
            if el is not None:
                rPr.remove(el)


def _set_style_typeface_and_size(style, font_name: str, size_pt: float, *, bold: bool | None = None, italic: bool | None = None) -> None:
    """Update a python-docx style's typeface/size and strip theme fonts on its XML."""
    try:
        style.font.name = font_name
        style.font.size = Pt(size_pt)
        if bold is not None:
            style.font.bold = bold
        if italic is not None:
            style.font.italic = italic
    except Exception:
        pass

    # Styles store rPr under style element — force concrete fonts there too
    try:
        rPr = style.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        _force_rfonts(rFonts, font_name)
        for tag in ("w:sz", "w:szCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            el.set(qn("w:val"), str(int(round(size_pt * 2))))
    except Exception:
        pass


def _unify_document_styles(document: Document, standard: ReportStandard) -> None:
    """
    Make every built-in style use the single report font + hierarchy sizes.
    Also rewrite docDefaults so new/unstyled text cannot fall back to Calibri.
    """
    font = standard.body_font
    mapping = {
        "Normal": (standard.body_size_pt, False, False),
        "Body Text": (standard.body_size_pt, False, False),
        "Title": (standard.title_size_pt, True, False),
        "Subtitle": (standard.subtitle_size_pt, False, True),
        "Heading 1": (standard.heading1_size_pt, True, False),
        "Heading 2": (standard.heading2_size_pt, True, False),
        "Heading 3": (standard.heading3_size_pt, True, True),
        "Heading 4": (standard.heading3_size_pt, True, False),
        "List Paragraph": (standard.list_size_pt, False, False),
        "List Bullet": (standard.list_size_pt, False, False),
        "List Number": (standard.list_size_pt, False, False),
        "Caption": (standard.caption_size_pt, False, True),
        "Quote": (standard.body_size_pt, False, True),
        "Intense Quote": (standard.body_size_pt, False, True),
        "TOC 1": (standard.body_size_pt, False, False),
        "TOC 2": (standard.body_size_pt, False, False),
        "TOC 3": (standard.body_size_pt, False, False),
        "Header": (standard.header_footer_size_pt, False, False),
        "Footer": (standard.header_footer_size_pt, False, False),
    }

    for style in document.styles:
        name = style.name
        if name in mapping:
            size, bold, italic = mapping[name]
            _set_style_typeface_and_size(style, font, size, bold=bold, italic=italic)
        else:
            # Any other paragraph/character style → same typeface, keep size if unknown
            try:
                size = style.font.size.pt if style.font.size else standard.body_size_pt
            except Exception:
                size = standard.body_size_pt
            _set_style_typeface_and_size(style, font, size)

    # Document defaults (rFonts + sz) — kills theme Calibri at the root
    try:
        styles_el = document.styles.element
        docDefaults = styles_el.find(qn("w:docDefaults"))
        if docDefaults is None:
            docDefaults = OxmlElement("w:docDefaults")
            styles_el.insert(0, docDefaults)
        rPrDefault = docDefaults.find(qn("w:rPrDefault"))
        if rPrDefault is None:
            rPrDefault = OxmlElement("w:rPrDefault")
            docDefaults.append(rPrDefault)
        rPr = rPrDefault.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            rPrDefault.append(rPr)
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        _force_rfonts(rFonts, font)
        for tag in ("w:sz", "w:szCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            el.set(qn("w:val"), str(int(round(standard.body_size_pt * 2))))
    except Exception:
        pass


def _strip_all_theme_fonts(document: Document, font_name: str) -> None:
    """Nuclear pass: every rFonts in the package body/styles becomes the report font."""
    roots = [document.element.body, document.styles.element]
    for section in document.sections:
        try:
            roots.append(section.header._element)
            roots.append(section.footer._element)
        except Exception:
            pass
    for root in roots:
        if root is None:
            continue
        for rFonts in root.findall(".//{%s}rFonts" % W_NS):
            _force_rfonts(rFonts, font_name)


def _iter_all_runs(paragraph: Paragraph):
    return paragraph._element.findall(".//{%s}r" % W_NS)


def _light_clean_text_nodes(paragraph: Paragraph) -> int:
    touched = 0
    for t_el in paragraph._element.findall(".//{%s}t" % W_NS):
        if t_el.text:
            cleaned = light_normalize(t_el.text)
            if cleaned != t_el.text:
                touched += abs(len(cleaned) - len(t_el.text))
                t_el.text = cleaned
    return touched


def _paragraph_is_list(paragraph: Paragraph) -> bool:
    pPr = paragraph._element.pPr
    if pPr is None:
        return False
    return pPr.find(qn("w:numPr")) is not None


def _word_list_level(paragraph: Paragraph) -> int | None:
    """Return Word numbering ilvl when present."""
    pPr = paragraph._element.pPr
    if pPr is None:
        return None
    numPr = pPr.find(qn("w:numPr"))
    if numPr is None:
        return None
    ilvl = numPr.find(qn("w:ilvl"))
    if ilvl is None:
        return 0
    try:
        return int(ilvl.get(qn("w:val"), "0"))
    except ValueError:
        return 0


def _normalize_list_glyphs(paragraph: Paragraph) -> None:
    """Normalize exotic bullets (, ▸, …) to standard • / o for consistent look."""
    for t_el in paragraph._element.findall(".//{%s}t" % W_NS):
        if not t_el.text:
            continue
        updated = t_el.text
        for old, new in _BULLET_NORMALIZE.items():
            if old in updated:
                updated = updated.replace(old, new)
        if updated != t_el.text:
            t_el.text = updated


def _role_sizes(standard: ReportStandard, role: str) -> tuple[float, bool | None, bool | None]:
    """(size_pt, force_bold, force_italic). None = leave existing emphasis."""
    if role == "title":
        return standard.title_size_pt, True, False
    if role == "subtitle":
        return standard.subtitle_size_pt, False, True
    if role == "heading1":
        return standard.heading1_size_pt, True, False
    if role == "heading2":
        return standard.heading2_size_pt, True, False
    if role == "heading3":
        return standard.heading3_size_pt, True, True
    if role == "caption":
        return standard.caption_size_pt, False, True
    if role == "list":
        return standard.list_size_pt, None, None
    return standard.body_size_pt, None, None


def _clear_indents(pf) -> None:
    pf.first_line_indent = Inches(0)
    pf.left_indent = Inches(0)
    pf.right_indent = Inches(0)


def _apply_paragraph_layout(
    paragraph: Paragraph,
    role: str,
    standard: ReportStandard,
    *,
    list_level: int = 0,
) -> None:
    """
    Alignment rules (industry / college project report):
      title → center
      heading1/2/3 → LEFT, flush with margin
      body → JUSTIFY, same left edge as headings
      lists → LEFT + multilevel hanging indent
      caption / image-only → center, tight spacing
    """
    pf = paragraph.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = standard.line_spacing

    has_drawing = _paragraph_has_drawing(paragraph)
    text = (paragraph.text or "").strip()

    if role == "title":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _clear_indents(pf)
        pf.space_before = Pt(24)
        pf.space_after = Pt(12)
    elif role == "subtitle":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        _clear_indents(pf)
        pf.space_before = Pt(standard.space_before_heading_pt * 0.75)
        pf.space_after = Pt(standard.space_after_heading_pt)
    elif role in ("heading1", "heading2", "heading3"):
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        _clear_indents(pf)
        before = standard.space_before_heading_pt
        if role == "heading2":
            before = standard.space_before_heading_pt * 0.85
        if role == "heading3":
            before = 8
        pf.space_before = Pt(before)
        pf.space_after = Pt(standard.space_after_heading_pt if role != "heading3" else 4)
    elif role == "caption":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _clear_indents(pf)
        pf.space_before = Pt(2)
        pf.space_after = Pt(8)
    elif role == "list":
        level = max(0, min(int(list_level), 4))
        step = 0.35
        left = standard.list_left_indent_inches + level * step
        hanging = standard.list_hanging_indent_inches
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.right_indent = Inches(0)
        pf.left_indent = Inches(left)
        pf.first_line_indent = Inches(-hanging)
        pf.space_before = Pt(0)
        pf.space_after = Pt(2)
    elif has_drawing and not text:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _clear_indents(pf)
        pf.space_before = Pt(4)
        pf.space_after = Pt(2)
    else:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _clear_indents(pf)
        if standard.first_line_indent_inches:
            pf.first_line_indent = Inches(standard.first_line_indent_inches)
        pf.space_before = Pt(0)
        pf.space_after = Pt(standard.space_after_pt)


def _style_paragraph_in_place(
    paragraph: Paragraph,
    role: str,
    standard: ReportStandard,
    *,
    list_level: int = 0,
) -> None:
    _apply_paragraph_layout(paragraph, role, standard, list_level=list_level)
    _light_clean_text_nodes(paragraph)
    if role == "list":
        _normalize_list_glyphs(paragraph)

    size_pt, force_bold, force_italic = _role_sizes(standard, role)
    font = standard.body_font

    for r in _iter_all_runs(paragraph):
        _apply_run_typography(
            r,
            font,
            size_pt,
            force_bold=force_bold,
            force_italic=force_italic,
        )


def _tighten_figure_spacing(document: Document) -> None:
    """Remove awkward gaps between images, captions, and surrounding paragraphs."""
    paras = list(document.paragraphs)
    for i, p in enumerate(paras):
        has_img = _paragraph_has_drawing(p)
        text = (p.text or "").strip()
        pf = p.paragraph_format
        prev = paras[i - 1] if i > 0 else None
        nxt = paras[i + 1] if i + 1 < len(paras) else None
        prev_img = bool(prev and _paragraph_has_drawing(prev))
        next_img = bool(nxt and _paragraph_has_drawing(nxt))

        if has_img:
            pf.space_before = Pt(4 if prev and (prev.text or "").strip() else 2)
            # Tight to following caption / text
            pf.space_after = Pt(2)
            if not text:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        if prev_img and text and not has_img:
            # Caption or body directly under a figure
            pf.space_before = Pt(2)
            if text.lower().startswith(("figure", "fig.", "table", "tbl.")):
                pf.space_after = Pt(8)
            else:
                pf.space_after = Pt(min(float(getattr(pf.space_after, "pt", 10) or 10), 8))

        if next_img and text and not has_img:
            pf.space_after = Pt(4)


def _paragraph_has_drawing(paragraph: Paragraph) -> bool:
    el = paragraph._element
    return bool(
        el.findall(".//{%s}drawing" % W_NS)
        or el.findall(".//{%s}pict" % W_NS)
        or el.findall(".//{urn:schemas-microsoft-com:vml}imagedata")
    )


def _scale_inline_images(document: Document, standard: ReportStandard) -> int:
    scaled = 0
    max_w = Inches(min(standard.max_image_width_inches, content_width_inches(standard)))
    max_h = Inches(standard.max_image_height_inches)

    for shape in document.inline_shapes:
        try:
            w, h = shape.width, shape.height
            if not w or not h:
                continue
            ratio = h / w
            new_w, new_h = w, h
            if new_w > max_w:
                new_w = max_w
                new_h = int(new_w * ratio)
            if new_h > max_h:
                new_h = max_h
                new_w = int(new_h / ratio) if ratio else new_w
            if new_w != w or new_h != h:
                shape.width = new_w
                shape.height = new_h
                scaled += 1
        except Exception:
            continue
    return scaled


def _apply_section_geometry(document: Document, standard: ReportStandard) -> None:
    for section in document.sections:
        section.page_width = Inches(standard.page_width_inches)
        section.page_height = Inches(standard.page_height_inches)
        section.top_margin = Inches(standard.margin_top_inches)
        section.bottom_margin = Inches(standard.margin_bottom_inches)
        section.left_margin = Inches(standard.margin_left_inches)
        section.right_margin = Inches(standard.margin_right_inches)
        section.header_distance = Inches(standard.header_distance_inches)
        section.footer_distance = Inches(standard.footer_distance_inches)
        section.different_first_page_header_footer = standard.different_first_page


def _add_page_number_field(paragraph: Paragraph) -> None:
    run = paragraph.add_run()
    fld_char_begin = OxmlElement("w:fldChar")
    fld_char_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_char_separate = OxmlElement("w:fldChar")
    fld_char_separate.set(qn("w:fldCharType"), "separate")
    fld_char_end = OxmlElement("w:fldChar")
    fld_char_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_char_begin)
    run._r.append(instr)
    run._r.append(fld_char_separate)
    run._r.append(fld_char_end)


def _clear_header_footer(part) -> None:
    element = part._element
    for child in list(element):
        element.remove(child)


def _set_run_font_simple(run, font_name: str, size_pt: float, bold: bool = False, italic: bool = False):
    _apply_run_typography(run._element, font_name, size_pt, force_bold=bold, force_italic=italic)


def _setup_headers_footers(document: Document, standard: ReportStandard, meta: FormatMeta) -> None:
    left = meta.college_name.strip() or "Academic Project"
    right = meta.project_title.strip() or "Project Report"
    font = standard.body_font
    size = standard.header_footer_size_pt

    for section in document.sections:
        header = section.header
        header.is_linked_to_previous = False
        _clear_header_footer(header)
        hp = header.add_paragraph()
        hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        tab_stops = hp.paragraph_format.tab_stops
        tab_stops.add_tab_stop(Inches(content_width_inches(standard)), WD_TAB_ALIGNMENT.RIGHT)

        run_l = hp.add_run(left[:80])
        _set_run_font_simple(run_l, font, size)
        hp.add_run("\t")
        run_r = hp.add_run(right[:80])
        _set_run_font_simple(run_r, font, size, italic=True)

        pPr = hp._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:space"), "4")
        bottom.set(qn("w:color"), "666666")
        pBdr.append(bottom)
        pPr.append(pBdr)

        footer = section.footer
        footer.is_linked_to_previous = False
        _clear_header_footer(footer)
        fp = footer.add_paragraph()
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER

        pPr_f = fp._p.get_or_add_pPr()
        pBdr_f = OxmlElement("w:pBdr")
        top = OxmlElement("w:top")
        top.set(qn("w:val"), "single")
        top.set(qn("w:sz"), "6")
        top.set(qn("w:space"), "4")
        top.set(qn("w:color"), "666666")
        pBdr_f.append(top)
        pPr_f.append(pBdr_f)

        if standard.include_page_numbers:
            label = fp.add_run("Page ")
            _set_run_font_simple(label, font, size)
            _add_page_number_field(fp)
            for run in fp.runs:
                _set_run_font_simple(run, font, size)

        if standard.different_first_page:
            fh = section.first_page_header
            fh.is_linked_to_previous = False
            _clear_header_footer(fh)
            ff = section.first_page_footer
            ff.is_linked_to_previous = False
            _clear_header_footer(ff)


def _format_table(document: Document, standard: ReportStandard) -> int:
    count = 0
    for table in document.tables:
        count += 1
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    _light_clean_text_nodes(paragraph)
                    size = max(9.0, standard.body_size_pt - 1)
                    for r in _iter_all_runs(paragraph):
                        _apply_run_typography(r, standard.body_font, size)
                    pf = paragraph.paragraph_format
                    pf.line_spacing = 1.15
                    pf.first_line_indent = Inches(0)
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    return count


def _insert_cover_page(document: Document, standard: ReportStandard, meta: FormatMeta) -> None:
    body = document.element.body
    sectPr = body.find(qn("w:sectPr"))
    existing = [c for c in list(body) if c is not sectPr]
    font = standard.body_font

    def _make_p(text: str, size: float, bold: bool = False, space_before: int = 0, space_after: int = 6):
        p = OxmlElement("w:p")
        pPr = OxmlElement("w:pPr")
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), "center")
        pPr.append(jc)
        spacing = OxmlElement("w:spacing")
        spacing.set(qn("w:before"), str(space_before))
        spacing.set(qn("w:after"), str(space_after))
        pPr.append(spacing)
        p.append(pPr)
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        rFonts = OxmlElement("w:rFonts")
        _force_rfonts(rFonts, font)
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(int(round(size * 2))))
        szCs = OxmlElement("w:szCs")
        szCs.set(qn("w:val"), str(int(round(size * 2))))
        rPr.append(rFonts)
        rPr.append(sz)
        rPr.append(szCs)
        if bold:
            rPr.append(OxmlElement("w:b"))
        r.append(rPr)
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = text
        r.append(t)
        p.append(r)
        return p

    cover_nodes = [
        _make_p(meta.college_name or "College / University", 14, True, 1200, 120),
    ]
    if meta.department:
        cover_nodes.append(_make_p(meta.department, 12, False, 0, 200))
    cover_nodes.append(_make_p("PROJECT REPORT", 12, True, 400, 200))
    cover_nodes.append(_make_p("ON", 12, False, 0, 200))
    cover_nodes.append(
        _make_p(meta.project_title or "Untitled Project", standard.title_size_pt, True, 200, 400)
    )
    if meta.student_name:
        cover_nodes.append(_make_p(f"Submitted by: {meta.student_name}", 12, False, 600, 80))
    if meta.academic_year:
        cover_nodes.append(_make_p(f"Academic Year: {meta.academic_year}", 12, False, 80, 80))

    br_p = OxmlElement("w:p")
    br_r = OxmlElement("w:r")
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    br_r.append(br)
    br_p.append(br_r)
    cover_nodes.append(br_p)

    ref = existing[0] if existing else sectPr
    for node in cover_nodes:
        if ref is not None:
            ref.addprevious(node)
        else:
            body.insert(0, node)


def _count_body_chars(document: Document) -> int:
    total = 0
    for p in document.paragraphs:
        total += len(p.text or "")
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                total += len(cell.text or "")
    return total


def _normalize_package_fonts(docx_bytes: bytes, font_name: str) -> bytes:
    """
    Rewrite every word/*.xml part so theme fonts (Calibri/Cambria) cannot reappear.
    Keeps Symbol/Wingdings only inside numbering definitions (bullet glyphs).
    """
    import zipfile

    bullet_fonts = {"Symbol", "Wingdings", "Wingdings 2", "Wingdings 3", "Segoe UI Symbol"}
    theme_attr_names = ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme")

    in_buf = io.BytesIO(docx_bytes)
    out_buf = io.BytesIO()
    with zipfile.ZipFile(in_buf, "r") as zin, zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename.startswith("word/") and info.filename.endswith(".xml"):
                try:
                    text = data.decode("utf-8")
                except UnicodeDecodeError:
                    zout.writestr(info, data)
                    continue

                # Drop theme font attributes regardless of namespace prefix
                for attr in theme_attr_names:
                    text = re.sub(
                        rf'\s+[A-Za-z0-9]*:?{attr}="[^"]*"',
                        "",
                        text,
                    )

                is_numbering = info.filename.endswith("numbering.xml")

                def _repl_ascii(match: re.Match[str]) -> str:
                    prefix = match.group(1) or ""
                    current = match.group(2)
                    if is_numbering and current in bullet_fonts:
                        return match.group(0)
                    return f'{prefix}ascii="{font_name}"'

                def _repl_hansi(match: re.Match[str]) -> str:
                    prefix = match.group(1) or ""
                    current = match.group(2)
                    if is_numbering and current in bullet_fonts:
                        return match.group(0)
                    return f'{prefix}hAnsi="{font_name}"'

                def _repl_cs(match: re.Match[str]) -> str:
                    prefix = match.group(1) or ""
                    current = match.group(2)
                    if is_numbering and current in bullet_fonts:
                        return match.group(0)
                    return f'{prefix}cs="{font_name}"'

                def _repl_east(match: re.Match[str]) -> str:
                    prefix = match.group(1) or ""
                    current = match.group(2)
                    if is_numbering and current in bullet_fonts:
                        return match.group(0)
                    return f'{prefix}eastAsia="{font_name}"'

                text = re.sub(r'([A-Za-z0-9]*:)?ascii="([^"]*)"', _repl_ascii, text)
                text = re.sub(r'([A-Za-z0-9]*:)?hAnsi="([^"]*)"', _repl_hansi, text)
                text = re.sub(r'([A-Za-z0-9]*:)?cs="([^"]*)"', _repl_cs, text)
                text = re.sub(r'([A-Za-z0-9]*:)?eastAsia="([^"]*)"', _repl_east, text)

                data = text.encode("utf-8")
            zout.writestr(info, data)

    return out_buf.getvalue()


def format_docx(
    source: BinaryIO | bytes,
    standard: ReportStandard,
    meta: FormatMeta | None = None,
    progress: ProgressCallback | None = None,
) -> tuple[bytes, FormatStats]:
    meta = meta or FormatMeta()
    if isinstance(source, (bytes, bytearray)):
        source = io.BytesIO(source)

    _report(progress, 0.05, "Opening document…")
    document = Document(source)
    stats = FormatStats()
    before_chars = _count_body_chars(document)

    _report(progress, 0.12, "Applying page margins and section geometry…")
    _apply_section_geometry(document, standard)

    _report(progress, 0.20, "Unifying fonts and heading styles…")
    _unify_document_styles(document, standard)

    paragraphs = list(document.paragraphs)
    total = max(len(paragraphs), 1)
    _report(progress, 0.28, f"Styling paragraphs (0/{total})…")

    prev_list_level: int | None = None
    for idx, paragraph in enumerate(paragraphs):
        style_name = paragraph.style.name if paragraph.style is not None else ""
        text = (paragraph.text or "").strip()
        has_img = _paragraph_has_drawing(paragraph)
        word_lvl = _word_list_level(paragraph)
        is_word_list = word_lvl is not None
        list_info = detect_list_info(text, word_level=word_lvl if is_word_list else None)

        if not text and not has_img:
            paragraph.paragraph_format.space_after = Pt(0)
            prev_list_level = None
            continue

        # Multilevel / continuation handling
        list_level = 0
        if list_info.is_list:
            list_level = list_info.level
            prev_list_level = list_level
            role = "list"
        elif prev_list_level is not None and looks_like_list_continuation(text) and not has_img:
            role = "list"
            list_level = prev_list_level
        else:
            role = detect_block_role(
                text,
                style_name,
                is_list=is_word_list,
                list_info=list_info,
            )
            if role != "list":
                prev_list_level = None
            else:
                list_level = list_info.level if list_info.is_list else 0
                prev_list_level = list_level

        if has_img and not text:
            role = "body"
            prev_list_level = None

        _style_paragraph_in_place(paragraph, role, standard, list_level=list_level)
        stats.paragraphs_styled += 1

        if idx % 8 == 0 or idx == total - 1:
            frac = 0.28 + 0.38 * ((idx + 1) / total)
            _report(progress, frac, f"Styling paragraphs ({idx + 1}/{total})…")

    _report(progress, 0.70, "Tightening image and caption spacing…")
    _tighten_figure_spacing(document)

    _report(progress, 0.74, "Formatting tables…")
    stats.tables_styled = _format_table(document, standard)

    _report(progress, 0.82, "Scaling images to page width…")
    stats.images_scaled = _scale_inline_images(document, standard)

    _report(progress, 0.86, "Removing theme fonts (Calibri/Cambria)…")
    _strip_all_theme_fonts(document, standard.body_font)

    if meta.include_cover and (meta.project_title or meta.college_name):
        _report(progress, 0.90, "Inserting cover page…")
        _insert_cover_page(document, standard, meta)

    _report(progress, 0.93, "Building header and page numbers…")
    _setup_headers_footers(document, standard, meta)
    _strip_all_theme_fonts(document, standard.body_font)

    after_chars = _count_body_chars(document)
    stats.chars_preserved = before_chars
    if before_chars > 50 and after_chars < before_chars * 0.9:
        raise RuntimeError(
            f"Content loss detected ({before_chars} → {after_chars} chars). Formatting aborted."
        )

    _report(progress, 0.96, "Saving and normalizing package fonts…")
    out = io.BytesIO()
    document.save(out)
    out.seek(0)
    result = _normalize_package_fonts(out.read(), standard.body_font)
    _report(progress, 1.0, "Formatting complete")
    return result, stats


def format_plain_text(
    text: str,
    standard: ReportStandard,
    meta: FormatMeta | None = None,
    progress: ProgressCallback | None = None,
) -> tuple[bytes, FormatStats]:
    meta = meta or FormatMeta()
    _report(progress, 0.1, "Building document from text…")
    document = Document()
    _apply_section_geometry(document, standard)
    _unify_document_styles(document, standard)
    stats = FormatStats()

    blocks = split_plain_text_blocks(text)
    total = max(len(blocks), 1)
    prev_list_level: int | None = None
    for idx, block in enumerate(blocks):
        list_info = detect_list_info(block)
        list_level = 0
        if list_info.is_list:
            role = "list"
            list_level = list_info.level
            prev_list_level = list_level
        elif prev_list_level is not None and looks_like_list_continuation(block):
            role = "list"
            list_level = prev_list_level
        else:
            role = detect_block_role(block, list_info=list_info)
            prev_list_level = list_level if role == "list" else None
        p = document.add_paragraph()
        p.add_run(block)
        _style_paragraph_in_place(p, role, standard, list_level=list_level)
        stats.paragraphs_styled += 1
        if idx % 5 == 0 or idx == total - 1:
            _report(progress, 0.15 + 0.55 * ((idx + 1) / total), f"Styling blocks ({idx + 1}/{total})…")

    stats.chars_preserved = sum(len(b) for b in blocks)

    if meta.include_cover and (meta.project_title or meta.college_name):
        _report(progress, 0.80, "Inserting cover page…")
        _insert_cover_page(document, standard, meta)

    _report(progress, 0.88, "Building header and page numbers…")
    _setup_headers_footers(document, standard, meta)
    _strip_all_theme_fonts(document, standard.body_font)

    _report(progress, 0.95, "Saving document…")
    out = io.BytesIO()
    document.save(out)
    out.seek(0)
    result = _normalize_package_fonts(out.read(), standard.body_font)
    _report(progress, 1.0, "Formatting complete")
    return result, stats


def format_document(
    filename: str,
    data: bytes,
    standard: ReportStandard,
    meta: FormatMeta | None = None,
    progress: ProgressCallback | None = None,
) -> tuple[bytes, str, FormatStats]:
    meta = meta or FormatMeta()
    lower = filename.lower()
    stem = re.sub(r"\.[^.]+$", "", filename) or "project_report"
    out_name = f"{stem}_formatted.docx"

    if lower.endswith(".docx"):
        result, stats = format_docx(data, standard, meta, progress=progress)
        return result, out_name, stats
    if lower.endswith(".txt") or lower.endswith(".md"):
        text = data.decode("utf-8", errors="replace")
        result, stats = format_plain_text(text, standard, meta, progress=progress)
        return result, out_name, stats
    if lower.endswith(".doc"):
        raise ValueError(
            "Legacy .doc is not supported. Please save as .docx in Word and upload again."
        )
    raise ValueError("Unsupported file type. Upload a .docx or .txt project document.")
