"""College / industry project report formatting presets."""

from dataclasses import dataclass


@dataclass(frozen=True)
class ReportStandard:
    """Submission-ready page and typography rules for academic project reports."""

    name: str
    description: str

    # Page
    page_width_inches: float = 8.27  # A4
    page_height_inches: float = 11.69
    margin_top_inches: float = 1.0
    margin_bottom_inches: float = 1.0
    margin_left_inches: float = 1.5  # binding gutter
    margin_right_inches: float = 1.0
    header_distance_inches: float = 0.5
    footer_distance_inches: float = 0.5

    # Single industry font for the whole document
    body_font: str = "Times New Roman"

    # Hierarchy (pt)
    title_size_pt: float = 18.0
    subtitle_size_pt: float = 14.0
    heading1_size_pt: float = 16.0
    heading2_size_pt: float = 14.0
    heading3_size_pt: float = 12.0
    body_size_pt: float = 12.0
    list_size_pt: float = 12.0
    caption_size_pt: float = 10.0
    header_footer_size_pt: float = 10.0

    line_spacing: float = 1.5
    # Block paragraphs: same left edge as headings (no first-line indent)
    first_line_indent_inches: float = 0.0
    list_left_indent_inches: float = 0.5
    list_hanging_indent_inches: float = 0.25
    space_after_pt: float = 10.0
    space_before_heading_pt: float = 14.0
    space_after_heading_pt: float = 8.0

    max_image_width_inches: float = 5.5
    max_image_height_inches: float = 7.0

    include_page_numbers: bool = True
    page_number_format: str = "Page {page}"
    different_first_page: bool = True


STANDARDS: dict[str, ReportStandard] = {
    "college_project": ReportStandard(
        name="College Project Report",
        description=(
            "A4, Times New Roman only, justified body, Heading 1/2/3 hierarchy, "
            "1.5\" left binding margin — typical university project report."
        ),
    ),
    "ieee_style": ReportStandard(
        name="IEEE / Technical Report",
        description=(
            "Letter, Times New Roman only, 1\" margins, tighter spacing — "
            "technical / engineering submissions."
        ),
        page_width_inches=8.5,
        page_height_inches=11.0,
        margin_left_inches=1.0,
        margin_right_inches=1.0,
        title_size_pt=16.0,
        subtitle_size_pt=12.0,
        body_size_pt=10.0,
        list_size_pt=10.0,
        heading1_size_pt=14.0,
        heading2_size_pt=12.0,
        heading3_size_pt=11.0,
        line_spacing=1.15,
        first_line_indent_inches=0.0,
        max_image_width_inches=6.0,
    ),
    "thesis": ReportStandard(
        name="Thesis / Dissertation",
        description=(
            "A4, Times New Roman only, double spacing, binding margins — "
            "postgraduate thesis layout."
        ),
        line_spacing=2.0,
        title_size_pt=18.0,
        heading1_size_pt=16.0,
        body_size_pt=12.0,
        list_size_pt=12.0,
        first_line_indent_inches=0.0,
    ),
}


def content_width_inches(standard: ReportStandard) -> float:
    return (
        standard.page_width_inches
        - standard.margin_left_inches
        - standard.margin_right_inches
    )
