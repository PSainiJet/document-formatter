"""College Project Document Formatter — Streamlit app."""

from __future__ import annotations

import streamlit as st

from formatter import FormatMeta, STANDARDS, format_document
from formatter.language_check import check_text, extract_plain_text_from_docx_bytes

st.set_page_config(
    page_title="Project Document Formatter",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Force readable ink-on-paper colours even when Streamlit/OS is in dark mode.
st.markdown(
    """
    <style>
      @import url('https://fonts.googleapis.com/css2?family=Libre+Baskerville:wght@400;700&family=Source+Sans+3:wght@400;600;700&display=swap');

      :root {
        --ink: #1c2430;
        --ink-muted: #3d4a5c;
        --paper: #f7f4ef;
        --panel: #ffffff;
        --line: rgba(28, 36, 48, 0.14);
        --accent: #1f4b6e;
      }

      .stApp {
        background:
          radial-gradient(ellipse 80% 50% at 10% -10%, #e8e2d6 0%, transparent 55%),
          radial-gradient(ellipse 60% 40% at 100% 0%, #d9e2e8 0%, transparent 50%),
          var(--paper);
        color: var(--ink);
      }

      /* Main canvas: never inherit white/light theme text */
      [data-testid="stAppViewContainer"],
      [data-testid="stMain"],
      [data-testid="stMain"] p,
      [data-testid="stMain"] li,
      [data-testid="stMain"] span,
      [data-testid="stMain"] label,
      [data-testid="stMarkdownContainer"],
      [data-testid="stMarkdownContainer"] p,
      [data-testid="stMarkdownContainer"] li,
      [data-testid="stMarkdownContainer"] strong {
        color: var(--ink) !important;
      }

      [data-testid="stMain"] h1,
      [data-testid="stMain"] h2,
      [data-testid="stMain"] h3 {
        font-family: "Libre Baskerville", Georgia, serif !important;
        color: var(--ink) !important;
      }

      html, body, [class*="css"] {
        font-family: "Source Sans 3", sans-serif;
      }

      .hero-brand {
        font-family: "Libre Baskerville", Georgia, serif;
        font-size: clamp(1.8rem, 4vw, 2.6rem);
        font-weight: 700;
        letter-spacing: -0.02em;
        color: var(--ink) !important;
        margin: 0 0 0.35rem 0;
      }
      .hero-sub {
        font-size: 1.05rem;
        color: var(--ink-muted) !important;
        max-width: 38rem;
        margin: 0 0 1.5rem 0;
        line-height: 1.5;
      }
      .spec-chip {
        display: inline-block;
        font-size: 0.78rem;
        color: var(--ink) !important;
        background: rgba(28, 36, 48, 0.06);
        border: 1px solid var(--line);
        padding: 0.25rem 0.65rem;
        margin: 0 0.35rem 0.35rem 0;
      }

      .info-card {
        background: var(--panel);
        border: 1px solid var(--line);
        border-radius: 10px;
        padding: 1rem 1.15rem 0.85rem 1.15rem;
        color: var(--ink) !important;
        box-shadow: 0 1px 0 rgba(28, 36, 48, 0.04);
      }
      .info-card h3 {
        font-family: "Libre Baskerville", Georgia, serif;
        font-size: 1.05rem;
        margin: 0 0 0.65rem 0;
        color: var(--ink) !important;
      }
      .info-card ul {
        margin: 0;
        padding-left: 1.15rem;
        color: var(--ink) !important;
      }
      .info-card li {
        margin: 0.28rem 0;
        line-height: 1.45;
        color: var(--ink-muted) !important;
      }

      /* Sidebar: dark panel with light text — scoped tightly */
      section[data-testid="stSidebar"] {
        background: #1c2430 !important;
      }
      section[data-testid="stSidebar"] .stMarkdown,
      section[data-testid="stSidebar"] .stMarkdown p,
      section[data-testid="stSidebar"] .stMarkdown h1,
      section[data-testid="stSidebar"] .stMarkdown h2,
      section[data-testid="stSidebar"] .stMarkdown h3,
      section[data-testid="stSidebar"] label,
      section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p,
      section[data-testid="stSidebar"] small,
      section[data-testid="stSidebar"] .stCaption,
      section[data-testid="stSidebar"] [data-testid="stCaptionContainer"] {
        color: #e8eef4 !important;
      }
      section[data-testid="stSidebar"] [data-baseweb="select"] > div,
      section[data-testid="stSidebar"] input {
        color: #1c2430 !important;
      }

      div[data-testid="stProgress"] > div > div > div > div {
        background-color: var(--accent) !important;
      }
    </style>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.markdown("### Report profile")
    standard_key = st.selectbox(
        "Formatting standard",
        options=list(STANDARDS.keys()),
        format_func=lambda k: STANDARDS[k].name,
        help="Industry-style presets for college and technical project submissions.",
    )
    standard = STANDARDS[standard_key]
    st.caption(standard.description)

    st.markdown("---")
    st.markdown("### Project details")
    project_title = st.text_input("Project title", value="My Capstone Project")
    college_name = st.text_input("College / University", value="")
    department = st.text_input("Department", value="")
    student_name = st.text_input("Student name", value="")
    academic_year = st.text_input("Academic year", value="")
    include_cover = st.checkbox("Generate cover page", value=True)
    check_language = st.checkbox("Check grammar & spelling", value=True)

st.markdown('<p class="hero-brand">Project Document Formatter</p>', unsafe_allow_html=True)
st.markdown(
    '<p class="hero-sub">Upload a draft. Layout is applied in place — your text and images '
    "stay intact while margins, headers, footers, and typography become submission-ready.</p>",
    unsafe_allow_html=True,
)

s = standard
title_pt = getattr(s, "title_size_pt", s.heading1_size_pt + 2)
chips = (
    f'<span class="spec-chip">Font: {s.body_font} only</span>'
    f'<span class="spec-chip">Title {title_pt:g} · H1 {s.heading1_size_pt:g} · '
    f'H2 {s.heading2_size_pt:g} · Body {s.body_size_pt:g}pt</span>'
    f'<span class="spec-chip">Headings + body share left margin</span>'
    f'<span class="spec-chip">Body justified</span>'
    f'<span class="spec-chip">Section titles auto-detected</span>'
)
st.markdown(chips, unsafe_allow_html=True)

uploaded = st.file_uploader(
    "Upload your document",
    type=["docx", "txt", "md"],
    help="Word (.docx) preserves images and tables. Plain text (.txt / .md) is also supported.",
)

col_a, col_b = st.columns([1, 1])
with col_a:
    st.markdown(
        """
        <div class="info-card">
          <h3>What gets applied</h3>
          <ul>
            <li>Binding-aware page margins and header/footer clearances</li>
            <li>One font only (Times New Roman) — Calibri/Cambria removed</li>
            <li>Title / Heading 1–3 / body / list sizes applied</li>
            <li>Body text justified; headings flush left</li>
            <li>Multilevel bullets &amp; numbering (a. / • / o) with proper indents</li>
            <li>Tight spacing between images, captions, and paragraphs</li>
            <li>Optional grammar &amp; spelling review</li>
            <li>Page numbers and running header (college + title)</li>
            <li>Optional academic cover page</li>
          </ul>
        </div>
        """,
        unsafe_allow_html=True,
    )
with col_b:
    st.markdown(
        """
        <div class="info-card">
          <h3>Tips for best results</h3>
          <ul>
            <li>Prefer <strong>.docx</strong> when the draft has figures or screenshots</li>
            <li>Use Word styles: Title, Heading 1, Heading 2</li>
            <li>Keep bullets/numbers as real Word lists when possible</li>
            <li>Caption figures as <strong>Figure 1: …</strong></li>
            <li>Open once in Word so page-number fields refresh</li>
          </ul>
        </div>
        """,
        unsafe_allow_html=True,
    )

st.markdown("")  # spacing
format_clicked = st.button("Format for submission", type="primary", disabled=uploaded is None)

if format_clicked and uploaded is not None:
    meta = FormatMeta(
        project_title=project_title.strip() or "Project Report",
        college_name=college_name.strip(),
        student_name=student_name.strip(),
        department=department.strip(),
        academic_year=academic_year.strip(),
        include_cover=include_cover,
    )
    progress_bar = st.progress(0, text="Starting…")
    status = st.empty()

    def on_progress(value: float, message: str) -> None:
        progress_bar.progress(value, text=message)
        status.caption(message)

    try:
        data = uploaded.getvalue()
        result, out_name, stats = format_document(
            uploaded.name,
            data,
            standard,
            meta,
            progress=on_progress,
        )
        progress_bar.progress(1.0, text="Formatting complete")
        status.empty()
        st.success(
            f"Ready. Preserved ~{stats.chars_preserved:,} characters · "
            f"{stats.paragraphs_styled} paragraphs styled · "
            f"{stats.images_scaled} images scaled · "
            f"{stats.tables_styled} tables processed."
        )

        if check_language:
            with st.spinner("Checking grammar and spelling…"):
                if uploaded.name.lower().endswith((".txt", ".md")):
                    plain = data.decode("utf-8", errors="replace")
                else:
                    plain = extract_plain_text_from_docx_bytes(result)
                issues, engine = check_text(plain)
            if not issues:
                st.info(f"Language check ({engine}): no issues found.")
            else:
                spelling = sum(1 for i in issues if i.kind == "spelling")
                grammar = sum(1 for i in issues if i.kind == "grammar")
                st.warning(
                    f"Language check ({engine}): {len(issues)} issue(s) — "
                    f"{spelling} spelling, {grammar} grammar. "
                    "Review below (content was not auto-rewritten)."
                )
                rows = []
                for issue in issues[:40]:
                    suggestion = ", ".join(issue.replacements[:3]) if issue.replacements else "—"
                    rows.append(
                        {
                            "Type": issue.kind,
                            "Issue": issue.message,
                            "Context": issue.context,
                            "Suggestions": suggestion,
                        }
                    )
                st.dataframe(rows, width="stretch")

        st.download_button(
            label="Download formatted .docx",
            data=result,
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
        with st.expander("Applied geometry"):
            st.write(
                {
                    "standard": standard.name,
                    "margins_inches": {
                        "left": standard.margin_left_inches,
                        "right": standard.margin_right_inches,
                        "top": standard.margin_top_inches,
                        "bottom": standard.margin_bottom_inches,
                    },
                    "header_distance_inches": standard.header_distance_inches,
                    "footer_distance_inches": standard.footer_distance_inches,
                    "body_font": f"{standard.body_font} {standard.body_size_pt}pt",
                    "line_spacing": standard.line_spacing,
                    "max_image_width_inches": standard.max_image_width_inches,
                    "content_guard": "in-place (no text rewrite)",
                }
            )
    except ValueError as exc:
        progress_bar.empty()
        status.empty()
        st.error(str(exc))
    except Exception as exc:
        progress_bar.empty()
        status.empty()
        st.error(f"Could not format this file: {exc}")
