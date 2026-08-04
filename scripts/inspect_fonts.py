import io
import re
import sys
import zipfile

sys.path.insert(0, ".")

from formatter import FormatMeta, STANDARDS, format_document
from scripts.test_fonts import build_mixed_font_docx

raw = build_mixed_font_docx()
result, _, _ = format_document(
    "mixed.docx",
    raw,
    STANDARDS["college_project"],
    FormatMeta(project_title="T", college_name="C", include_cover=False),
)
with zipfile.ZipFile(io.BytesIO(result)) as zf:
    for name in zf.namelist():
        if not name.endswith(".xml"):
            continue
        xml = zf.read(name).decode("utf-8", "ignore")
        themes = re.findall(r'w:asciiTheme="([^"]+)"', xml)
        fonts = set(re.findall(r'w:ascii="([^"]+)"', xml))
        interesting = fonts - {"Times New Roman"}
        if themes or interesting:
            print(name)
            print("  themes:", themes[:5], "count", len(themes))
            print("  other fonts:", interesting)
