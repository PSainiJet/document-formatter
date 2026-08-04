"""Text helpers — headings, multilevel lists, light cleanup."""

from __future__ import annotations

import math
import re
import unicodedata
from dataclasses import dataclass

_INVISIBLE = {
    "\u00a0": " ",
    "\u200b": "",
    "\u200c": "",
    "\u200d": "",
    "\ufeff": "",
    "\ufffd": "",
}

_MULTI_SPACE = re.compile(r"[ \t]{2,}")
_MULTI_NEWLINE = re.compile(r"\n{3,}")

_HEADING_NUMBERED = re.compile(
    r"^(?:chapter\s+\d+|unit\s+\d+|\d+(?:\.\d+){0,3})\s*[:.)\-]?\s+\S",
    re.IGNORECASE,
)
_ALL_CAPS_HEADING = re.compile(r"^[A-Z0-9][A-Z0-9\s\-:&/()]{2,90}$")
_CAPTION = re.compile(
    r"^(?:figure|fig\.|table|tbl\.|equation|eq\.)\s*[\d.]+",
    re.IGNORECASE,
)

# Multilevel plain-text markers (checked in order)
# Level 0: a. / 1. / i.
_LIST_L0 = re.compile(
    r"^(?P<indent>[ \t]*)"
    r"(?P<marker>(?:[a-z]|[ivxlcdm]+|\d+)[.)])"
    r"(?P<space>[\t ]+)"
    r"(?P<body>\S.*)$",
    re.IGNORECASE,
)
# Level 1: •  ▸ - * and Word Symbol/Wingdings PUA bullets
_LIST_L1 = re.compile(
    r"^(?P<indent>[ \t]*)"
    r"(?P<marker>[•‣▪▸►➤➔→●◉\*\-–—\uf0b7\uf0a7\uf0d8\uf0fc\uf0de\uf09f\uf0a8])"
    r"(?P<space>[\t ]+)"
    r"(?P<body>\S.*)$",
)
# Level 2: o ○ ◦ ∙ (hollow / letter-o bullets)
_LIST_L2 = re.compile(
    r"^(?P<indent>[ \t]*)"
    r"(?P<marker>[oO○◦∙◎\uf06f])"
    r"(?P<space>[\t ]+)"
    r"(?P<body>\S.*)$",
)

_BULLET_NORMALIZE = {
    "": "•",
    "➤": "•",
    "▸": "•",
    "►": "•",
    "➔": "•",
    "→": "•",
    "●": "•",
    "◉": "•",
    "‣": "•",
    "▪": "•",
    "○": "o",
    "◦": "o",
    "∙": "o",
    "◎": "o",
    # Word Symbol / Wingdings private-use bullets
    "\uf0b7": "•",
    "\uf0a7": "•",
    "\uf0d8": "•",
    "\uf0fc": "•",
    "\uf0de": "•",
    "\uf09f": "•",
    "\uf0a8": "•",
    "\uf06f": "o",
}

_SMALL_WORDS = {
    "a", "an", "the", "and", "or", "of", "for", "to", "in", "on", "with",
    "via", "by", "as", "at", "from", "into", "over", "per", "vs", "vs.",
}

_SENTENCE_STARTERS = {
    "the", "this", "these", "those", "that", "a", "an", "i", "we", "it",
    "they", "he", "she", "to", "for", "in", "on", "as", "since", "because",
    "when", "while", "after", "before", "however", "therefore", "instead",
    "although", "though", "unless", "until", "so", "but", "if", "my", "our",
}


@dataclass(frozen=True)
class ListInfo:
    is_list: bool
    level: int = 0  # 0 = top, 1 = nested, 2 = deeper
    marker: str = ""
    body: str = ""
    kind: str = ""  # letter | number | bullet | hollow | word | continuation


def light_normalize(text: str) -> str:
    if not text:
        return text
    text = unicodedata.normalize("NFC", text)
    out: list[str] = []
    for ch in text:
        if ch in _INVISIBLE:
            replacement = _INVISIBLE[ch]
            if replacement:
                out.append(replacement)
            continue
        cat = unicodedata.category(ch)
        # Keep private-use (Co) — Word often stores bullets as Symbol PUA glyphs
        if cat.startswith("C") and cat != "Co" and ch not in "\t\n\r":
            continue
        out.append(ch)
    return "".join(out)


def normalize_special_chars(text: str) -> str:
    return light_normalize(text)


def tidy_paragraph_text(text: str) -> str:
    text = light_normalize(text)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = _MULTI_SPACE.sub(" ", text)
    text = _MULTI_NEWLINE.sub("\n\n", text)
    return text.strip()


def split_plain_text_blocks(text: str) -> list[str]:
    text = light_normalize(text)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = _MULTI_NEWLINE.sub("\n\n", text)
    if not text.strip():
        return []
    blocks = re.split(r"\n\s*\n", text.strip())
    result = []
    for b in blocks:
        lines = [ln.strip() for ln in b.split("\n")]
        joined = " ".join(ln for ln in lines if ln)
        if joined:
            result.append(joined)
    return result


def _word_looks_heading_token(word: str) -> bool:
    if not word:
        return False
    bare = word.strip("()[]{}:;,.\"'")
    if not bare:
        return False
    if bare.isupper() and 1 < len(bare) <= 8:
        return True
    if bare[0].isupper():
        return True
    if "-" in bare:
        parts = [p for p in bare.split("-") if p]
        return bool(parts) and all(p[0].isupper() or p.isupper() for p in parts)
    return False


def is_section_heading(text: str) -> bool:
    t = text.strip()
    if len(t) < 2 or len(t) > 100:
        return False
    if t.endswith((".", "?", "!", ",")):
        return False
    # Don't treat list lines as headings
    if detect_list_info(t).is_list:
        return False

    core = t[:-1].rstrip() if t.endswith(":") else t
    words = core.split()
    if not (1 <= len(words) <= 14):
        return False
    if words[0].lower() in _SENTENCE_STARTERS and len(words) > 4:
        return False

    significant = [w for w in words if w.lower().strip("()[]") not in _SMALL_WORDS]
    if not significant:
        return False
    if any(w.islower() for w in significant):
        return False
    ok = sum(1 for w in significant if _word_looks_heading_token(w))
    return ok >= math.ceil(len(significant) * 0.85)


def detect_list_info(text: str, *, word_level: int | None = None) -> ListInfo:
    """
    Detect bullet / numbered / multilevel list items.
    Examples handled:
      a. Model Testing Techniques:
       Used walk-forward validation...
      • Checked performance using:
      o Mean Squared Error (price accuracy)
    """
    raw = text.replace("\u00a0", " ")
    if not raw.strip():
        return ListInfo(False)

    if word_level is not None:
        return ListInfo(True, level=max(0, min(word_level, 4)), kind="word", body=raw.strip())

    # Prefer deeper markers first when ambiguous (o. vs o bullet — o+space is L2)
    for level, pattern, kind in (
        (0, _LIST_L0, "letter"),
        (2, _LIST_L2, "hollow"),
        (1, _LIST_L1, "bullet"),
    ):
        m = pattern.match(raw)
        if not m:
            continue
        indent = m.group("indent") or ""
        marker = m.group("marker")
        body = m.group("body").strip()
        # Extra leading tabs/spaces bump nesting
        extra = indent.count("\t") + (len(indent.replace("\t", "")) // 4)
        final_level = min(level + extra, 4)
        # Letter/number markers stay at least their base; heavy indent can deepen
        if kind == "letter" and marker[0].isdigit():
            kind = "number"
        return ListInfo(True, level=final_level, marker=marker, body=body, kind=kind)

    return ListInfo(False)


def looks_like_list_continuation(text: str) -> bool:
    """Line under a list item without its own marker (wrapped / follow-on)."""
    t = text.strip()
    if not t or len(t) > 180:
        return False
    if detect_list_info(t).is_list:
        return False
    if is_section_heading(t) or _CAPTION.match(t):
        return False
    if _HEADING_NUMBERED.match(t):
        return False
    words = t.split()
    # Short Title-ish labels (e.g. "Example (simple)") are not continuations
    if 1 <= len(words) <= 6 and not t.endswith((".", "?", "!")):
        capped = sum(1 for w in words if w[:1].isupper() or w[:1] in "(")
        if capped >= max(1, len(words) - 1) and t[0].isupper():
            return False
    if t[0].islower():
        return True
    if len(t) <= 140 and not t.endswith((".", "?", "!")):
        return True
    return False


def normalize_list_marker_char(marker: str) -> str:
    if len(marker) == 1 and marker in _BULLET_NORMALIZE:
        return _BULLET_NORMALIZE[marker]
    return marker


def detect_block_role(
    text: str,
    style_name: str | None = None,
    *,
    is_list: bool = False,
    list_info: ListInfo | None = None,
) -> str:
    """
    Return: title | subtitle | heading1 | heading2 | heading3 | caption | list | body.
    """
    style = (style_name or "").strip().lower()

    if style == "title" or style.startswith("title"):
        return "title"
    if style == "subtitle" or style.startswith("subtitle"):
        return "heading2"
    if "caption" in style:
        return "caption"
    if style.startswith("heading 1") or style in ("heading1", "heading 1"):
        return "heading1"
    if style.startswith("heading 2") or style in ("heading2", "heading 2"):
        return "heading2"
    if style.startswith("heading 3") or style in ("heading3", "heading 3"):
        return "heading3"
    if style.startswith("heading 4") or style.startswith("heading"):
        return "heading3"
    if is_list or "list" in style or style.startswith("bullet") or "number" in style:
        return "list"

    t = text.strip()
    if not t:
        return "body"

    info = list_info if list_info is not None else detect_list_info(t)
    if info.is_list and len(t) < 400:
        return "list"
    if len(t) > 120:
        return "body"
    if _CAPTION.match(t):
        return "caption"
    if _HEADING_NUMBERED.match(t):
        first = t.split()[0]
        dots = first.count(".")
        if dots >= 2:
            return "heading3"
        if dots == 1:
            return "heading2"
        return "heading1"
    if len(t) <= 70 and _ALL_CAPS_HEADING.match(t) and not t.endswith("."):
        return "heading1"
    if is_section_heading(t):
        return "heading2"
    return "body"
