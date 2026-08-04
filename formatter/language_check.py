"""Grammar and spelling checks for project documents."""

from __future__ import annotations

import re
from dataclasses import dataclass


@dataclass
class LanguageIssue:
    kind: str  # spelling | grammar
    message: str
    context: str
    offset: int
    length: int
    replacements: list[str]
    sentence: str = ""


def extract_plain_text_from_docx_bytes(data: bytes) -> str:
    from io import BytesIO

    from docx import Document

    doc = Document(BytesIO(data))
    parts: list[str] = []
    for p in doc.paragraphs:
        t = (p.text or "").strip()
        if t:
            parts.append(t)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                t = (cell.text or "").strip()
                if t:
                    parts.append(t)
    return "\n".join(parts)


def _check_with_language_tool(text: str, *, max_issues: int = 80) -> list[LanguageIssue] | None:
    """Use LanguageTool public API when available. Returns None if unavailable."""
    try:
        import language_tool_python
    except ImportError:
        return None

    try:
        # Public API — no local Java required
        tool = language_tool_python.LanguageToolPublicAPI("en-US")
    except Exception:
        try:
            tool = language_tool_python.LanguageTool("en-US")
        except Exception:
            return None

    try:
        matches = tool.check(text[:20000])  # keep request bounded
    except Exception:
        return None
    finally:
        try:
            tool.close()
        except Exception:
            pass

    issues: list[LanguageIssue] = []
    for m in matches:
        rule_id = (m.ruleId or "").upper()
        category = (getattr(m, "category", "") or "").upper()
        kind = "spelling" if "SPELL" in rule_id or "TYPOS" in category else "grammar"
        issues.append(
            LanguageIssue(
                kind=kind,
                message=m.message or rule_id,
                context=(m.context or "")[:120],
                offset=m.offset,
                length=m.errorLength,
                replacements=list(m.replacements[:5]) if m.replacements else [],
                sentence=(m.sentence or "")[:200],
            )
        )
        if len(issues) >= max_issues:
            break
    return issues


def _check_with_spellchecker(text: str, *, max_issues: int = 80) -> list[LanguageIssue]:
    """Offline spelling fallback."""
    try:
        from spellchecker import SpellChecker
    except ImportError:
        return []

    spell = SpellChecker()
    # Keep technical tokens / acronyms out of noise
    allow = {
        "lstm", "xgboost", "api", "json", "http", "https", "sql", "nosql",
        "blockchain", "defi", "nft", "ml", "nlp", "cv", "gpu", "cpu", "aws",
        "azure", "fastapi", "streamlit", "pytorch", "tensorflow", "sklearn",
        "walk", "forward",  # walk-forward handled as tokens
    }
    issues: list[LanguageIssue] = []
    # Word-like tokens
    for match in re.finditer(r"[A-Za-z][A-Za-z\-']{2,}", text):
        word = match.group(0)
        low = word.lower().strip("-'")
        if low in allow or any(ch.isdigit() for ch in word):
            continue
        if word.isupper() and len(word) <= 6:
            continue  # acronyms
        if "-" in low:
            parts = [p for p in low.split("-") if p]
            if all(p in allow or spell.known([p]) for p in parts):
                continue
        if low in spell:
            continue
        cand = list(spell.candidates(low) or [])
        # Prefer similar-length suggestions
        cand = sorted(cand, key=lambda c: abs(len(c) - len(low)))[:5]
        issues.append(
            LanguageIssue(
                kind="spelling",
                message=f"Possible spelling mistake: “{word}”",
                context=text[max(0, match.start() - 30) : match.end() + 30],
                offset=match.start(),
                length=len(word),
                replacements=cand,
                sentence=word,
            )
        )
        if len(issues) >= max_issues:
            break
    return issues


def check_text(text: str, *, max_issues: int = 80) -> tuple[list[LanguageIssue], str]:
    """
    Run grammar + spelling checks.
    Returns (issues, engine_name).
    """
    cleaned = (text or "").strip()
    if not cleaned:
        return [], "none"

    lt = _check_with_language_tool(cleaned, max_issues=max_issues)
    if lt is not None:
        return lt, "LanguageTool"
    return _check_with_spellchecker(cleaned, max_issues=max_issues), "SpellChecker"
