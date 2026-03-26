"""
Parser for PPText markup.

Syntax overview
===============

Front-matter (YAML, optional)::

    ---
    template: mon_modele.pptx
    title: Titre
    author: Auteur
    date: 2026-03-26
    ---

Slides::

    # Titre diapo             → nouvelle diapositive (contenu)
    ## Sous-titre              → sous-titre (si juste après #) OU en-tête de section

    - puce niveau 0
      - puce niveau 1
        - puce niveau 2

    **gras**, *italique*, `code`

    ![légende](image.png)

    | Col1 | Col2 |
    |------|------|
    | A    | B    |

    ```python
    print("hello")
    ```

    ???
    Notes du présentateur ici

    ---                        → séparateur de diapositive explicite
"""

import re
from typing import List, Optional

import yaml

from .models import (
    CodeItem,
    ContentItem,
    Document,
    ImageItem,
    Paragraph,
    Run,
    Slide,
    SlideLayout,
    TableItem,
)


# ---------------------------------------------------------------------------
# Inline formatting
# ---------------------------------------------------------------------------

_INLINE_RE = re.compile(
    r"\*\*\*(.+?)\*\*\*"   # group 1 — bold + italic
    r"|\*\*(.+?)\*\*"      # group 2 — bold
    r"|\*(.+?)\*"          # group 3 — italic
    r"|`(.+?)`"            # group 4 — inline code
)


def parse_inline(text: str) -> List[Run]:
    """Convert a string with Markdown-style inline formatting into *Run* objects."""
    if not text:
        return [Run(text="")]

    runs: List[Run] = []
    last_end = 0

    for m in _INLINE_RE.finditer(text):
        # plain text before the match
        if m.start() > last_end:
            runs.append(Run(text=text[last_end : m.start()]))

        if m.group(1) is not None:
            runs.append(Run(text=m.group(1), bold=True, italic=True))
        elif m.group(2) is not None:
            runs.append(Run(text=m.group(2), bold=True))
        elif m.group(3) is not None:
            runs.append(Run(text=m.group(3), italic=True))
        elif m.group(4) is not None:
            runs.append(Run(text=m.group(4), code=True))

        last_end = m.end()

    # trailing plain text
    if last_end < len(text):
        runs.append(Run(text=text[last_end:]))

    return runs or [Run(text=text)]


# ---------------------------------------------------------------------------
# Document parser
# ---------------------------------------------------------------------------

_HEADING1_RE = re.compile(r"^#\s+(.+)$")
_HEADING2_RE = re.compile(r"^##\s+(.+)$")
_BULLET_RE = re.compile(r"^(\s*)[-*+]\s+(.+)$")
_IMAGE_RE = re.compile(r"^!\[([^\]]*)\]\(([^)]+)\)$")
_TABLE_SEP_RE = re.compile(r"^\|[\s\-:|]+\|$")


def parse(text: str) -> Document:
    """Parse a PPText source string into a :class:`Document`."""
    # normalise line endings
    text = text.replace("\r\n", "\n").replace("\r", "\n")

    doc = Document()

    # --- front-matter ---------------------------------------------------
    fm = re.match(r"^---[ \t]*\n(.*?)\n---[ \t]*\n", text, re.DOTALL)
    if fm:
        try:
            doc.metadata = yaml.safe_load(fm.group(1)) or {}
        except yaml.YAMLError:
            doc.metadata = {}
        text = text[fm.end() :]

    # --- line-by-line parsing -------------------------------------------
    lines = text.split("\n")
    current: Optional[Slide] = None
    in_notes = False
    in_code = False
    code_lang = ""
    code_lines: List[str] = []

    def ensure_slide() -> Slide:
        nonlocal current
        if current is None:
            current = Slide(layout=SlideLayout.BLANK)
            doc.slides.append(current)
        return current

    for line in lines:
        stripped = line.rstrip()

        # ── code block toggling ────────────────────────────────────────
        if stripped.startswith("```"):
            if in_code:
                ensure_slide().content.append(
                    CodeItem(code="\n".join(code_lines), language=code_lang)
                )
                in_code = False
                code_lines = []
                code_lang = ""
            else:
                in_code = True
                code_lang = stripped[3:].strip()
            continue

        if in_code:
            code_lines.append(line.rstrip())
            continue

        # ── speaker notes (??? block) ──────────────────────────────────
        if stripped == "???":
            in_notes = True
            continue

        if in_notes:
            if _HEADING1_RE.match(stripped) or _HEADING2_RE.match(stripped) or stripped == "---":
                in_notes = False
                # fall through so the line is processed normally
            else:
                if current:
                    current.notes += stripped + "\n"
                continue

        # ── explicit slide separator ───────────────────────────────────
        if stripped == "---":
            current = None
            continue

        # ── skip blank lines ───────────────────────────────────────────
        if not stripped:
            continue

        # ── H1 → new content slide ─────────────────────────────────────
        m = _HEADING1_RE.match(stripped)
        if m:
            current = Slide(layout=SlideLayout.CONTENT, title=m.group(1).strip())
            doc.slides.append(current)
            continue

        # ── H2 → subtitle or section header ────────────────────────────
        m = _HEADING2_RE.match(stripped)
        if m:
            h2 = m.group(1).strip()
            if (
                current is not None
                and current.title
                and not current.content
                and current.subtitle is None
            ):
                current.subtitle = h2
                current.layout = SlideLayout.TITLE
            else:
                current = Slide(layout=SlideLayout.SECTION, title=h2)
                doc.slides.append(current)
            continue

        # ── bullet point ───────────────────────────────────────────────
        m = _BULLET_RE.match(stripped)
        if m:
            level = len(m.group(1)) // 2
            ensure_slide().content.append(
                Paragraph(runs=parse_inline(m.group(2)), level=level, is_bullet=True)
            )
            continue

        # ── table row ──────────────────────────────────────────────────
        if stripped.startswith("|") and stripped.endswith("|"):
            if _TABLE_SEP_RE.match(stripped):
                continue  # skip separator line ( |---|---| )
            cells = [c.strip() for c in stripped.split("|")[1:-1]]
            slide = ensure_slide()
            if slide.content and isinstance(slide.content[-1], TableItem):
                slide.content[-1].rows.append(cells)
            else:
                slide.content.append(TableItem(headers=cells, rows=[]))
            continue

        # ── image ──────────────────────────────────────────────────────
        m = _IMAGE_RE.match(stripped)
        if m:
            ensure_slide().content.append(ImageItem(path=m.group(2), caption=m.group(1)))
            continue

        # ── plain paragraph ────────────────────────────────────────────
        ensure_slide().content.append(
            Paragraph(runs=parse_inline(stripped), level=0, is_bullet=False)
        )

    # clean up trailing whitespace in notes
    for slide in doc.slides:
        slide.notes = slide.notes.strip()

    return doc
