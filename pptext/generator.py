"""
PowerPoint generator — turns a :class:`Document` into a ``.pptx`` file.

Uses *python-pptx* and tries to match the requested :class:`SlideLayout` to a
layout available in the template (or in the default blank presentation).
"""

import os
from typing import List

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor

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

# ── layout detection helpers ──────────────────────────────────────────────────

_LAYOUT_KEYWORDS = {
    SlideLayout.TITLE: [
        "title slide",
        "diapositive de titre",
        "titre",
    ],
    SlideLayout.SECTION: [
        "section header",
        "en-tête de section",
        "section",
    ],
    SlideLayout.CONTENT: [
        "title and content",
        "titre et contenu",
        "title, content",
        "contenu",
    ],
    SlideLayout.BLANK: [
        "blank",
        "vide",
    ],
}

_LAYOUT_FALLBACK_INDEX = {
    SlideLayout.TITLE: 0,
    SlideLayout.CONTENT: 1,
    SlideLayout.SECTION: 2,
    SlideLayout.BLANK: 6,
}


def _find_layout(prs: Presentation, layout_type: SlideLayout):
    """Return the best-matching slide layout from *prs*."""
    keywords = _LAYOUT_KEYWORDS.get(layout_type, [])

    # exact match on lowered name
    for layout in prs.slide_layouts:
        if layout.name.lower().strip() in keywords:
            return layout

    # fuzzy: keyword contained in name
    for layout in prs.slide_layouts:
        ln = layout.name.lower()
        for kw in keywords:
            if kw in ln:
                return layout

    # fallback by index
    idx = _LAYOUT_FALLBACK_INDEX.get(layout_type, 1)
    if idx < len(prs.slide_layouts):
        return prs.slide_layouts[idx]

    return prs.slide_layouts[0]


# ── text-frame helpers ────────────────────────────────────────────────────────

def _add_runs(paragraph, runs: List[Run], font_size=None):
    """Append formatted *Run* objects to a pptx paragraph."""
    for run_data in runs:
        r = paragraph.add_run()
        r.text = run_data.text
        if run_data.bold:
            r.font.bold = True
        if run_data.italic:
            r.font.italic = True
        if run_data.code:
            r.font.name = "Consolas"
            r.font.size = font_size or Pt(14)
        elif font_size:
            r.font.size = font_size


def _populate_text_frame(tf, text_items: list, code_font=Pt(11), text_font=None):
    """Fill a text frame with :class:`Paragraph` / :class:`CodeItem` objects."""
    if not text_items:
        return

    tf.clear()

    for idx, item in enumerate(text_items):
        if idx == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()

        if isinstance(item, Paragraph):
            p.level = item.level
            _add_runs(p, item.runs, font_size=text_font)

        elif isinstance(item, CodeItem):
            for j, code_line in enumerate(item.code.split("\n")):
                if j > 0:
                    p = tf.add_paragraph()
                r = p.add_run()
                r.text = code_line
                r.font.name = "Consolas"
                r.font.size = code_font


# ── main entry point ─────────────────────────────────────────────────────────

def generate(doc: Document, output_path: str = "output.pptx") -> str:
    """Generate a ``.pptx`` file from *doc* and return the output path."""

    template = doc.metadata.get("template")
    if template:
        # resolve relative to source file directory
        base_dir = doc.metadata.get("_base_dir", ".")
        template_abs = os.path.join(base_dir, template) if not os.path.isabs(template) else template
        if os.path.exists(template_abs):
            prs = Presentation(template_abs)
        else:
            print(f"  ⚠ template introuvable : {template} — utilisation du modèle par défaut")
            prs = Presentation()
    else:
        prs = Presentation()

    # document properties
    if doc.metadata.get("title"):
        prs.core_properties.title = doc.metadata["title"]
    if doc.metadata.get("author"):
        prs.core_properties.author = doc.metadata["author"]

    # ── build each slide ──────────────────────────────────────────────────
    for slide_data in doc.slides:
        layout = _find_layout(prs, slide_data.layout)
        slide = prs.slides.add_slide(layout)

        # title
        if slide_data.title and slide.shapes.title:
            slide.shapes.title.text = slide_data.title

        # subtitle (title / section slides — placeholder idx 1)
        if slide_data.subtitle:
            for ph in slide.placeholders:
                if ph.placeholder_format.idx == 1:
                    ph.text = slide_data.subtitle
                    break

        # ── content ───────────────────────────────────────────────────
        if slide_data.content and slide_data.layout in (
            SlideLayout.CONTENT,
            SlideLayout.BLANK,
        ):
            text_items = [
                i for i in slide_data.content if isinstance(i, (Paragraph, CodeItem))
            ]
            image_items = [
                i for i in slide_data.content if isinstance(i, ImageItem)
            ]
            table_items = [
                i for i in slide_data.content if isinstance(i, TableItem)
            ]

            # find content placeholder
            content_ph = None
            for ph in slide.placeholders:
                if ph.placeholder_format.idx == 1:
                    content_ph = ph
                    break
            if content_ph is None:
                for ph in slide.placeholders:
                    if ph.placeholder_format.idx != 0 and ph.has_text_frame:
                        content_ph = ph
                        break

            # text / code → placeholder or text box
            if text_items:
                if content_ph is not None:
                    _populate_text_frame(content_ph.text_frame, text_items)
                else:
                    txBox = slide.shapes.add_textbox(
                        Inches(0.5), Inches(1.5), Inches(9), Inches(5)
                    )
                    txBox.text_frame.word_wrap = True
                    _populate_text_frame(
                        txBox.text_frame, text_items, text_font=Pt(18)
                    )
            elif content_ph is not None:
                # No text content — remove the placeholder so it doesn't
                # overlap with tables / images.
                sp = content_ph._element
                sp.getparent().remove(sp)

            # images
            base_dir = doc.metadata.get("_base_dir", ".")
            for img in image_items:
                img_path = img.path
                if not os.path.isabs(img_path):
                    img_path = os.path.join(base_dir, img_path)
                if not os.path.exists(img_path):
                    continue
                if text_items:
                    left, top, width = Inches(5.5), Inches(1.8), Inches(4)
                else:
                    left, top, width = Inches(1.5), Inches(1.8), Inches(7)
                slide.shapes.add_picture(img_path, left, top, width=width)

            # tables
            for tbl in table_items:
                n_cols = len(tbl.headers) or 1
                n_rows = len(tbl.rows) + 1  # +1 for header
                if n_rows < 1:
                    continue
                top = Inches(2.0) if not text_items else Inches(4.5)
                tbl_width = min(Inches(9), Inches(1.8 * n_cols))
                tbl_left = int(prs.slide_width - tbl_width) // 2
                shape = slide.shapes.add_table(
                    n_rows,
                    n_cols,
                    tbl_left,
                    top,
                    tbl_width,
                    Inches(0.4 * n_rows),
                )
                table = shape.table

                # header row
                for c, hdr in enumerate(tbl.headers):
                    cell = table.cell(0, c)
                    cell.text = hdr
                    for par in cell.text_frame.paragraphs:
                        for run in par.runs:
                            run.font.bold = True
                            run.font.size = Pt(12)

                # data rows
                for r_idx, row in enumerate(tbl.rows):
                    for c_idx, cell_text in enumerate(row):
                        if c_idx < n_cols:
                            cell = table.cell(r_idx + 1, c_idx)
                            cell.text = cell_text
                            for par in cell.text_frame.paragraphs:
                                for run in par.runs:
                                    run.font.size = Pt(11)

        # ── speaker notes ─────────────────────────────────────────────
        if slide_data.notes:
            slide.notes_slide.notes_text_frame.text = slide_data.notes

    prs.save(output_path)
    return output_path


def list_layouts(template: str = None) -> list:
    """Return a list of ``(index, name)`` tuples for the layouts in *template*."""
    prs = Presentation(template) if template and os.path.exists(template) else Presentation()
    return [(i, layout.name) for i, layout in enumerate(prs.slide_layouts)]
