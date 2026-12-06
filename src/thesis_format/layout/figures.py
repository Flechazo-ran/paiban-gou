"""Figures and captions."""
from __future__ import annotations

from pathlib import Path

from docx.document import Document
from docx.shared import Emu
from docx.text.paragraph import Paragraph
from lxml import etree

from thesis_format.layout.styles import style_id
from thesis_format.layout.xmlutil import append_to_body, new_paragraph
from thesis_format.profile import Profile


def max_figure_size_mm(profile: Profile) -> tuple[float, float]:
    """Largest picture that still fits on one page together with its caption.

    Width: the text width. Height: the text height minus the space around the picture
    and caption (their spacing from the styles, plus room for two caption lines).
    """
    page = profile.page
    text_height = page.height.mm() - page.margin_top.mm() - page.margin_bottom.mm()
    picture, caption = profile.styles["figure"], profile.styles["figure_caption"]
    reserved_pt = (
        picture.before.pt() + picture.after.pt() + caption.before.pt() + caption.after.pt()
        + 2 * 1.5 * caption.size
    )
    return profile.page.text_width.mm(), text_height - reserved_pt * 25.4 / 72


def add_figure(doc: Document, profile: Profile, image_path: Path, alt: str) -> None:
    """Centred picture paragraph (single line spacing, keep with the caption).

    A picture larger than the limits of :func:`max_figure_size_mm` is scaled down
    in proportion; a smaller one keeps its size.
    """
    p = new_paragraph(style_id("figure"))
    append_to_body(doc, p)
    shape = Paragraph(p, doc._body).add_run().add_picture(str(image_path))
    max_w, max_h = (Emu(int(round(mm * 36000))) for mm in max_figure_size_mm(profile))
    ratio = min(1.0, max_w / shape.width, max_h / shape.height)
    if ratio < 1.0:
        shape.width, shape.height = Emu(int(shape.width * ratio)), Emu(int(shape.height * ratio))
    shape._inline.docPr.set("descr", alt)


def add_caption(doc: Document, style_key: str, nodes: list[etree._Element]) -> None:
    """``style_key`` is ``figure_caption`` or ``table_caption``."""
    p = new_paragraph(style_id(style_key))
    for node in nodes:
        p.append(node)
    append_to_body(doc, p)
