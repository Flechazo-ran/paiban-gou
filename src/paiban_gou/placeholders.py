"""Placeholders for the parts a complete thesis must have and the draft lacks."""
from __future__ import annotations

import re
from dataclasses import dataclass

from lxml import etree

from paiban_gou.layout.styles import style_id
from paiban_gou.layout.xmlutil import new_paragraph, text_run
from paiban_gou.profile import Profile

PLACEHOLDER_COLOR = "C00000"

#: part -> placeholder text; ``keywords`` and ``keywords_en`` follow the label of the keywords line
PLACEHOLDERS: dict[str, str] = {
    "abstract": "【此处缺少中文摘要，请补写】",
    "keywords": "【请补写 3～5 个关键词】",
    "abstract_en": "【此处缺少英文摘要（ABSTRACT），请补写】",
    "keywords_en": "【请补写英文关键词】",
    "conclusion": "【此处缺少结论，请补写】",
    "references": "【此处缺少参考文献，请补写】",
    "acknowledgement": "【此处缺少致谢，请补写】",
}

#: The declaration page: the school's wording is not shipped with this repository (the user copies it from the school
#: template, see the README). A paragraph that still holds one of these is a placeholder, in red like the others.
DECLARATION_PLACEHOLDER_RE = re.compile(r"【请从学校模板复制[^】]*见 README】")

#: parts that get a placeholder, in the order of the thesis
_ORDER = ("abstract", "abstract_en", "conclusion", "references", "acknowledgement")
_KEYWORDS_ROLE = {"abstract": "keywords", "abstract_en": "keywords_en"}


@dataclass(frozen=True)
class Missing:
    """A part of the thesis that the draft lacks and that gets a placeholder."""
    key: str  # abstract | abstract_en | conclusion | references | acknowledgement
    text: bool  # the text of the part (the abstract paragraphs; for the other parts: all of it) is missing
    keywords: bool  # the keywords line of an abstract is missing
    name: str  # what the warning and the summary call it

    @property
    def warning(self) -> str:
        """The warning text (the Word path puts "初稿里" in front)."""
        what = "已补占位（红字）" if self.text != self.keywords and self.key in _KEYWORDS_ROLE else "已补标题和红字占位"
        return f"缺少{self.name}，{what}，请补写后重新排版"


def find_missing(profile: Profile, roles: set[str], parts: set[str]) -> list[Missing]:
    """The parts to fill in. ``roles``: the abstract roles the draft has (abstract, keywords, abstract_en,
    keywords_en); ``parts``: which of conclusion, references, acknowledgement it has."""
    found: list[Missing] = []
    for key in _ORDER:
        title = profile.parts[key].title
        if key in _KEYWORDS_ROLE:
            text, keywords = key not in roles, _KEYWORDS_ROLE[key] not in roles
            if text and keywords:
                found.append(Missing(key, True, True, title))
            elif text:
                found.append(Missing(key, True, False, f"{title}的正文"))
            elif keywords:
                found.append(Missing(key, False, True, f"{title}的关键词"))
        elif key not in parts:
            found.append(Missing(key, True, False, title))
    return found


def summary(names: list[str]) -> str:
    return "补了占位：" + "、".join(names) + "，请补写后重新排版"


def contains_placeholder(text: str) -> bool:
    """Whether ``text`` holds one of the placeholders anywhere (what a check for leftovers looks for)."""
    return any(p in text for p in PLACEHOLDERS.values()) or DECLARATION_PLACEHOLDER_RE.search(text) is not None


def declaration_placeholders(profile: Profile) -> list[str]:
    """The declaration paragraphs of the profile that are still placeholders (the user did not provide the wording)."""
    fragments = profile.declaration.fragments if profile.declaration else []
    return [f.text for f in fragments if f.kind == "para" and DECLARATION_PLACEHOLDER_RE.fullmatch(f.text.strip())]


def is_placeholder(text: str) -> bool:
    """Whether the paragraph ``text`` is exactly a placeholder paragraph: the placeholder alone, or after the label
    of a keywords line (a short label such as "关键词：" or "KEYWORDS："). Any other text next to it makes it a paragraph of the draft."""
    text = text.strip()
    for key, placeholder in PLACEHOLDERS.items():
        if text == placeholder or (key in ("keywords", "keywords_en") and text.endswith(placeholder)
                                   and len(text) - len(placeholder) <= 12):
            return True
    return False


def placeholder_run(key: str) -> etree._Element:
    return text_run(PLACEHOLDERS[key], color=PLACEHOLDER_COLOR)


def placeholder_paragraph(style: str, key: str) -> etree._Element:
    """A paragraph in ``style`` holding the placeholder of ``key``, in red."""
    p = new_paragraph(style)
    p.append(placeholder_run(key))
    return p


def keywords_paragraph(profile: Profile, key: str) -> etree._Element:
    """The keywords line with its bold label as the profile writes it and the placeholder in red."""
    labels = profile.labels
    label = labels.keywords_en if key == "abstract_en" else labels.keywords
    p = new_paragraph(style_id("keywords"))
    p.append(keywords_label_run(profile, label))
    p.append(placeholder_run(_KEYWORDS_ROLE[key]))
    return p


def keywords_label_run(profile: Profile, label: str) -> etree._Element:
    """The bold label "关键词：" / "Keywords:", in labels.keywords_label_size when the profile sets one."""
    return text_run(label, bold=True, size_pt=profile.labels.keywords_label_size)
