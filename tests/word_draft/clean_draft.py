"""The P3 compliant draft with its citations, references and one sentence put right (see test_check_e2e.py)."""
from pathlib import Path

from docx_samples import edit_part


def _document(xml: str) -> str:
    xml = (xml.replace("整体技术路线[4]", "整体技术路线[5]").replace("1200[5]", "1200[6]")
           .replace("表A-1 给出了各层的参数设置。", "附录给出了各层的参数设置。"))
    last = "300-315.</w:t></w:r></w:p>"
    assert xml.count(last) == 1
    more = "".join(f"<w:p><w:r><w:t>[{n}] 作者{n}. 题目{n}[J]. 期刊, 2023, {n}(1): 1-9.</w:t></w:r></w:p>" for n in (4, 5, 6))
    return xml.replace(last, last + more)


def fix_content(source: Path, work: Path) -> Path:
    """Write ``work/clean.docx``: ``source`` with three more references and the citations in order."""
    step = edit_part(source, work / "step.docx", "word/document.xml", _document)
    return edit_part(step, work / "clean.docx", "word/footnotes.xml", lambda x: x.replace("补充说明[6]", "补充说明[4]"))
