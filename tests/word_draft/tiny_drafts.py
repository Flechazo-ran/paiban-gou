"""Small Word drafts made of a few XML blocks, analyzed or built in a test, and helpers that read the result."""
from pathlib import Path

from docx import Document
from docx_samples import _small_table, append_xml, para

from paiban_gou.analyze.docx_analyzer import analyze_docx
from paiban_gou.analyze.docx_reader import W, para_text

H1 = para("第1章 绪论", style="Heading1", messy=False)


def plain(text, **kw):
    return para(text, messy=False, **kw)


def make(tmp_path: Path, *blocks_xml: str, name: str = "t.docx") -> Path:
    doc = Document()
    for xml in blocks_xml:
        append_xml(doc, xml)
    path = tmp_path / name
    doc.save(str(path))
    return path


def build_tiny(run_source, tmp_path, *blocks_xml, edits=None):
    """Analyze a small draft, confirm what ``edits`` lists (default: nothing is low), build it with --partial."""
    return run_source(make(tmp_path, *blocks_xml), partial=True, edits={} if edits is None else edits)


def analyzed(tmp_path, *blocks_xml):
    return {b.index: b for b in analyze_docx(make(tmp_path, *blocks_xml), tmp_path / "s.json").structure.blocks}


def out_paragraphs(result):
    return list(Document(str(result.output)).element.body.iterfind(f"{W}p"))


def messages(result, kind=None):
    return [str(w) for w in result.result.warnings if kind is None or w.kind == kind]


def rpr_run(rpr: str, text: str = "x") -> str:
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>'


def out_run_props(result, needle: str):
    for p in out_paragraphs(result):
        if needle in para_text(p):
            return [[c.tag.split("}")[1] for c in r.find(W + "rPr")] if r.find(W + "rPr") is not None else []
                    for r in p.iter(W + "r") if needle in "".join(r.itertext())]
    raise AssertionError(needle)


def broken(first: str, second: str, **kw) -> str:
    """One paragraph whose text is ``first`` <soft line break> ``second``."""
    return para([f'<w:r><w:t xml:space="preserve">{first}</w:t><w:br/><w:t>{second}</w:t></w:r>'], messy=False, **kw)


TABLE = _small_table(["类别", "数量"], ["划痕", "3"])
REFS = [plain("参考文献", style="Heading1"), plain("[1] 作者. 题目[J]. 期刊, 2020."), plain("[2] 作者二. 题目二[M]. 出版社, 2021.")]
NOTE = "参考文献说明：现有27篇，其中中文15篇、英文12篇。"
