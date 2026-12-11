"""The compliant Word draft built with the WUST profile: the Word path writes the same layout as the Markdown path
(the declaration first, numbered appendix with its title on the line, half-width formula numbers, the abstract's own
styles, the keywords label size, the minimum row height) and check finds no error."""
import pytest
from docx import Document

from conftest import confirm, CONFIRMED
from paiban_gou.analyze.docx_analyzer import analyze_docx
from paiban_gou.analyze.docx_reader import W, para_text
from paiban_gou.build.from_docx import build_from_docx
from paiban_gou.check.runner import run_check
from paiban_gou.profile import load_profile
from test_wust import spacer_pairs

PROFILE = load_profile("wust")


@pytest.fixture()
def built(clean, tmp_path):
    source = clean()
    structure = tmp_path / "structure.json"
    analyze_docx(source, structure)
    confirm(structure, CONFIRMED)
    output = tmp_path / "out.docx"
    result = build_from_docx(structure, PROFILE, output, ["figures", "tables"], False)
    return output, result


def test_the_word_draft_gets_the_wust_layout(built):
    output, result = built
    assert result.problems == []
    assert [p.key for p in result.plans][:3] == ["cover", "cover", "front"]  # the blank cover page, the declaration, the abstract
    doc = Document(str(output))
    texts = [p.text for p in doc.paragraphs if p.text.strip()]
    assert texts[:2] == ["武汉科技大学", "研究生学位论文创新性声明"]
    assert "附录1网络结构参数" in texts and texts.index("附录1网络结构参数") > texts.index("参考文献")
    assert texts.index("致 谢") < texts.index("参考文献")
    numbers = [para_text(p._p).split("\t")[-1] for p in doc.paragraphs if p.style.style_id == "ThesisEquation"]
    numbers += [para_text(p) for t in doc.element.body.iter(W + "tbl") for p in t.iter(W + "p")
                if para_text(p).startswith(("(", "（"))]
    assert numbers and all(n.startswith("(") for n in numbers), numbers  # （1-2） of the draft became (1-2)
    keywords = next(p for p in doc.paragraphs if p.text.startswith("关键词"))
    label = keywords.runs[0]
    assert label.bold and label._r.find(f"{W}rPr/{W}sz").get(W + "val") == "28"
    assert any(p.style.style_id.startswith("ThesisAbstractBody") for p in doc.paragraphs)
    heights = {h.get(W + "val") for t in doc.tables for h in t._tbl.iter(W + "trHeight")}
    assert "454" in heights
    for table in doc.tables:  # the draft's tables keep their rows together like the Markdown ones
        rows = table._tbl.findall(f"{W}tr")
        if len(rows) > 1 and table._tbl.find(f".//{W}pStyle[@{W}val='TableText']") is not None:
            assert rows[0].find(f".//{W}keepNext") is not None and rows[-1].find(f".//{W}keepNext") is None
    above, missing = spacer_pairs(output)
    assert missing == [] and "参考文献" in above and "附录1网络结构参数" in above


def test_the_built_word_draft_checks_without_errors(built):
    report = run_check(built[0], PROFILE)
    assert report.errors == 0, report.markdown()


def _build(source, tmp_path):
    structure = tmp_path / "structure.json"
    analyze_docx(source, structure)
    confirm(structure, CONFIRMED)
    output = tmp_path / "out.docx"
    return output, build_from_docx(structure, PROFILE, output, None, False)


def test_an_appendix_label_and_its_title_in_two_paragraphs_become_one_line(clean, tmp_path):
    from docx_samples import edit_part

    old = '<w:t xml:space="preserve">附录A 网络结构参数</w:t></w:r>'
    new = ('<w:t xml:space="preserve">附录A</w:t></w:r><w:bookmarkStart w:id="31" w:name="app_label"/><w:bookmarkEnd w:id="31"/>'
           '</w:p><w:p><w:r><w:t>网络结构参数</w:t></w:r>')
    source = edit_part(clean(), tmp_path / "a.docx", "word/document.xml", lambda xml: xml.replace(old, new, 1))
    output, result = _build(source, tmp_path)
    assert result.problems == []
    body = Document(str(output)).element.body
    headings = [p for p in body.iter(W + "p") if para_text(p).startswith("附录1")]
    assert [para_text(p) for p in headings] == ["附录1网络结构参数"]
    assert not [p for p in body.iter(W + "p") if para_text(p) in ("附录A", "附录1")]
    assert [b for b in body.iter(W + "bookmarkStart") if b.get(W + "name") == "app_label"]  # the dropped label's bookmark stays
    assert run_check(output, PROFILE).errors == 0
