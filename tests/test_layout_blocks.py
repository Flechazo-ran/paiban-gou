import pytest
from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from thesis_format.layout.declaration import add_declaration
from thesis_format.layout.figures import add_caption, add_figure
from thesis_format.layout.footnotes import FootnoteCollector, attach_footnotes
from thesis_format.layout.package import new_document, save_document
from thesis_format.layout.references import add_reference
from thesis_format.layout.settings import apply_settings
from thesis_format.layout.styles import build_styles
from thesis_format.layout.xmlutil import text_of, text_run
from thesis_format.profile import load_profile


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


@pytest.fixture()
def doc(profile):
    d = new_document()
    build_styles(d, profile)
    return d


def test_figure_is_scaled_to_the_text_width(doc, profile, tmp_path, write_png):
    wide = tmp_path / "wide.png"
    small = tmp_path / "small.png"
    write_png(wide, 1600, 900)
    write_png(small, 100, 50)
    add_figure(doc, profile, wide, "宽图")
    add_figure(doc, profile, small, "小图")
    save_document(doc, tmp_path / "t.docx")
    shapes = Document(tmp_path / "t.docx").inline_shapes
    assert shapes[0].width == pytest.approx(150 * 36000, abs=2)
    assert shapes[0].height == pytest.approx(150 * 36000 * 900 / 1600, abs=2)
    assert shapes[1].width < 150 * 36000
    paragraphs = doc.element.body.findall(qn("w:p"))
    assert paragraphs[0].xpath("string(w:pPr/w:pStyle/@w:val)") == "ThesisFigure"
    assert "宽图" in paragraphs[0].xpath("string(.//wp:docPr/@descr)")


def test_caption_uses_its_style(doc):
    add_caption(doc, "figure_caption", [text_run("图1-1 系统结构")])
    p = doc.element.body.find(qn("w:p"))
    assert p.xpath("string(w:pPr/w:pStyle/@w:val)") == "FigureCaption"
    assert text_of(p) == "图1-1 系统结构"


def test_reference_entry_label_tab_text_and_tier(doc, profile):
    add_reference(doc, profile, 3, [text_run("张三. 论文[J]. 期刊, 2020.")])
    add_reference(doc, profile, 12, [text_run("李四. 书[M].")])
    add_reference(doc, profile, 100, [text_run("王五.")])
    ps = doc.element.body.findall(qn("w:p"))
    assert [p.xpath("string(w:pPr/w:pStyle/@w:val)") for p in ps] == [
        "ThesisReference1", "ThesisReference2", "ThesisReference3",
    ]
    assert [text_of(p)[:5] for p in ps] == ["[3]张三", "[12]李", "[100]"]
    runs = ps[0].findall(qn("w:r"))
    assert runs[1].find(qn("w:tab")) is not None  # tab right after the label


def test_declaration_page_follows_the_fragments(doc, profile):
    add_declaration(doc, profile)
    ps = doc.element.body.findall(qn("w:p"))
    styles = [p.xpath("string(w:pPr/w:pStyle/@w:val)") for p in ps]
    assert styles == [
        "DeclarationTitle", "DeclarationBody", "DeclarationBody", "DeclarationBody", "DeclarationLine",
        "DeclarationTitle", "DeclarationBody", "DeclarationBody", "DeclarationBody",
        "DeclarationLine", "DeclarationLine",
    ]
    assert text_of(ps[0]) == "独创性声明"
    # hidden TC field (level 1) on the first title: one TOC entry for the whole page
    tc = ps[0].xpath('.//w:instrText[contains(., "TC ")]/text()')
    assert [t.strip() for t in tc] == ['TC "独创性声明和学位论文授权使用声明" \\l 1']
    assert len(ps[0].xpath(".//w:r[w:rPr/w:vanish]")) == 3
    assert ps[5].xpath(".//w:instrText") == []
    assert text_of(ps[5]) == "学位论文授权使用声明"
    sign = ps[4]
    assert sign.xpath("string(w:pPr/w:tabs/w:tab/@w:pos)") == "4734"  # 83.5 mm
    assert sign.xpath("string(w:pPr/w:spacing/@w:before)") == "800"
    assert len(sign.xpath("w:r[w:tab]")) == 1
    assert text_of(sign) == "学位论文作者签名：签字日期：　　　年　　月　　日"


def test_footnotes_part_is_written_and_related(doc, profile, tmp_path):
    collector = FootnoteCollector()
    fid = collector.add([text_run("这是脚注。"), text_run("加粗", bold=True)])
    assert fid == 1
    p = doc.add_paragraph()._p
    p.append(collector.reference_run(fid))
    attach_footnotes(doc, collector)
    save_document(doc, tmp_path / "t.docx")
    import zipfile

    z = zipfile.ZipFile(tmp_path / "t.docx")
    root = etree.fromstring(z.read("word/footnotes.xml"))
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    notes = {n.get(f"{{{W}}}id"): n for n in root.findall(f"{{{W}}}footnote")}
    assert sorted(notes) == ["-1", "0", "1"]
    assert notes["-1"].get(f"{{{W}}}type") == "separator" and notes["-1"].find(f".//{{{W}}}separator") is not None
    assert notes["0"].get(f"{{{W}}}type") == "continuationSeparator"
    assert notes["0"].find(f".//{{{W}}}continuationSeparator") is not None
    real = notes["1"]
    assert real.xpath("string(w:p/w:pPr/w:pStyle/@w:val)", namespaces={"w": W}) == "FootnoteText"
    mark = real.find(f".//{{{W}}}footnoteRef")
    assert mark.getparent().xpath("string(w:rPr/w:rStyle/@w:val)", namespaces={"w": W}) == "FootnoteReference"
    assert "".join(real.xpath(".//w:t/text()", namespaces={"w": W})) == " 这是脚注。加粗"
    assert real.xpath("count(.//w:r[w:rPr/w:b])", namespaces={"w": W}) == 1  # rich text survives
    assert "footnotes.xml" in z.read("word/_rels/document.xml.rels").decode()
    assert "footnotes+xml" in z.read("[Content_Types].xml").decode()
    body = Document(tmp_path / "t.docx").paragraphs[0]._p
    assert body.xpath(".//w:footnoteReference/@w:id") == ["1"]
    assert body.xpath("string(.//w:rStyle/@w:val)") == "FootnoteReference"


def test_no_footnotes_means_no_part(doc, tmp_path):
    attach_footnotes(doc, FootnoteCollector())
    save_document(doc, tmp_path / "t.docx")
    import zipfile

    assert "word/footnotes.xml" not in zipfile.ZipFile(tmp_path / "t.docx").namelist()


def test_declaration_fallback_makes_the_first_title_a_heading(doc, profile):
    from thesis_format.layout.toc import main_toc_instruction
    from thesis_format.profile import Declaration, DeclTitle

    fallback = profile.model_copy(deep=True)
    fragments = list(fallback.declaration.fragments)
    fragments[0] = DeclTitle(kind="title", text="独创性声明", in_toc=True)
    fallback.declaration = Declaration(fragments=fragments)
    assert fallback.declaration_toc_entry is None
    assert main_toc_instruction(fallback) == 'TOC \\o "1-3" \\h \\z \\u'  # no \f without TC fields

    add_declaration(doc, fallback)
    first, *_, last = doc.element.body.findall(qn("w:p"))
    assert first.xpath("string(w:pPr/w:pStyle/@w:val)") == "Heading1"
    assert first.xpath(".//w:instrText") == []


def test_tall_pictures_are_limited_in_height_too(doc, profile, tmp_path, write_png):
    from thesis_format.layout.figures import max_figure_size_mm

    max_w, max_h = max_figure_size_mm(profile)
    assert max_w == pytest.approx(150)
    # text height 242 mm minus 20 pt + 20 pt spacing and two caption lines (2 x 1.5 x 10.5 pt)
    assert max_h == pytest.approx(242 - (40 + 31.5) * 25.4 / 72)
    tall, wide, small = tmp_path / "tall.png", tmp_path / "wide.png", tmp_path / "small.png"
    write_png(tall, 400, 2000)
    write_png(wide, 1600, 900)
    write_png(small, 100, 50)
    for path in (tall, wide, small):
        add_figure(doc, profile, path, path.stem)
    save_document(doc, tmp_path / "t.docx")
    shapes = Document(tmp_path / "t.docx").inline_shapes
    emu = 36000
    assert shapes[0].height == pytest.approx(max_h * emu, abs=3)  # height is the binding limit
    assert shapes[0].width == pytest.approx(max_h * emu * 400 / 2000, abs=3)  # same proportions
    assert shapes[1].width == pytest.approx(150 * emu, abs=3)  # width is the binding limit
    assert shapes[1].height / shapes[1].width == pytest.approx(900 / 1600, abs=1e-3)
    assert shapes[2].width < 150 * emu and shapes[2].height < max_h * emu  # small stays as it is


def _saved_parts(doc, path):
    import zipfile

    save_document(doc, path)
    z = zipfile.ZipFile(path)
    return z, etree.fromstring(z.read("word/settings.xml"))


def test_attach_footnotes_adds_footnote_pr_to_settings_in_schema_order(doc, profile, tmp_path):
    apply_settings(doc, profile)
    collector = FootnoteCollector()
    collector.add([text_run("脚注")])
    attach_footnotes(doc, collector)
    z, settings = _saved_parts(doc, tmp_path / "t.docx")
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    names = [etree.QName(c).localname for c in settings]
    assert names.count("footnotePr") == 1
    assert "word/footnotes.xml" in z.namelist()
    assert names.index("updateFields") < names.index("footnotePr") < names.index("compat")
    ids = settings.xpath("w:footnotePr/w:footnote/@w:id", namespaces={"w": W})
    assert ids == ["-1", "0"]


def test_without_footnotes_neither_settings_entry_nor_part(doc, profile, tmp_path):
    apply_settings(doc, profile)
    attach_footnotes(doc, FootnoteCollector())
    z, settings = _saved_parts(doc, tmp_path / "t.docx")
    assert "footnotePr" not in [etree.QName(c).localname for c in settings]
    assert "word/footnotes.xml" not in z.namelist()
