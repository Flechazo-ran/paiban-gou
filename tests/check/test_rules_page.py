from docx.enum.section import WD_SECTION
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm

from paiban_gou.check.report import MANUAL
from paiban_gou.check.rules_page import check_page
from wording import says


def test_the_built_sample_has_correct_pages(docx_path, apply_rule):
    report = apply_rule(docx_path, check_page)
    assert report.findings == [] and report.undetermined == {}


def test_margin(edited, apply_rule):
    def change(doc):
        doc.sections[2].left_margin = Mm(20)

    report = apply_rule(edited(change), check_page)
    assert report.codes() == ["page.margin"]
    assert report.of("error")[0].message == "左边距是 20.0 mm，应为 25.0 mm"
    assert report.of("error")[0].where == "第 3 节"


def test_header_text_and_footer_page_field(edited, apply_rule):
    def change(doc):
        doc.sections[4].header.paragraphs[0].text = "别的页眉\t图清单"  # the right part is right for this section, the left part is not
        doc.sections[5].footer.paragraphs[0].text = ""

    assert sorted(apply_rule(edited(change), check_page).codes()) == ["page.header_text", "page.number_missing"]


def test_page_number_format_and_restart(edited, apply_rule):
    def change(doc):
        doc.sections[2]._sectPr.find(qn("w:pgNumType")).set(qn("w:fmt"), "decimal")  # a front section
        pg = doc.sections[8]._sectPr.find(qn("w:pgNumType"))  # chapter 2: its numbers should continue
        pg.set(qn("w:start"), "1")

    assert sorted(apply_rule(edited(change), check_page).codes()) == ["page.number_format", "page.number_restart"]


def test_a_long_chapter_name_is_listed_for_a_person(docx_path, apply_rule):
    def short_limit(ctx):  # the sample's chapter names are short: lower the limit instead of inventing a long title
        ctx.profile = ctx.profile.model_copy(update={"header": ctx.profile.header.model_copy(update={"max_right_chars": 4})})
        check_page(ctx)

    report = apply_rule(docx_path, short_limit)
    assert report.codes() == [] and set(report.codes(MANUAL)) == {"manual.long_header"}
    assert "超过 4 个字" in report.of(MANUAL)[0].message


def header_paragraph(doc, n):
    return doc.sections[n].header.paragraphs[0]._p


def test_the_right_part_of_the_header_is_the_name_of_its_part(edited, apply_rule):
    def change(doc):
        doc.sections[9].header.paragraphs[0].text = "北京印刷学院硕士学位论文\t别的章名"

    report = apply_rule(edited(change), check_page)
    assert report.codes() == ["page.header_right_text"]
    assert says(report.of("error")[0].message, "页眉右侧", "「别的章名」", "「实验与分析」")
    assert report.of("error")[0].where == "第 10 节"


def test_header_border_and_tab_stops(edited, apply_rule):
    def no_border(doc):
        header_paragraph(doc, 4).find(qn("w:pPr")).append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="nil"/></w:pBdr>'))

    def no_right_tab(doc):
        header_paragraph(doc, 5).find(qn("w:pPr")).append(
            parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="clear" w:pos="8504"/></w:tabs>'))

    def extra_tab(doc):
        header_paragraph(doc, 6).find(qn("w:pPr")).append(
            parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="center" w:pos="4252"/></w:tabs>'))

    assert apply_rule(edited(no_border), check_page).codes() == ["page.header_border"]
    assert apply_rule(edited(no_right_tab), check_page).codes() == ["page.header_tab"]
    assert apply_rule(edited(extra_tab), check_page).codes() == ["page.header_tab"]


def test_every_section_has_its_own_header_and_a_next_page_break(edited, apply_rule):
    def linked(doc):
        for ref in doc.sections[2]._sectPr.findall(qn("w:headerReference")):
            ref.getparent().remove(ref)

    def continuous(doc):
        doc.sections[3].start_type = WD_SECTION.CONTINUOUS

    report = apply_rule(edited(linked), check_page)
    assert report.codes() == ["page.header_linked"] and report.of("error")[0].where == "第 3 节"
    report = apply_rule(edited(continuous), check_page)
    assert report.codes() == ["page.section_type"] and report.of("error")[0].where == "第 4 节"
