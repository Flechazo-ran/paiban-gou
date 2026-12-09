import zipfile

import pytest
from docx.oxml.ns import qn

from paiban_gou.layout.package import new_document, save_document
from paiban_gou.layout.settings import apply_settings
from paiban_gou.layout.styles import STYLE_IDS, build_styles, profile_style_ids
from paiban_gou.profile import load_profile


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


@pytest.fixture()
def doc(profile):
    d = new_document()
    build_styles(d, profile)
    apply_settings(d, profile)
    return d


def style(doc, sid):
    return doc.styles.element.xpath(f'w:style[@w:styleId="{sid}"]')[0]


def test_every_paragraph_style_has_four_font_slots(doc):
    for sid in profile_style_ids(load_profile("bigc")).values():
        fonts = style(doc, sid).find(qn("w:rPr")).find(qn("w:rFonts"))
        for slot in ("ascii", "hAnsi", "eastAsia", "cs"):
            assert fonts.get(qn(f"w:{slot}")), (sid, slot)
        assert fonts.get(qn("w:ascii")) == "Times New Roman"


def test_no_theme_font_reference_anywhere(doc):
    xml = doc.styles.element.xml
    assert "Theme" not in xml and "theme" not in xml


def test_heading_1_is_san_hao_heiti_centered(doc):
    s = style(doc, "Heading1")
    fonts = s.find(qn("w:rPr")).find(qn("w:rFonts"))
    assert fonts.get(qn("w:eastAsia")) == "黑体"
    assert s.find(qn("w:rPr")).find(qn("w:sz")).get(qn("w:val")) == "32"
    spacing = s.find(qn("w:pPr")).find(qn("w:spacing"))
    assert (spacing.get(qn("w:before")), spacing.get(qn("w:after"))) == ("480", "360")
    assert spacing.get(qn("w:lineRule")) == "auto" and spacing.get(qn("w:line")) == "240"
    assert s.find(qn("w:pPr")).find(qn("w:jc")).get(qn("w:val")) == "center"
    assert s.find(qn("w:pPr")).find(qn("w:outlineLvl")).get(qn("w:val")) == "0"
    assert s.find(qn("w:pPr")).find(qn("w:keepNext")) is not None


def test_body_has_char_and_twip_first_line_indent(doc):
    ppr = style(doc, "ThesisBody").find(qn("w:pPr"))
    ind = ppr.find(qn("w:ind"))
    assert ind.get(qn("w:firstLineChars")) == "200"
    assert ind.get(qn("w:firstLine")) == "480"
    spacing = ppr.find(qn("w:spacing"))
    assert (spacing.get(qn("w:line")), spacing.get(qn("w:lineRule"))) == ("400", "exact")
    assert ppr.find(qn("w:jc")).get(qn("w:val")) == "both"


def test_toc_styles_use_builtin_names_and_indents(doc):
    names = [style(doc, f"TOC{i}").find(qn("w:name")).get(qn("w:val")) for i in (1, 2, 3)]
    assert names == ["toc 1", "toc 2", "toc 3"]
    ind2 = style(doc, "TOC2").find(qn("w:pPr")).find(qn("w:ind"))
    ind3 = style(doc, "TOC3").find(qn("w:pPr")).find(qn("w:ind"))
    assert (ind2.get(qn("w:leftChars")), ind2.get(qn("w:left"))) == ("200", "480")
    assert (ind3.get(qn("w:leftChars")), ind3.get(qn("w:left"))) == ("400", "960")
    tab = style(doc, "TOC1").find(qn("w:pPr")).find(qn("w:tabs")).find(qn("w:tab"))
    assert (tab.get(qn("w:val")), tab.get(qn("w:leader")), tab.get(qn("w:pos"))) == ("right", "dot", "8504")
    spacing = style(doc, "TOC1").find(qn("w:pPr")).find(qn("w:spacing"))
    assert spacing.get(qn("w:before")) == "120"


def test_header_style_clears_inherited_tabs_and_sets_right_tab(doc):
    tabs = style(doc, "Header").find(qn("w:pPr")).find(qn("w:tabs"))
    got = [(t.get(qn("w:val")), t.get(qn("w:pos"))) for t in tabs]
    assert got == [("clear", "4320"), ("right", "8504"), ("clear", "8640")]  # sorted by position


def test_reference_tiers_have_hanging_indents(doc):
    got = []
    for i in (1, 2, 3):
        ind = style(doc, f"ThesisReference{i}").find(qn("w:pPr")).find(qn("w:ind"))
        got.append((ind.get(qn("w:left")), ind.get(qn("w:hanging"))))
    assert got == [("363", "363"), ("420", "420"), ("510", "510")]


def test_after_table_variant_adds_space_before(doc):
    spacing = style(doc, "ThesisBodyAfterTable").find(qn("w:pPr")).find(qn("w:spacing"))
    assert spacing.get(qn("w:before")) == "400"


def test_footnote_reference_is_superscript_character_style(doc):
    s = style(doc, "FootnoteReference")
    assert s.get(qn("w:type")) == "character"
    assert s.find(qn("w:rPr")).find(qn("w:vertAlign")).get(qn("w:val")) == "superscript"


def test_settings_update_fields_and_compat(doc):
    xml = doc.settings.element.xml
    assert '<w:updateFields w:val="true"/>' in xml
    assert 'w:name="compatibilityMode"' in xml and 'w:val="15"' in xml
    assert "attachedTemplate" not in xml


def test_save_is_deterministic(doc, tmp_path):
    save_document(doc, tmp_path / "a.docx")
    save_document(doc, tmp_path / "b.docx")
    assert (tmp_path / "a.docx").read_bytes() == (tmp_path / "b.docx").read_bytes()
    names = zipfile.ZipFile(tmp_path / "a.docx").namelist()
    assert names[0] == "[Content_Types].xml"
    assert not any("theme" in n or "thumbnail" in n for n in names)


def test_header_style_has_half_point_bottom_border(doc):
    bottom = style(doc, "Header").find(qn("w:pPr")).find(qn("w:pBdr")).find(qn("w:bottom"))
    assert (bottom.get(qn("w:val")), bottom.get(qn("w:sz"))) == ("single", "4")
    assert style(doc, "Footer").find(qn("w:pPr")).find(qn("w:pBdr")) is None


def test_figure_style_is_single_spaced_centered_and_kept_with_the_caption(doc):
    ppr = style(doc, "ThesisFigure").find(qn("w:pPr"))
    spacing = ppr.find(qn("w:spacing"))
    assert (spacing.get(qn("w:line")), spacing.get(qn("w:lineRule"))) == ("240", "auto")
    assert (spacing.get(qn("w:before")), spacing.get(qn("w:after"))) == ("400", "0")
    assert ppr.find(qn("w:keepNext")) is not None
    assert ppr.find(qn("w:jc")).get(qn("w:val")) == "center"
    caption = style(doc, "FigureCaption").find(qn("w:pPr")).find(qn("w:spacing"))
    assert caption.get(qn("w:after")) == "400"


def test_footer_and_equation_styles(doc):
    footer = style(doc, "Footer")
    assert footer.find(qn("w:rPr")).find(qn("w:sz")).get(qn("w:val")) == "18"  # 小五
    assert footer.find(qn("w:pPr")).find(qn("w:ind")) is None  # no first-line indent
    assert footer.find(qn("w:pPr")).find(qn("w:jc")).get(qn("w:val")) == "center"
    eq = style(doc, "ThesisEquation").find(qn("w:pPr"))
    assert eq.find(qn("w:spacing")).get(qn("w:lineRule")) == "auto"  # not the body's exact 20 pt
    tabs = [(t.get(qn("w:val")), t.get(qn("w:pos"))) for t in eq.find(qn("w:tabs"))]
    assert tabs == [("center", "4252"), ("right", "8504")]


def test_inline_formula_variants_use_an_at_least_line_height(doc):
    def spacing(sid):
        return style(doc, sid).find(qn("w:pPr")).find(qn("w:spacing"))

    for sid, line in (("ThesisBody", "400"), ("ThesisBodyAfterTable", "400"),
                      ("ThesisAppendixBody", "320")):
        assert (spacing(sid).get(qn("w:line")), spacing(sid).get(qn("w:lineRule"))) == (line, "exact")
    for sid, line in (("ThesisBodyMath", "400"), ("ThesisBodyAfterTableMath", "400"),
                      ("ThesisAppendixBodyMath", "320"), ("ThesisAppendixBodyAfterTableMath", "320")):
        assert (spacing(sid).get(qn("w:line")), spacing(sid).get(qn("w:lineRule"))) == (line, "atLeast")
    assert spacing("ThesisBodyAfterTableMath").get(qn("w:before")) == "400"
    assert spacing("ThesisBodyMath").get(qn("w:before")) == "0"
    ind = style(doc, "ThesisBodyMath").find(qn("w:pPr")).find(qn("w:ind"))
    assert ind.get(qn("w:firstLineChars")) == "200"  # everything else is the same as the body style


def test_appendix_title_follows_the_heading_spacing_of_the_design(doc):
    spacing = style(doc, "AppendixTitle").find(qn("w:pPr")).find(qn("w:spacing"))
    assert (spacing.get(qn("w:before")), spacing.get(qn("w:after"))) == ("480", "360")  # 24 pt / 18 pt


def test_equation_gap_style_is_one_point_high(doc):
    gap = style(doc, "ThesisEquationGap")
    spacing = gap.find(qn("w:pPr")).find(qn("w:spacing"))
    assert (spacing.get(qn("w:line")), spacing.get(qn("w:lineRule"))) == ("20", "exact")  # 1 pt
    assert gap.find(qn("w:rPr")).find(qn("w:sz")).get(qn("w:val")) == "2"


def test_footnote_reference_has_no_font_size_so_it_inherits_the_context(doc):
    rpr = style(doc, "FootnoteReference").find(qn("w:rPr"))
    assert rpr.find(qn("w:sz")) is None and rpr.find(qn("w:szCs")) is None


def test_equation_table_cells_have_the_same_spacing_as_an_equation_paragraph(doc):
    def spacing(sid):
        sp = style(doc, sid).find(qn("w:pPr")).find(qn("w:spacing"))
        return sp.get(qn("w:before")), sp.get(qn("w:after"))

    assert spacing("ThesisEquation") == ("120", "120")
    assert spacing("ThesisEquationCell") == spacing("ThesisEquation")
    assert spacing("ThesisEquationNumber") == spacing("ThesisEquation")


def test_saved_zip_entries_declare_unix_as_creating_system_on_any_platform(doc, tmp_path, monkeypatch):
    import sys

    monkeypatch.setattr(sys, "platform", "win32")  # ZipInfo would otherwise record 0 (FAT)
    save_document(doc, tmp_path / "t.docx")
    with zipfile.ZipFile(tmp_path / "t.docx") as z:
        assert {info.create_system for info in z.infolist()} == {3}
