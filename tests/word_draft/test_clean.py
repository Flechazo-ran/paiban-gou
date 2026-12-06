from docx import Document
from docx.oxml import parse_xml
from docx_samples import NS, _fresh_document

from thesis_format.analyze.docx_reader import W
from thesis_format.build.docx_clean import (
    StyleMap, clean_note_part, clean_paragraph, clean_run, fix_numbering, replace_styles,
)
from thesis_format.layout.styles import STYLE_IDS
from thesis_format.profile import load_profile


def el(xml: str):
    return parse_xml(f"<w:wrapper {NS}>{xml}</w:wrapper>")[0]


def children(node) -> list[str]:
    return [c.tag.split("}")[1] for c in node]


def style_map(**ids) -> StyleMap:
    names = {"a3": "hyperlink", "fn": "footnote reference", "x": "red text"}
    return StyleMap(ids={"a3": "Hyperlink", "fn": "FootnoteReference", "x": "x"}, names=names,
                    final_ids={"Hyperlink", "FootnoteReference", "x"})


# ----- runs ------------------------------------------------------------------------------------

def test_a_run_keeps_only_what_carries_meaning_and_in_schema_order():
    run = el('<w:r><w:rPr><w:rFonts w:ascii="Arial" w:asciiTheme="majorHAnsi"/><w:b/><w:bCs/><w:i/><w:color w:val="FF0000"/>'
             '<w:sz w:val="40"/><w:u w:val="single"/><w:vertAlign w:val="subscript"/><w:lang w:val="en-US"/></w:rPr><w:t>x</w:t></w:r>')
    clean_run(run, style_map())
    assert children(run.find(W + "rPr")) == ["b", "bCs", "i", "u", "vertAlign"]


def test_an_explicit_not_bold_is_kept_but_an_underline_of_none_and_a_baseline_alignment_are_dropped():
    """"Not bold" says something (the paragraph style may be bold); "no underline" and "baseline" say nothing."""
    run = el('<w:r><w:rPr><w:b w:val="0"/><w:bCs w:val="0"/><w:i w:val="false"/><w:u w:val="none"/><w:vertAlign w:val="baseline"/></w:rPr><w:t>x</w:t></w:r>')
    clean_run(run, style_map())
    assert [(c.tag.split("}")[1], c.get(W + "val")) for c in run.find(W + "rPr")] == [("b", "0"), ("bCs", "0"), ("i", "false")]


def test_what_a_dropped_character_style_said_becomes_direct_formatting():
    styles = style_map()
    styles.effects["sup"] = {"b": True, "i": True, "u": el('<w:u w:val="single"/>'), "vert": "superscript"}
    styles.names["sup"], styles.ids["sup"] = "my superscript", "sup"
    run = el('<w:r><w:rPr><w:rStyle w:val="sup"/><w:sz w:val="40"/></w:rPr><w:t>2</w:t></w:r>')
    clean_run(run, styles)
    assert [c.tag.split("}")[1] for c in run.find(W + "rPr")] == ["b", "bCs", "i", "iCs", "u", "vertAlign"]
    assert run.find(f"{W}rPr/{W}vertAlign").get(W + "val") == "superscript" and run.find(f"{W}rPr/{W}rStyle") is None
    # a direct value beats the style: the style says bold, the run says "not bold"
    run = el('<w:r><w:rPr><w:rStyle w:val="sup"/><w:b w:val="0"/></w:rPr><w:t>2</w:t></w:r>')
    clean_run(run, styles)
    assert run.find(f"{W}rPr/{W}b").get(W + "val") == "0"


def test_a_list_that_the_paragraph_style_numbers_is_written_back_as_a_direct_list_reference():
    doc = Document()
    sheet = doc.styles.element
    sheet.append(parse_xml(f'<w:style {NS} w:type="paragraph" w:styleId="MyList"><w:name w:val="my list"/><w:basedOn w:val="Normal"/>'
                           '<w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="4"/></w:numPr></w:pPr></w:style>'))
    sheet.append(parse_xml(f'<w:style {NS} w:type="paragraph" w:styleId="Child"><w:name w:val="child"/><w:basedOn w:val="MyList"/></w:style>'))
    sheet.append(parse_xml(f'<w:style {NS} w:type="paragraph" w:styleId="Off"><w:name w:val="off"/><w:basedOn w:val="MyList"/>'
                           '<w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style>'))
    styles = replace_styles(doc, load_profile("bigc"))
    for style_id, expected in (("MyList", ("1", "4")), ("Child", ("1", "4"))):
        p = el(f'<w:p><w:pPr><w:pStyle w:val="{style_id}"/></w:pPr><w:r><w:t>项</w:t></w:r></w:p>')
        clean_paragraph(p, "ThesisBody", styles, keep_numbering=True)
        num = p.find(f"{W}pPr/{W}numPr")
        assert (num.find(W + "ilvl").get(W + "val"), num.find(W + "numId").get(W + "val")) == expected, style_id
    p = el('<w:p><w:pPr><w:pStyle w:val="Off"/></w:pPr><w:r><w:t>项</w:t></w:r></w:p>')
    clean_paragraph(p, "ThesisBody", styles, keep_numbering=True)
    assert p.find(f"{W}pPr/{W}numPr") is None  # numId 0 switches the list off
    p = el('<w:p><w:pPr><w:pStyle w:val="MyList"/></w:pPr><w:r><w:t>项</w:t></w:r></w:p>')
    clean_paragraph(p, "Heading1", styles)  # a heading does not keep a list
    assert p.find(f"{W}pPr/{W}numPr") is None


def test_clean_paragraph_does_not_touch_the_runs_of_a_text_box():
    p = el('<w:p><w:r><w:rPr><w:sz w:val="44"/></w:rPr><w:t>外</w:t></w:r><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>'
           '<w:txbxContent><w:p><w:r><w:rPr><w:sz w:val="40"/><w:color w:val="FF0000"/></w:rPr><w:t>框内</w:t></w:r></w:p></w:txbxContent>'
           '</w:drawing></mc:Choice></mc:AlternateContent></w:r></w:p>')
    clean_paragraph(p, "ThesisBody", style_map())
    inner = [r for r in p.iter(W + "r") if r.find(W + "t") is not None]
    assert inner[0].find(W + "rPr") is None  # the outer run is cleaned
    assert inner[1].find(f"{W}rPr/{W}sz").get(W + "val") == "40" and inner[1].find(f"{W}rPr/{W}color") is not None


def test_character_styles_are_mapped_by_name_and_unknown_ones_are_dropped():
    link = el('<w:r><w:rPr><w:rStyle w:val="a3"/><w:color w:val="0000FF"/></w:rPr><w:t>x</w:t></w:r>')
    clean_run(link, style_map())
    assert link.find(f"{W}rPr/{W}rStyle").get(W + "val") == "Hyperlink" and len(link.find(W + "rPr")) == 1
    red = el('<w:r><w:rPr><w:rStyle w:val="x"/></w:rPr><w:t>x</w:t></w:r>')
    clean_run(red, style_map())
    assert red.find(W + "rPr") is None


def test_note_marks_always_get_the_footnote_reference_style():
    run = el('<w:r><w:rPr><w:vertAlign w:val="superscript"/><w:sz w:val="40"/></w:rPr><w:footnoteReference w:id="1"/></w:r>')
    clean_run(run, style_map())
    assert children(run.find(W + "rPr")) == ["rStyle"] and run.find(f"{W}rPr/{W}rStyle").get(W + "val") == "FootnoteReference"


# ----- paragraphs ------------------------------------------------------------------------------

def test_a_paragraph_keeps_its_style_and_optionally_its_list_reference_and_loses_page_breaks():
    xml = ('<w:p><w:pPr><w:pStyle w:val="Old"/><w:keepNext/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>'
           '<w:spacing w:line="360"/><w:jc w:val="center"/><w:rPr><w:b/></w:rPr><w:sectPr/></w:pPr>'
           '<w:r><w:br w:type="page"/></w:r><w:r><w:rPr><w:sz w:val="30"/></w:rPr><w:t>字</w:t></w:r></w:p>')
    p = el(xml)
    clean_paragraph(p, "ThesisBody", style_map())
    assert children(p.find(W + "pPr")) == ["pStyle"] and p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisBody"
    assert len(list(p.iter(W + "r"))) == 1 and p.find(f".//{W}br") is None and p.find(f".//{W}sz") is None
    p = el(xml)
    clean_paragraph(p, "ThesisBody", style_map(), keep_numbering=True)
    assert children(p.find(W + "pPr")) == ["pStyle", "numPr"]


def test_inline_content_is_not_touched_by_cleaning():
    p = el('<w:p><w:r><w:drawing/></w:r><m:oMath><m:r><w:rPr><w:rFonts w:ascii="Cambria Math"/></w:rPr><m:t>x</m:t></m:r></m:oMath>'
           '<w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>')
    clean_paragraph(p, "ThesisBody", style_map())
    assert p.find(f".//{W}drawing") is not None and p.find(f".//{W}fldChar") is not None
    assert p.find(f".//{W}rFonts") is not None  # math runs keep their own fonts


def test_notes_get_one_style_and_the_separators_are_left_alone():
    root = el('<w:footnotes><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
              '<w:footnote w:id="1"><w:p><w:pPr><w:spacing w:line="360"/></w:pPr><w:r><w:rPr><w:sz w:val="40"/></w:rPr>'
              '<w:footnoteRef/></w:r><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>注</w:t></w:r></w:p></w:footnote></w:footnotes>')
    clean_note_part(root, style_map())
    sep, note = root.findall(W + "footnote")
    assert sep.find(f".//{W}pPr") is None
    assert note.find(f".//{W}pStyle").get(W + "val") == "FootnoteText" and note.find(f".//{W}color") is None
    assert note.find(f".//{W}rStyle").get(W + "val") == "FootnoteReference"


# ----- the style sheet -------------------------------------------------------------------------

def test_replace_styles_writes_the_profile_styles_and_keeps_the_drafts_other_styles(tmp_path):
    profile = load_profile("bigc")
    doc = _fresh_document()
    styles = replace_styles(doc, profile)
    sheet = doc.styles.element
    ids = [s.get(W + "styleId") for s in sheet.findall(W + "style")]
    assert len(ids) == len(set(ids))  # no id twice
    for sid in STYLE_IDS.values():
        assert sid in ids
    # the draft's own style "我的正文" stays, without theme fonts; Word's built-ins that we redefine do not come back
    kept = sheet.xpath('w:style[@w:styleId="MyBody"]')[0]
    assert kept.find(f".//{W}rFonts").get(W + "ascii") == "Arial" and kept.find(f".//{W}rFonts").get(W + "asciiTheme") is None
    defaults = [s.get(W + "type") for s in sheet.findall(W + "style") if s.get(W + "default") == "1"]
    assert sorted(defaults) == ["character", "numbering", "paragraph", "table"]  # one default style per type
    assert not [a for a in sheet.iter(W + "rFonts") if a.get(W + "asciiTheme") or a.get(W + "eastAsiaTheme")]
    assert sheet.find(W + "latentStyles") is None
    # the id "a3" of the draft's Hyperlink style now means our Hyperlink; unknown names keep their id
    assert styles.ids["a3"] == "Hyperlink" and styles.ids["MyBody"] == "MyBody" and styles.ids["Heading1"] == "Heading1"
    assert styles.run_style("a3") == "Hyperlink"
    # every basedOn / next / link points at a style that exists
    for style in sheet.findall(W + "style"):
        for tag in ("basedOn", "next", "link"):
            ref = style.find(W + tag)
            assert ref is None or ref.get(W + "val") in ids, (style.get(W + "styleId"), tag)


def test_a_draft_style_with_the_id_of_one_of_ours_but_another_meaning_is_dropped():
    doc = Document()
    doc.styles.element.append(parse_xml(f'<w:style {NS} w:type="paragraph" w:styleId="ThesisBody"><w:name w:val="别的"/></w:style>'))
    styles = replace_styles(doc, load_profile("bigc"))
    assert styles.ids["ThesisBody"] is None
    assert len(doc.styles.element.xpath('w:style[@w:styleId="ThesisBody"]')) == 1


def test_style_ids_as_chinese_word_writes_them_are_mapped_by_name(tmp_path):
    """Word for Chinese systems saves "Normal" as id "a" and "heading 1" as id "1"; names are the same."""
    doc = Document()
    renames = {"Normal": "a", "Heading1": "1", "Heading2": "2"}
    sheet = doc.styles.element
    for style in sheet.findall(W + "style"):
        if style.get(W + "styleId") in renames:
            style.set(W + "styleId", renames[style.get(W + "styleId")])
        for tag in ("basedOn", "next", "link"):
            ref = style.find(W + tag)
            if ref is not None and ref.get(W + "val") in renames:
                ref.set(W + "val", renames[ref.get(W + "val")])
    styles = replace_styles(doc, load_profile("bigc"))
    assert styles.ids["a"] == "Normal" and styles.ids["1"] == "Heading1" and styles.ids["2"] == "Heading2"
    ids = [s.get(W + "styleId") for s in sheet.findall(W + "style")]
    assert len(ids) == len(set(ids)) and "a" not in ids and "1" not in ids
    assert sorted(s.get(W + "type") for s in sheet.findall(W + "style") if s.get(W + "default") == "1") == [
        "character", "numbering", "paragraph", "table"]
    for style in sheet.findall(W + "style"):  # nothing points at the ids that are gone
        for tag in ("basedOn", "next", "link"):
            ref = style.find(W + tag)
            assert ref is None or ref.get(W + "val") in ids


def test_list_levels_keep_the_link_to_a_style_that_survives_and_lose_links_to_dead_or_generated_styles():
    """A level linked to a generated style (Heading 1) must not stay: left in, Word could number the new headings."""
    doc = _fresh_document()
    numbering = doc.part.numbering_part.element
    levels = list(numbering.iter(W + "lvl"))[:3]
    for level, target in zip(levels, ("MyBody", "Heading1", "Nope")):
        for old in level.findall(W + "pStyle"):
            level.remove(old)
        level.append(parse_xml(f'<w:pStyle {NS} w:val="{target}"/>'))
    fix_numbering(doc, replace_styles(doc, load_profile("bigc")))
    links = [[c.get(W + "val") for c in level.findall(W + "pStyle")] for level in levels]
    assert links == [["MyBody"], [], []]
    assert not [r for r in numbering.iter(W + "rFonts") if r.get(W + "asciiTheme")]
