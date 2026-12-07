import json

from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from thesis_format.analyze.docx_analyzer import analyze_docx
from thesis_format.analyze.docx_reader import body_blocks
from thesis_format.check.context import build_context
from thesis_format.check.report import WARNING, Report


def context(path, profile, structure=None):
    return build_context(path, profile, structure, Report(source=path.name, school="bigc"))


def test_blocks_carry_role_chapter_section_and_place(built_sample):
    work, profile, _ = built_sample
    ctx = context(work / "thesis.docx", profile)
    assert ctx.has_roles and len(ctx.blocks) == 94
    chapter = ctx.blocks[20]
    assert (chapter.index, chapter.role) == (21, "heading_1")
    assert ctx.blocks[22].chapter == "第1章 引言"  # the nearest chapter heading, blanks collapsed
    assert (ctx.blocks[3].section, ctx.blocks[4].section) == (1, 2)  # block 4 ends section 1
    assert not ctx.blocks[22].in_appendix and ctx.blocks[77].in_appendix  # 附录A 的内容
    assert not ctx.blocks[81].in_appendix  # 致谢 ends the appendix
    assert ctx.blocks[22].where == "第 23 块「印刷品在生产过程中容易出现墨…」（第1章 引言）"
    assert ctx.report.roles_from == "自动识别（analyze）"


def test_a_matching_structure_json_gives_the_roles(built_sample, tmp_path):
    work, profile, _ = built_sample
    structure = tmp_path / "s.json"
    analyze_docx(work / "thesis.docx", structure)
    data = json.loads(structure.read_text(encoding="utf-8"))
    data["blocks"][22].update(role="list_item", confirmed=True)
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    ctx = context(work / "thesis.docx", profile, structure)
    assert ctx.blocks[22].role == "list_item" and ctx.blocks[22].confirmed
    assert "s.json" in ctx.report.roles_from and "1 个块已人工确认" in ctx.report.roles_from


def test_a_structure_json_of_another_file_is_ignored_with_a_warning(built_sample, tmp_path):
    work, profile, _ = built_sample
    structure = tmp_path / "s.json"
    analyze_docx(work / "thesis.docx", structure)
    data = json.loads(structure.read_text(encoding="utf-8"))
    data["sha256"] = "0" * 64
    structure.write_text(json.dumps(data), encoding="utf-8")
    ctx = context(work / "thesis.docx", profile, structure)
    assert ctx.has_roles and ctx.report.roles_from == "自动识别（analyze）"
    assert ctx.report.codes(WARNING) == ["roles.structure_mismatch"]


def test_a_file_the_analyzer_refuses_has_no_roles(edited, built_sample):
    _, profile, _ = built_sample

    def add_revision(doc):
        paragraph = body_blocks(doc)[22]
        paragraph.append(parse_xml(
            f'<w:ins {nsdecls("w")} w:id="901" w:author="a" w:date="2026-01-01T00:00:00Z"><w:r><w:t>新</w:t></w:r></w:ins>'))

    ctx = context(edited(add_revision), profile)
    assert not ctx.has_roles and len(ctx.blocks) == 94
    assert {b.role for b in ctx.blocks} == {"unknown"}
    assert ctx.report.codes(WARNING) == ["roles.unavailable"]
