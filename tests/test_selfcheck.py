import dataclasses
import re
import zipfile

from thesis_format.build.selfcheck import selfcheck


def test_selfcheck_passes_on_the_sample(built_sample):
    work, profile, result = built_sample
    assert selfcheck(work / "thesis.docx", profile, result.plans, result.lists) == []


def test_selfcheck_reports_wrong_section_count_header_and_format(built_sample):
    work, profile, result = built_sample
    plans = list(result.plans)
    problems = selfcheck(work / "thesis.docx", profile, plans[:-1], result.lists)
    assert any("节数是 14，应为 13" in p for p in problems)

    plans[1] = dataclasses.replace(plans[1], header_right="别的")
    plans[7] = dataclasses.replace(plans[7], num_fmt="upperRoman")
    problems = selfcheck(work / "thesis.docx", profile, plans, result.lists)
    assert any("第 2 节的页眉" in p for p in problems)
    assert any("第 8 节的页码格式不是 upperRoman" in p for p in problems)


def test_selfcheck_reports_unreadable_files(built_sample, tmp_path):
    _, profile, result = built_sample
    (tmp_path / "x.docx").write_bytes(b"not a zip")
    assert "无法重新打开" in selfcheck(tmp_path / "x.docx", profile, result.plans, result.lists)[0]


# ---- counter-examples: look-alikes must not pass for the real thing ----------


def tamper(src, dst, part, edit):
    """Copy a docx, replacing the text of one part with ``edit(text)``."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == part:
                data = edit(data.decode("utf-8")).encode("utf-8")
            zout.writestr(item, data)
    return dst


def test_plain_text_page_in_a_footer_is_not_a_page_field(built_sample, tmp_path):
    work, profile, result = built_sample
    fake = lambda xml: re.sub(r"<w:p>.*</w:p>", '<w:p><w:r><w:t>PAGE</w:t></w:r></w:p>', xml, flags=re.S)  # noqa: E731
    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/footer1.xml", fake)
    problems = selfcheck(path, profile, result.plans, result.lists)
    assert problems == ["第 1 节的页脚没有完整的 PAGE 域（begin、separate、end）"]


def test_page_field_without_end_is_incomplete(built_sample, tmp_path):
    work, profile, result = built_sample
    drop_end = lambda xml: xml.replace('<w:fldChar w:fldCharType="end"/>', "")  # noqa: E731
    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/footer2.xml", drop_end)
    assert selfcheck(path, profile, result.plans, result.lists) == ["第 2 节的页脚没有完整的 PAGE 域（begin、separate、end）"]


def test_plain_text_toc_in_the_body_is_not_a_toc_field(built_sample, tmp_path):
    work, profile, result = built_sample

    def edit(xml):
        xml = xml.replace(" TOC \\o &quot;1-3&quot;", " NOTTOC").replace(' TOC \\o "1-3"', " NOTTOC")
        return xml.replace("</w:body>", '<w:p><w:r><w:t>TOC \\o "1-3"</w:t></w:r></w:p></w:body>')

    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/document.xml", edit)
    problems = selfcheck(path, profile, result.plans, result.lists)
    assert any("没有完整的目录域" in p for p in problems), problems


def test_toc_field_without_separate_is_incomplete(built_sample, tmp_path):
    work, profile, result = built_sample

    def edit(xml):  # remove the separate of the first field in the body, which is the main TOC
        marker = '<w:fldChar w:fldCharType="separate"/>'
        return xml.replace(marker, "", 1) if "TOC \\o" in xml else xml

    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/document.xml", edit)
    problems = selfcheck(path, profile, result.plans, result.lists)
    assert any("没有完整的目录域" in p for p in problems), problems


def test_update_fields_switched_off_is_reported(built_sample, tmp_path):
    work, profile, result = built_sample
    off = lambda xml: xml.replace('<w:updateFields w:val="true"/>', '<w:updateFields w:val="false"/>')  # noqa: E731
    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/settings.xml", off)
    assert selfcheck(path, profile, result.plans, result.lists) == ["settings.xml 里的 updateFields 没有打开"]


def test_missing_declaration_tc_entry_is_reported(built_sample, tmp_path):
    work, profile, result = built_sample
    drop = lambda xml: xml.replace("TC &quot;", "XX &quot;").replace('TC "', 'XX "')  # noqa: E731
    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/document.xml", drop)
    problems = selfcheck(path, profile, result.plans, result.lists)
    assert any("缺少目录条目的 TC 域" in p for p in problems), problems


def test_footer_linked_to_the_previous_section_is_reported(built_sample, tmp_path):
    work, profile, result = built_sample

    def unlink_third(xml):  # drop the footer reference of the third section: it now inherits the second
        refs = list(re.finditer(r"<w:footerReference [^>]*/>", xml))
        return xml[: refs[2].start()] + xml[refs[2].end():]

    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/document.xml", unlink_third)
    assert selfcheck(path, profile, result.plans, result.lists) == ["第 3 节的页脚链接到了前一节"]


def test_enabled_lists_need_their_own_toc_t_field(built_sample, tmp_path):
    work, profile, result = built_sample
    assert result.lists == ["figures", "tables", "symbols"]
    rename = lambda xml: xml.replace('\\t &quot;表题,1&quot;', "\\t &quot;别的,1&quot;").replace('\\t "表题,1"', '\\t "别的,1"')  # noqa: E731
    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/document.xml", rename)
    problems = selfcheck(path, profile, result.plans, result.lists)
    assert len(problems) == 1 and "表清单" in problems[0] and "TOC \\h \\z \\t" in problems[0]
    # a list that is switched off needs no field
    assert selfcheck(path, profile, result.plans, ["figures"]) == []


def test_attached_template_in_settings_is_reported(built_sample, tmp_path):
    work, profile, result = built_sample
    add = lambda xml: xml.replace("<w:zoom", '<w:attachedTemplate r:id="rId9"/><w:zoom')  # noqa: E731
    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/settings.xml", add)
    assert "settings.xml 里有 attachedTemplate" in selfcheck(path, profile, result.plans, result.lists)
