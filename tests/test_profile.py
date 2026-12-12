from pathlib import Path

import pytest

from paiban_gou.profile import (
    FONT_SIZE_PT,
    Length,
    ProfileError,
    load_profile,
    parse_font_size,
    parse_length,
    schools_dir,
)


def test_font_size_table_is_complete():
    assert FONT_SIZE_PT == {
        "初号": 42, "小初": 36, "一号": 26, "小一": 24, "二号": 22, "小二": 18,
        "三号": 16, "小三": 15, "四号": 14, "小四": 12, "五号": 10.5, "小五": 9,
        "六号": 7.5, "小六": 6.5, "七号": 5.5, "八号": 5,
    }


@pytest.mark.parametrize(
    "text,expected",
    [("小四", 12), ("三号", 16), ("五号", 10.5), ("12pt", 12), ("10.5磅", 10.5), (9, 9)],
)
def test_parse_font_size(text, expected):
    assert parse_font_size(text) == expected


@pytest.mark.parametrize("bad", ["小七", "四号字", "12.3pt", "0pt", None])
def test_parse_font_size_rejects(bad):
    with pytest.raises(ValueError):
        parse_font_size(bad)


@pytest.mark.parametrize(
    "text,twips",
    [("25mm", 1417), ("150mm", 8504), ("0.5pt", 10), ("20磅", 400), ("0.64cm", 363), ("30mm", 1701)],
)
def test_length_to_twips(text, twips):
    assert parse_length(text).twips() == twips


def test_char_length_needs_font_size():
    two = parse_length("2字符")
    assert two == Length(2, "char")
    assert two.twips(12) == 480  # 2 chars of 小四 = 24 pt = 480 twips
    assert two.twips(10.5) == 420
    with pytest.raises(ValueError):
        two.twips()


@pytest.mark.parametrize("bad", ["25", "25 inch", 25, "mm"])
def test_parse_length_rejects(bad):
    with pytest.raises(ValueError):
        parse_length(bad)


def test_load_bigc():
    p = load_profile("bigc")
    assert p.page.text_width.mm() == pytest.approx(150)
    assert p.twips(p.page.margin_top) == 1701
    assert p.twips(p.page.gutter) == 567
    assert p.styles["heading_1"].size == 16
    assert p.styles["body"].line == Length(20, "pt")
    assert p.twips(p.styles["body"].first_line, "body") == 480
    assert p.references.tier_index(9) == 0
    assert p.references.tier_index(10) == 1
    assert p.references.tier_index(99) == 1
    assert p.references.tier_index(100) == 2
    assert [f.kind for f in p.declaration.fragments][:2] == ["title", "para"]


def _write_variant(tmp_path: Path, old: str, new: str) -> Path:
    src = schools_dir() / "bigc" / "master"
    for f in ("profile.yaml", "declaration.example.yaml"):
        text = (src / f).read_text(encoding="utf-8")
        if f == "profile.yaml":
            assert old in text
            text = text.replace(old, new, 1)
        (tmp_path / f).write_text(text, encoding="utf-8")
    return tmp_path / "profile.yaml"


def test_error_names_key_and_line(tmp_path):
    path = _write_variant(tmp_path, "margin_top: 30mm", "margin_top: 30")
    with pytest.raises(ProfileError) as info:
        load_profile(path)
    issue = info.value.issues[0]
    line = path.read_text(encoding="utf-8").splitlines().index("  margin_top: 30") + 1
    assert issue.key == "page.margin_top"
    assert issue.line == line
    assert f"profile.yaml:{line}: page.margin_top" in str(info.value)


def test_error_on_bad_font_size(tmp_path):
    path = _write_variant(tmp_path, "size: 三号, font: heading, align: center, line: single, before: 24pt, after: 18pt, outline_level: 1", "size: 三号字, font: heading, align: center, line: single, before: 24pt, after: 18pt, outline_level: 1")
    with pytest.raises(ProfileError) as info:
        load_profile(path)
    assert info.value.issues[0].key == "styles.heading_1.size"


def test_error_on_unknown_key_and_missing_key(tmp_path):
    path = _write_variant(tmp_path, "gutter: 10mm", "gutter: 10mm\n  gutterr: 1mm")
    with pytest.raises(ProfileError) as info:
        load_profile(path)
    assert any(i.key == "page.gutterr" and i.message == "不认识的键" for i in info.value.issues)

    path = _write_variant(tmp_path, "  gutter: 10mm\n", "")
    with pytest.raises(ProfileError) as info:
        load_profile(path)
    assert any(i.key == "page.gutter" and i.message == "缺少必填项" for i in info.value.issues)


def test_tab_beyond_text_width_is_rejected(tmp_path):
    path = _write_variant(tmp_path, "tabs: [{pos: 150mm, align: right}], clear_tabs", "tabs: [{pos: 160mm, align: right}], clear_tabs")
    with pytest.raises(ProfileError) as info:
        load_profile(path)
    assert "版心宽度" in str(info.value)


def test_numbering_placeholder_check(tmp_path):
    path = _write_variant(tmp_path, 'figure: "图{chapter}-{n}"', 'figure: "图{chap}-{n}"')
    with pytest.raises(ProfileError) as info:
        load_profile(path)
    assert info.value.issues[0].key == "numbering"


def test_declaration_title_cannot_use_both_toc_entry_and_in_toc(tmp_path):
    src = schools_dir() / "bigc" / "master"
    (tmp_path / "profile.yaml").write_text((src / "profile.yaml").read_text(encoding="utf-8"), encoding="utf-8")
    text = (src / "declaration.example.yaml").read_text(encoding="utf-8")
    old = "{kind: title, text: 独创性声明, toc_entry: 独创性声明和学位论文授权使用声明}"
    assert old in text
    (tmp_path / "declaration.example.yaml").write_text(text.replace(old, old[:-1] + ", in_toc: true}"), encoding="utf-8")
    with pytest.raises(ProfileError, match="只能选一个"):
        load_profile(tmp_path / "profile.yaml")


def test_declaration_toc_entry_property():
    assert load_profile("bigc").declaration_toc_entry == "独创性声明和学位论文授权使用声明"


def test_unknown_school_error_names_the_school_and_lists_the_available_ones():
    import pytest

    from paiban_gou.profile import ProfileError, load_profile

    with pytest.raises(ProfileError) as exc:
        load_profile("bgic")
    assert "找不到学校「bgic」" in str(exc.value) and "bigc/master：北京印刷学院硕士学位论文" in str(exc.value)


def test_equation_min_number_width_replaces_table_widths(tmp_path):
    assert load_profile("bigc").equation.min_number_width.mm() == pytest.approx(15)
    path = _write_variant(tmp_path, "min_number_width: 15mm", "table_widths: [20mm, 110mm, 20mm]")
    with pytest.raises(ProfileError) as info:
        load_profile(path)
    message = str(info.value)
    assert "equation" in message and "table_widths" in message and "min_number_width" in message
