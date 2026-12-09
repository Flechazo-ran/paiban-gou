"""The profile features the WUST profile needs: multiple line spacing, a centred header, no header in the front
matter, the declaration right after the cover, numbered appendices with the title on their line, the size of the
keywords label, the abstract's own styles, a named font, a minimum table row height, half-width equation brackets."""

import pytest
import yaml

from paiban_gou.check.runner import run_check
from paiban_gou.layout.package import new_document
from paiban_gou.layout.styles import build_styles
from paiban_gou.profile import LineMultiple, ProfileError, load_profile, schools_dir

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


@pytest.fixture(scope="module")
def wust():
    return load_profile("wust")


def _write_variant(tmp_path, edit) -> "Path":
    """A copy of the wust profile with ``edit(data)`` applied to its YAML."""
    src = schools_dir() / "wust"
    data = yaml.safe_load((src / "profile.yaml").read_text(encoding="utf-8"))
    edit(data)
    (tmp_path / "declaration.example.yaml").write_text((src / "declaration.example.yaml").read_text(encoding="utf-8"), encoding="utf-8")
    path = tmp_path / "profile.yaml"
    path.write_text(yaml.safe_dump(data, allow_unicode=True), encoding="utf-8")
    return path


def _error_of(tmp_path, edit) -> str:
    with pytest.raises(ProfileError) as info:
        load_profile(_write_variant(tmp_path, edit))
    return str(info.value)


# ----- the profile model -------------------------------------------------------------------------

def test_a_multiple_line_spacing_is_read_from_the_profile(wust):
    assert wust.styles["body"].line == LineMultiple(1.25) and wust.styles["body"].line.line == 300
    assert wust.styles["abstract_body"].line.line == 360


@pytest.mark.parametrize("value, message", [("6倍", "0.5～5 倍"), ("2字符", "字符")])
def test_a_wrong_line_spacing_is_reported(tmp_path, value, message):
    assert message in _error_of(tmp_path, lambda d: d["styles"]["body"].update(line=value))


def test_one_times_is_single_spacing(tmp_path):
    profile = load_profile(_write_variant(tmp_path, lambda d: d["styles"]["body"].update(line="1倍")))
    assert profile.styles["body"].line == "single"


@pytest.mark.parametrize("header, message", [
    ({"border": "0.75pt"}, "要写一个"),
    ({"left_text": "甲", "center_text": "乙", "right_tab": "150mm", "border": "0.75pt"}, "要写一个"),
    ({"left_text": "甲", "border": "0.75pt"}, "right_tab"),
    ({"center_text": "乙", "right_tab": "150mm", "border": "0.75pt"}, "不要写 right_tab"),
])
def test_the_header_has_one_of_two_layouts(tmp_path, header, message):
    assert message in _error_of(tmp_path, lambda d: d.update(header=header))


def test_the_declaration_in_front_has_to_come_first(tmp_path):
    def edit(d):
        d["front_order"] = ["abstract", "declaration", "abstract_en", "toc", "figures", "tables", "symbols"]
    assert "要排第一个" in _error_of(tmp_path, edit)


def test_the_declaration_stands_in_exactly_one_order(tmp_path):
    assert "现在是 2 次" in _error_of(tmp_path, lambda d: d["back_order"].append("declaration"))

    def none(d):
        d["front_order"].remove("declaration")
    assert "现在是 0 次" in _error_of(tmp_path, none)


def test_the_appendix_format_has_one_placeholder(tmp_path):
    assert "有且只有一个占位符" in _error_of(tmp_path, lambda d: d["numbering"].update(appendix="附录"))


def test_an_unknown_style_key_is_still_refused(tmp_path):
    assert "不认识的键" in _error_of(tmp_path, lambda d: d["styles"].update(abstract_xx=d["styles"]["body"]))


def test_appendix_labels_and_their_scope(wust):
    n = wust.numbering
    assert [n.appendix_label(i) for i in (1, 2)] == ["附录1", "附录2"]
    assert n.appendix_scope(2) == "B"  # the figures of 附录2 are 图B.1: chapter 2 has 图2.1
    lettered = n.model_copy(update={"appendix": "附录{letter}"})
    assert lettered.appendix_label(3) == "附录C"


def test_an_optional_style_falls_back(wust):
    bigc = load_profile("bigc")
    assert bigc.style_key("abstract_en_body") == "body"
    assert wust.style_key("abstract_en_body") == "abstract_en_body"
    without_en = wust.model_copy(update={"styles": {k: v for k, v in wust.styles.items() if k != "abstract_en_body"}})
    assert without_en.style_key("abstract_en_body") == "abstract_body"


# ----- the style sheet ---------------------------------------------------------------------------

def _style(doc, sid):
    return doc.styles.element.xpath(f'w:style[@w:styleId="{sid}"]')[0]


def test_the_style_sheet_writes_multiples_named_fonts_and_the_optional_styles(wust):
    doc = new_document()
    build_styles(doc, wust)
    spacing = _style(doc, "ThesisBody").find(f"{W}pPr/{W}spacing")
    assert (spacing.get(W + "line"), spacing.get(W + "lineRule")) == ("300", "auto")
    math = _style(doc, "ThesisBodyMath").find(f"{W}pPr/{W}spacing")  # a multiple grows by itself: no "at least"
    assert (math.get(W + "line"), math.get(W + "lineRule")) == ("300", "auto")
    assert _style(doc, "Header").find(f"{W}rPr/{W}rFonts").get(W + "eastAsia") == "楷体_GB2312"
    assert _style(doc, "Header").find(f"{W}rPr/{W}b") is not None
    assert _style(doc, "DeclarationTitle").find(f"{W}rPr/{W}rFonts").get(W + "eastAsia") == "华文中宋"
    en = _style(doc, "ThesisAbstractEnBody")
    assert en.find(f"{W}pPr/{W}ind").get(W + "firstLineChars") == "100"
    assert _style(doc, "ThesisAbstractBodyMath") is not None


def test_bigc_has_none_of_the_optional_styles():
    doc = new_document()
    build_styles(doc, load_profile("bigc"))
    assert not doc.styles.element.xpath('w:style[starts-with(@w:styleId, "ThesisAbstract")]')
