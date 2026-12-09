"""--school in plain words: a user says 「北京印刷学院专硕」 and gets bigc; words that fit no profile, or more than one,
stop with a message that says what there is (a wrong profile would give a wrong header without any error)."""
import pytest

from paiban_gou.cli import main
from paiban_gou.profile import ProfileError, load_profile
from paiban_gou.schools import resolve, shipped


@pytest.mark.parametrize("words, key", [
    ("bigc", "bigc"), ("bigc-phd", "bigc-phd"), ("wust", "wust"),
    ("北京印刷学院专硕", "bigc"), ("北京印刷学院学术硕士", "bigc"), ("北印 专业学位 硕士", "bigc"), ("BIGC master", "bigc"),
    ("北京印刷学院博士", "bigc-phd"), ("北印专博", "bigc-phd"), ("bigc PhD", "bigc-phd"),
    ("武汉科技大学", "wust"), ("武科大学硕", "wust"), ("武汉科技大学 学术型硕士（理工类）", "wust"), ("WUST", "wust"),
])
def test_plain_words_find_the_profile(words, key):
    assert resolve(words).parent.name == key
    assert load_profile(words).school == key


@pytest.mark.parametrize("words, needles", [
    ("北京印刷学院", ["有几种配置", "bigc", "bigc-phd"]),  # 硕士 or 博士 changes the header: not guessed
    ("武科大专硕", ["武汉科技大学目前没有专业学位的配置", "wust"]),
    ("武汉科技大学博士", ["武汉科技大学目前没有博士学位论文的配置"]),
    ("北京印刷学院本科", ["北京印刷学院目前没有本科学位论文的配置"]),
    ("清华大学", ["找不到学校「清华大学」", "bigc：北京印刷学院硕士学位论文", "武科大"]),
    ("  ", ["没有给学校"]),
])
def test_words_that_fit_no_profile_or_several_say_what_there_is(words, needles):
    with pytest.raises(ProfileError) as exc:
        resolve(words)
    message = str(exc.value)
    assert all(n in message for n in needles), message
    assert "profile.yaml:" not in message  # a plain message, not a file and line


def test_every_shipped_profile_says_how_users_name_it():
    schools = shipped()
    assert {s.key for s in schools} >= {"bigc", "bigc-phd", "wust"}
    for school in schools:
        assert school.match is not None, school.key
        assert school.match.names[0] in school.name  # the full name first


def test_the_schools_command_lists_them(capsys):
    assert main(["schools"]) == 0
    out = capsys.readouterr().out
    assert "bigc：北京印刷学院硕士学位论文" in out and "武科大" in out and "wust" in out


def test_a_school_that_cannot_be_found_stops_format_before_anything_is_written(tmp_path, capsys):
    source = tmp_path / "x.md"
    source.write_text("# 第1章 绪论\n\n正文。\n", encoding="utf-8")
    assert main(["format", str(source), "--school", "北京印刷学院"]) == 1
    assert "有几种配置" in capsys.readouterr().err
    assert sorted(p.name for p in tmp_path.iterdir()) == ["x.md"]


def test_format_says_which_profile_it_used(tmp_path, capsys, root, make_figures):
    import shutil

    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    main(["format", str(tmp_path / "thesis.md"), "--school", "北京印刷学院专硕"])
    out = capsys.readouterr().out
    assert out.startswith("学校配置：北京印刷学院硕士学位论文（学术学位、专业学位）（bigc）")
    assert out.count("学校配置：") == 1
    assert "- 学校：北京印刷学院硕士学位论文（学术学位、专业学位）（bigc）" in (tmp_path / "thesis_排版过程" / "thesis_排版.check.md").read_text(encoding="utf-8")
