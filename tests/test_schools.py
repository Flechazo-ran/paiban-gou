"""--school in plain words: a user says 「北京印刷学院专硕」 and gets bigc/master; words that fit no profile, or more than one,
stop with a message that says what there is (a wrong profile would give a wrong header without any error)."""
from pathlib import Path

import pytest

from paiban_gou.cli import main
from paiban_gou.profile import ProfileError, load_profile
from paiban_gou.schools import DEGREE_FOLDERS, OLD_KEYS, resolve, shipped


def key_of(path: Path) -> str:
    return f"{path.parent.parent.name}/{path.parent.name}"


@pytest.mark.parametrize("words, key", [
    ("bigc/master", "bigc/master"), ("bigc/phd", "bigc/phd"), ("wust/master", "wust/master"),
    ("北京印刷学院专硕", "bigc/master"), ("北京印刷学院学术硕士", "bigc/master"), ("北印 专业学位 硕士", "bigc/master"),
    ("BIGC master", "bigc/master"), ("北印专硕", "bigc/master"),
    ("北京印刷学院博士", "bigc/phd"), ("北印专博", "bigc/phd"), ("北印博士", "bigc/phd"), ("bigc PhD", "bigc/phd"),
    ("武汉科技大学", "wust/master"), ("武科大学硕", "wust/master"), ("武科大硕士", "wust/master"),
    ("武汉科技大学 学术型硕士（理工类）", "wust/master"), ("WUST", "wust/master"),
])
def test_plain_words_find_the_profile(words, key):
    assert key_of(resolve(words)) == key
    assert load_profile(words).school == key


@pytest.mark.parametrize("old, key", sorted(OLD_KEYS.items()))
def test_the_keys_from_before_the_school_and_degree_folders_still_work(old, key, capsys):
    """--school bigc, bigc-phd and wust (v0.2.6 and earlier) give the same profile as the new key, without a warning."""
    assert resolve(old) == resolve(key)
    assert key_of(resolve(old)) == key
    assert load_profile(old).name == load_profile(key).name
    assert capsys.readouterr() == ("", "")


def test_a_path_to_a_copied_profile_is_still_a_path(tmp_path, root):
    """A user's own copy (``--school ~/thesis/bigc/profile.yaml``) is read from where it is, not looked up."""
    import shutil

    mine = tmp_path / "thesis" / "bigc"
    shutil.copytree(root / "schools" / "bigc" / "master", mine)
    text = (mine / "profile.yaml").read_text(encoding="utf-8")
    (mine / "profile.yaml").write_text(text.replace("\nname: ", "\nname: 我的副本 ", 1), encoding="utf-8")
    assert load_profile(str(mine / "profile.yaml")).name.startswith("我的副本 ")


@pytest.mark.parametrize("old", sorted(OLD_KEYS))
def test_a_copied_profile_that_still_says_the_old_school_loads(old, tmp_path, root):
    """A copy made from v0.2.6 or earlier says ``school: bigc``; school is only shown to the user, so it still loads."""
    import shutil

    mine = tmp_path / "mine"
    shutil.copytree(root / "schools" / OLD_KEYS[old], mine)
    text = (mine / "profile.yaml").read_text(encoding="utf-8")
    (mine / "profile.yaml").write_text(text.replace(f"\nschool: {OLD_KEYS[old]}\n", f"\nschool: {old}\n", 1), encoding="utf-8")
    assert load_profile(mine / "profile.yaml").school == old


def test_the_shipped_profiles_are_the_three_and_find_their_declaration_file(root):
    from paiban_gou import profile as _profile

    real = root / "schools"
    schools = sorted(real.glob("*/*/profile.yaml"))
    assert [key_of(p) for p in schools] == ["bigc/master", "bigc/phd", "wust/master"]
    assert [s.key for s in shipped()] == ["bigc/master", "bigc/phd", "wust/master"]  # the conftest's copy, same layout
    for path in schools:
        loaded = load_profile(path)  # load_profile reads declaration_file next to the profile.yaml
        assert loaded.school == key_of(path), f"{path}: school has to be the key, {key_of(path)}"
        assert (path.parent / loaded.declaration_file).is_file()
        assert loaded.declaration is not None
    assert _profile.schools_dir() != real  # (the tests read a copy; the real folder is checked just above)


def test_the_school_folders_are_school_then_degree(root):
    """Profiles live in schools/<school>/<degree>/, degree one of bachelor, master, phd. A profile.yaml straight in
    schools/<school>/ (the old layout) would not be listed by ``paiban-gou schools`` nor found by --school."""
    folder = root / "schools"
    assert not list(folder.glob("profile.yaml")) and not list(folder.glob("*/profile.yaml")), "schools/<id>/profile.yaml: move it into a degree folder"
    assert not list(folder.glob("*/*/*/profile.yaml")), "too deep: schools/<school>/<degree>/profile.yaml"
    for school in (p for p in folder.iterdir() if p.is_dir()):
        degrees = [p.name for p in school.iterdir() if p.is_dir()]
        assert degrees, school.name
        assert set(degrees) <= set(DEGREE_FOLDERS), f"schools/{school.name}/: degree folders are {DEGREE_FOLDERS}, not {degrees}"
        assert not [p.name for p in school.iterdir() if p.is_file() and p.name != ".DS_Store"], school.name
        for degree in degrees:
            assert (school / degree / "profile.yaml").is_file(), f"schools/{school.name}/{degree}/profile.yaml"
    assert set(OLD_KEYS.values()) <= {key_of(p) for p in folder.glob("*/*/profile.yaml")}


@pytest.mark.parametrize("words, needles", [
    ("北京印刷学院", ["有几种配置", "（bigc/master）", "（bigc/phd）"]),  # 硕士 or 博士 changes the header: not guessed
    ("武科大专硕", ["武汉科技大学目前没有专业学位的配置", "wust"]),
    ("武汉科技大学博士", ["武汉科技大学目前没有博士学位论文的配置"]),
    ("北京印刷学院本科", ["北京印刷学院目前没有本科学位论文的配置"]),
    ("清华大学", ["找不到学校「清华大学」", "bigc/master：北京印刷学院硕士学位论文", "武科大"]),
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
    assert {s.key for s in schools} >= {"bigc/master", "bigc/phd", "wust/master"}
    for school in schools:
        assert school.match is not None, school.key
        assert school.match.names[0] in school.name  # the full name first


def test_the_schools_command_lists_them(capsys):
    assert main(["schools"]) == 0
    out = capsys.readouterr().out
    assert "bigc/master：北京印刷学院硕士学位论文" in out and "bigc/phd：" in out and "wust/master：" in out and "武科大" in out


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
    assert out.startswith("学校配置：北京印刷学院硕士学位论文（学术学位、专业学位）（bigc/master）")
    assert out.count("学校配置：") == 1
    assert "- 学校：北京印刷学院硕士学位论文（学术学位、专业学位）（bigc/master）" in (tmp_path / "thesis_排版过程" / "thesis_排版.check.md").read_text(encoding="utf-8")
