"""Find the shipped profile a user means, from plain words: ``北京印刷学院专硕``, ``武科大硕士``, ``BIGC 博士``.

Every shipped profile.yaml has a ``match`` block (school names, degree, degree types). The words are matched
against it; when they fit more than one profile, or none, the error says what there is, so the assistant can ask
the user instead of guessing. A wrong profile would give a wrong header or a wrong page layout without any error.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import yaml

from paiban_gou import profile as _profile
from paiban_gou.profile import Match, ProfileError, ProfileIssue

#: words for the degree and the degree type, checked in this order (专博 before 博士, so it gives both)
_DEGREE_WORDS = (("博士", ("博士", "专博", "学博", "phd", "doctor")),
                 ("硕士", ("硕士", "专硕", "学硕", "master")),
                 ("本科", ("本科", "学士", "毕业设计", "bachelor", "undergraduate")))
_KIND_WORDS = (("专业", ("专硕", "专博", "专业学位", "专业型", "专业硕士", "专业博士")),
               ("学术", ("学硕", "学博", "学术学位", "学术型", "学术硕士", "学术博士")))


class SchoolError(ProfileError):
    """The words name no shipped profile, or more than one: a plain message, no file and line."""

    def __init__(self, message: str):
        Exception.__init__(self, message)
        self.path = None
        self.issues = [ProfileIssue("", None, message)]


#: the folders a school's profiles are in: schools/<school>/<degree>/profile.yaml
DEGREE_FOLDERS = ("bachelor", "master", "phd")

#: keys from before the profiles were sorted by school and degree (v0.2.6 and earlier), still accepted as --school
OLD_KEYS = {"bigc": "bigc/master", "bigc-phd": "bigc/phd", "wust": "wust/master"}


@dataclass(frozen=True)
class School:
    key: str  # <school>/<degree>, the two folder names (bigc/master), also accepted as --school
    path: Path
    name: str  # the profile's name, shown to the user
    match: Optional[Match]

    def describe(self) -> str:
        if self.match is None:
            return f"{self.key}：{self.name}"
        aliases = "、".join(self.match.names)
        return f"{self.key}：{self.name}（可以说：{aliases}）"


def shipped() -> list[School]:
    """The profiles in the schools folder (``<school>/<degree>/profile.yaml``), sorted by key."""
    schools = []
    for path in sorted(_profile.schools_dir().glob("*/*/profile.yaml")):
        data = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
        raw = data.get("match")
        key = f"{path.parent.parent.name}/{path.parent.name}"
        schools.append(School(key, path, str(data.get("name", key)), Match.model_validate(raw) if raw else None))
    return schools


def _norm(text: str) -> str:
    return re.sub(r"[\s　_\-–—·・（）()【】\[\]「」\"'“”]+", "", text).lower()


def _found(text: str, table) -> Optional[str]:
    for value, words in table:
        if any(w in text for w in words):
            return value
    return None


def _listing(schools: list[School]) -> str:
    return "；".join(s.describe() for s in schools) or "（无）"


def resolve(words: str) -> Path:
    """The profile.yaml that ``words`` names. Raises ProfileError (with what is available) when it is not clear."""
    schools = shipped()
    key = OLD_KEYS.get(words.strip(), words.strip())
    exact = next((s for s in schools if s.key == key), None)
    if exact is not None:
        return exact.path
    text = _norm(words)

    def fail(message: str):
        raise SchoolError(message)

    if not text:
        fail(f"没有给学校。可用的：{_listing(schools)}")
    named = [s for s in schools if s.match and any(_norm(n) in text for n in s.match.names)]
    if not named:
        fail(f"找不到学校「{words}」。目前有这些学校的配置：{_listing(schools)}。"
             "没有你的学校的话，现在还排不了，请告诉维护者")
    school_name = named[0].match.names[0]
    degree, kind = _found(text, _DEGREE_WORDS), _found(text, _KIND_WORDS)

    def options(candidates):
        return "；".join(f"{s.name}（{s.key}）" for s in candidates)

    fitting = [s for s in named if degree is None or s.match.degree == degree]
    if not fitting:
        fail(f"{school_name}目前没有{degree}学位论文的配置，只有：{options(named)}")
    if kind is not None:
        with_kind = [s for s in fitting if kind in s.match.kinds]
        if not with_kind:
            fail(f"{school_name}目前没有{kind}学位的配置，只有：{options(fitting)}")
        fitting = with_kind
    if len(fitting) > 1:
        fail(f"{school_name}有几种配置，请说明是哪一种（比如「{school_name}硕士」）：{options(fitting)}")
    return fitting[0].path
