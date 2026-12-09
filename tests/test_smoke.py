import re
from pathlib import Path

import pytest

import paiban_gou
from paiban_gou.cli import main

#: the version in pyproject.toml, which the package must report
VERSION = re.search(r'^version = "([^"]+)"', (Path(__file__).resolve().parents[1] / "pyproject.toml").read_text(
    encoding="utf-8"), re.M).group(1)


def test_version_string():
    assert paiban_gou.__version__ == VERSION


def test_cli_version_flag(capsys):
    with pytest.raises(SystemExit) as exc:
        main(["--version"])
    assert exc.value.code == 0
    assert VERSION in capsys.readouterr().out


def test_cli_without_args_returns_zero():
    assert main([]) == 0
