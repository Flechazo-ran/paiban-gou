import pytest

import paiban_gou
from paiban_gou.cli import main


def test_version_string():
    assert paiban_gou.__version__ == "0.1.0"


def test_cli_version_flag(capsys):
    with pytest.raises(SystemExit) as exc:
        main(["--version"])
    assert exc.value.code == 0
    assert "0.1.0" in capsys.readouterr().out


def test_cli_without_args_returns_zero():
    assert main([]) == 0
