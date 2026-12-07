"""A failed conversion shows what LibreOffice said (it used to be captured and thrown away)."""
import sys

import pytest
from lo_convert import run_converter


def test_the_stderr_of_a_failed_conversion_is_printed_and_in_the_error(capsys):
    command = [sys.executable, "-c", "import sys; print('out text'); sys.stderr.write('Error: no such filter\\n'); sys.exit(3)"]
    with pytest.raises(RuntimeError, match="no such filter") as caught:
        run_converter(command, timeout=30)
    assert "code 3" in str(caught.value)
    assert "Error: no such filter" in capsys.readouterr().err


def test_a_good_conversion_returns_quietly(capsys):
    run_converter([sys.executable, "-c", "pass"], timeout=30)
    assert capsys.readouterr().err == ""
