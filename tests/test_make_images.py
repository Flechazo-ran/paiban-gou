import struct

from docx.image.image import Image


def test_sample_figures_are_valid_pngs(tmp_path, make_figures):
    make_figures(tmp_path / "figures")
    system = (tmp_path / "figures" / "fig-system.png").read_bytes()
    assert system[:8] == b"\x89PNG\r\n\x1a\n"
    assert struct.unpack(">II", system[16:24]) == (640, 360)
    result = Image.from_file(str(tmp_path / "figures" / "fig-result.png"))  # python-docx can read it
    assert (result.px_width, result.px_height) == (1600, 900)


def test_write_png_makes_the_requested_size(tmp_path, write_png):
    write_png(tmp_path / "a.png", 7, 5)
    assert struct.unpack(">II", (tmp_path / "a.png").read_bytes()[16:24]) == (7, 5)
