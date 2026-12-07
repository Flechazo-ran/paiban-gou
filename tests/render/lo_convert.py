"""Converting a .docx to a PDF with LibreOffice; the PDFs go to build/render/ where the CI jobs pick them up."""
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "build" / "render"
UNO_SCRIPT = ROOT / "ci" / "docx_to_pdf_uno.py"
SYSTEM_PYTHON = "/usr/bin/python3"  # the one that has python3-uno


def run_converter(command: list[str], timeout: int) -> None:
    """Run a converter. When it fails, what it wrote to stderr (and stdout) is printed and is part of the error:
    ``check=True`` with ``capture_output`` used to throw it away, and a CI log then said only "exit status 1"."""
    done = subprocess.run(command, capture_output=True, text=True, timeout=timeout)
    if done.returncode != 0:
        sys.stderr.write(done.stderr)
        sys.stderr.write(done.stdout)
        raise RuntimeError(f"{Path(command[0]).name} failed with code {done.returncode}:\n{done.stderr.strip()}\n{done.stdout.strip()}")


def convert_plain(soffice: str, docx: Path, pdf: Path) -> Path:
    """``soffice --convert-to pdf``: no index is updated. Used by the smoke tests, which need nothing else.

    Every call gets its own LibreOffice profile in a temporary folder: a profile that a former run left locked, or that
    a parallel run uses, would make soffice exit without writing anything."""
    pdf.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as profile:
        run_converter([soffice, "--headless", f"-env:UserInstallation={Path(profile).as_uri()}", "--convert-to", "pdf",
                       "--outdir", str(pdf.parent), str(docx)], timeout=300)
    produced = pdf.parent / (docx.stem + ".pdf")
    if produced != pdf:
        produced.replace(pdf)
    return pdf


def convert_updated(docx: Path, pdf: Path) -> Path:
    """Python-UNO: update the contents and the lists, then export."""
    pdf.parent.mkdir(parents=True, exist_ok=True)
    run_converter([SYSTEM_PYTHON, str(UNO_SCRIPT), str(docx), str(pdf), "--passes", "2"], timeout=600)
    return pdf
