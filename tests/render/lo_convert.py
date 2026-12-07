"""Converting a .docx to a PDF with LibreOffice; the PDFs go to build/render/ where the CI jobs pick them up."""
import subprocess
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "build" / "render"
UNO_SCRIPT = ROOT / "ci" / "docx_to_pdf_uno.py"
SYSTEM_PYTHON = "/usr/bin/python3"  # the one that has python3-uno


def convert_plain(soffice: str, docx: Path, pdf: Path) -> Path:
    """``soffice --convert-to pdf``: no index is updated. Used by the smoke tests, which need nothing else.

    Every call gets its own LibreOffice profile in a temporary folder: a profile that a former run left locked, or that
    a parallel run uses, would make soffice exit without writing anything."""
    pdf.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as profile:
        subprocess.run([soffice, "--headless", f"-env:UserInstallation={Path(profile).as_uri()}", "--convert-to", "pdf",
                        "--outdir", str(pdf.parent), str(docx)], check=True, capture_output=True, timeout=300)
    produced = pdf.parent / (docx.stem + ".pdf")
    if produced != pdf:
        produced.replace(pdf)
    return pdf


def convert_updated(docx: Path, pdf: Path) -> Path:
    """Python-UNO: update the contents and the lists, then export."""
    pdf.parent.mkdir(parents=True, exist_ok=True)
    subprocess.run([SYSTEM_PYTHON, str(UNO_SCRIPT), str(docx), str(pdf), "--passes", "2"],
                   check=True, capture_output=True, timeout=600)
    return pdf
