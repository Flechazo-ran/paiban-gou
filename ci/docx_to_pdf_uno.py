#!/usr/bin/python3
"""docx -> PDF with headless LibreOffice, updating every index (the contents, the lists) first.

Run it with the SYSTEM python: ``import uno`` comes from the apt package python3-uno, not from pip or uv.

    /usr/bin/python3 ci/docx_to_pdf_uno.py in.docx out.pdf [--passes 2]

Not run on the author's machine (no LibreOffice there). The API names were checked against
https://api.libreoffice.org/docs/idl/ref/ ; the first run on CI is the real test.
"""
import argparse
import os
import pathlib
import subprocess
import sys
import tempfile
import time

import uno
from com.sun.star.beans import PropertyValue


def show_log(path):
    """Print the stdout and stderr soffice wrote while it ran (nothing when it wrote nothing)."""
    try:
        text = pathlib.Path(path).read_text(encoding="utf-8", errors="replace").strip()
    except OSError:
        return
    if text:
        print("--- soffice output ---", file=sys.stderr)
        print(text, file=sys.stderr)


def pv(name, value):
    prop = PropertyValue()
    prop.Name = name
    prop.Value = value
    return prop


def connect(pipe, proc, timeout=60.0):
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    url = f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext"
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if proc.poll() is not None:
            raise RuntimeError(f"soffice exited early, code {proc.returncode}")
        try:
            return resolver.resolve(url)
        except Exception:  # NoConnectException until soffice listens
            time.sleep(0.5)
    raise TimeoutError("could not connect to soffice")


def update_all(doc, passes):
    """Update every index and refresh the fields. A second pass picks up page numbers the first update moved."""
    for _ in range(passes):
        indexes = doc.getDocumentIndexes()  # XDocumentIndexesSupplier
        for i in range(indexes.getCount()):  # XIndexAccess
            indexes.getByIndex(i).update()  # XDocumentIndex.update()
        doc.getTextFields().refresh()  # XTextFieldsSupplier -> XRefreshable


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("docx")
    parser.add_argument("pdf")
    parser.add_argument("--passes", type=int, default=2)
    args = parser.parse_args()
    src = pathlib.Path(args.docx).resolve()
    dst = pathlib.Path(args.pdf).resolve()
    dst.parent.mkdir(parents=True, exist_ok=True)

    pipe = f"thesis_lo_{os.getpid()}"
    with tempfile.TemporaryDirectory() as profile:  # a private profile, so a running LibreOffice cannot block us
        log_path = pathlib.Path(profile).parent / f"{pathlib.Path(profile).name}-soffice.log"  # outside the profile folder
        log = open(log_path, "w+b")
        failed = False
        proc = subprocess.Popen([
            "soffice", "--headless", "--invisible", "--norestore", "--nolockcheck", "--nodefault", "--nologo",
            f"-env:UserInstallation={pathlib.Path(profile).as_uri()}",
            f"--accept=pipe,name={pipe};urp;",
        ], stdout=log, stderr=log)
        try:
            ctx = connect(pipe, proc)
            desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
            doc = desktop.loadComponentFromURL(src.as_uri(), "_blank", 0, (pv("Hidden", True),))
            if doc is None:
                raise RuntimeError("loadComponentFromURL returned None")
            try:
                update_all(doc, args.passes)
                doc.storeToURL(dst.as_uri(), (pv("FilterName", "writer_pdf_Export"),))
            finally:
                doc.close(True)
            try:
                desktop.terminate()
            except Exception:
                pass
        except BaseException:
            failed = True
            raise
        finally:
            try:
                proc.wait(timeout=20)
            except subprocess.TimeoutExpired:
                proc.kill()
            log.close()
            if failed or not (dst.exists() and dst.stat().st_size):
                show_log(log_path)  # what soffice said, instead of only the Python error
            log_path.unlink(missing_ok=True)
    if not dst.exists() or dst.stat().st_size == 0:
        sys.exit("PDF not produced")


if __name__ == "__main__":
    main()
