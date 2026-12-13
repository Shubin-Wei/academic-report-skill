"""lo_export.py: DOCX → PDF with LibreOffice, refreshing the table of contents and fields first.

Run with a Python that can `import uno` (LibreOffice's bundled python, or python3 with python3-uno):
    <libreoffice>/program/python lo_export.py report.docx report.pdf
check_pdf.py finds that Python and calls this script for you.
"""
import os
import shutil
import subprocess
import sys
import tempfile
import time

import uno
from com.sun.star.beans import PropertyValue


def prop(name, value):
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


def main():
    src, pdf = (os.path.abspath(a) for a in sys.argv[1:3])
    here = os.path.dirname(sys.executable)
    soffice = next((p for p in (os.path.join(here, "soffice"), os.path.join(here, "soffice.exe"))
                    if os.path.exists(p)), None) or shutil.which("soffice") or shutil.which("libreoffice")
    profile = tempfile.mkdtemp(prefix="lo_profile_")
    pipe = f"academic_report_{os.getpid()}"
    proc = subprocess.Popen([soffice, "--headless", "--invisible", "--norestore", "--nologo",
                             "-env:UserInstallation=" + uno.systemPathToFileUrl(profile),
                             f"--accept=pipe,name={pipe};urp;"])
    resolver = uno.getComponentContext().ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", uno.getComponentContext())
    for _ in range(120):
        try:
            ctx = resolver.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
            break
        except Exception:
            time.sleep(0.5)
    else:
        proc.kill()
        sys.exit("LibreOffice did not start")
    desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(src), "_blank", 0, (prop("Hidden", True),))
    for _ in range(2):  # page numbers in the TOC settle on the second pass
        indexes = doc.getDocumentIndexes()
        for i in range(indexes.getCount()):
            indexes.getByIndex(i).update()
        doc.getTextFields().refresh()
    doc.storeToURL(uno.systemPathToFileUrl(pdf), (prop("FilterName", "writer_pdf_Export"),))
    doc.close(True)
    try:
        desktop.terminate()
    except Exception:  # the bridge drops when soffice exits
        pass
    proc.wait(timeout=60)
    shutil.rmtree(profile, ignore_errors=True)


if __name__ == "__main__":
    main()
