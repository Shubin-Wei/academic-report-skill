"""lo_export.py: DOCX → PDF with LibreOffice, refreshing the table of contents and fields first.

Run with a Python that can `import uno` (LibreOffice's bundled python, or python3 with python3-uno):
    <libreoffice>/program/python lo_export.py report.docx report.pdf
    <libreoffice>/program/python lo_export.py report.docx --rows rows.json   # page of every table row
check_pdf.py and build_docx.py find that Python (lo_python) and call this script for you.
"""
import glob
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time


def lo_python():
    """A Python interpreter that can import uno (LibreOffice's own one first), or None."""
    cands = glob.glob("/opt/libreoffice*/program/python") + glob.glob("/usr/lib/libreoffice/program/python") + \
        ["/Applications/LibreOffice.app/Contents/Resources/python",
         r"C:\Program Files\LibreOffice\program\python.exe"]
    for c in cands + [shutil.which("python3") or ""]:
        if c and os.path.exists(c) and subprocess.run([c, "-c", "import uno"], capture_output=True).returncode == 0:
            return c
    return None


def run(src, out, rows=False):
    """Export src (.docx) to out: a PDF, or with rows=True a JSON list of tables, each a list of
    (page, first-cell text) per row in document order."""
    py = lo_python()
    if not py:
        return False
    args = [py, os.path.abspath(__file__), str(src)] + (["--rows", str(out)] if rows else [str(out)])
    subprocess.run(args, check=True)
    return True


def prop(name, value):
    from com.sun.star.beans import PropertyValue
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


def table_rows(doc):
    cursor, tables, out = doc.getCurrentController().getViewCursor(), doc.getTextTables(), []
    for i in range(tables.getCount()):
        t, rows = tables.getByIndex(i), []
        for r in range(t.getRows().getCount()):
            cell = t.getCellByPosition(0, r)
            cursor.gotoRange(cell.getText().getStart(), False)
            rows.append((cursor.getPage(), cell.getString()))
        out.append(rows)
    return out


def main():
    import uno
    src = os.path.abspath(sys.argv[1])
    rows = sys.argv[2] == "--rows"
    dest = os.path.abspath(sys.argv[3] if rows else sys.argv[2])
    here = os.path.dirname(sys.executable)
    soffice = next((p for p in (os.path.join(here, "soffice"), os.path.join(here, "soffice.exe"))
                    if os.path.exists(p)), None) or shutil.which("soffice") or shutil.which("libreoffice")
    profile = tempfile.mkdtemp(prefix="lo_profile_")
    pipe = f"academic_report_{os.getpid()}"
    env = os.environ.copy()
    env["SAL_USE_VCLPLUGIN"] = "svp"
    proc = subprocess.Popen([soffice, "--headless", "--invisible", "--norestore", "--nologo",
                             "-env:UserInstallation=" + uno.systemPathToFileUrl(profile),
                             f"--accept=pipe,name={pipe};urp;"], env=env)
    try:
        resolver = uno.getComponentContext().ServiceManager.createInstanceWithContext(
            "com.sun.star.bridge.UnoUrlResolver", uno.getComponentContext())
        for _ in range(120):
            try:
                ctx = resolver.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
                break
            except Exception:
                time.sleep(0.5)
        else:
            sys.exit("LibreOffice did not start")
        desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(src), "_blank", 0, (prop("Hidden", True),))
        for _ in range(2):  # page numbers in the TOC settle on the second pass
            indexes = doc.getDocumentIndexes()
            for i in range(indexes.getCount()):
                indexes.getByIndex(i).update()
            doc.getTextFields().refresh()
        if rows:
            with open(dest, "w", encoding="utf-8") as f:
                json.dump(table_rows(doc), f, ensure_ascii=False)
        else:
            doc.storeToURL(uno.systemPathToFileUrl(dest), (prop("FilterName", "writer_pdf_Export"),))
        doc.close(True)
        try:
            desktop.terminate()
        except Exception:  # the bridge drops when soffice exits
            pass
        proc.wait(timeout=60)
    finally:
        if proc.poll() is None:
            proc.kill()
            proc.wait(timeout=10)
        shutil.rmtree(profile, ignore_errors=True)


if __name__ == "__main__":
    main()
