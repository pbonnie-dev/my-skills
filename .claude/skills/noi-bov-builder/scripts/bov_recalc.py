"""Recalculate an .xlsx in place with headless LibreOffice and count formula errors.

LibreOffice is optional. If it is not installed, recalc() returns
{"status": "unavailable"} and the workbook is left with fullCalcOnLoad set,
so Excel computes every formula when the broker opens it.
"""
import os, shutil, subprocess, tempfile, glob
from pathlib import Path

MACRO = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">
Sub RecalculateAndSave()
  ThisComponent.calculateAll()
  ThisComponent.store()
  ThisComponent.close(True)
End Sub
</script:module>"""
ERRORS = ("#VALUE!", "#DIV/0!", "#REF!", "#NAME?", "#NULL!", "#NUM!", "#N/A", "Err:")


def soffice():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in glob.glob("/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        return p
    return None


def recalc(path, timeout=120):
    exe = soffice()
    if not exe:
        return {"status": "unavailable", "message": "LibreOffice not found; formulas will calculate when opened in Excel."}
    path = os.path.abspath(path)
    prof = Path(tempfile.mkdtemp(prefix="lo_bov_"))
    env = dict(os.environ, HOME=str(prof))
    url = prof.as_uri()
    subprocess.run([exe, "--headless", "--terminate_after_init", f"-env:UserInstallation={url}"],
                   capture_output=True, timeout=timeout, env=env)
    mdir = prof / "user" / "basic" / "Standard"
    if not mdir.exists():
        return {"status": "error", "message": "LibreOffice profile not created; not recalculated."}
    (mdir / "Module1.xba").write_text(MACRO)
    subprocess.run([exe, "--headless", "--norestore", f"-env:UserInstallation={url}",
                    "vnd.sun.star.script:Standard.Module1.RecalculateAndSave?language=Basic&location=application", path],
                   capture_output=True, timeout=timeout, env=env)
    shutil.rmtree(prof, ignore_errors=True)
    from openpyxl import load_workbook
    wf = load_workbook(path)
    wv = load_workbook(path, data_only=True)
    n_f, errs, uncached = 0, [], 0
    for ws in wf.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    n_f += 1
                    val = wv[ws.title][c.coordinate].value
                    if val is None:
                        uncached += 1
                    elif isinstance(val, str) and val.startswith(ERRORS):
                        errs.append(f"{ws.title}!{c.coordinate}={val}")
    ok = not errs and uncached < max(1, n_f * 0.5)
    return {"status": "success" if ok else "errors_found", "formulas": n_f, "errors": errs, "uncached": uncached}
