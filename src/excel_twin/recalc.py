"""
Recalculate a copy of a workbook with LibreOffice, so its formulas carry values.

LibreOffice does not recalculate .xlsx files on load by default, and openpyxl stores formulas without
results. A one-line Basic macro, installed in a throwaway profile, calls calculateAll() and saves.
"""
import shutil
import subprocess
import tempfile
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


MANY = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">
    Sub RecalculateMany()
      Dim args(0) As New com.sun.star.beans.PropertyValue
      args(0).Name = "Hidden"
      args(0).Value = True
      For Each u In Array({urls})
        doc = StarDesktop.loadComponentFromURL(u, "_blank", 0, args())
        doc.calculateAll()
        doc.store()
        doc.close(True)
      Next
    End Sub
</script:module>"""


def soffice() -> str | None:
    return shutil.which("soffice") or shutil.which("libreoffice")


def _profile(exe: str, profile: str, macro: str) -> str:
    url = Path(profile).as_uri()
    subprocess.run([exe, "--headless", "--terminate_after_init", f"-env:UserInstallation={url}"],
                   check=True, capture_output=True, timeout=120)
    (Path(profile) / "user" / "basic" / "Standard" / "Module1.xba").write_text(macro)
    return url


def recalc_many(sources: list[Path], out_dir: Path, timeout: int = 3600) -> list[Path]:
    """Recalculate copies of many workbooks in one LibreOffice session: the start-up is paid once.
    The copies keep their names, so the sources must have different names."""
    exe = soffice()
    if not exe:
        raise RuntimeError("LibreOffice (soffice) is not on PATH")
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    targets = [out_dir / Path(s).name for s in sources]
    if len(set(targets)) != len(targets):
        raise ValueError("two sources share a file name")
    before = {}
    for s, t in zip(sources, targets, strict=True):
        shutil.copyfile(s, t)
        before[t] = t.stat().st_mtime_ns
    urls = ", ".join('"' + t.resolve().as_uri().replace('"', '""') + '"' for t in targets)
    with tempfile.TemporaryDirectory(prefix="lo-profile-") as profile:
        url = _profile(exe, profile, MANY.replace("{urls}", urls))
        subprocess.run([exe, "--headless", "--norestore", f"-env:UserInstallation={url}",
                        "vnd.sun.star.script:Standard.Module1.RecalculateMany?language=Basic&location=application"],
                       check=True, capture_output=True, timeout=timeout)
    stale = [t.name for t in targets if t.stat().st_mtime_ns == before[t]]
    if stale:
        raise RuntimeError(f"LibreOffice did not save {len(stale)} file(s): {', '.join(stale[:5])}")
    return targets


def recalc(source: Path, out_dir: Path, timeout: int = 600) -> Path:
    """Copy ``source`` into ``out_dir``, recalculate it with LibreOffice and return the copy's path."""
    exe = soffice()
    if not exe:
        raise RuntimeError("LibreOffice (soffice) is not on PATH")
    source, out_dir = Path(source), Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    target = out_dir / source.name
    shutil.copyfile(source, target)
    before = target.stat().st_mtime_ns
    with tempfile.TemporaryDirectory(prefix="lo-profile-") as profile:
        url = _profile(exe, profile, MACRO)
        subprocess.run([exe, "--headless", "--norestore", f"-env:UserInstallation={url}",
                        "vnd.sun.star.script:Standard.Module1.RecalculateAndSave?language=Basic&location=application",
                        str(target.resolve())], check=True, capture_output=True, timeout=timeout)
    if target.stat().st_mtime_ns == before:
        raise RuntimeError("LibreOffice exited without saving: nothing was recalculated")
    return target
