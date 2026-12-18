"""Render the final branded PPTX, including layouts that are absent from the SVG."""
import os
from pathlib import Path
import subprocess
import sys
import tempfile

from pptx import Presentation


def linux_export(source, target, profile):
    # The stable C ABI starts with nSize, destroy, then documentLoad or saveAs.
    import ctypes as c
    ptr = c.c_void_p
    string = c.c_char_p

    def method(obj, result, *args):
        table = c.cast(obj, c.POINTER(c.POINTER(ptr)))[0]
        if table[0] < 3 * c.sizeof(ptr):
            raise RuntimeError("Unsupported LibreOfficeKit API")
        return c.CFUNCTYPE(result, ptr, *args)(table[2])

    base = Path("/usr/lib/libreoffice/program")
    lib = c.CDLL(str(base / "libmergedlo.so"), mode=c.RTLD_GLOBAL)
    lib.libreofficekit_hook_2.restype = ptr
    office = lib.libreofficekit_hook_2(bytes(base), profile.as_uri().encode())
    if not office:
        raise RuntimeError("LibreOfficeKit initialization failed")
    doc = method(office, ptr, string)(office, source.as_uri().encode())
    if not doc:
        raise RuntimeError("Cannot open PPTX")
    ok = method(doc, c.c_int, string, string, string)(doc, target.as_uri().encode(), b"pdf", None)
    if not ok:
        raise RuntimeError("PDF export failed")
    # Isolated child owns the disposable input and profile. Avoid GUI shutdown in headless hosts.
    os._exit(0)


def render(source):
    source = source.resolve()
    with tempfile.TemporaryDirectory(dir=source.parent) as tmp:
        work = Path(tmp)
        env = dict(os.environ, HOME=tmp, XDG_RUNTIME_DIR=tmp, SAL_USE_VCLPLUGIN="svp")
        pdf = work / (source.stem + ".pdf")
        try:
            subprocess.run(["soffice", "-env:UserInstallation=" + (work / "profile").as_uri(),
                            "--headless", "--convert-to", "pdf", "--outdir", work, source],
                           env=env, timeout=120, check=True)
            if not pdf.is_file():
                raise RuntimeError("LibreOffice did not export a PDF")
        except (subprocess.SubprocessError, OSError, RuntimeError):
            if not Path("/usr/lib/libreoffice/program/libmergedlo.so").exists():
                raise
            copy = work / source.name
            copy.write_bytes(source.read_bytes())
            subprocess.run([sys.executable, __file__, "--kit", copy, pdf, work],
                           env=env, timeout=180, check=True)
        subprocess.run(["pdftoppm", "-scale-to", "1920", "-png", pdf, work / "page"], check=True)
        pages = sorted(work.glob("page-*.png"))
        if len(pages) != len(Presentation(source).slides):
            raise ValueError("渲染页数与 PPTX 不同")
        pdf.replace(source.with_suffix(".pdf"))
        for i, page in enumerate(pages, 1):
            page.replace(source.with_name(f"{source.stem}-{i:02}.png"))


if __name__ == "__main__":
    if sys.argv[1] == "--kit":
        linux_export(*map(Path, sys.argv[2:]))
    else:
        render(Path(sys.argv[1]))
