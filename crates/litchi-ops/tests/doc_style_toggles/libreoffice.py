"""Check the DOC toggle matrix independently with LibreOfficeKit and PyUNO.

Set LITCHI_DOC_TOGGLE_OUTPUT to an empty directory when running the
doc_style_toggles integration test. Run this script with the same environment
and a Python interpreter with PyUNO installed. LIBREOFFICE_PROGRAM selects
the LibreOffice program directory on Linux.
"""
import ctypes
import os
from pathlib import Path
import sys
from tempfile import TemporaryDirectory


def check(directory, program, profile):
    office = ctypes.CDLL(str(program / "libmergedlo.so"), mode=ctypes.RTLD_GLOBAL)
    initialize = office.libreofficekit_hook_2
    initialize.restype = ctypes.c_void_p
    initialize.argtypes = (ctypes.c_char_p, ctypes.c_char_p)
    if not initialize(os.fsencode(program), profile.as_uri().encode()):
        raise RuntimeError("LibreOfficeKit initialization failed")

    import uno
    from com.sun.star.beans import PropertyValue

    context = uno.getComponentContext()
    desktop = context.ServiceManager.createInstanceWithContext(
        "com.sun.star.frame.Desktop", context
    )
    args = tuple(
        PropertyValue(name, 0, value, 0)
        for name, value in (
            ("Hidden", True), ("ReadOnly", True), ("UpdateDocMode", 0),
            ("MacroExecutionMode", 0),
        )
    )
    files = sorted(directory.glob("*.doc"))
    if len(files) != (140 + 24) * 5 + 16:
        raise AssertionError(f"Expected 836 documents, found {len(files)}")
    for path in files:
        expected = path.stem.rsplit("-", 1)[1]
        doc = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, args)
        if not doc:
            raise RuntimeError(f"Cannot open {path.name}")
        try:
            paragraph = doc.Text.createEnumeration().nextElement()
            run = next(r for r in paragraph.createEnumeration()
                       if r.TextPortionType == "Text" and r.String)
            flags = (run.CharWeight > 110, run.CharPosture.value != "NONE",
                     run.CharHidden, run.CharStrikeout == 2)
            actual = "".join("1" if flag else "0" for flag in flags)
            if actual != expected:
                raise AssertionError(f"{path.name} expected {expected}, got {actual}")
        finally:
            doc.close(True)
    print(f"LibreOffice confirmed all four properties on {len(files)} documents")


if __name__ == "__main__":
    os.environ.setdefault("SAL_USE_VCLPLUGIN", "svp")
    os.environ.setdefault("SAL_MAX_CONCURRENCY", "2")
    root = Path(os.environ["LITCHI_DOC_TOGGLE_OUTPUT"]).resolve()
    program = Path(os.environ.get("LIBREOFFICE_PROGRAM", "/usr/lib/libreoffice/program"))
    with TemporaryDirectory() as temp:
        check(root, program, Path(temp))
    # All documents have closed. Avoid tearing down the embedded office
    # runtime after Python has already begun destroying UNO objects.
    sys.stdout.flush()
    os._exit(0)
