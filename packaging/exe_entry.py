"""Frozen entry point for the single-file exe.

`python -m bibliograf` cannot be what PyInstaller freezes: freezing `__main__.py`
as a top-level script breaks its relative `from . import server` (F10). This
wrapper imports the package ABSOLUTELY and calls the same `server.run()` the
module entry does -- nothing more. Everything else rides along as the `bibliograf`
package (found on the import path via `--paths`); this file is the only script
frozen as the program.

The one difference from `python -m bibliograf`: the exe binds an EPHEMERAL port
(`port=0`, OS-assigned) instead of the fixed dev 8765. A double-clicked exe must
never fight another program -- or a dev server -- for a fixed port, so it takes
whatever free port the OS hands out and opens the browser on the port actually
bound. Single-instance (frozen-only) is handled inside `run()` via a lockfile,
so several clicks still focus one server rather than starting many.

`--selftest` runs a deterministic smoke check instead of the server (used as the CI
release gate): it composes an EMPTY sheet to a real .docx in a temp dir and exits
0/1. That exercises the frozen openpyxl + compose + python-docx (+ lxml) path -- the
one thing a green PyInstaller build does NOT prove (that python-docx's template data
was collected into the onefile). No server, no lockfile; just an exit code.
"""

from bibliograf import server


def _selftest() -> int:
    import tempfile
    from pathlib import Path
    from bibliograf import sheet, reader, compose, output, profile
    tmp = Path(tempfile.mkdtemp())
    xlsx = tmp / "probe.xlsx"
    sheet.create(xlsx, profile="sgh-oik-pl", lang="pl")   # empty template
    reading = reader.read(xlsx)
    prof = profile.load("sgh-oik-pl")
    listing = compose.build_listing(reading.records, prof)
    docx = tmp / "probe.docx"
    output.to_docx(listing, docx, profile=prof, title="Bibliografia",
                   profile_name="sgh-oik-pl")
    ok = docx.is_file() and docx.stat().st_size > 0
    size = docx.stat().st_size if docx.is_file() else 0
    print(f"SELFTEST {'OK' if ok else 'FAILED'}: composed .docx = {size} B")
    return 0 if ok else 1


if __name__ == "__main__":
    import sys
    if "--selftest" in sys.argv:
        sys.exit(_selftest())
    from pathlib import Path
    from bibliograf import settings
    # A double-clicked exe's CWD is unpredictable (often C:\Windows\System32), so the
    # working folder must NOT default to it. Default to the exe's OWN directory (the
    # portable convention: keep your sheets next to the program); a folder the user
    # chose before is remembered across launches (settings.working_dir).
    start_dir = settings.working_dir(default=str(Path(sys.executable).parent))
    server.run(port=0, directory=start_dir)
