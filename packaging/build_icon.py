"""Regenerate packaging/bibliograf.ico from the brand mark -- a BUILD INPUT the
committed .ico is generated from; CI uses the committed file, so this runs only when
the mark changes. It ships in packaging/ as the corresponding source for the icon.

Single source of truth: the coloured favicon `MARK_COLOR` in `bibliograf.server`
(the same SVG the served page uses as /mark.svg), so the exe icon can never drift
from the page favicon. Rendered to a square, multi-resolution .ico.

Deps (build-only, isolated venv -- e.g. envs/build-spike): `resvg_py` (a
self-contained Rust SVG rasterizer -- works on Windows without native cairo, and
on the Linux CI runner too) and `Pillow`. Run from the repo root:
    python packaging/build_icon.py
"""

from __future__ import annotations

import io
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OUT = Path(__file__).resolve().parent / "bibliograf.ico"
SIZES = [(256, 256), (64, 64), (48, 48), (32, 32), (16, 16)]
# The package tree: ROOT/src in the dev repo, ROOT in the unified public repo.
PKG_ROOT = ROOT / "src" if (ROOT / "src").is_dir() else ROOT


def main() -> int:
    sys.path.insert(0, str(PKG_ROOT))
    from bibliograf import server            # the one brand-mark source of truth
    import resvg_py
    from PIL import Image

    raw = resvg_py.svg_to_bytes(svg_string=server.MARK_COLOR, width=512)
    png = bytes(raw)
    im = Image.open(io.BytesIO(png)).convert("RGBA")

    # The mark's viewBox is not square; centre it on a WHITE square (with a small
    # margin) so the icon is not stretched and reads as a clean white tile on the
    # taskbar/desktop rather than a bare transparent glyph.
    margin = im.width // 8
    side = max(im.size) + 2 * margin
    canvas = Image.new("RGBA", (side, side), (255, 255, 255, 255))
    canvas.paste(im, ((side - im.width) // 2, (side - im.height) // 2), im)
    canvas.convert("RGB").save(OUT, sizes=SIZES)
    print(f"wrote {OUT} ({OUT.stat().st_size} bytes) from bibliograf.server.MARK_COLOR")
    return 0


if __name__ == "__main__":
    sys.exit(main())
