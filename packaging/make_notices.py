"""Assemble third-party/ into a single plain-text THIRD-PARTY-NOTICES.txt and print
it to stdout. CI redirects it into the GitHub Release so a user who downloads the exe
sees the bundled dependencies' licences without running it (MIT/BSD/PSF/MPL require the
notices to travel with every copy). The exe ALSO carries third-party/ internally (the
licence modal reads it) -- this is the same content in one file for the Release.

Reads third-party/COMPONENTS.tsv (component -> licence -> file -> build) + one verbatim
licence text per component. Nothing is hardcoded. Stdlib only; run from anywhere:
    python packaging/make_notices.py > THIRD-PARTY-NOTICES.txt
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
TP = ROOT / "third-party"


def build() -> str:
    tsv = TP / "COMPONENTS.tsv"
    rows = []
    for line in tsv.read_text(encoding="utf-8").splitlines():
        if line.strip():
            cols = (line.split("\t") + ["", "", "", ""])[:4]
            rows.append((cols[0], cols[1], cols[2].strip(), cols[3].strip()))

    out = ["THIRD-PARTY NOTICES for Bibliograf", "=" * 34, "",
           "Bibliograf bundles the third-party software listed below. The full text of",
           "each licence follows the table; these notices travel with every copy, as the",
           "MIT / BSD / PSF / MPL licences require. Bibliograf itself is GNU GPL v3 (see",
           "LICENSE); its source is at the repository named in SOURCE.txt.", ""]

    width = max(len(c) for c, _, _, _ in rows) + 2
    out.append(f"{'Component'.ljust(width)}{'Licence'.ljust(40)}Build")
    out.append(f"{'-' * (width - 1)} {'-' * 39} -----")
    for comp, lic, _stem, where in rows:
        out.append(f"{comp.ljust(width)}{lic.ljust(40)}{where}")
    out.append("")

    # Full licence text per distinct file, in stable order.
    seen = []
    for comp, lic, stem, _where in rows:
        if stem and stem not in seen:
            seen.append(stem)
    for stem in seen:
        lic = next(l for _c, l, s, _w in rows if s == stem)
        text = (TP / f"{stem}.txt").read_text(encoding="utf-8")
        out += ["", "=" * 78, f"===== {stem} -- {lic}", "=" * 78, "", text.rstrip()]
    return "\n".join(out) + "\n"


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stdout.write(build())
