# Bibliograf

Generate a formatted bibliography — a Word (`.docx`) document and Markdown —
from an Excel sheet, using swappable JSON **style profiles**. It runs entirely
in your browser or on your own computer: no accounts, no network, nothing is
ever uploaded.

## Get it

Two ways to use Bibliograf, both fully private — your spreadsheet never leaves
your device:

- **In your browser — [bibliograf.eu](https://bibliograf.eu).** Nothing to
  install. The whole tool runs inside your browser tab: your sheet is read and
  the bibliography is built locally, and nothing is uploaded anywhere.
- **Windows, portable — [download from Releases](https://github.com/witekin/bibliograf/releases).**
  A single `.exe`, no Python and no installation. Double-click it and it opens
  the same step-by-step page in your browser. Preferences (interface language,
  last folder) are remembered between runs. The file is unsigned, so Windows
  SmartScreen may warn you the first time — choose **More info → Run anyway**.

To run it from source instead (any platform), see **Run from source** below.

## What it is

You keep your sources in a plain Excel sheet, one per row. Bibliograf reads the
sheet and writes a finished, consistently formatted reference list — ready to
paste into a thesis or an article — in whatever citation style you point it at.
The style is a small JSON file, so switching from one publisher's rules to
another's is a single choice, not a manual rewrite.

The interface is bilingual (Polish / English), and the output language follows
the chosen style profile.

## What it does not do — on purpose

- **No in-text citations.** It builds the reference list, not the `(Author, year)`
  markers in the running text. That is a chosen boundary.
- **No Word add-in.** Researchers asked specifically not to have another overlay
  inside Word.
- **No source library with PDFs.** Zotero already does that, and does it better.
- **No accounts, no login, no sending anything to a server.**

## Privacy

Whether you use it in the browser or as the Windows build, Bibliograf reads and
writes files on your own device only. The browser version runs entirely in your
tab, so no server ever sees your data; the desktop version runs a small local
server on your own machine. Nothing leaves the computer.

## Style profiles

A profile is a JSON file describing one citation style: the templates per source
type, ordering, punctuation, and section structure. Profiles are the main thing
we expect others to contribute — corrections and new styles are welcome. The
package ships with profiles for Cite Them Right (13th edition) and for several
Polish academic styles.

## Run from source

For any platform, or to develop and contribute. You need Python 3.9 or newer and
the two libraries it uses to read `.xlsx` and write `.docx` (there are no other
dependencies):

```
pip install openpyxl python-docx
```

Then, from the folder where you unpacked the source, run:

```
python -m bibliograf
```

It starts a small local server and opens a page in your browser that walks you
through it step by step: pick a folder, create or open a sheet, fill in your
sources, and generate the bibliography. Closing the page stops the server.

## License

Copyright © 2026 WITEK.IN Łukasz Witek.

Bibliograf is free software under the [GNU General Public License v3.0](LICENSE).
You may use, study, share, and modify it — privately, at a university, or
commercially. If you distribute it or a modified version, you must pass on the
same freedoms and make your source available under the GPL, so it can never be
turned into a closed, proprietary product. Style-profile contributions are
welcome under the same terms.
