"""Bibliograf — local operating page.

Why a page and not a terminal menu: the terminal does not show italics, and it
is italics that are the main difference between profiles. The page shows the
listing as it will come out in Word, and does so from the SAME fragments the
file is made of.

The layout follows the workflow, not the code structure:
    where are my files  →  which sheet  →  which style  →  do it  →  what came out
Things read once (the profile description, „how it works”) are collapsed and
stay so.

The scope is deliberately narrow: the page READS data and runs what already
works. Entries are not edited on it — Excel is for that. Should it start wanting
forms for correcting entries, that means it has left its scope.

No external dependencies: http.server from the standard library. It listens
only on 127.0.0.1 — this is an interface, not a service.
"""

from __future__ import annotations

import datetime
import html
import os
import re
import sys
import threading
import time
import traceback
import urllib.request
import webbrowser
from collections import Counter
from dataclasses import dataclass, field
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, urlencode, urlparse

from . import __version__ as PAGE_VERSION
from . import sheet as sheet_module
from . import reader, profile, compose, settings, output, convert, relabel
from .preview import _fragments_html
from .i18n import (t, current_lang, current_sheet_lang,
                   current_sheet_lang_linked, DEFAULT_LANG,
                   available_languages)
from .schema import COLUMNS_BY_NAME, NOTES_COLUMN, label_of, strip_em_dash
from .validator import (apply_notes, data_fingerprint, check,
                        CARD_STAMP_ROW, CARD_FINGERPRINT_ROW)
from .styles import MARK, MARK_COLOR, STYLE, WEB_STYLE

PROGRAM_NAME = "Bibliograf"

MAX_NOTES_ON_PAGE = 5



# ------------------------------------------------------------------ helpers --

def _open_in_system(path: Path) -> None:
    """Opens a file in the associated program or a folder in the file manager.

    Works because the server and the browser run on the SAME computer — the
    browser alone cannot open a local file (it blocks the http:// to file://
    transition). If someone ever ran the suite on another machine, the buttons
    would open files on the server side, not their own; that is why it listens
    only on 127.0.0.1.
    """
    if hasattr(os, "startfile"):                     # Windows
        try:
            # Windows does not give the foreground to a window opened by a
            # process that has no active window of its own — and our server in
            # the terminal has none. Without this, Explorer comes up minimized
            # on the taskbar and is easy to miss. ASFW_ANY (-1) lifts this block
            # for one call.
            import ctypes
            ctypes.windll.user32.AllowSetForegroundWindow(-1)
        except Exception:
            pass
        os.startfile(str(path))                   # noqa: S606
        # A FOLDER opens Explorer, a fresh process the call above already lifts.
        # A FILE handed to an already-running Word/Excel opens in that long-lived
        # process (DDE) and stays in the background — only that case needs the
        # extra push (UAT #15). Left off folders, whose behaviour is proven.
        if path.is_file():
            _lift_document_window(path)
        return
    import shutil
    import subprocess
    for command in ("open", "xdg-open"):             # macOS, then Linux
        if shutil.which(command):
            subprocess.Popen([command, str(path)])
            return


def _lift_document_window(path: Path) -> None:
    """UAT #15 (experiment): bring a just-opened document to the foreground.

    `os.startfile` foregrounds a freshly SPAWNED process, so Explorer (new each
    time) comes up in front; but a document handed to an ALREADY-RUNNING Word or
    Excel opens in that long-lived process and stays behind, only flashing in the
    taskbar. Here we poll briefly for the window whose title carries the file's
    name and lift it — bouncing through minimize→maximize, which Windows lets take
    the foreground even from a windowless background process (and leaves the
    document maximized, not in the small default window Word opens behind).

    Entirely BEST-EFFORT and NON-BLOCKING: it runs on a daemon thread so the HTTP
    response never waits, and every failure is swallowed, leaving the plain
    `os.startfile` behaviour untouched. Windows only (guarded by the caller)."""
    try:
        import ctypes
        import threading
        import time
        from ctypes import wintypes
    except Exception:
        return
    stem = path.stem.lower()

    def run() -> None:
        try:
            user32 = ctypes.windll.user32
            found: list[int] = []
            proto = ctypes.WINFUNCTYPE(ctypes.c_bool, wintypes.HWND,
                                       wintypes.LPARAM)

            def visit(hwnd, _lparam):
                if not user32.IsWindowVisible(hwnd):
                    return True
                length = user32.GetWindowTextLengthW(hwnd)
                if length <= 0:
                    return True
                buf = ctypes.create_unicode_buffer(length + 1)
                user32.GetWindowTextW(hwnd, buf, length + 1)
                title = buf.value.lower()
                # The generated file stem is long and unique; pairing it with the
                # app name keeps a stray match from lifting the wrong window.
                if stem in title and ("word" in title or "excel" in title):
                    found.append(hwnd)
                    return False
                return True

            callback = proto(visit)
            for _ in range(40):                # ~6 s; Office cold start is slow
                found.clear()
                user32.EnumWindows(callback, 0)
                if found:
                    hwnd = found[0]
                    user32.ShowWindow(hwnd, 6)      # SW_MINIMIZE
                    user32.ShowWindow(hwnd, 3)      # SW_MAXIMIZE -> foreground + full
                    user32.SetForegroundWindow(hwnd)
                    return
                time.sleep(0.15)
        except Exception:
            pass

    threading.Thread(target=run, daemon=True).start()


def _sheets_in(directory: Path) -> tuple[list[str], int]:
    """.xlsx files with a data card, plus the count of skipped ones.

    The user's folder also holds sheets unrelated to this program — earlier the
    page took the first from the list and showed a missing-sheet error. We read
    only the sheet names, in read-only mode, without loading the data. The
    skipped counter is there so that one's own corrupt file does not vanish from
    the list without a trace.

    Both the current data card and the OLD (pre-rename) one count as ours: an old
    sheet must stay selectable so the user can pick it and be offered conversion.
    Before the card rename this was automatic (old and current sheets shared the
    „Zrodla" card); now the two names differ, so we accept either.
    """
    from openpyxl import load_workbook
    ours, others = [], 0
    for file in sorted(directory.glob("*.xlsx")):
        if file.name.startswith("~$"):
            continue
        try:
            wb = load_workbook(file, read_only=True)
            sheets = wb.sheetnames
            wb.close()
        except Exception:
            others += 1
            continue
        if reader.DATA_SHEET in sheets or reader.OLD_DATA_SHEET in sheets:
            ours.append(file.name)
        else:
            others += 1
    return ours, others


def _name_stem(file: Path, profile_name: str) -> str:
    """The Word file name without a doubled style.

    The Excel file is already named „…-sgh-oik-pl.xlsx", so appending the style
    once more gave „…-sgh-oik-pl-sgh-oik-pl.docx". We cut the ending off if it is there.
    """
    stem = re.sub(r"^przyklad-", "", file.stem)
    for name in profile.list_profiles():
        if stem.endswith(f"-{name}"):
            stem = stem[: -len(name) - 1]
            break
    return f"{stem}-{profile_name}"


def _when(file: Path) -> str:
    stamp = datetime.datetime.fromtimestamp(file.stat().st_mtime)
    return stamp.strftime("%d.%m.%Y, %H:%M")


def _link(**params) -> str:
    return "/?" + urlencode({k: v for k, v in params.items() if v})


def _sheet_in_dir(directory: Path, name: str) -> Path | None:
    """A sheet from the working directory. We do not go outside this directory.

    Pure resolution — no socket, no request state — so both the action logic and
    the HTTP handler can share it.
    """
    if not name:
        return None
    target = (directory / Path(name).name).resolve()
    if target.parent != directory.resolve() or not target.exists():
        return None
    return target


def _sheet_profile_of(directory: Path, name: str) -> str:
    """The style profile a sheet was saved with (its „Ustawienia” card), migrated
    through the L3 rename, or "" if absent / unshipped / unreadable.

    The profile is a property of a SPECIFIC bibliography, so opening a sheet adopts
    it — the settings precedence (sheet card beats settings.json). Read light and
    fail soft: a bad file simply yields "", never an error on selection.
    """
    path = _sheet_in_dir(directory, name)
    if path is None:
        return ""
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True)
        try:
            raw = sheet_module._read_interface_setting(wb, "profile", "")
        finally:
            wb.close()
    except Exception:
        return ""
    raw = settings.RENAMED_PROFILES.get(raw, raw)   # pre-rename name → current
    return raw if raw in profile.list_profiles() else ""


# ----------------------------------------------------------------- bloki strony --



# Remembered result of the last reads. Key: normalized path, modification time
# in nanoseconds, size and profile name -- the profile, because the notes depend
# on the mandatory fields, and those are in the profile. We compare for
# EQUALITY, never with a „newer than" relation: a restored copy keeps its
# modification time, so „newer than" would give a false hit. We keep two
# entries, because records of a dozen thousand items take memory, and nobody
# looks further back.
_CACHE: dict[tuple, dict] = {}
CACHED = 2


def _cache_key(file, profile_name: str):
    try:
        stat_info = file.stat()
    except OSError:
        return None
    return (os.path.normcase(str(file)), stat_info.st_mtime_ns, stat_info.st_size,
            profile_name)


def _file_state(file, profile_name):
    """What is known about the file WITHOUT writing to it.

    The heart of the change: we count gaps on every visit to the page. Earlier,
    to see where things stood, one had to click an action that modifies the
    user's file — and correcting a bibliography spreads over days.
    """
    if file is None:
        return None
    key = _cache_key(file, profile_name)
    if key is not None and key in _CACHE:
        return _CACHE[key]
    try:
        prof = profile.load(profile_name)
        reading = reader.read(file)
        # The style the SHEET itself carries (migrated through the L3 rename), so the
        # data step can offer to save when the chosen style differs from it -- the
        # profile is folded into the freshness fingerprint too, but only for an
        # already-STAMPED sheet; this covers the never-stamped clean sheet. Filtered to
        # a SHIPPED profile (like _sheet_profile_of and web/app.py): an unshippable ghost
        # style must not read as a permanent, unclearable mismatch the dropdown can't fix.
        saved = reading.settings.get("profile") or ""
        saved = settings.RENAMED_PROFILES.get(saved, saved)   # pre-rename name → current
        state = dict(items=len(reading.records), notes=check(reading, prof),
                     records=reading.records, prof=prof, error=None,
                     old_format=False,
                     saved_profile=saved if saved in profile.list_profiles() else "",
                     interface_language=reading.settings.get("interface_language"))
    except reader.OldFormatError:
        # An older-format sheet: not a generic error but a conversion candidate.
        # We mark it so step 4 shows the „Konwertuj" offer in place of the error.
        # Not cached, like other read failures — a converted file must be
        # re-read fresh.
        return dict(items=0, notes=[], records=[], prof=None, error=None,
                    old_format=True)
    except Exception as err:
        # No caching: on error we want to retry every time, because the cause is
        # sometimes a file mid-save by Excel.
        return dict(items=0, notes=[], records=[], prof=None, error=str(err),
                    old_format=False)
    if key is not None:
        while len(_CACHE) >= CACHED:
            _CACHE.pop(next(iter(_CACHE)))
        _CACHE[key] = state
    return state


# Icons drawn from scratch: nine simple shapes, one stroke width, color
# inherited from the button via `currentColor`, so none shouts louder than the
# label. We do not take a borrowed set, because at this scale there is nothing
# to borrow, and it is one license file fewer to mind. The Word and Excel logos
# are deliberately omitted: trademarks are protected regardless of the SVG
# file's license, and a sheet grid and a lined page read the same way.
ICONS = {
    "pencil": '<path d="M4 20v-3L16 5l3 3L7 20H4z"/><path d="M14.5 6.5l3 3"/>',
    "folder": '<path d="M3 8V6a1 1 0 011-1h5l2 2h8a1 1 0 011 1v1"/>'
              '<path d="M3 8h18l-2 10a1 1 0 01-1 1H4a1 1 0 01-1-1V8z"/>',
    "eye": '<path d="M2 12s3.5-6 10-6 10 6 10 6-3.5 6-10 6-10-6-10-6z"/>'
           '<circle cx="12" cy="12" r="2.6"/>',
    "page_plus": '<path d="M14 3H6a1 1 0 00-1 1v16a1 1 0 001 1h12a1 1 0 '
                   '001-1V8l-5-5z"/><path d="M14 3v5h5"/>'
                   '<path d="M12 12v5M9.5 14.5h5"/>',
    "up": '<path d="M4 16v3a1 1 0 001 1h14a1 1 0 001-1v-3"/>'
              '<path d="M12 15V4"/><path d="M8 8l4-4 4 4"/>',
    "grid": '<rect x="3.5" y="4.5" width="17" height="15" rx="1"/>'
              '<path d="M3.5 9.5h17M3.5 14.5h17M9.5 4.5v15M15 4.5v15"/>',
    "search": '<circle cx="10.5" cy="10.5" r="6.5"/><path d="M15.5 15.5L21 21"/>',
    "page_text": '<path d="M14 3H6a1 1 0 00-1 1v16a1 1 0 001 1h12a1 1 0 '
                    '001-1V8l-5-5z"/><path d="M14 3v5h5"/>'
                    '<path d="M8 12h8M8 15h8M8 18h5"/>',
    "down": '<path d="M12 3v12"/><path d="M7.5 10.5L12 15l4.5-4.5"/>'
             '<path d="M4 20h16"/>',
    "question": '<path d="M9 9a3 3 0 116 0c0 2-3 2.2-3 4.5"/>'
                '<path d="M12 17.5v.01"/>',
    "check": '<path d="M5 12.5l4.5 4.5L19 7.5"/>',
    "exclamation": '<path d="M12 6.5v7"/><path d="M12 17.5v.01"/>',
    "globe": '<circle cx="12" cy="12" r="9"/><path d="M12 3v18"/>'
             '<path d="M3 12h18"/><path d="M12 3c-3.6 3-3.6 15 0 18"/>'
             '<path d="M12 3c3.6 3 3.6 15 0 18"/>'
             '<path d="M4.6 7.5h14.8"/><path d="M4.6 16.5h14.8"/>',
}


def _icon(name: str, stroke: str = "1.8") -> str:
    return (f'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" '
            f'stroke-width="{stroke}" stroke-linecap="round" '
            f'stroke-linejoin="round" aria-hidden="true">{ICONS[name]}</svg>')


# Step badge for „Stan danych”: state -> (css class, icon, stroke width).
STEP_BADGES = {
    "pending": ("pending", "question", "2.2"),
    "ok": ("ok", "check", "2.4"),
    "warning": ("warning", "exclamation", "2.2"),
    "error": ("error", "exclamation", "2.2"),
}


def _step_badge(number: int, state: str) -> str:
    """A circle with a number, or with a state glyph when the step has something to say."""
    if state not in STEP_BADGES:
        return f'<span class="step">{number}</span>'
    css_class, icon, width = STEP_BADGES[state]
    return (f'<span class="step glyph {css_class}">{_icon(icon, width)}</span>')


def _short_path(path: Path, levels: int = 2) -> str:
    """The last two levels with a leading „…\”.

    The full path adds nothing on the main view -- the eye looks for the answer
    „which folder am I in”, and the last two levels carry that. The leading
    ellipsis with a slash matters: without it the shortcut looks like a relative
    path. The full one stays in the tooltip and in the „Zmień” dialog.
    """
    parts = [c for c in path.parts if c not in ("\\", "/")]
    if len(parts) <= levels:
        return str(path)
    return "…\\" + "\\".join(parts[-levels:])


def _items_count(n: int) -> str:
    """Nominative: „1 pozycja ma komplet”. Declined by the i18n plural selector."""
    return t("html.items_count", count=n)


def _checked_items(n: int) -> str:
    """Accusative: „Sprawdzono 1 pozycję”. The nominative gave „1 pozycja” here."""
    return t("html.checked_items", count=n)


def _check_stamp(file: Path, profile_name: str = "") -> tuple[str, bool]:
    """When the file was checked and whether the data changed since then.

    We measure freshness by a content fingerprint, not the clock. Comparing the
    stamp with the file's modification time had minute resolution and a margin,
    so a correction entered right after checking fit within that margin and the
    page showed a false „notes current”. The fingerprint answers directly:
    whether the data is the same as at the check.

    Returns ("", False) when the file was not checked.
    """
    from openpyxl import load_workbook
    try:
        wb = load_workbook(file, read_only=True)
        if reader.VALIDATION_SHEET not in wb.sheetnames:
            wb.close()
            return "", False
        # Read the freshness fields BY POSITION, not by the column-A label. The
        # label („Sprawdzono"/„Odcisk danych") is display text that i18n
        # translates; keying on it would return nothing after translation and the
        # page would silently claim „notes current". The card is written in a
        # fixed order by validator._summary_sheet -- those row constants are the
        # contract between writer and reader.
        stamp = fingerprint = ""
        for i, row in enumerate(
                wb[reader.VALIDATION_SHEET].iter_rows(min_row=1, max_col=2,
                                          values_only=True),
                start=1):
            if i == CARD_STAMP_ROW:
                stamp = str(row[1] or "")
            elif i == CARD_FINGERPRINT_ROW:
                fingerprint = str(row[1] or "")
                break
        wb.close()
    except Exception:
        return "", False
    if not stamp:
        return "", False
    if not fingerprint:
        return stamp, False         # file checked by an older program version
    # The profile is folded into the fingerprint (validator.data_fingerprint), so
    # switching styles reads here as changed data. No separate parse of the stamp
    # text -- that parse hung on the Polish word „profil" and i18n would break it.
    return stamp, fingerprint != data_fingerprint(file, profile_name)


# How many notes show before they have to be expanded. Five fit without
# scrolling and are enough to judge the character of the problems.
NOTES_VISIBLE = 5


def _check_block(state, file: Path) -> str:
    """One summary and one notes table.

    Earlier the same thing was shown twice: „Braki w danych” counted on entering
    the page and „Wynik” after clicking Sprawdź -- two headings, two summaries
    and two lists talking about the same file. Also gone are the per-field
    counters („1 redaktorzy” -- the field name in the plural nominative
    regardless of the number) and the word „brak” next to warnings, where nothing
    is missing, because the field is filled in, just written differently than it
    should be.
    """
    notes = state["notes"]
    errors_n = sum(1 for u in notes if u.is_error)
    warnings_n = len(notes) - errors_n

    if not notes and not state["items"]:
        # An empty sheet (the freshly downloaded template, uploaded back) has no
        # notes, but „everything is in order” would be a small lie -- nothing was
        # composed, the sheet is simply empty. Say so plainly, with an amber call
        # to action mirroring the green „all in order” verdict. The verdict is a
        # <strong>: `.summary strong { font-size:inherit }` beats `.warning`'s
        # smaller size, so it reads full-size amber, level with the green one.
        summary = t("html.check_empty",
                    verdict=('<strong class="warning">'
                             + t("html.check_empty_verdict") + "</strong>"))
    elif not notes:
        summary = t("html.check_all_ok",
                    items=f'<strong>{_checked_items(state["items"])}</strong>',
                    verdict=('<strong class="good">'
                             + t("html.check_all_ok_verdict") + "</strong>"))
    else:
        what = []
        if errors_n:
            what.append(f'<strong class="error">{errors_n} '
                        + t("html.check_errors", count=errors_n)
                        + "</strong>")
        if warnings_n:
            what.append(f'<strong class="warning">{warnings_n} '
                        + t("html.check_warnings", count=warnings_n)
                        + "</strong>")
        summary = t("html.check_summary",
                    items=f'<strong>{_checked_items(state["items"])}</strong>',
                    parts=" i ".join(what))

    # Separating two things of different age, because standing side by side
    # without saying so was misleading: the table talks about the DATA and is
    # counted now, the note under the button about what is entered in EXCEL.
    c = [f'<p class="summary">{summary}</p>',
         '<p class="fineprint">' + t("html.check_now") + "</p>"]
    if notes:
        # As many show at once as fit without scrolling; the rest is revealed by
        # a toggle, and it reveals ALL of them. A fixed height with a drag handle
        # left an empty rectangle with one note and forced manual expanding with
        # many.
        # A toggle without a script: the checkbox is hidden, the style reacts to
        # :checked. Without a `name` attribute, so it does not enter the
        # submitted form.
        sorted_notes = sorted(notes, key=lambda x: (not x.is_error, x.row))
        hidden_n = max(0, len(sorted_notes) - NOTES_VISIBLE)
        c.append('<div class="notes-table">')
        if hidden_n:
            c.append('<input type="checkbox" id="all-notes" hidden>')
        c += ["<table><thead><tr><th>" + t("html.check_col_state")
              + "</th><th>" + t("html.check_col_row") + "</th><th>"
              + t("html.check_col_note") + "</th></tr></thead><tbody>"]
        for nr, u in enumerate(sorted_notes):
            css_class = "error" if u.is_error else "warning"
            title = (t("html.check_title_error") if u.is_error
                     else t("html.check_title_warn"))
            extra_attr = ' class="rest"' if nr >= NOTES_VISIBLE else ""
            c.append(f"<tr{extra_attr}><td>"
                     f'<span class="state {css_class}" title="{title}">'
                     + _icon("exclamation", "2.4") + "</span></td>"
                     f"<td>{u.row}</td><td>{html.escape(u.content)}</td></tr>")
        c.append("</tbody></table>")
        if hidden_n:
            c.append('<label for="all-notes" class="more">'
                     '<span class="when-collapsed">'
                     + t("html.check_more", count=hidden_n) + "</span>"
                     '<span class="when-expanded">'
                     + t("html.check_collapse") + "</span></label>")
        c.append("</div>")
    # The notes column is named in the SHEET's OWN language, not the interface
    # language (UAT #6): the footnote DESCRIBES the file's contents, so an English
    # sheet read under a Polish UI must say „Validation notes", not „Uwagi
    # walidacji" — the same write-path rule as apply_notes. The card „Validation"
    # is language-independent (reader.VALIDATION_SHEET), so it stays a literal in
    # the clause. The verb is „trafiają do"/„go into" (purpose, not a false past
    # tense — UAT #8): the notes may not be in the file yet.
    sheet_lang = state.get("interface_language") or DEFAULT_LANG
    c.append('<p class="fineprint">'
             + t("html.check_footnote",
                 file=f"<code>{html.escape(file.name)}</code>",
                 column=html.escape(label_of(NOTES_COLUMN, sheet_lang))) + "</p>")
    return chr(10).join(c)


def _confirm_body(notes) -> str:
    """The one sentence inside the „generate despite the notes?” question: how many
    notes there are and how many entries stay incomplete. Shared by the local
    build's `_confirm_dialog` and the www build (which wraps it in its own dialog
    shell, opened by main.js), so the warning reads identically on both."""
    count = len(notes)
    gaps = len({u.row for u in notes if u.is_error})
    # gaps == 0 is a DIFFERENT sentence (no number), not a plural form -- two keys.
    what = (t("html.confirm_gaps", count=gaps) if gaps
            else t("html.confirm_no_gaps"))
    # The <strong>-wrapped count+noun is one slot; the verb declines on its own.
    return t("html.confirm_body",
             verb=t("html.confirm_verb", count=count),
             notes=(f"<strong>{count} "
                    + t("html.confirm_notes", count=count) + "</strong>"),
             what=what)


def _confirm_dialog(notes) -> str:
    """The question before composing, when the check found something.

    The button belongs to the steps form via the `form` attribute, not to its
    own form inside the dialog. HTML does not allow a form within a form: the
    browser then closed the outer form at the sight of the inner one, so
    everything after the dialog -- including the card with the finished file --
    fell outside the steps panel. It showed up as „the frame drives out of the
    green field".

    The notes are by this point already saved in Excel, because generating runs
    a full check -- the message talks about the file's state, not a promise.
    """
    body = _confirm_body(notes)
    return f'''
<dialog id="mconfirm" class="dialog">
  <h2>{t("html.confirm_title")}</h2>
  <p>{body}</p>
  <div class="slim-row">
    <button type="submit" form="steps" formaction="/" name="anyway" value="1"
            class="primary">{t("html.confirm_yes")}</button>
    <button type="button" class="secondary"
            onclick="document.getElementById('mconfirm').close()"
            >{t("html.confirm_back")}</button>
  </div>
</dialog>
<script>document.getElementById('mconfirm').showModal();</script>'''


def _convert_offer(filename: str, transport: str = "portable") -> str:
    """The offer shown in place of the error when the chosen sheet is an OLD
    format the reader refused (OldFormatError). A red card with one convert button.

    Shared by both builds, only the button's action swapped — the same „render
    through one place” rule as the rest of the page:

    * portable: the button POSTs to ``/convert`` (``type=submit`` + ``formaction``
      on the ``#steps`` form, NOT a nested form — HTML forbids a form inside a
      form; ``formnovalidate`` so the modals' required fields do not block it). The
      converter writes a NEW file beside the original, which is left untouched.
    * browser: no server and no folder — the button carries ``data-action`` that
      main.js wires to convert IN PLACE (the uploaded copy in the tab's memory is
      replaced with the converted one and re-validated), so the wording differs
      too (``web.convert_offer`` speaks of replacing the loaded file, not a new
      file on disk).
    """
    browser = transport == "browser"
    if browser:
        message = t("web.convert_offer", file=f"<code>{html.escape(filename)}</code>")
        button = ('<button type="button" class="primary" data-action="convert">'
                  + _icon("page_plus") + t("html.convert_offer_button") + "</button>")
    else:
        message = t("html.convert_offer", file=f"<code>{html.escape(filename)}</code>")
        button = ('<button type="submit" formaction="/convert" formnovalidate '
                  'name="purpose" value="convert" class="primary">'
                  + _icon("page_plus") + t("html.convert_offer_button") + "</button>")
    return ('<div class="message error">' + message
            + '<div class="buttons">' + button + "</div></div>")


def _mismatch_banner(sheet_lang: str, target_lang: str,
                     transport: str = "portable") -> str:
    """The header-language mismatch offer: an amber card saying the open sheet's
    headers are in one language while the target is another, plus a „relabel to X”
    button. Shared by both builds, only the button's action swapped — the local
    build opens the `mmismatch` confirm dialog (which POSTs /relabel); the browser
    carries data-action so main.js relabels IN PLACE (the working copy's headers
    are translated and re-validated, the same as the convert flow)."""
    browser = transport == "browser"
    current = html.escape(t("html.lang_name_" + sheet_lang))
    target = html.escape(t("html.lang_name_" + target_lang))
    if browser:
        action = f'data-action="relabel" data-lang="{html.escape(target_lang)}"'
    else:
        action = "onclick=\"document.getElementById('mmismatch').showModal()\""
    return (
        '\n        <div class="message warning">'
        + t("html.mismatch_banner", current=current, target=target)
        + '<div class="buttons"><button type="button" class="secondary" '
        + action + ">"
        + t("html.mismatch_relabel", target=target)
        + "</button></div></div>")


def _relabel_success(new_name: str,
                     unrecognized: list[tuple[str, int, str]],
                     target_lang: str) -> str:
    """The HOLD message after ``/relabel`` — shown only when the core left cells
    it could not recognize (fork C: a `typ`/`ze_zm` value in no shipped language).
    A clean relabel no longer reaches here: `_relabel` redirects to the result
    like `/convert` (UAT #10), so this path exists to KEEP the user on the current
    file and show which cells stayed in the old spelling before they switch.

    It NAMES the new file ``<stem>-<lang>.xlsx``, lists the unrecognized rows, and
    OFFERS to switch to it (a plain GET link). The switch button reuses
    ``convert_success_button`` (same clause, deduplicated).
    """
    # Switching to the result changes only the open sheet; directory and profile
    # are unchanged server state, so the link carries a bare file name, no path.
    link = _link(set_sheet=new_name)
    parts = ['<div class="message">',
             t("html.relabel_success",
               file=f"<code>{html.escape(new_name)}</code>",
               lang=t("html.lang_name_" + target_lang))]
    if unrecognized:
        rows = "".join(
            "<li>" + t("html.relabel_unrec_row", row=row,
                       column=html.escape(strip_em_dash(label_of(field))),
                       value=html.escape(value)) + "</li>"
            for field, row, value in unrecognized)
        parts.append('<p class="warning">' + t("html.relabel_unrecognized")
                     + "</p><ul>" + rows + "</ul>")
    parts.append(f'<div class="buttons"><a class="download" href="{link}">'
                 + _icon("grid") + t("html.convert_success_button") + "</a></div>")
    parts.append("</div>")
    return "".join(parts)


def _relabel_exists_offer(existing: Path, target_lang: str) -> str:
    """Shown when „Translate" is clicked but the target already exists
    (`relabel.OutputExistsError`). Instead of dead-ending on „delete it or
    rename", we OFFER to switch to the translation that is already there — the
    common „do it a second time" case is simply „switch, it's already made"
    (UAT #10). A genuine re-translation (the source changed) still needs the old
    file removed, which the message states. Amber „.message.warning" tier:
    advisory and actionable, not an error — the file existing is fine.
    """
    link = _link(set_sheet=existing.name)
    return (
        '<div class="message warning">'
        + t("html.relabel_exists",
            file=f"<code>{html.escape(existing.name)}</code>",
            lang=t("html.lang_name_" + target_lang))
        + f'<div class="buttons"><a class="download" href="{link}">'
        + _icon("grid") + t("html.relabel_exists_switch") + "</a></div></div>")


def render_action_result(result: "ActionResult") -> str:
    """The HTML fragment for the outcome of an action. Takes the DATA `perform`
    produced and formats it — no file access, no side effects, only text.

    Split from the logic so the same outcome renders identically wherever it is
    shown, and so the logic can be reasoned about without HTML in the way.
    """
    kind = result.kind
    if kind == "no_file":
        return '<div class="message error">' + t("html.no_file") + "</div>"
    if kind == "profile_errors":
        items = "".join(f"<li>{html.escape(b)}</li>" for b in result.profile_errors)
        return ('<div class="message error">'
                + t("html.profile_errors", errors=f"<ul>{items}</ul>")
                + "</div>")
    if kind == "old_format":
        return _convert_offer(result.target_name)
    if kind == "check_locked":
        return ('<div class="message error">'
                + html.escape(result.err_text) + "</div>")
    if kind == "checked":
        return ""
    if kind == "confirm":
        return _confirm_dialog(result.notes)
    if kind == "compose_locked":
        return ('<div class="message error">'
                + t("html.compose_locked",
                    file=f"<code>{html.escape(result.target_name)}</code>")
                + "</div>")
    if kind == "composed":
        warning = (t("html.composed_skipped", skipped=result.skipped)
                   if result.skipped else "")
        if result.not_saved and result.not_saved[0] == "perm":
            not_saved = (' <span class="warning">'
                         + t("html.composed_not_saved_perm",
                             err=html.escape(result.not_saved[1])) + "</span>")
        elif result.not_saved and result.not_saved[0] == "generic":
            not_saved = (' <span class="warning">'
                         + t("html.composed_not_saved_generic") + "</span>")
        else:
            not_saved = ""
        return ('<div class="message">'
                + t("html.composed",
                    items=f"<strong>{_checked_items(result.composed)}</strong>",
                    file=f"<code>{html.escape(result.saved_name)}</code>",
                    warning=warning, not_saved=not_saved)
                + "</div>")
    raise ValueError(f"unknown result kind: {kind!r}")


def _step4_block(state, file, content, profile_name=""):
    """The whole „Stan danych" step -- sheet state, notes and the click's effect.

    Earlier the gaps sat in a separate section below, and the check result even
    lower. Three places talking about the same file, and none said whether the
    notes in Excel are still current -- the step could be missed without a
    trace. The four states below close that gap.

    Returns (html, done) -- the second element ticks off the step number.
    """
    if file is None or state is None:
        return ('<p class="fineprint" style="margin:.35rem 0 0">'
                + t("html.step4_no_file") + "</p>"), ""
    if state.get("old_format"):
        # The file is an earlier format. In place of a generic read error we
        # offer conversion; the red badge marks that the step needs attention.
        return _convert_offer(file.name), "error"
    if state.get("error"):
        # We show the error text verbatim. Until now EVERY cause -- an
        # incompatible format version, a missing „Zrodla" sheet, a file mid-save
        # -- gave „Najpierw wybierz plik Excela w kroku 3”, although the file was
        # chosen and the reader knew the real reason and stated it in full.
        return ('<div class="message error">'
                + t("html.step4_read_error",
                    err=html.escape(state["error"])) + "</div>"), "error"

    # The style the sheet itself carries vs the chosen one -- computed BEFORE the empty
    # check, so a 0-row sheet whose saved style differs can still be saved.
    saved_profile = state.get("saved_profile") or ""
    profile_differs = bool(saved_profile) and profile_name != saved_profile

    if not state["items"]:
        if not profile_differs:
            return ('<p class="empty">' + t("html.step4_empty") + "</p>"), ""
        # 0 rows, but the chosen style differs from the one the sheet carries: offer to
        # save that style into the (still empty) sheet, above the "file is empty" note.
        return ('<button type="submit" formaction="/check" class="primary next">'
                + _icon("pencil") + t("html.step4_save_button") + "</button>"
                + '<p class="fineprint" style="margin:.35rem 0 .6rem">'
                + t("html.step4_reason") + "</p>"
                + '<p class="empty">' + t("html.step4_empty") + "</p>"), ""

    stamp, stale = _check_stamp(file, profile_name)
    gaps = [u for u in state["notes"] if u.is_error]

    # The badge speaks about the STATE OF THE DATA, not whether someone clicked.
    # Checking happens by itself on every visit, so there is no „unknown"
    # situation anymore -- the blue question mark was needed only when the result
    # was known only after an action.
    if gaps:
        step_state = "error"
    elif state["notes"]:
        step_state = "warning"
    else:
        step_state = "ok"

    # The button appears when the sheet's content differs from what is on screen.
    # Not „when there are notes": it also serves for CLEANUP. After correcting
    # all gaps, colors and notes from the previous run still sit in the sheet and
    # only this click removes them -- with an „are there notes" condition the
    # button would disappear exactly when it is most needed.
    # ...and it also appears when the chosen style differs from the one the SHEET
    # carries: `profile_differs` is computed above (before the empty check).
    mismatch = stale or (not stamp and bool(state["notes"])) or profile_differs

    c = []
    if mismatch:
        # One why-agnostic line: stale / unsaved notes / style-changed can all be true
        # at once, so a single honest statement cannot lie or mis-combine. The specifics
        # live in the notes table below and in convert/relabel's own confirmations.
        reason = t("html.step4_reason")
        # Yellow, because it is the only thing in the step to click, and it
        # should catch the eye. A pencil, not a magnifier: the button no longer
        # checks, it writes.
        c += ['<button type="submit" formaction="/check" class="primary next">'
              + _icon("pencil") + t("html.step4_save_button") + "</button>",
              f'<p class="fineprint" style="margin:.35rem 0 .6rem">{reason}</p>']
    else:
        c.append('<p class="good" style="margin:.35rem 0 .6rem;'
                 'font-size:.86rem">' + t("html.step4_current") + "</p>")
    # The last click's effect goes RIGHT UNDER THE BUTTON, not under the table.
    # The message „the sheet is open in Excel" landed at the very bottom, a
    # dozen-odd table rows below the button it concerned — so it looked as if the
    # click did nothing.
    if content:
        c.append(content)
    c += ['<div class="step-result">', _check_block(state, file), "</div>"]
    return chr(10).join(c), step_state


def _result_card(docx_name: str, meta_html: str, badge_html: str,
                 buttons_html: str) -> str:
    """The finished-file card: the file name, the „N entries, style X, made DATE”
    line, a freshness badge and the action buttons.

    Shared by the local build's `_work_block` (open-in-Word + download, the file
    read from disk) and the www build's `web/app.py` (download links, from the
    bytes just composed in memory). One card, only the actions differ — the same
    „no dualism” rule as the rest of the page: the result looks identical, the
    transport swaps underneath."""
    return ('<div class="card action"><div class="done"><div>'
            f"<code>{html.escape(docx_name)}</code>"
            f'<div class="fineprint">{meta_html}</div>'
            f"<div>{badge_html}</div></div>"
            f'<div class="two-buttons">{buttons_html}</div></div></div>')


def _work_block(state, file, profile_name, directory):
    """The action and its effect in one card, the finished file right under the button.

    Earlier the row with the finished Word file sat at the end of the page,
    behind the gaps — and it is the thing the supervisor comes for. Since the
    gaps do not block making a bibliography, they cannot stand before its result.
    """
    docx = None
    if file is not None:
        candidate = directory / (_name_stem(file, profile_name) + ".docx")
        if candidate.exists():
            docx = candidate
    if docx is None:
        card = ('<div class="card action"><p class="empty">'
                + t("html.work_none") + "</p></div>")
    else:
        outdated = file is not None and docx.stat().st_mtime < file.stat().st_mtime
        badge = ('<span class="warning">'
                 + t("html.work_outdated",
                     label=f'<strong>{t("html.work_outdated_label")}</strong>')
                 + "</span>" if outdated else
                 '<span class="ok">' + t("html.work_current") + "</span>")
        count = state["items"] if state else 0
        meta = t("html.work_meta", items=_items_count(count),
                 style=html.escape(profile_name), when=_when(docx))
        buttons = ('<button type="submit" class="download" formaction="/open"'
                   ' formnovalidate name="purpose" value="docx">'
                   + _icon("page_text") + t("html.work_open_word") + "</button>"
                   f'<a class="download" href="/download?file={quote(docx.name)}">'
                   + _icon("down") + t("html.work_download") + "</a>")
        card = _result_card(docx.name, meta, badge, buttons)

    right = ['<div class="aside">']
    if file is not None and (file.parent / f"~${file.name}").exists():
        right.append('<p class="warning">'
                     + t("html.work_excel_open") + "</p>")
    right.append("</div>")
    return '<div class="busy">' + card + "".join(right) + "</div>"


EXAMPLE_ROWS = [
    dict(type="book", language="pl", authors="Koźmiński, Andrzej Krzysztof",
         year="2004", title="Zarządzanie w warunkach niepewności",
         publisher="Wydawnictwo Naukowe PWN", place="Warszawa"),
    dict(type="article", language="en", authors="Teece, David J.", year="2007",
         title="Explicating dynamic capabilities",
         journal="Strategic Management Journal", volume="28", issue="13",
         pages="1319-1350"),
    dict(type="chapter", language="pl", authors="Nowak, Anna", year="2020",
         title="Rola rady nadzorczej",
         container_title="Nadzór korporacyjny w praktyce",
         editors="Rudolf, Stanisław", publisher="Oficyna Wydawnicza SGH",
         place="Warszawa", pages="15-32"),
]


def _style_example(profile_name):
    """Three made-up entries composed in this style — book, article, chapter.

    Generic, not from the user's file: they show the difference between styles
    also when the file is empty or not yet chosen, and they are the same every
    time, so they can be compared across styles.
    """
    from .schema import COLUMNS
    try:
        prof = profile.load(profile_name)
    except profile.ProfileError:
        return '<p class="empty">' + t("html.style_load_error") + "</p>"
    lines = []
    for template in EXAMPLE_ROWS:
        data = {k.name: "" for k in COLUMNS}
        data.update(template)
        lines.append("<li>" + _fragments_html(
            compose.compose_entry(reader.Record(2, data), prof)) + "</li>")
    return '<ol class="listing">' + "".join(lines) + "</ol>"


def _meta_localized(value):
    """Pick the current language out of a displayed `_meta` value.

    A displayed `_meta` field carries both languages as ``{"pl": ..., "en": ...}``
    (a string, or a list for `recognize_by`); the dialog shows the one matching the
    request's `current_lang`, falling back to `DEFAULT_LANG`. A plain (single-
    language) value is returned unchanged, so a profile that has not been made
    bilingual — or the error fallback below — still renders. Proper-noun `name` is
    never a dict, so it is unaffected."""
    if isinstance(value, dict):
        return value.get(current_lang.get()) or value.get(DEFAULT_LANG)
    return value


def _profile_label(name: str) -> str:
    """The name shown for a profile in the style picker: its localized
    `_meta.name` („Organizacja i Kierowanie (SGH)"), not the raw key
    („sgh-oik-pl"). Reuses `_meta_localized`, so a bilingual name (a dict, e.g.
    cite-them-right's) shows the current-language form. Falls back to the key
    when the profile has no name or fails to load. The OPTION VALUE stays the key
    (the POST identifies the profile by it); only the visible label changes."""
    try:
        meta = profile.load(name).get("_meta", {})
    except profile.ProfileError:
        return name
    return _meta_localized(meta.get("name")) or name


def _style_dialog(profile_name):
    try:
        meta = profile.load(profile_name).get("_meta", {})
    except profile.ProfileError as err:
        meta = {"name": profile_name, "in_one_sentence": str(err)}
    m = lambda key: _meta_localized(meta.get(key))
    c = ['<dialog id="mstyle"><form method="dialog" class="close">'
         '<button aria-label="' + t("html.close_aria") + '">×</button></form>',
         f'<h3>{html.escape(m("name") or profile_name)}</h3>']
    if m("in_one_sentence"):
        c.append(f'<p>{html.escape(m("in_one_sentence"))}</p>')
    for key, label in (("choose_when", t("html.style_applies")),
                       ("requires", t("html.style_requires"))):
        if m(key):
            c.append(f"<h3>{label}</h3><p>{html.escape(m(key))}</p>")
    if m("recognize_by"):
        c.append("<h3>" + t("html.style_features") + "</h3><ul class='features'>")
        c += [f"<li>{html.escape(x)}</li>" for x in m("recognize_by")]
        c.append("</ul>")
    c += ["<h3>" + t("html.style_example_h") + "</h3>",
          _style_example(profile_name), "</dialog>"]
    return "".join(c)


def _dist_root() -> Path:
    """Where the distributed LICENSE and third-party/ notices live: bundled into the
    frozen exe (`sys._MEIPASS`), the Pyodide package tree (`<pkg>/_dist`, where
    build_www bundles them for the browser), otherwise the repository root (dev, and
    the www build, which renders this page at build time from the tree)."""
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS", "."))
    if sys.platform == "emscripten":
        # In the browser (Pyodide) there is no repo tree: the notices ride inside
        # pkg.zip beside the package as <pkg>/_dist/ (build_www._build_pkg_zip), the
        # same role _MEIPASS plays for the frozen exe. Without this the modal would
        # blank its GPL + third-party texts to "(bundled at build)" placeholders on
        # every re-render (language switch) -- a notice-retention gap for the host.
        return Path(__file__).resolve().parent / "_dist"
    # Layout-robust repo root: dev has src/bibliograf/server.py (LICENSE at parents[2]),
    # the flat public repo has bibliograf/server.py (LICENSE at parents[1]). A fixed
    # parents[N] overshoots one layout -- parents[2] in the flat tree lands ABOVE the
    # repo root, so build_www would BAKE "(bundled at build)" placeholders into the
    # served index.html for the default-language visitor (who never triggers the
    # emscripten re-render). Walk ancestors and return the first that actually holds
    # BOTH LICENSE and third-party/, so the build-time bake (Cloudflare, flat layout),
    # a run-from-clone local server, and dev all resolve. Mirrors build_www's own
    # PKG_ROOT layout-agnosticism.
    here = Path(__file__).resolve()
    for anc in here.parents:
        if (anc / "LICENSE").is_file() and (anc / "third-party").is_dir():
            return anc
    return here.parents[2]  # last-resort: the dev layout's repo root


def _read_dist_text(rel: str, fallback: str) -> str:
    try:
        return (_dist_root() / rel).read_text(encoding="utf-8")
    except OSError:
        return fallback


def _third_party_section() -> str:
    """The third-party notices, built FROM FILES: `third-party/COMPONENTS.tsv` (the
    component → license → file mapping) becomes a table whose licence cell is a link,
    and each distinct licence file becomes a full-text panel below. Clicking the table
    link (or the panel header) reveals the text — a CSS-only accordion (hidden checkbox
    + <label>), the same no-JS idiom as the notes table, so it works offline and under
    the strict CSP. Nothing is hardcoded: the mapping is in the TSV, the texts in the
    .txt files."""
    base = _dist_root() / "third-party"
    tsv = base / "COMPONENTS.tsv"
    if not tsv.is_file():
        return "<p class='fineprint'>(third-party notices assembled at build)</p>"
    rows = []
    for line in tsv.read_text(encoding="utf-8").splitlines():
        if line.strip():
            cols = (line.split("\t") + ["", "", "", ""])[:4]
            rows.append((cols[0], cols[1], cols[2].strip(), cols[3].strip()))
    out = ['<p class="fineprint">' + t("html.license_thirdparty_intro") + "</p>",
           '<table class="tp-notices"><thead><tr><th>' + t("html.tp_component")
           + "</th><th>" + t("html.tp_license") + "</th><th>" + t("html.tp_build")
           + "</th></tr></thead><tbody>"]
    panels = {}
    for comp, lic, stem, where in rows:
        if stem:
            tid = "tp-" + re.sub(r"[^a-z0-9]+", "-", stem.lower())
            panels[stem] = (tid, lic)
            cell = f'<label for="{tid}">{html.escape(lic)}</label>'
        else:
            cell = html.escape(lic)
        out.append(f"<tr><td>{html.escape(comp)}</td><td>{cell}</td>"
                   f"<td>{html.escape(where)}</td></tr>")
    out.append("</tbody></table>")
    for stem in sorted(panels):
        tid, lic = panels[stem]
        text = _read_dist_text(f"third-party/{stem}.txt",
                               "(licence text bundled at build)")
        out.append(f'<input type="checkbox" id="{tid}" class="tp-toggle" hidden>'
                   f'<div class="tp-panel"><label for="{tid}" class="tp-head">'
                   + html.escape(lic) + '</label><pre class="license-body">'
                   + html.escape(text) + "</pre></div>")
    return "".join(out)


def _license_dialog():
    """The „License & source" modal — the SAME markup on both front ends (render_page),
    so a user reads it identically on the desktop and at bibliograf.eu. Carries the GPL
    notice + copyright (GPLv3 §5d Appropriate Legal Notices), the source-code link
    (§6d — served object code must point at its source; a LinkedIn link alone does
    not), and the full GPL text + the third-party dependency notices, each in an
    expandable <details>. The texts are READ FROM FILES (LICENSE, third-party/) and
    embedded inline, so they open with no fetch — working offline and from file://
    where a fetch would be blocked."""
    repo = "https://github.com/witekin/bibliograf"
    lnk = ' target="_blank" rel="noopener noreferrer"'
    gpl = _read_dist_text("LICENSE", "(GPL v3 — bundled at build)")
    c = ['<dialog id="mlicense"><form method="dialog" class="close">'
         '<button aria-label="' + t("html.close_aria") + '">×</button></form>',
         "<h3>" + t("html.license_source_h") + "</h3>",
         "<p>" + t("html.license_free") + "</p>",
         '<p class="fineprint">© ' + str(datetime.date.today().year)
         + " WITEK.IN Łukasz Witek · " + t("legal.warranty") + "</p>",
         f'<p><a href="{repo}"{lnk}>' + t("html.license_source_link")
         + " (GPL v3)</a></p>",
         "<details><summary>" + t("html.license_full") + "</summary>"
         '<pre class="license-body">' + html.escape(gpl) + "</pre></details>",
         "<details><summary>" + t("html.license_thirdparty") + "</summary>"
         + _third_party_section() + "</details>",
         "</dialog>"]
    return "".join(c)


def _dialogs(directory, profile_name, chosen_sheet, mismatch=None,
             transport="portable"):
    """Folder choice, new file, file upload, and the language modal — plus, when
    the open sheet's headers are in a language other than the sheet-language
    target, a header-mismatch dialog offering to translate them.

    On the native <dialog>: closes with Escape, blocks the background, needs no
    framework — one line of JavaScript to open. Earlier these things were
    collapsed blocks at the bottom of the page, and the „Dodaj plik z dysku" link
    only jumped to the collapsed block, so it looked like it did not work.

    The language modal (`mlanguage`) consolidates BOTH language targets — the
    interface language and the sheet-headers language — behind the header's
    „🌐 Language" button; it is drawn only when more than one language ships (a
    single-language build has nothing to switch). Each <select> navigates on
    change, saving its own setting and 303-redirecting, like the former inline
    interface switch.

    `mismatch`, when not None, is the pair `(sheet_own_lang, target_lang)` for an
    open current-format sheet whose own header language differs from the
    sheet-language target; render_page decides and passes it, so the „mmismatch"
    dialog appears exactly when a relabel is worth offering. Its confirm button
    POSTs to /relabel (the language counterpart of the converter) with the
    target language, producing the same success/offer/unrecognized flow as
    before; „Leave as is" just closes the dialog.
    """
    # The www build has no folder on disk and no server to POST to: it drops the
    # folder picker and the upload dialog (the drop zone in the file step takes
    # its place), turns „new sheet” into a download-a-template flow, and lets the
    # language modal's selects be JS-wired (no navigation) instead of redirecting.
    browser = transport == "browser"
    hidden = (f'<input type="hidden" name="directory" value="{html.escape(str(directory))}">'
              f'<input type="hidden" name="profile" value="{html.escape(profile_name)}">')

    # --- folder choice ---
    parent = directory.parent
    f = ['<dialog id="mfolder"><form method="dialog" class="close">'
         '<button aria-label="' + t("html.close_aria") + '">×</button></form>',
         "<h3>" + t("html.folder_label") + "</h3>",
         '<p class="fineprint">'
         + t("html.folder_now",
             dir=f"<code>{html.escape(str(directory))}</code>") + "</p>"]
    if parent != directory:
        # „..", resolved against the current directory server-side — the link
        # names no path, so the home directory never enters the href (UAT #12).
        f.append(f'<p><a href="{_link(enter_folder="..")}">'
                 + t("html.up_dir",
                     name=html.escape(parent.name or str(parent))) + "</a></p>")
    try:
        subdirs = sorted(x for x in directory.iterdir()
                         if x.is_dir() and not x.name.startswith((".", "__")))
    except OSError:
        subdirs = []
    if subdirs:
        f.append('<ul class="directories">')
        for x in subdirs[:60]:
            try:
                count = len([y for y in x.glob("*.xlsx") if not y.name.startswith("~$")])
            except OSError:
                count = 0
            f.append(f'<li><a href="{_link(enter_folder=x.name)}">'
                     f'{html.escape(x.name)}</a><span class="fineprint">'
                     f'{t("html.folder_count", count=count) if count else ""}</span></li>')
        f.append("</ul>")
    else:
        f.append('<p class="empty">' + t("html.no_subfolders") + "</p>")
    f += ["<h3>" + t("html.new_subfolder_h") + "</h3>",
          '<form method="post" action="/new-folder" class="slim-row">' + hidden
          + '<input type="text" name="name" placeholder="'
          + t("html.folder_name_placeholder") + '"'
          + required_attr() + ">"
          + '<button type="submit" class="secondary">'
          + t("html.create_button") + "</button></form>",
          "<h3>" + t("html.paste_path_h") + "</h3>",
          # POST, not GET: a pasted path travels in the request body, so it never
          # lands in the address bar (UAT #12). The handler saves it and reopens
          # the picker. The visible input still shows the current folder to edit —
          # that is the field's whole job, and it is not a link the eye reads as a
          # URL.
          '<form method="post" action="/set-folder" class="slim-row">'
          f'<input type="text" name="directory" value="{html.escape(str(directory))}">'
          + '<button type="submit" class="secondary">'
          + t("html.go_button") + "</button></form>",
          "</dialog>"]

    # --- new file ---
    # No language picker here any more: a new sheet's language is the
    # sheet-language TARGET (settings.sheet_language, resolved in the transport and
    # passed to _new_sheet), not a per-dialog choice — the target rules, so the
    # picker would only duplicate it. The language modal is where the target is
    # set.
    if browser:
        # No filesystem to write into: „new sheet” hands back a template file to
        # download, fill in Excel, and upload. main.js wires #new-sheet.
        n = ['<dialog id="mnew"><form method="dialog" class="close">'
             '<button aria-label="' + t("html.close_aria") + '">×</button></form>',
             "<h3>" + t("html.new_file_h") + "</h3>",
             '<p class="fineprint">' + t("web.new_sheet_lead") + "</p>",
             '<div class="actions">'
             '<button id="new-sheet" type="button" class="primary">'
             + t("web.new_sheet_btn") + "</button></div>",
             '<div id="new-steps" class="card"><ol>'
             "<li>" + t("web.new_sheet_step1") + "</li>"
             "<li>" + t("web.new_sheet_step2") + "</li>"
             "<li>" + t("web.new_sheet_step3") + "</li></ol></div>",
             '<div id="new-status" class="status"></div>',
             "</dialog>"]
    else:
        n = ['<dialog id="mnew"><form method="dialog" class="close">'
             '<button aria-label="' + t("html.close_aria") + '">×</button></form>',
             "<h3>" + t("html.new_file_h") + "</h3>",
             '<p class="fineprint">' + t("html.new_file_hint") + "</p>",
             '<form method="post" action="/new" class="slim-row">' + hidden
             + '<input type="text" name="name" value="'
             + html.escape(t("html.new_file_default_name")) + '"'
             + required_attr() + ">"
             + '<button type="submit">' + t("html.create_button") + "</button></form>",
             '<p class="fineprint">' + t("html.new_file_example") + "<code>"
             + html.escape(t("html.new_file_example_stem"))
             + f'{datetime.datetime.now():%Y-%m-%d}-{html.escape(profile_name)}.xlsx</code></p>',
             "</dialog>"]

    # --- upload ---
    w = ['<dialog id="mupload"><form method="dialog" class="close">'
         '<button aria-label="' + t("html.close_aria") + '">×</button></form>',
         "<h3>" + t("html.upload_h") + "</h3>",
         '<p class="fineprint">' + t("html.upload_hint") + "</p>",
         '<form method="post" action="/upload" enctype="multipart/form-data" '
         'class="slim-row">' + hidden
         + '<input type="file" name="file" accept=".xlsx"'
         + file_required_attr() + ">"
         + '<button type="submit">' + t("html.upload_button") + "</button></form>",
         "</dialog>"]

    # --- language (interface + sheet targets) ---
    # One modal for BOTH whole-suite language targets, opened by the header's
    # „🌐 Language" button. Each <select> lists the shipped languages with the
    # current target preselected — the interface one from `current_lang`, the
    # sheet one from `current_sheet_lang` (both set from settings in the
    # transport). Endonyms, identical in every catalogue, so the controls read the
    # same whatever language the page is in. Changing a <select> navigates to the
    # same page with `interface_language=`/`sheet_language=`; the GET handler saves
    # that one setting and 303-redirects WITHOUT the param, so the reloaded page
    # renders with the new target. The busy overlay covers the reload (a full
    # navigation looks frozen without it — UAT #1). Drawn only when more than one
    # language ships; a single-language build has nothing to switch to.
    m: list[str] = []
    if len(available_languages()) > 1:
        def _endonym_options(selected: str) -> str:
            return "".join(
                f'<option value="{html.escape(code)}"'
                f'{" selected" if code == selected else ""}>'
                f'{html.escape(t("html.lang_name_" + code))}</option>'
                for code in available_languages())

        # Just the one setter param — directory/sheet/profile are server state now
        # (UAT #12), so the onchange no longer spells the home path into the URL.
        def _lang_jump(param: str) -> str:
            return (f"showBusy('{t('html.working_label')}');"
                    f"location='/?{param}='+encodeURIComponent(this.value)")

        linked = current_sheet_lang_linked.get()
        # Checkbox variant of _lang_jump: sends the boolean from `this.checked`.
        check_jump = (f"showBusy('{t('html.working_label')}');"
                      "location='/?link_sheet_language='+(this.checked?'1':'0')")
        if browser:
            # Same modal as the local build (interface + sheet + „linked”); only
            # the actions differ — the selects and the checkbox carry ids main.js
            # binds and re-renders in-tab, no navigating onchange. The sheet target
            # governs a new template's language and the relabel offer, exactly like
            # the local build; main.js keeps it in localStorage (no settings.json).
            m = ['<dialog id="mlanguage"><form method="dialog" class="close">'
                 '<button aria-label="' + t("html.close_aria") + '">×</button></form>',
                 "<h3>" + t("html.language_button") + "</h3>",
                 '<div class="language-fields">',
                 '<label for="mlang-interface">' + t("html.ui_lang_label")
                 + "</label>",
                 '<select id="mlang-interface">'
                 + _endonym_options(current_lang.get()) + "</select>",
                 '<label for="mlang-sheet">' + t("html.new_file_lang") + "</label>",
                 f'<select id="mlang-sheet"{" disabled" if linked else ""}>'
                 + _endonym_options(current_sheet_lang.get()) + "</select>",
                 "</div>",
                 '<label class="language-link"><input type="checkbox" id="mlang-link"'
                 + (" checked" if linked else "")
                 + "> " + t("html.link_sheet_lang") + "</label>",
                 "</dialog>"]
        else:
            # The local build navigates on change (303-redirect), carrying just
            # the one setter param (UAT #12).
            nav_i = f' onchange="{_lang_jump("interface_language")}"'
            nav_s = f' onchange="{_lang_jump("sheet_language")}"'
            nav_link = f' onchange="{check_jump}"'
            m = ['<dialog id="mlanguage"><form method="dialog" class="close">'
                 '<button aria-label="' + t("html.close_aria") + '">×</button></form>',
                 "<h3>" + t("html.language_button") + "</h3>",
                 '<div class="language-fields">',
                 '<label for="mlang-interface">' + t("html.ui_lang_label") + "</label>",
                 f'<select id="mlang-interface"{nav_i}>'
                 + _endonym_options(current_lang.get()) + "</select>",
                 '<label for="mlang-sheet">' + t("html.new_file_lang") + "</label>",
                 f'<select id="mlang-sheet"{" disabled" if linked else ""}{nav_s}>'
                 + _endonym_options(current_sheet_lang.get()) + "</select>",
                 "</div>",
                 '<label class="language-link"><input type="checkbox"'
                 + (" checked" if linked else "")
                 + nav_link + "> " + t("html.link_sheet_lang")
                 + "</label>",
                 "</dialog>"]

    # --- header-language mismatch (relabel offer) ---
    # Shown when the open sheet's own header language differs from the
    # sheet-language target. The confirm button POSTs to /relabel with the target
    # language — the language counterpart of the converter, writing a NEW
    # <stem>-<lang>.xlsx and leaving the input alone — and produces the same
    # success/offer/unrecognized flow. „Leave as is" is a plain dialog-closing
    # form. `sheet` rides the POST explicitly (the shared `hidden` carries only
    # directory + profile). The dialog is auto-opened on a file CHANGE by the page
    # script, never on a mere re-render.
    x: list[str] = []
    if mismatch is not None:
        sheet_own_lang, target_lang = mismatch
        current_name = t("html.lang_name_" + sheet_own_lang)
        target_name = t("html.lang_name_" + target_lang)
        x = ['<dialog id="mmismatch"><form method="dialog" class="close">'
             '<button aria-label="' + t("html.close_aria") + '">×</button></form>',
             "<h3>" + t("html.mismatch_h") + "</h3>",
             '<p class="fineprint">'
             + t("html.mismatch_body",
                 current=html.escape(current_name),
                 target=html.escape(target_name)) + "</p>",
             '<div class="language-actions">'
             + '<form method="post" action="/relabel">' + hidden
             + f'<input type="hidden" name="sheet" '
             f'value="{html.escape(chosen_sheet)}">'
             + f'<input type="hidden" name="language" '
             f'value="{html.escape(target_lang)}">'
             + '<button type="submit">'
             + t("html.mismatch_relabel", target=html.escape(target_name))
             + "</button></form>"
             + '<form method="dialog"><button class="secondary">'
             + t("html.mismatch_leave") + "</button></form></div>",
             "</dialog>"]
    # The www build drops the folder picker and the upload dialog (no folder on
    # disk; the drop zone replaces the upload modal). It adds the „generate despite
    # the notes?” confirmation as a shell main.js fills (with `_confirm_body` from
    # validate) and opens before composing — the local build renders that dialog
    # inline at compose time, but the browser decides in-tab. CSP-safe: the confirm
    # button carries data-action (main.js wires it), the „back” button is a native
    # method="dialog" close, no inline handler.
    folder = "" if browser else "".join(f)
    upload = "" if browser else "".join(w)
    # Mirrors the local build's `_confirm_dialog` shell 1:1 (dialog class="dialog",
    # <h2>, no × — you pick a button), so the confirmation reads the same on both.
    # Only the actions differ: the buttons carry data-action (main.js wires them)
    # instead of the POST submit + inline close the local build uses. The body is
    # filled by main.js from `_confirm_body` (validate), since the notes are not
    # known at render time.
    confirm = ("".join([
        '<dialog id="mconfirm" class="dialog">',
        "<h2>" + t("html.confirm_title") + "</h2>",
        '<p id="confirm-body"></p>',
        '<div class="slim-row">'
        '<button type="button" class="primary" data-action="generate-anyway">'
        + t("html.confirm_yes") + "</button>"
        '<button type="button" class="secondary" data-action="confirm-close">'
        + t("html.confirm_back") + "</button></div>",
        "</dialog>"]) if browser else "")
    return (folder + "".join(n) + upload + "".join(m) + "".join(x) + confirm
            + _style_dialog(profile_name) + _license_dialog())


# Assembled from html.* PER REQUEST (markup in code, prose in lang/): the inline
# <strong>/<code> spans are slots the code re-wraps, so the values stay markup-free.
# A function, not a module constant: a constant would freeze the interface prose
# in the module's load-time language (Polish), the same trap 2c-c removes from the
# schema tier. t() reads the current_lang contextvar, so render_page (which calls
# this) gets the request's language; at Polish the output is byte-identical to the
# former constant.
def how_it_works() -> str:
    return (
        "<details><summary>" + t("html.hiw_summary")
        + '</summary><div class="card">\n<p>' + t("html.hiw_p1")
        + "</p>\n<p>"
        + t("html.hiw_p2", b=f'<strong>{t("html.hiw_p2_bold")}</strong>')
        + "</p>\n<p>"
        + t("html.hiw_p3", b=f'<strong>{t("html.hiw_p3_bold")}</strong>',
            code="<code>.bak</code>")
        + "</p>\n<p>" + t("html.hiw_p4")
        + "</p>\n</div></details>")


def how_it_works_web() -> str:
    """The www build's own „How it works”. The local one walks the desktop's
    folder/.bak/open-in-Word workflow, which does not exist in the browser; this
    one is a numbered list that MIRRORS the four on-page steps (style → sheet →
    data → download) so it reads as the flow, plus a one-line privacy note. A
    deliberate, light difference the user signed off on — same shell, transport-true
    content."""
    steps = "".join(
        f"<li><strong>{t('web.hiw_s' + n + '_t')}</strong> — "
        f"{t('web.hiw_s' + n + '_b')}</li>"
        for n in ("1", "2", "3", "4"))
    # A pointer to the offline Windows build (from GitHub Releases). Only the WWW
    # „how it works" carries it — the desktop user already has the tool. Linked to
    # /releases (not /releases/latest) so it stays valid before the first release
    # exists (the tag-triggered CI build lands the exe there).
    offline = ('\n<p class="fineprint"><strong>' + t("web.hiw_offline_t")
               + '</strong> <a href="https://github.com/witekin/bibliograf/releases"'
               + ' target="_blank" rel="noopener noreferrer">'
               + t("web.hiw_offline_b") + "</a>.</p>")
    return (
        "<details><summary>" + t("html.hiw_summary")
        + '</summary><div class="card">\n<ol class="hiw-steps">' + steps
        + '</ol>\n<p class="fineprint"><strong>' + t("web.hiw_priv_t")
        + ":</strong> " + t("web.hiw_priv_b") + "</p>"
        + offline + "\n</div></details>")


# ------------------------------------------------------------------ whole page --

def _collect_page_state(directory: Path, chosen_sheet: str,
                        profile_name: str) -> dict:
    """The view-model of the page: which sheets exist, which file is chosen and
    what the reader knows about it. Logic only — it reads the folder and the
    file and returns DATA, no HTML. `render_page` turns this into the page.
    """
    sheets, skipped_count = _sheets_in(directory)
    if chosen_sheet not in sheets:
        chosen_sheet = sheets[0] if sheets else ""
    file = (directory / chosen_sheet) if chosen_sheet else None
    state = _file_state(file, profile_name)
    # Number declension elsewhere too — „Pominięto 1 plików" looks equally bad.
    file_marker = ""
    if file is not None:
        try:
            file_marker = str(int(file.stat().st_mtime_ns // 1_000_000))
        except OSError:
            pass
    items_now = (state or {}).get("items") or 0
    return dict(directory=directory, profile_name=profile_name, sheets=sheets,
                skipped_count=skipped_count, chosen_sheet=chosen_sheet, file=file,
                state=state, file_marker=file_marker, items_now=items_now)


def _page(directory: Path, chosen_sheet: str, profile_name: str,
            content: str = "", dialog_: str = "", content_for: str = "") -> bytes:
    """Thin composition: gather the view-model, then render it."""
    return render_page(_collect_page_state(directory, chosen_sheet, profile_name),
                       content, dialog_, content_for)


def render_page(view: dict, content: str = "", dialog_: str = "",
                content_for: str = "", transport: str = "portable") -> bytes:
    """The page as bytes, from the view-model `_collect_page_state` produced.
    Rendering only — it reads no folder and no file of its own.

    `transport` selects which delivery-specific blocks the single page shell
    carries. "portable" (default) is the local-server build: a real folder on
    disk, POST forms the server answers, „open in Excel/Word” through the OS,
    and a heartbeat that watches the file. "browser" is the same shell for the
    Pyodide www build, where those give way to upload/drag-drop, an in-page
    download, and JS wiring (no server to POST to, no OS to open). Everything
    the two share — the header, the style step, the data state, the generate
    step, the footer, the whole visual language — comes from this one place, so
    a user who knows the desktop is not lost on the web. The default keeps the
    portable render byte-identical (the golden guard), so nothing here changes
    the local build; the browser branch only swaps the delivery blocks.
    """
    browser = transport == "browser"
    directory = view["directory"]
    profile_name = view["profile_name"]
    sheets = view["sheets"]
    skipped_count = view["skipped_count"]
    chosen_sheet = view["chosen_sheet"]
    file = view["file"]
    state = view["state"]
    file_marker = view["file_marker"]
    items_now = view["items_now"]
    skipped_info = (
        '<p class="fineprint" style="margin:.3rem 0 0">'
        + t("html.skipped_info", count=skipped_count) + "</p>"
        if skipped_count else "")

    sheet_options = "\n".join(
        f'<option value="{html.escape(a)}"'
        f'{" selected" if a == chosen_sheet else ""}>{html.escape(a)}</option>'
        for a in sheets) or ('<option value="">'
                              + t("html.no_sheets_option") + "</option>")
    profile_options = "\n".join(
        f'<option value="{html.escape(p)}"'
        f'{" selected" if p == profile_name else ""}>'
        f'{html.escape(_profile_label(p))}</option>'
        for p in profile.list_profiles())
    # Picking a profile saves it and reloads; directory/sheet stay server state,
    # so the URL carries only the one setter param, never the home path (UAT #12).
    jump = "location='/?set_profile='+encodeURIComponent(this.value)"
    # The sheet select navigates like the profile one: picking a file reloads the
    # page for THAT file, so the data-state, the „notes are in file X" line and the
    # header-mismatch check all recompute. Without this the select changed only the
    # value carried by the next form submit, leaving the state on the page-load file
    # (UAT: „switching files leaves the notes from the first one"). Only the file
    # name rides the URL now (the working directory is server state) -- a bare name,
    # no home path.
    sheet_jump = (f"showBusy('{t('html.working_label')}');"
                  "location='/?set_sheet='+encodeURIComponent(this.value)")

    # A PASSIVE note under the style picker when the chosen style generates the
    # list in a language other than the interface: the two are orthogonal (the
    # output language follows the STYLE, not the UI switch), so a user working in
    # English with the Polish-output sgh-oik-pl — or the reverse — is simply told,
    # never auto-switched. Drawn only on the mismatch; a style whose
    # document_language equals current_lang (the common case) adds nothing, so the
    # PL renders stay byte-identical. Load failures leave the note off.
    output_lang_hint = ""
    try:
        picker_doc_lang = profile.load(profile_name).get("document_language")
    except profile.ProfileError:
        picker_doc_lang = None
    if picker_doc_lang and picker_doc_lang != current_lang.get():
        output_lang_hint = ('\n        <p class="fineprint" style="margin:.3rem 0 0">'
                            + t("html.output_lang_hint") + "</p>")

    # The header's „🌐 Language" button, opening the `mlanguage` modal that
    # consolidates BOTH language targets (interface + sheet headers). This
    # replaces the former inline interface-language <select>: the two targets now
    # live together behind one control rather than one sitting in the header and
    # the other on the step-3 relabel button. Drawn only when more than one
    # language ships (a single-language build has nothing to switch to, so the
    # button and its modal would be dead chrome). The globe icon carries no text
    # of its own; the label comes from `language_button`.
    # The dialog opener. The local build fires it with an inline onclick; the www
    # build's strict CSP (no 'unsafe-inline') forbids inline handlers, so there it
    # carries a data-dialog attribute that main.js binds through one delegated
    # listener. Same for the style-preview and new-sheet openers below.
    open_lang = ('data-dialog="mlanguage"' if browser
                 else "onclick=\"document.getElementById('mlanguage').showModal()\"")
    open_style = ('data-dialog="mstyle"' if browser
                  else "onclick=\"document.getElementById('mstyle').showModal()\"")
    open_license = ('data-dialog="mlicense"' if browser
                    else "onclick=\"document.getElementById('mlicense').showModal()\"")
    # Footer trigger for the license/source modal, sitting next to the LinkedIn
    # attribution. A button (not a link) so it opens the in-page dialog; styled to
    # read like the surrounding footer text. Inline style is allowed (style-src
    # 'unsafe-inline'); a proper class lands in styles.py at finalization.
    footer_licenses = (
        '<button type="button" ' + open_license
        + ' style="background:none;border:0;padding:0;font:inherit;color:inherit;'
        'text-decoration:underline;cursor:pointer">'
        + t("html.footer_licenses") + "</button>")
    language_button = ""
    if len(available_languages()) > 1:
        language_button = (
            '<div class="ui-lang"><button type="button" class="edit" '
            + open_lang + ">"
            + _icon("globe") + t("html.language_button") + "</button></div>")

    # The click's effect goes to the step it concerns. Earlier there was one
    # shared place in the fourth step, so the message „Zapisano N pozycji do
    # pliku Word" appeared in the step about Excel data.
    # Route the action's content to exactly ONE slot by `content_for`:
    #   "compose" -> section 5 (the bibliography result, `result_content`)
    #   "sheet"   -> step 3, under the sheet picker (relabel offer/refusal, right
    #                by the „Translate" button that triggered it — UAT #10: these
    #                used to land in section 5, a screenful below the click)
    #   ""        -> step 4 / DATA STATE (the /check effect)
    sheet_result = content if content_for == "sheet" else ""
    step4, state4 = _step4_block(
        state, file,
        content if content_for not in ("compose", "sheet") else "",
        profile_name)
    result_content = content if content_for == "compose" else ""
    # There is exactly one filled button and it stands on the step to do. After
    # the check it moves to composing -- also when gaps remain, because gaps do
    # not block generation and holding the eye on a step one may skip would be a
    # return to scaring. That something remained is visible from the yellow or
    # red step badge.
    generate_class = "secondary" if state4 in ("", "pending") else "primary"

    # Header-language mismatch: the open sheet's own header language differs from
    # the sheet-language target. Computed here (needs the file state) and handed to
    # `_dialogs`, which draws the „mmismatch" relabel-offer dialog when it is set,
    # and to the page script, which AUTO-OPENS that dialog on a file change. It
    # applies only to a readable, current-format sheet (not old_format, not a read
    # error) whose own language is shipped, differs from the target, and both are
    # shipped — an old or broken sheet exposes no interface_language, so no offer
    # is made (that is what keeps the old-format render untouched). `mismatch` is
    # the pair `(sheet_own_lang, target_lang)` or None.
    mismatch = None
    target_lang = current_sheet_lang.get()
    if (chosen_sheet and state and not state.get("old_format")
            and not state.get("error")):
        sheet_own_lang = state.get("interface_language") or DEFAULT_LANG
        if (sheet_own_lang in available_languages()
                and target_lang in available_languages()
                and sheet_own_lang != target_lang):
            mismatch = (sheet_own_lang, target_lang)

    # A PERSISTENT header-mismatch hint in the sheet-picker step (UAT #5). The
    # „mmismatch" dialog auto-opens ONCE per file (its script gates on
    # sessionStorage), so after the first dismissal the warning vanished on every
    # return to the file. This banner stays for as long as the mismatch holds, with
    # a secondary „relabel to {target}" action that REOPENS the same dialog (the
    # existing relabel flow, no duplicate form). Drawn only when `mismatch` is set,
    # so a golden whose sheet matches its target adds nothing and stays byte-identical
    # — exactly like the dialog itself. Severity tier (UAT): a non-blocking advisory,
    # so it takes the middle „.message.warning" card (amber) — one family with the
    # blocking „.message.error" converter card (red), one notch quieter (amber not
    # red, secondary button not primary). NOT the grey `.fineprint` whisper tier,
    # which is reserved for pure hints (footnote, output-lang) that flag no problem.
    mismatch_banner = ""
    if mismatch is not None:
        mismatch_banner = _mismatch_banner(mismatch[0], mismatch[1], transport)

    # Page text lifted to lang/ (html.*); referenced as {var} in the template so
    # nothing is injected next to the JS `{{ }}` braces below.
    subtitle = t("html.subtitle")
    lbl_folder = t("html.folder_label")
    lbl_style = t("html.label_style")
    lbl_sheet = t("html.label_sheet")
    lbl_data = t("html.label_data")
    lbl_done = t("html.label_done")
    btn_change = t("html.btn_change")
    btn_open = t("html.btn_open")
    btn_preview = t("html.btn_preview")
    btn_new = t("html.btn_new")
    btn_from_disk = t("html.btn_from_disk")
    btn_open_excel = t("html.btn_open_excel")
    btn_generate = t("html.btn_generate")
    step5_hint = t("html.step5_hint")
    footer_text = t("html.footer")
    working_label = t("html.working_label")
    working_time = t("html.working_time")
    js_many = t("html.js_many_items")
    js_change = t("html.js_change_style")
    js_sec = t("html.js_seconds")

    # ---- transport slots ------------------------------------------------
    # Everything that differs between the local-server build and the www build
    # is computed here; the template below is shared. The portable branch is the
    # default and reproduces the previous inline markup byte-for-byte (the golden
    # render is the guard), so the local build is untouched. The browser branch
    # swaps only the delivery pieces: no folder on disk, no server to POST to, no
    # OS to open files with — upload/drag-drop and an in-page download instead.
    if browser:
        # Head extras the local build has no need of: the strict CSP (the www
        # build talks to nothing but its own origin) and the browser-only
        # component styles (dropzone, boot, downloads) alongside the shared STYLE.
        style_block = f"<style>{STYLE}\n{WEB_STYLE}</style>"
        head_extra = (
            '<meta http-equiv="Content-Security-Policy" content="default-src '
            "'none'; script-src 'self' 'wasm-unsafe-eval'; style-src 'self' "
            "'unsafe-inline'; img-src 'self' data:; font-src 'self'; connect-src "
            "'self'; worker-src 'self' blob:; base-uri 'none'; form-action "
            "'none'\">\n")
        # The engine boots in the tab (Pyodide); until it is ready the controls
        # stay disabled and this status line narrates the steps. A hard capability
        # gate (no WASM / no File API) swaps in the „unsupported” panel.
        boot_block = f"""<div id="boot" class="boot" role="status" aria-live="polite">
  <span class="spinner" aria-hidden="true"></span>
  <span id="boot-msg">{t("web.boot_step_runtime")}</span>
</div>
<div id="unsupported" class="message error" hidden>
  <h2>{t("web.need_browser_title")}</h2>
  <p>{t("web.need_browser_body")}</p>
</div>"""
        body_scripts = (
            '\n<script src="pyodide/pyodide.js"></script>\n'
            '<script type="module" src="js/main.js"></script>\n')
        # No folder step, so the shared steps renumber 1..4. No server to POST to
        # and no OS to open files with; the generate button is JS-wired, disabled
        # until the engine is up.
        step_folder = ""
        n_style, n_file, n_data, n_gen = 1, 2, 3, 4
        form_open = '<form class="bar" id="steps">'  # main.js prevents submit
        profile_onchange = ""            # main.js binds the change instead
        hidden_dir = ""
        generate_type = "button"
        generate_extra = ' id="generate" disabled'
        # Transport-specific WORDING. The local build's lines speak of a terminal
        # window, a folder on disk and reading the file on every open — all false
        # in the browser, where the file never leaves the tab and the result is a
        # download. Swap them for the browser-true copy; the „how it works”
        # explainer (which walks the desktop's folder/.bak/auto-read workflow) is
        # dropped rather than rewritten line by line.
        subtitle = t("web.tagline")
        footer_text = t("web.privacy")
        step5_hint = t("web.step_generate_hint")
        hiw_block = how_it_works_web()
        # The sheet step becomes upload: a drop zone that is also a file button,
        # then the „new sheet” dialog trigger, then the validation status line.
        file_step = f"""<div class="step-content">
        <label for="file-input">{lbl_sheet}</label>
        <div class="slim-row upload-row">
          <div id="dropzone" class="dropzone" tabindex="0" role="button">
            <input type="file" id="file-input" accept=".xlsx" hidden>
            <span id="drop-hint">{t("web.dropzone")}</span>
          </div>
          <button type="button" class="edit" data-dialog="mnew"
                  >{_icon("page_plus")}{btn_new}</button>
        </div>
        <div id="status" class="status" role="status" aria-live="polite">{sheet_result}</div>
        <div id="mismatch"></div>
      </div>"""
        # The data step: the check card (main.js fills #data-state from
        # server._check_block) plus, when there are notes, the „save the notes into
        # a sheet” action — the browser counterpart of the local page's yellow
        # „Zapisz uwagi w arkuszu” button (same role, same pencil, in the same step;
        # here it hands back a downloaded copy instead of writing the file on disk).
        # #data-actions sits OUTSIDE #data-state so re-rendering the card does not
        # wipe it; main.js shows it whenever the check found notes.
        step4 = ('<div id="data-state"></div>'
                 '<div id="data-actions" hidden>'
                 '<button id="annotate" type="button" class="download">'
                 + _icon("pencil") + t("web.annotate_btn") + "</button></div>")
        # The result region below the steps: the finished-file card (app fills it
        # with server._result_card — the same card the local page shows) and the
        # on-page preview. All hidden until produced. (Validation notes + the
        # old-format offer live in the data step via _check_block / _convert_offer;
        # the „save notes sheet” action lives there too, in #data-actions.)
        work_html = f"""<p id="gen-message" class="summary" hidden></p>
  <div id="result" class="busy" hidden></div>
  <div id="preview-wrap" hidden>
    <h2>{t("web.preview_heading")}</h2>
    <div id="preview" class="preview"></div>
  </div>"""
        dialogs_html = _dialogs(directory, profile_name, chosen_sheet, mismatch,
                                transport="browser")
        page_script = ""     # web/js/main.js wires the browser build instead
    else:
        style_block = f"<style>{STYLE}</style>"
        head_extra = ""
        boot_block = ""
        body_scripts = ""
        generate_type = "submit"
        generate_extra = ""
        hiw_block = how_it_works()
        step_folder = f"""<li>{_step_badge(1, "")}
      <div class="step-content">
        <label>{lbl_folder}</label>
        <div class="slim-row">
          <code class="path-code" title="{html.escape(str(directory))}"
                >{html.escape(_short_path(directory))}</code>
          <button type="button" class="edit"
                  onclick="document.getElementById('mfolder').showModal()"
                  >{_icon("pencil")}{btn_change}</button>
          <button type="submit" class="edit" formaction="/open"
                  formnovalidate name="purpose" value="folder"
                  >{_icon("folder")}{btn_open}</button>
        </div>
      </div></li>

    """
        n_style, n_file, n_data, n_gen = 2, 3, 4, 5
        form_open = '<form class="bar" id="steps" method="post" action="/compose">'
        profile_onchange = f'onchange="{jump}"'
        hidden_dir = (f'<input type="hidden" name="directory" '
                      f'value="{html.escape(str(directory))}">')
        file_step = f"""<div class="step-content">
        <label for="sheet">{lbl_sheet}</label>
        <div class="slim-row">
          <select id="sheet" name="sheet" onchange="{sheet_jump}">{sheet_options}</select>
          <button type="button" class="edit"
                  onclick="document.getElementById('mnew').showModal()"
                  >{_icon("page_plus")}{btn_new}</button>
          <button type="button" class="edit"
                  onclick="document.getElementById('mupload').showModal()"
                  >{_icon("up")}{btn_from_disk}</button>
          <button type="submit" class="edit" formaction="/open"
                  formnovalidate name="purpose" value="sheet"
                  >{_icon("grid")}{btn_open_excel}</button>
        </div>
        {skipped_info}{mismatch_banner}{sheet_result}
      </div>"""
        work_html = _work_block(state, file, profile_name, directory)
        dialogs_html = _dialogs(directory, profile_name, chosen_sheet, mismatch)
        page_script = f"""<script>
// Changing the folder reloads the page, so the dialog has to be reopened --
// otherwise every click closed it and one had to start over, which made
// descending two levels impossible.
// The heartbeat plays two roles. First: while the tab is open the server knows
// it is needed -- without it the server lingered in the background after the tab
// closed and multiplied on every run of strona.bat. Second: it watches whether
// the chosen Excel file changed on disk. The page showed the state from before
// the edit until it was manually reloaded.
// The real trigger is RETURNING TO THE TAB, not frequency: while looking at the
// page you are not editing the sheet. Background polling stays for the two-monitor
// case and is cheap -- the server does one stat() on the single watched file.
// The spinner covers long actions. Forms submit by ordinary navigation, so the
// old document stays visible until the server answers -- the overlay can just be
// shown, and that is enough, without sending requests from the script.
// We do NOT disable the button: the browser builds the form data AFTER the submit
// event, and a disabled control drops out of it -- „Open in Excel” would stop
// knowing what to open. A flag stops a repeated click.
// We show the ELAPSED time, not a prediction: the same file needs twice as long
// once the notes are already in it, and a too-short promise suggests the program
// has hung.
const ITEMS = {items_now};
let busy = false, timer = null;

function showBusy(label) {{
  if (busy) return;
  busy = true;
  document.getElementById('busy-what').textContent = label;
  document.getElementById('busy-count').textContent = ITEMS > 2000
    ? ITEMS + '{js_many}'
    : '';
  const start = Date.now();
  document.getElementById('busy').hidden = false;
  timer = setInterval(() => {{
    document.getElementById('busy-time').textContent =
      Math.round((Date.now() - start) / 1000) + '{js_sec}';
  }}, 500);
}}

function hideBusy() {{
  busy = false;
  if (timer) {{ clearInterval(timer); timer = null; }}
  const w = document.getElementById('busy');
  if (w) w.hidden = true;
}}

// We recognize the action by the button that submitted the form -- the spinner
// must cover every long path, not one button.
document.addEventListener('submit', (e) => {{
  // Modal dialogs close with a method="dialog" form -- that is not navigation, so
  // nothing would clear the spinner and the timer would tick forever with the
  // server untouched. We show the spinner only for requests that actually leave.
  if ((e.target.getAttribute('method') || '').toLowerCase() === 'dialog') return;
  const g = e.submitter;
  const where = (g && g.getAttribute('formaction')) || '';
  if (where.endsWith('/open')) return;
  const name = (g && g.textContent.trim()) || '';
  showBusy(name ? name + '…' : '{working_label}');
}}, true);

// The style switcher also navigates and can also take a few seconds.
document.getElementById('profile')?.addEventListener('change',
  () => showBusy('{js_change}'));

// Escape hatches: Escape abandons navigation, and „back” restores the document
// from the browser cache. Without these two the spinner would stay forever and
// look like a hang while the server is fine.
document.addEventListener('keydown', (e) => {{
  if (e.key === 'Escape') hideBusy();
}});
// Clicking the backdrop closes a modal: the click lands on the <dialog> element
// itself (its content is inside), never on a child.
document.addEventListener('click', (e) => {{
  if (e.target.tagName === 'DIALOG') e.target.close();
}});
window.addEventListener('pageshow', (e) => {{
  if (e.persisted) {{ hideBusy(); sessionStorage.removeItem('scrollY'); }}
}});

// Every action reloads the whole page, and the browser resets the scroll to the
// top -- so „Generate” (low on the page, especially when zoomed in) snapped the
// view up and away from the result it had just produced (UAT #14). Save the
// position on the way out and restore it on the way back in. sessionStorage is
// per-tab and cleared on close, so the first visit and a reopened tab both start
// at the top; the restore runs during parse (not on a bfcache pageshow, which
// already keeps its own scroll), so there is no double-apply.
history.scrollRestoration = 'manual';
window.addEventListener('beforeunload', () => {{
  sessionStorage.setItem('scrollY', String(window.scrollY));
}});
(() => {{
  const y = sessionStorage.getItem('scrollY');
  if (y !== null) {{ sessionStorage.removeItem('scrollY'); window.scrollTo(0, +y); }}
}})();

const WATCHED = {chosen_sheet!r};
let marker = {file_marker!r};
async function fileChanged() {{
  try {{
    // Only the bare file name — the working directory is server state now, read
    // from settings on the heartbeat side, never echoed through the page as a
    // home-path JS const (UAT #12).
    const resp = await fetch('/heartbeat?file=' + encodeURIComponent(WATCHED));
    const lines = (await resp.text()).split('\\n');
    const fresh = (lines[1] || '').trim();
    // We do not reload while the server is busy or when this tab triggered the
    // work: that is a change from us, not someone else editing in Excel. Without
    // this, a reload mid-save killed our own request.
    if ((lines[2] || '').trim() === 'busy' || busy) {{
      if (fresh) marker = fresh;
      return;
    }}
    if (fresh && marker && fresh !== marker) {{
      marker = fresh;
      location.reload();
    }}
  }} catch (e) {{ /* server unreachable - do nothing */ }}
}}
setInterval(fileChanged, 5000);
window.addEventListener('focus', fileChanged);
document.addEventListener('visibilitychange', () => {{
  if (!document.hidden) fileChanged();
}});
const toOpen = {dialog_!r} === 'folder' ? 'mfolder' : '';
if (toOpen) document.getElementById(toOpen)?.showModal();

// The header-language mismatch dialog opens ITSELF, but only on a genuine FILE
// CHANGE — landing on a sheet whose headers differ from the target — never on a
// re-render or a heartbeat reload of the same file, which would nag. We record,
// per session and per file, that this file's relabel was already offered: the
// offer fires once when you reach a mismatched sheet and stays quiet on every
// reload of it (the heartbeat reloads the SAME url), while selecting a different
// mismatched file is a new file and offers again. Skipped if another dialog is
// already open (e.g. the folder picker), so two modals never stack.
(function () {{
  const dlg = document.getElementById('mmismatch');
  if (!dlg || !WATCHED || document.querySelector('dialog[open]')) return;
  const key = 'mismatchSeen:' + WATCHED;
  try {{
    if (sessionStorage.getItem(key)) return;
    sessionStorage.setItem(key, '1');
  }} catch (e) {{ /* storage unavailable - still offer once */ }}
  dlg.showModal();
}})();
</script>"""

    page = f"""<!doctype html>
<html lang="{current_lang.get()}"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{PROGRAM_NAME}</title>
<link rel="icon" type="image/svg+xml" href="mark.svg">
{head_extra}{style_block}</head>
<body><main>
{language_button}
<h1>{MARK}{PROGRAM_NAME}
    <span class="version">{PAGE_VERSION}</span></h1>
<p class="subtitle-line">{subtitle}</p>
{hiw_block}
{boot_block}
{form_open}
  <ol class="steps">
    {step_folder}<li>{_step_badge(n_style, "")}
      <div class="step-content">
        <label for="profile">{lbl_style}</label>
        <div class="slim-row">
          <select id="profile" name="profile" {profile_onchange}>{profile_options}</select>
          <button type="button" class="edit"
                  {open_style}
                  >{_icon("eye")}{btn_preview}</button>
        </div>{output_lang_hint}
      </div></li>

    <li>{_step_badge(n_file, "")}
      {file_step}</li>

    <li>{_step_badge(n_data, state4)}
      <div class="step-content">
        <label>{lbl_data}</label>
        {step4}
      </div></li>

    <li>{_step_badge(n_gen, "")}
      <div class="step-content">
        <label>{lbl_done}</label>
        <button type="{generate_type}"{generate_extra} class="{generate_class}">{btn_generate}</button>
        <p class="fineprint" style="margin:.35rem 0 0">{step5_hint}</p>
      </div></li>
  </ol>
  {hidden_dir}
  <div class="step-effect">{result_content}</div>
  {work_html}
</form>

{dialogs_html}



<p class="fineprint" style="margin-top:2rem">{footer_text}</p>
<div id="busy" class="busy-overlay" hidden>
  <div class="busy-dialog">
    <div class="circle"></div>
    <p id="busy-what">{working_label}</p>
    <p class="fineprint" id="busy-time">{working_time}</p>
    <p class="fineprint" id="busy-count"></p>
  </div>
</div>
<p class="footer"><a
   href="https://www.linkedin.com/in/lukasz-witek/"
   target="_blank" rel="noopener noreferrer">{PROGRAM_NAME}</a>
   {PAGE_VERSION} &middot; {footer_licenses}</p>
{page_script}
</main>{body_scripts}</body></html>"""
    # The em dash in the page content is reduced to a hyphen, as in the composed
    # listing. One place at the end instead of watching every string separately;
    # the bare „—” in the role of „nothing here” stays, because there it is not a
    # dash.
    return page.replace(" — ", " - ").encode("utf-8")


def _default_browser_profile(profiles: list[str]) -> str:
    """The style the www page opens on when the user has not chosen one: the same SGH
    primary the desktop defaults to (settings.default_profile's `builtin`), NOT the
    alphabetically-first profile -- otherwise the www would open on cite-them-right
    instead of the SGH primary style. Falls back to the first available, or "" if
    there are none."""
    if "sgh-oficyna-pl" in profiles:
        return "sgh-oficyna-pl"
    return profiles[0] if profiles else ""


def browser_page(profile_name: str | None = None,
                 lang: str = DEFAULT_LANG,
                 sheet_lang: str | None = None,
                 linked: bool = True) -> bytes:
    """The whole www page for one language, rendered through `render_page` with
    the browser transport. The single entry both the build (which writes
    `index.html`) and the runtime language switch (`web/app.py`) go through, so
    the www page has exactly one source — the same `render_page` the local build
    uses, only its delivery blocks swapped.

    Renders the initial state (no file loaded): the drop zone, the disabled
    generate button, the empty result region. main.js hydrates it — binds the
    controls, boots the engine, and fills the dynamic regions as the user works.
    """
    # The two language targets the modal shows: the interface language and the
    # sheet-headers language (which follows the interface when `linked`). The www
    # build has no settings.json — main.js carries these in localStorage and hands
    # them in on every render, so the baked modal reflects the user's choice.
    tok_i = current_lang.set(lang)
    tok_s = current_sheet_lang.set(lang if (linked or sheet_lang is None)
                                   else sheet_lang)
    tok_l = current_sheet_lang_linked.set(linked)
    try:
        if profile_name is None:
            profile_name = _default_browser_profile(profile.list_profiles())
        view = {
            "directory": Path("."),
            "profile_name": profile_name,
            "sheets": [],
            "skipped_count": 0,
            "chosen_sheet": "",
            "file": None,
            "state": None,
            "file_marker": "",
            "items_now": 0,
        }
        return render_page(view, transport="browser")
    finally:
        current_lang.reset(tok_i)
        current_sheet_lang.reset(tok_s)
        current_sheet_lang_linked.reset(tok_l)


# ------------------------------------------------------------- action logic --

@dataclass
class ActionResult:
    """What an action DID — data, never HTML. `render_action_result` turns it
    into the fragment shown on the page.

    `kind` selects the outcome; the other fields carry only what that outcome
    needs to render. Keeping this free of markup is the whole point: the logic
    below decides WHAT happened, the renderer decides how it looks.
    """
    kind: str
    profile_errors: list = field(default_factory=list)   # profile_errors
    notes: list = field(default_factory=list)            # confirm
    err_text: str = ""                                   # check_locked
    target_name: str = ""                                # compose_locked | old_format (filename)
    composed: int = 0                                    # composed
    saved_name: str = ""                                 # composed
    skipped: int = 0                                     # composed
    not_saved: tuple = ()                                # composed: () | ('perm', msg) | ('generic',)


def _write_notes(file: Path, reading, prof: dict, profile_name: str) -> None:
    """Write the notes into the sheet in the SHEET'S OWN language, not the UI's.

    The notes SHOWN on the page follow the interface language (the request's
    `current_lang`, driven by the global switch). The notes PERSISTED into the
    xlsx — the per-row „Validation notes" column and the whole „Validation" card
    — must instead match the language the sheet lives in, or a Polish sheet
    opened under an English interface would gain English notes: a mixed-language
    file the user never asked for. So we regenerate the notes (and localize the
    card the same way, since `apply_notes` builds it through `t()`) under the
    sheet's own `interface_language`, and hand THOSE to `apply_notes`.

    Re-running `check` is cheap and pure, so the double call costs nothing that
    matters. When the sheet's language equals the UI's (the common case, and
    always so for a single-language build) the regenerated notes are identical
    to the shown ones and this is byte-for-byte what the old single-language
    write produced. A `PermissionError` from `apply_notes` propagates unchanged,
    so the caller's locked-file handling is untouched.
    """
    sheet_lang = reading.settings.get("interface_language") or DEFAULT_LANG
    if sheet_lang not in available_languages():
        sheet_lang = DEFAULT_LANG
    tok = current_lang.set(sheet_lang)
    try:
        write_notes = check(reading, prof)
        apply_notes(file, reading, write_notes, profile_name)
    finally:
        current_lang.reset(tok)


def resolve_section_title(sheet_settings: dict, prof: dict) -> str:
    """The heading placed above the generated list, in order of precedence:
    the sheet's own `section_title` setting (a user override), then the profile's
    `section_title` (the style default — Polish „Bibliografia", English
    „Bibliography"), then a last-resort literal so the heading is never blank when
    a style forgets to declare one. The output language thus follows the STYLE,
    not the sheet or the interface: an English style always heads its list in
    English even over a Polish-built sheet."""
    return (sheet_settings.get("section_title")
            or prof.get("section_title")
            or "Bibliografia")


def perform(action: str, directory: Path, sheet_name: str, profile_name: str,
            anyway: bool = False) -> ActionResult:
    """Run an action and return WHAT happened, as data. No HTML, no sending.

    This is the old `_wykonaj`/`_run_action` with the markup taken out: every
    branch that used to build and return an HTML string now returns an
    `ActionResult` the renderer knows how to draw. Side effects that belong to
    the action itself stay here — writing notes to the sheet, composing the
    Word file, printing a stack trace for a failed save.
    """
    file = _sheet_in_dir(directory, sheet_name)
    if file is None:
        return ActionResult("no_file")
    # `load` and `check_profile` run BEFORE the try below on purpose no longer:
    # a broken profile (JSON syntax error, an `_inherits` cycle, a missing file)
    # raises `ProfileError` whose message is a finished sentence, but it used to
    # escape here as a generic exception with a raw traceback. We route it through
    # the same `profile_errors` result the validation branch already uses, so the
    # page shows the sentence — consistent with a profile that loads but fails its
    # per-type check.
    try:
        prof = profile.load(profile_name)
        profile_errors, _ = profile.check_profile(profile_name, prof)
    except profile.ProfileError as exc:
        return ActionResult("profile_errors", profile_errors=[str(exc)])
    if profile_errors:
        return ActionResult("profile_errors", profile_errors=profile_errors)

    try:
        reading = reader.read(file)
    except reader.OldFormatError:
        # An older-format sheet is not a failure to report generically: it is a
        # candidate for conversion. We return the „old format" signal as data,
        # and the renderer turns it into the „Konwertuj" offer.
        return ActionResult("old_format", target_name=file.name)
    # The notes SHOWN on the page (the confirm dialog and step 4's table) are in
    # the interface language. The notes WRITTEN into the sheet are in the sheet's
    # own language instead (see `_write_notes`), so the two consumers can differ:
    # an English UI over a Polish sheet shows English notes but writes Polish
    # ones. The write regenerates its own copy, so this `notes` is display-only.
    notes = check(reading, prof)

    # We write the notes ONLY on „Zapisz uwagi w Excelu". Composing them does
    # not need it: we know the number of notes from memory, and the Word file
    # is created independently of the sheet. Until now generating did a full
    # write to the sheet -- and twice, because the „despite notes" question
    # came AFTER the write, and confirmation went the same way again. On a
    # large file that is dozens of seconds of overhead and two backups per
    # click. Worse: with the sheet open in Excel the write refused, so the
    # bibliography could not be made at all, although Word has nothing to do
    # with that write.
    if action == "/check":
        try:
            _write_notes(file, reading, prof, profile_name)
        except PermissionError as err:
            return ActionResult("check_locked", err_text=str(err))
        # After the check we add nothing of our own: the page composes anew and
        # the fourth step shows a fresh notes table.
        return ActionResult("checked")

    # A gate before composing. One can click „Wygeneruj” right after filling
    # the sheet, skipping the fourth step with the eye — the check ran above
    # anyway, but its result would be covered at once by the message about
    # the finished file. We ask, we do not forbid: gaps do not block and that
    # stays.
    if notes and not anyway:
        return ActionResult("confirm", notes=notes)

    # The gate passed, so we compose for real — and now, ONCE, we write the
    # notes to the sheet so they do not vanish. Formerly the write went
    # BEFORE the gate, so confirmation repeated the whole work: two full
    # rewrites of the file per click. A failed write does NOT block the
    # bibliography, because the Word file has nothing to do with the sheet —
    # with the sheet open in Excel the listing could not be made at all.
    not_saved: tuple = ()
    try:
        _write_notes(file, reading, prof, profile_name)
    except PermissionError as err:
        not_saved = ("perm", str(err))
    except Exception:
        traceback.print_exc()
        not_saved = ("generic",)

    listing = compose.build_listing(reading.records, prof)
    title = resolve_section_title(reading.settings, prof)
    target = directory / (_name_stem(file, profile_name) + ".docx")
    try:
        saved = Path(output.to_docx(listing, target, profile=prof, title=title,
                                     profile_name=profile_name))
    except PermissionError:
        return ActionResult("compose_locked", target_name=target.name)

    composed = sum(len(entries) for _, entries in listing)
    skipped = len(reading.records) - composed
    return ActionResult("composed", composed=composed, saved_name=saved.name,
                        skipped=skipped, not_saved=not_saved)


# ---------------------------------------------------------------------- server --

class _Server(ThreadingHTTPServer):
    """Without `allow_reuse_address`.

    `HTTPServer` sets it to 1, and on Windows that means binding to a port
    OCCUPIED by another program SUCCEEDS. The effect is nasty: the page seems to
    come up, and the browser shows someone else's service at that address —
    exactly how it manifested. Disabling it makes an occupied port raise an
    exception and the user gets a message on what to do.
    """

    allow_reuse_address = False

    def handle_error(self, request, client_address):
        """A dropped connection is not a failure — we don't flood the console with it.

        During long actions the browser abandons the request (reload, Escape,
        closed tab), and the server only then tries to send the response back.
        The default handling then prints a full stack trace that looks like a
        program crash but is an ordinary end of the conversation. Real errors we
        still show in full.
        """
        kind = sys.exc_info()[0]
        if kind is not None and issubclass(kind, (ConnectionError, BrokenPipeError)):
            print(t("html.log_conn_dropped", "pl"))
            return
        super().handle_error(request, client_address)


class _Handler(BaseHTTPRequestHandler):
    directory = Path(".")
    server_version = f"Bibliograf/{PAGE_VERSION}"

    def log_message(self, format, *args):
        pass

    # --- helpers ---

    def _send(self, data: bytes, type_="text/html; charset=utf-8", kod=200):
        self.send_response(kod)
        self.send_header("Content-Type", type_)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _redirect_home(self, dialog_: str = ""):
        """303 to the BARE address. The whole point of UAT #12: the state
        (directory, sheet, profile) lives in settings now, not the URL, so the
        address bar shows a clean `localhost:.../` and the home path stops riding
        every screenshot, demo and recording.

        The only param ever emitted is `window` — a literal dialog name (e.g.
        `folder`) so the folder picker can reopen after a redirect. It carries no
        path and no personal data; it is transient UI state, deliberately NOT
        stored in settings (a reopened picker must not survive a restart)."""
        self.send_response(303)
        self.send_header("Location",
                         "/?" + urlencode({"window": dialog_}) if dialog_ else "/")
        self.end_headers()

    def _redirect(self, directory: Path, sheet: str, profile_name: str,
                    dialog_: str = ""):
        """Persist the resulting state to settings, then 303 to the bare address.

        Every post-action landing (convert, relabel, new sheet, new folder, open,
        upload) redirects through here: it records the directory, sheet and
        profile the action produced, and the reloaded GET reads them back from
        settings and renders them. This replaces the former „build the state into
        the URL" redirect, whose `Location: /?directory=<home-path>` put the
        home path in the address bar (UAT #12)."""
        settings.save(working_directory=str(directory), profile=profile_name,
                        sheet=sheet)
        self._redirect_home(dialog_)

    def _directory_from(self, value: str) -> Path:
        """The directory the user pointed to, if it exists. Remembered."""
        if value:
            candidate = Path(value).expanduser()
            if candidate.is_dir():
                path = candidate.resolve()
                _Handler.directory = path
                settings.save(working_directory=str(path))
                return path
        return _Handler.directory

    def _sheet_from(self, directory: Path, name: str) -> Path | None:
        """A sheet from the working directory. We do not go outside this directory."""
        return _sheet_in_dir(directory, name)

    def _form_fields(self) -> dict[str, str]:
        length = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(length).decode("utf-8", "replace")
        return {k: v[0] for k, v in parse_qs(raw).items()}

    # --- GET ---

    # Time of the last contact with the browser — shared by all connections,
    # hence a class attribute. `_idle_watchdog` watches it.
    last_contact = 0.0

    def do_GET(self):
        # Localize the whole request from the GLOBAL interface-language setting,
        # then reset on the way out so nothing leaks to the next request that
        # reuses this thread. `finally` spans the entire body, error paths
        # included -- they call t() too. The UI language is a whole-suite switch,
        # NOT the open sheet's own language: render reads only this contextvar,
        # never settings again (that keeps the render deterministic for goldens).
        tok = current_lang.set(settings.interface_language())
        stok = current_sheet_lang.set(settings.sheet_language())
        ltok = current_sheet_lang_linked.set(settings.sheet_language_linked())
        try:
            self._handle_get()
        finally:
            current_sheet_lang_linked.reset(ltok)
            current_sheet_lang.reset(stok)
            current_lang.reset(tok)

    def _handle_get(self):
        _Handler.last_contact = time.time()
        parsed = urlparse(self.path)
        query = {k: v[0] for k, v in parse_qs(parsed.query).items()}
        if parsed.path == "/heartbeat":
            # The second line is the timestamp of the chosen file. One `stat()`
            # on one file — we do not list the folder and certainly do not open
            # the sheet, because the heartbeat runs every few seconds. The
            # directory comes from server state (settings), not the URL: the page
            # no longer ships the home path in a JS const to echo back here (UAT
            # #12), it sends only the bare file name.
            chosen = self._sheet_from(self._directory_from(""),
                                    query.get("file", ""))
            marker = ""
            if chosen is not None:
                try:
                    marker = str(int(chosen.stat().st_mtime_ns // 1_000_000))
                except OSError:
                    marker = ""
            # The third line tells the page a long action is in progress —
            # otherwise it reloads during it and kills its own request.
            self._send((HEARTBEAT_MARK + "\n" + marker + "\n"
                          + ("busy" if IN_PROGRESS[0] else "")).encode("utf-8"),
                         "text/plain; charset=utf-8")
            return
        directory = self._directory_from(query.get("directory", ""))
        profile_name = query.get("profile") or settings.default_profile()
        if query.get("profile"):
            settings.save(profile=profile_name)

        # --- state setters: save ONE dimension, then 303 to the bare address ---
        # The picker dropdowns, the folder browser and the „switch to result"
        # offers no longer navigate with the state spelled into the URL (which put
        # the home path in the address bar -- UAT #12). Each sends a single setter
        # param; we save it and redirect to `/`, where the GET below re-reads the
        # whole state from settings. This is the same „save, then redirect without
        # the param" shape the language switches already used, generalised. An
        # unknown value is ignored (never saved), so a tampered link cannot force a
        # missing profile/language; the accessors fall back anyway.
        if "set_profile" in query:
            if query.get("set_profile", "") in profile.list_profiles():
                settings.save(profile=query["set_profile"])
            self._redirect_home(query.get("window", ""))
            return
        if "set_sheet" in query:
            # A bare file name; validated against the working directory on render,
            # so a stale one simply shows no selection rather than erroring.
            new_name = query.get("set_sheet", "")
            settings.save(sheet=new_name)
            # Adopt the sheet's own saved style (settings precedence — the profile
            # is a property of THIS bibliography, so it beats the remembered one):
            # the dropdown and compose then match the sheet without a silent wrong
            # style. The user can still pick another afterwards (set_profile wins).
            sheet_prof = _sheet_profile_of(directory, new_name)
            if sheet_prof:
                settings.save(profile=sheet_prof)
            self._redirect_home(query.get("window", ""))
            return
        if "enter_folder" in query:
            # The folder browser's up/into links carry only the folder NAME (or
            # „..") relative to the current directory -- never the full path, so
            # the links themselves stay clean of the home path. Resolve it against
            # the current directory, switch to it, and reopen the picker. Selecting
            # a new folder clears the sheet (its files are different).
            target = (directory / query["enter_folder"]).resolve()
            if target.is_dir():
                _Handler.directory = target
                settings.save(working_directory=str(target), sheet="")
            self._redirect_home("folder")
            return
        if "interface_language" in query:
            chosen = query.get("interface_language", "")
            if chosen in available_languages():
                settings.save(interface_language=chosen)
            self._redirect_home(query.get("window", ""))
            return
        if "sheet_language" in query:
            chosen = query.get("sheet_language", "")
            if chosen in available_languages():
                settings.save(sheet_language=chosen)
            self._redirect_home(query.get("window", ""))
            return
        # The „keep sheet language as interface" tick. Saves the boolean and
        # redirects like the two selects; when linked, `sheet_language()` mirrors
        # the interface and the modal disables the sheet select.
        if "link_sheet_language" in query:
            settings.save(
                sheet_language_follows_interface=query["link_sheet_language"] == "1")
            self._redirect_home(query.get("window", ""))
            return

        if parsed.path == "/mark.svg":
            self._send(MARK_COLOR.encode("utf-8"),
                         "image/svg+xml; charset=utf-8")
            return
        if parsed.path == "/download":
            self._download(directory, query.get("file", ""))
            return
        if parsed.path == "/new":
            self._new_sheet(directory, profile_name,
                            lang=settings.sheet_language())
            return
        if parsed.path not in ("/", "/index.html"):
            self._send(t("html.not_found_page").encode("utf-8"),
                       "text/plain; charset=utf-8", 404)
            return
        # The open sheet comes from settings when the URL does not name one (the
        # bare-address case, which is now every normal navigation -- UAT #12); an
        # explicit `?sheet=` in a hand-typed or legacy link still wins.
        self._send(_page(directory, query.get("sheet") or settings.sheet(),
                             profile_name, dialog_=query.get("window", "")))

    def _download(self, directory: Path, name: str):
        file = self._sheet_from(directory, name)
        if file is None:
            self._send(t("html.not_found_file").encode("utf-8"),
                       "text/plain; charset=utf-8", 404)
            return
        data = file.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", "application/octet-stream")
        self.send_header("Content-Disposition",
                         f"attachment; filename*=UTF-8''{quote(file.name)}")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _new_sheet(self, directory: Path, profile_name: str,
                     own_name: str = "", lang: str = DEFAULT_LANG) -> None:
        """The user's own name plus the date and style, so files can be told
        apart. We never overwrite someone else's work — on a collision we append
        a number.

        `lang` is the sheet-language target (settings.sheet_language, resolved by
        the caller); it is passed EXPLICITLY to sheet.create (not left to the
        request contextvar), which stamps it into the new sheet's
        interface_language. An unshipped value falls back to the default, so a
        stale setting can never point the sheet at a catalogue that does not
        exist."""
        if lang not in available_languages():
            lang = DEFAULT_LANG
        # The empty-name fallback follows the UI language, like the visible form
        # default it mirrors (both are `html.new_file_default_name`). In practice
        # the form always submits its default, so this fires only on a blank
        # submission; `_safe_name` still runs on real input, and the localized
        # default is ASCII either way, so no on-disk path breaks.
        stem = _safe_name(own_name) or t("html.new_file_default_name")
        stamp = datetime.datetime.now().strftime("%Y-%m-%d")
        target = directory / f"{stem}-{stamp}-{profile_name}.xlsx"
        counter = 2
        while target.exists():
            target = directory / f"{stem}-{stamp}-{counter}-{profile_name}.xlsx"
            counter += 1
        try:
            prof = profile.load(profile_name)
            sheet_module.create(target, profile=profile_name,
                                 mandatory_fields=prof.get("mandatory_fields"),
                                 alternative_fields=prof.get("alternative_fields"),
                                 lang=lang)
        except Exception:
            content = ('<div class="message error">'
                     + t("html.new_sheet_error")
                     + "<br><code>" + html.escape(traceback.format_exc(limit=2))
                     + "</code></div>")
            self._send(_page(directory, "", profile_name, content))
            return
        self._redirect(directory, target.name, profile_name)

    def _new_folder(self, directory: Path, profile_name: str,
                     own_name: str) -> None:
        name = _safe_name(own_name)
        if not name:
            self._send(_page(directory, "", profile_name,
                                 '<div class="message error">'
                                 + t("html.folder_name_missing") + "</div>"))
            return
        target = directory / name
        try:
            target.mkdir(exist_ok=True)
        except OSError as err:
            self._send(_page(directory, "", profile_name,
                                 '<div class="message error">'
                                 + t("html.folder_create_error",
                                     err=html.escape(str(err))) + "</div>"))
            return
        self._directory_from(str(target))
        self._redirect(target, "", profile_name, dialog_="folder")

    def _convert(self, directory: Path, sheet_name: str,
                   profile_name: str) -> None:
        """Convert the chosen old sheet to the new format, into a NEW file.

        The core (convert.convert) never touches the input and refuses on its own
        (already-new / missing schema column / merged cells) with a full sentence;
        we render that sentence rather than a blank error. On success we redirect
        to the new file (the user asked for the conversion, so working on its
        result is the expected outcome, not a silent switch); the reload reselects
        it and step 3 recomputes as current-format. Refusals still render their
        message on the page (content_for="compose"), the old file staying selected.
        """
        source = self._sheet_from(directory, sheet_name)
        if source is None:
            self._send(_page(directory, sheet_name, profile_name,
                                 '<div class="message error">'
                                 + t("html.convert_nothing") + "</div>",
                                 content_for="compose"))
            return
        try:
            new_path = convert.convert(source)
        except reader.SheetError as err:
            # A refusal from the converter — its message states exactly why
            # (already new, a renamed/removed schema header, merged cells).
            self._send(_page(directory, sheet_name, profile_name,
                                 '<div class="message error">'
                                 + html.escape(str(err)) + "</div>",
                                 content_for="compose"))
            return
        except Exception:
            traceback.print_exc()
            self._send(_page(directory, sheet_name, profile_name,
                                 '<div class="message error">'
                                 + t("html.convert_failed")
                                 + "<br><code>"
                                 + html.escape(traceback.format_exc(limit=3))
                                 + "</code></div>", content_for="compose"))
            return
        # The user explicitly clicked Convert, so switching to the result is the
        # expected outcome, not a silent surprise: redirect to the new file. The
        # reload reselects it in step 3, which recomputes as current-format (no
        # convert offer). This replaces the old "name it + offer a manual switch"
        # flow, which left the dropdown on the old file and kept showing the
        # convert offer next to a "done" message -- contradictory (UAT #3/#4).
        self._redirect(directory, new_path.name, profile_name)

    def _relabel(self, directory: Path, sheet_name: str, target_lang: str,
                 profile_name: str) -> None:
        """Change the open sheet's language, into a NEW file.

        The language counterpart of `_convert`. The core (relabel.relabel) never
        touches the input and refuses on its own (unknown/same language, non-2.0,
        a missing schema key, an existing output) with a full sentence; we render
        that sentence rather than a blank error.

        On a CLEAN success we auto-switch to the result by redirecting to it,
        exactly like `_convert` (UAT #3/#4): the reload reselects the new file in
        step 3, the mismatch banner clears (the new file's headers now match the
        target), and that IS the confirmation. The user explicitly asked to
        translate, so working on the result is the expected outcome, not a silent
        surprise. Leaving the dropdown on the old file — with the amber banner
        still up and a success message stranded in section 5 — was the same
        „did it even work?" trap the converter had (UAT #10).

        The one case we DON'T redirect: when the core reports cells it could not
        recognize (fork C — a `typ`/`ze_zm` value in no shipped language). Then we
        HOLD on the current file and render the success message WITH those rows,
        because the user must see which cells stayed in the old spelling before
        switching; a silent redirect would drop that warning (an invisible effect
        we refuse to cause). And when the target already exists we OFFER to switch
        to it (`OutputExistsError`) rather than dead-ending. Every non-redirect
        message renders by the sheet picker (content_for="sheet"), right where
        „Translate" was clicked — not stranded in section 5 (UAT #10).

        The whole page and this message render in the global interface language
        (the request contextvar set at entry), like every other view — the UI no
        longer follows the open sheet. The hold-case switch link is a plain GET
        that reselects the new file.
        """
        source = self._sheet_from(directory, sheet_name)
        if source is None:
            self._send(_page(directory, sheet_name, profile_name,
                             '<div class="message error">'
                             + t("html.relabel_nothing") + "</div>",
                             content_for="sheet"))
            return
        try:
            result = relabel.relabel(source, target_lang)
        except relabel.OutputExistsError as exists:
            # The translation already exists — don't dead-end on „delete/rename".
            # Offer to switch to it (UAT #10); a real re-translation still needs
            # the old file removed, which the offer's text says.
            self._send(_page(directory, sheet_name, profile_name,
                             _relabel_exists_offer(exists.path, target_lang),
                             content_for="sheet"))
            return
        except reader.SheetError as err:
            # A refusal from the core — its message states exactly why (same or
            # unknown language, not a 2.0 sheet, a missing schema key). Rendered
            # by the sheet picker (content_for="sheet"), right where „Translate"
            # was clicked, never a blank error and never stranded in section 5.
            self._send(_page(directory, sheet_name, profile_name,
                             '<div class="message error">'
                             + html.escape(str(err)) + "</div>",
                             content_for="sheet"))
            return
        except Exception:
            traceback.print_exc()
            self._send(_page(directory, sheet_name, profile_name,
                             '<div class="message error">'
                             + t("html.relabel_failed")
                             + "<br><code>"
                             + html.escape(traceback.format_exc(limit=3))
                             + "</code></div>", content_for="sheet"))
            return
        if result.unrecognized:
            # Fork C: hold on the current file and show the untranslated cells,
            # by the sheet picker where the action lives.
            self._send(_page(directory, sheet_name, profile_name,
                             _relabel_success(result.path.name,
                                              result.unrecognized, target_lang),
                             content_for="sheet"))
        else:
            # Clean relabel: auto-switch to the result, like the converter.
            self._redirect(directory, result.path.name, profile_name)

    # --- POST ---

    def do_POST(self):
        # Same request-scoped localization as do_GET: the global interface
        # language at entry, reset in `finally`. The page and the shown action
        # result follow this UI language; only the notes WRITTEN into the sheet
        # follow the sheet's own language (see `perform`).
        tok = current_lang.set(settings.interface_language())
        stok = current_sheet_lang.set(settings.sheet_language())
        ltok = current_sheet_lang_linked.set(settings.sheet_language_linked())
        try:
            self._handle_post()
        finally:
            current_sheet_lang_linked.reset(ltok)
            current_sheet_lang.reset(stok)
            current_lang.reset(tok)

    def _handle_post(self):
        _Handler.last_contact = time.time()
        if self.path == "/upload":
            self._upload()
            return
        if self.path == "/set-folder":
            # The folder picker's „paste a path" field, now a POST so the path
            # rides the body, not the address bar (UAT #12). Save it and reopen the
            # picker; switching folders clears the sheet (a different folder holds
            # different files). `_directory_from` ignores a path that is not a
            # directory, leaving the current one — same as the former GET form.
            fields = self._form_fields()
            self._directory_from(fields.get("directory", ""))
            settings.save(sheet="")
            self._redirect_home("folder")
            return
        if self.path == "/open":
            fields = self._form_fields()
            directory = self._directory_from(fields.get("directory", ""))
            profile_name = fields.get("profile") or settings.default_profile()
            sheet_name = fields.get("sheet", "")
            target_kind = fields.get("purpose", "folder")
            to_open = None
            if target_kind == "folder":
                to_open = directory
            elif target_kind == "sheet":
                to_open = self._sheet_from(directory, sheet_name)
            elif target_kind == "docx" and sheet_name:
                # the same restriction as when downloading: only from the working
                # folder, so a prepared request cannot open just anything
                to_open = self._sheet_from(directory, _name_stem(
                    Path(sheet_name), profile_name) + ".docx")
            if to_open is None:
                self._send(_page(directory, sheet_name, profile_name,
                                     '<div class="message error">'
                                     + t("html.open_nothing") + "</div>"))
                return
            try:
                _open_in_system(to_open)
            except Exception as err:
                self._send(_page(directory, sheet_name, profile_name,
                                     '<div class="message error">'
                                     + t("html.open_error",
                                         err=html.escape(str(err))) + "</div>"))
                return
            self._redirect(directory, sheet_name, profile_name)
            return
        if self.path in ("/new", "/new-folder"):
            fields = self._form_fields()
            directory = self._directory_from(fields.get("directory", ""))
            profile_name = fields.get("profile") or settings.default_profile()
            own = fields.get("name", "").strip()
            if self.path == "/new":
                # The sheet's language is the sheet-language TARGET, not a form
                # field: the /new dialog no longer carries a language picker (the
                # target rules), so there is nothing to read from the form.
                self._new_sheet(directory, profile_name, own,
                                settings.sheet_language())
            else:
                self._new_folder(directory, profile_name, own)
            return
        if self.path == "/convert":
            fields = self._form_fields()
            directory = self._directory_from(fields.get("directory", ""))
            profile_name = fields.get("profile") or settings.default_profile()
            self._convert(directory, fields.get("sheet", ""), profile_name)
            return
        if self.path == "/relabel":
            fields = self._form_fields()
            directory = self._directory_from(fields.get("directory", ""))
            profile_name = fields.get("profile") or settings.default_profile()
            self._relabel(directory, fields.get("sheet", ""),
                          fields.get("language", ""), profile_name)
            return
        fields = self._form_fields()
        directory = self._directory_from(fields.get("directory", ""))
        sheet_name = fields.get("sheet", "")
        profile_name = fields.get("profile") or settings.default_profile()
        settings.save(profile=profile_name)
        result = None
        IN_PROGRESS[0] += 1
        try:
            # Transport only wires the two layers together: run the action for
            # its result (data), then render that result into a fragment.
            result = perform(self.path, directory, sheet_name, profile_name,
                             bool(fields.get("anyway")))
            content = render_action_result(result)
        except Exception:
            # The stack trace also to the console: when the browser managed to
            # abandon the request, the message page has no one to show to and the
            # cause vanished without a trace.
            print(t("html.log_action_error", "pl"))
            traceback.print_exc()
            content = ('<div class="message error">'
                     + t("html.action_failed")
                     + "<br><code>" + html.escape(traceback.format_exc(limit=3))
                     + "</code></div>")
        finally:
            IN_PROGRESS[0] -= 1
        content_for = "compose" if self.path != "/check" else ""
        if result is not None and result.kind == "old_format":
            # Step 4 already surfaces the offer from the page state (the file
            # reads as old every time), so routing it to the result area too
            # would show the „Konwertuj" button twice. Let step 4 be the single
            # home; content_for="" hands the fragment to step 4, which drops it
            # in favour of its own offer.
            content_for = ""
        self._send(_page(directory, sheet_name, profile_name, content,
                             content_for=content_for))

    def _upload(self):
        length = int(self.headers.get("Content-Length") or 0)
        body = self.rfile.read(length)
        directory = _Handler.directory
        name, data = _parse_uploaded_file(body,
                                            self.headers.get("Content-Type", ""))
        if not name or not data:
            content = ('<div class="message error">'
                       + t("html.upload_none") + "</div>")
        elif not name.lower().endswith(".xlsx"):
            content = ('<div class="message error">'
                       + t("html.upload_bad_type") + "</div>")
        else:
            target = directory / Path(name).name
            target.write_bytes(data)
            self._redirect(directory, target.name, settings.default_profile())
            return
        self._send(_page(directory, "", settings.default_profile(), content))


def _safe_name(text: str) -> str:
    """Turns what the user typed into a safe fragment of a file name.

    We keep letters (Polish ones too), digits, hyphen and underscore; spaces
    become a hyphen. Without this the name could escape the working directory or
    contain characters Windows does not accept.
    """
    text = re.sub(r"\s+", "-", (text or "").strip())
    text = re.sub(r"[^\w\-]", "", text, flags=re.UNICODE)
    return text.strip("-_")[:40]


def _parse_uploaded_file(body: bytes, type_: str) -> tuple[str, bytes]:
    """Extracts one file from multipart/form-data.

    By hand, because the `cgi` module is gone in newer Python versions, and one
    file is not worth an external dependency.
    """
    m = re.search(r"boundary=(?:\"([^\"]+)\"|([^;]+))", type_)
    if not m:
        return "", b""
    boundary = ("--" + (m.group(1) or m.group(2)).strip()).encode()
    for part in body.split(boundary):
        if b"filename=" not in part:
            continue
        headers, _, data = part.partition(b"\r\n\r\n")
        name = re.search(rb'filename="([^"]*)"', headers)
        if name and name.group(1):
            return name.group(1).decode("utf-8", "replace"), data.rstrip(b"\r\n-")
    return "", b""


# The browser's OWN default validity bubble is in its interface language, not the
# page's; we OVERRIDE it via setCustomValidity, so this text IS shown to the user
# -- which makes it interface text that must follow the sheet's language like the
# rest of the page. Hence functions resolved through the current_lang contextvar
# (not a pinned "pl"): render happens inside a request, so it gets the request's
# language; at Polish the attribute string is byte-identical to the former
# constant. Functions, not constants, for the same reason as how_it_works():
# a module constant would freeze Polish at import.
def required_attr() -> str:
    return (' required oninvalid="this.setCustomValidity(\''
            + t("html.required_msg")
            + '\')" oninput="this.setCustomValidity(\'\')"')


def file_required_attr() -> str:
    return (' required oninvalid="this.setCustomValidity(\''
            + t("html.file_required_msg")
            + '\')" oninput="this.setCustomValidity(\'\')"')

HEARTBEAT_MARK = "bibliograf-heartbeat"
# How many long actions are in progress right now. A safe save swaps file names,
# so the modification time changes twice — the page took this for someone else's
# edit and killed its own request with a reload. The heartbeat tells the page
# about it, and the shutdown timer does not fire while anything is in progress.
IN_PROGRESS = [0]
IDLE_SHUTDOWN = 150     # seconds; a background tab beats less often than active


def _already_running(port: int) -> bool:
    """Whether Bibliograf answers on this port, not someone else's program."""
    import urllib.error
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/heartbeat",
                                    timeout=1.5) as resp:
            # Only the first line: the second carries the file's timestamp.
            text = resp.read(80).decode("utf-8", "replace")
            return text.splitlines()[0].strip() == HEARTBEAT_MARK if text else False
    except Exception:
        return False


def _idle_watchdog(server) -> None:
    """Shuts the page down when the browser stopped checking in.

    Closing the tab does not close the process, and nobody remembers the terminal
    window. The page beats every thirty seconds; after two and a half minutes of
    silence we finish.
    """
    while True:
        time.sleep(20)
        if IN_PROGRESS[0]:
            continue          # a long action is in progress — must not shut down
        if time.time() - _Handler.last_contact > IDLE_SHUTDOWN:
            print(t("html.log_tab_closed", "pl"))
            server.shutdown()
            return


def _pause_on_exit() -> None:                               # pragma: no cover
    """Hold a double-clicked console window open long enough to read an error.

    Only under the frozen exe (DD3 --console): a launch failure there prints and
    the window vanishes before a non-technical user can read it. In dev/tests
    this is a no-op, so an error path never blocks on `input()`.
    """
    if getattr(sys, "frozen", False):
        try:
            input()
        except (EOFError, KeyboardInterrupt):
            pass


# --- Single-instance lock (frozen exe only) --------------------------------
# The exe binds an EPHEMERAL port (run(port=0)), so a second launch cannot find
# the first with the fixed-port heartbeat probe dev uses. Instead the live
# instance records its ACTUAL port in a lockfile beside settings.json
# (%APPDATA%\Bibliograf\instance.lock); a second launch reads it, pings that
# port, and — if Bibliograf answers — opens that page and bows out. One server,
# many clicks. Best-effort throughout: a crash leaves a stale lock (a dead port,
# detected and removed on the next start), and an unreachable config dir degrades
# to "just start" rather than refusing to run.

def _lock_path() -> Path | None:
    """The single-instance lockfile, or None if the config dir is unreachable."""
    try:
        return settings.path().parent / "instance.lock"
    except OSError:
        return None


def _read_lock_port(lock: Path | None) -> int | None:
    """The port recorded in the lock, or None if absent/unreadable/garbage."""
    if lock is None:
        return None
    try:
        text = lock.read_text(encoding="utf-8").strip()
    except OSError:
        return None
    try:
        return int(text)
    except ValueError:
        return None


def _claim_lock(lock: Path | None, port: int) -> bool:
    """Atomically create the lock holding `port`. True if we now own it.

    O_EXCL makes the create fail when the file already exists, so two exes racing
    from a simultaneous double-click cannot both believe they are the singleton —
    exactly one create wins. If the config dir is unreachable we return True and
    start anyway (degrade gracefully — better to run than to refuse).
    """
    if lock is None:
        return True
    try:
        fd = os.open(str(lock), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    except FileExistsError:
        return False
    except OSError:
        return True
    try:
        os.write(fd, str(port).encode("ascii"))
    finally:
        os.close(fd)
    return True


def _remove_lock(lock: Path | None) -> None:
    """Drop the lock, tolerating its absence (stale-cleanup and normal exit)."""
    if lock is None:
        return
    try:
        lock.unlink()
    except OSError:
        pass


def run(port: int = 8765, directory: str | Path = ".",
            open_browser: bool = True) -> None:
    frozen = getattr(sys, "frozen", False)

    # Focus an already-running instance instead of starting a second server. Most
    # people close the tab, not the window, so a second launch used to multiply
    # servers. Dev binds a FIXED port and probes it with a heartbeat; the frozen
    # exe binds an EPHEMERAL port (port=0) and instead records/reads the live port
    # in a lockfile — single-instance is frozen-only, several dev instances stay
    # fine.
    lock = _lock_path() if frozen else None
    if frozen:
        recorded = _read_lock_port(lock)
        if recorded and _already_running(recorded):
            address = f"http://127.0.0.1:{recorded}/"
            print(t("html.log_already", "pl", prog=PROGRAM_NAME, url=address))
            if open_browser:
                webbrowser.open(address)
            return
        # No lock, or the recorded port is dead (a crashed instance left a stale
        # lock): drop it and start fresh.
        _remove_lock(lock)
    elif _already_running(port):
        address = f"http://127.0.0.1:{port}/"
        print(t("html.log_already", "pl", prog=PROGRAM_NAME, url=address))
        if open_browser:
            webbrowser.open(address)
        return

    _Handler.directory = Path(directory).resolve()
    try:
        # Bind. For port=0 (the exe) the OS assigns a free ephemeral port straight
        # away — there is no fixed port to fall back FROM, so the candidate list is
        # just [0]. For a fixed dev port, fall back to a nearby port if an
        # UNRELATED program holds it (DD4 auto-fallback: a turnkey user will not
        # read a console and retype a port); `_Server` has allow_reuse_address=False
        # so an occupied port raises reliably, and the final candidate 0 always
        # yields something.
        server: _Server | None = None
        last_err: OSError | None = None
        candidates = [0] if port == 0 else [port, *(port + i for i in range(1, 20)), 0]
        for candidate in candidates:
            try:
                server = _Server(("127.0.0.1", candidate), _Handler)
                break
            except OSError as err:
                last_err = err
        if server is None:
            print(t("html.log_port_error", "pl", port=port, err=last_err))
            _pause_on_exit()
            return

        chosen = server.server_address[1]
        if chosen != port and port != 0:
            # A fixed preferred port was busy; name it, then carry on with the one
            # we actually got — the URLs below all use `chosen`. Silent for
            # port=0, where an OS-assigned port is the intent, not a fallback.
            print(t("html.log_port_error", "pl", port=port, err=last_err))

        if frozen:
            # Atomically claim the lock with the port we just bound. If a
            # simultaneous double-click bound first and won the create, focus its
            # page, close our own fresh server and bow out — one server survives.
            if not _claim_lock(lock, chosen):
                winner = _read_lock_port(lock)
                if winner and _already_running(winner):
                    address = f"http://127.0.0.1:{winner}/"
                    print(t("html.log_already", "pl", prog=PROGRAM_NAME, url=address))
                    if open_browser:
                        webbrowser.open(address)
                    server.server_close()
                    return
                # The winner vanished between the failed create and this read (it
                # crashed almost at once): reclaim and serve rather than exit into
                # nothing.
                _remove_lock(lock)
                _claim_lock(lock, chosen)

        address = f"http://127.0.0.1:{chosen}/"
        settings.save(working_directory=str(_Handler.directory), port=chosen)
        print(t("html.log_running", "pl", prog=PROGRAM_NAME, url=address))
        print(t("html.log_folder", "pl", dir=_Handler.directory))
        print(t("html.log_stop_hint", "pl"))
        if open_browser and not webbrowser.open(address):
            # No default browser, or it failed to launch (F8): the server is up,
            # so put the address back on screen for the user to open by hand.
            print(t("html.log_running", "pl", prog=PROGRAM_NAME, url=address))
        _Handler.last_contact = time.time()
        threading.Thread(target=_idle_watchdog, args=(server,), daemon=True).start()
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            print(t("html.log_stopped", "pl"))
        finally:
            server.server_close()
            if frozen:
                _remove_lock(lock)
    except Exception:                                       # pragma: no cover
        # A fatal, unexpected startup error would otherwise flash a traceback and
        # disappear with the double-clicked console (DD3). Show it and hold the
        # window. KeyboardInterrupt is a BaseException, so a normal Ctrl+C stop is
        # not caught here.
        traceback.print_exc()
        _pause_on_exit()
