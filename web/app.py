"""Browser orchestrator — the thin Python layer that runs inside Pyodide.

This is the www replacement for `server.py::perform`. `perform` is bound to a
working folder (`_sheet_in_dir(directory, ...)`, `directory / ...`, a file
picker, native "open in Word") — none of which exists in a browser tab — so it
is NOT ported. What IS reused is everything `perform` calls: the engine
(`reader.read`, `validator.check`/`apply_notes`, `compose.build_listing`,
`output.to_docx`/`to_text`, `sheet.create`, `convert.convert`) plus the shared
on-page preview (`bibliograf.preview._listing_html`). This module only
orchestrates those callees; it holds no bibliography logic of its own.

The I/O model is the project's key finding: the engine is I/O-agnostic THROUGH
THE PATH, and under Pyodide the virtual filesystem IS that path. JavaScript
writes the uploaded bytes to `/work/input.xlsx`, calls a function here, and reads
the produced bytes back out of `/work/*`. So the only boundary translation
(Blob ↔ bytes) lives in JS against the Pyodide FS; nothing in the engine changes.

Every public function returns a JSON STRING, never a live Python object: the
JS↔Python boundary stays JSON-only (no PyProxy lifetime to manage), and every
produced file travels through the FS, where JS lifts it into a Blob. Errors are
returned as data (`{"ok": false, "error_kind": ..., "message": ...}`) with the
message already localized by the engine's own `t()` — the browser shows the same
sentence the local page would, instead of a traceback.
"""

from __future__ import annotations

import datetime
import html
import json
import re
from pathlib import Path

from bibliograf import reader, profile, compose, output, convert, relabel, server
from bibliograf import sheet as sheet_module
from bibliograf.i18n import (current_lang, current_sheet_lang,
                             current_sheet_lang_linked, available_languages,
                             DEFAULT_LANG)
from bibliograf.validator import check, apply_notes
from bibliograf.preview import _listing_html

WORK = Path("/work")
INPUT = WORK / "input.xlsx"
ORIGINAL_NAME = "input.xlsx"   # the upload's real name, for result/download naming
PREVIEW_LIMIT = 10          # entries shown before the „show the rest” fold


def _ensure_work() -> None:
    WORK.mkdir(parents=True, exist_ok=True)


def _safe_name(name: str) -> str:
    """A filesystem-safe basename for the working copy, so the engine's own
    messages (`reader.read` names the file it refuses) quote the user's real file
    name instead of a generic placeholder. Keeps letters/digits/`.-_ `, collapses
    the rest, and guarantees an `.xlsx` suffix."""
    stem = Path(name or "").name
    stem = re.sub(r"[^\w.\- ]", "_", stem, flags=re.UNICODE).strip() or "input.xlsx"
    if not stem.lower().endswith(".xlsx"):
        stem += ".xlsx"
    return stem


def prepare_input(filename: str) -> str:
    """Point the working input at a copy named after the upload, and return the FS
    path JS should write the bytes to. Called once per upload before validate/
    generate/annotate/convert so the engine reads a real-named file.

    The ORIGINAL name is remembered too (not just the filesystem-safe copy), so the
    result card shows the same file name JS downloads it as — the safe name mangles
    characters like „(1)” to „_1_”, which would make the card and the download
    disagree."""
    global INPUT, ORIGINAL_NAME
    _ensure_work()
    ORIGINAL_NAME = filename
    INPUT = WORK / _safe_name(filename)
    return str(INPUT)


# --- language -----------------------------------------------------------------

def set_lang(lang: str) -> str:
    """Pin the interface/operation language for subsequent calls.

    Mirrors what the local server does per request (it sets the `current_lang`
    contextvar); here the browser sets it once from localStorage and on every
    switch. An unshipped code falls back to the default so a stale localStorage
    value can never point the engine at a catalogue that does not exist. Returns
    the effective language so JS can reflect the fallback."""
    if lang not in available_languages():
        lang = DEFAULT_LANG
    current_lang.set(lang)
    return lang


def set_sheet_lang(lang: str) -> str:
    """Pin the SHEET-headers language target (the local build's
    `settings.sheet_language`): the language a new template is created in and the
    target the header-mismatch relabel offer converts to. main.js keeps it in
    localStorage and sets it here; falls back to the default if unshipped."""
    if lang not in available_languages():
        lang = DEFAULT_LANG
    current_sheet_lang.set(lang)
    return lang


def set_sheet_linked(linked: bool) -> bool:
    """Pin whether the sheet target follows the interface (the „language of the
    sheet as in the interface” checkbox)."""
    current_sheet_lang_linked.set(bool(linked))
    return bool(linked)


def render_main(lang: str, profile_name: str,
                sheet_lang: str = "", linked: bool = True) -> str:
    """The inner HTML of the page's <main> in `lang` for `profile_name`, from the
    SAME `render_page` (browser transport) the initial page was built from.

    On a language switch main.js calls this, swaps it into the live <main>, and
    re-binds the controls — so the www page has one render source, not a second
    hand-kept layout. Everything below <main> (the boot/Pyodide/main.js scripts)
    is left in place, so the engine keeps running across the swap. `sheet_lang` +
    `linked` bake the language modal's two targets (localStorage-backed on the www
    build)."""
    if lang not in available_languages():
        lang = DEFAULT_LANG
    page = server.browser_page(profile_name, lang, sheet_lang or None,
                               bool(linked)).decode("utf-8")
    start = page.find("<main>") + len("<main>")
    end = page.rfind("</main>")
    return page[start:end]


def bootstrap_json() -> str:
    """Everything JS needs right after boot: languages and the profile list with
    display names. One call, so the first paint has no further round-trips."""
    profs = []
    for name in profile.list_profiles():
        try:
            meta = profile.load(name).get("_meta", {})
        except profile.ProfileError:
            meta = {}
        profs.append({"name": name, "display": _display_name(name, meta)})
    return json.dumps({"languages": available_languages(),
                       "profiles": profs}, ensure_ascii=False)


def _display_name(name: str, meta: dict) -> str:
    """The profile's shown name in the current language, falling back to the key.

    `_meta.name` may be a plain string or a per-language mapping ({"pl": ...,
    "en": ...}); pick the current language, then any value, then the key."""
    value = meta.get("name")
    if isinstance(value, dict):
        lang = current_lang.get()
        return value.get(lang) or next(iter(value.values()), name)
    return value or name


# --- section title (inlined from server.resolve_section_title, 3 lines) --------
# Deliberately inlined rather than importing server.py: server.py is the local
# transport (http.server, webbrowser, threading, native "open") we do not port.
# The precedence is identical — sheet override, then style default, then a
# last-resort literal so a style that forgets one never yields a blank heading.

def _section_title(sheet_settings: dict, prof: dict) -> str:
    return (sheet_settings.get("section_title")
            or prof.get("section_title")
            or "Bibliografia")


# --- validation ---------------------------------------------------------------

def validate(profile_name: str = "") -> str:
    """Read `/work/input.xlsx` and report what it is, as data.

    Reuses the engine's own detectors: a non-xlsx / truncated / 0-byte file or a
    foreign workbook raises `SheetError`; an earlier format raises
    `OldFormatError` (offer conversion). The message is the engine's localized
    sentence — the browser paints it instead of letting a traceback through.

    On a readable sheet it also runs the SAME check the local page runs by itself
    on every visit (`_step4_block`): the validator's notes and a derived state
    (`error` if any gap, else `warning` if any note, else `ok`), so the browser's
    data step shows the gaps/warnings right after upload, not only after
    generating. The check needs the chosen style; without one it reports the count
    alone."""
    try:
        reading = reader.read(INPUT)
    except reader.OldFormatError as exc:
        # Render the SAME convert offer the local page shows (server._convert_offer),
        # for the data step — the red card + „convert” button, browser transport
        # (the button carries data-action; main.js converts in place).
        return json.dumps({"ok": False, "error_kind": "old_format",
                           "message": str(exc),
                           "convert_offer": server._convert_offer(
                               Path(ORIGINAL_NAME).name, transport="browser"),
                           "found_version": exc.found_version}, ensure_ascii=False)
    except reader.SheetError as exc:
        return json.dumps({"ok": False, "error_kind": "invalid",
                           "message": str(exc)}, ensure_ascii=False)
    result = {"ok": True, "count": len(reading.records), "state": "ok",
              "check_html": "", "mismatch_html": ""}
    # Header-language mismatch: the sheet's own header language differs from the
    # sheet-language target. Same detection + amber banner the local page shows,
    # browser transport (the „relabel” button relabels in place). main.js drops it
    # into the file step; a matching sheet adds nothing.
    sheet_own = reading.settings.get("interface_language") or DEFAULT_LANG
    target = current_sheet_lang.get()
    if (sheet_own in available_languages() and target in available_languages()
            and sheet_own != target):
        result["mismatch_html"] = server._mismatch_banner(
            sheet_own, target, transport="browser")
    # The style profile the sheet was saved with — a property of THIS bibliography,
    # so the dropdown should adopt it on load (settings precedence: the sheet card
    # beats a remembered preference). Migrated through the L3 rename, only if still
    # shipped. main.js sets #profile to it once per upload; the user may override.
    from bibliograf.settings import RENAMED_PROFILES
    saved_profile = reading.settings.get("profile") or ""
    saved_profile = RENAMED_PROFILES.get(saved_profile, saved_profile)
    result["sheet_profile"] = (saved_profile
                               if saved_profile in profile.list_profiles() else "")
    if profile_name:
        try:
            prof = profile.load(profile_name)
        except profile.ProfileError:
            prof = None
        if prof is not None:
            notes = check(reading, prof)
            gaps = [n for n in notes if n.is_error]
            # Render the SAME data-state card the local page shows (server._check_block):
            # the „Checked N entries: M errors” summary, the STATE/ROW/NOTE table with
            # the state dots, and the CSS-only „show the rest” toggle. The www injects it
            # into the data step, so the validation looks identical to the desktop — one
            # renderer, no second table hand-built in JS.
            state = {"items": len(reading.records), "notes": notes,
                     "interface_language":
                         reading.settings.get("interface_language")}
            # Footnote names the sheet by its DISPLAY name (ORIGINAL_NAME), not the
            # filesystem-safe INPUT (which after a convert/relabel is the internal
            # working path) — so „notes go into <sheet>” reads the name the user knows.
            result["check_html"] = server._check_block(state, Path(ORIGINAL_NAME))
            result["state"] = "error" if gaps else ("warning" if notes else "ok")
            # The body of the „generate despite the notes?” question, so main.js can
            # show the SAME confirmation the local page shows before composing.
            if notes:
                result["confirm_body"] = server._confirm_body(notes)
    return json.dumps(result, ensure_ascii=False)


# --- generate (compose the listing: preview + docx + md) ----------------------

def generate(profile_name: str) -> str:
    """Compose the bibliography from `/work/input.xlsx` with the chosen style.

    The chain is exactly the local server's compose path (server.py::perform),
    minus the folder/native transport: load+check the profile, read the sheet,
    check for notes, build the listing, resolve the heading from the STYLE, write
    the .docx and .md into `/work`, and render the on-page preview from the shared
    `_listing_html`. Returns metadata + the two output paths; JS lifts the bytes
    from the FS. Both files are always written (DD-A4): the compose runs once and
    the two writers are cheap, so the user gets both links with no extra click."""
    try:
        prof = profile.load(profile_name)
        profile_errors, _ = profile.check_profile(profile_name, prof)
    except profile.ProfileError as exc:
        return json.dumps({"ok": False, "error_kind": "profile",
                           "message": str(exc)}, ensure_ascii=False)
    if profile_errors:
        return json.dumps({"ok": False, "error_kind": "profile",
                           "message": "\n".join(profile_errors)}, ensure_ascii=False)

    try:
        reading = reader.read(INPUT)
    except reader.OldFormatError as exc:
        return json.dumps({"ok": False, "error_kind": "old_format",
                           "message": str(exc),
                           "found_version": exc.found_version}, ensure_ascii=False)
    except reader.SheetError as exc:
        return json.dumps({"ok": False, "error_kind": "invalid",
                           "message": str(exc)}, ensure_ascii=False)

    listing = compose.build_listing(reading.records, prof)
    title = _section_title(reading.settings, prof)

    docx_path = WORK / "out.docx"
    md_path = WORK / "out.md"
    output.to_docx(listing, docx_path, profile=prof, title=title,
                   profile_name=profile_name)
    output.to_text(listing, md_path, profile=prof, title=title, markdown=True)

    composed = sum(len(entries) for _, entries in listing)
    skipped = len(reading.records) - composed

    # The finished-file card, rendered by the SAME server._result_card the local
    # page uses (name, „N entries, style X, made DATE”, freshness badge) — only the
    # actions are the browser's: download links main.js fills with the FS bytes,
    # in place of the local build's open-in-Word. The docx name mirrors what JS
    # will save it as (upload stem + style), so the card and the download agree.
    docx_name = f"{Path(ORIGINAL_NAME).stem}-{profile_name}.docx"
    when = datetime.datetime.now().strftime("%d.%m.%Y, %H:%M")
    meta = server.t("html.work_meta", items=server._items_count(composed),
                    style=html.escape(profile_name), when=when)
    badge = '<span class="ok">' + server.t("html.work_current") + "</span>"
    buttons = ('<a id="dl-docx" class="download" download>'
               + server._icon("down") + server.t("web.download_docx") + "</a>"
               '<a id="dl-md" class="download" download>'
               + server._icon("down") + server.t("web.download_md") + "</a>")
    result_card = server._result_card(docx_name, meta, badge, buttons)

    # The on-page preview is the browser's stand-in for „open in Word”. Long lists
    # are a ribbon, so past the cutoff the entries carry .rest (from _listing_html)
    # and a CSS-only „show the rest” toggle folds them away — the same mechanism as
    # the notes table.
    preview_body = _listing_html(listing, prof, collapse_after=PREVIEW_LIMIT)
    if composed > PREVIEW_LIMIT:
        preview_html = (
            '<div class="preview-collapse">'
            '<input type="checkbox" id="all-entries" hidden>\n'
            + preview_body
            + '\n<label for="all-entries" class="more"><span class="when-collapsed">'
            + server.t("web.preview_more", count=composed - PREVIEW_LIMIT)
            + '</span><span class="when-expanded">'
            + server.t("html.check_collapse") + "</span></label></div>")
    else:
        preview_html = preview_body

    return json.dumps({"ok": True,
                       "title": title,
                       "result_card": result_card,
                       "preview_html": preview_html,
                       "count": composed,
                       "skipped": skipped,
                       "docx": str(docx_path),
                       "md": str(md_path)}, ensure_ascii=False)


# --- annotate (write notes back into a copy of the sheet) ---------------------

def annotate(profile_name: str) -> str:
    """Produce a copy of the sheet with the validator's notes written in.

    The local page writes notes in place; the browser hands back a NEW file to
    download instead (`/work/annotated.xlsx`), leaving `/work/input.xlsx`
    untouched. The notes are written in the SHEET'S OWN language (its
    `interface_language`), exactly like the server's `_write_notes`: an English
    UI over a Polish sheet still annotates it in Polish."""
    try:
        prof = profile.load(profile_name)
    except profile.ProfileError as exc:
        return json.dumps({"ok": False, "error_kind": "profile",
                           "message": str(exc)}, ensure_ascii=False)
    try:
        reading = reader.read(INPUT)
    except reader.OldFormatError as exc:
        return json.dumps({"ok": False, "error_kind": "old_format",
                           "message": str(exc),
                           "found_version": exc.found_version}, ensure_ascii=False)
    except reader.SheetError as exc:
        return json.dumps({"ok": False, "error_kind": "invalid",
                           "message": str(exc)}, ensure_ascii=False)

    target = WORK / "annotated.xlsx"
    target.write_bytes(INPUT.read_bytes())

    sheet_lang = reading.settings.get("interface_language") or DEFAULT_LANG
    if sheet_lang not in available_languages():
        sheet_lang = DEFAULT_LANG
    tok = current_lang.set(sheet_lang)
    try:
        write_notes = check(reading, prof)
        apply_notes(target, reading, write_notes, profile_name)
    finally:
        current_lang.reset(tok)

    return json.dumps({"ok": True, "path": str(target),
                       "note_count": len(write_notes)}, ensure_ascii=False)


# --- new sheet (download an empty template) -----------------------------------

def new_sheet(profile_name: str, lang: str) -> str:
    """Create an empty sheet for the chosen style and language, to download and
    fill in Excel. Mirrors the server's `_new_sheet` call to `sheet.create`
    (mandatory + alternative fields from the profile). `lang` is passed
    EXPLICITLY — it is the new sheet's own language, stamped into its
    `interface_language`, not the interface contextvar."""
    if lang not in available_languages():
        lang = DEFAULT_LANG
    try:
        prof = profile.load(profile_name)
    except profile.ProfileError as exc:
        return json.dumps({"ok": False, "error_kind": "profile",
                           "message": str(exc)}, ensure_ascii=False)
    target = WORK / "new_sheet.xlsx"
    if target.exists():
        target.unlink()
    sheet_module.create(target, profile=profile_name,
                        mandatory_fields=prof.get("mandatory_fields"),
                        alternative_fields=prof.get("alternative_fields"),
                        lang=lang)
    return json.dumps({"ok": True, "path": str(target),
                       "filename": f"{profile_name}-{lang}.xlsx"},
                      ensure_ascii=False)


# --- convert an old-format sheet ----------------------------------------------

def convert_old(lang: str) -> str:
    """Convert the old-format `/work/input.xlsx` to the current format IN PLACE.

    Reuses `convert.convert` (which never touches its input and refuses an
    already-new / foreign / merged-cell file with a full sentence). The converted
    file then BECOMES the working input — the tab has no folder to leave the old
    file beside, and the point of the browser flow is to keep working, not to
    download-and-re-upload: JS re-validates the (now current) working file and the
    user carries on. The converted bytes are also returned as a path so the tab can
    OFFER a download of the upgraded sheet — optional, not a step. `lang` is the new
    sheet's own language, handed straight to the converter."""
    global INPUT, ORIGINAL_NAME
    if lang not in available_languages():
        lang = DEFAULT_LANG
    # Name the converted working file the way the user recognises it (and the way
    # it would download): <stem>-3.0.xlsx. It BECOMES the working input and the
    # display name, so the check-card footnote and „Wczytano:” show it, not an
    # internal „converted.xlsx”.
    converted_name = f"{Path(ORIGINAL_NAME).stem}-3.0.xlsx"
    target = WORK / _safe_name(converted_name)
    if target.exists():
        target.unlink()
    try:
        out = convert.convert(INPUT, target, lang=lang)
    except reader.SheetError as exc:
        return json.dumps({"ok": False, "error_kind": "invalid",
                           "message": str(exc)}, ensure_ascii=False)
    INPUT = Path(out)               # the converted file is now the working input
    ORIGINAL_NAME = converted_name  # …and its display name
    return json.dumps({"ok": True, "filename": converted_name},
                      ensure_ascii=False)


def relabel_in_place(target_lang: str) -> str:
    """Relabel the working sheet's headers to `target_lang` IN PLACE — the browser
    counterpart of the local page's /relabel (which writes a new file beside the
    original). The relabeled file becomes the working input; main.js re-validates,
    so the mismatch offer clears and the user carries on. `relabel.relabel` refuses
    (SheetError) a wrong-format / already-target / bad sheet with a full sentence."""
    global INPUT, ORIGINAL_NAME
    if target_lang not in available_languages():
        target_lang = DEFAULT_LANG
    relabeled_name = f"{Path(ORIGINAL_NAME).stem}-{target_lang}.xlsx"
    target = WORK / _safe_name(relabeled_name)
    if target.exists():
        target.unlink()
    try:
        result = relabel.relabel(INPUT, target_lang, target)
    except reader.SheetError as exc:
        return json.dumps({"ok": False, "message": str(exc)}, ensure_ascii=False)
    INPUT = Path(result.path)          # the relabeled file is now the working input
    ORIGINAL_NAME = relabeled_name     # …and its display name
    current_sheet_lang.set(target_lang)   # its headers are the target language now
    return json.dumps({"ok": True, "filename": relabeled_name}, ensure_ascii=False)
