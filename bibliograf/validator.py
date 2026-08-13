"""Validator — checks the data and writes notes back onto the sheet.

Notes go INTO THE FILE, not just onto the screen: the user corrects the data in
Excel, so that is where they should see what is wrong.

The untouchability of other people's columns applies to writing too. The file
is modified IN PLACE — read and appended to — never regenerated from scratch.
When clearing previous marks, we delete only those fills whose color comes from
us; formatting the user applied stays.
"""

from __future__ import annotations

import datetime
import re
from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

from .reader import (Reading, Record, split_people, build_key,
                     DATA_SHEET, VALIDATION_SHEET)
from . import sheet
from .i18n import t
from .schema import (strip_em_dash, label_of, type_label, LANGUAGES, NOTES_COLUMN,
                      COLUMNS_BY_NAME, TYPES_BY_NAME, fields_for_type)

ERROR, WARNING = "error", "warning"

# Colors recognized as „ours” — only these do we clear when cleaning up.
ERROR_FILL = "FFC7CE"
WARNING_FILL = "FFEB9C"
ERROR_ROW_FILL = "FFF0F1"
WARNING_ROW_FILL = "FFFBEA"
OUR_COLORS = {ERROR_FILL, WARNING_FILL, ERROR_ROW_FILL, WARNING_ROW_FILL}

ERROR_TEXT = "9C0006"
WARNING_TEXT = "9C6500"


@dataclass
class Note:
    row: int
    field_key: str | None
    severity: str
    content: str

    @property
    def is_error(self) -> bool:
        return self.severity == ERROR


def _label(field_key: str) -> str:
    # Display path: the validator runs inside a request, so the label resolves in
    # the request's language via label_of's contextvar (default Polish). A key we
    # do not know (a foreign column) has no label to localize -- return it as is.
    return label_of(field_key) if field_key in COLUMNS_BY_NAME else field_key


# ------------------------------------------------------------ checking --

def _section_names(profile: dict) -> dict[str, str]:
    """Section name case-insensitively → name to display.

    We compare case-insensitively, but in the message we show the name as it
    stands on the dropdown list — otherwise the hint would not match what the
    user sees in the sheet.
    """
    sections = profile.get("sections", {})
    names = sections.get("names", {})
    return {names.get(k, k).casefold(): names.get(k, k)
            for k in sections.get("order", [])}


def check(reading: Reading, profile: dict) -> list[Note]:
    notes: list[Note] = []
    mandatory = profile.get("mandatory_fields", {})
    alternative = profile.get("alternative_fields", {})
    sections = _section_names(profile)

    for r in reading.records:
        notes += _check_record(r, mandatory, sections,
                                 alternative.get(r.type_, []))

    notes += _check_duplicates(reading.records)
    notes += _check_keys(reading.records)
    notes += _check_suffixes(reading.records)
    return sorted(notes, key=lambda u: (u.row, u.severity != ERROR))


def _check_record(r: Record, mandatory: dict, sections: dict[str, str],
                    alternative_groups: list[list[str]]) -> list[Note]:
    u: list[Note] = []
    type_ = r.type_

    if not type_:
        return [Note(r.row, "type", ERROR, t("validator.type_missing"))]
    if type_ not in TYPES_BY_NAME:
        return [Note(r.row, "type", ERROR,
                      t("validator.type_unknown", type=type_))]

    # --- mandatory fields per profile ---
    # A field covered by an „at least one of” group cannot at the same time be
    # unconditionally mandatory — otherwise the alternative is illusory and a
    # book credited to an organization (AXELOS, OECD) gets a missing-surname
    # error even though the institution is filled in. Profiles are edited by
    # hand, so it is better to rule this contradiction out here than to count on
    # nobody entering it.
    in_alternatives = {p for group in alternative_groups for p in group}
    for field_key in mandatory.get(type_, []):
        if field_key in in_alternatives:
            continue
        if not r[field_key]:
            u.append(Note(r.row, field_key, ERROR,
                           t("validator.field_missing",
                             field=_label(field_key),
                             type_label=type_label(type_))))

    # --- „at least one of” groups ---
    # A report may have authors OR a responsible institution — requiring both
    # would be an error, and requiring only one up front would rule out the
    # other case. The mandatory-fields list does not express this, hence a
    # separate construct in the profile.
    for group in alternative_groups:
        if not any(r[field_key] for field_key in group):
            names = t("validator.alt_join").join(
                f"„{_label(p)}”" for p in group)
            u.append(Note(r.row, group[0], ERROR,
                           t("validator.field_alt_required", fields=names,
                             type_label=type_label(type_))))

    # --- data entered in a field this type does not use: silently lost ---
    used = set(fields_for_type(type_))
    for field_key, value in r.data.items():
        if value and field_key not in used and field_key != NOTES_COLUMN:
            u.append(Note(r.row, field_key, WARNING,
                           t("validator.field_unused",
                             field=_label(field_key),
                             type_label=type_label(type_))))

    # --- year ---
    year = r["year"]
    if year and not re.fullmatch(r"\d{4}", year):
        u.append(Note(r.row, "year", ERROR,
                       t("validator.year_not_four_digits", year=year)))
    elif year and not (1400 <= int(year) <= 2100):
        u.append(Note(r.row, "year", WARNING,
                       t("validator.year_suspicious", year=year)))

    # --- language ---
    if r["language"] and r["language"] not in LANGUAGES:
        u.append(Note(r.row, "language", WARNING,
                       t("validator.language_unknown", lang=r["language"])))

    # --- address and access date ---
    if r["url"] and not r["access_date"]:
        u.append(Note(r.row, "access_date", WARNING,
                       t("validator.access_date_missing")))
    if r["access_date"] and not (r["url"] or r["doi"]):
        u.append(Note(r.row, "access_date", WARNING,
                       t("validator.access_date_no_url")))
    if r["access_date"] and not re.fullmatch(r"\d{1,2}\.\d{1,2}\.\d{4}",
                                              r["access_date"]):
        u.append(Note(r.row, "access_date", WARNING,
                       t("validator.access_date_bad_format",
                         date=r["access_date"])))

    # --- DOI ---
    doi = r["doi"]
    if doi:
        if doi.startswith(("http", "doi:", "DOI:")):
            u.append(Note(r.row, "doi", WARNING,
                           t("validator.doi_prefix")))
        elif not doi.startswith("10."):
            u.append(Note(r.row, "doi", WARNING,
                           t("validator.doi_not_doi", doi=doi)))

    # --- pages ---
    pages = r["pages"]
    if pages:
        m = re.fullmatch(r"\s*(\d+)\s*[-–—]\s*(\d+)\s*", pages)
        if m:
            start, end = int(m.group(1)), int(m.group(2))
            if end < start:
                u.append(Note(r.row, "pages", ERROR,
                               t("validator.pages_decreasing",
                                 start=start, end=end)))
        elif not re.fullmatch(r"\s*\d+\s*", pages):
            u.append(Note(r.row, "pages", WARNING,
                           t("validator.pages_not_range", pages=pages)))

    # --- manually forced section ---
    if r["section"]:
        if r["section"].casefold() not in sections:
            available = (", ".join(f"„{n}”" for n in sections.values())
                         or t("validator.section_available_none"))
            u.append(Note(r.row, "section", ERROR,
                           t("validator.section_unknown",
                             section=r["section"], available=available)))

    # --- author notation ---
    for field_key in ("authors", "editors", "translator"):
        if r[field_key]:
            _, caveats = split_people(r[field_key], r.get("language", "pl"))
            for text in caveats:
                u.append(Note(r.row, field_key, WARNING, text))

    # When a field already has an error, a warning about the same field is
    # noise — the user has to fill it in anyway.
    fields_with_error = {x.field_key for x in u if x.is_error}
    return [x for x in u if x.is_error or x.field_key not in fields_with_error]


def _check_duplicates(records: list[Record]) -> list[Note]:
    """Rows repeating the same entry: same author, year and title.

    A duplicated row passed without a word, and composition added a letter to
    it, so the listing claimed it was a separate work. A warning, not an error:
    the entry is complete, so red and the sentence „będzie niekompletna” would
    be untrue. We do not remove it -- the rows are the author's, the tool is to
    say that something is duplicated, not to decide for them.
    """
    from .compose import entry_fingerprint

    first_seen: dict[str, int] = {}
    notes: list[Note] = []
    for r in records:
        if not (r["title"] or r["authors"] or r["editors"]):
            continue
        fingerprint = entry_fingerprint(r)
        if fingerprint in first_seen:
            notes.append(Note(
                r.row, "title", WARNING,
                t("validator.duplicate_row",
                  first_row=first_seen[fingerprint])))
        else:
            first_seen[fingerprint] = r.row
    return notes


def _check_keys(records: list[Record]) -> list[Note]:
    seen: dict[str, int] = {}
    u = []
    for r in records:
        key = r["key"]
        if not key:
            continue
        if key in seen:
            u.append(Note(r.row, "key", ERROR,
                           t("validator.key_duplicate", key=key,
                             first_row=seen[key])))
        else:
            seen[key] = r.row
    return u


def _check_suffixes(records: list[Record]) -> list[Note]:
    """A suffix a/b/c should exist exactly when an author–year pair repeats."""
    groups: dict[tuple[str, str], list[Record]] = {}
    for r in records:
        if not r["year"]:
            continue
        base = re.sub(r"[a-z]$", "", build_key(r))
        groups.setdefault((base, r["year"]), []).append(r)

    u = []
    for (_, year), group in groups.items():
        suffixes = [r["suffix"].strip().lower() for r in group]
        if len(group) == 1:
            if suffixes[0]:
                u.append(Note(group[0].row, "suffix", WARNING,
                               t("validator.suffix_unnecessary",
                                 suffix=suffixes[0], year=year)))
            continue

        filled = [s for s in suffixes if s]
        if not filled:
            continue                    # the program assigns the letters itself
        if len(filled) < len(group):
            for r, s in zip(group, suffixes):
                if not s:
                    u.append(Note(r.row, "suffix", ERROR,
                                   t("validator.suffix_missing",
                                     n=len(group), year=year)))
        if len(set(filled)) != len(filled):
            for r, s in zip(group, suffixes):
                if s and suffixes.count(s) > 1:
                    u.append(Note(r.row, "suffix", ERROR,
                                   t("validator.suffix_duplicate",
                                     suffix=s, year=year)))
        expected = [chr(ord("a") + i) for i in range(len(filled))]
        if sorted(filled) != expected:
            u.append(Note(group[0].row, "suffix", WARNING,
                           t("validator.suffix_gap", year=year,
                             actual=", ".join(sorted(filled)),
                             expected=", ".join(expected))))
    return u


# --------------------------------------------------------------- writing --

# The summary card (_summary_sheet) is written in a fixed order from this row
# down. The server reads the two freshness fields BY POSITION, not by the
# column-A label: the label is UI text that i18n translates, so keying on it
# would return nothing after translation and the page would silently claim
# „notes current". Writer and reader are bound to these constants -- reorder the
# card and both move together.
CARD_FIRST_ROW = 3
CARD_STAMP_ROW = CARD_FIRST_ROW            # col B: when + profile checked (display)
CARD_FINGERPRINT_ROW = CARD_FIRST_ROW + 1  # col B: freshness token (data+profile)


def apply_notes(path: str | Path, reading: Reading, notes: list[Note],
           profile_name: str = "") -> None:
    """Writes notes to the sheet, rewriting the file.

    This is not an in-place modification: openpyxl reads the file and saves it
    anew. That is why at the end we set up the dropdown lists and greying afresh
    -- for a file that has been through Excel, merely reading them does not
    preserve them.

    The profile name goes onto the summary card together with the date: without
    it there is no way to tell whether the notes in the sheet are from this run,
    from an earlier one or from a different profile — and then the author
    assumes they are current, and is wrong.
    """
    path = Path(path)
    # A gate before the work, not after it.
    check_writable(path)
    # Computed here and handed to the summary card as an argument. It used to be
    # stashed in a module-global that `_summary_sheet` read back — but two
    # concurrent requests (two open cards, two monitors) raced on that single
    # slot: request B's write could overwrite request A's value between A's
    # compute and A's read, so A's card carried B's fingerprint and read as
    # „stale" forever. A local passed down the call chain has no shared state.
    fingerprint = data_fingerprint(path, profile_name)
    wb = load_workbook(path)
    ws = wb[DATA_SHEET]

    mapping = reading.column_map
    notes_col = mapping.get(NOTES_COLUMN)
    last = max((r.row for r in reading.records), default=1)

    # We clear FURTHER than today's data reaches. A range computed from the
    # records shrinks when the author deletes row contents — and then our fills,
    # font color and stretched height stayed in rows that are already empty,
    # outside the range, and looked like a mark for no reason.
    _tidy(ws, mapping, max(last, ws.max_row), notes_col)

    by_row: dict[int, list[Note]] = {}
    for u in notes:
        by_row.setdefault(u.row, []).append(u)

    for nr, items in by_row.items():
        has_error = any(u.is_error for u in items)
        row_fill = PatternFill(
            "solid", fgColor=ERROR_ROW_FILL if has_error else WARNING_ROW_FILL)
        for field_key, col in mapping.items():
            cell = ws.cell(row=nr, column=col)
            if cell.fill.fgColor.rgb in (None, "00000000"):
                cell.fill = row_fill

        for u in items:
            if u.field_key and u.field_key in mapping:
                cell = ws.cell(row=nr, column=mapping[u.field_key])
                cell.fill = PatternFill(
                    "solid",
                    fgColor=ERROR_FILL if u.is_error else WARNING_FILL)
                cell.font = Font(
                    color=ERROR_TEXT if u.is_error else WARNING_TEXT,
                    bold=u.is_error)

        if notes_col:
            content = "\n".join(
                ("• " if u.is_error else "◦ ") + u.content
                for u in sorted(items, key=lambda x: not x.is_error))
            cell = ws.cell(row=nr, column=notes_col,
                           value=strip_em_dash(content))
            # Wrapping carries the column style set up in the sheet.
            cell.font = Font(size=9,
                             color=ERROR_TEXT if has_error else WARNING_TEXT)
            ws.row_dimensions[nr].height = _height_for(content)

    _summary_sheet(wb, reading, notes, profile_name, fingerprint)
    # Record the style this run used onto the sheet's own „Ustawienia” card, so the
    # file REMEMBERS it: the profile is a property of the bibliography, and this is
    # the point the sheet-with-notes is produced. Re-opening the file then adopts
    # the same style (settings precedence), and the choice survives. No-op when the
    # run has no profile name or the card is absent.
    if profile_name:
        sheet._write_interface_setting(wb, "profile", profile_name)
    sheet.rebuild_rules(wb)
    try:
        save_safely(wb, path)
    except PermissionError as exc:
        raise PermissionError(
            t("validator.perm_save", name=path.name)) from exc


# Row height for a multi-line note. The column has text wrapping, but the row
# stays at the default height, so only the first line shows -- a second note in
# the same cell was in the file yet invisible. Excel can fit the height itself,
# but openpyxl cannot trigger that, so we compute it with a margin. The column
# width is given in characters of the default typeface; our text is at size 9,
# so more of it fits -- hence the multiplier.
CHARS_PER_LINE = 1.15
LINE_HEIGHT = 13.5
MAX_HEIGHT = 120.0


def _height_for(content: str) -> float:
    import textwrap

    col = COLUMNS_BY_NAME.get(NOTES_COLUMN)
    per_line = max(12, int((col.width if col else 40) * CHARS_PER_LINE))
    lines = sum(max(1, len(textwrap.wrap(para, per_line)))
                for para in content.splitlines() or [""])
    return min(MAX_HEIGHT, LINE_HEIGHT * lines + 3)


# Excel does not accept more than this many characters in a cell. With a dozen
# thousand errors the concatenated list of row numbers exceeded the limit and
# the file came out with a cell cut in half -- Excel treats such a file as
# corrupt.
CELL_LIMIT = 32_767
NUMBERS_PER_CELL = 200


def _row_numbers(rows: list[int]) -> str:
    """Row numbers in a cell, with a limit and a note about the remainder."""
    if not rows:
        return "—"
    visible = ", ".join(str(w) for w in rows[:NUMBERS_PER_CELL])
    if len(rows) > NUMBERS_PER_CELL:
        visible += t("validator.row_overflow", count=len(rows) - NUMBERS_PER_CELL)
    return visible[:CELL_LIMIT]


def check_writable(path: Path) -> None:
    """Raises PermissionError if the file cannot be overwritten right now.

    Until now this only surfaced at `wb.save`, i.e. after all the work -- with a
    dozen thousand entries the author waited a minute only to learn they had to
    close Excel. Trying to open for writing costs hundredths of a second. We
    additionally look for a `~$nazwa` file, because Excel does not always hold a
    write lock, and overwriting a file open in Excel ends with its in-memory
    version wiping our notes on the author's next save.
    """
    if (path.parent / f"~${path.name}").exists():
        raise PermissionError(
            t("validator.perm_excel_lock", name=path.name))
    try:
        with open(path, "r+b"):
            pass
    except PermissionError as err:
        raise PermissionError(
            t("validator.perm_busy", name=path.name)) from err
    except OSError:
        pass          # does not exist or another problem — will surface on save


def save_safely(wb, path: Path) -> None:
    """A save that cannot leave the author's file in pieces.

    `openpyxl` calls `ZipFile(cel, "w")`, i.e. it TRUNCATES the target file at
    the start and only assembles it on close: with a file of a dozen thousand
    entries there is a window of a dozen-odd seconds in which zero bytes lie on
    disk. Closing the terminal window or killing the process at that moment
    wiped the whole bibliography, and the page itself encourages closing the
    terminal.

    So we write alongside and swap the names at the end. The previous version
    stays as `.bak` -- two renames instead of copying megabytes, so it is both
    faster and safer.
    """
    import os

    temp = path.with_name(path.name + ".tmp")
    # Timestamp in the name so copies do not overwrite each other silently --
    # one version back is too few when an error shows up after two runs.
    stamp = datetime.datetime.now().strftime("%Y-%m-%d-%H%M%S")
    backup = path.with_name(f"{path.name}.{stamp}.bak")
    wb.save(temp)
    try:
        if path.exists():
            os.replace(path, backup)
        os.replace(temp, path)
    except OSError:
        # The swap failed — we clean up after ourselves and restore the state.
        if not path.exists() and backup.exists():
            os.replace(backup, path)
        temp.unlink(missing_ok=True)
        raise
    _prune_backups(path)


# How many backup copies we keep. Two, so one can go back one and two runs,
# while the folder does not swell endlessly.
BACKUPS_KEPT = 2


def _prune_backups(path: Path) -> None:
    """Keeps the newest copies, deletes older ones."""
    copies = sorted(path.parent.glob(f"{path.name}.*.bak"),
                    key=lambda p: p.name, reverse=True)
    for old in copies[BACKUPS_KEPT:]:
        try:
            old.unlink()
        except OSError:
            pass          # busy or already gone — not our problem


def _tidy(ws, col_map, last_row, notes_col) -> None:
    """Deletes ONLY our marks from the previous run.

    We walk the cells that EXIST in the sheet, not a rectangle of coordinates.
    `ws.cell()` creates a cell on mere access, so the old version materialized a
    cell in every column of every row in the range -- also where there was
    nothing. The cost then depended on `max_row`, not on the number of entries:
    one stray mark far off in the sheet raised cleaning from seven to seventeen
    seconds and could take hundreds of megabytes of memory.

    We do not touch fonts. The old `komorka.font = Font()` was meant to „reset”
    it, but `Font()` is not identical to the sheet's default font, so openpyxl
    gave the cell a NEW style. There were two effects, both silent: the cell
    stayed in the file forever, though it was empty and colorless (hence the
    monotonic swelling), and the formatting the user applied was lost -- against
    the untouchability principle in this module's header. Data cells we paint
    with a fill only, so removing the fill is enough; text color we set only on
    the notes cell, which we clear entirely anyway.

    Cells that after the fill is removed remain without a value and without a
    style we delete from the sheet -- otherwise the file would never return to
    its size.
    """
    columns = set(col_map.values())
    note_rows = []
    for (nr, kol), cell in list(ws._cells.items()):
        # Data starts at row 3; rows 1-2 are the header rows. The guard was
        # `nr < 2` for the single-header format -- at 2-header it would clear the
        # value and fill of the LABEL row (row 2) on every check, wiping the
        # header text and its group coloring. Skip both header rows.
        if nr < 3 or kol not in columns:
            continue
        color = cell.fill.fgColor.rgb
        if isinstance(color, str) and color[-6:].upper() in OUR_COLORS:
            cell.fill = PatternFill(fill_type=None)
            note_rows.append(nr)
        if kol == notes_col and cell.value is not None:
            # The notes column is entirely ours, so we return its style to the
            # default. `Font()` is NOT identical to the sheet's default font --
            # openpyxl registered it as a new entry and the cell stayed in the
            # file forever. Wrapping and format were carried by the cell so far;
            # now the column carries them, so we lose nothing here.
            cell.value = None
            cell.style = "Normal"
            note_rows.append(nr)
    # We remove the height in every row where we found ANY mark of ours, not
    # only where the note content remained. When the author clears a row in
    # Excel, the note vanishes with it and the height stayed stretched for no
    # reason — nothing showed that it was us who set it. We delete the height
    # entry, not zero it: left behind, it forces saving an empty row element
    # forever, and with a dozen thousand rows that shows in the file size. We
    # touch only the rows we stretched ourselves.
    for nr in set(note_rows):
        if nr in ws.row_dimensions:
            del ws.row_dimensions[nr]


def data_fingerprint(path, profile_name: str = "") -> str:
    """Hash of the Zrodla sheet's content (without the notes column) and profile.

    Freshness of notes we first measured by time: the stamp from the
    „Walidacja" card versus the file's modification time. The stamp has
    minute resolution, so a correction entered right after checking fit within
    the margin and the page claimed the notes were current though they no longer
    were -- a false „OK" in a step that must not be overlooked. A fingerprint
    answers the right question directly: whether the data changed since the
    check. It does not depend on the clock or on Excel rewriting the file on
    every save.

    We skip the notes column, because the check itself writes it -- otherwise
    the result would invalidate itself immediately after being written.

    The PROFILE is folded in as well: it decides which fields are mandatory, so
    notes computed under one style do not describe another, and switching the
    profile has to read as „data changed". Earlier this was a second, separate
    signal -- the page parsed the profile out of the stamp text. That parse
    depended on the Polish word „profil" in the stamp and would return nothing
    once the card is translated, so the page would silently claim „notes
    current". Folding the profile into the fingerprint makes freshness one token
    that carries no translatable text.
    """
    import hashlib
    from openpyxl import load_workbook
    try:
        wb = load_workbook(path, read_only=True)
        ws = wb[DATA_SHEET]
        rows = ws.iter_rows(values_only=True)
        # Two header rows: row 1 technical keys, row 2 labels. Both are header,
        # not data -- skip them so the fingerprint hashes only the data (rows 3+)
        # and stays identical to what the same data hashed to under the earlier
        # single-header layout. Row 1 (the keys) drives which column to skip.
        keys = next(rows, ()) or ()
        next(rows, ())                       # row 2: labels -- header, not data
        # Match either the technical name (row 1 now carries it) or the label,
        # so the notes column is dropped whichever the header row holds.
        notes_label = _label(NOTES_COLUMN)
        skip = {i for i, n in enumerate(keys)
                 if str(n or "").strip() in (notes_label, NOTES_COLUMN)}
        digest = hashlib.sha1()
        # Profile first, then a record separator, so the profile name cannot blend
        # into the first data row and two different (profile, data) pairs cannot
        # collide by concatenation.
        digest.update(profile_name.encode("utf-8"))
        digest.update(b"\x1e")
        for row in rows:
            if not any(k not in skip and w not in (None, "")
                       for k, w in enumerate(row)):
                continue          # row empty apart from notes -- does not count
            digest.update("".join(
                "" if i in skip else str(k) for i, k in enumerate(row)
            ).encode("utf-8"))
            digest.update(b"")
        wb.close()
    except Exception:
        return ""
    return digest.hexdigest()[:16]


def _stamp(profile_name: str) -> str:
    """When and with what it was checked — so the card is not of unknown age."""
    when = datetime.datetime.now().strftime("%d.%m.%Y, %H:%M")
    return (t("card.stamp_profile", when=when, name=profile_name)
            if profile_name else when)


def _summary_sheet(wb, reading: Reading, notes: list[Note],
                        profile_name: str = "", fingerprint: str = "") -> None:
    if VALIDATION_SHEET in wb.sheetnames:
        del wb[VALIDATION_SHEET]
    ws = wb.create_sheet(VALIDATION_SHEET)
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 70

    # The summary speaks in CONSEQUENCES, not counters. „13 błędów, 4
    # ostrzeżenia” does not answer the question the author really has: whether to
    # sit down for an hour or ignore it. Nor do we claim the remaining entries
    # are „correct” — the tool can claim only that the data is complete and that
    # the notation is consistent with the profile. Correctness of a description
    # cannot be defined, since there is no single binding standard.
    rows_with_error = sorted({u.row for u in notes if u.is_error})
    rows_with_warning = sorted({u.row for u in notes} - set(rows_with_error))

    ws["A1"] = t("card.title")
    ws["A1"].font = Font(bold=True, size=15, color="00404A")

    lines = [
        (t("card.checked"), _stamp(profile_name)),
        # Technical: by this the page learns whether the data changed since the
        # check. Not for reading, but it does not clutter the card -- one row.
        (t("card.fingerprint"), fingerprint),
        (t("card.items_in_sheet"), str(len(reading.records))),
        (t("card.incomplete"), str(len(rows_with_error))),
        (t("card.in_rows"),
         _row_numbers(rows_with_error)),
        (t("card.worth_checking"), str(len(rows_with_warning))),
        (t("card.in_rows"),
         _row_numbers(rows_with_warning)),
    ]
    for i, (label, value) in enumerate(lines, start=CARD_FIRST_ROW):
        ws.cell(row=i, column=1, value=label).font = Font(bold=True, size=10)
        ws.cell(row=i, column=2, value=strip_em_dash(value))

    w = len(lines) + 4
    ws.cell(row=w, column=1, value=t("card.legend")).font = Font(bold=True, size=12,
                                                          color="00404A")
    w += 1
    legend = [
        (ERROR_FILL, t("card.legend_error")),
        (WARNING_FILL, t("card.legend_warning")),
        (ERROR_ROW_FILL, t("card.legend_error_row")),
        (WARNING_ROW_FILL, t("card.legend_warning_row")),
    ]
    for color, desc in legend:
        ws.cell(row=w, column=1).fill = PatternFill("solid", fgColor=color)
        ws.cell(row=w, column=2, value=strip_em_dash(desc))
        w += 1

    w += 1
    for text in (
        t("card.note_details"),
        t("card.note_decision"),
        t("card.note_cell"),
        t("card.note_redone"),
    ):
        ws.cell(row=w, column=1, value="•").alignment = Alignment(horizontal="right")
        ws.cell(row=w, column=2, value=strip_em_dash(text))
        w += 1

    if reading.foreign_columns:
        w += 1
        ws.cell(row=w, column=1, value=t("card.your_columns")).font = Font(bold=True, size=10)
        ws.cell(row=w, column=2,
                value=t("card.foreign_prefix") + ", ".join(reading.foreign_columns))
        w += 1
    if reading.missing_columns:
        ws.cell(row=w, column=1, value=t("card.missing_columns")).font = Font(
            bold=True, size=10, color=ERROR_TEXT)
        ws.cell(row=w, column=2,
                value=", ".join(reading.missing_columns) +
                      t("card.missing_suffix"))
