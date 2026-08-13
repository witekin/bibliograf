"""Sheet reader — turns Excel rows into records.

Two principles that run through the whole module:

1. Reading goes BY THE TECHNICAL KEY in row 1, never by column position. Row 1
   holds kol.name (hidden machinery); row 2 holds the visible label. Keying on
   row 1 means the user may reorder columns, and a label may be localized, with
   the read unaffected.

2. Columns the user adds are untouchable. The reader does not know them, does
   not touch them and does not report them — they simply pass by. A MISSING
   column of ours, however, is reported outright, because a removed key would
   mean a whole column of data silently drops out of the bibliography.
"""

from __future__ import annotations

import datetime
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from .i18n import t
from .schema import (COLUMNS, NOTES_COLUMN, COLUMNS_BY_NAME,
                      SCHEMA_VERSION, recognize_type, label_of)

# Excel card (sheet) names -- the format's own identity, English and
# language-independent (like kol.name in row 1): the card is titled "Settings"
# whether the UI is Polish or English. NOT to be confused with a card's A1 TITLE,
# which is per-language chrome (t("sheet.settings_title", lang) / t("card.title")).
# The single source of truth for every module that opens or creates our sheets.
DATA_SHEET = "Sources"
LISTS_SHEET = "Lists"
INSTRUCTIONS_SHEET = "Instructions"
SETTINGS_SHEET = "Settings"
VALIDATION_SHEET = "Validation"

# The PREVIOUS format's Polish card names. The card rename gives old and current
# sheets DIFFERENT data-card names (before, both were „Zrodla"), so recognizing an
# old sheet -- to offer conversion instead of rejecting it as foreign -- needs the
# old name too. Kept here, with the current names, as the one place that knows the
# identity of our cards across format versions; convert.py imports these to READ an
# old file (its output is written with the current EN names above, via sheet.create).
OLD_DATA_SHEET = "Zrodla"
OLD_LISTS_SHEET = "Listy"
OLD_SETTINGS_SHEET = "Ustawienia"


class SheetError(Exception):
    """A problem that prevents reading — other than an error in the data."""


class OldFormatError(SheetError):
    """The sheet is an EARLIER format version — a candidate for conversion, not
    a corrupt file. A SUBCLASS of SheetError on purpose: every existing
    ``except SheetError`` keeps catching it (backward compatible), while callers
    that want to OFFER conversion can catch this narrower type instead of
    matching on message text — the text is user-facing and moves to the language
    set in 2c, so keying on it would break then.

    ``found_version`` carries the version string detected in the file (``None``
    when the file bears no version stamp at all). It is here for a future
    multi-version conversion backlog; nothing branches on it today.
    """

    def __init__(self, message: str, found_version: str | None = None):
        super().__init__(message)
        self.found_version = found_version


@dataclass
class Record:
    row: int                        # Excel row number, for messages
    data: dict[str, str] = field(default_factory=dict)

    def __getitem__(self, field_key: str) -> str:
        return self.data.get(field_key, "")

    def get(self, field_key: str, default: str = "") -> str:
        return self.data.get(field_key) or default

    @property
    def type_(self) -> str:
        return self.data.get("type", "")

    def is_empty(self) -> bool:
        """A row with no content beyond the notes column — to be skipped."""
        return not any(v for k, v in self.data.items() if k != NOTES_COLUMN)


@dataclass
class Reading:
    records: list[Record]
    column_map: dict[str, int]        # field name -> Excel column number
    foreign_columns: list[str]            # headers added by the user
    missing_columns: list[str]
    settings: dict[str, str]


# ------------------------------------------------------------- helpers --

def _cell_text(value) -> str:
    """Cell to string. Whole numbers without the „.0” tail.

    Dates are formatted as dd.mm.rrrr. Excel turns a pasted „12.11.2018” into a
    date value despite the column's text format, and then the bibliography got
    „2018-11-12 00:00:00”.
    """
    if value is None:
        return ""
    if isinstance(value, datetime.datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, datetime.date):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    if text.lower().startswith(("http", "www.")):
        return text          # we don't touch the address — every char matters
    # Typewriter apostrophe to typographic.
    if "'" in text:
        text = text.replace("'", "’")
    # Em dash to hyphen. The decision is about consistency of the whole listing:
    # the em dash gets here from the editor's auto-replace and from retyping
    # text, so one listing would have two different characters in the same role.
    # We unify silently — numeric ranges are caught by a separate rule and get
    # an en dash.
    if "—" in text:
        text = re.sub(r"\s*—\s*", " - ", text).strip()
    return text


def _column_has_content(ws, idx: int) -> bool:
    """Whether a column carries anything below the key row (a label or data).

    Tells a real user-added column (its own label in row 2, data below) from a
    blank spacer column: the spacer is skipped, not reported as foreign.
    """
    for nr in range(2, ws.max_row + 1):
        if _cell_text(ws.cell(row=nr, column=idx).value):
            return True
    return False


def read(path: str | Path) -> Reading:
    path = Path(path)
    if not path.exists():
        raise SheetError(t("reader.file_not_found", path=path))

    try:
        wb = load_workbook(path, data_only=True)
    except PermissionError as exc:                       # pragma: no cover
        raise SheetError(
            t("reader.open_in_excel", name=path.name)) from exc
    except (zipfile.BadZipFile, KeyError) as exc:
        # A 0-byte, truncated or random-byte file, or a non-xlsx archive: an .xlsx
        # is a zip, so openpyxl lets the zip layer's raw error through -- BadZipFile
        # („File is not a zip file") for a broken/empty file, KeyError for a valid
        # zip missing the xlsx parts. Caught NARROWLY, not `Exception`, so the
        # OldFormatError/SheetError raised further down (and openpyxl's own
        # InvalidFileException for a real, unsupported format) are not swallowed.
        raise SheetError(t("reader.corrupt_file", name=path.name)) from exc

    if DATA_SHEET not in wb.sheetnames:
        # An old-format sheet names its data card differently (the pre-rename
        # OLD_DATA_SHEET). Present -> the file IS ours, just an earlier format: fall
        # through to the version gate, which finds no current version stamp and
        # raises OldFormatError, so the server offers conversion -- the same routing
        # as before the card rename, when old and current sheets shared the data
        # card name. Neither card present -> genuinely not our sheet.
        if OLD_DATA_SHEET not in wb.sheetnames:
            raise SheetError(
                t("reader.no_data_sheet", sheet=DATA_SHEET))

    _check_version(wb, path)
    ws = wb[DATA_SHEET]
    _check_format_integrity(ws, path)

    # --- match columns by the technical key in row 1 ---
    # Row 1 holds kol.name (the stable identity); row 2 holds the label, for
    # display only. Keying the read on row 1 means localizing a label (2c) does
    # not touch reading. A column whose row-1 key is empty or unknown is the
    # user's own -- untouchable -- but only when it actually carries content;
    # a blank spacer column is skipped, not reported.
    mapping: dict[str, int] = {}
    foreign: list[str] = []
    for idx in range(1, ws.max_column + 1):
        key = _cell_text(ws.cell(row=1, column=idx).value)
        if key in COLUMNS_BY_NAME:
            mapping.setdefault(key, idx)
        elif _column_has_content(ws, idx):
            label = _cell_text(ws.cell(row=2, column=idx).value)
            foreign.append(label or t("reader.foreign_column",
                                      letter=get_column_letter(idx)))

    # Display path: names a column absent from the sheet, in the request language
    # (label_of reads the contextvar, default Polish).
    missing = [label_of(k.name) for k in COLUMNS if k.name not in mapping]

    # --- rows: data starts at row 3 (rows 1-2 are the two header rows) ---
    records: list[Record] = []
    for nr in range(3, ws.max_row + 1):
        data = {field_name: _cell_text(ws.cell(row=nr, column=col).value)
                for field_name, col in mapping.items()}
        # The cell holds the readable label („Książki · Rozdział…”), and the
        # rest of the program works with the technical name. Mapped here, once.
        if "type" in data:
            data["type"] = recognize_type(data["type"])
        record = Record(row=nr, data=data)
        if not record.is_empty():
            records.append(record)

    return Reading(records=records, column_map=mapping, foreign_columns=foreign,
                  missing_columns=missing,
                  settings=_read_settings(wb))


def _check_version(wb, path: Path) -> None:
    """Refuses to open a sheet of a different format version.

    At this stage of the work the format still changes and there is no backward
    compatibility. A silent misreading of data would be worse than an explicit
    refusal — the user should learn they have to move the data, not discover it
    after generating the bibliography.
    """
    version = None
    if LISTS_SHEET in wb.sheetnames:
        version = _cell_text(wb[LISTS_SHEET]["K2"].value) or None
    if version == SCHEMA_VERSION:
        return
    if version is None:
        raise OldFormatError(
            t("reader.old_format_no_stamp", name=path.name), found_version=None)
    raise OldFormatError(
        t("reader.old_format_version", name=path.name, version=version,
          schema_version=SCHEMA_VERSION), found_version=version)


def _check_format_integrity(ws, path: Path) -> None:
    """After the version gate, confirm row 1 really holds our technical keys.

    The version gate can be fooled by a stamp collision -- an older sheet that
    happens to carry the same version string (0.2 stamps „1.2” too). So we also
    check the format the file declares itself to be: in the two-header format
    row 1 holds keys („typ”), while a single-header 1.x sheet has LABELS there
    („Typ źródła”). If none of row 1 matches a known key, reading it would map no
    columns and yield zero records silently -- so we refuse loudly instead.

    This is format VALIDATION, not a fuzzy old-format detector: it asserts the
    file is the format it claims, and names the converter when it is not.
    """
    row1 = [_cell_text(ws.cell(row=1, column=idx).value)
            for idx in range(1, ws.max_column + 1)]
    if not any(value in COLUMNS_BY_NAME for value in row1):
        raise SheetError(
            t("reader.not_current_format", name=path.name))


def _read_settings(wb) -> dict[str, str]:
    if SETTINGS_SHEET not in wb.sheetnames:
        return {}
    ws = wb[SETTINGS_SHEET]
    out = {}
    # Row 1 is the card TITLE (a heading, not a key): skip it by POSITION, not by
    # matching the literal "Ustawienia". An English sheet titles the card
    # "Settings", so a literal match would let a phantom {"Settings": ""} key into
    # the settings dict; skipping row 1 outright is language-agnostic.
    for nr in range(2, ws.max_row + 1):
        key = _cell_text(ws.cell(row=nr, column=1).value)
        value = _cell_text(ws.cell(row=nr, column=2).value)
        if key:
            out[key] = value
    return out


# ----------------------------------------------------------------- authors --

@dataclass(frozen=True)
class Person:
    surname: str
    given_names: str

    @property
    def initials(self) -> tuple[str, ...]:
        """Initials from given names — also when the sheet already has initials.

        We split on everything that is not a letter, because sources give given
        names in three forms: „Jan Maria”, „C.L.” and „C. L.”. Splitting only on
        spaces would lose the second initial in „C.L.”.

        A two-part given name keeps the hyphen: „S.-J.”, not „S. J.”. Without
        this the surname's written form changes — it affects Chinese, Korean,
        French and German given names.
        """
        result: list[str] = []
        for hyphen, letter in re.findall(r"(-?)(\w)\w*", self.given_names):
            if hyphen and result:
                result[-1] += f"-{letter.upper()}"
            else:
                result.append(letter.upper())
        return tuple(result)


_PARTICLES = {"de", "del", "della", "von", "van", "der", "du", "da", "di",
             "le", "la", "ten", "ter", "dos", "das"}


# Languages in which the surname stands BEFORE the given name in a
# bibliographic description. It decides how to guess the form without a comma:
# „Czakon Wojciech” is, in Polish, the surname Czakon, while „John Smith” is, in
# English, the surname Smith.
SURNAME_FIRST_LANGUAGES = {"pl", "de", "cs", "sk", "ru", "uk", "hu"}


def split_people(raw: str, language: str = "pl") -> tuple[list[Person], list[str]]:
    """„Kowalski, Jan; Nowak, Anna Maria” → list of people plus list of caveats.

    The caveats do not block — they describe what looks like a writing mistake.
    """
    people: list[Person] = []
    notes: list[str] = []
    if not raw.strip():
        return people, notes

    surname_first = (language or "pl").lower() in SURNAME_FIRST_LANGUAGES
    fragments, split_notes = _split_into_people(raw)
    notes += split_notes

    for fragment in fragments:
        fragment = fragment.strip(" .,")
        if not fragment:
            continue
        if "," in fragment:
            surname, _, given_names = fragment.partition(",")
            people.append(Person(surname.strip(), given_names.strip()))
            continue

        # No comma. Before we start guessing, we check whether the case is not
        # obvious: if one side is all initials, the other is the surname and
        # there is nothing to warn about. Without this, „Smith A.” pasted from
        # a finished bibliography would get a note on every row.
        parts = fragment.split()
        if len(parts) == 1:
            people.append(Person(parts[0], ""))
            continue

        if all(_is_initial(c) for c in parts[1:]):
            surname, given_names = parts[0], " ".join(parts[1:])
            people.append(Person(surname, given_names))
            continue
        if all(_is_initial(c) for c in parts[:-1]):
            surname, given_names = parts[-1], " ".join(parts[:-1])
            people.append(Person(surname, given_names))
            continue

        # Both sides are full words — only here does guessing become necessary.
        if surname_first:
            surname, given_names = parts[0], " ".join(parts[1:])
        else:
            surname, given_names = parts[-1], " ".join(parts[:-1])
        people.append(Person(surname, given_names))
        notes.append(
            t("reader.person_no_comma", fragment=fragment, surname=surname,
              language=language or 'pl'))
    return people, notes


def _is_initial(part: str) -> bool:
    """Whether a part is an initial: „A.”, „A.K.”, „A”, „J.-P.”.

    The dot matters here. The old rule („up to three word characters”) took
    every short word for an initial, so „Jan”, „Ewa” and „Lee” passed as
    initials. There were two effects, both silent: „Kowalski Jan” split without
    a missing-comma warning, and „Lee Anna” gave the surname „Anna”. A single
    letter without a dot stays an initial, because that is how they are written
    in some listings.
    """
    return bool(re.fullmatch(r"\w|\w\.(?:-?\w\.?)*", part))


# Conjunctions with which real listings separate authors instead of a semicolon.
_CONJUNCTIONS = r"\s+(?:i|and|und|et|&)\s+"

# „Nazwisko I.” or „Nazwisko-Drugie I.J.” — surname, then initials only. Without
# this pattern „Campbell K., Jerzemowska M.” went to „Surname, Given name”
# pairing and got glued into one person.
_SURNAME_WITH_INITIALS = re.compile(
    # Surname up to three words — „dos Santos”, „van der Berg”, „Du Gay”.
    r"\s*[^\W\d_][\w’'-]*(?:\s+[^\W\d_][\w’'-]*){0,2}?"
    # Then initials only, up to four — „H.D.C.L.” is real — or a two-part
    # initial with a hyphen, „S.-J.”. The optional space after each initial dot
    # lets the SPACED English form („Barney J. B.”, „Porter M. E.”) match too,
    # not only the compact „J.B.” — without it a two-author comma list of spaced
    # initials fell through to the pairing branch and glued into one person.
    r"(?:\s+(?:[^\W\d_]\.\s*){1,4}|\s+[^\W\d_]\.(?:-[^\W\d_]\.)?)\s*")

# Boundary between the surname and the first initial in a comma-less form.
_SURNAME_BEFORE_INITIAL = re.compile(r"^\s*(.+?)\s+(?=[^\W\d_]\.)")

# Author-list abbreviation. „et all.” is not my typo but a real form found in a
# dissertation's listing — that is why the second „l” is optional.
_ET_AL = re.compile(
    r"[,;]?\s*(?:et\s*all?\.?|i\s+in\.?|i\s+inni|and\s+others|"
    r"u\.\s*a\.|\bet\s+alii)\s*\.?\s*$", re.I)


def _looks_like_given_names(part: str) -> bool:
    """Whether a part could be a given name or initials, not a surname.

    Used only to recognize the form „Nazwisko, Imię, Nazwisko, Imię”. The
    criterion is coarse by necessity — it decides pairing, not correctness, and
    every pairing ends in a warning anyway.
    """
    part = part.strip()
    if not part or any(ch.isdigit() for ch in part):
        return False
    if _is_initial(part):
        return True
    words = part.split()
    return len(words) <= 3 and all(s[:1].isupper() for s in words if s)


def _looks_like_surname_given(part: str) -> bool:
    """Whether a comma-token itself reads as „Surname GivenName(s)”.

    Used only to tell a two-person list written „Kowalski Jan, Nowak Anna”
    (each side its own surname followed by a given name) from the canonical
    single person „Smith, John” (a surname BEFORE the comma, given names after).
    The first word is taken for the surname; the REST must look like given
    names — so „van der Berg” (a particle where a given name would be) and
    „Ortega y Gasset” do not qualify, and such a comma pair stays one person.
    """
    words = part.split()
    return len(words) >= 2 and _looks_like_given_names(" ".join(words[1:]))


def _strip_et_al(raw: str) -> tuple[str, list[str]]:
    """Cuts off „et al.” and its variants from the end of the author list.

    An entry pasted from a source ends with an abbreviation, because that is
    how a reference looks in someone else's text. Without this, „Wald, Andreas;
    et al.” gave a third person with the surname „et” and the initial „A.”. The
    cut has to come with a warning, because a bibliographic listing names ALL
    authors — the abbreviation belongs to the in-text reference, not the
    description. The program has no way to recover the surnames someone left
    out, so it can only say so.
    """
    trimmed = re.sub(_ET_AL, "", raw).rstrip(" ,;")
    if trimmed == raw.rstrip(" ,;"):
        return raw, []
    return trimmed, [t("reader.person_et_al")]


def _split_into_people(raw: str) -> tuple[list[str], list[str]]:
    """Splits the input into individual people.

    The recommended format is a semicolon. But a listing pasted from a source
    looks different — „Kowalski, Jan, Nowak, Anna” or „Kowalski, Jan i Nowak,
    Anna” — and that gives one person with glued-together given names. So we
    recognize both of these ways and ALWAYS say how many people we recognized:
    guessing without saying so is what makes this error dangerous.
    """
    raw, notes = _strip_et_al(raw)
    if not raw.strip():
        return [], notes

    if ";" in raw:
        return [f for f in raw.split(";") if f.strip()], notes
    parts = [c for c in re.split(_CONJUNCTIONS, raw) if c.strip()]
    if len(parts) > 1:
        notes.append(
            t("reader.person_conjunction", raw=raw.strip(), count=len(parts)))

    result: list[str] = []
    for part in parts:
        tokens = [tok.strip() for tok in part.split(",")]

        # The form „Nazwisko I., Nazwisko I.J.” — dominant in Polish listings
        # and the first thing anyone pastes from a source. Each part is already
        # a full person, so pairing two at a time is an error here: „Campbell
        # K., Jerzemowska M., Najman K.” gave one person and came out as
        # „Campbell K. J. M. N. K.”. We recognize it by EACH part having a
        # surname and initials only — with a full given name the pattern will
        # not match and the pairing below takes over.
        if len(tokens) > 1 and all(_SURNAME_WITH_INITIALS.fullmatch(tok)
                                   for tok in tokens):
            # We add the comma ourselves, because without it we don't know how
            # many words belong to the surname: „Du Gay P.” came out as „Du G.
            # P.”. Since the pattern confirmed the shape, the boundary is the
            # first initial.
            people = [_SURNAME_BEFORE_INITIAL.sub(r"\1, ", tok, count=1).strip()
                      for tok in tokens]
            result += people
            # No warning. „Nazwisko I., Nazwisko I.” is the dominant form in
            # Polish listings and the first thing pasted from a source — so the
            # warning fired on most rows. Then one stops reading not that single
            # note but the whole notes column, and the ones that mark a real gap
            # get lost in it. We report only the parts that DEVIATE from the
            # pattern, below.
            continue

        # A list in „Nazwisko Inicjały” form, but with one part deviating from
        # the pattern — most often a missing dot after an initial or a full
        # given name inserted among abbreviated ones. We split, but report ONLY
        # that part, because it is the one at issue. A warning about the whole
        # list would describe the sheet, and a warning that fires everywhere is
        # worth as much as none.
        matching = [bool(_SURNAME_WITH_INITIALS.fullmatch(tok)) for tok in tokens]
        if len(tokens) > 2 and sum(matching) >= max(2, len(tokens) - 1):
            deviating = [tok for tok, ok in zip(tokens, matching) if not ok]
            result += [
                _SURNAME_BEFORE_INITIAL.sub(r"\1, ", tok, count=1).strip()
                if ok else tok
                for tok, ok in zip(tokens, matching)]
            notes.append(
                t("reader.person_mixed_pattern", part=part.strip(),
                  deviating=", ".join(f"„{d}”" for d in deviating)))
            continue

        if len(tokens) >= 4 and len(tokens) % 2 == 0 and all(
                _looks_like_given_names(tokens[i]) for i in range(1, len(tokens), 2)):
            pairs = [f"{tokens[i]}, {tokens[i + 1]}"
                     for i in range(0, len(tokens), 2)]
            result += pairs
            notes.append(
                t("reader.person_pairs", count=len(pairs), part=part.strip(),
                  pairs="; ".join(pairs)))
        elif len(tokens) > 2 or (
                len(tokens) == 2
                and all(_looks_like_surname_given(tok) for tok in tokens)):
            # Two full-name tokens that each read as „Surname Given” (e.g.
            # „Kowalski Jan, Nowak Anna”) are TWO people written without a
            # separating semicolon, but there is no clean way to pair them, so
            # we keep the fragment as one person and emit the same „cannot pair,
            # use a semicolon” caveat the 3+ branch does — never a silent merge.
            # The canonical „Smith, John” (surname, then a lone given name) has a
            # one-word first token, fails the shape test, and stays silent below.
            result.append(part)
            notes.append(
                t("reader.person_ambiguous", part=part.strip(),
                  count=len(tokens)))
        else:
            result.append(part)
    return result, notes


def surname_sort_key(surname: str) -> str:
    """Removes prefixes like „de”, „van” — they don't count in ordering."""
    parts = surname.replace("-", " ").split()
    while len(parts) > 1 and parts[0].casefold() in _PARTICLES:
        parts.pop(0)
    return " ".join(parts) if parts else surname


def build_key(record: Record) -> str:
    """Citation key from surname and year, when the user did not give one."""
    if record["key"]:
        return record["key"]
    people, _ = split_people(record["authors"] or record["editors"],
                             record.get("language", "pl"))
    base = (surname_sort_key(people[0].surname) if people
            else record["institution"] or record["title"])
    base = re.sub(r"[^\w]+", "", base.casefold())[:24] or "brak"
    return f"{base}{record['year'] or 'bd'}{record['suffix']}"
