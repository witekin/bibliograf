"""One-shot converter: an old single-header sheet (v1.x) -> the new two-header
format (2.0), losslessly, into a NEW file.

Why a converter at all: the reader (reader.py) keys reading on the technical key
in ROW 1 and refuses any sheet that is not the current format. A dissertation
already filled in under 0.2 (labels in row 1, data from row 2, stamp „1.2”)
would otherwise be stranded. This module moves it forward once.

Four principles, each measured, not assumed:

1. RAW COPY, never through reader.read(). The reader does not return the values
   of the user's own (foreign) columns -- it maps only known keys. A converter
   built on records would silently drop those columns. So we open the old
   workbook and copy EVERY column cell by cell, including the ones we do not
   recognize.

2. FAIL LOUD on a missing column OF OURS. If a schema column's label is absent
   from the old row 1 (a header the user renamed or deleted), that column's data
   is in danger -- we refuse with a full sentence rather than convert around it.

3. The old format is CONFIRMED, not guessed. An already-new sheet or a foreign
   file is refused: we convert an old sheet, and only an old sheet.

4. Output goes to a NEW file; the input is never touched. That also sidesteps
   the rotating .bak backup (save_safely keeps only two) that would evaporate an
   original after two writes.

The reader's own refusals point here (reader.py names step 2b); this is that
step. It is deliberately NOT wired into server.py -- it is a one-shot tool.
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from . import profile as profile_mod
from . import sheet as sheet_mod
from .i18n import t
# DATA_SHEET/SETTINGS_SHEET name the current EN cards -- used here only for the
# OUTPUT that sheet.create writes. The INPUT is an OLD sheet whose cards are Polish
# (0.2 titles them „Zrodla”, „Listy”, „Ustawienia”); its reads are pinned to those
# Polish names via OLD_DATA_SHEET/OLD_LISTS_SHEET/OLD_SETTINGS_SHEET. Without that
# split the converter would look for a „Sources” card in a real old sheet and
# refuse it as „no Sources card”. The OLD_* names live in reader (the one place
# that knows our card identity across format versions) because reader itself needs
# OLD_DATA_SHEET to recognize an old sheet and offer conversion.
from .reader import (DATA_SHEET, LISTS_SHEET, SETTINGS_SHEET, OLD_DATA_SHEET,
                     OLD_LISTS_SHEET, OLD_SETTINGS_SHEET, SheetError, _cell_text)
from .schema import COLUMNS, COLUMNS_BY_NAME, SCHEMA_VERSION, _norm, strip_em_dash

# The last format version BEFORE the data-identity englishization. A 2.0 sheet
# holds POLISH keys in row 1 („typ", „autorzy"); there is deliberately no
# 2.0->3.0 converter (see _require_old_format's dispatch). Named, not inlined,
# so the one refusal that guards against silent data corruption is unmistakable.
PRE_ENGLISH_VERSION = "2.0"

# Old single-header data starts at row 2; the new two-header format keeps it at
# row 3. Every copied row is shifted by this, and the shift is the whole
# difference in layout between the formats.
OLD_FIRST_DATA_ROW = 2
NEW_FIRST_DATA_ROW = 3
_ROW_SHIFT = NEW_FIRST_DATA_ROW - OLD_FIRST_DATA_ROW

# The old settings card keys everything in Polish; the current card keys it in
# English (englishization slice 5). The converter is the one place that bridges
# the two -- it READS the old Polish keys and WRITES the current English ones --
# so it pins the old key literals here, exactly as it pins the old card NAMES via
# OLD_SETTINGS_SHEET. OLD_SETTINGS_PROFILE_KEY selects the profile; the rest are
# restored onto the new card by their English key.
OLD_SETTINGS_PROFILE_KEY = "profil"
_OLD_TO_NEW_SETTINGS_KEYS = {
    "tytul_sekcji": "section_title",
    "numeracja": "numbering",
    # jezyk_interfejsu did not exist before 2c, so no old sheet carries it;
    # sheet.create writes the new sheet's own interface_language value.
}

# 0.2 knew no style-driven section title: every old sheet stored the literal
# „Bibliografia" in `tytul_sekcji` — its language default, and the only value it
# ever held. Copied verbatim into the new `section_title`, that default turned
# into a PERMANENT override that beat the profile, so a sheet converted and then
# composed under an English profile still got a Polish „Bibliografia" heading
# (UAT #13). We treat this one default as „no override" — the seed stays empty
# and the style rules the heading; a title the user actually customized is kept.
OLD_DEFAULT_SECTION_TITLE = "Bibliografia"


def _label_to_key() -> dict[str, str]:
    """Normalized old label -> technical key.

    The same normalization the 0.2 reader used to match a header: spaces, case
    and the kind of dash neutralized. The label here IDENTIFIES an old Polish
    sheet's header, so it is pinned to Polish -- an explicit t("labels."+name,
    "pl"), never the current_lang contextvar: converting an old (always Polish)
    sheet inside an English request must still recognize its Polish headers.
    _norm neutralizes the dash, so the em-dash "Sekcja — wyjątek" the file
    carries matches a 0.2 header "Sekcja - wyjątek" without stripping here.
    """
    return {_norm(t("labels." + col.name, "pl")): col.name for col in COLUMNS}


def _found_version(wb) -> str | None:
    """The format version stamped in the workbook, read from whichever Lists card
    it carries -- the current English „Lists" or the pre-rename Polish „Listy".

    Returns None when the file bears no stamp at all: a 0.2/1.x sheet from before
    format control, which IS the real conversion path. The dual lookup matters for
    the dispatch below: a 2.0 sheet may have either card name (its cards were
    renamed to English in a later slice while the stamp still read 2.0), and the
    2.0 refusal must fire on the STAMP regardless of which card names it wears.
    """
    for lists in (LISTS_SHEET, OLD_LISTS_SHEET):
        if lists in wb.sheetnames:
            value = _cell_text(wb[lists]["K2"].value) or None
            if value:
                return value
    return None


def _require_old_format(wb, path: Path):
    """Confirm the workbook is genuinely an old single-header sheet, and DISPATCH
    on its version stamp before any label matching.

    Raises SheetError on: an already-current (3.0) sheet, a 2.0 sheet (no
    2.0->3.0 converter -- refused loudly), no old-format data card, an
    already-new row 1, or a file whose row 1 carries nothing we recognize as our
    labels. Returns the old data worksheet and its row-1 values on success.
    """
    # --- version dispatch, BEFORE any label matching -------------------------
    # The label path further down matches a normalized old Polish LABEL in row 1.
    # A 2.0 sheet holds Polish KEYS in row 1 („typ", „autorzy", „rok"), and some
    # of those _norm-collide with the old Polish labels („rok" == „Rok",
    # „autorzy" == „Autorzy"). Fed to the label path, a 2.0 sheet would be taken
    # for a 1.x sheet and its row 2 (the labels) copied as data with a +1 shift --
    # silent corruption of exactly the kind this program refuses. So we dispatch on
    # the version stamp FIRST; only a stampless 1.x sheet reaches the label path.
    version = _found_version(wb)
    if version == SCHEMA_VERSION:
        raise SheetError(t("convert.already_current", name=path.name,
                           schema_version=SCHEMA_VERSION))
    if version == PRE_ENGLISH_VERSION:
        raise SheetError(t("convert.pre_english", name=path.name,
                           pre_english_version=PRE_ENGLISH_VERSION,
                           schema_version=SCHEMA_VERSION))

    # --- from here on: a stampless old (0.2 / 1.x) sheet, the label path -------
    if OLD_DATA_SHEET not in wb.sheetnames:
        raise SheetError(t("convert.no_old_data_sheet", name=path.name,
                           sheet=OLD_DATA_SHEET))

    ws = wb[OLD_DATA_SHEET]

    row1 = [_cell_text(ws.cell(row=1, column=idx).value)
            for idx in range(1, ws.max_column + 1)]

    # An already-new sheet has technical KEYS in row 1 („type”, „authors”); an
    # old one has LABELS („Typ źródła”, „Autorzy”). A key in row 1 means the
    # file is already the two-header format -- refuse, do not double-convert.
    # (Reached only for a stampless file: a stamped 3.0 or 2.0 sheet was already
    # dispatched above; this catches a 3.0-shaped sheet that lost its stamp.)
    if any(value in COLUMNS_BY_NAME for value in row1):
        raise SheetError(t("convert.already_new_keys", name=path.name,
                           schema_version=SCHEMA_VERSION))

    label_to_key = _label_to_key()
    if not any(_norm(value) in label_to_key for value in row1):
        raise SheetError(t("convert.not_our_sheet", name=path.name))

    return ws, row1


def _reject_merged_in_data(ws, path: Path) -> None:
    """Refuse a sheet with merged cells anywhere in the data area (row 2+).

    openpyxl in data_only mode returns a merged range's value only in its
    top-left cell and None everywhere else, so copying cell by cell would drop
    the other cells silently. There is no safe automatic conversion -- the user
    must unmerge first.
    """
    bad = [str(rng) for rng in ws.merged_cells.ranges if rng.max_row >= OLD_FIRST_DATA_ROW]
    if bad:
        raise SheetError(t("convert.merged_cells", name=path.name,
                           bad=", ".join(sorted(bad))))


def _column_has_data(ws, idx: int) -> bool:
    """Whether a column carries any value in the data area (rows 2+)."""
    for nr in range(OLD_FIRST_DATA_ROW, ws.max_row + 1):
        if ws.cell(row=nr, column=idx).value is not None:
            return True
    return False


def _map_columns(ws, row1: list[str]):
    """Split old columns into schema columns (key -> old index) and foreign ones.

    Foreign = a column whose header does not match any schema label. A column
    with neither a header nor data is a spacer and is skipped -- but a column
    that carries data under an EMPTY header is kept (as foreign, with a generated
    label), because dropping populated cells would be exactly the silent data
    loss this module exists to prevent. Physical order of the foreign columns is
    preserved.
    """
    label_to_key = _label_to_key()
    schema_col: dict[str, int] = {}
    foreign: list[tuple[int, str]] = []
    for idx, header in enumerate(row1, start=1):
        key = label_to_key.get(_norm(header))
        if key is not None:
            schema_col.setdefault(key, idx)          # first header of ours wins
        elif header:
            foreign.append((idx, header))
        elif _column_has_data(ws, idx):
            foreign.append((idx, t("reader.foreign_column",
                                   letter=get_column_letter(idx))))
    return schema_col, foreign


def _require_all_schema_columns(schema_col: dict[str, int]) -> None:
    """FAIL LOUD when any of our columns is missing from the old row 1."""
    # Names the missing headers as they stood in the old (always Polish) sheet,
    # so the message matches what the user sees there: explicit Polish, and
    # strip_em_dash so it is byte-identical to the former frozen col.label
    # ("Sekcja - wyjątek", not "Sekcja — wyjątek") were sekcja ever the one
    # missing. This is the same PL-pinned identification as _label_to_key above.
    missing = [strip_em_dash(t("labels." + col.name, "pl"))
               for col in COLUMNS if col.name not in schema_col]
    if missing:
        listed = ", ".join(f"„{label}”" for label in missing)
        raise SheetError(t("convert.missing_schema_columns", listed=listed))


def _read_old_settings(wb) -> tuple[str, dict[str, str]]:
    """Profile name and the other settings from the old settings card.

    The layout (key in column A, value in column B) is the same one sheet.create
    writes, so we read it back the same way. The profile decides the greying
    matrix of the new sheet, so preserving it keeps the scaffolding faithful.
    Reads the OLD (Polish) settings card, so it is pinned to OLD_SETTINGS_SHEET
    and to the old Polish key literals. The `others` returned are already keyed in
    the CURRENT English space (via _OLD_TO_NEW_SETTINGS_KEYS), so _apply_old_settings
    can match them straight onto the new English card. An old key we do not model
    is passed through unchanged and simply finds no matching row -- ignored, as a
    future setting must be.
    """
    profile_name = "sgh-oik-pl"
    others: dict[str, str] = {}
    if OLD_SETTINGS_SHEET not in wb.sheetnames:
        return profile_name, others
    ws = wb[OLD_SETTINGS_SHEET]
    for nr in range(1, ws.max_row + 1):
        key = _cell_text(ws.cell(row=nr, column=1).value)
        value = _cell_text(ws.cell(row=nr, column=2).value)
        if not key or key == OLD_SETTINGS_SHEET:
            continue
        if key == OLD_SETTINGS_PROFILE_KEY:
            # An old (0.2) card always names a profile the OLD way; translate it
            # to its post-L3 name so the converted sheet keeps the user's real
            # profile (and its greying) instead of silently falling back to the
            # default when the old name no longer loads.
            from .settings import RENAMED_PROFILES
            picked = value or profile_name
            profile_name = RENAMED_PROFILES.get(picked, picked)
        else:
            new_key = _OLD_TO_NEW_SETTINGS_KEYS.get(key, key)
            # UAT #13: 0.2's language default „Bibliografia" is not a real
            # override — dropping it lets the seed stay empty and the style rule.
            if new_key == "section_title" and value == OLD_DEFAULT_SECTION_TITLE:
                continue
            others[new_key] = value
    return profile_name, others


def _apply_old_settings(out_wb, profile_name: str, others: dict[str, str]) -> None:
    """Write the preserved settings back onto the NEW settings card.

    sheet.create already wrote the profile; here we restore the user's other
    values (section title, numbering) by key, so nothing set in the old sheet is
    lost. Unknown keys are ignored -- a future setting we do not model yet must
    not crash a conversion.

    Operates on the OUTPUT sheet.create wrote, so the card is SETTINGS_SHEET (the
    current English name). Row 1 is the card TITLE (per-language chrome, e.g.
    „Ustawienia"), not a key -- skipped by POSITION, the same language-independent
    skip reader._read_settings uses, rather than by matching the card name (which
    no longer equals the title now that the card name is English).
    """
    if SETTINGS_SHEET not in out_wb.sheetnames or not others:
        return
    ws = out_wb[SETTINGS_SHEET]
    by_key = {}
    for nr in range(2, ws.max_row + 1):
        key = _cell_text(ws.cell(row=nr, column=1).value)
        if key:
            by_key[key] = nr
    for key, value in others.items():
        nr = by_key.get(key)
        if nr is not None:
            ws.cell(row=nr, column=2).value = value


def _copy_column(src_ws, out_ws, old_idx: int, new_idx: int, last_row: int) -> None:
    """Copy one old column's data cells (rows 2..last_row) to a new column.

    Row shift only; the value is copied verbatim -- raw, unnormalized. Reading
    is the reader's job, and it normalizes on read exactly as 0.2 did on the
    original, so a raw copy makes the two reads agree.
    """
    for old_row in range(OLD_FIRST_DATA_ROW, last_row + 1):
        value = src_ws.cell(row=old_row, column=old_idx).value
        if value is not None:
            out_ws.cell(row=old_row + _ROW_SHIFT, column=new_idx).value = value


def convert(src_path: str | Path, out_path: str | Path | None = None, *,
            lang: str = "pl") -> Path:
    """Convert an old sheet to the new format, into a NEW file. Returns its path.

    Never overwrites the input. Refuses (SheetError) an already-new sheet, a
    foreign file, a missing schema column, or merged cells in the data area.

    lang: the language of the NEW sheet's own chrome, handed straight to
    sheet.create. An EXPLICIT parameter, not the current_lang contextvar: this
    runs inside a request whose context is set to the OPEN (old) sheet's
    language, and the converted file must be built in its chosen language, not
    the caller's context. Defaults to Polish, matching every current caller.
    """
    src = Path(src_path)
    if not src.exists():
        raise SheetError(t("reader.file_not_found", path=src))

    wb = load_workbook(src, data_only=True)
    src_ws, row1 = _require_old_format(wb, src)
    _reject_merged_in_data(src_ws, src)

    schema_col, foreign = _map_columns(src_ws, row1)
    _require_all_schema_columns(schema_col)

    profile_name, other_settings = _read_old_settings(wb)
    last_row = src_ws.max_row

    out = Path(out_path) if out_path else src.with_name(
        f"{src.stem}-{SCHEMA_VERSION}.xlsx")
    if out.resolve() == src.resolve():
        raise SheetError(t("convert.output_same_as_input"))
    if out.exists():
        raise SheetError(t("convert.output_exists", name=out.name))

    # Full scaffolding of the new format: two headers, hidden key row, dropdowns,
    # greying, freeze E3, version 2.0 stamp. Reuse the canonical machinery rather
    # than rebuild it, so the converted sheet is indistinguishable from a fresh
    # one. The chosen profile drives the greying matrix; pass its mandatory
    # fields for the Instrukcja card, as the sheet-building tests do.
    try:
        loaded = profile_mod.load(profile_name)
        mandatory = loaded.get("mandatory_fields")
        alternative = loaded.get("alternative_fields")
    except profile_mod.ProfileError:
        profile_name, mandatory, alternative = "sgh-oik-pl", None, None
    sheet_mod.create(out, profile=profile_name, mandatory_fields=mandatory,
                     alternative_fields=alternative, lang=lang)

    out_wb = load_workbook(out)
    out_ws = out_wb[DATA_SHEET]

    # Schema columns go to their canonical positions (COLUMNS order). The reader
    # keys on the technical key in row 1, so the old physical order is irrelevant
    # -- we lay them out canonically and the data follows the key.
    for new_idx, col in enumerate(COLUMNS, start=1):
        _copy_column(src_ws, out_ws, schema_col[col.name], new_idx, last_row)

    # Foreign columns are appended AFTER the schema block, keeping their relative
    # order. Row 1 stays empty (no key -> the reader treats it as foreign and
    # never touches it); row 2 carries the user's original header.
    base = len(COLUMNS)
    for offset, (old_idx, header) in enumerate(foreign, start=1):
        new_idx = base + offset
        out_ws.cell(row=2, column=new_idx).value = header
        _copy_column(src_ws, out_ws, old_idx, new_idx, last_row)

    _apply_old_settings(out_wb, profile_name, other_settings)
    out_wb.save(out)
    return out
