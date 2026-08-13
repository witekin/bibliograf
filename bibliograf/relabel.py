"""Relabel: change the language of an existing, filled two-header (2.0) sheet
from one language to another, losslessly, into a NEW file.

A sheet is created in one language (2c-c: the choice sits next to the profile on
the „nowy" form). This operation moves an ALREADY FILLED sheet to another
language after the fact -- the counterpart, for language, of what the converter
(convert.py) is for format. The two share their spine: key on ROW 1, touch only
what is ours, leave the user's own columns and data alone, write a NEW file and
never the input.

What changes, and what does not:

1. IDENTITY is untouched. Row 1 holds the technical keys; reading keys on it, so
   a label may move to any language without breaking the read. Row 1 and the
   format version stamp (2.0) stay exactly as they were -- this is a language
   change, not a format conversion.

2. CHROME moves to the target language. The row-2 labels and header comments of
   OUR columns, the whole Instrukcja card, the Listy dictionaries (type labels,
   yes/no values), the dropdown prompts and error text, and the Ustawienia
   descriptions all become the target language. The derived parts (Listy,
   Instrukcja, the dropdown rules) are rebuilt wholesale from the schema by
   sheet.relocalize_derived; the per-column labels/comments and the Ustawienia
   card are edited in place, because they sit among cells that must NOT move.

3. FOREIGN columns are the user's property and are skipped entirely -- their
   row-2 label is whatever the user typed and stays untouched, exactly as the
   converter treats them.

4. LANGUAGE-DEPENDENT DATA is re-spelled, not translated. Two cells hold a value
   drawn from one of our dropdowns and so are language-dependent: `typ` (the type
   label) and `ze_zm` (yes/no). They are recognized language-tolerantly (fork C)
   and rewritten as the SAME technical meaning spelled in the target language. A
   cell we cannot recognize is LEFT UNTOUCHED and reported (never corrupted).
   Everything else -- title, authors, year, pages -- is data with no language and
   is not touched.

5. Ustawienia is edited IN PLACE, and narrowly: only the column-C descriptions
   move to the target language, and the `interface_language` VALUE becomes the
   target language. The keys in column A (read by name) and the user values in
   column B (profile, section_title, numbering) are untouched -- including the card
   TITLE in A1, which is column A and stays as it was. Regenerating the card
   (create_sheet on an existing one makes „Ustawienia1") is exactly what we avoid.

6. rebuild_rules now reads the sheet's own interface_language, so the first
   „sprawdź" after a relabel keeps the prompts in the new language instead of
   silently reverting them to Polish (the former hard default).
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

from . import profile as profile_mod
from . import sheet as sheet_mod
from .i18n import available_languages, t
from .reader import DATA_SHEET, LISTS_SHEET, SETTINGS_SHEET, SheetError, _cell_text
from .schema import (COLUMNS, COLUMNS_BY_NAME, SCHEMA_VERSION, TYPES_BY_NAME,
                     full_label, is_affirmative, is_negative, label_of,
                     recognize_type, strip_em_dash, yes_no_values)

# Data starts at row 3 in the two-header format (rows 1-2 are the key and label
# rows). Same constant the reader and the sheet builder use.
FIRST_DATA_ROW = 3

# Ustawienia key -> the language-file description key sheet._settings_sheet wrote
# into column C. Only these keys' descriptions are relabelled; an unknown (future)
# key's description is left alone, because we have no translation for it.
_SETTINGS_DESC = {
    "profile": "sheet.settings_desc_profil",
    "section_title": "sheet.settings_desc_tytul",
    "numbering": "sheet.settings_desc_numeracja",
    "interface_language": "sheet.settings_desc_jezyk",
}


@dataclass
class RelabelResult:
    """The new file, plus the cells relabel could not recognize and left alone.

    `unrecognized` is a list of (field, row, value): a `typ` or `ze_zm` cell whose
    content matched no dropdown value in any shipped language. Fork C says leave
    it untouched and report it rather than guess -- the caller (a server offer, a
    test) decides how to surface it. Empty on a clean relabel.
    """
    path: Path
    unrecognized: list[tuple[str, int, str]] = field(default_factory=list)


def _settings_value(wb, key: str) -> str:
    """A value from the Ustawienia card, matched by its technical key in column A."""
    if SETTINGS_SHEET not in wb.sheetnames:
        return ""
    ws = wb[SETTINGS_SHEET]
    for nr in range(1, ws.max_row + 1):
        if _cell_text(ws.cell(row=nr, column=1).value) == key:
            return _cell_text(ws.cell(row=nr, column=2).value)
    return ""


def _map_schema_columns(ws) -> dict[str, int]:
    """Technical key (row 1) -> column index, for OUR columns only.

    A foreign column (empty or unknown row-1 key) is simply absent from the map;
    relabel never touches it. Mirrors reader._read's own row-1 keying.
    """
    schema_col: dict[str, int] = {}
    for idx in range(1, ws.max_column + 1):
        key = _cell_text(ws.cell(row=1, column=idx).value)
        if key in COLUMNS_BY_NAME:
            schema_col.setdefault(key, idx)          # first column of ours wins
    return schema_col


def _require_all_schema_columns(schema_col: dict[str, int],
                                source_lang: str) -> None:
    """FAIL LOUD when a schema column's KEY is missing from row 1.

    A 2.0 sheet carries the technical keys in row 1; a missing one means the row
    was hand-edited and a whole column of data is at risk. Names the missing
    columns by their label in the sheet's CURRENT language -- what the user sees
    now -- so the message points at a header they can find.
    """
    missing = [strip_em_dash(label_of(col.name, source_lang))
               for col in COLUMNS if col.name not in schema_col]
    if missing:
        listed = ", ".join(f"„{label}”" for label in missing)
        raise SheetError(t("relabel.missing_schema_keys", listed=listed))


def _relabel_headers(ws, schema_col: dict[str, int], lang: str) -> None:
    """Row-2 label and header comment of every OUR column, in `lang`.

    Only the visible label text and the comment change; the cell's fill, font,
    border and width are language-independent and stay as the original sheet set
    them. Foreign columns are not in schema_col, so they are never reached.
    """
    for name, idx in schema_col.items():
        cell = ws.cell(row=2, column=idx)
        cell.value = label_of(name, lang)
        comment = sheet_mod._header_comment(name, lang)
        if comment:
            cell.comment = comment


def _relabel_data(ws, schema_col: dict[str, int], lang: str
                  ) -> list[tuple[str, int, str]]:
    """Re-spell the two language-dependent data columns (`typ`, `ze_zm`) in `lang`.

    Recognition is language-tolerant (fork C): a cell written in ANY shipped
    language is understood and rewritten as the same technical meaning spelled in
    `lang`. An empty cell is skipped; a non-empty cell we cannot classify is LEFT
    UNTOUCHED and returned in the report -- relabel never turns an unknown value
    into a wrong one. All other columns are pure data and are not touched.
    """
    unrecognized: list[tuple[str, int, str]] = []
    typ_idx = schema_col.get("type")
    zezm_idx = schema_col.get("as_amended")
    no_value, yes_value = yes_no_values(lang)
    for row in range(FIRST_DATA_ROW, ws.max_row + 1):
        if typ_idx is not None:
            cell = ws.cell(row=row, column=typ_idx)
            raw = _cell_text(cell.value)
            if raw:
                technical = recognize_type(raw)
                if technical in TYPES_BY_NAME:
                    cell.value = full_label(technical, lang)
                else:
                    unrecognized.append(("type", row, raw))
        if zezm_idx is not None:
            cell = ws.cell(row=row, column=zezm_idx)
            raw = _cell_text(cell.value)
            if raw:
                if is_affirmative(raw):
                    cell.value = yes_value
                elif is_negative(raw):
                    cell.value = no_value
                else:
                    unrecognized.append(("as_amended", row, raw))
    return unrecognized


def _relabel_settings(wb, lang: str) -> None:
    """Edit the Ustawienia card in place: the card TITLE (A1), the column-C
    descriptions, and the `interface_language` value all move to `lang`.

    Narrow on purpose. Column A keys (rows 2+, read by name) and column B user
    values (profile / section_title / numbering) are untouched. A1 is the card
    heading, not a key -- the reader now skips it by position -- so translating it
    is safe and keeps a relabelled EN sheet's title identical to a freshly built
    one ("Settings"). Only the `interface_language` cell in column B is rewritten,
    because it is a language marker, not user data.
    """
    if SETTINGS_SHEET not in wb.sheetnames:
        return
    ws = wb[SETTINGS_SHEET]
    ws.cell(row=1, column=1).value = t("sheet.settings_title", lang)
    for nr in range(1, ws.max_row + 1):
        key = _cell_text(ws.cell(row=nr, column=1).value)
        if key == "interface_language":
            ws.cell(row=nr, column=2).value = lang
        desc_key = _SETTINGS_DESC.get(key)
        if desc_key:
            ws.cell(row=nr, column=3).value = strip_em_dash(t(desc_key, lang))


class OutputExistsError(SheetError):
    """The relabel target ``<stem>-<lang>.xlsx`` already exists. A SUBCLASS of
    SheetError on purpose (every ``except SheetError`` keeps catching it), so a
    caller that wants to OFFER switching to the existing translation can catch
    this narrower type instead of matching on message text — the same reasoning
    as `reader.OldFormatError`. ``path`` carries the existing file so the caller
    can link to it; a genuine re-translation still requires removing it first.
    """

    def __init__(self, path: Path):
        super().__init__(t("relabel.output_exists", name=path.name))
        self.path = path


def relabel(src_path: str | Path, target_lang: str,
            out_path: str | Path | None = None) -> RelabelResult:
    """Relabel a filled 2.0 sheet to `target_lang`, into a NEW file.

    Never overwrites the input. Refuses (SheetError) a non-2.0 file, an unknown
    target language, a sheet already in the target language, a missing schema
    key, or an existing output file. Returns a RelabelResult with the new path and
    any unrecognized `typ`/`ze_zm` cells that were left untouched.
    """
    if target_lang not in available_languages():
        raise SheetError(t("relabel.unknown_language", target_lang=target_lang,
                           available=", ".join(available_languages())))

    src = Path(src_path)
    if not src.exists():
        raise SheetError(t("reader.file_not_found", path=src))

    wb = load_workbook(src)          # data_only=False: keep literals editable
    if DATA_SHEET not in wb.sheetnames:
        raise SheetError(t("relabel.no_data_sheet", name=src.name,
                           sheet=DATA_SHEET))

    version = None
    if LISTS_SHEET in wb.sheetnames:
        version = _cell_text(wb[LISTS_SHEET]["K2"].value) or None
    if version != SCHEMA_VERSION:
        raise SheetError(t("relabel.wrong_format",
                           schema_version=SCHEMA_VERSION, name=src.name,
                           version=version or t("relabel.no_stamp")))

    source_lang = _settings_value(wb, "interface_language") or "pl"
    if source_lang == target_lang:
        raise SheetError(t("relabel.already_in_language", name=src.name,
                           target_lang=target_lang))

    ws = wb[DATA_SHEET]
    schema_col = _map_schema_columns(ws)
    _require_all_schema_columns(schema_col, source_lang)

    out = Path(out_path) if out_path else src.with_name(
        f"{src.stem}-{target_lang}.xlsx")
    if out.resolve() == src.resolve():
        raise SheetError(t("relabel.output_same_as_input"))
    if out.exists():
        raise OutputExistsError(out)

    profile_name = _settings_value(wb, "profile") or "sgh-oik-pl"
    # A sheet written before the L3 rename names its profile the old way; map it
    # so the rebuilt greying matrix uses the correct (renamed) profile.
    from .settings import RENAMED_PROFILES
    profile_name = RENAMED_PROFILES.get(profile_name, profile_name)
    try:
        loaded = profile_mod.load(profile_name)
        mandatory = loaded.get("mandatory_fields")
        alternative = loaded.get("alternative_fields")
    except profile_mod.ProfileError:
        profile_name, mandatory, alternative = "sgh-oik-pl", None, None

    # 1) OUR columns' labels + comments (row 2), in the target language.
    _relabel_headers(ws, schema_col, target_lang)
    # 2) The two language-dependent data columns, re-spelled (fork C).
    unrecognized = _relabel_data(ws, schema_col, target_lang)
    # 3) Ustawienia in place: descriptions + jezyk_interfejsu value.
    _relabel_settings(wb, target_lang)
    # 4) The derived chrome (Listy, Instrukcja, dropdown rules) rebuilt wholesale.
    sheet_mod.relocalize_derived(wb, profile=profile_name,
                                 mandatory_fields=mandatory,
                                 alternative_fields=alternative, lang=target_lang)

    wb.save(out)
    return RelabelResult(path=out, unrecognized=unrecognized)
