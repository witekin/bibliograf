"""Excel sheet generator — creates the file to fill in.

Four sheets:
  Sources       — table to fill in, one row per entry
  Instructions  — what is mandatory for each type, with an example
  Settings      — style profile and output options
  Lists         — dictionaries for dropdown lists and the type/field matrix

A note on text format: the columns with pages, dates and the gazette reference
MUST be text. Without this Excel turns „105-130” into a date and „10.2” into a
number by itself and corrupts the data so that the user does not notice.
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .i18n import t
from .reader import (DATA_SHEET, LISTS_SHEET, INSTRUCTIONS_SHEET, SETTINGS_SHEET)
from .schema import (strip_em_dash, label_of, comment_of, example_of,
                      type_label, type_description, GROUPS, LANGUAGES,
                      COLUMNS, NOTES_COLUMN, YES_NO_KEYS, yes_no_values, TYPES,
                      SCHEMA_VERSION, full_label, types_in_order)

# Columns where Excel corrupts data by auto-conversion.
TEXT_FORMAT = {
    "key", "suffix", "year", "volume", "issue", "article_number", "pages",
    "publication_date", "conference_date", "access_date", "gazette",
    "standard_number", "edition", "doi",
}

# Column groups collapsed on open — rarely used and they take up width.
# Excel draws a bracket with a plus over the headers; expanding is one click.
# The comment author shown in Excel above their content.
COMMENT_AUTHOR = "Bibliograf"

COLLAPSIBLE_GROUPS = {"Conference", "Thesis", "Standard and database", "Legal acts"}

# The „field disabled” fill. It has to be clearly darker than white —
# F2F2F2 is practically invisible and does not fulfil its role.
GREY = "D9D9D9"
GREY_TEXT = "808080"
HEADER_TEXT = "1F1F1F"
# We set up the dropdown lists and greying for this many rows. Below this limit
# they simply are not there — and a dissertation bibliography easily exceeds
# three hundred entries, which looked like the lists had gone missing.
ROWS_TO_PREPARE = 1000

_thin = Side(style="thin", color="B0B0B0")
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)

# The must-have marker: a live checklist of what is still missing in THIS row.
# A conditional-formatting BORDER, never a fill. Measured in openpyxl: a
# FormulaRule(border=...) round-trips to a dxf with fill=None, so the marker cannot
# mask the validator's plain-fill red/amber -- the precedence trap that rules out
# a fill here (it bites CF-fill over plain-fill, not CF-border). A THIN dark-grey
# outline (not a single left edge, not a heavy line): reads as „a field to fill in"
# without shouting. Distinct from the two other states, which are both FILLS -- the
# validator's (FFC7CE / FFEB9C / FFF0F1 / FFFBEA) and the greying's light grey
# (D9D9D9); this being a thin dark border keeps it apart at a glance (border vs
# fill, dark vs light).
BAR_COLOR = "595959"
_bar_side = Side(style="thin", color=BAR_COLOR)
BAR_BORDER = Border(left=_bar_side, right=_bar_side,
                    top=_bar_side, bottom=_bar_side)


def _group_color(name: str) -> str:
    return dict(GROUPS).get(name, "D9D9D9")


def _header_comment(name: str, lang: str) -> Comment | None:
    """The row-2 header comment for a column, in `lang` -- or None when the
    column has no comment.

    Factored out of `_sources_sheet` so the relabel operation (relabel.py) can
    rebuild a header comment in a new language with the EXACT same construction a
    fresh sheet uses -- description + optional example line, em-dash canonicalized,
    height sized from the wrapped text. There is one place that decides what a
    header comment looks like, and it is here.
    """
    comment = comment_of(name, lang)
    if not comment:
        return None
    example = example_of(name, lang)
    content = comment + (
        f"\n\n{t('sheet.example_prefix', lang)}{example}" if example else "")
    # Height from the text length, not hard-coded: with a fixed 140, longer
    # descriptions were cut off and could not be read. Two spare lines for the
    # author name Excel adds at the top.
    import textwrap

    clean = strip_em_dash(content)
    lines = sum(max(1, len(textwrap.wrap(para, 46)))
                for para in clean.splitlines() or [""]) + 2
    return Comment(clean, COMMENT_AUTHOR,
                   height=min(360, 15 * lines + 10), width=320)


def _fields_by_type_for(profile: str) -> dict[str, set[str]]:
    """The (type -> active fields) matrix `create` derives from a profile.

    A union over all profiles (so data entered under one style stays usable after
    switching), minus the fields the CHOSEN profile rejects outright in
    „deliberately_omitted". Factored out of `create` unchanged so the relabel
    operation rebuilds the Listy matrix from the same source of truth.
    """
    from .profile import all_profile_fields, load
    fields_by_type = all_profile_fields()
    try:
        rejected = load(profile).get("deliberately_omitted", {})
    except Exception:
        rejected = {}
    for type_, fields in rejected.items():
        # The block also contains descriptive keys (e.g. „_uwaga") with a string
        # in the value -- without this guard `set(text)` would split it into
        # letters.
        if type_ in fields_by_type and isinstance(fields, (list, tuple, set)):
            fields_by_type[type_] = set(fields_by_type[type_]) - set(fields)
    return fields_by_type


def _read_interface_setting(wb, key: str, default: str | None = None) -> str | None:
    """A value from the Ustawienia card, read by its technical key in column A.

    A language-independent read: it matches the key (never a display literal),
    exactly the way the reader keys everything else. Absent card or absent key
    returns the default.
    """
    if SETTINGS_SHEET not in wb.sheetnames:
        return default
    ws = wb[SETTINGS_SHEET]
    for nr in range(1, ws.max_row + 1):
        if ws.cell(row=nr, column=1).value == key:
            value = ws.cell(row=nr, column=2).value
            return (str(value).strip() if value is not None else "") or default
    return default


def _write_interface_setting(wb, key: str, value: str) -> bool:
    """Set a value on the Ustawienia card by its technical key (col A → col B).
    Returns whether it wrote (False if the card or the key row is absent — no-op,
    never adds a row). Language-independent, like the read counterpart."""
    if SETTINGS_SHEET not in wb.sheetnames:
        return False
    ws = wb[SETTINGS_SHEET]
    for nr in range(1, ws.max_row + 1):
        if ws.cell(row=nr, column=1).value == key:
            ws.cell(row=nr, column=2).value = value
            return True
    return False


def _read_interface_lang(wb, default: str = "pl") -> str:
    """The sheet's own `interface_language`, read off the Ustawienia card by key.

    Absent card or absent key falls back to the default, so a pre-interface_language
    2.0 sheet still resolves to Polish -- the language every sheet built before 2c
    was in.
    """
    return _read_interface_setting(wb, "interface_language", default)


# ------------------------------------------------------------ Listy sheet --

def _required_flag(required: dict | None, type_name: str, field: str) -> str:
    """The requirement class of a (type, field) pair for the chosen profile.

    Column J of the (type, field) matrix, read by the must-have bar's COUNTIFS:
    „req" (unconditionally mandatory), „grp" (member of an „at least one of"
    group) or „" (applicable but optional). One classifier (`profile.required_fields`)
    fills this AND the Instrukcja card, so the sheet cannot say two things.
    """
    cls = (required or {}).get(type_name, {})
    if field in cls.get("unconditional", ()):
        return "req"
    if any(field in group for group in cls.get("groups", ())):
        return "grp"
    return ""


def _lists_sheet(wb: Workbook, fields_by_type: dict[str, set[str]],
                 section_names: list[str], lang: str,
                 required: dict | None = None):
    """Dictionaries for the dropdown lists and the matrix of (type, field) pairs.

    The matrix drives the greying: a conditional formula in the Zrodla sheet
    asks COUNTIFS whether a given type/field pair exists at all. The pairs come
    from the profile templates, not from a second hand-maintained list — a field
    should be active exactly when some profile uses it.

    Column J flags each pair's requirement class for the chosen profile („req" /
    „grp" / „"), a single extra column on the SAME matrix rather than a second
    matrix. The must-have bar's COUNTIFS reads it; greying ignores it. `required`
    omitted leaves every flag empty (no bar), so a caller that does not pass it
    degrades to greying-only, never to a wrong bar.
    """
    ws = wb.create_sheet(LISTS_SHEET)
    ws.sheet_state = "hidden"

    ws["A1"] = t("sheet.lists_types_header", lang)
    ws["A1"].font = Font(bold=True)
    for i, t_ in enumerate(types_in_order(), start=2):
        ws.cell(row=i, column=1, value=full_label(t_.name, lang))
        ws.cell(row=i, column=2, value=t_.name)

    ws["D1"] = t("sheet.lists_languages_header", lang)
    ws["D1"].font = Font(bold=True)
    for i, j in enumerate(LANGUAGES, start=2):
        ws.cell(row=i, column=4, value=j)

    ws["F1"] = t("sheet.lists_yesno_header", lang)
    ws["F1"].font = Font(bold=True)
    for i, v in enumerate(yes_no_values(lang), start=2):
        ws.cell(row=i, column=6, value=v)

    ws["M1"] = t("sheet.lists_sections_header", lang)
    ws["M1"].font = Font(bold=True)
    for i, name in enumerate(section_names, start=2):
        ws.cell(row=i, column=13, value=name)

    # Format version stamp — the reader checks it before reading the data. The K1
    # label is declarative chrome: it is read BY POSITION (K2), never by this text,
    # so englishizing it („wersja_schematu"->„schema_version") is safe and closes
    # the last Polish data identifier the sheet itself carried.
    ws["K1"] = "schema_version"
    ws["K1"].font = Font(bold=True)
    ws["K2"] = SCHEMA_VERSION

    ws["H1"], ws["I1"] = (t("sheet.lists_matrix_type_header", lang),
                          t("sheet.lists_matrix_field_header", lang))
    ws["H1"].font = ws["I1"].font = Font(bold=True)
    r = 2
    for t_ in TYPES:
        for p in sorted(fields_by_type.get(t_.name, set(t_.fields))):
            ws.cell(row=r, column=8, value=full_label(t_.name, lang))
            ws.cell(row=r, column=9, value=p)
            flag = _required_flag(required, t_.name, p)
            if flag:
                ws.cell(row=r, column=10, value=flag)
            r += 1
    return ws, len(TYPES), r - 1, len(section_names)


# ----------------------------------------------------------- karta Zrodla --

def _sources_sheet(wb: Workbook, type_count: int, last_pair_row: int,
                  section_count: int, lang: str, required: dict | None = None):
    ws = wb.active
    ws.title = DATA_SHEET

    # --- headers: two rows ---
    # Row 1 holds the technical keys (kol.name) -- the column's identity, stable
    # and language-independent. The reader keys reading on it, so a label can be
    # localized (2c) without breaking the read. It is machinery, not something to
    # fill in, so the whole row is hidden.
    # Row 2 holds the labels (kol.label): the visible header, colored by group,
    # carrying the description comments -- everything a person interacts with. It
    # looks exactly like the single header row did before the format split.
    for idx, kol in enumerate(COLUMNS, start=1):
        ws.cell(row=1, column=idx, value=kol.name)

        c = ws.cell(row=2, column=idx, value=label_of(kol.name, lang))
        c.font = Font(bold=True, size=10, color=HEADER_TEXT)
        c.fill = PatternFill("solid", fgColor=_group_color(kol.group))
        c.alignment = Alignment(horizontal="center", vertical="center",
                                wrap_text=True)
        c.border = BORDER
        ws.column_dimensions[get_column_letter(idx)].width = kol.width
        header_comment = _header_comment(kol.name, lang)
        if header_comment:
            c.comment = header_comment

    ws.row_dimensions[1].hidden = True
    ws.row_dimensions[2].height = 42
    # Frozen through the Autorzy column AND both header rows. At „D3”, while
    # scrolling right, one saw the key, type and language — that is, everything
    # except what a person recognizes a row by. At 150 entries that is a
    # guaranteed entry of data into the wrong row. E3 also keeps the label row
    # visible while scrolling down.
    ws.freeze_panes = "E3"

    # The autofilter is deliberately OMITTED. Its arrow in the header looks
    # identical to the validation dropdown but shows something else (values
    # already entered), so on an empty sheet it misleads — the user sees an
    # empty list and thinks the types did not load. Sorting and filtering can be
    # turned on by hand.

    # --- collapsible groups of rarely used columns ---
    # Excel draws a plus/minus bracket over the headers. Collapsing the four
    # rare groups shortens the table from 37 to 25 columns, without splitting
    # the base into separate sheets and without touching the data.
    # The outline level is set on EACH column separately, not via
    # column_dimensions.group(). The group() method merges the range into one
    # <col> definition and gives it a shared width — after expanding, all
    # columns of the group would have the width of the widest of them.
    # EXPANDED at start. Collapsed, they would hide fields one has to remember
    # for rare types — it is easy to miss that something is required when the
    # column is not visible at all. The bracket stays; collapsing is the user's
    # decision, when they know what they are not entering right now.
    for idx, kol in enumerate(COLUMNS, start=1):
        if kol.group in COLLAPSIBLE_GROUPS:
            ws.column_dimensions[get_column_letter(idx)].outlineLevel = 1

    # Klucz and Sufiks are COMPUTED and we never write them to the sheet -- the
    # columns stand empty and exist only so the computation can be overridden.
    # Hidden, not removed: when an override is needed they are revealed with one
    # click, without a format change. The cost: a duplicate key is signalled by
    # the validator with a color on exactly that cell, and in a hidden column
    # that is not visible -- the note's content stays in the „Uwagi walidacji"
    # column and on the page, so the information is not lost.
    for name in ("key", "suffix"):
        ws.column_dimensions[get_column_letter(_index_of(name))].hidden = True

    _rules(ws, type_count, last_pair_row, section_count, lang, required)
    return ws


def _rules(ws, type_count: int, last_pair_row: int,
            section_count: int, lang: str = "pl",
            required: dict | None = None) -> None:
    """Text format, dropdown lists, greying and the notes column.

    Split out from creating the sheet, because writing notes sets this up afresh
    on every save -- see `rebuild_rules`. `lang` picks the language of the
    dropdown prompts and error; it defaults to Polish so `rebuild_rules` (which
    rewrites an existing sheet on save) keeps producing Polish prompts until the
    relabel step (2c-b-ii) teaches it to read the sheet's own interface_language.
    """
    # --- text format where Excel corrupts data ---
    # Format on the COLUMN, not on a thousand cells separately. Giving a cell a
    # format creates it in the file, so an empty template carried fifteen
    # thousand cells existing only for the format (55 kB instead of 20 kB), and
    # each of them then burdened cleaning and saving. Along the way the
    # thousand-row limit disappears: until now rows 1002 and beyond had no text
    # format at all, so Excel reworked dates and years there as it saw fit.
    for idx, kol in enumerate(COLUMNS, start=1):
        if kol.name in TEXT_FORMAT:
            ws.column_dimensions[get_column_letter(idx)].number_format = "@"

    # --- dropdown lists ---
    col_type = get_column_letter(_index_of("type"))
    col_lang = get_column_letter(_index_of("language"))
    col_amend = get_column_letter(_index_of("as_amended"))
    col_section = get_column_letter(_index_of("section"))
    # Data starts at row 3 (rows 1-2 are the two header rows), so the prepared
    # range spans rows 3..ROWS_TO_PREPARE+2 -- still ROWS_TO_PREPARE data rows.
    last_row = ROWS_TO_PREPARE + 2

    validations = [
        (col_type, f"={LISTS_SHEET}!$A$2:$A${type_count + 1}",
         t("labels.type", lang), t("sheet.prompt_type", lang)),
        (col_lang, f"={LISTS_SHEET}!$D$2:$D${len(LANGUAGES) + 1}",
         t("labels.language", lang), t("sheet.prompt_lang", lang)),
        (col_amend, f"={LISTS_SHEET}!$F$2:$F${len(YES_NO_KEYS) + 1}",
         t("labels.as_amended", lang), t("sheet.prompt_amend", lang)),
        (col_section, f"={LISTS_SHEET}!$M$2:$M${section_count + 1}",
         t("labels.section", lang),
         t("sheet.prompt_section", lang)),
    ]
    for letter, formula, title, komunikat in validations:
        dv = DataValidation(type="list", formula1=formula, allow_blank=True,
                            showDropDown=False, showErrorMessage=True)
        dv.promptTitle, dv.prompt = title, komunikat
        dv.errorTitle = t("sheet.error_title", lang)
        dv.error = t("sheet.error_body", lang)
        ws.add_data_validation(dv)
        dv.add(f"{letter}3:{letter}{last_row}")

    # --- greying of fields irrelevant to the chosen type ---
    # One rule per column. Condition: a type is chosen, the cell is EMPTY, and
    # the (type, this field) pair does not appear in the matrix on the Listy
    # sheet.
    #
    # The empty-cell condition matters. Conditional formatting takes precedence
    # in Excel over a plain fill, so greying would mask the validation color.
    # And content entered in an unused field is exactly the case the validator
    # warns about — it should catch the eye, not disappear.
    # NOTE: in conditional formatting Excel takes the fill color from bgColor,
    # not from fgColor. PatternFill("solid", fgColor=...) gives an EMPTY fill
    # here — then only the font color works. Hence both colors.
    grey_fill = PatternFill(start_color=GREY, end_color=GREY, fill_type="solid")
    grey_font = Font(color=GREY_TEXT, size=10)
    range_type = f"{LISTS_SHEET}!$H$2:$H${last_pair_row}"
    range_field = f"{LISTS_SHEET}!$I$2:$I${last_pair_row}"

    for idx, kol in enumerate(COLUMNS, start=1):
        if kol.group == "Technical" or kol.name in ("type", "key"):
            continue
        letter = get_column_letter(idx)
        # The relative row anchor MUST equal the first row of the applied range
        # (now 3, since data starts at row 3). Excel reads the formula relative
        # to the top-left of the range; anchoring at 2 while the range starts at
        # 3 would grey every cell against its neighbour one row up.
        formula = (f'=AND(${col_type}3<>"",{letter}3="",'
                   f'COUNTIFS({range_type},${col_type}3,'
                   f'{range_field},"{kol.name}")=0)')
        ws.conditional_formatting.add(
            f"{letter}3:{letter}{last_row}",
            FormulaRule(formula=[formula], fill=grey_fill, font=grey_font,
                        stopIfTrue=False))

    # --- must-have left bar: what is still missing in THIS row ---
    # A live checklist, disjoint from greying by construction: greying fires when
    # the (type, field) pair is NOT in the matrix, the bar only where the pair IS
    # and its J flag marks it required. So the two never contend and correctness
    # comes from the formulas, not from CF priority (stopIfTrue stays False).
    #
    # A BORDER rule, never a fill (measured: the dxf carries fill=None, so it does
    # not mask the validator's plain-fill red/amber). One classifier feeds the J
    # flags AND the phrasing here, so bar and Instrukcja card cannot disagree.
    range_flag = f"{LISTS_SHEET}!$J$2:$J${last_pair_row}"
    unconditional_fields: set[str] = set()
    group_of: dict[str, list[str]] = {}
    for cls in (required or {}).values():
        unconditional_fields.update(cls.get("unconditional", ()))
        for group in cls.get("groups", ()):
            for member in group:
                # Siblings are consistent across types (guaranteed by the fail-loud
                # gate in profile.required_fields), so one assignment per member
                # holds for every type it groups under.
                group_of[member] = list(group)

    for idx, kol in enumerate(COLUMNS, start=1):
        if kol.group == "Technical" or kol.name in ("type", "key"):
            continue
        letter = get_column_letter(idx)
        # Unconditional: this cell empty while its (type, field) pair is flagged
        # „req" for the row's chosen type. Anchored at row 3 like greying.
        if kol.name in unconditional_fields:
            formula = (f'=AND(${col_type}3<>"",{letter}3="",'
                       f'COUNTIFS({range_type},${col_type}3,'
                       f'{range_field},"{kol.name}",{range_flag},"req")>0)')
            ws.conditional_formatting.add(
                f"{letter}3:{letter}{last_row}",
                FormulaRule(formula=[formula], border=BAR_BORDER,
                            stopIfTrue=False))
        # Group („at least one of"): the pair is flagged „grp" for the chosen type
        # AND every member of the group is empty in this row. „All empty" spans the
        # whole group, this column included, so filling ANY member clears the bar
        # on all of them at once -- mirrors validator._check_record's `any(...)`.
        if kol.name in group_of:
            empties = "".join(
                f',{get_column_letter(_index_of(m))}3=""' for m in group_of[kol.name])
            formula = (f'=AND(${col_type}3<>"",'
                       f'COUNTIFS({range_type},${col_type}3,'
                       f'{range_field},"{kol.name}",{range_flag},"grp")>0'
                       f'{empties})')
            ws.conditional_formatting.add(
                f"{letter}3:{letter}{last_row}",
                FormulaRule(formula=[formula], border=BAR_BORDER,
                            stopIfTrue=False))

    # --- validation notes column: highlighted, wrapped, read-only ---
    idx_uwag = _index_of(NOTES_COLUMN)
    lit_uwag = get_column_letter(idx_uwag)
    # Wrapping on the column too, for the same reason.
    ws.column_dimensions[lit_uwag].alignment = Alignment(wrap_text=True,
                                                         vertical="top")


def _required_for_sheet(wb) -> dict | None:
    """The requirement classes for the workbook's OWN profile, or None.

    Read off the Ustawienia card by key, exactly as `lang` is (`_read_interface_lang`),
    so the write-notes rebuild stays self-contained: it recreates the must-have bar
    from the same source `create` used, without the caller having to thread it in.
    A profile that will not load leaves it None -- the bar is dropped rather than
    drawn wrong, and the greying (which needs no profile) is unaffected.
    """
    from . import profile as profile_mod
    name = _read_interface_setting(wb, "profile")
    if not name:
        return None
    try:
        return profile_mod.required_fields(profile_mod.load(name))
    except profile_mod.ProfileError:
        return None


def rebuild_rules(wb, lang: str | None = None,
                  required: dict | None = None) -> bool:
    """Sets up the dropdown lists, greying and the must-have bar afresh.

    Necessary, because openpyxl, when rewriting a file previously saved by Excel,
    loses data validation and conditional formatting -- it reads them
    differently than its own output. Symptom: after a correction in Excel and
    saving the notes again, the sheet stayed without lists and without greying,
    with the header colors and comments untouched. Instead of counting on them
    surviving a read, we set them up every time. We take the entry counts from
    the Listy sheet, so as not to keep them in a second place.

    `lang` picks the language of the dropdown prompts and error text. Omitted, it
    is READ from the sheet's own `interface_language` (2c-b-ii): the write-notes
    path (validator.apply_notes) rebuilds these rules on every save, and before
    this it hard-defaulted to Polish -- so the first „sprawdź" after a relabel to
    English silently reverted the prompts to Polish. Reading the sheet's own
    language keeps them in the language the sheet was relabelled to. A Polish
    sheet reads „pl" and is byte-identical to the former hard default.

    `required` (the three requirement classes) drives the must-have bar. Omitted,
    it too is derived from the sheet's own profile -- so a bare `rebuild_rules(wb)`
    on save reconstructs the bar without the caller passing anything, and the bar
    survives every /check instead of vanishing on the first save.

    Returns False when the file has none of our sheets -- there is then nothing
    to recreate.
    """
    from openpyxl.formatting.formatting import ConditionalFormattingList
    from openpyxl.worksheet.datavalidation import DataValidationList

    if DATA_SHEET not in wb.sheetnames or LISTS_SHEET not in wb.sheetnames:
        return False
    ws, lists = wb[DATA_SHEET], wb[LISTS_SHEET]

    def count(column_idx: int) -> int:
        n = 0
        for w in range(2, lists.max_row + 2):
            if lists.cell(row=w, column=column_idx).value in (None, ""):
                break
            n += 1
        return n

    types_n, sections_n, pairs_n = count(1), count(13), count(8)
    if not types_n or not pairs_n:
        return False

    if lang is None:
        lang = _read_interface_lang(wb)
    if required is None:
        required = _required_for_sheet(wb)

    # We clear before setting up, so a repeat save does not multiply the rules.
    ws.conditional_formatting = ConditionalFormattingList()
    ws.data_validations = DataValidationList()
    _rules(ws, types_n, pairs_n + 1, sections_n, lang, required)
    return True


def relocalize_derived(wb, *, profile: str, mandatory_fields: dict | None,
                       alternative_fields: dict | None = None,
                       lang: str) -> None:
    """Rebuild the fully DERIVED chrome of an existing workbook in `lang`.

    Three parts of a sheet carry NO user data -- they are computed wholesale from
    the schema, the profile and the language: the hidden Listy dictionaries (type
    labels, yes/no values, the greying matrix), the Zrodla dropdown rules
    (prompts, error, greying, text format) and the Instrukcja card. The relabel
    operation regenerates them rather than editing them cell by cell, so there is
    exactly one place that knows how each is built -- this module -- and relabel
    cannot drift from `create`.

    Zrodla DATA rows and the Ustawienia user values are the CALLER's job and are
    NOT touched here. The two recreated sheets keep their original position in the
    workbook and the active sheet is preserved, so a relabelled file opens looking
    like the original but for its language.
    """
    from . import profile as profile_mod
    order = wb.sheetnames[:]
    active_title = wb.active.title
    fields_by_type = _fields_by_type_for(profile)
    section_names = profile_section_names(profile)
    required = profile_mod.required_fields(
        {"mandatory_fields": mandatory_fields or {},
         "alternative_fields": alternative_fields or {}})

    for name in (LISTS_SHEET, INSTRUCTIONS_SHEET):
        if name in wb.sheetnames:
            wb.remove(wb[name])
    _lists_sheet(wb, fields_by_type, section_names, lang, required)
    _instructions_sheet(wb, required, lang)
    # The dropdown rules read their entry counts from the freshly built Listy; the
    # explicit lang and required win over the sheet reads (the caller may not have
    # written interface_language/profile yet at this point).
    rebuild_rules(wb, lang, required)

    wb._sheets.sort(key=lambda ws: order.index(ws.title))
    wb.active = order.index(active_title)


def _index_of(name: str) -> int:
    for i, k in enumerate(COLUMNS, start=1):
        if k.name == name:
            return i
    raise KeyError(name)


# ------------------------------------------------------- karta Instrukcja --

def _instructions_sheet(wb: Workbook, required: dict | None, lang: str):
    ws = wb.create_sheet(INSTRUCTIONS_SHEET)
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 54
    ws.column_dimensions["C"].width = 62

    def header(text, row, size=13):
        c = ws.cell(row=row, column=1, value=strip_em_dash(text))
        c.font = Font(bold=True, size=size, color="00404A")
        return row + 1

    w = header(t("sheet.howto_title", lang), 1, 15)
    w += 1
    for line in [
        t("sheet.howto_1", lang),
        t("sheet.howto_2", lang),
        t("sheet.howto_3", lang),
        t("sheet.howto_4", lang),
        t("sheet.howto_5", lang),
        t("sheet.howto_6", lang),
        t("sheet.howto_7", lang),
    ]:
        ws.cell(row=w, column=1, value="•").alignment = Alignment(horizontal="right")
        c = ws.cell(row=w, column=2, value=strip_em_dash(line))
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=w, start_column=2, end_row=w, end_column=3)
        w += 1

    w += 1
    w = header(t("sheet.types_title", lang), w)
    for title, column_idx in ((t("sheet.types_col_type", lang), 1),
                              (t("sheet.types_col_required", lang), 2),
                              (t("sheet.types_col_rest", lang), 3)):
        c = ws.cell(row=w, column=column_idx, value=title)
        c.font = Font(bold=True, size=10)
        c.fill = PatternFill("solid", fgColor="D9E8EA")
        c.border = BORDER
    w += 1

    label = {k.name: label_of(k.name, lang) for k in COLUMNS}
    for t_ in types_in_order():
        # The SAME three requirement classes the must-have bar draws on, so the
        # card and the sheet agree. The „required" column lists the unconditional
        # fields and then each group as „at least one of: X, Y" -- previously it
        # read only `mandatory_fields`, so a grouped originator (report: authors OR
        # institution) showed as optional though the validator flags it. Grouped
        # fields drop out of „the rest" too.
        cls = (required or {}).get(t_.name, {})
        unconditional = cls.get("unconditional", [])
        groups = cls.get("groups", [])
        grouped = {p for group in groups for p in group}
        rest = [p for p in t_.fields
                if p not in unconditional and p not in grouped
                and p not in ("type", "section", "own_notes")]
        required_lines = (
            [", ".join(label.get(p, p) for p in unconditional)]
            if unconditional else [])
        required_lines += [
            t("sheet.at_least_one_of", lang,
              fields=", ".join(label.get(p, p) for p in group))
            for group in groups]
        values = [
            f"{type_label(t_.name, lang)}\n{type_description(t_.name, lang)}",
            "\n".join(required_lines) or "—",
            ", ".join(label.get(p, p) for p in rest) or "—",
        ]
        for col, value in enumerate(values, start=1):
            c = ws.cell(row=w, column=col, value=strip_em_dash(value))
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = BORDER
            if col == 1:
                c.font = Font(bold=True, size=10)
        ws.row_dimensions[w].height = 34
        w += 1
    return ws


# ------------------------------------------------------- karta Ustawienia --

def _settings_sheet(wb: Workbook, profile: str, lang: str):
    ws = wb.create_sheet(SETTINGS_SHEET)
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 66

    c = ws.cell(row=1, column=1, value=t("sheet.settings_title", lang))
    c.font = Font(bold=True, size=15, color="00404A")

    # interface_language: the language a request localizes the sheet and page to.
    # A plain settings key (reader._read_settings reads it by name, like profile),
    # defaulting to the sheet's build language -- Polish for every sheet built so
    # far. The handler raises the request's contextvar to this value; until the
    # English catalogue lands (2c-c) the only valid value is "pl".
    # section_title seeded EMPTY, not with a literal „Bibliografia": an empty
    # cell lets the OUTPUT heading come from the style (server resolves it as
    # sheet-setting -> profile.section_title -> „Bibliografia"). A literal here
    # masked the profile for good — every sheet, including an English one, got a
    # Polish heading. A user who wants a custom heading still types it here.
    rows = [
        ("profile", profile, t("sheet.settings_desc_profil", lang)),
        ("section_title", "",
         t("sheet.settings_desc_tytul", lang)),
        ("numbering", "",
         t("sheet.settings_desc_numeracja", lang)),
        ("interface_language", lang,
         t("sheet.settings_desc_jezyk", lang)),
    ]
    for i, (key, value, description) in enumerate(rows, start=3):
        k = ws.cell(row=i, column=1, value=key)
        k.font = Font(bold=True, size=10)
        k.fill = PatternFill("solid", fgColor="D9E8EA")
        k.border = BORDER
        v = ws.cell(row=i, column=2, value=value)
        v.border = BORDER
        v.fill = PatternFill("solid", fgColor="FFFDE7")
        o = ws.cell(row=i, column=3, value=strip_em_dash(description))
        o.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[i].height = 30
    return ws


def profile_section_names(profile_name: str) -> list[str]:
    """Readable names of the sections declared in the profile.

    A list for the „Sekcja — wyjątek” column. It comes from the profile, because
    the sections are part of it: OiK has three, Cite Them Right one.
    """
    from .profile import ProfileError, load
    try:
        sections = load(profile_name).get("sections", {})
    except ProfileError:
        return []
    names = sections.get("names", {})
    return [names.get(k, k) for k in sections.get("order", [])]


# ------------------------------------------------------------------ API --

def create(path: str | Path, *, profile: str = "sgh-oik-pl",
           mandatory_fields: dict | None = None,
           alternative_fields: dict | None = None,
           fields_by_type: dict[str, set[str]] | None = None,
           section_names: list[str] | None = None,
           lang: str = "pl") -> Path:
    """Creates a new, empty sheet ready to fill in.

    fields_by_type: which fields are active for which type. By default a union
    over all profiles — a union, not an intersection, so data entered under one
    style stays usable after switching to another.

    mandatory_fields / alternative_fields: the chosen profile's two requirement
    declarations. Together they drive the must-have left bar and the Instrukcja
    card, through the single classifier `profile.required_fields`. Passed
    explicitly (parallel to mandatory_fields), so the caller that already loaded
    the profile need not have it reloaded here; omitting alternative_fields leaves
    the „at least one of" groups unmarked rather than mislabelled.

    lang: the language of the sheet's own text (headers, dropdown prompts, the
    Instrukcja and Ustawienia cards). An EXPLICIT parameter, deliberately NOT the
    `current_lang` contextvar: convert.convert calls this while a request's
    context may be set to the OPEN sheet's language, and the new sheet must be
    built in its OWN language, not the converter caller's. It is also stamped
    into interface_language so the sheet remembers it. Defaults to Polish for the
    CLI and the tests, which never pass it.
    """
    from . import profile as profile_mod
    if fields_by_type is None:
        # A union over profiles minus the chosen style's explicit rejections; see
        # _fields_by_type_for. The sheet invited entering pages for an EU legal
        # act, although both SGH profiles state outright that the page is part of
        # the gazette reference there.
        fields_by_type = _fields_by_type_for(profile)
    if section_names is None:
        section_names = profile_section_names(profile)
    required = profile_mod.required_fields(
        {"mandatory_fields": mandatory_fields or {},
         "alternative_fields": alternative_fields or {}})

    path = Path(path)
    wb = Workbook()
    _, types_n, last_pair, sections_n = _lists_sheet(
        wb, fields_by_type, section_names, lang, required)
    # Lists is created as the second sheet, but Sources should be first.
    _sources_sheet(wb, types_n, last_pair, sections_n, lang, required)
    _instructions_sheet(wb, required, lang)
    _settings_sheet(wb, profile, lang)
    wb.move_sheet(DATA_SHEET, offset=-len(wb.sheetnames))
    wb.active = 0
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path
