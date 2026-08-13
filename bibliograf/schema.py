"""Sheet schema — the single source of truth about columns and source types.

Every other layer refers here: the sheet generator, the reader, the validator
and the formatter. Adding a column or a source type starts HERE.

Split of responsibilities:
  schema.py   — which fields EXIST and which are MEANINGFUL for a given type
  profil JSON — which of them are MANDATORY in a given style and how to compose

This split is deliberate: "an article has a journal" is a fact of reality,
while "the journal is mandatory and goes in italics" is a fact of the style.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from .i18n import t, available_languages

# ---------------------------------------------------------------- columns --


def strip_em_dash(text: str) -> str:
    """Em dash (—) to hyphen. One rule for the whole tool.

    Normalization on cell read covers user data, but not what the program
    itself writes into the sheet — and column descriptions, instruction text
    and validator messages are also prose visible in the same file. Without
    this one sheet had two different characters in the same role.

    Applied in the description constructor so it also covers every description
    added later — otherwise the problem returns with the next column.
    """
    return re.sub(r"\s*—\s*", " - ", text or "").strip() or (text or "")


def label_of(name: str, lang: str | None = None) -> str:
    """A column's header label, resolved AT USE in the given (or current) language.

    Replaces the frozen ``Column.label``. ``strip_em_dash`` is MANDATORY, not
    cosmetic: the language file carries the canonical em-dash form
    (``labels.sekcja`` == "Sekcja — wyjątek"), while the old frozen label had the
    em dash already turned into a hyphen by ``Column.__post_init__``. Resolving
    without stripping would put the em dash back and break byte-identity against
    every sheet built so far -- ``sekcja`` is the one label where it shows.

    ``lang`` omitted means "the current unit of work's language" (the
    ``current_lang`` contextvar, default Polish), which is what the display-path
    consumers running inside a request pass. Sheet building hands an explicit
    ``lang=`` down from ``sheet.create`` so it is not swayed by a request's
    context; conversion, which reads a label to IDENTIFY an old Polish sheet,
    pins ``"pl"`` directly (see convert.py) rather than calling this at all.
    """
    return strip_em_dash(t("labels." + name, lang))


def comment_of(name: str, lang: str | None = None) -> str:
    """A column's header comment / Instrukcja prose, resolved AT USE in the given
    (or current) language. Replaces the frozen ``Column.description``.

    ``strip_em_dash`` MIRRORS the old ``Column.__post_init__``, which stripped the
    description (and the label) but never the example. It is not cosmetic here:
    twelve ``comments.*`` values carry an em dash, so the strip is what turned
    "... — ..." into "... - ..." in the frozen value. Keeping it makes ``comment_of``
    a byte-identical drop-in for that value INDEPENDENTLY of any consumer. The one
    live consumer (sheet.py, the header comment) re-strips the joined content
    afterwards, so a missing strip here would be masked today -- but the guarantee
    belongs at the VALUE, not leaning on a downstream re-strip, exactly like
    ``label_of`` and ``type_description``. (With the strip in place the operations
    are old ``strip`` + sheet's ``strip`` == new ``strip`` + sheet's ``strip``:
    identical by construction, not by coincidence of the content.)

    ``lang`` omitted means the ``current_lang`` contextvar (default Polish); the
    display consumer inside a request passes nothing, sheet building hands an
    explicit ``lang=`` down from ``sheet.create``.
    """
    return strip_em_dash(t("comments." + name, lang))


def example_of(name: str, lang: str | None = None) -> str:
    """A column's example line (the "Przykład: ..." part of the comment), resolved
    AT USE. Replaces the frozen ``Column.example``.

    NO ``strip_em_dash`` -- deliberately, and this is the difference from
    ``comment_of``: the old ``Column.__post_init__`` stripped ``description`` but
    left ``example`` untouched, and no ``examples.*`` value carries an em dash, so
    a strip would be both a departure from the old value and a no-op. Mirroring the
    constructor exactly keeps the value byte-identical.
    """
    return t("examples." + name, lang)


@dataclass(frozen=True)
class Column:
    name: str          # technical key, used in profile templates
    group: str          # for visual grouping of columns
    width: int
    # A column is now just its technical name, its group and its width -- its
    # identity and its layout, both language-independent. The three pieces of
    # user-facing prose (the row-2 label, the header comment, the example line)
    # are NO LONGER frozen here: they resolve at use through label_of() /
    # comment_of() / example_of(). See the extinguished properties below.

    @property
    def label(self):
        """Extinguished in 2c-b-i. A column label used to be frozen onto the
        dataclass at import time -- resolved once, in the module's load-time
        language, which pinned Polish for good. The label now resolves at USE,
        in the current or an explicit language, through ``label_of(name, lang)``.

        This property survives only to make any remaining ``.label`` read a LOUD
        error rather than a silent stale-Polish value: it forces every consumer
        to be migrated to ``label_of`` (display, via the request language) or to
        an explicit ``t("labels."+name, "pl")`` (identification of an old sheet,
        always Polish -- see convert.py). Removing the field outright would raise
        the same error less legibly.
        """
        raise AttributeError(
            f"Column.label is extinguished (2c-b-i): resolve the label at use "
            f"with schema.label_of({self.name!r}, lang) -- do not read it off "
            f"the frozen dataclass.")

    @property
    def description(self):
        """Extinguished (last frozen tier of late-binding). The column's header
        comment / Instrukcja prose used to be frozen onto the dataclass at import
        time (the constructor called ``t("comments."+name)``, resolved once in the
        module's load-time language, which pinned Polish). It now resolves at USE
        through ``comment_of(name, lang)`` -- display, via the request or an
        explicit language.

        Like ``Column.label``, the property survives only to turn any remaining
        ``.description`` read into a LOUD error rather than a silent stale-Polish
        value.
        """
        raise AttributeError(
            f"Column.description is extinguished: resolve the comment at use with "
            f"schema.comment_of({self.name!r}, lang) -- do not read it off the "
            f"frozen dataclass.")

    @property
    def example(self):
        """Extinguished, exactly like ``Column.description``. The example line was
        frozen at import (constructor ``t("examples."+name)``); it now resolves at
        USE through ``example_of(name, lang)``. Property survives to make a stray
        read a LOUD error, not a silent stale-Polish value."""
        raise AttributeError(
            f"Column.example is extinguished: resolve the example at use with "
            f"schema.example_of({self.name!r}, lang) -- do not read it off the "
            f"frozen dataclass.")


GROUPS = [
    ("Identification", "9BC2E6"),
    ("Authorship", "A9D08E"),
    ("Titles", "FFE699"),
    ("Journal", "F8CBAD"),
    ("Edition", "D9D9D9"),
    ("Conference", "D9D9D9"),
    ("Thesis", "D9D9D9"),
    ("Standard and database", "D9D9D9"),
    ("Access", "C9C9FF"),
    ("Legal acts", "E2A8A8"),
    ("Technical", "F2F2F2"),
]


# A Column now carries only name/group/width. Its label, header comment and
# example line are late-bound (label_of/comment_of/example_of) -- they are NOT
# passed here, so NOTHING in this list resolves through t() at import any more.
# The startup guard at the foot of this module is what re-anchors the fail-loud
# check that the constructors used to give.
COLUMNS: list[Column] = [
    # --- identification ---
    # Deliberately narrow: in most cases the program fills it, so it should not
    # take up space. Not hidden, because the validator colors this cell on a
    # duplicate key — in a hidden column the mark would be invisible.
    Column("key", "Identification", 6),
    Column("type", "Identification", 34),
    Column("language", "Identification", 8),

    # --- authorship ---
    Column("authors", "Authorship", 34),
    Column("editors", "Authorship", 30),
    Column("institution", "Authorship", 28),
    Column("translator", "Authorship", 22),

    # --- titles ---
    Column("year", "Titles", 7),
    Column("suffix", "Titles", 8),
    Column("original_year", "Titles", 12),
    Column("title", "Titles", 46),
    Column("subtitle", "Titles", 30),
    Column("container_title", "Titles", 40),

    # --- journal ---
    Column("journal", "Journal", 32),
    Column("volume", "Journal", 8),
    Column("issue", "Journal", 8),
    Column("article_number", "Journal", 12),
    Column("pages", "Journal", 14),
    Column("status", "Journal", 16),
    Column("publication_date", "Journal", 14),

    # --- edition ---
    Column("edition", "Edition", 10),
    Column("publisher", "Edition", 30),
    Column("place", "Edition", 18),
    Column("series", "Edition", 28),

    # --- conference ---
    Column("conference", "Conference", 36),
    Column("conference_place", "Conference", 20),
    Column("conference_date", "Conference", 18),

    # --- thesis ---
    Column("thesis_type", "Thesis", 20),
    Column("awarding_institution", "Thesis", 30),

    # --- standard and database ---
    Column("standard_number", "Standard and database", 22),
    Column("repository", "Standard and database", 22),

    # --- access ---
    Column("doi", "Access", 30),
    Column("url", "Access", 40),
    Column("access_date", "Access", 14),

    # --- legal acts ---
    Column("gazette", "Legal acts", 34),
    Column("as_amended", "Legal acts", 12),

    # --- technical ---
    Column("section", "Technical", 18),
    Column("own_notes", "Technical", 30),
    Column("validation_notes", "Technical", 52),
]

COLUMNS_BY_NAME = {k.name: k for k in COLUMNS}
NOTES_COLUMN = "validation_notes"
PROGRAM_ONLY_COLUMNS = {NOTES_COLUMN}


# ------------------------------------------------------------ source types --


@dataclass(frozen=True)
class SourceType:
    name: str          # technical key -- the type's identity, language-independent
    fields: tuple[str, ...] = field(default_factory=tuple)

    @property
    def label(self):
        """Extinguished in 2c-c step 0, exactly like ``Column.label``. A type's
        display label used to be frozen onto the dataclass at import time --
        resolved once, in the module's load-time language, which pinned Polish.
        It now resolves at USE through ``type_label(name, lang)`` (display, via
        the request language) or ``t("types."+name, "pl")`` (identification of an
        old sheet's cell -- always Polish, see ``recognize_type``).

        The property survives only to turn any remaining ``.label`` read into a
        LOUD error rather than a silent stale-Polish value.
        """
        raise AttributeError(
            f"SourceType.label is extinguished (2c-c): resolve at use with "
            f"schema.type_label({self.name!r}, lang) for display, or "
            f"t('types.'+{self.name!r}, 'pl') for identifying an old sheet.")

    @property
    def description(self):
        """Extinguished in 2c-c step 0. Resolve at use with
        ``type_description(name, lang)`` -- the Instrukcja card is the only
        consumer, and it runs with the sheet's build language."""
        raise AttributeError(
            f"SourceType.description is extinguished (2c-c): resolve at use with "
            f"schema.type_description({self.name!r}, lang).")


_COMMON = ("key", "type", "language", "year", "suffix", "title",
            "section", "own_notes")

# DOI deliberately does NOT go into the network set. DOIs are assigned to
# articles, chapters, papers and datasets — not newspapers, blogs, pages,
# standards or legal acts. Where it makes sense, it is added explicitly.
_WEB = ("url", "access_date")


def type_label(name: str, lang: str | None = None) -> str:
    """A source type's display label, resolved AT USE in the given (or current)
    language. Replaces the frozen ``SourceType.label``.

    ``strip_em_dash`` mirrors what the old ``SourceType.__post_init__`` applied,
    so the value is byte-identical to the former frozen label (the ``types``
    section carries no em dash today, so it is a no-op in practice, but keeping
    it makes the guarantee hold if a label ever gains one). ``lang`` omitted
    means the ``current_lang`` contextvar (default Polish); display consumers
    inside a request pass nothing, sheet building hands an explicit ``lang=``
    down, and identification of an old sheet pins ``"pl"``.
    """
    return strip_em_dash(t("types." + name, lang))


def type_description(name: str, lang: str | None = None) -> str:
    """A source type's one-line description for the Instrukcja card, resolved AT
    USE. Replaces the frozen ``SourceType.description``; ``strip_em_dash`` mirrors
    the old ``__post_init__`` (the ``descriptions`` section DOES carry em dashes,
    so this is not a no-op -- it is what keeps the card byte-identical)."""
    return strip_em_dash(t("descriptions." + name, lang))


def _st(name, *fields):
    return SourceType(name, tuple(dict.fromkeys(_COMMON + fields)))


# Labels and descriptions are NO LONGER frozen here: they resolve at use through
# type_label()/type_description(). A type is now just its technical name and its
# meaningful fields -- its identity and its structure, both language-independent.
TYPES: list[SourceType] = [
    _st("book",
       "authors", "institution", "subtitle", "edition", "publisher", "place",
       "translator", "volume", "series", "original_year", *_WEB),

    _st("edited_book",
       "editors", "subtitle", "edition", "publisher", "place",
       "volume", "series", *_WEB),

    _st("chapter",
       "authors", "institution", "editors", "container_title", "edition",
       "publisher", "place", "pages", "translator", "series", "doi", *_WEB),

    _st("article",
       "authors", "institution", "journal", "volume", "issue", "article_number",
       "pages", "status", "doi", *_WEB),

    _st("newspaper_article",
       "authors", "institution", "journal", "publication_date", "pages", *_WEB),

    _st("conference_paper",
       "authors", "institution", "conference", "conference_place",
       "conference_date", "publisher", "place", "pages", "doi", *_WEB),

    _st("report",
       "institution", "authors", "series", "publisher", "place", "doi", *_WEB),

    _st("working_paper",
       "authors", "institution", "series", "status", "doi", *_WEB),

    _st("thesis",
       "authors", "thesis_type", "awarding_institution", "place", *_WEB),

    _st("standard",
       "institution", "standard_number", "publisher", "place", *_WEB),

    _st("webpage",
       "institution", "authors", *_WEB),

    _st("blog",
       "authors", "institution", "journal", "publication_date", *_WEB),

    _st("database",
       "institution", "repository", *_WEB),

    _st("dataset",
       "institution", "repository", "doi", *_WEB),

    _st("encyclopedia",
       "authors", "institution", "editors", "container_title", "edition",
       "publisher", "place", "pages", "doi", *_WEB),

    _st("software",
       "authors", "institution", "edition", *_WEB),

    _st("legal_act_pl",
       "gazette", "as_amended"),

    _st("legal_act_eu",
       "gazette", "pages", "url", "access_date"),
]

TYPES_BY_NAME = {t.name: t for t in TYPES}

# The one profile SECTION slug the compose logic is coupled to by name: rank
# sorting of legal acts (compose.build_listing) reads the acts group under this
# key in `sections.type_assignment`. Section slugs are profile data and are
# deliberately kept Polish (whitelisted in the publication gate), unlike the
# English category slug „legal_acts". Single-sourced here so build_listing and
# the profile guard (profile.check_profile) read the SAME name: a profile that
# turns on rank sorting but routes its acts to a different slug is refused loudly
# at load instead of silently falling back to alphabetical order.
ACTS_SECTION_SLUG = "akty_prawne"
ACTS_SORTING_RANK = "rank_and_date_descending"

# --- categories for the dropdown list ------------------------------------
# Excel has no groups in validation lists, so we do the grouping with a prefix.
# The order of categories and of types within them is the order on the list —
# from the most common to the rarest, so a typical entry is near the top.
#
# Each entry holds the category's SLUG (its ASCII key in the language file), not
# a resolved label. The slug is the category's identity -- language-independent,
# exactly like a column's or a type's technical name -- and full_label() resolves
# it to a display label at USE. Holding a resolved label here would freeze Polish
# at import, the very thing 2c-c undoes for the type/category tier.
CATEGORIES: list[tuple[str, list[str]]] = [
    ("books", ["book", "chapter", "edited_book", "encyclopedia"]),
    ("journals", ["article", "newspaper_article"]),
    ("studies", ["report", "working_paper", "conference_paper", "thesis",
                 "standard"]),
    ("internet_and_data", ["webpage", "blog", "database", "dataset",
                           "software"]),
    ("legal_acts", ["legal_act_pl", "legal_act_eu"]),
]

CATEGORY_SEPARATOR = " · "


def full_label(name: str, lang: str | None = None) -> str:
    """'chapter' → 'Książki · Rozdział w pracy zbiorowej', resolved AT USE.

    This is the value that goes into the sheet cell. The reader maps it back to
    the technical name, also accepting the bare label and the bare name.

    Both halves resolve in `lang` (omitted → the current_lang contextvar): the
    category through its slug (`t("categories."+slug, lang)`, raw -- CATEGORIES
    held the raw t() result before, no strip) and the type through
    `type_label(name, lang)` (strip_em_dash, as the frozen label had). Sheet
    building passes an explicit lang; recognition of an old cell pins "pl".
    """
    label = type_label(name, lang) if name in TYPES_BY_NAME else name
    for slug, types in CATEGORIES:
        if name in types:
            return f"{t('categories.' + slug, lang)}{CATEGORY_SEPARATOR}{label}"
    return label


def types_in_order() -> list[SourceType]:
    """Types in category order — the way they should appear on the dropdown."""
    result, used = [], set()
    for _, types in CATEGORIES:
        for name in types:
            if name in TYPES_BY_NAME:
                result.append(TYPES_BY_NAME[name])
                used.add(name)
    result += [t for t in TYPES if t.name not in used]   # unassigned go last
    return result


# Sheet format version. Bump on EVERY change that would make a sheet filled in
# with an older version read incorrectly: renaming types, column labels, the
# meaning of a field. The reader refuses to open a sheet of another version.
#
# There is no backward compatibility and at this stage there should not be —
# the format still moves, and a silent misreading of data is worse than an
# explicit refusal.
# 2.0 -- the two-header format (row 1 technical keys, row 2 labels, data from
# row 3). A break from the single-header 0.x/1.x sheets: a 1.x sheet read as 2.0
# would map no columns and yield zero records, so the bump is what makes the
# version gate reject it loudly instead of failing silently.
# 3.0 -- the englishization of the data identity: row-1 keys, source-type names,
# category slugs, card names and every profile config key are now English (the
# publication-gate axis). A 2.0 sheet carried Polish row-1 keys („typ", „autorzy");
# read as 3.0 it would map no columns, and -- worse -- some Polish keys _norm-collide
# with the old Polish LABELS the 1.x converter matches on, so a 2.0 sheet fed to the
# label path would be mistaken for a 1.x sheet and its data read with a row shift.
# The bump is what lets the reader reject 2.0 loudly and the converter refuse it
# outright (there is no 2.0->3.0 converter -- see convert.py's found_version dispatch).
SCHEMA_VERSION = "3.0"


def _norm(text: str) -> str:
    """For comparing labels: no differences in spaces, letter case
    or kind of dash.

    The kind of dash has to be neutralized, because the em dash is normalized
    to a hyphen already on cell read — and the legal type labels contained it
    themselves. Without this a sheet saved earlier stopped recognizing its own
    type.
    """
    text = " ".join((text or "").split()).casefold()
    for dash in ("—", "–"):
        text = text.replace(dash, "-")
    return text


def recognize_type(value: str) -> str:
    """Cell value → technical type name.

    Accepts the full label, the bare label and the technical name.

    IDENTIFICATION, and LANGUAGE-TOLERANT (fork C, done): a cell was written in
    the sheet's OWN language, which need not be the reader's -- an English sheet
    holds an English type label, a Polish one a Polish label. So the candidate set
    for each type is widened to its label in EVERY shipped language
    (`t("types."+name, lang)` and `full_label(name, lang)` for each
    `available_languages()`), plus the technical name, which is language-neutral.
    This only ENLARGES the set of accepted spellings; the logic is unchanged and
    the returned value is always the technical name, so which language matched is
    irrelevant. `_norm` neutralizes case/space/dash, so no strip is needed on the
    matched labels.

    Byte-for-byte on Polish data: `pl` is in `available_languages()`, so every
    former pl candidate is still present and a Polish cell matches exactly as
    before (the extra EN/DE spellings do not `_norm`-collide with Polish text).
    The former explicit `"pl"` pin is gone -- it was the pre-en.json placeholder
    this fork replaces. Recognition of a type is stable regardless of the
    request's `current_lang`, because the languages are enumerated here rather
    than read from the contextvar.
    """
    text = _norm(value)
    if not text:
        return ""
    langs = available_languages()
    for st in TYPES:
        candidates = {_norm(st.name)}
        for lang in langs:
            candidates.add(_norm(t("types." + st.name, lang)))
            candidates.add(_norm(full_label(st.name, lang)))
        if text in candidates:
            return st.name
    return value.strip()          # unrecognized — the validator will report it

LANGUAGES = ["pl", "en", "de", "fr", "inny"]

# The yes/no dropdown values are LOCALIZED (fork C): "nie"/"tak" in Polish,
# "no"/"yes" in English, keyed here by their language-neutral slug and resolved
# through the language file exactly like a label. The order is (no, yes) -- the
# same order the former ``YES_NO = ["nie", "tak"]`` constant had, so the F-column
# dropdown lists the values in the same positions and a Polish sheet is
# byte-identical. ``yes_no_values`` feeds the sheet; ``is_affirmative`` reads a
# cell back tolerantly (see compose).
YES_NO_KEYS = ["no", "yes"]


def yes_no_values(lang: str | None = None) -> list[str]:
    """The yes/no dropdown values in `lang` (omitted → current_lang), (no, yes).

    Sheet building passes an explicit lang= down from ``sheet.create`` so the new
    sheet's dropdown is in its OWN language, not a request's; at pl this returns
    ``["nie", "tak"]``, byte-identical to the old constant.
    """
    return [t("values." + key, lang) for key in YES_NO_KEYS]


def is_affirmative(value: str) -> bool:
    """True when a ``ze_zm`` cell holds an affirmative in ANY shipped language.

    Fork C: replaces the hard ``value.strip().lower() == "tak"`` in compose so an
    act marked affirmatively in an English sheet ("yes") composes "as amended"
    exactly as a Polish "tak" does. `_norm` gives case/space/dash tolerance, a
    superset of the old ``.strip().lower()``; at pl-only the accepted set is just
    ``{"tak"}`` (the pl ``values.yes``), so a Polish cell behaves byte-for-byte as
    before -- "tak" matches, everything else (including "") does not.
    """
    text = _norm(value)
    return bool(text) and text in {_norm(t("values.yes", lang))
                                   for lang in available_languages()}


def is_negative(value: str) -> bool:
    """True when a ``ze_zm`` cell holds a NEGATIVE in ANY shipped language.

    The mirror of ``is_affirmative``: „nie" / „no", case/space/dash tolerant. Its
    one caller is the relabel operation (relabel.py), which rewrites a filled
    ze_zm cell into the target language's dropdown value -- so it must tell an
    explicit „no" (to be re-spelled) from an unrecognized cell (to be left alone
    and reported, fork C). The affirmative and negative sets are disjoint (a
    language's ``values.yes`` and ``values.no`` differ), so a cell is at most one
    of the two; everything else is neither.
    """
    text = _norm(value)
    return bool(text) and text in {_norm(t("values.no", lang))
                                   for lang in available_languages()}


def fields_for_type(type_: str) -> tuple[str, ...]:
    """Fields meaningful for a given type. The rest is greyed out in the sheet."""
    entry = TYPES_BY_NAME.get(type_)
    return entry.fields if entry else tuple(k.name for k in COLUMNS)


def check_consistency() -> list[str]:
    """Check of the schema itself — run in tests and at startup."""
    problems = []
    known = set(COLUMNS_BY_NAME)
    for t in TYPES:
        for p in t.fields:
            if p not in known:
                problems.append(f"type '{t.name}' uses unknown field '{p}'")
    if len({k.name for k in COLUMNS}) != len(COLUMNS):
        problems.append("duplicate column name")
    known_groups = {g for g, _ in GROUPS}
    for k in COLUMNS:
        if k.group not in known_groups:
            problems.append(f"column '{k.name}' has unknown group '{k.group}'")

    # --- i18n: every live column/type/category has its translation keys -------
    # NOTHING in the schema resolves through t() at import any more: 2c-b-i
    # extinguished Column.label; 2c-c extinguished SourceType.label/.description
    # and moved CATEGORIES to slugs; and the last frozen tier -- Column.description
    # and Column.example (comments/examples), which the Column constructors used to
    # resolve -- is now late-bound too (comment_of/example_of). So for ALL SIX
    # sections THIS check is the sole anchor of the schema→json direction, and it
    # extends the guarantee to every shipped language (t() would fire only for the
    # default language the module loads in). It is wired at import by the startup
    # guard at the foot of this module, so a missing key still aborts loudly,
    # exactly as the frozen values used to.
    # Problems are returned as items so a bad extra language never aborts startup.
    # The orphan (json→schema) direction is left to the authoritative
    # bidirectional guard in tests/test_i18n.py. Local import keeps the whole
    # addition inside this function; no import cycle (i18n never imports schema).
    from . import i18n
    col_names = {k.name for k in COLUMNS}
    type_names = {k.name for k in TYPES}
    # A category's identity is its ASCII slug, now held DIRECTLY in CATEGORIES
    # (2c-c: it used to hold a resolved label, so identity had to be recovered by
    # reverse-matching the label against the language file). The live registry is
    # thus simply the slugs the dropdown composes; a live slug the default file
    # lacks is a missing translation, and the parity check below requires exactly
    # these slugs of every language.
    live_category_slugs = {slug for slug, _ in CATEGORIES}
    default_categories = i18n.catalog(i18n.DEFAULT_LANG).get("categories", {})
    for slug in live_category_slugs - set(default_categories):
        problems.append(f"category '{slug}' missing from the language file")
    requirements = {
        "labels": col_names, "comments": col_names, "examples": col_names,
        "types": type_names, "descriptions": type_names,
        "categories": live_category_slugs,
    }
    for lang in i18n.available_languages():
        missing, _orphan = i18n.key_diff(i18n.catalog(lang), requirements)
        for section, key in missing:
            problems.append(
                f"missing translation '{section}.{key}' in {lang}.json")

    # Flat parity: key_diff above only covers the six schema sections; the
    # validator/card/html/sheet buckets (~190 keys) live outside it. parity_problems
    # binds every NON-DEFAULT language file to the default one across ALL text
    # sections, by key AND by structure (a plural list must keep the language's own
    # number of forms). This is where a hole in en.json -- a dropped html key, a
    # 3-form list where English wants 2 -- aborts startup instead of waiting to blow
    # up mid-render. The default file is the reference, so it is not compared to itself.
    default_catalog = i18n.catalog(i18n.DEFAULT_LANG)
    for lang in i18n.available_languages():
        if lang == i18n.DEFAULT_LANG:
            continue
        problems += i18n.parity_problems(default_catalog, i18n.catalog(lang), lang)
    return problems


# --- startup guard: the schema must resolve in the default language -----------
# Extinguishing the frozen labels removed the guard that used to run at IMPORT:
# a frozen value called t() for every column/type while the module loaded, so a
# key missing from the default file crashed the import loudly. After 2c-b-i
# (Column.label), 2c-c (SourceType.label/.description, CATEGORIES→slugs) and the
# late-binding of Column.description/.example (comments/examples), NOTHING in the
# schema resolves at import -- so we RE-ANCHOR the guard here and widen it to the
# whole schema. check_consistency() compares the live COLUMNS/TYPES/categories
# against every shipped language file; any missing key (a live entity with no
# translation) aborts the import with the same loudness the frozen values gave.
# The guard MOVED, it did not vanish.
_startup_problems = check_consistency()
if _startup_problems:
    from .i18n import TranslationError
    raise TranslationError(
        "Schema/language-file inconsistency at startup: "
        + "; ".join(_startup_problems))
