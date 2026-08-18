"""Zero-dependency translator (i18n).

The tool's user-facing text lives in `lang/<code>.json`, a sibling of the
package exactly like `profile/`. This module loads it and resolves a key to its
clause, filling {named} slots with `str.format` and -- where the value is a LIST
of forms -- declining by count with the language's own plural rule.

No third-party dependency: plain `json` + `str.format`. The split is deliberate:
the plural RULE is code (one selector per language, here), the plural FORMS are
data (a list in the JSON). A new language ships its forms without touching the
selector, and a language with a different number of forms gets its selector here
rather than an `if lang == ...` scattered through every caller. This is the
minimum i18n needs, not a framework: two languages, named slots, plural.

Values are canonical: they carry no markup (that stays in the calling code) and
one Polish clause each. Default language is Polish -- the whole tool is Polish
until 2c-c adds the English catalogue.
"""

from __future__ import annotations

import contextvars
import json
import sys
from functools import lru_cache
from pathlib import Path
from typing import Callable

DEFAULT_LANG = "pl"

# The language of the CURRENT unit of work, when a t() caller does not name one.
# A ContextVar, not a module global, so a threaded server can localize each
# request independently: every OS thread (and every asyncio task) sees its own
# value, set at the top of the request and reset at the bottom. The default is
# Polish, so any code that never touches it -- CLI, tests, the schema resolving
# its labels at import -- behaves exactly as when t()'s default was the literal
# "pl". Library entry points that must NOT inherit the caller's language (sheet
# building, conversion) take an explicit lang= instead of reading this; see
# sheet.create / convert.convert.
current_lang: contextvars.ContextVar[str] = contextvars.ContextVar(
    "current_lang", default=DEFAULT_LANG)

# The request's SHEET-language target: the language new sheets are built in and
# the target a mismatched open sheet is offered to be relabelled towards. Like
# `current_lang` it is a per-request ContextVar the transport sets from settings
# (`settings.sheet_language`) at the top of a request and resets at the bottom,
# so render code can read it WITHOUT touching settings — that is what keeps the
# render deterministic for the goldens, which set this contextvar directly. It
# is separate from `current_lang` because the interface language and the sheet
# target are orthogonal (English chrome may sit over Polish-headed sheets, or the
# reverse). The default is Polish, matching `current_lang`, so any code that
# never touches it behaves as before this contextvar existed.
current_sheet_lang: contextvars.ContextVar[str] = contextvars.ContextVar(
    "current_sheet_lang", default=DEFAULT_LANG)

# Whether the sheet-language target is LINKED to the interface language (the
# „keep sheet language as interface" tick in the Language modal). When True, the
# sheet target simply mirrors the interface and the modal's Sheet-language select
# is disabled; when False the two are independent. Like the two language
# contextvars it is set from settings in the transport and read in render, so the
# modal's checkbox/disabled state stays deterministic for the goldens. Default
# True: the tidy case a user who never touches it gets (new sheets in the
# interface language, no header mismatch to resolve).
current_sheet_lang_linked: contextvars.ContextVar[bool] = contextvars.ContextVar(
    "current_sheet_lang_linked", default=True)

# The update-check CONSENT tri-state for the desktop render, threaded exactly like
# the language contextvars so render never reads settings (which is what keeps the
# render deterministic for the goldens -- a raw settings.read() in render would
# make the page depend on the environment, and the render-golden self-check
# (`_masked_pair`) would NOT catch it). `None` = not asked yet -> the desktop page
# shows the inline consent line; `"yes"`/`"no"` = decided -> the Settings modal's
# update toggle reflects it and the inline line is gone. Set from
# settings.update_check() at the top of a request and reset at the bottom; the
# render-golden harness stubs it directly, like current_sheet_lang. Read ONLY in
# the desktop branch of the render -- the browser build leaves those slots empty --
# so its value never reaches the www page.
current_update_consent: contextvars.ContextVar[str | None] = contextvars.ContextVar(
    "current_update_consent", default=None)


def lang_dir() -> Path:
    """The `lang/` directory next to the program -- mirror of `profile.profiles_dir`.

    Computed from the file, not the working directory, so it survives packing
    into a `.pyz` and works under Pyodide, exactly the way the profiles do.
    """
    if getattr(sys, "frozen", False):                       # pragma: no cover
        # Single-file exe: bundled data lives in the unpacked `sys._MEIPASS`, not
        # beside the executable -- the same change as `profile.profiles_dir`.
        # `_MEIPASS` is present in both onefile and onedir builds; fall back to
        # the executable's directory if absent. `--add-data` puts `lang/` there.
        base = Path(getattr(sys, "_MEIPASS", None) or Path(sys.executable).parent)
    else:
        base = Path(__file__).resolve().parent.parent
    return base / "lang"


class TranslationError(Exception):
    pass


# --- plural: one selector per language, returning the INDEX into the forms ---
# Polish has three forms, reproducing server._plural (the rule at :418-422);
# English two, kept for 2c-c and unused here. The number of forms travels with
# the selector so a JSON list of the wrong length fails loudly, not with an
# IndexError deep inside a message.
def _plural_index_pl(n: int) -> int:
    if n == 1:
        return 0
    if 2 <= n % 10 <= 4 and not 12 <= n % 100 <= 14:
        return 1
    return 2


def _plural_index_en(n: int) -> int:
    return 0 if n == 1 else 1


PLURAL: dict[str, tuple[int, Callable[[int], int]]] = {
    "pl": (3, _plural_index_pl),
    "en": (2, _plural_index_en),
}


def select_plural(lang: str, n: int, forms: list[str]) -> str:
    """Pick the right form of a word for `n` in `lang`.

    `forms` must have exactly as many entries as the language declares, so a
    catalogue with a wrong-length list is caught here rather than silently
    picking a neighbour.
    """
    expected, selector = PLURAL.get(lang, PLURAL[DEFAULT_LANG])
    if len(forms) != expected:
        raise TranslationError(
            f"Plural needs {expected} forms for '{lang}', got {len(forms)}: "
            f"{forms!r}")
    return forms[selector(n)]


@lru_cache(maxsize=None)
def _catalog(lang: str) -> dict:
    path = lang_dir() / f"{lang}.json"
    if not path.exists():
        raise TranslationError(f"No language file: {path.name}")
    return json.loads(path.read_text(encoding="utf-8"))


def _lookup(catalog: dict, key: str):
    node = catalog
    for part in key.split("."):
        if not isinstance(node, dict) or part not in node:
            raise TranslationError(f"Missing translation key: {key}")
        node = node[part]
    return node


def t(key: str, lang: str | None = None, /, *,
      count: int | None = None, **params) -> str:
    """Resolve `key` in `lang` to its clause.

    - a string value: `.format(**params)` fills its {named} slots;
    - a list value (plural forms): the language selector picks the form by
      `count`, then that form is `.format`ted too so a "{count} ..." form
      interpolates the number.

    `lang` OMITTED means "the current unit of work's language": the `current_lang`
    context variable, whose default is Polish. An explicit `lang=` overrides it
    and always wins -- that is how library boundaries (sheet building, conversion)
    and the operator's console logs pin a language regardless of a request's
    context. Passing lang=None is the same as omitting it.

    `key` and `lang` are positional-only on purpose: a message slot may legally
    be named `{key}` or `{lang}` (e.g. the duplicate-key and unknown-language
    messages), and only positional-only parameters let such a slot travel in
    **params instead of colliding with this function's own arguments.

    `count`, when given, always flows into `.format`, so a plain string value
    with a {count} slot works without being a plural list. Extra params that a
    value does not use are ignored (that is `str.format`'s own behaviour), which
    keeps call sites uniform.
    """
    if lang is None:
        lang = current_lang.get()
    value = _lookup(_catalog(lang), key)

    if isinstance(value, list):
        if count is None:
            raise TranslationError(f"Key '{key}' is plural; pass count=")
        value = select_plural(lang, count, value)

    if not isinstance(value, str):
        raise TranslationError(f"Key '{key}' does not resolve to text")

    if count is not None:
        params = {"count": count, **params}
    return value.format(**params) if params else value


# --- consistency helpers ------------------------------------------------------
# The schema→json direction is caught loudly at import, but NOT by t() any more:
# every schema string (label/comment/example/type/description/category) is now
# late-bound, so none resolves while the module loads. schema.check_consistency()
# runs at import instead and asks THIS module's key_diff for every missing key,
# raising TranslationError there. What that leaves is the json→schema direction
# (an ORPHAN key with no live column/type/category behind it) and any language
# the module never loads. These pure helpers give a caller the pieces to close both
# gaps against the LIVE schema. They are schema-free ON PURPOSE: the caller passes
# the required keys built from live COLUMNS/TYPES/categories, so there is no import
# cycle (schema imports i18n, never the reverse) and one routine serves both the
# startup check in schema.check_consistency() and the authoritative guard in
# tests/test_i18n.py.


def available_languages() -> list[str]:
    """Sorted language codes shipped under lang/ (one per `<code>.json`)."""
    directory = lang_dir()
    if not directory.exists():
        return []
    return sorted(p.stem for p in directory.glob("*.json"))


def catalog(lang: str = DEFAULT_LANG) -> dict:
    """Read-only access to a whole language catalogue (cached).

    Same contract as t(): raises TranslationError if the file is absent. Unlike
    t() it never resolves a key, so it can be handed a catalogue and compared for
    key membership without a missing key raising -- which is exactly what a
    consistency check needs.
    """
    return _catalog(lang)


def key_diff(catalogue: dict,
             requirements: dict[str, set[str]],
             ) -> tuple[list[tuple[str, str]], list[tuple[str, str]]]:
    """Compare a catalogue against the keys each named section MUST hold.

    `requirements` maps a section name to the EXACT set of keys it must contain,
    e.g. {"labels": {"key", ...}, "types": {"book", ...}}. Returns
    (missing, orphan), each a sorted list of (section, key):

      * missing -- a required key absent from the section (a whole absent section
        counts all its required keys as missing);
      * orphan  -- a key present in the section that is not required (the
        json→schema direction that t() cannot see).

    Sections of the catalogue NOT named in `requirements` are ignored entirely:
    validator.* (and any future html.*) are keyed by a message id, not a schema
    entity, so they are out of this guard's scope by construction; _meta likewise.
    """
    missing: list[tuple[str, str]] = []
    orphan: list[tuple[str, str]] = []
    for section, required in requirements.items():
        present = set(catalogue.get(section, {}))
        missing += [(section, key) for key in required - present]
        orphan += [(section, key) for key in present - required]
    return sorted(missing), sorted(orphan)


# --- flat cross-language parity guard -----------------------------------------
# key_diff above binds the SIX schema sections to the LIVE schema. But
# validator/card/html/sheet (~190 keys) are keyed by a message id, not a schema
# entity, so they fall entirely OUTSIDE it: an en.json missing an html key, or
# carrying a plural list of the wrong length, would slip past and surface only as
# a runtime TranslationError deep inside a render. This guard closes that gap
# FLATLY and by STRUCTURE. For every text section (every top-level section except
# _meta), a non-default language file must hold EXACTLY the default file's keys,
# and each shared value must be the same SHAPE:
#   * default value is a plural LIST  -> the other language must be a list of
#     PLURAL[lang] forms (2 for English, not 3);
#   * default value is a STRING       -> the other language must be a string.
# It is schema-free like key_diff (it compares two catalogues, nothing else), so
# the same routine serves the startup check in schema.check_consistency() and the
# authoritative guard in tests/test_i18n.py. Returns a sorted list of
# human-readable problem strings; empty means full parity.
def parity_problems(default_catalog: dict, other_catalog: dict,
                    other_lang: str) -> list[str]:
    problems: list[str] = []
    default_sections = {s for s in default_catalog if s != "_meta"}
    other_sections = {s for s in other_catalog if s != "_meta"}
    for section in sorted(default_sections - other_sections):
        problems.append(f"{other_lang}.json: brak całej sekcji „{section}”")
    for section in sorted(other_sections - default_sections):
        problems.append(f"{other_lang}.json: nadmiarowa sekcja „{section}”")

    expected_forms = PLURAL.get(other_lang, PLURAL[DEFAULT_LANG])[0]
    for section in sorted(default_sections & other_sections):
        default_body = default_catalog[section]
        other_body = other_catalog[section]
        default_keys = set(default_body)
        other_keys = set(other_body)
        for key in sorted(default_keys - other_keys):
            problems.append(
                f"{other_lang}.json: brak klucza „{section}.{key}”")
        for key in sorted(other_keys - default_keys):
            problems.append(
                f"{other_lang}.json: nadmiarowy klucz „{section}.{key}”")
        for key in sorted(default_keys & other_keys):
            dv, ov = default_body[key], other_body[key]
            if isinstance(dv, list):
                if not isinstance(ov, list):
                    problems.append(
                        f"{other_lang}.json: „{section}.{key}” ma być listą "
                        f"form mnogości, jest {type(ov).__name__}")
                elif len(ov) != expected_forms:
                    problems.append(
                        f"{other_lang}.json: „{section}.{key}” ma {len(ov)} "
                        f"form mnogości, oczekiwano {expected_forms} dla "
                        f"„{other_lang}”")
            else:
                if not isinstance(ov, str):
                    problems.append(
                        f"{other_lang}.json: „{section}.{key}” ma być tekstem, "
                        f"jest {type(ov).__name__}")
    return sorted(problems)
