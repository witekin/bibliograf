"""Loading style profiles and deriving the field list from them.

Key principle: the profile is the only source of truth about which field goes
into an entry of a given type. The schema says which fields EXIST; the profile
says which of them DO ANYTHING. A second, hand-maintained list would drift from
the templates — and it did, before I wrote this.
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

from .i18n import t

EXTENSION = ".json"

# Fields that appear in templates but are not sheet columns directly.
# The value is the list of columns such a field depends on; None means it
# depends on none (e.g. „{red}” comes from the editor section in the profile).
COMPUTED_FIELDS: dict[str, list[str] | None] = {
    "ed_marker": None,
    "in_marker": None,
    "n": None,
    "month": None,
    "d": None,
    "date": ["access_date"],
    "year": ["year"],
    "volume_issue": ["volume", "issue"],
    "journal": ["journal"],
    "pages": ["pages"],
    "doi": ["doi"],
    "url": ["url"],
    "access_date": ["access_date"],
    "author_or_institution": ["authors", "institution"],
    "as_amended": ["as_amended"],
    "translator": ["translator"],
    "people": None,
    "gazette": ["gazette"],
    "version": ["edition"],
    "imprint": ["publisher", "place"],
    # Editor inside a chapter description — same source, different written form.
    "editors_in_description": ["editors"],
    # Institution as the series publisher, not the author — same source.
    "issuing_institution": ["institution"],
}

# Fields consumed INDIRECTLY, inside computed fields — they do not appear in
# templates directly, so the divergence check does not see them on either side.
# „original_year” goes into „{year}” when it is filled in.
INDIRECT_FIELDS = {"original_year"}

# Fields present in every row regardless of type — technical or shared.
ALWAYS_FIELDS = {"key", "type", "language", "year", "suffix", "title",
               "section", "own_notes", "validation_notes"}


class ProfileError(Exception):
    pass


def profiles_dir() -> Path:
    """The `profile/` directory next to the program.

    Computed from the file, not the working directory — so it works regardless
    of where the program was started from, and survives packing into a .pyz.
    """
    if getattr(sys, "frozen", False):                       # pragma: no cover
        # Single-file exe: the bundled data is unpacked to `sys._MEIPASS`, not
        # left next to the executable. `_MEIPASS` exists in BOTH onefile and
        # onedir PyInstaller builds; fall back to the executable's directory if
        # a future freezer omits it. `--add-data` puts `profile/` there.
        base = Path(getattr(sys, "_MEIPASS", None) or Path(sys.executable).parent)
    else:
        base = Path(__file__).resolve().parent.parent
    return base / "profile"


def list_profiles() -> list[str]:
    directory = profiles_dir()
    if not directory.is_dir():
        return []
    return sorted(p.stem for p in directory.glob(f"*{EXTENSION}")
                  if not p.stem.startswith("EXAMPLE"))


def _merge(parent: dict, child: dict) -> dict:
    """Deep merge. Dicts are combined, lists and values are replaced."""
    result = dict(parent)
    for key, value in child.items():
        if (key in result and isinstance(result[key], dict)
                and isinstance(value, dict)):
            result[key] = _merge(result[key], value)
        else:
            result[key] = value
    return result


def load(name: str, _visited: tuple[str, ...] = ()) -> dict:
    name = name.removesuffix(EXTENSION)
    if name in _visited:
        chain = " → ".join((*_visited, name))
        raise ProfileError(t("profile.inheritance_cycle", chain=chain))

    path = profiles_dir() / f"{name}{EXTENSION}"
    if not path.exists():
        available = ", ".join(list_profiles()) or t("profile.none_available")
        raise ProfileError(
            t("profile.not_found", name=name, available=available))
    try:
        prof = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ProfileError(
            t("profile.syntax_error", name=name, lineno=exc.lineno,
              msg=exc.msg)) from exc

    parent = prof.pop("_inherits", None)
    if parent:
        return _merge(load(parent, (*_visited, name)), prof)
    return prof


# ------------------------------------------------- fields used in templates --

def template_fields(profile: dict) -> dict[str, set[str]]:
    """For each type: the set of sheet columns this profile uses.

    Counts ONLY fields that appear in the template. Previously `pola_obowiazkowe`
    was added in here too, which made the divergence check useless in the most
    important case: a field required from the user but omitted from the template
    reported itself as used — i.e. the mandatory declaration was taken as proof
    that the data goes somewhere. That is exactly the opposite of the truth:
    the user MUST enter it, and the program WILL CERTAINLY discard it.
    """
    result: dict[str, set[str]] = {}
    for type_, template in profile.get("templates", {}).items():
        fields: set[str] = set()
        variants = [template] if isinstance(template, str) else list(template.values())
        for variant in variants:
            for found in re.findall(r"\{(\w+)\}", variant):
                if found in COMPUTED_FIELDS:
                    fields.update(COMPUTED_FIELDS[found] or ())
                else:
                    fields.add(found)
        result[type_] = fields | ALWAYS_FIELDS
    return result


def all_profile_fields() -> dict[str, set[str]]:
    """Union over all profiles in the directory.

    Union, not intersection: data entered under one style should stay usable
    after switching to another. Only what NO available profile uses gets
    greyed out.
    """
    result: dict[str, set[str]] = {}
    for name in list_profiles():
        try:
            prof = load(name)
        except ProfileError:
            continue
        for type_, fields in template_fields(prof).items():
            result.setdefault(type_, set()).update(fields)

    # INDIRECT fields reach an entry through a computed field, not explicitly
    # in the template -- `rok_oryginalu` goes inside `{rok}`. The matrix
    # generator only sees the braces from the template, so such a field went
    # nowhere and the sheet greyed it out for EVERY type, although composition
    # honors it. The author saw a grey cell, took the field for inactive and did
    # not fill it in -- and then a translated classic comes out with the
    # translation date instead of „(1776/1954)". A silent loss in the finished
    # bibliography. We add them where the schema provides for them for the type.
    from .schema import fields_for_type

    for type_ in result:
        for field in INDIRECT_FIELDS:
            if field in fields_for_type(type_):
                result[type_].add(field)
    return result


def required_fields(profile: dict) -> dict[str, dict[str, list]]:
    """For each source type: the fields the profile REQUIRES, in three classes.

    The single source of truth behind both must-have consumers -- the left-bar
    conditional formatting on the Zrodla sheet and the Instrukcja card -- so the
    two can never disagree about what a type needs. It mirrors the validator
    exactly (`validator._check_record`), which is the only definition of
    „required" that ends up coloring a cell:

      unconditional -- mandatory for the type and NOT covered by any group; the
                       field must be filled in on its own.
      groups        -- each an „at least one of" set (`alternative_fields`): the
                       requirement is met once ANY member is filled in.
      (anything else the type allows is optional and carries no requirement mark.)

    A field named in an alternative group is dropped from `unconditional`, exactly
    as the validator drops it from its unconditional check (the `in_alternatives`
    skip) -- otherwise a book credited to an institution would be flagged for a
    missing surname although the validator never would.

    Fails loud when a field sits in INCONSISTENT groups across types (different
    siblings for different types). The per-column bar formula resolves one sibling
    set per field and could not express two, so an inconsistent profile would give
    a silently wrong highlight -- the invisible failure this project refuses. In
    every shipped profile the only group is authors<->institution, always the same
    pair, so the gate never fires; it guards a future edit.
    """
    mandatory = profile.get("mandatory_fields") or {}
    alternative = profile.get("alternative_fields") or {}

    # Consistency gate: a grouped field's siblings must match wherever it groups.
    siblings: dict[str, tuple[str, ...]] = {}
    for type_name, groups in alternative.items():
        if type_name.startswith("_"):            # descriptive keys, e.g. „_uwaga"
            continue
        for group in groups:
            if not isinstance(group, (list, tuple)):
                continue
            members = tuple(group)
            for field in group:
                if field in siblings and siblings[field] != members:
                    raise ProfileError(
                        t("profile.inconsistent_group", field=field,
                          first=", ".join(siblings[field]),
                          second=", ".join(members)))
                siblings[field] = members

    result: dict[str, dict[str, list]] = {}
    for type_name in set(mandatory) | set(alternative):
        if type_name.startswith("_"):
            continue
        groups = [list(g) for g in alternative.get(type_name, [])
                  if isinstance(g, (list, tuple))]
        grouped = {f for g in groups for f in g}
        unconditional = [f for f in mandatory.get(type_name, [])
                         if f not in grouped]
        result[type_name] = {"unconditional": unconditional, "groups": groups}
    return result


def check_profile(name: str, profile: dict | None = None) -> tuple[list[str], list[str]]:
    """Check of ONE profile, type by type. Returns (errors, warnings).

    Why separate, given `schema_divergences()` already exists: that
    function compares the UNION of all profiles with the schema, so it does not
    see a field omitted in ONE template when another template uses it. That is
    how the place of publication was lost for a standard — caught only by a
    manual review of the output. With a tool meant to reach someone else, manual
    review stops being available, so the check has to be per profile and per type.

    A field deliberately omitted from a template is entered into
    `deliberately_omitted` in the profile: {"type": ["field", ...]}. Requiring an
    explicit opt-out is deliberate — it kills a class of error instead of
    detecting it after the fact.
    """
    from .schema import TYPES_BY_NAME

    if profile is None:
        profile = load(name)
    templates = profile.get("templates", {})
    used = template_fields(profile)
    mandatory = profile.get("mandatory_fields", {})
    exempt = profile.get("deliberately_omitted", {})
    skipped = ALWAYS_FIELDS | INDIRECT_FIELDS

    errors: list[str] = []
    warnings: list[str] = []

    for type_name, template in templates.items():
        type_ = TYPES_BY_NAME.get(type_name)
        if type_ is None:
            errors.append(t("profile.template_unknown_type", name=name,
                            type_name=type_name))
            continue
        in_template = used.get(type_name, set())

        # (a) field required from the user but not composed — a guaranteed loss
        for field in mandatory.get(type_name, []):
            if field not in in_template and field not in skipped:
                errors.append(
                    t("profile.mandatory_not_composed", name=name,
                      type_name=type_name, field=field))

        # (b) field allowed by the schema for THIS type but omitted
        allowed = set(type_.fields) - skipped
        omitted = sorted(allowed - in_template - set(exempt.get(type_name, [])))
        if omitted:
            warnings.append(
                t("profile.schema_allows_omitted", name=name,
                  type_name=type_name, omitted=', '.join(omitted)))

        # (c) field in the template that the schema does not provide for this type
        extra = sorted(in_template - set(type_.fields) - skipped)
        if extra:
            errors.append(
                t("profile.template_extra_fields", name=name,
                  type_name=type_name, extra=', '.join(extra)))

    for type_name in mandatory:
        if type_name not in templates and not type_name.startswith("_"):
            warnings.append(
                t("profile.mandatory_no_template", name=name,
                  type_name=type_name))

    # Rank sorting of legal acts is read by name: build_listing applies it only
    # to the section under ACTS_SECTION_SLUG. A profile that turns the sort on
    # but routes its acts to a different slug would fall back to alphabetical
    # order SILENTLY — the worst class of bug here. Refuse it loudly at load
    # instead. (Section slugs are deliberately Polish; a contributor naming the
    # section „legal_acts" and expecting rank order is exactly the trap.)
    from .schema import ACTS_SECTION_SLUG, ACTS_SORTING_RANK
    sections = profile.get("sections", {})
    if sections.get("acts_sorting") == ACTS_SORTING_RANK:
        if not sections.get("type_assignment", {}).get(ACTS_SECTION_SLUG):
            errors.append(
                t("profile.acts_no_section", name=name,
                  ACTS_SORTING_RANK=ACTS_SORTING_RANK,
                  ACTS_SECTION_SLUG=ACTS_SECTION_SLUG))

    return errors, warnings


def check_all_profiles() -> tuple[list[str], list[str]]:
    """Check of every profile in the directory. Returns (errors, warnings)."""
    errors: list[str] = []
    warnings: list[str] = []
    for name in list_profiles():
        try:
            b, o = check_profile(name)
        except ProfileError as err:
            errors.append(f"{name}: {err}")
            continue
        errors += b
        warnings += o
    return errors, warnings


def schema_divergences() -> list[str]:
    """Compare the schema's declarations with the actual use in profiles.

    Run in tests. A surplus in the schema means a field the user can fill in
    but which goes nowhere; a shortfall means a field used in a template but
    not provided for the type.
    """
    from .schema import TYPES

    used = all_profile_fields()
    report = []
    for type_ in TYPES:
        skipped = ALWAYS_FIELDS | INDIRECT_FIELDS
        declared = set(type_.fields) - skipped
        actual = used.get(type_.name, set()) - skipped
        if extra := sorted(declared - actual):
            report.append(f"{type_.name}: the schema allows fields no profile "
                          f"uses — {', '.join(extra)}")
        if missing := sorted(actual - declared):
            report.append(f"{type_.name}: profiles use fields outside the "
                          f"schema — {', '.join(missing)}")
    return report
