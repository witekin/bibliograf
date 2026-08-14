"""Composing bibliographic entries and ordering the listing.

The formatter does NOT return a string, only a list of fragments with an italic
flag. Italics fall on part of an entry (the title, the journal name), so a
finished string could not be moved into Word without guessing what to slant.

Template language:
    {pole}    insert the value
    *...*     italics
    ⟨...⟩     optional group — disappears entirely when any field inside is
              empty; it covers the adjoining punctuation, so that a missing
              page does not leave a dangling comma

A mandatory field that is missing also must not leave litter — because errors
do not block generation. Hence `_tidy` at the end.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass

from .i18n import t
from .reader import Person, Record, surname_sort_key, split_people
from .schema import (TYPES_BY_NAME, is_affirmative, ACTS_SECTION_SLUG,
                     ACTS_SORTING_RANK)

OPEN, CLOSE = "⟨", "⟩"


@dataclass(frozen=True)
class Fragment:
    text: str
    italic: bool = False


# ============================================================ people and fields ==

def _initials(person: Person, settings: dict) -> str:
    """Initials composed according to the profile.

    An element may contain a hyphen when the given name has two parts („S-J”) —
    each part then gets a dot separately, so that it comes out „S.-J.”, not
    „S-J.”.
    """
    sep = settings.get("initials_separator", " ")
    dot = "." if settings.get("initial_dot", True) else ""
    parts = ["-".join(f"{c}{dot}" for c in element.split("-"))
             for element in person.initials]
    return sep.join(parts)


def format_person(person: Person, settings: dict, reversed_: bool = False) -> str:
    """reversed_=True gives „J. Kowalski” — that is how editors and translators
    are written inside a description, even when the author stands surname-first."""
    initials = _initials(person, settings)
    if not initials:
        return person.surname
    if reversed_:
        return f"{initials} {person.surname}"
    pattern = settings.get("format", "{surname} {initials}")
    return pattern.format(surname=person.surname, initials=initials)


def format_people(raw: str, profile: dict, language: str,
                   reversed_: bool = False) -> str:
    settings = profile.get("authors", {})
    people, _ = split_people(raw, language)
    if not people:
        return ""
    parts = [format_person(o, settings, reversed_) for o in people]

    threshold = settings.get("et_al_threshold")
    if threshold and len(parts) >= threshold:
        abbr = settings.get("et_al", {}).get("abbrev", "et al.")
        return f"{parts[0]} {abbr}"

    if len(parts) == 1:
        return parts[0]
    sep = settings.get("authors_separator", ", ")
    last = settings.get("before_last_separator", sep)
    return sep.join(parts[:-1]) + last + parts[-1]


def _by_language(section: dict, language: str, default: str = "pl"):
    if not isinstance(section, dict):
        return section
    return section.get(language) or section.get(default) or section.get("en")


_MONTHS_PL = ["stycznia", "lutego", "marca", "kwietnia", "maja", "czerwca",
                "lipca", "sierpnia", "września", "października", "listopada",
                "grudnia"]


def _access_date(value: str, profile: dict) -> str:
    if not value:
        return ""
    settings = profile.get("access", {})
    template = settings.get("template", "({date})")
    label = settings.get("label", "")
    pattern = settings.get("date_format", "")
    text = value
    match = re.fullmatch(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", value)
    if match and "{month}" in pattern:
        day, month, year = (int(g) for g in match.groups())
        names = settings.get("month_names") or _MONTHS_PL
        text = pattern.format(d=day, month=names[month - 1], year=year)
    return template.format(date=f"{label}{text}")


def _ordinal(number: str) -> str:
    if not number.isdigit():
        return number
    n = int(number)
    if 11 <= n % 100 <= 13:
        return f"{n}th"
    return f"{n}{ {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th') }"


def _en_dash_in_range(value: str, dash: str) -> str:
    """„1-2” → „1–2”. The rule applied only to pages, so a double issue number
    came out with a hyphen in the same listing in which pages had an en dash."""
    return re.sub(r"(\d)\s*-\s*(\d)", lambda m: f"{m.group(1)}{dash}{m.group(2)}", value)


def _volume_issue(record: Record, profile: dict, language: str) -> str:
    settings = _by_language(profile.get("volume_issue", {}), language) or {}
    dash = profile.get("pages", {}).get("dash", "–")
    volume = _en_dash_in_range(record["volume"], dash)
    number = _en_dash_in_range(record["issue"], dash)
    if not volume and not number:
        return ""
    if "template" in settings:              # compact form, e.g. 38(4)  # noqa
        if volume and number:
            return settings["template"].format(volume=volume, issue=number)
        return settings.get("no_issue", "{volume}").format(volume=volume or number)
    parts = []
    if volume:
        parts.append(settings.get("volume", "t. {volume}").format(volume=volume))
    if number:
        parts.append(settings.get("issue", "nr {issue}").format(issue=number))
    return settings.get("separator", ", ").join(parts)


# Page abbreviations that the user pastes together with the range. Prepending
# our own prefix without cutting them gave „s. s. 105-130”.
_PAGE_ABBREVS = re.compile(r"^\s*(?:ss?\.|str\.|pp?\.|S\.)\s*", re.I)


def _pages(record: Record, profile: dict, language: str) -> str:
    value = _PAGE_ABBREVS.sub("", record["pages"].strip()).strip()
    if not value:
        return ""
    settings = profile.get("pages", {})
    dash = settings.get("dash", "–")
    range_match = re.fullmatch(r"\s*(\d+)\s*[-–—]\s*(\d+)\s*", value)
    if range_match:
        text = f"{range_match.group(1)}{dash}{range_match.group(2)}"
        abbr = _by_language(settings.get("abbrev", {}), language) or ""
    else:
        text = value
        abbr = _by_language(settings.get("abbrev_single", {}), language) or ""
    return f"{abbr} {text}".strip() if abbr else text


def _journal(record: Record, profile: dict, language: str) -> str:
    """Journal name in the quotation marks proper to the DOCUMENT's language.

    Not the entry's language. The quotation mark is punctuation of the sentence
    it stands in, not part of the journal name — in a Polish dissertation an
    English title also takes „…”. The sources from which we copied the
    typography mix both variants within a single issue; that is an editorial
    oversight, not a convention.
    """
    name = record["journal"]
    if not name:
        return ""
    quotes = profile.get("journal", {}).get("quotes")
    if not quotes:
        return name
    doc_language = profile.get("document_language", "pl")
    marks = _by_language(quotes, doc_language)
    return f"{marks[0]}{name}{marks[1]}" if marks else name


def _editor(record: Record, profile: dict, language: str) -> str:
    people, _ = split_people(record["editors"], language)
    settings = _by_language(profile.get("editor", {}), language) or {}
    return settings.get("many" if len(people) > 1 else "one", "(red.)")


def _translator(record: Record, profile: dict, language: str) -> str:
    if not record["translator"]:
        return ""
    pattern = _by_language(profile.get("translator_phrase", {}), language)
    if not pattern:
        return ""
    reverse = profile.get("authors", {}).get(
        "initials_before_surname_inline", True)
    return pattern.format(people=format_people(record["translator"], profile, language,
                                               reversed_=reverse))


def _edition(record: Record, profile: dict, language: str) -> str:
    value = record["edition"]
    if not value:
        return ""
    pattern = _by_language(profile.get("edition", {}), language) or "{edition}"
    if language == "en":
        value = _ordinal(value)
    return pattern.format(edition=value)


def _imprint(record: Record, profile: dict) -> str:
    """Publisher and place composed per profile, resilient to one being absent.

    Without this the templates tied them into one optional group („⟨ {miejsce}:
    {wydawca}.⟩”), because the colon only makes sense with both — and a missing
    place cut out the entered publisher. Here the separator appears only when
    both elements are present.
    """
    settings = profile.get("publisher_place", {})
    order = settings.get("order", "publisher_place")
    separator = settings.get("separator", ", ")
    publisher, place = record["publisher"], record["place"]
    if order == "publisher":                   # CTR 13: no place of publication
        return publisher
    ordering = ([place, publisher] if order == "place_publisher"
                else [publisher, place])
    present = [c for c in ordering if c]
    return separator.join(present) if len(present) > 1 else "".join(present)


def build_fields(record: Record, profile: dict) -> dict[str, str]:
    """All fields ready to drop into a template — from the sheet and computed."""
    language = record.get("language", "pl") or "pl"
    fields = dict(record.data)

    fields["authors"] = format_people(record["authors"], profile, language)

    # The editor has two forms and it is not the same matter. When it OPENS an
    # entry („Adamska, A. i Mączyńska, E. (red.) (2013)…”), it stands in the
    # author position and is subject to ordering, so the surname goes first —
    # always. When it stands INSIDE a chapter description, after „w:”/„in”, some
    # styles reverse it to „A. Adamska i E. Mączyńska”, because nothing is
    # ordered there anymore. One field for both cases gave „A. Adamska and E.
    # Mączyńska (eds)” at the start of an entry — a form inconsistent with both
    # Cite Them Right and OW SGH. The default name {redaktorzy} gives the safe
    # form — a profile that forgets about {redaktorzy_w_opisie} gets a correct
    # notation, not the other way round.
    fields["editors"] = format_people(record["editors"], profile, language)
    reverse = profile.get("authors", {}).get(
        "initials_before_surname_inline", False)
    fields["editors_in_description"] = format_people(
        record["editors"], profile, language, reversed_=reverse)
    fields["author_or_institution"] = fields["authors"] or record["institution"]
    # Institution as the series publisher — empty when the SAME institution
    # already stands in the author position. Without this a working paper with
    # no personal author printed it twice: „NBER (2004), Tytuł, Working Paper
    # 10808, NBER.”
    fields["issuing_institution"] = record["institution"] if fields["authors"] else ""
    fields["ed_marker"] = _editor(record, profile, language)
    fields["in_marker"] = _by_language(profile.get("in_collective", {}), language) or "[w:]"
    fields["translator"] = _translator(record, profile, language)
    fields["volume_issue"] = _volume_issue(record, profile, language)
    fields["pages"] = _pages(record, profile, language)
    fields["journal"] = _journal(record, profile, language)
    fields["edition"] = _edition(record, profile, language)
    fields["imprint"] = _imprint(record, profile)
    fields["version"] = record["edition"]   # version number, without „wyd.”
    fields["access_date"] = _access_date(record["access_date"], profile)

    year_settings = profile.get("year", {})
    year = (f"{record['year']}{record['suffix']}" if record["year"]
            else year_settings.get("no_date", "b.d."))
    # For classics the reference „(Smith, 1954)” dates the thought to the middle
    # of the 20th century. A two-date form is accepted in the author–date system
    # and that solves it.
    if record["original_year"]:
        year = f"{record['original_year']}/{year}"
    fields["year"] = year

    if record["doi"]:
        # A DOI pasted as a full address gave „https://doi.org/https://doi.org/…”.
        doi_number = re.sub(r"^\s*(?:https?://(?:dx\.)?doi\.org/|doi:\s*)", "",
                            record["doi"].strip(), flags=re.I)
        fields["doi"] = profile.get("doi", {}).get(
            "template", "https://doi.org/{doi}").format(doi=doi_number)
    if record["url"]:
        fields["url"] = profile.get("url", {}).get(
            "template", "{url}").format(url=record["url"])
    # Cite Them Right treats a DOI as the persistent identifier: for a PUBLISHED
    # item it makes the access date unnecessary (`access_date_with_doi: false`) and
    # stands in for the URL (`suppresses_url`), so the entry carries one
    # availability statement, not two „Available at:”. An in-press/preprint version
    # may still change, so a non-empty status keeps the access date. Styles that set
    # neither flag are untouched (byte-for-byte the old behaviour).
    # ONLY when the DOI will actually be printed: a type whose template has no
    # {doi} slot (book, thesis, webpage, software…) cannot show the DOI, so
    # suppressing the URL/access date there would drop the record's only locator
    # silently — the regression a global application of the flags would introduce.
    doi_cfg = profile.get("doi", {})
    doi_shown = bool(record["doi"]) and "{doi}" in profile.get(
        "templates", {}).get(record.type_, "")
    if (doi_shown and doi_cfg.get("access_date_with_doi") is False
            and not (record["status"] or "").strip()):
        fields["access_date"] = ""
    if doi_shown and doi_cfg.get("suppresses_url"):
        fields["url"] = ""
    # Affirmative in ANY shipped language ("tak"/"yes"), so an English sheet's
    # act composes "as amended" exactly as a Polish "tak" does (fork C). At pl the
    # accepted set is just {"tak"}, so this is byte-for-byte the old behaviour.
    fields["as_amended"] = (profile.get("legal_acts", {}).get("as_amended", " ze zm.")
                       if is_affirmative(record["as_amended"]) else "")
    fields["gazette"] = _gazette(record, profile)
    return fields


def _gazette(record: Record, profile: dict) -> str:
    """Prepends the gazette name when the cell holds only the entry's address.

    The profile declares „Dz.U.” and „Dz.Urz. UE”, but the code did not read
    these keys, so the gazette name had to be entered by hand for every act —
    and when someone entered just „poz. 1145”, it came out „(poz. 1145)” with no
    indication of what this item is in. We prepend only when the name is not yet
    there: whoever entered a full gazette reference keeps their notation intact.
    """
    value = (record["gazette"] or "").strip()
    if not value:
        return ""
    settings = profile.get("legal_acts", {})
    name = (settings.get("gazette_eu", "Dz.Urz. UE")
            if record.type_ == "legal_act_eu"
            else settings.get("gazette_pl", "Dz.U."))
    if not name:
        return value
    # „Dz.U.”, „Dz. U.”, „Dz.Urz.”, „M.P.” — any gazette reference already present
    if re.match(r"\s*(?:Dz\.\s?U(?:rz)?\.|M\.\s?P\.|OJ\b|t\.j\.)", value, re.I):
        return value
    return f"{name} {value}"


# ================================================================ templates ==

def _optional_groups(template: str, fields: dict[str, str]) -> str:
    """Removes ⟨…⟩ groups in which any field is empty."""
    result, depth, buffer = [], 0, []
    for ch in template:
        if ch == OPEN:
            depth += 1
            if depth == 1:
                buffer = []
                continue
        elif ch == CLOSE and depth:
            depth -= 1
            if depth == 0:
                content = "".join(buffer)
                used = re.findall(r"\{(\w+)\}", content)
                if used and all(fields.get(p, "") for p in used):
                    result.append(content)
                continue
        (buffer if depth else result).append(ch)
    return "".join(result)


NBSP = " "

# Abbreviations after which a number must not be left alone at a line start.
_ABBREVS_BEFORE_NUMBER = (
    r"s|ss|str|pp|p|S|t|nr|Nr|no|No|vol|Vol|poz|art|z|Bd|H|iss|issue|"
    r"wyd|ed|edn|rozdz|cz|tab|ryc|rys")

# Single-letter conjunctions and prepositions. Polish typesetting does not leave
# them at the end of a line. That is custom, not a norm — hence the profile flag.
_SINGLE_LETTER_WORDS = "aiouwz"


def _nonbreaking_spaces(text: str, *, conjunctions: bool = True) -> str:
    """Inserts non-breaking spaces where a line break would do harm.

    Without this the typesetter tears initials apart („Smith C.” at a line end,
    „L. (2003)” at the start of the next), separates an abbreviation from a
    number and leaves single-letter conjunctions at a line end.
    """
    # initials: „C. L.” → „C. L.”; works also for „S.-J. K.”
    text = re.sub(r"(?<=\b\w\.) (?=\w\.)", NBSP, text)
    # abbreviation + number: „Vol. 87”, „s. 9–12”, „nr 37”
    text = re.sub(rf"\b({_ABBREVS_BEFORE_NUMBER})\.? (?=[0-9IVXLC])",
                   lambda m: m.group(0)[:-1] + NBSP, text)
    if conjunctions:
        text = re.sub(rf"(?<=[\s(„])([{_SINGLE_LETTER_WORDS}]) ",
                       lambda m: m.group(1) + NBSP, text, flags=re.I)
    return text


def _without_identity(record: Record) -> bool:
    """The entry has neither an author, nor an institution, nor a title.

    The validator reports this as an error, but errors do not block generation,
    so the composition has to be sensible. Without this it came out „(b.d.),
    http://…” — just the parenthesis with the year, nothing before it, which
    looks like a crash.
    """
    return not any(record[field_key] for field_key in
                   ("authors", "editors", "institution", "title"))


def compose_entry(record: Record, profile: dict) -> list[Fragment]:
    """Record → list of text fragments with an italic flag."""
    # The listing's own words follow the OUTPUT language (the profile's
    # document_language), not the entry's language — the same rule that already
    # governs the templates and the single-letter conjunctions below. These two
    # fallbacks were the last Polish literals pinned regardless of it.
    lang = profile.get("document_language", "pl")
    template = profile.get("templates", {}).get(record.type_)
    if not template:
        return [Fragment(f"{t('compose.no_template', lang, type=record.type_)} "
                         f"{record['title']}")]

    if _without_identity(record):
        fields = build_fields(record, profile)
        leftovers = [fields.get(p, "") for p in ("url", "gazette", "doi")]
        content = next((r for r in leftovers if r), "") or t("compose.no_data",
                                                             lang)
        access_date = fields.get("access_date", "")
        return [Fragment(f"{content} {access_date}".strip().rstrip(".") + ".")]

    fields = build_fields(record, profile)
    text = _optional_groups(template, fields)
    text = re.sub(r"\{(\w+)\}", lambda m: fields.get(m.group(1), ""), text)

    fragments: list[Fragment] = []
    for piece in re.split(r"(\*[^*]*\*)", text):
        if not piece:
            continue
        italic = piece.startswith("*") and piece.endswith("*")
        fragments.append(Fragment(piece.strip("*") if italic else piece,
                                   italic))

    ready = _tidy_fragments(fragments)
    micro = profile.get("microtypography", {})
    if micro.get("nonbreaking_spaces", True):
        conjunctions = micro.get("single_letter_conjunctions",
                                 profile.get("document_language", "pl") == "pl")
        ready = [Fragment(_nonbreaking_spaces(f.text, conjunctions=conjunctions),
                          f.italic) for f in ready]
    return ready


def _tidy_fragments(fragments: list[Fragment]) -> list[Fragment]:
    """Cleaning punctuation while preserving italic boundaries."""
    merged: list[Fragment] = []
    for fragment in fragments:
        if not fragment.text:
            continue
        if merged and merged[-1].italic == fragment.italic:
            merged[-1] = Fragment(merged[-1].text + fragment.text,
                                  fragment.italic)
        else:
            merged.append(fragment)

    cleaned = [Fragment(_tidy_part(f.text), f.italic)
               for f in merged]
    return _fix_seams([f for f in cleaned if f.text])


def _tidy_part(text: str) -> str:
    text = re.sub(r"\s+", " ", text)
    # A mandatory field left empty leaves its literal brackets behind — a bare
    # „()” in a legal act with no gazette. The optional-group tidy strips ⟨…⟩
    # groups, but literal pairs in a template only reach here, so scrub them (and
    # the space they leave before the following punctuation) on the entry path.
    text = re.sub(r"\(\s*\)|\[\s*\]|„\s*”|\"\s*\"", "", text)   # empty pairs
    text = re.sub(r"\s+([,.;:)\]])", r"\1", text)               # space before punct
    text = re.sub(r"([,;:])(\s*[,;:])+", r"\1", text)
    # The period wins over the comma when a field lying between them dropped
    # out: „[preprint], . Available at:” → „[preprint]. Available at:”. The
    # optional-group tidy-up has this rule from the start, but a comma coming
    # from the template rather than from a group only reached here and passed on.
    text = re.sub(r"[,;:]\s*\.", ".", text)
    # A period does not accumulate with a question or exclamation mark (PWN).
    text = re.sub(r"([?!])\.", r"\1", text)
    # An abbreviation period absorbs the sentence period: „3rd ed..” → „3rd ed.”.
    # The „no period before” condition protects an ellipsis in the title, and at
    # the same time catches cases the letter condition let through: „pp. 1–20..”
    # after a digit and „'Tytuł'..” after a quote — both came out of templates
    # that put a period both before an optional group and after it.
    text = re.sub(r"(?<!\.)\.\.(?=\s|$)", ".", text)
    return text


def _fix_seams(fragments: list[Fragment]) -> list[Fragment]:
    """Removes doubled punctuation and spaces at the seams of fragments."""
    result: list[Fragment] = []
    for fragment in fragments:
        text = fragment.text
        if result:
            prev = result[-1].text
            if prev.rstrip().endswith((",", ";", ":")) and \
                    text.lstrip().startswith((",", ";", ":")):
                text = text.lstrip(" ,;:")
                text = " " + text if text else ""
            if prev.endswith(" ") and text.startswith(" "):
                text = text.lstrip()
            # A title ending in a question mark does not need a period yet.
            if prev.rstrip().endswith(("?", "!")) and                     text.lstrip().startswith("."):
                text = text.lstrip()[1:]
        if text:
            result.append(Fragment(text, fragment.italic))
    if result:
        result[0] = Fragment(result[0].text.lstrip(" ,;:."), result[0].italic)
        last = result[-1].text.rstrip()
        if len(result) > 1 and result[-2].text.rstrip().endswith(("?", "!"))                 and last == ".":
            result.pop()
            last = result[-1].text.rstrip()
        if not last.endswith((".", "!", "?")):
            last += "."
        last = re.sub(r",\s*\.$", ".", last)
        result[-1] = Fragment(last, result[-1].italic)
    return [f for f in result if f.text]


# =============================================================== ordering ==

def _strip_foreign_diacritics(text: str, own: set[str]) -> str:
    """Strips FOREIGN diacritics, keeps our own.

    PWN guidance: letters differing only by a foreign diacritic are treated as
    the base letter, so „Bäcker” sorts like „Backer”. Polish diacritics are not
    affected — „ą” is a separate letter after „a” per PN-80/N-01223.
    """
    result = []
    for ch in text:
        if ch in own:
            result.append(ch)
            continue
        decomposed = unicodedata.normalize("NFD", ch)
        base = "".join(c for c in decomposed
                       if not unicodedata.combining(c))
        result.append(base or ch)
    return "".join(result)


def alphabetic_key(text: str, alphabet: str) -> tuple:
    """Ordering per PN-80/N-01223 — ą after a, ł separately after l, ż after ź.

    System and Word sorting breaks this rule under non-Polish settings, so we
    compute it with our own table.
    """
    positions = {znak: i for i, znak in enumerate(alphabet)}
    cleaned = _strip_foreign_diacritics((text or "").casefold(),
                                    set(alphabet))
    key = []
    for ch in cleaned:
        if ch in positions:
            key.append(positions[ch])
        elif ch.isalnum():
            key.append(len(alphabet) + ord(ch))
    return tuple(key)


def _first_surname(record: Record) -> str:
    for field in ("authors", "editors"):
        people, _ = split_people(record[field], record.get("language", "pl"))
        if people:
            return surname_sort_key(people[0].surname)
    return record["institution"] or record["title"]


def _person_count(record: Record) -> int:
    people, _ = split_people(record["authors"] or record["editors"],
                             record.get("language", "pl"))
    return len(people)


def sort_records(records: list[Record], profile: dict) -> list[Record]:
    alphabet = profile.get("sorting", {}).get(
        "alphabet", "abcdefghijklmnopqrstuvwxyz")

    def key(r: Record):
        return (alphabetic_key(_first_surname(r), alphabet),
                0 if _person_count(r) <= 1 else 1,   # solo works first
                r["year"] or "9999",
                r["suffix"],
                alphabetic_key(r["title"], alphabet))

    return sorted(records, key=key)


def _citation_key(record: Record) -> tuple[str, ...]:
    """The set of surnames by which an entry is cited in the text.

    It is this that decides a collision, not the first surname alone.
    „(Adamska, 2013)” and „(Adamska i Mączyńska, 2013)” are two different
    references, so the a/b letters are redundant there — and earlier they
    appeared, because the grouping went by the first surname.
    """
    for field in ("authors", "editors"):
        people, _ = split_people(record[field], record.get("language", "pl"))
        if people:
            return tuple(surname_sort_key(o.surname).casefold()
                         for o in people)
    return ((record["institution"] or record["title"]).casefold(),)


def entry_fingerprint(r: Record) -> str:
    """Normalized identity of an entry: authors, year, title.

    By this we recognize a repeated row. We normalize letter case and runs of
    whitespace, so that a difference in a space does not hide a duplicate.
    """
    # `_citation_key` returns a tuple, hence repr: we compare identities,
    # not text to display, so it is enough that they are distinguishable.
    czesci = [repr(_citation_key(r)), r["year"] or "",
              " ".join((r["title"] or "").lower().split()),
              " ".join((r["subtitle"] or "").lower().split())]
    return "".join(czesci)


def assign_suffixes(records: list[Record], profile: dict) -> None:
    """Appends a/b/c where the same reference would point to two entries.

    The letters are assigned AFTER the alphabetical ordering of titles, not in
    entry order — that is what both Cite Them Right and Polish practice require.
    Since the listing's last sort key is the title, the letters then come out
    ascending in display order as well.
    Records with a manually entered suffix are left untouched.
    """
    alphabet = profile.get("sorting", {}).get(
        "alphabet", "abcdefghijklmnopqrstuvwxyz")
    groups: dict[tuple, list[Record]] = {}
    for r in records:
        if r["year"]:
            groups.setdefault((_citation_key(r), r["year"]), []).append(r)

    for group in groups.values():
        if len(group) < 2 or any(r["suffix"] for r in group):
            continue
        # A letter is meant to mean „another work by the same author from the
        # same year”. Identical entries are not different works but a repetition
        # of the same row, and the letter would tell the reader something untrue:
        # three duplicated rows came out as 2006a, 2006b, 2006c, and the
        # reference „(Kowalski, 2006b)” would point to an entry that does not
        # exist. So we group by content fingerprint and the letter goes to the
        # fingerprint, not the row.
        by_content: dict[str, list[Record]] = {}
        for r in group:
            by_content.setdefault(entry_fingerprint(r), []).append(r)
        if len(by_content) < 2:
            continue
        order = sorted(
            by_content.values(),
            key=lambda items: alphabetic_key(items[0]["title"], alphabet))
        for i, identical in enumerate(order):
            for record in identical:
                record.data["suffix"] = chr(ord("a") + i)


def assign_sections(records: list[Record], profile: dict) -> dict[str, list[Record]]:
    """Splits records into listing sections, honoring manual exceptions."""
    profile_sections = profile.get("sections", {})
    order = profile_sections.get("order", ["literatura"])
    names = profile_sections.get("names", {})
    assignment = profile_sections.get("type_assignment", {})

    type_to_section: dict[str, str] = {}
    default = order[0]
    for section_key in order:
        value = assignment.get(section_key)
        if value == "*":
            default = section_key
        elif isinstance(value, list):
            for type_ in value:
                type_to_section[type_] = section_key

    by_name = {names.get(k, k).casefold(): k for k in order}
    result: dict[str, list[Record]] = {k: [] for k in order}
    for record in records:
        forced = by_name.get(record["section"].casefold())
        section_key = forced or type_to_section.get(record.type_, default)
        result.setdefault(section_key, []).append(record)
    return result


# Rank of legal acts: the lower, the further down in the listing. The hierarchy
# of sources of law decides, not the alphabet — in the legal-acts section the
# order is the only information the arrangement carries.
_ACT_RANK: list[tuple[str, int]] = [
    (r"\btraktat", 0),
    (r"\bkonstytucj", 1),
    (r"\brozporządzenie\s*\(?(?:we|ue|ewg)\b|\brozporządzenie\s+(?:parlamentu|rady)", 2),
    (r"\bdyrektywa", 3),
    (r"\bdecyzja", 4),
    (r"\bustawa", 5),
    (r"\brozporządzenie", 6),
    (r"\bkomunikat|\bzalecenie|\bwytyczne", 7),
]


def _act_rank(record: Record) -> int:
    title = (record["title"] or "").casefold()
    for pattern, rank in _ACT_RANK:
        if re.search(pattern, title):
            return rank
    return 9


def _act_year(record: Record) -> int:
    if record["year"].isdigit():
        return int(record["year"])
    years = re.findall(r"\b(1[89]\d\d|20\d\d)\b", record["title"] or "")
    return int(years[-1]) if years else 0


def sort_acts(records: list[Record]) -> list[Record]:
    """Rank, then date descending. Implements `sekcje.sortowanie_aktow`.

    The key was declared in the profile but unhandled, so acts sorted
    alphabetically by title and it came out 2006 → 1964 → 1997.
    """
    return sorted(records, key=lambda r: (_act_rank(r), -_act_year(r),
                                          r["title"]))


def build_listing(records: list[Record], profile: dict) -> list[tuple[str, list]]:
    """Finished listing: a list of (section name, list of entries as fragments)."""
    assign_suffixes(records, profile)
    profile_sections = profile.get("sections", {})
    names = profile_sections.get("names", {})
    by_rank = profile_sections.get("acts_sorting") == ACTS_SORTING_RANK
    act_types = set(profile_sections.get("type_assignment", {})
                    .get(ACTS_SECTION_SLUG) or ())

    result = []
    for section_key, group in assign_sections(records, profile).items():
        if not group:
            continue
        if by_rank and act_types and all(r.type_ in act_types for r in group):
            ordered = sort_acts(group)
        else:
            ordered = sort_records(group, profile)
        entries = [compose_entry(r, profile) for r in ordered]
        result.append((names.get(section_key, section_key), entries))
    return result


def as_text(fragments: list[Fragment]) -> str:
    return "".join(f.text for f in fragments)


def as_markdown(fragments: list[Fragment]) -> str:
    return "".join(f"*{f.text}*" if f.italic else f.text for f in fragments)
