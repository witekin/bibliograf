# Style profiles — guide

A profile is a JSON file describing **how** a bibliographic entry should look.
The data (authors, titles, years) lives in the Excel sheet; the writing rules
live here. The same sheet passed through a different profile yields a
bibliography in a different style — and that is the point: a source base filled
in once serves a dissertation, an article for journal A and an article for
journal B.

**Do not edit the rules in the generator's code.** If something cannot be
expressed by a profile, that is a gap in the profile, not a reason to write an
exception into the code.

---

## 1. Files in this directory

| File | Role |
|---|---|
| `sgh-oik-pl.json` | default profile — OiK typography, year next to the surname |
| `sgh-oik-en.json` | English-output sibling of `sgh-oik-pl` (inherits it) |
| `sgh-oficyna-pl.json` | the literal patterns of the SGH Publishing House |
| `cite-them-right-13-en.json` | Harvard in its British variant |
| `EXAMPLE-override.json` | template for a new profile via inheritance; **not verified**, meant to be rewritten |
| `GUIDE.md` | this file |

---

## 2. How to run with a chosen profile

The profile is resolved in this order, strongest first:

1. the profile passed on the command line,
2. the `profil` cell in the `Ustawienia` sheet,
3. `sgh-oik-pl` as the final default.

Several outputs can be generated from one base — the same data, different
styles.

Checking a profile on its own is, for now, available only from Python:

```bash
python -c "from bibliograf import profile; print(profile.schema_divergences() or 'no divergences')"
```

It checks whether the fields used in templates exist in the sheet schema and
whether the schema does not allow fields that no profile uses. There is no
separate command-line check yet.

---

## 3. Inheritance — how to make a new profile

A new profile lists **only the differences**. It takes the rest from its parent:

```json
{
  "_meta": { "name": "Journal X", "status": "verified 2026-08-02" },
  "_inherits": "sgh-oik-pl.json",

  "numbering": { "enabled": false },
  "access":    { "template": "[accessed: {date}]" }
}
```

Merging is **deep**: `{"access": {"template": "..."}}` replaces only the
`template`, while `date_format` and `label` stay from the parent. To reset a list
element, give the whole list anew — lists do not merge, they replace.

An inheritance chain may have many links, but a cycle is an error and the
generator reports it.

**Rule of thumb:** if a new profile has more than a dozen or so overrides, it
probably belongs to a different typographic family and is better given its own
base file than inherited with a stretch.

---

## 4. The template language

A template is a string with three constructs:

| Notation | Meaning |
|---|---|
| `{field}` | insert the value of a sheet field |
| `*...*` | italics (everything between the asterisks) |
| `⟨...⟩` | optional group — **disappears entirely** when any field inside is empty |

An optional group also covers the adjoining punctuation, and that is its point.
In `…{place}⟨, {pages}⟩.` a missing page removes the comma as well, so the entry
ends with a period and no dangling comma. This is the most common trap when
writing a new template — always pull the punctuation inside the brackets.

Italics are not a string. The generator returns a list of fragments with an
italic flag, and the output layer turns them into runs in Word, into
`*asterisks*` in Markdown, or into plain text. That is why a `*` in a template
never reaches the result literally.

---

## 5. Fields available in templates

Fields come straight from the sheet columns, apart from a few computed ones.

**From the sheet:** `authors`, `editors`, `institution`, `year`, `suffix`,
`title`, `subtitle`, `container_title`, `journal`, `volume`, `issue`, `pages`,
`edition`, `publisher`, `place`, `series`, `translator`, `doi`, `url`,
`access_date`, `publication_date`, `thesis_type`, `awarding_institution`,
`conference`, `conference_place`, `conference_date`, `standard_number`,
`repository`, `gazette`, `language`.

**Computed by the generator:**

| Field | Where it comes from |
|---|---|
| `{ed_marker}` | `(red.)` / `(eds.)` / `(Hrsg.)` — from the `editor` section, by `language` and the number of editors |
| `{in_marker}` | `[w:]` / `[in:]` — from the `in_collective` section, by `language` |
| `{volume_issue}` | composed from `volume` and `issue` per the `volume_issue` section and `language` |
| `{pages}` | with the `s.` / `pp.` prefix and an en dash, per the `pages` section and `language` |
| `{journal}` | the name wrapped in the quotation marks proper to `language` |
| `{author_or_institution}` | `authors`, and when empty — `institution` |
| `{as_amended}` | `" ze zm."` when marked in the sheet, otherwise empty |

The `language` field from the sheet drives the choice of variant wherever the
profile has `pl` / `en` / `de` sub-sections. Thanks to this an English entry
gets `pp.` and `(eds.)`, and a Polish one `s.` and `(red.)`, without a separate
profile.

---

## 6. Profile sections

| Key | What it sets |
|---|---|
| `_meta` | description for the chooser and the provenance of the rules — does not affect the output. Fields read by the profile view: `name`, `in_one_sentence`, `choose_when`, `requires`, `recognize_by`, `one_departure_from_source`. Provenance keys (do not affect the output): `sources`, `version`, `status`, `note_on_sources`, `interpretations`, `user_decisions` |
| `_inherits` | the parent file name |
| `citation` | brackets, separators, shortening threshold, order of works within one bracket |
| `authors` | surname and initials format, separators, whether the listing names everyone, prefixes ignored in sorting |
| `year` | brackets, position relative to the authors, how a missing date is written |
| `italics` | the list of fields set in italics |
| `journal` | quotation marks per language, whether italics |
| `pages` | abbreviations per language, dash, position |
| `volume_issue`, `edition` | notations per language |
| `editor`, `in_collective` | markers per language, editor's position in a chapter |
| `publisher_place` | order and separator |
| `access`, `doi` | formulas and date formats |
| `legal_acts` | gazettes, `t.j.`, `ze zm.`, act date format |
| `sorting` | alphabet and the order of keys |
| `sections` | division of the bibliography, names, type assignment |
| `numbering` | whether to number, in what format |
| `templates` | one template per source type |
| `mandatory_fields` | one list per source type; drives the validator |

---

## 7. Things that are easy to break

**Sorting.** The `sorting.alphabet` key implements PN-80/N-01223: `ą` is a
separate letter after `a`, `ł` a separate block after `l`, `ż` after `ź`. Do not
replace it with system sorting — under non-Polish settings Word and bibliography
managers break this order and Łapiński lands in the middle of the L block.

**Agreement of `templates` with `mandatory_fields`.** Every type must appear in
both. The validator checks this, but with manual editing it is easy to add a
type in only one place.

**Punctuation outside the optional group.** See section 4 — the most common
error.

**Changing a profile changes the look of the whole bibliography.** After each
edit, generate the output and review a dozen or so entries of different types
before you consider the matter closed.

---

## 8. Where the default profile's rules come from

Recorded in `_meta.sources` in the file itself, so they can be pointed to without
searching: the entry typography from a specific issue of *Organizacja i
Kierowanie*, the legal-act rules from the guidelines of the C.H. Beck publishing
house, the alphabetical order from PN-80/N-01223, the en dash from Wolański's
*Edycja tekstów*.

When creating a new profile, fill in `_meta.sources` the same way. In half a year
you will not remember why exactly this way — and when a supervisor or an editor
asks, the answer should be in the file, not in your memory.
