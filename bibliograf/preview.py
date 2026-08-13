"""Data → HTML preview of a listing, shared by every front end.

The local page (`server.py`) and the browser build (`web/app.py`) must show the
same on-page preview: the composed listing, rendered exactly as it will read in
Word, built from the SAME fragments the .docx is made of. Keeping that render in
one place means the browser preview inherits numbering fidelity for free and can
never drift from the local one.

Both functions are pure `listing → str`: no I/O, no request state, no transport.
`listing` is the engine's own contract — `compose.build_listing` returns
`list[tuple[section_name, list[entry]]]`, each `entry` a `list[Fragment]` with an
`.italic` flag and `.text`. That is the whole input surface, so this module has no
dependency beyond the standard library's `html` escaper.

These two functions were lifted verbatim out of `server.py` (byte-for-byte; the
`test_render_golden` suite freezes what the local page emits and proves the move
changed nothing). `server.py` now imports them from here.
"""

from __future__ import annotations

import html


def _fragments_html(fragments) -> str:
    """Fragments with an italic flag → HTML. The same input the docx is made of."""
    return "".join(
        (f"<em>{html.escape(f.text)}</em>" if f.italic else html.escape(f.text))
        .replace(" ", "&nbsp;") for f in fragments)


def _listing_html(listing, prof: dict, only: set[int] | None = None,
                  collapse_after: int | None = None) -> str:
    """Data → the on-page preview HTML.

    `collapse_after`, when set, tags every entry past the Nth with the class
    `rest`, so a CSS-only toggle (the browser build wraps this with an
    `#all-entries` checkbox and a „show the rest” label, exactly like the notes
    table) can hide them until asked. Position only — no wording here, so this
    function stays a pure `listing → str` with no i18n dependency; the caller
    supplies the toggle chrome and its text."""
    numbering = prof.get("numbering", {})
    numbered = bool(numbering.get("enabled"))
    continuous = bool(numbering.get("continuous_across_sections"))
    many = len(listing) > 1
    parts, counter, emitted = [], 0, 0
    for section_name, entries in listing:
        if not continuous:
            counter = 0
        shown = []
        for fragments in entries:
            counter += 1
            if only is None or counter in only:
                shown.append((counter, fragments))
        if not shown:
            continue
        if many:
            parts.append(f"<h3>{html.escape(section_name)}</h3>")
        css_class = "listing" if numbered else "listing listing-no-numbers"
        for number, fragments in shown:
            emitted += 1
            rest = (" rest" if collapse_after is not None
                    and emitted > collapse_after else "")
            parts.append(f'<ol class="{css_class}{rest}" start="{number}">'
                         f"<li>{_fragments_html(fragments)}</li></ol>")
    return "\n".join(parts)
