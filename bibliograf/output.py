"""Writing the finished listing to a file: Word, plain text, Markdown.

The docx file defines its own styles and does not assume any external template
is present — the suite is meant to be self-contained. A template can optionally
be given so the listing inherits the look of an existing document.
"""

from __future__ import annotations

from pathlib import Path

from .compose import Fragment, as_markdown, as_text

FONT = "Times New Roman"
SIZE_PT = 12
HEADING_COLOR = "00404A"
INDENT_CM = 0.75


# ==================================================================== docx ==

def to_docx(listing: list[tuple[str, list[list[Fragment]]]], path: str | Path,
            *, profile: dict, title: str = "Bibliografia",
            template: str | Path | None = None,
            profile_name: str = "") -> Path:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt, RGBColor

    doc = Document(str(template)) if template else Document()
    if template:
        # A template is sometimes a full document — we take its styles, not text.
        for paragraph in list(doc.paragraphs):
            paragraph._element.getparent().remove(paragraph._element)

    numbering = profile.get("numbering", {})
    numbered = bool(numbering.get("enabled"))
    number_pattern = numbering.get("template", "{n}.")
    continuous = bool(numbering.get("continuous_across_sections"))

    style = _entry_style(doc, numbered)

    if title:
        _heading(doc, title, level=1, size=16)

    counter = 0
    many_sections = len(listing) > 1
    for section_name, entries in listing:
        if many_sections:
            _heading(doc, section_name, level=2, size=13,
                      space_before=14)
        if not continuous:
            counter = 0

        for fragments in entries:
            counter += 1
            paragraph = doc.add_paragraph(style=style)
            if numbered:
                run = paragraph.add_run(number_pattern.format(n=counter) + "\t")
                run.font.name, run.font.size = FONT, Pt(SIZE_PT)
            for fragment in fragments:
                run = paragraph.add_run(fragment.text)
                run.font.name = FONT
                run.font.size = Pt(SIZE_PT)
                run.italic = fragment.italic

    # A stamp in the file's properties. Someone will rename or copy the file,
    # but the metadata stays — after a month it is the only way to establish
    # which style the listing was made with.
    if profile_name:
        # The metadata follows the OUTPUT language (the profile's
        # document_language), like the listing itself — before this it pinned
        # Polish, so an English bibliography still carried a Polish comment and a
        # „profil:" category, breaking the English identity.
        lang = profile.get("document_language", "pl")
        description = profile.get("_meta", {}).get("name", profile_name)
        # _meta.name may be a plain string or, for a style shipped in both
        # languages (Cite Them Right), a {pl, en} dict — resolve it to the output
        # language so the DOCX metadata carries the style NAME, not a dict repr.
        if isinstance(description, dict):
            description = (description.get(lang) or description.get("pl")
                           or next(iter(description.values()), profile_name))
        if lang == "en":
            doc.core_properties.comments = (
                f"Bibliography generated with the “{profile_name}” profile "
                f"({description}).")
            doc.core_properties.category = f"profile:{profile_name}"
        else:
            doc.core_properties.comments = (
                f"Bibliografia wygenerowana profilem „{profile_name}” "
                f"({description}).")
            doc.core_properties.category = f"profil:{profile_name}"

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)
    return path


def _heading(document, text: str, *, level: int, size: int,
              space_before: int = 0):
    """A heading on Word's heading style, not on a bold paragraph.

    A plain bold paragraph does not enter the table of contents and does not
    take on the dissertation template's typography — after pasting it has to be
    restyled by hand and the last section is the easiest to forget.
    """
    from docx.shared import Pt, RGBColor

    try:
        paragraph = document.add_paragraph(style=f"Heading {level}")
    except KeyError:                                        # pragma: no cover
        paragraph = document.add_paragraph()
    run = paragraph.add_run(text)
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = True
    run.font.color.rgb = RGBColor.from_string(HEADING_COLOR)
    if space_before:
        paragraph.paragraph_format.space_before = Pt(space_before)
    paragraph.paragraph_format.space_after = Pt(6)
    return paragraph


def _entry_style(document, numbered: bool):
    """Entry paragraph style — with a hanging indent, so that later lines are
    aligned to the content, not to the number."""
    from docx.enum.style import WD_STYLE_TYPE
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.shared import Cm, Pt

    name = "Bibliografia"
    if name in [s.name for s in document.styles]:
        style = document.styles[name]
    else:
        style = document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    style.font.name = FONT
    style.font.size = Pt(SIZE_PT)

    para_format = style.paragraph_format
    para_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para_format.space_after = Pt(6)
    para_format.line_spacing = 1.15
    para_format.left_indent = Cm(INDENT_CM)
    para_format.first_line_indent = Cm(-INDENT_CM)
    if numbered:
        para_format.tab_stops.add_tab_stop(Cm(INDENT_CM),
                                           WD_TAB_ALIGNMENT.LEFT)
    return name


# =================================================== czysty tekst i Markdown ==

def to_text(listing, path: str | Path, *, profile: dict,
              title: str = "Bibliografia", markdown: bool = False) -> Path:
    numbering = profile.get("numbering", {})
    numbered = bool(numbering.get("enabled"))
    number_pattern = numbering.get("template", "{n}.")
    continuous = bool(numbering.get("continuous_across_sections"))
    render = as_markdown if markdown else as_text

    lines: list[str] = []
    if title:
        lines += [f"# {title}" if markdown else title.upper(), ""]

    counter = 0
    many_sections = len(listing) > 1
    for section_name, entries in listing:
        if many_sections:
            lines += [f"## {section_name}" if markdown else section_name, ""]
        if not continuous:
            counter = 0
        for fragments in entries:
            counter += 1
            prefix = (number_pattern.format(n=counter) + " ") if numbered else ""
            lines.append(prefix + render(fragments))
        lines.append("")

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")
    return path
