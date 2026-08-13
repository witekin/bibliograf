r"""Strip developer comments from the SERVED www bundle — a build step, not a
manual pass.

Why this exists: the browser bundle (index.html + js/*.js) is public source. Anyone
can View Source. The engine's own files stay fully commented for maintainers; this
module removes those comments from the COPIES the build writes into build/www/, so
the shipped tree carries no dev prose. Because it runs inside `build_www.py`, any
future change in the main repo is stripped automatically at build time — nobody has
to remember to clean anything by hand.

Correctness over cleverness. A regex strip is a footgun: `//` lives inside strings
(`"a//b"`), template literals and regex literals (`/\.xlsx$/i`). So `strip_js` is a
real character scanner that tracks single/double/backtick strings (with `${...}`
code nesting), regex literals (via the previous-significant-token heuristic), and
escapes — and only removes text it knows is a comment. `strip_css` does the same for
CSS block comments, skipping quoted strings.

The `comments_only_*` functions are the INVERSE: they keep comment text and blank
everything else (code, strings, regex) to spaces while preserving newlines, so a
leak scanner can run identity/PII patterns over ONLY the comment content with exact
line numbers. Used by a leak scanner, which must NOT ban comments (committed source
is GPL source — comments wanted) but MUST catch PII inside them.

Whitespace-only lines left where a full-line comment stood are dropped; a comment
between code becomes a single space so tokens never join. Nothing inside a string is
ever touched, so multi-line template literals survive verbatim.

Stdlib only. Dev tool; validated by the build's browser e2e and a comment-free
assertion in build_www.py.
"""

from __future__ import annotations

# A `/` opens a REGEX literal (not division) when the previous significant token is
# one of these single chars ...
_REGEX_PREV_CHARS = set("([{,;:=!?&|^~*%<>+-")
# ... or one of these keywords (an expression is expected after them).
_REGEX_PREV_WORDS = {
    "return", "typeof", "instanceof", "in", "of", "new", "delete", "void",
    "do", "else", "yield", "await", "case",
}
_WORD_CHARS = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_$")


def _last_word(text: str) -> str:
    """The identifier/keyword ending the emitted output (for regex disambiguation)."""
    j = len(text)
    while j > 0 and text[j - 1] in _WORD_CHARS:
        j -= 1
    return text[j:]


def _regex_allowed(out: list[str]) -> bool:
    """Would a `/` here begin a regex literal rather than a division operator?
    Decided from the previous significant (non-space) character/word already emitted."""
    k = len(out) - 1
    while k >= 0 and out[k].isspace():
        k -= 1
    if k < 0:
        return True
    prev = out[k]
    if prev in _REGEX_PREV_CHARS:
        return True
    if prev in _WORD_CHARS and not prev.isdigit():
        return _last_word("".join(out[: k + 1])) in _REGEX_PREV_WORDS
    return False


def _regex_ctx(prev: str, word: str) -> bool:
    """Same decision as `_regex_allowed`, but from an explicit previous-significant
    char + trailing word (used by comments_only, which blanks code so it cannot look
    back through its own output)."""
    if prev == "":
        return True
    if prev in _REGEX_PREV_CHARS:
        return True
    if prev in _WORD_CHARS and not prev.isdigit():
        return word in _REGEX_PREV_WORDS
    return False


# --- index-only span finders (shared by strip and comments_only) --------------

def _end_string(src: str, i: int) -> int:
    """Index just past the closing quote of the '…' or \"…\" at src[i]."""
    quote = src[i]
    i += 1
    n = len(src)
    while i < n:
        c = src[i]
        if c == "\\" and i + 1 < n:
            i += 2
            continue
        i += 1
        if c == quote:
            return i
    return i


def _end_template(src: str, i: int) -> int:
    """Index just past the closing backtick of the `…` template at src[i], stepping
    over `${ … }` substitutions (nested braces and strings tracked)."""
    i += 1
    n = len(src)
    while i < n:
        c = src[i]
        if c == "\\" and i + 1 < n:
            i += 2
            continue
        if c == "`":
            return i + 1
        if c == "$" and i + 1 < n and src[i + 1] == "{":
            i += 2
            depth = 1
            while i < n and depth:
                d = src[i]
                if d in "\"'":
                    i = _end_string(src, i)
                    continue
                if d == "`":
                    i = _end_template(src, i)
                    continue
                if d == "{":
                    depth += 1
                elif d == "}":
                    depth -= 1
                i += 1
            continue
        i += 1
    return i


def _end_regex(src: str, i: int) -> int:
    """Index just past a /…/flags regex literal at src[i] (handles escapes and
    character classes `[…]` where `/` does not end the pattern)."""
    i += 1
    n = len(src)
    in_class = False
    while i < n:
        c = src[i]
        if c == "\\" and i + 1 < n:
            i += 2
            continue
        i += 1
        if c == "[":
            in_class = True
        elif c == "]":
            in_class = False
        elif c == "/" and not in_class:
            while i < n and src[i].isalpha():
                i += 1
            return i
    return i


def _scan_string(src: str, i: int, out: list[str]) -> int:
    j = _end_string(src, i)
    out.append(src[i:j])
    return j


def _scan_template(src: str, i: int, out: list[str]) -> int:
    j = _end_template(src, i)
    out.append(src[i:j])
    return j


def _scan_regex(src: str, i: int, out: list[str]) -> int:
    j = _end_regex(src, i)
    out.append(src[i:j])
    return j


def _drop_line_comment(src: str, i: int, out: list[str]) -> int:
    """A `//` line comment was found in CODE context at src[i]. Remove it. If the
    physical line holds only this comment (all whitespace before it), drop the whole
    line, including its trailing newline. Otherwise strip the trailing whitespace
    between the code and the comment and keep the newline."""
    n = len(src)
    j = i
    while j < n and src[j] != "\n":
        j += 1
    nl = len(out) - 1
    while nl >= 0 and out[nl] != "\n":
        nl -= 1
    line_so_far = "".join(out[nl + 1:])
    if line_so_far.strip() == "":
        del out[nl + 1:]
        return j + 1 if j < n else j
    while out and out[-1] in " \t":
        out.pop()
    return j


def strip_js(src: str) -> str:
    """Return `src` with JavaScript comments removed, everything else byte-for-byte.
    Strings, template literals and regex literals are preserved verbatim."""
    out: list[str] = []
    i, n = 0, len(src)
    while i < n:
        c = src[i]
        if c in "\"'":
            i = _scan_string(src, i, out)
            continue
        if c == "`":
            i = _scan_template(src, i, out)
            continue
        if c == "/" and i + 1 < n:
            nxt = src[i + 1]
            if nxt == "/":
                i = _drop_line_comment(src, i, out)
                continue
            if nxt == "*":
                end = src.find("*/", i + 2)
                i = (end + 2) if end != -1 else n
                out.append(" ")
                continue
            if _regex_allowed(out):
                i = _scan_regex(src, i, out)
                continue
        out.append(c)
        i += 1
    return "".join(out)


def strip_css(src: str) -> str:
    """Return `src` with CSS block comments (`/* … */`) removed. Quoted strings are
    skipped so a `/*` inside `content: "…"` is never mistaken for a comment."""
    out: list[str] = []
    i, n = 0, len(src)
    while i < n:
        c = src[i]
        if c in "\"'":
            i = _scan_string(src, i, out)
            continue
        if c == "/" and i + 1 < n and src[i + 1] == "*":
            end = src.find("*/", i + 2)
            i = (end + 2) if end != -1 else n
            out.append(" ")
            continue
        out.append(c)
        i += 1
    return "".join(out)


def strip_html_css(html: str) -> str:
    """Strip CSS comments only INSIDE `<style>…</style>` blocks, leaving the rest of
    the document (SVG paths, markup, attributes) byte-for-byte. The browser page has
    no inline `<script>` and no HTML comments, so `<style>` is the only carrier."""
    out: list[str] = []
    lower = html.lower()
    pos = 0
    while True:
        start = lower.find("<style", pos)
        if start == -1:
            out.append(html[pos:])
            break
        open_end = html.find(">", start)
        if open_end == -1:
            out.append(html[pos:])
            break
        close = lower.find("</style>", open_end)
        if close == -1:
            out.append(html[pos:])
            break
        out.append(html[pos:open_end + 1])
        out.append(strip_css(html[open_end + 1:close]))
        out.append(html[close:close + len("</style>")])
        pos = close + len("</style>")
    return "".join(out)


# --- comment EXTRACTION (inverse of strip; for the private leak scanner) -------

def _blank(span: str) -> str:
    """Same length as `span`, newlines kept, every other char -> space. Preserves
    line/column positions so a scanner over the result reports correct line numbers."""
    return "".join("\n" if c == "\n" else " " for c in span)


def comments_only_js(src: str) -> str:
    """Same length as `src`: JS COMMENT text kept verbatim, everything else (code,
    strings, templates, regex) blanked to spaces (newlines preserved). Running an
    identity/PII regex on this hits ONLY comment content, with exact line numbers.
    The inverse of `strip_js`."""
    out: list[str] = []
    i, n = 0, len(src)
    prev = ""          # last significant CODE char (regex-vs-divide); ws skipped
    word = ""          # trailing identifier, for keyword-before-regex
    while i < n:
        c = src[i]
        if c in "\"'":
            j = _end_string(src, i)
            out.append(_blank(src[i:j]))
            i = j
            prev = "'"          # a string close -> division context
            word = ""
            continue
        if c == "`":
            j = _end_template(src, i)
            out.append(_blank(src[i:j]))
            i = j
            prev = "`"
            word = ""
            continue
        if c == "/" and i + 1 < n:
            nxt = src[i + 1]
            if nxt == "/":
                j = i
                while j < n and src[j] != "\n":
                    j += 1
                out.append(src[i:j])            # keep the comment verbatim
                i = j
                continue                        # prev/word unchanged
            if nxt == "*":
                end = src.find("*/", i + 2)
                j = (end + 2) if end != -1 else n
                out.append(src[i:j])            # keep the block comment (with newlines)
                i = j
                continue
            if _regex_ctx(prev, word):
                j = _end_regex(src, i)
                out.append(_blank(src[i:j]))
                i = j
                prev = "/"
                word = ""
                continue
        out.append("\n" if c == "\n" else " ")
        if not c.isspace():
            prev = c
            word = (word + c) if c in _WORD_CHARS else ""
        i += 1
    return "".join(out)


def comments_only_css(src: str) -> str:
    """Same length as `src`: CSS block-comment text kept, everything else blanked."""
    out: list[str] = []
    i, n = 0, len(src)
    while i < n:
        c = src[i]
        if c in "\"'":
            j = _end_string(src, i)
            out.append(_blank(src[i:j]))
            i = j
            continue
        if c == "/" and i + 1 < n and src[i + 1] == "*":
            end = src.find("*/", i + 2)
            j = (end + 2) if end != -1 else n
            out.append(src[i:j])
            i = j
            continue
        out.append("\n" if c == "\n" else " ")
        i += 1
    return "".join(out)


def comments_only_html(html: str) -> str:
    """Same length as `html`: keep HTML comments (`<!-- … -->`), and the comment text
    inside `<style>` (CSS) and `<script>` (JS) blocks; blank everything else. Covers
    every carrier a standalone view file could use."""
    out = [" "] * len(html)          # start fully blanked (newlines restored below)
    for idx, ch in enumerate(html):
        if ch == "\n":
            out[idx] = "\n"
    lower = html.lower()

    def keep(a: int, b: int, text: str) -> None:
        out[a:b] = list(text)

    # HTML comments.
    pos = 0
    while True:
        a = html.find("<!--", pos)
        if a == -1:
            break
        b = html.find("-->", a + 4)
        b = (b + 3) if b != -1 else len(html)
        keep(a, b, html[a:b])
        pos = b
    # <style> CSS comments and <script> JS comments.
    for tag, extractor in (("style", comments_only_css), ("script", comments_only_js)):
        pos = 0
        while True:
            s = lower.find("<" + tag, pos)
            if s == -1:
                break
            open_end = html.find(">", s)
            if open_end == -1:
                break
            close = lower.find("</" + tag + ">", open_end)
            if close == -1:
                break
            body = html[open_end + 1:close]
            keep(open_end + 1, close, extractor(body))
            pos = close + len(tag) + 3
    return "".join(out)
