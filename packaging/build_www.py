"""Build the self-hosted browser bundle: build/www/.

The www build is Bibliograf running ENTIRELY in the browser tab through Pyodide
(WASM) — no server, nothing uploaded. This assembler produces one directory,
`build/www/`, that works OFFLINE (opened from disk) and online (the same tree on
a host). The bundle is SELF-HOSTED end to end: the Pyodide runtime, every wheel,
the package and the landing are same-origin. There is NO `micropip` install from
the network and NO CDN — that is the whole point (privacy, a strict CSP, and
opening from a file:// with no connection at all).

Where each piece comes from:
  * Pyodide runtime — fetched ONCE at build time from the official CDN into
    build/www/pyodide/ (a build-time fetch is fine; the RUNTIME never touches the
    network). The `pyodide.js` loader carries a dead `cdn.jsdelivr` literal in a
    dev-only branch that our release build never takes; we neutralize it so the
    shipped tree has zero CDN strings.
  * lxml — a COMPILED WASM wheel, so it must come from Pyodide's own package set
    (loadPackage, resolved from a trimmed local lock, fetched same-origin).
  * openpyxl, et_xmlfile, python-docx, typing_extensions — PURE PYTHON, copied
    from the build venv straight into pkg.zip on the Python path. No wheels, no
    micropip: they are just imported. Copying from the venv (not PyPI) pins the
    exact versions the local test suite runs against.
  * bibliograf + profile + lang + web/app.py — mirrored into pkg.zip in the
    layout the package import expects (bibliograf/ with profile/ + lang/ siblings).
  * landing (index.html, css, js, favicon) — copied from web/.

Finally a ZERO-CDN assertion walks the whole tree: any real external URL
(cdn.jsdelivr, pypi.org, any fetchable host) fails the build. XML namespace URIs
(w3.org, openxmlformats, ...) are identifiers a browser never fetches and are
reported separately, not failed.

Dev tool. Python 3.11+ (dev machine 3.12). Stdlib only. Prints ASCII (cp1250).
Run from the repo root:  python packaging/build_www.py
"""

from __future__ import annotations

import io
import json
import os
import shutil
import sys
import sysconfig
import urllib.request
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "src"
# Where the shippable PACKAGE tree lives. The dev repo keeps sources under src/;
# the unified public repo has them at the root with no src/.
# One decision point, used everywhere the package and its data (profile, lang) are
# read, so BOTH layouts build from the same recipe. web/ and the packaging/ recipes
# sit at the root in both layouts and keep using ROOT.
PKG_ROOT = SRC if SRC.is_dir() else ROOT
WEB = ROOT / "web"
BUILD = ROOT / "build"
WWW = BUILD / "www"
PYODIDE_OUT = WWW / "pyodide"


class BuildError(Exception):
    """Build cannot proceed or the bundle failed an invariant. Always loud."""


def _require_layout() -> None:
    """Fail loud, BEFORE any package import, if PKG_ROOT does not hold the shippable
    tree. Guards both layouts (dev ROOT/src, unified public repo ROOT); a missing dir
    here would otherwise surface as a cryptic ImportError below or a bundle silently
    missing profile/lang."""
    missing = [name for name in ("bibliograf", "profile", "lang")
               if not (PKG_ROOT / name).is_dir()]
    if missing:
        raise BuildError(
            f"package layout not found under {PKG_ROOT}: missing {missing}. "
            f"Expected the package tree at ROOT/src (dev) or ROOT (unified public repo).")


_require_layout()

# The shared presentation source (design system + brand marks). Imported, not
# copied, so the www stylesheet and logo come from the SAME `bibliograf.styles`
# the local page inlines — one source of colour/branding for both front ends.
sys.path.insert(0, str(PKG_ROOT))
from bibliograf.styles import MARK_COLOR  # noqa: E402
# The page is rendered by the engine's own render_page (browser transport) — the
# SAME front end the local build uses, only its delivery blocks swapped — so the
# www landing has one source, not a hand-kept second layout.
from bibliograf import server  # noqa: E402
from bibliograf.i18n import DEFAULT_LANG  # noqa: E402

PYODIDE_VERSION = "0.26.4"
PYODIDE_BASE = f"https://cdn.jsdelivr.net/pyodide/v{PYODIDE_VERSION}/full"
CORE_FILES = ["pyodide.js", "pyodide.asm.js", "pyodide.asm.wasm",
              "python_stdlib.zip", "pyodide-lock.json"]

# Compiled (WASM) packages that must come from Pyodide's own set and load via
# loadPackage. Pure-python deps are NOT here — they ride in pkg.zip on sys.path.
WASM_PACKAGES = ["lxml"]

# Pure-python deps copied from the build venv into pkg.zip. Packages (dirs) and a
# single-module dep, kept apart because they are copied differently.
PURE_PACKAGES = ["openpyxl", "et_xmlfile", "docx"]
PURE_MODULES = ["typing_extensions"]

# Text-file extensions the zero-CDN scan reads. Binary payloads (wasm, zip, whl,
# images) are skipped: their bytes are not runtime-fetchable URLs.
TEXT_SUFFIXES = {".js", ".mjs", ".html", ".htm", ".css", ".json", ".py", ".txt",
                 ".md", ".svg"}
# Hosts that are XML/RDF NAMESPACE identifiers, never fetched by a browser. Found
# inside OOXML the engine writes and in SVG xmlns — reported, not failed.
INERT_HOSTS = ("www.w3.org", "schemas.openxmlformats.org", "schemas.microsoft.com",
               "purl.org", "ns.adobe.com", "www.iso.org", "sheetjs.openxmlformats.org")
# Intentional navigable links (the author's footer link), NOT auto-fetched
# resources. The zero-network/zero-CDN guarantee is about what the page loads by
# itself; a footer <a target="_blank"> the user may click is not that. Kept
# identical to the local build's footer (one front end, no dualism).
ALLOWED_NAV_HOSTS = ("linkedin.com", "github.com")
# Hosts that appear ONLY as text inside embedded license bodies (the GPL, MPL, PSF,
# BSD/MIT notices the license modal inlines). They are legal prose, never a resource
# the page fetches — reported as inert, like the XML namespace URIs.
LICENSE_HOSTS = ("gnu.org", "fsf.org", "mozilla.org", "python.org", "opensource.org",
                 # hosts referenced only inside the bundled license TEXTS (PSF/Python
                 # licence history: CNRI, CWI, BeOpen/PythonLabs, handle.net; Apache):
                 "hdl.handle.net", "apache.org", "cnri.reston.va.us", "cwi.nl",
                 "pythonlabs.com")
# Substrings that are always a hard failure.
FORBIDDEN = ("cdn.jsdelivr", "pypi.org", "unpkg.com", "cdnjs.cloudflare",
             "googleapis.com", "gstatic.com")


def _ascii(text: str) -> str:
    return text.encode("cp1250", "replace").decode("cp1250")


def _log(msg: str) -> None:
    print(_ascii(msg))


# --- fetch --------------------------------------------------------------------

def _fetch(url: str, dest: Path) -> int:
    dest.parent.mkdir(parents=True, exist_ok=True)
    req = urllib.request.Request(url, headers={"User-Agent": "bibliograf-build"})
    with urllib.request.urlopen(req, timeout=120) as resp:
        data = resp.read()
    dest.write_bytes(data)
    return len(data)


def _fetch_runtime() -> None:
    _log(f"  [1/7] fetching Pyodide {PYODIDE_VERSION} runtime (build-time only)")
    for name in CORE_FILES:
        n = _fetch(f"{PYODIDE_BASE}/{name}", PYODIDE_OUT / name)
        _log(f"        {name}  ({n:,} B)")


def _fetch_wasm_wheels() -> None:
    """Fetch the compiled WASM wheels named in WASM_PACKAGES and trim the lock to
    exactly them (dropping the hundreds of unshipped entries — and their name
    noise like 'aiohttp' — so the manifest is clean and small)."""
    lock_path = PYODIDE_OUT / "pyodide-lock.json"
    lock = json.loads(lock_path.read_text(encoding="utf-8"))
    packages = lock["packages"]
    kept = {}
    for pkg in WASM_PACKAGES:
        if pkg not in packages:
            raise BuildError(f"'{pkg}' absent from Pyodide {PYODIDE_VERSION} lock")
        entry = packages[pkg]
        if entry.get("depends"):
            raise BuildError(
                f"'{pkg}' has deps {entry['depends']} not handled by the trim; "
                f"add them to WASM_PACKAGES or bundle them pure-python")
        fname = entry["file_name"]
        n = _fetch(f"{PYODIDE_BASE}/{fname}", PYODIDE_OUT / fname)
        _log(f"        wheel {fname}  ({n:,} B)")
        kept[pkg] = entry
    lock["packages"] = kept
    lock_path.write_text(json.dumps(lock), encoding="utf-8")
    _log(f"  [2/7] trimmed lock to {list(kept)} "
         f"({len(packages)} -> {len(kept)} packages)")


# --- sanitize the vendored loader ---------------------------------------------

def _sanitize_runtime() -> None:
    """Neutralize the dead `cdn.jsdelivr` literal in pyodide.js.

    In 0.26.x the loader calls `setCdnUrl("https://cdn.jsdelivr.net/pyodide/v...")`
    only when the version string contains 'dev'; a release build never runs it,
    and we always pass an explicit local `indexURL` besides. The branch is dead —
    but the literal string is still in the file, so we replace the external host
    with a same-origin dead path. Behaviour is unchanged; the tree loses its last
    CDN string. Done for every text runtime file, in case a point release moves
    the literal."""
    replaced = 0
    for path in PYODIDE_OUT.iterdir():
        if path.suffix not in {".js", ".mjs"}:
            continue
        text = path.read_text(encoding="utf-8")
        if "cdn.jsdelivr.net" in text:
            text = text.replace("https://cdn.jsdelivr.net/pyodide/v",
                                "./pyodide-cdn-disabled/v")
            text = text.replace("cdn.jsdelivr.net", "pyodide-cdn-disabled.invalid")
            path.write_text(text, encoding="utf-8")
            replaced += 1
    _log(f"  [3/7] sanitized {replaced} runtime loader file(s) (dead CDN literal)")


# --- pkg.zip ------------------------------------------------------------------

def _copy_tree_into_zip(z: zipfile.ZipFile, root: Path, arc_prefix: str) -> None:
    for base, dirs, files in os.walk(root):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for name in files:
            if name.endswith((".pyc", ".pyo")):
                continue
            full = Path(base) / name
            rel = full.relative_to(root)
            arc = f"{arc_prefix}/{rel}".replace(os.sep, "/")
            z.write(full, arc)


def _site_packages() -> Path:
    sp = Path(sysconfig.get_paths()["purelib"])
    if not sp.exists():
        raise BuildError(f"build-venv site-packages not found: {sp}")
    return sp


def _build_pkg_zip() -> None:
    sp = _site_packages()
    out = WWW / "pkg.zip"
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        # Engine + data, mirroring src/ layout (import bibliograf; profile/lang
        # resolve as <pkg>/profile, <pkg>/lang).
        for top in ("bibliograf", "profile", "lang"):
            _copy_tree_into_zip(z, PKG_ROOT / top, top)
        # Licence notices, bundled BESIDE the package as bibliograf/_dist/, so the
        # in-browser licence modal resolves them at runtime exactly as the frozen exe
        # resolves them from _MEIPASS (server._dist_root emscripten branch). Without
        # this, _dist_root() cannot reach LICENSE / third-party/ inside Pyodide and the
        # modal degrades to "(bundled at build)" placeholders on every language switch
        # -- a GPL/MPL notice-retention gap for the hosted bundle. LICENSE + third-party
        # sit at the repo root in BOTH layouts, so they use ROOT (not PKG_ROOT).
        z.write(ROOT / "LICENSE", "bibliograf/_dist/LICENSE")
        _copy_tree_into_zip(z, ROOT / "third-party", "bibliograf/_dist/third-party")
        # The browser orchestrator, as a top-level module (import app).
        z.write(WEB / "app.py", "app.py")
        # Pure-python deps straight from the venv (exact tested versions).
        for pkg in PURE_PACKAGES:
            src = sp / pkg
            if not (src / "__init__.py").exists():
                raise BuildError(f"pure dep '{pkg}' not a package in {sp}")
            _copy_tree_into_zip(z, src, pkg)
        for mod in PURE_MODULES:
            f = sp / f"{mod}.py"
            if not f.exists():
                raise BuildError(f"pure module '{mod}.py' not in {sp}")
            z.write(f, f"{mod}.py")
    _log(f"  [4/7] pkg.zip  ({out.stat().st_size:,} B): bibliograf+profile+lang"
         f"+_dist(notices)+app.py + {PURE_PACKAGES + PURE_MODULES}")


def _assert_pkg_notices() -> None:
    """Fail-loud if pkg.zip does not carry the licence notices under bibliograf/_dist/.
    That directory is the carrier the in-browser modal reads (server._dist_root ->
    <pkg>/_dist under Pyodide); if a future change drops it, the hosted bundle would
    silently blank its GPL + third-party notices on a language switch. Verifies the
    entries exist AND that the GPL body and the Pyodide MPL text are actually present
    (not empty), and that EVERY third-party/*.txt rode along -- one verbatim licence
    per bundled dependency, as the licences require."""
    with zipfile.ZipFile(WWW / "pkg.zip") as z:
        names = set(z.namelist())
        needed = {"bibliograf/_dist/LICENSE",
                  "bibliograf/_dist/third-party/COMPONENTS.tsv"}
        src_txt = {f"bibliograf/_dist/third-party/{p.name}"
                   for p in (ROOT / "third-party").glob("*.txt")}
        missing = (needed | src_txt) - names
        if missing:
            raise BuildError(f"pkg.zip missing licence notices: {sorted(missing)}")
        gpl = z.read("bibliograf/_dist/LICENSE").decode("utf-8", "replace")
        if "GNU GENERAL PUBLIC LICENSE" not in gpl:
            raise BuildError("bundled LICENSE is not the GPL text")
        pyo = z.read("bibliograf/_dist/third-party/Pyodide.txt").decode("utf-8", "replace")
        if "Mozilla Public License" not in pyo:
            raise BuildError("bundled Pyodide notice missing 'Mozilla Public License'")
    _log(f"  [4b/7] pkg.zip carries bibliograf/_dist/ notices "
         f"(GPL + Pyodide MPL + {len(src_txt)} third-party text(s))")


# --- landing ------------------------------------------------------------------

def _copy_landing() -> None:
    count = 0
    for base, dirs, files in os.walk(WEB):
        dirs[:] = [d for d in dirs if d not in ("__pycache__",)]
        for name in files:
            if name == "app.py":            # lives in pkg.zip, not on the web root
                continue
            if name.endswith((".pyc", ".pyo")):
                continue
            full = Path(base) / name
            rel = full.relative_to(WEB)
            dest = WWW / rel
            dest.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(full, dest)
            count += 1
    _log(f"  [5/7] copied {count} landing file(s) from web/")


def _render_index() -> None:
    """Write index.html by rendering it through the engine's `render_page`
    (browser transport) in the default language — the SAME render the local build
    uses, only its delivery blocks swapped, so there is no second layout to keep.
    The CSS (STYLE + WEB_STYLE) is inlined by the render, so the page links no
    external stylesheet. main.js re-renders in the remembered language at runtime
    (`app.render_main`), so a build in one language still switches in the tab."""
    page = server.browser_page(lang=DEFAULT_LANG).decode("utf-8")
    (WWW / "index.html").write_text(page, encoding="utf-8")
    _log(f"  [5b/7] index.html via render_page(browser): "
         f"{len(page.encode('utf-8')):,} B, lang={DEFAULT_LANG}")


# --- shared presentation assets (mark, catalogues) ----------------------------

def _strip_dev_comments() -> None:
    """Remove developer comments from the SERVED files (index.html + js/*.js) so the
    public View Source carries no dev prose. A BUILD STEP (packaging/strip_comments.py),
    not a manual pass: any future change in the main repo is stripped automatically
    here. Engine sources stay fully commented for maintainers; only the build/www
    copies are cleaned. Runs BEFORE the shared-asset step so its key scan reads the
    stripped main.js (only real `t()` calls, none from example comments)."""
    from strip_comments import strip_js, strip_html_css
    parts = []
    for rel in ("js/main.js", "js/i18n.js"):
        p = WWW / rel
        before = p.read_text(encoding="utf-8")
        after = strip_js(before)
        p.write_text(after, encoding="utf-8")
        parts.append(f"{rel} -{len(before) - len(after)}B")
    idx = WWW / "index.html"
    before = idx.read_text(encoding="utf-8")
    after = strip_html_css(before)
    idx.write_text(after, encoding="utf-8")
    parts.append(f"index.html -{len(before) - len(after)}B")
    _assert_comment_free()
    _log(f"  [5c/7] stripped dev comments from served www ({', '.join(parts)})")


def _assert_served_notices() -> None:
    """Fail-loud if the SERVED index.html -- what the first, DEFAULT-LANGUAGE visitor
    loads before any re-render -- does not carry the real licence notices. This is the
    build-time BAKE, distinct from pkg.zip (the runtime re-render carrier, guarded by
    _assert_pkg_notices): _render_index bakes the modal via render_page, resolving the
    texts through server._dist_root(). If _dist_root ever overshoots the tree again (as
    the flat public layout did), the page silently ships "(bundled at build)" / GPLv3
    sec.5d placeholder notices to the default-language audience -- and no other assert
    inspects index.html. Runs AFTER the comment strip, so it checks the final served form."""
    idx = (WWW / "index.html").read_text(encoding="utf-8")
    missing = [m for m in ("GNU GENERAL PUBLIC LICENSE", "Mozilla Public License")
               if m not in idx]
    if missing:
        raise BuildError(f"served index.html missing licence text(s): {missing} "
                         f"(server._dist_root did not resolve LICENSE/third-party)")
    leaked = [p for p in ("bundled at build)", "assembled at build)") if p in idx]
    if leaked:
        raise BuildError(f"served index.html carries placeholder notice(s): {leaked}")
    _log("  [5e/7] served index.html carries GPL + Pyodide MPL notices (no placeholders)")


def _assert_csp_agree() -> None:
    """Fail-loud if the CSP in build/www/_headers (the Cloudflare response header) has
    drifted from the <meta http-equiv> CSP render_page bakes into the page. The user
    chose defense-in-depth (meta AND header), so the two must agree: every meta
    directive must appear in the header, which additionally carries frame-ancestors
    'none' -- a header-only directive a <meta> tag cannot enforce (anti-clickjacking)."""
    import re
    idx = (WWW / "index.html").read_text(encoding="utf-8")
    m = re.search(r'http-equiv="Content-Security-Policy"\s+content="([^"]*)"', idx)
    if not m:
        raise BuildError("no <meta http-equiv=Content-Security-Policy> in index.html")
    meta = {d.strip() for d in m.group(1).split(";") if d.strip()}
    hdr_text = (WWW / "_headers").read_text(encoding="utf-8")
    hm = re.search(r"(?im)^\s*Content-Security-Policy:\s*(.+)$", hdr_text)
    if not hm:
        raise BuildError("_headers has no Content-Security-Policy line")
    header = {d.strip() for d in hm.group(1).split(";") if d.strip()}
    missing = meta - header
    if missing:
        raise BuildError(f"_headers CSP drifted from the meta CSP; missing: {sorted(missing)}")
    if "frame-ancestors 'none'" not in header:
        raise BuildError("_headers CSP must add frame-ancestors 'none' (header-only)")
    _log(f"  [5d/7] CSP meta<->_headers agree "
         f"({len(meta)} directives + frame-ancestors 'none')")


def _assert_comment_free() -> None:
    """Belt-and-braces: re-running the stripper on the served files must be a no-op.
    If it still changes anything, a comment form slipped through (e.g. a new inline
    <script>) and the build fails loud rather than shipping dev prose."""
    from strip_comments import strip_js, strip_html_css
    problems = []
    for rel in ("js/main.js", "js/i18n.js"):
        text = (WWW / rel).read_text(encoding="utf-8")
        if strip_js(text) != text:
            problems.append(rel)
    html = (WWW / "index.html").read_text(encoding="utf-8")
    if strip_html_css(html) != html:
        problems.append("index.html")
    if problems:
        raise BuildError(
            f"served files still carry comments after strip: {problems}")


def _write_shared_assets() -> None:
    """Emit the pieces the landing references but does NOT hand-keep: the logo and
    the language catalogues — from the same sources the engine and the local page
    use, so nothing is a second copy to drift. (The stylesheet is no longer a file
    here: `render_page` inlines STYLE + WEB_STYLE into the page itself.)

      * mark.svg       = MARK_COLOR, the same brand mark the local server serves
        at /mark.svg. The favicon link points at it; no SVG path duplicated.
      * lang/<code>.json + lang/available.json — a CHROME SUBSET of the shipped
        catalogues: exactly the keys the landing's JS (`main.js`) references (its
        `web.*` status strings), pulled from src/lang so the JS `t()` reads the
        SAME wording the engine does. main.js fetches these before Pyodide boots,
        so even the loader text is localized. A subset, not the whole catalogue,
        keeps engine-only text (already in pkg.zip) out of a second plain-text
        copy and off the zero-CDN scan. The referenced keys are scanned from the
        built JS and `available.json` derived here, so neither is hand-kept."""
    (WWW / "mark.svg").write_text(MARK_COLOR, encoding="utf-8")

    keys = _landing_keys()
    lang_out = WWW / "lang"
    lang_out.mkdir(parents=True, exist_ok=True)
    codes = []
    for path in sorted((PKG_ROOT / "lang").glob("*.json")):
        catalog = json.loads(path.read_text(encoding="utf-8"))
        subset = _chrome_subset(catalog, keys, path.stem)
        (lang_out / path.name).write_text(
            json.dumps(subset, ensure_ascii=False), encoding="utf-8")
        codes.append(path.stem)
    (lang_out / "available.json").write_text(json.dumps(codes), encoding="utf-8")
    _log(f"  [6/7] shared assets: mark.svg, lang/{codes} "
         f"({len(keys)} chrome key(s))")


def _landing_keys() -> set[str]:
    """The dotted catalogue keys the built landing's JS references — every
    `t("section.key")` in main.js (the page text itself is baked by render_page
    from the full pkg.zip catalogue; only the JS status strings are fetched as the
    chrome subset). Scanned from the shipped file so the chrome catalogue tracks
    the code with no hand-kept key list."""
    import re
    keys: set[str] = set()
    for rel in ("js/main.js",):
        text = (WWW / rel).read_text(encoding="utf-8")
        keys |= set(re.findall(r'data-i="([^"]+)"', text))
        keys |= set(re.findall(r't\(\s*"([^"]+)"', text))
    return {k for k in keys if "." in k}


def _chrome_subset(catalog: dict, keys: set[str], lang: str) -> dict:
    """Pull exactly `keys` out of a full catalogue into a nested subset. A
    referenced key absent from this language is a loud build failure, not a silent
    gap the landing would paint as a raw key."""
    subset: dict[str, dict] = {}
    for dotted in sorted(keys):
        section, _, key = dotted.partition(".")
        node = catalog.get(section)
        if not isinstance(node, dict) or key not in node:
            raise BuildError(
                f"landing references '{dotted}', absent from {lang}.json")
        subset.setdefault(section, {})[key] = node[key]
    return subset


# --- zero-CDN assertion -------------------------------------------------------

def _external_urls(text: str) -> list[str]:
    """Every http(s):// occurrence, crudely sliced to its host+path start."""
    out = []
    for scheme in ("https://", "http://"):
        i = 0
        while True:
            i = text.find(scheme, i)
            if i < 0:
                break
            j = i + len(scheme)
            while j < len(text) and text[j] not in ' "\'\t\r\n<>)(`{}[],;':
                j += 1
            out.append(text[i:j])
            i = j
    return out


def _assert_zero_cdn() -> None:
    hard: list[tuple[str, str]] = []
    network: list[tuple[str, str]] = []
    inert = 0
    for base, dirs, files in os.walk(WWW):
        for name in files:
            path = Path(base) / name
            if path.suffix.lower() not in TEXT_SUFFIXES:
                continue
            text = path.read_text(encoding="utf-8", errors="replace")
            rel = path.relative_to(WWW)
            for token in FORBIDDEN:
                if token in text:
                    hard.append((str(rel), token))
            for url in _external_urls(text):
                host = url.split("//", 1)[1].split("/", 1)[0].lower()
                if any(h in host for h in
                       INERT_HOSTS + ALLOWED_NAV_HOSTS + LICENSE_HOSTS):
                    inert += 1
                else:
                    network.append((str(rel), url))
    if hard or network:
        for rel, token in hard:
            _log(f"        FORBIDDEN {rel}: {token}")
        for rel, url in network:
            _log(f"        NETWORK URL {rel}: {url}")
        raise BuildError(
            f"zero-CDN assertion FAILED: {len(hard)} forbidden token(s), "
            f"{len(network)} network URL(s) in the bundle")
    _log(f"  [7/7] zero-CDN assertion PASSED "
         f"(no CDN/PyPI/network URL; {inert} inert XML namespace ref(s) ignored)")


# --- driver -------------------------------------------------------------------

def build() -> Path:
    if WWW.exists():
        shutil.rmtree(WWW)
    WWW.mkdir(parents=True)
    _log(f"building self-hosted www bundle -> {_ascii(str(WWW.relative_to(ROOT)))}")
    _fetch_runtime()
    _fetch_wasm_wheels()
    _sanitize_runtime()
    _build_pkg_zip()
    _assert_pkg_notices()
    _copy_landing()
    _render_index()
    _strip_dev_comments()
    _assert_served_notices()
    _assert_csp_agree()
    _write_shared_assets()
    _assert_zero_cdn()
    total = sum(f.stat().st_size for f in WWW.rglob("*") if f.is_file())
    _log(f"\n  DONE. bundle size {total / 1_048_576:.1f} MB at {_ascii(str(WWW))}")
    return WWW


def main() -> int:
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
    try:
        build()
    except BuildError as exc:
        _log(f"\n  BUILD FAILED: {exc}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
