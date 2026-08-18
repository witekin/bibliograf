"""Remembered settings from the previous session.

Why: the suite is local and run many times while writing. Without this, at
every start one has to point to the sheets directory and choose a profile,
although neither changes for weeks.

The `settings.json` file sits next to the suite — deliberately visible and
readable, so it can be corrected with a notepad or deleted when something loops.
Deleting is safe: everything reverts to the default values.

The scope is narrow and is to stay so: three things the user chooses by hand
anyway. Interface state does not go here, nor anything whose absence would make
work impossible — the file is to be a convenience, not a condition of running.

Precedence when determining the profile, from the strongest:
    switch in the call  →  the „Ustawienia” sheet in the file  →  this file
    →  the built-in value

The sheet card beats this file deliberately: the profile is a property of a
SPECIFIC bibliography, while the file is only a person's preference.
"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path

FILE_NAME = "settings.json"
VERSION = 1

# Only these keys are read and written. Anything else in the file stays
# untouched on save — in case someone added their own note there.
KEYS = ("working_directory", "profile", "sheet", "port",
        "interface_language", "sheet_language",
        "sheet_language_follows_interface",
        "update_check", "update_dismissed")

# Profiles renamed in the L3 reorg to the unified „university-marker-language"
# pattern. A settings.json written before the rename still names a profile the
# OLD way; without this map `default_profile` would not find it among the
# (renamed) files and would silently drop the user's preference to the built-in.
# We translate a stored old name to its new one on READ — the file itself is
# left as it is and heals the moment the profile is next saved through the UI
# (which writes a current name). Mapping on read, not rewriting here, keeps this
# a pure getter with no surprise write to the user's file during a plain render.
RENAMED_PROFILES = {
    "oik-sgh": "sgh-oik-pl",
    "oik-sgh-en": "sgh-oik-en",
    "sgh-oficyna": "sgh-oficyna-pl",
    "cite-them-right-13": "cite-them-right-13-en",
}


def path() -> Path:
    if getattr(sys, "frozen", False):                       # pragma: no cover
        # Frozen exe (single-file AND onedir): unlike profile/lang, preferences
        # are WRITTEN, so they cannot live in the bundle. In single-file the
        # `__file__`-relative path points inside the temporary `_MEIPASS`, wiped
        # on exit -- preferences would vanish silently (save() swallows OSError).
        # Persist them in the per-user config directory instead: always writable,
        # and it survives replacing the exe with a newer build.
        base = Path(os.environ.get("APPDATA")
                    or os.environ.get("XDG_CONFIG_HOME")
                    or Path.home() / ".config") / "Bibliograf"
        base.mkdir(parents=True, exist_ok=True)
        return base / FILE_NAME
    return Path(__file__).resolve().parent.parent / FILE_NAME


def read() -> dict:
    """Settings from the file or an empty dict. Never raises an exception.

    A corrupt file is ignored, not reported: this is a convenience, not the
    user's data, so a failure here has no right to stop the work.
    """
    file = path()
    if not file.exists():
        return {}
    try:
        data = json.loads(file.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        return {}
    if not isinstance(data, dict):
        return {}
    return data


def save(**new_values) -> None:
    """Adds the given keys, preserving the rest of the file's content."""
    data = read()
    data["_version"] = VERSION
    for key, value in new_values.items():
        if key not in KEYS:
            continue
        if value in (None, ""):
            data.pop(key, None)
        else:
            data[key] = str(value)
    try:
        path().write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n",
                             encoding="utf-8")
    except OSError:
        pass          # directory is read-only — work should carry on


def working_dir(default: str = ".") -> Path:
    """The remembered sheets directory, if it still exists."""
    saved = read().get("working_directory")
    if saved:
        candidate = Path(saved)
        if candidate.is_dir():
            return candidate.resolve()
    return Path(default).resolve()


def port(default: int | None = None) -> int | None:
    """The port the previous frozen session bound, if a valid one is remembered.

    The frozen exe binds an EPHEMERAL port (`run(port=0)`) and records the port it
    actually got here on every start (`save(port=chosen)`). On the NEXT start it
    tries to re-bind that same port so an old browser tab left over from the
    previous window — the one showing the „stopped" overlay — heals itself: its
    heartbeat reconnects to the same origin and the overlay clears, instead of the
    tab being orphaned on a now-dead port while a new tab opens on a new one.

    This value survives ANY shutdown — the file is written at start and never
    removed on exit (unlike `instance.lock`, dropped in `run()`'s `finally`, which
    a killed-window close may skip) — so it is the durable source for the re-bind.
    Returns None for an absent, non-numeric, or out-of-range value; the caller
    then falls back to a fresh ephemeral port exactly as before.
    """
    saved = read().get("port")
    try:
        value = int(saved)
    except (TypeError, ValueError):
        return default
    return value if 1 <= value <= 65535 else default


def sheet(default: str = "") -> str:
    """The remembered open sheet — a bare file name in the working directory.

    Widened scope beyond the original hand-chosen few (see the module note): the
    URL no longer carries which sheet is open, because that param spelled out the
    full home path in the address bar of every screenshot, demo and recording.
    The selection now lives here, server-side, alongside the working
    directory and profile it belongs with.

    A BARE name, never a path — the reader still resolves and validates it against
    the working directory (`_sheet_in_dir`), so a value left over from another
    folder simply resolves to nothing and the picker shows no selection.
    """
    return read().get("sheet") or default


def default_profile(builtin: str = "sgh-oficyna-pl") -> str:
    """The remembered profile, if it is still in the profiles directory.

    A name saved before the L3 rename is translated through RENAMED_PROFILES
    first, so an existing preference survives the reorg instead of falling back
    to the built-in default.
    """
    from . import profile as profile_module

    saved = read().get("profile")
    saved = RENAMED_PROFILES.get(saved, saved)     # migrate a pre-rename name
    available = profile_module.list_profiles()
    if saved in available:
        return saved
    return builtin if builtin in available else (available[0] if available else "")


def interface_language(builtin: str = "pl") -> str:
    """The remembered interface language, if it is still a shipped one.

    The global UI-language switch — a whole-suite preference, unlike the
    per-sheet language baked into each file. Mirrors `default_profile`: a saved
    value that is no longer shipped under `lang/` falls back to the built-in, so
    a stale `settings.json` can never point the interface at a catalogue that
    does not exist.
    """
    from .i18n import available_languages, DEFAULT_LANG

    saved = read().get("interface_language")
    available = available_languages()
    if saved in available:
        return saved
    return builtin if builtin in available else DEFAULT_LANG


def sheet_language() -> str:
    """The remembered target language for NEW sheet headers, if still shipped.

    A second, independent whole-suite target beside `interface_language`: the
    language a freshly created sheet is built in, and the target a mismatched
    open sheet is offered to be relabelled towards. It is deliberately allowed to
    diverge from the interface (an English chrome over Polish-headed sheets, or
    the reverse), so it is its OWN setting rather than a mirror of the interface.

    The DEFAULT, when nothing is saved, is the interface language: a user who
    never touches this control gets new sheets in the language they are working
    in, exactly as before this setting existed. A saved value that is no longer
    shipped under `lang/` falls back the same way, so a stale `settings.json` can
    never point new sheets at a catalogue that does not exist.
    """
    from .i18n import available_languages

    # Linked to the interface (the modal's „keep sheet language as interface"
    # tick, ON by default): the target simply mirrors the interface, so a stored
    # independent value is ignored while the link holds.
    if sheet_language_linked():
        return interface_language()
    saved = read().get("sheet_language")
    if saved in available_languages():
        return saved
    return interface_language()


def update_check() -> str | None:
    """Whether the frozen exe may ask GitHub about a newer release.

    A TRI-STATE, deliberately: `None` when the file has no such key -- the user
    has not been asked yet, so the desktop page shows the inline consent line;
    `"yes"` once they opt in (the only state that ever lets the program touch the
    network); `"no"` once they decline. Absent by default keeps the promise that
    nothing reaches the network until a conscious yes -- a fresh install, or a
    deleted settings.json, asks again rather than assuming consent. Never raises;
    a corrupt file reads as {} and so as None, which is the safe (ask) state."""
    return read().get("update_check")


def update_dismissed(default: str = "") -> str:
    """The last release version the user dismissed the „newer version" note for.

    So a dismissal STICKS across restarts for THAT version only: the note is
    shown when the latest release is newer than the installed one AND is not this
    dismissed value, so declining 0.55 stays quiet about 0.55 while a later 0.56
    surfaces again. Empty when nothing was ever dismissed. A plain getter, like
    the others -- never raises."""
    return read().get("update_dismissed") or default


def sheet_language_linked() -> bool:
    """Whether the sheet-language target follows the interface language.

    Default True (nothing saved): the tidy case — one language choice governs
    both, new sheets come out in the interface language, no header mismatch to
    resolve. Set False when the user unticks „keep sheet language as interface"
    to pick an independent sheet target.
    """
    return read().get("sheet_language_follows_interface", True) is not False
