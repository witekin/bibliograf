"""Portable launcher: ``python -m bibliograf`` starts the local server.

This is the one command the README points at. The package already carries
everything the server needs (``server.py`` plus the profile/ and lang/ data that
ride alongside it in the package), so a plain ``python -m bibliograf``
from anywhere the package is importable boots the whole tool -- no wrapper
script, no install step. This module ships with the package, so it travels with
every portable snapshot automatically.

It only wires the entry point to ``server.run`` with sensible defaults: bind the
local server on the default port, serve the current working directory, and open
the operating page in the browser. The server itself is unchanged -- it listens
on 127.0.0.1 only (an interface, not a service) and stops when the page closes.
"""

from __future__ import annotations

from . import server


def main() -> None:
    # Sensible defaults: port 8765, the current directory as the working folder,
    # open the browser. run() already handles the "server is already up on this
    # port" case (it just opens that page and returns), so re-running is safe.
    server.run()


if __name__ == "__main__":
    main()
