"""Claude Desktop entry point for the msoffice-mcp bundle.

The bundle's pyproject.toml installs msoffice-mcp from PyPI; this file only
turns the bundle's settings into msoffice-mcp flags and starts the server.

Claude Desktop expands a multi-folder setting into separate arguments
(`--save-dirs A B`), while msoffice-mcp takes `--save-dir A --save-dir B`.
An empty optional setting may arrive empty or as its `${...}` placeholder;
both are dropped.
"""

from __future__ import annotations

import sys

_LIST_FLAGS = {"--save-dirs": "--save-dir", "--image-dirs": "--image-dir"}


def _flags(argv: list[str]) -> list[str]:
    out: list[str] = []
    target: str | None = None
    for arg in argv:
        if arg in _LIST_FLAGS:
            target = _LIST_FLAGS[arg]
            continue
        if arg.startswith("--"):
            target = None
            out.append(arg)
            continue
        if not arg.strip() or arg.startswith("${"):
            continue
        if target:
            out += [target, arg]
        else:
            out.append(arg)
    return out


def main() -> None:
    from office_mcp.server.cli import main as run

    run(_flags(sys.argv[1:]))


if __name__ == "__main__":
    main()
