# ///////////////////////////////////////////////////////////////
# EZXL - CLI Docs Command
# Project: ezxl
# ///////////////////////////////////////////////////////////////

"""CLI command for opening ezxl online documentation."""

from __future__ import annotations

# ///////////////////////////////////////////////////////////////
# IMPORTS
# ///////////////////////////////////////////////////////////////
# Standard library imports
import webbrowser

# Third-party imports
import typer

# Local imports
from ..._version import __version__

# ///////////////////////////////////////////////////////////////
# CONSTANTS
# ///////////////////////////////////////////////////////////////

DOCS_URL = f"https://neuraaak.github.io/ezxl/{__version__}/"


# ///////////////////////////////////////////////////////////////
# COMMANDS
# ///////////////////////////////////////////////////////////////


def docs_command() -> None:
    """Open documentation for the installed ezxl version in the default browser."""
    try:
        opened = webbrowser.open(DOCS_URL, new=2)
    except (OSError, RuntimeError, webbrowser.Error) as e:
        typer.echo(f"Error: {e}", err=True)
        raise typer.Exit(1) from e

    if opened:
        typer.echo(f"Opened documentation: {DOCS_URL}")
        return

    # Fallback for environments where a browser cannot be opened.
    typer.echo(DOCS_URL)
