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

# ///////////////////////////////////////////////////////////////
# CONSTANTS
# ///////////////////////////////////////////////////////////////

DOCS_URL = "https://neuraaak.github.io/ezxl/"


# ///////////////////////////////////////////////////////////////
# COMMANDS
# ///////////////////////////////////////////////////////////////


def docs_command() -> None:
    """Open the ezxl documentation website in the default browser."""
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
