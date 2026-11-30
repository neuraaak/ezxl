# ///////////////////////////////////////////////////////////////
# EZXL - CLI Main Entry Point
# Project: ezxl
# ///////////////////////////////////////////////////////////////

"""
Main CLI entry point for EzXl Excel automation library.

This module provides the command-line interface for managing EzXl
configuration and performing various operations.
"""

from __future__ import annotations

# ///////////////////////////////////////////////////////////////
# IMPORTS
# ///////////////////////////////////////////////////////////////
from typing import Annotated

# Third-party imports
import typer
from rich.panel import Panel
from rich.text import Text

# Local imports
from .._version import __version__
from ._console import console
from .commands import _docs

# ///////////////////////////////////////////////////////////////
# CLI GROUP
# ///////////////////////////////////////////////////////////////


cli = typer.Typer(
    name="ezxl",
    invoke_without_command=True,
    context_settings={"help_option_names": ["-h", "--help"]},
    add_completion=False,
    pretty_exceptions_enable=False,
)


def _version_callback(value: bool) -> None:
    if value:
        typer.echo(f"EzXl CLI version {__version__}")
        raise typer.Exit()


def _cli_callback(
    ctx: typer.Context,
    _version: Annotated[
        bool,
        typer.Option(
            "--version",
            "-v",
            callback=_version_callback,
            is_eager=True,
            help="Show the version and exit.",
        ),
    ] = False,
) -> None:
    """
    EzXl CLI - Excel Automation Library

    Command-line interface for managing EzXl Excel automation operations.

    Use 'ezxl <command> --help' for more information on a specific command.
    """
    # If no subcommand is invoked, display the welcome screen and help
    if ctx.invoked_subcommand is None:
        _display_welcome()
        typer.echo(ctx.get_help())


cli.callback()(_cli_callback)


def _display_welcome() -> None:
    """Display welcome message with Rich."""
    try:
        welcome_text = Text()
        welcome_text.append("🚀 ", style="bold bright_green")
        welcome_text.append("EzXl CLI", style="bold bright_blue")
        welcome_text.append(" - Excel Automation Library", style="dim white")

        panel = Panel(
            welcome_text,
            title="[bold bright_blue]Welcome[/bold bright_blue]",
            border_style="bright_blue",
            padding=(1, 2),
        )
        console.print(panel)
    except (OSError, RuntimeError, ValueError):
        # Fallback if Rich is not available
        typer.echo("EzXl CLI - Excel Automation Library")


# ///////////////////////////////////////////////////////////////
# COMMAND GROUPS
# ///////////////////////////////////////////////////////////////


# Register commands and groups
cli.command("docs", help="Open the online documentation")(_docs.docs_command)


# ///////////////////////////////////////////////////////////////
# MAIN ENTRY POINT
# ///////////////////////////////////////////////////////////////


def main() -> None:
    """
    Main entry point for the CLI.

    This function is called when the CLI is invoked from the command line.
    """
    try:
        cli()
    except KeyboardInterrupt as e:
        console.print("\n[yellow]Interrupted by user[/yellow]")
        raise SystemExit(1) from e
    except (OSError, RuntimeError, ValueError) as e:
        console.print(f"[bold red]Error:[/bold red] {e}")
        raise SystemExit(1) from e


if __name__ == "__main__":
    main()
