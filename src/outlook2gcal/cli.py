"""Command line entry point."""

import argparse
from importlib.metadata import version


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="outlook2gcal", description="One-way Outlook to Google Calendar sync."
    )
    parser.add_argument("--version", action="version", version=version("outlook2gcal"))
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    parser.parse_args(argv)
    parser.print_help()
    return 0
