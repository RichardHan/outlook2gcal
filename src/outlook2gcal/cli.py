"""Command line entry point."""

import argparse
import sys
from datetime import UTC, datetime, timedelta
from importlib.metadata import version

from .auth import AuthError, SignInRequired, get_token
from .config import ConfigError, load_microsoft_config
from .graph import Event, GraphClient, GraphError, ReadResult

EXIT_ERROR = 1
EXIT_SIGN_IN = 3  # 2 is argparse's usage error


def _days(value: str) -> int:
    days = int(value)
    if not 0 <= days <= 730:
        raise argparse.ArgumentTypeError("must be between 0 and 730")
    return days


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="outlook2gcal", description="One-way Outlook to Google Calendar sync."
    )
    parser.add_argument("--version", action="version", version=version("outlook2gcal"))
    commands = parser.add_subparsers(dest="command", required=True)
    read = commands.add_parser("read", help="read Outlook and print the count and time slots")
    read.add_argument("--days-back", type=_days, default=7, help="default: %(default)s")
    read.add_argument("--days-ahead", type=_days, default=60, help="default: %(default)s")
    read.add_argument("--count-only", action="store_true", help="do not print time slots")
    read.add_argument(
        "--no-browser", action="store_true", help=f"exit with {EXIT_SIGN_IN} if sign-in is needed"
    )
    return parser


def format_slot(event: Event) -> str:
    if event.all_day:
        last = event.end - timedelta(days=1)  # the end date is exclusive
        days = f"{event.start}" if last <= event.start else f"{event.start} to {last}"
        return f"{days} all day"
    start, end = event.start.astimezone(), event.end.astimezone()
    end_format = "%H:%M" if start.date() == end.date() else "%Y-%m-%d %H:%M"
    return f"{start:%Y-%m-%d %H:%M} to {end.strftime(end_format)}"


def print_result(result: ReadResult, *, count_only: bool) -> None:
    all_day = sum(event.all_day for event in result.events)
    print(
        f"{len(result.events)} events ({all_day} all day) from {result.pages} pages; "
        f"skipped {result.cancelled} cancelled, {result.declined} declined"
    )
    if not count_only:
        for slot in sorted(format_slot(event) for event in result.events):
            print(slot)


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    now = datetime.now(UTC)
    try:
        token = get_token(load_microsoft_config(), allow_browser=not args.no_browser)
        result = GraphClient(token).read_events(
            now - timedelta(days=args.days_back), now + timedelta(days=args.days_ahead)
        )
    except SignInRequired as exc:
        print(exc, file=sys.stderr)
        return EXIT_SIGN_IN
    except (AuthError, ConfigError, GraphError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return EXIT_ERROR
    print_result(result, count_only=args.count_only)
    return 0
