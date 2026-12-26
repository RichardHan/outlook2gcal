"""Command line entry point."""

import argparse
import sys
from datetime import UTC, datetime, timedelta
from importlib.metadata import version

from .auth import AuthError, SignInRequired, get_token
from .config import (
    BUSY,
    MODE_KEY,
    MODES,
    AlreadyRunning,
    ConfigError,
    load_microsoft_config,
    load_mode,
    sync_lock,
)
from .google_auth import get_google_token
from .google_calendar import DEFAULT_NAME, GoogleClient, GoogleError, load_calendar_id
from .graph import Event, GraphClient, GraphError, ReadResult
from .sync import TooManyDeletes, apply_plan, check_deletes, count_shortened, make_plan

EXIT_ERROR = 1
EXIT_SIGN_IN = 3  # 2 is argparse's usage error
EXIT_ALREADY_RUNNING = 4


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
    read.add_argument("--count-only", action="store_true", help="do not print time slots")
    sync = commands.add_parser("sync", help="copy changes from Outlook to the Google calendar")
    sync.add_argument("--dry-run", action="store_true", help="print the counts, change nothing")
    sync.add_argument(
        "--mode", choices=MODES, help=f"what to copy (default: {MODE_KEY}, or busy if not set)"
    )
    sync.add_argument("--force", action="store_true", help="allow an unusually large deletion")
    for command in (read, sync):
        command.add_argument("--days-back", type=_days, default=7, help="default: %(default)s")
        command.add_argument("--days-ahead", type=_days, default=60, help="default: %(default)s")
        command.add_argument(
            "--no-browser",
            action="store_true",
            help=f"exit with {EXIT_SIGN_IN} if sign-in is needed",
        )
    google = commands.add_parser(
        "setup-google", help="sign in to Google and create the dedicated calendar"
    )
    google.add_argument("--name", default=DEFAULT_NAME, help="calendar name (default: %(default)s)")
    google.add_argument(
        "--recreate", action="store_true", help="make a new calendar if the earlier one is gone"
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


def read_outlook(
    args: argparse.Namespace, *, mode: str = BUSY
) -> tuple[ReadResult, datetime, datetime]:
    now = datetime.now(UTC)
    start, end = now - timedelta(days=args.days_back), now + timedelta(days=args.days_ahead)
    token = get_token(load_microsoft_config(), allow_browser=not args.no_browser)
    return GraphClient(token).read_events(start, end, mode=mode), start, end


def run_read(args: argparse.Namespace) -> None:
    result, _, _ = read_outlook(args)
    print_result(result, count_only=args.count_only)


def run_sync(args: argparse.Namespace) -> None:
    with sync_lock():
        _sync(args)


def _sync(args: argparse.Namespace) -> None:
    mode = args.mode or load_mode()
    calendar_id = load_calendar_id()
    if not calendar_id:
        raise ConfigError("No Google calendar yet. Run: outlook2gcal setup-google")
    client = GoogleClient(get_google_token(allow_browser=not args.no_browser))
    # Any page that fails raises here, so an incomplete read can never cause deletions.
    result, start, end = read_outlook(args, mode=mode)
    plan = make_plan(result.events, client.list_events(calendar_id, start, end), start, end, mode)
    if not args.force and not args.dry_run:
        check_deletes(plan)
    if not args.dry_run:
        apply_plan(client, calendar_id, plan)
    print(
        f"{'Dry run, nothing changed: ' if args.dry_run else ''}"
        f"{len(plan.create)} created, {len(plan.update)} updated, "
        f"{len(plan.delete)} deleted, {plan.unchanged} unchanged ({mode} mode)"
    )
    if shortened := count_shortened(plan):
        print(f"{shortened} descriptions were shortened to fit Google's limit")


def run_setup_google(args: argparse.Namespace) -> None:
    client = GoogleClient(get_google_token())
    calendar = client.ensure_calendar(args.name, recreate=args.recreate)
    action = "Created" if calendar.created else "Already set up: using"
    print(f'{action} the Google calendar "{calendar.name}"')


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        {"read": run_read, "sync": run_sync, "setup-google": run_setup_google}[args.command](args)
    except SignInRequired as exc:
        print(exc, file=sys.stderr)
        return EXIT_SIGN_IN
    except AlreadyRunning as exc:
        print(exc, file=sys.stderr)
        return EXIT_ALREADY_RUNNING
    except (AuthError, ConfigError, GoogleError, GraphError, TooManyDeletes) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return EXIT_ERROR
    return 0
