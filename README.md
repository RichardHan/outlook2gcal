# outlook2gcal

One-way sync from an Outlook (Microsoft 365) calendar to a dedicated Google Calendar.

> **Status: early development.** It can read Outlook, but nothing is written to Google yet. See [TODO.md](TODO.md).

## Design

- **Outlook is read only through the Microsoft Graph API.** No published ICS feeds, no Power Automate, no desktop Outlook.
- **One-way.** Outlook is the source of truth and is never written to.
- **Private by default.** Events appear in Google as "Busy". Titles are opt-in. Bodies, attendees and meeting links are never copied.
- **Incremental.** Only events that changed are created, updated or deleted.
- **Dedicated calendar.** The tool only touches events it created, in a calendar made for it.

## Before you use it

Even "Busy" blocks copy your schedule to another service. Check that your organization allows this.

## Setup

Requires Python 3.11+ and [uv](https://docs.astral.sh/uv/).

```sh
uv sync
mkdir -p -m 700 ~/.config/outlook2gcal
install -m 600 .env.example ~/.config/outlook2gcal/config.env  # then fill in your values
```

You bring your own app registration on both sides; none is shared through this repo.

- **Google:** follow [Set up your own Google project](docs/google-setup.md). It is not needed for `read`.
- **Microsoft:** the Entra app registration needs a client secret, the delegated `Calendars.Read` permission, and the redirect URI `http://localhost:5050/auth/callback`.

Credentials and tokens stay in `~/.config/outlook2gcal/`, never in this repo.

## Usage

```sh
uv run outlook2gcal read                 # 7 days back, 60 days ahead
uv run outlook2gcal read --days-back 0 --days-ahead 14
uv run outlook2gcal read --count-only    # no time slots
```

`read` prints the number of events and their time slots. Titles are not requested from Outlook. The first run opens a browser to sign in; later runs use the cached token. With `--no-browser`, it exits with code 3 when sign-in is needed.

## Development

```sh
uv run pytest
uv run ruff check . && uv run ruff format --check .
```

## License

[MIT](LICENSE)
