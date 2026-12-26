# outlook2gcal

One-way sync from an Outlook (Microsoft 365) calendar to a dedicated Google Calendar.

> **Status: early development.** Nothing is synced yet. See [TODO.md](TODO.md).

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
uv run outlook2gcal --help
```

Credentials and tokens stay in `~/.config/outlook2gcal/`, never in this repo.

## Development

```sh
uv run pytest
uv run ruff check . && uv run ruff format --check .
```

## License

[MIT](LICENSE)
