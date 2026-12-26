# outlook2gcal

One-way sync from an Outlook (Microsoft 365) calendar to a dedicated Google Calendar.

> **Status: early development.** Manual sync works. Running on a schedule is not set up yet. See [TODO.md](TODO.md).

## Design

- **Outlook is read only through the Microsoft Graph API.** No published ICS feeds, no Power Automate, no desktop Outlook.
- **One-way.** Outlook is the source of truth and is never written to.
- **Private by default.** Events appear in Google as "Busy". Titles and full details are opt-in.
- **Incremental.** Only events that changed are created, updated or deleted.
- **Dedicated calendar.** The tool only touches events it created, in a calendar made for it.

## Before you use it

Even "Busy" blocks copy your schedule to another service. Check that your organization allows this.

## Setup

Requires macOS or Linux, Python 3.11+, [uv](https://docs.astral.sh/uv/) and a Microsoft 365 work or school account.

You bring your own app registrations; none are shared through this repo.

1. Get the code and install it:

   ```sh
   git clone https://github.com/RichardHan/outlook2gcal.git
   cd outlook2gcal
   uv sync
   ```

2. Create your private config file. This keeps an existing file:

   ```sh
   mkdir -p -m 700 ~/.config/outlook2gcal
   cp -n .env.example ~/.config/outlook2gcal/config.env
   chmod 600 ~/.config/outlook2gcal/config.env
   ```

3. Follow [Set up your own Microsoft app registration](docs/microsoft-setup.md) and fill in `~/.config/outlook2gcal/config.env`.

4. Check that it works. A browser opens for sign-in the first time:

   ```sh
   uv run outlook2gcal read --count-only
   ```

5. Follow [Set up your own Google project](docs/google-setup.md), then sign in and create the dedicated calendar:

   ```sh
   uv run outlook2gcal setup-google
   ```

Credentials and tokens stay in `~/.config/outlook2gcal/`, never in this repo. Protect that folder like a password.

## Usage

```sh
uv run outlook2gcal sync --dry-run       # print what would change
uv run outlook2gcal sync                 # copy changes to Google
uv run outlook2gcal read                 # 7 days back, 60 days ahead
uv run outlook2gcal read --days-back 0 --days-ahead 14
uv run outlook2gcal read --count-only    # no time slots
```

`sync` creates, updates and deletes only what changed, and prints counts. It never touches events without its own tag. If a run would delete an unusually large share of events, it stops and asks for `--force`. Events older than the window stay in Google.

Choose what to copy with `OUTLOOK2GCAL_MODE` in `config.env`, or with `--mode`:

| Mode | Copied to Google |
| --- | --- |
| `busy` (default) | Times only, titled "Busy" |
| `title` | Times and titles |
| `full` | Also the body text, location, online meeting link, organizer and attendees |

`title` and `full` store work data in your Google account. `full` includes other people's names and addresses, and anything in the invitation, such as links and passcodes. Check your organization's rules first. Attendees are listed as text, so Google does not send them invitations. Attachments and images are not copied, and descriptions over Google's limit of 8192 characters are shortened. Each event links back to the original in Outlook.

Changing the mode updates the events in the window on the next run.

For scheduled runs, use `sync --no-browser` and check the exit code: 0 is success, 1 is an error, 3 means sign-in is needed, and 4 means another sync is still running.

`read` prints the number of events and their time slots. It never requests titles from Outlook. The first run opens a browser to sign in; later runs use the cached token. With `--no-browser`, it exits with code 3 when sign-in is needed.

## Development

```sh
uv run pytest
uv run ruff check . && uv run ruff format --check .
```

## License

[MIT](LICENSE)
