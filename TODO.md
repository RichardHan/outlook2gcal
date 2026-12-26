# TODO

Each milestone should be its own PR.

## 1. Project setup

- [x] Python package with an `outlook2gcal` command
- [x] `.env.example` with placeholder values only
- [x] Keep tokens outside the repo (`~/.config/outlook2gcal/`, file mode `0600`)
- [x] CI: lint, tests and secret scanning
- [x] Choose a license

## 2. Read Outlook (Microsoft Graph)

- [x] Sign in with MSAL: use the cached token first, open a browser only when needed
- [x] Request `Calendars.Read` only
- [x] Read `/me/calendarView`, which expands recurring meetings
- [x] Follow `@odata.nextLink` to the last page
- [x] Respect `Retry-After` on 429 and retry temporary 5xx errors
- [x] Skip cancelled and declined events
- [x] Configurable window (default: 7 days back, 60 days ahead)

## 3. Write Google Calendar

- [x] OAuth desktop sign-in with the `calendar.app.created` scope only
- [x] Create a dedicated calendar on first run and remember its ID
- [x] Document Google Cloud setup ([docs/google-setup.md](docs/google-setup.md))

## 4. Sync

- [x] Use a hashed source ID as the Google event ID, and store a tag and a content hash in private extended properties
- [x] Compare both sides, then create, update or delete only the differences
- [x] Handle all-day events (Google end dates are exclusive) and time zones
- [x] `--dry-run` prints the counts without writing
- [x] Running twice with no changes writes nothing

### Safety rules

- [x] Never change or delete an event without this tool's tag
- [x] Delete nothing unless every Outlook page was read successfully
- [x] Stop and ask for `--force` if a run would delete an unusually large share of events

## 5. Privacy

- [x] Default mode `busy`: time only, title "Busy"
- [x] Optional mode `title`: time and title
- [x] Optional mode `full`: also body text, attendees, location and meeting link
- [x] Never set Google attendees, so nobody receives an invitation
- [x] Do not log event titles or tokens

## 6. Run on a schedule

- [ ] macOS `launchd` example, every 15 minutes
- [x] Lock so two runs cannot overlap
- [x] Clear message and non-zero exit code when sign-in is needed

## 7. Tests

- [x] Fake Graph and Google clients with made-up events only
- [x] Cover recurring, moved, cancelled, declined, all-day and multi-day events
- [x] Cover paging failure, large deletions and a run interrupted halfway

## Out of scope for now

- Two-way sync
- More than one source calendar

## Prior art

[gboeing/outlook-to-google-calendar](https://github.com/gboeing/outlook-to-google-calendar) (MIT) does a one-way sync by deleting and re-adding every event when anything changes. If code is reused from it, keep its copyright notice.
