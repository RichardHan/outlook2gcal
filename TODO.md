# TODO

Each milestone should be its own PR.

## 1. Project setup

- [ ] Python package with an `outlook2gcal` command
- [ ] `.env.example` with placeholder values only
- [ ] Keep tokens outside the repo (`~/.config/outlook2gcal/`, file mode `0600`)
- [ ] CI: lint, tests and secret scanning
- [ ] Choose a license

## 2. Read Outlook (Microsoft Graph)

- [ ] Sign in with MSAL: use the cached token first, open a browser only when needed
- [ ] Request `Calendars.Read` only
- [ ] Read `/me/calendarView`, which expands recurring meetings
- [ ] Follow `@odata.nextLink` to the last page
- [ ] Respect `Retry-After` on 429 and retry temporary 5xx errors
- [ ] Skip cancelled and declined events
- [ ] Configurable window (default: 7 days back, 60 days ahead)

## 3. Write Google Calendar

- [ ] OAuth desktop sign-in with the narrowest scope that works (try `calendar.app.created` first)
- [ ] Create a dedicated calendar on first run and remember its ID
- [ ] Document Google Cloud setup, including that refresh tokens expire after 7 days while the OAuth app is in "Testing"

## 4. Sync

- [ ] Tag each Google event with a hashed source ID and a content hash in private extended properties
- [ ] Compare both sides, then create, update or delete only the differences
- [ ] Handle all-day events (Google end dates are exclusive) and time zones
- [ ] `--dry-run` prints the counts without writing
- [ ] Running twice with no changes writes nothing

### Safety rules

- [ ] Never change or delete an event without this tool's tag
- [ ] Delete nothing unless every Outlook page was read successfully
- [ ] Stop and ask for `--force` if a run would delete an unusually large share of events

## 5. Privacy

- [ ] Default mode `busy`: time only, title "Busy"
- [ ] Optional mode `title`: time and title
- [ ] Never copy body, attendees, location or meeting links
- [ ] Do not log event titles or tokens

## 6. Run on a schedule

- [ ] macOS `launchd` example, every 15 minutes
- [ ] Lock so two runs cannot overlap
- [ ] Clear message and non-zero exit code when sign-in is needed

## 7. Tests

- [ ] Fake Graph and Google clients with made-up events only
- [ ] Cover recurring, moved, cancelled, declined, all-day and multi-day events
- [ ] Cover paging failure, large deletions and a run interrupted halfway

## Out of scope for now

- Two-way sync
- More than one source calendar

## Prior art

[gboeing/outlook-to-google-calendar](https://github.com/gboeing/outlook-to-google-calendar) (MIT) does a one-way sync by deleting and re-adding every event when anything changes. If code is reused from it, keep its copyright notice.
