# outlook2gcal

One-way sync from an Outlook (Microsoft 365) calendar to a dedicated Google Calendar.

> **Status: planning.** Nothing is implemented yet. See [TODO.md](TODO.md).

## Design

- **Outlook is read only through the Microsoft Graph API.** No published ICS feeds, no Power Automate, no desktop Outlook.
- **One-way.** Outlook is the source of truth and is never written to.
- **Private by default.** Events appear in Google as "Busy". Titles are opt-in. Bodies, attendees and meeting links are never copied.
- **Incremental.** Only events that changed are created, updated or deleted.
- **Dedicated calendar.** The tool only touches events it created, in a calendar made for it.

## Before you use it

Even "Busy" blocks copy your schedule to another service. Check that your organization allows this.
