# CLAUDE.md

One-way Outlook to Google Calendar sync. The plan is in `TODO.md`.

## Rules

- **This repo is public.** Never commit tokens, client IDs or secrets, tenant IDs, email addresses, organization names, or real calendar data. Tests and examples use made-up events.
- **Read Outlook only through the Microsoft Graph API.** Do not add ICS feeds, Power Automate, or desktop Outlook as a source.
- **Never write to Outlook.** Request read-only Graph scopes.
- **Default to `busy` mode.** Request and copy titles only in `title` mode, and bodies, people, locations and meeting links only in `full` mode. The user must opt in to both.
- **Never set Google `attendees`.** Google could send them invitations. List people as text in the description.
- **Only modify Google events that carry this tool's tag.**
