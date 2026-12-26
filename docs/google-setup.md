# Set up your own Google project

This tool does not ship with a shared Google app. Each user creates their own Google Cloud project and OAuth client, so your credentials and calendar access stay under your control. You do this once.

> The tool can create its calendar, but does not copy events yet (milestone 4 in [TODO.md](../TODO.md)).

You do **not** need to create a destination calendar. The tool creates its own in step 4 and will not touch your other calendars.

## 1. Create the project and OAuth client

Google's **Personal mode** is the simplest choice: only your own account can sign in, no app verification is needed, and sign-in does not expire after 7 days.

1. In your browser, sign in with **the Google account whose calendar you want to sync to**. With Personal mode, no other account will work.
2. Open the [Personal mode page](https://console.cloud.google.com/auth/overview/personal).
3. Create a new project, or select an existing Personal mode project.
4. For **Application type**, choose **Desktop app**.
5. Accept the terms and click **Continue**.
6. In the **OAuth client created** dialog, click **Download JSON**. Do this before closing the dialog, because Google shows the full client secret only once.

A project's user type cannot be changed to or from Personal later. If you already have an External or Internal project, create a new one.

## 2. Enable the Google Calendar API

1. Open the [Google Calendar API page](https://console.cloud.google.com/apis/library/calendar-json.googleapis.com).
2. Check that the project selector at the top shows the project from step 1.
3. Click **Enable**.

## 3. Store the credentials outside the repo

The `*` matches the long name Google gives the file:

```sh
mkdir -p -m 700 ~/.config/outlook2gcal
install -m 600 ~/Downloads/client_secret_*.json ~/.config/outlook2gcal/google_client.json
```

If you downloaded more than one, use the full file name instead, including `.json`.

Then delete the copy in your downloads folder. Never commit this file or paste it into an issue.

## 4. Sign in and create the calendar

```sh
uv run outlook2gcal setup-google
```

A browser opens for sign-in. The tool then creates a calendar named "Outlook" and remembers it. Use `--name "Work"` to choose another name. Running the command again reuses the same calendar.

## Permission requested

The tool requests only `https://www.googleapis.com/auth/calendar.app.created`. It lets the tool create secondary calendars and manage the events on them.

## If you cannot use Personal mode

Use the standard setup in place of step 1, then continue with step 2:

1. Create a project in the [Google Cloud console](https://console.cloud.google.com/projectcreate).
2. Open [Google Auth Platform](https://console.cloud.google.com/auth/overview), click **Get started** and fill in the app name and contact email. For the audience, choose **External**. Google Workspace users can choose **Internal** if the project belongs to their organization.
3. For External, open [Audience](https://console.cloud.google.com/auth/audience) and add your Google account under **Test users**.
4. Open [Clients](https://console.cloud.google.com/auth/clients), click **Create client**, choose **Desktop app** and download the JSON.

While an External app's publishing status is **Testing**, sign-in expires after 7 days and you have to sign in again. Publishing the app removes that limit, but Google may show an "unverified app" warning.

## Troubleshooting

| Problem | Fix |
| --- | --- |
| `client_user_mismatch` | You signed in with a different account from the one that created the Personal mode project. |
| `org_internal` | The app is Internal and your account is outside that organization. |
| `accessNotConfigured` | The Calendar API is not enabled in this project. Repeat step 2. |
| Sign-in is needed every 7 days | The app is External and in Testing. Use Personal mode instead. |
| You lost the client secret | Open [Clients](https://console.cloud.google.com/auth/clients), select the client and add a new secret. |
| The calendar from an earlier run was not found | You deleted it or signed in with another account. Run `setup-google --recreate` to make a new one. |
| A work or school account is blocked | Your administrator may restrict third-party apps. Ask them, or use an account you manage. |

Google's reference: [quick setup for personal use](https://support.google.com/cloud/answer/15544987#personal-mode-onboarding) and [app audience](https://support.google.com/cloud/answer/15549945).
