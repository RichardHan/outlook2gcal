# Set up your own Microsoft app registration

The tool signs in to Microsoft Graph through an app registration in your organization's Microsoft Entra ID. If your organization already gave you one, check that it has the redirect URI and permission below, then go to step 4.

Many organizations let only administrators register apps or approve permissions. If a step is blocked, ask your administrator.

## 1. Register the app

1. Sign in to the [Microsoft Entra admin center](https://entra.microsoft.com) with your work or school account.
2. Go to **Entra ID > App registrations** and select **New registration**.
3. Enter a name, and choose the **single tenant** account type.
4. Select **Register**.
5. On the **Overview** page, note the **Application (client) ID** and the **Directory (tenant) ID**.
6. Open **Authentication** and add a redirect URI for the **Web** platform. It must match exactly:

   ```
   http://localhost:5050/auth/callback
   ```

## 2. Add the calendar permission

1. Open **API permissions** and select **Add a permission > Microsoft Graph > Delegated permissions**.
2. Select **Calendars.Read** and add it.

Do not add more permissions. Microsoft can return a token with every permission already approved for the app, even though this tool asks for `Calendars.Read` only. For the same reason, prefer a new registration over one shared with other tools.

## 3. Create a client secret

Open **Certificates & secrets**, select **New client secret**, and copy the **Value** (not the Secret ID) right away. It is shown only once, and it expires on the date you choose.

## 4. Fill in the configuration

Open `~/.config/outlook2gcal/config.env`, created in the [README setup](../README.md#setup), and set:

| Setting | Value |
| --- | --- |
| `MS_TENANT_ID` | Directory (tenant) ID |
| `MS_CLIENT_ID` | Application (client) ID |
| `MS_CLIENT_SECRET` | Client secret value |

## Troubleshooting

| Problem | Fix |
| --- | --- |
| `Check MS_TENANT_ID` | The tenant ID is wrong or still the placeholder. |
| `AADSTS50011` | The redirect URI does not match the one in step 1. |
| `AADSTS7000215` | The client secret is wrong. Check that you copied the Value, not the Secret ID. |
| `AADSTS7000222` | The client secret expired. Create a new one. |
| `AADSTS65001`, or a page asking for admin approval | The permission is not approved. Ask your administrator. |
| Port 5050 is in use | Close the other program that uses it, then try again. |
