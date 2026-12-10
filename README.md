# Inbox & Assignments

A small web app that signs you into Microsoft and shows:

- **Teams assignments you haven't turned in** (soonest due first, with Overdue / Soon tags). An assignment disappears once it's turned in.
- **Unread Outlook email** (newest first). An email disappears once it's read, whether you open it here, click **✓ Read**, or read it in Outlook.
- **A daily push notification** at a set time listing what's still due.

The page re-checks every minute and whenever you switch back to it, so anything you finish elsewhere drops off by itself.

> Teams assignments come from the Microsoft 365 **Education** API, so they need a school account. Personal Microsoft accounts get email only.

## 1. Register the app in Azure (one time, about 5 minutes)

1. Go to <https://entra.microsoft.com> → **Applications → App registrations → New registration**.
   - Name: anything, e.g. `Inbox & Assignments`
   - Supported account types: **Accounts in any organizational directory** (or *this directory only* for your school's tenant)
   - Redirect URI: platform **Web**, value `http://localhost:3000/auth/redirect`
2. Copy the **Application (client) ID** to use as `AZURE_CLIENT_ID`.
3. **Certificates & secrets → New client secret**, then copy the *Value* to use as `AZURE_CLIENT_SECRET`.
4. **API permissions → Add → Microsoft Graph → Delegated** and add:
   `User.Read`, `Mail.ReadWrite`, `EduAssignments.Read`, `EduRoster.ReadBasic`, `offline_access`.

   If your school requires admin consent for the Edu permissions, ask IT to grant it (or click **Grant admin consent** if you're an admin).

## 2. Run it

```bash
npm install
cp .env.example .env     # fill in AZURE_CLIENT_ID, AZURE_CLIENT_SECRET, SESSION_SECRET, REMINDER_TIME, TZ
npm start
```

Open <http://localhost:3000>, sign in, then click **Turn on** under *Daily assignment reminder*. Use **Send test** to check that notifications arrive.

## Push notifications: what to know

- The server sends the daily reminder, so **it has to keep running** for notifications to arrive. Your browser can be closed.
- Push only works on `localhost` or over **HTTPS**. To get notifications on your phone, deploy the server somewhere with HTTPS (Render, Railway, Fly.io, Azure App Service or a VPS), set `BASE_URL` to that address, and add `BASE_URL/auth/redirect` as another redirect URI in Azure.
- **iPhone/iPad:** open the site in Safari, tap **Share → Add to Home Screen**, open it from the home screen, then tap **Turn on** (iOS 16.4 or later).
- Set the time with `REMINDER_TIME` (24-hour clock) and `TZ` (for example `America/Chicago`).

## How it works

| Piece | File |
|---|---|
| Microsoft sign-in (MSAL auth-code flow, refresh tokens cached on disk so the daily job works while you're away) | `src/server.js`, `src/store.js` |
| Graph calls: `GET /me/mailFolders/inbox/messages?$filter=isRead eq false`, `PATCH /me/messages/{id}`, `GET /education/me/assignments?$expand=submissions` | `src/graph.js` |
| Daily reminder (`node-cron` + `web-push`, VAPID keys generated on first run) | `src/server.js` |
| UI and service worker (installable PWA) | `public/` |

An assignment counts as done when its submission status is `submitted`, `returned` or `excused`. One sent back for revision (`reassigned`) shows up again.

Tokens, push subscriptions and VAPID keys live in `data/`, which git ignores. Signing out deletes your tokens and push subscriptions.
