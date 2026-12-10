# Inbox & Assignments

A web app hosted free on **GitHub Pages** that signs you into Microsoft and shows:

- **Teams assignments you haven't turned in**, soonest due first, marked Overdue or Soon. An assignment disappears once it's turned in.
- **Unread Outlook email**, newest first. An email disappears once it's read, whether you open it here, click **✓ Read**, or read it in Outlook.
- **One push notification a day** listing what's still due.

There's no server. Sign-in and all Microsoft data stay in your browser, and a scheduled GitHub Actions job sends the daily reminder.

Your site address will be **https://officialrrated1231-code.github.io/Microsoft-App/**. If the repository or account name differs, use the matching `https://<owner>.github.io/<repo>/` in the steps below.

> Teams assignments come from the Microsoft 365 **Education** API, so they need a school account. Personal Microsoft accounts get email only.

---

## Setup (one time, about 15 minutes)

### 1. Turn on GitHub Pages
Repo → **Settings → Pages → Build and deployment → Source: GitHub Actions**.

### 2. Register the app with Microsoft
1. Go to <https://entra.microsoft.com> → **Applications → App registrations → New registration**.
   - Name: anything, e.g. `Inbox & Assignments`
   - Supported account types: **Accounts in any organizational directory**
   - Redirect URI: platform **Single-page application (SPA)**, value:
     `https://officialrrated1231-code.github.io/Microsoft-App/redirect.html`
2. Copy the **Application (client) ID**.
3. **API permissions → Add a permission → Microsoft Graph → Delegated** and add
   `User.Read`, `Mail.ReadWrite`, `EduAssignments.Read`, `EduRoster.ReadBasic`.
   No client secret is needed.

   If your school requires admin approval for the Edu permissions, sign-in will say so; ask IT to approve the app.

### 3. Fill in `site/config.js`
Put the client ID in `clientId`. Leave `vapidPublicKey` for step 5.

### 4. Publish
Merge into `main` (or push to it). The **Deploy to GitHub Pages** workflow publishes the `site/` folder. Open your site and sign in. Email and assignments should load.

### 5. Daily push notifications
1. Open `https://…/Microsoft-App/setup.html` and click **Generate keys**. The keys are made in your browser.
2. Copy the public key into `site/config.js` → `vapidPublicKey`, then push.
3. In GitHub: **Settings → Secrets and variables → Actions → New repository secret**, and add:
   - `VAPID_PUBLIC_KEY`: the public key
   - `VAPID_PRIVATE_KEY`: the private key. This goes only in the secret, never in a file.
4. In the app, click **Turn on** and allow notifications, then click **Copy device code**. Save it as the secret `PUSH_SUBSCRIPTIONS`. For more devices, put each device's code on its own line in that one secret.
5. To test: **Actions → Daily assignment reminder → Run workflow**.

**iPhone/iPad:** open the site in Safari, tap **Share → Add to Home Screen**, open it from the home screen, then do step 4 there (iOS 16.4 or later).

**Changing the time:** edit the `cron` line in `.github/workflows/daily-reminder.yml`. GitHub uses UTC: `0 13 * * *` is 8 AM Eastern in winter and 9 AM in summer. Also update `reminderTimeLabel` in `config.js` so the app shows the right time.

---

## How the reminder works and its limits

GitHub Pages can't run code on a schedule, and the app never sends your Microsoft login to any server. So:

1. Each time you open the app, it saves the list of outstanding assignments on your device.
2. Once a day, GitHub Actions sends each device a push with no content.
3. The device builds the notification from that saved list.

This means the reminder reflects the list **as of the last time you opened the app** on that device. Anything you turned in since then still appears until you open the app again.

Other notes:
- GitHub can run scheduled workflows a few minutes late. In public repositories, GitHub **pauses scheduled workflows after 60 days with no commits**. If that happens, re-enable the workflow from the Actions tab.
- **Preview** in the app shows today's notification on that device right away.

## Files

| What | Where |
|---|---|
| App: sign-in (MSAL.js), Graph calls, UI | `site/app.js`, `site/index.html`, `site/styles.css` |
| Sign-in return page | `site/redirect.html` |
| Your settings | `site/config.js` |
| Notification handling (service worker) | `site/sw.js` |
| Push key generator | `site/setup.html` |
| Daily push sender | `scripts/send-reminder.js`, `.github/workflows/daily-reminder.yml` |
| Pages deploy | `.github/workflows/pages.yml` |
| MSAL library (vendored; refresh with `npm install && npm run vendor`) | `site/vendor/` |

**Run locally:** `npm run serve`, then open <http://localhost:8080>. For sign-in to work locally, also add `http://localhost:8080/redirect.html` as an SPA redirect URI in Azure.

An assignment counts as done when its submission status is `submitted`, `returned` or `excused`. One sent back for revision (`reassigned`) shows up again.
