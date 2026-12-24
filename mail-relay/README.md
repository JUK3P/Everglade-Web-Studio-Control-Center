# iCloud Mail relay

Client Hub shows emails from a client. Gmail and Outlook work in the browser.
Apple does not let a web page read iCloud Mail. This small Cloudflare Worker
reads iCloud Mail for you and sends back only the email headers (from, subject,
date). It does not store your password. Your iCloud email and app-specific
password come with each request and stay in the browser tab.

## What you need

- A free Cloudflare account: <https://dash.cloudflare.com/sign-up>
- Node.js 18 or newer: <https://nodejs.org>
- Your iCloud email address and an app-specific password.

## 1. Make an app-specific password

1. Open <https://appleid.apple.com> and sign in.
2. Go to **Sign-In and Security** → **App-Specific Passwords**.
3. Click **+**, name it `Everglade Client Hub`, and click **Create**.
4. Copy the password (it looks like `xxxx-xxxx-xxxx-xxxx`). You will paste it
   in Client Hub, not in this folder.

## 2. Put the Worker online

1. Open a terminal in this `mail-relay` folder.
2. Run:

   ```
   npx wrangler deploy
   ```

3. The first time, Wrangler opens a browser window. Log in to Cloudflare and
   allow access.
4. Wrangler prints the address of your Worker, for example:

   ```
   https://ews-mail-relay.your-name.workers.dev
   ```

5. Copy that address. Open it in a browser: a `405` message with
   `{"ok":false,"error":"method"}` means the Worker is running.

## 3. Allow your page

`wrangler.toml` already allows `https://juk3p.github.io`. If you open Client Hub
from another address, add that origin (just the scheme and host, for example
`https://example.com`) to `ALLOWED_ORIGINS` in `wrangler.toml`, separate values
with commas, and run `npx wrangler deploy` again.

## 4. Connect in Client Hub

1. Open Client Hub and sign in.
2. Open a client that has an email address.
3. In **Emails from this client**, find **iCloud Mail**.
4. Fill in:
   - **Relay address**: the `https://...workers.dev` address from step 2.
   - **iCloud email**: your own iCloud email address.
   - **App-specific password**: the password from step 1.
5. Click **Save and connect**.

The relay address is saved in this browser. The iCloud email and app-specific
password are kept only in this browser tab. Close the tab and type them again
next time.

## API (for reference)

`POST <relay-url>` with JSON body:

```json
{ "email": "client@example.com", "user": "owner@icloud.com", "pass": "xxxx-xxxx-xxxx-xxxx" }
```

Success:

```json
{ "ok": true, "items": [
  { "from": "Name <addr@example.com>", "subject": "Hello", "date": 1712345678000, "snippet": "", "href": "https://www.icloud.com/mail/" }
] }
```

Errors: `400 bad-request`, `401 auth`, `403 origin`, `405 method`, `502 imap`.

If you see "The iCloud relay could not read iCloud Mail", press **Try again**.
Cloudflare sometimes drops the first outgoing connection. If it keeps failing,
check that the app-specific password is correct and that you used your iCloud
email address as the **iCloud email**.
