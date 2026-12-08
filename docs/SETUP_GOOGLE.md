# Connect Invoice Downloader to your Gmail (one-time setup)

Google requires every app that reads Gmail to be registered. You'll register your own private copy. It's free and takes about 10 minutes. You only do this **once**.

> **Company Google Workspace?** One person (usually IT) can do this once and send the `credentials.json` file to everyone in the company.

You'll need: a computer browser, and the Google account that receives the invoices.

---

## Step 1: Create a project

1. Go to **https://console.cloud.google.com** and sign in.
2. If asked, accept the Terms of Service.
3. At the top left, click **Select a project** (or the current project name) → **New Project**.
4. Project name: `Invoice Downloader` → **Create**.
5. Wait a few seconds, then click **Select project** in the notification.

✅ *You should see "Invoice Downloader" at the top of the page.*

## Step 2: Turn on the Gmail API

1. In the search bar at the top, type `Gmail API` and click it.
2. Click the blue **Enable** button.

✅ *You should see a page titled "Gmail API" with "API Enabled".*

## Step 3: Set up the sign-in screen

1. In the search bar, type `Google Auth Platform` and open it (older consoles call it **OAuth consent screen**).
2. Click **Get started**.
3. **App name**: `Invoice Downloader`. **User support email**: pick your email → **Next**.
4. **Audience**:
   - **Internal** if your email is a company Google Workspace account (e.g. `you@yourcompany.com`). This is the easiest: you can skip Step 4.
   - **External** if you use a normal `@gmail.com` account.
   → **Next**
5. **Contact information**: your email → **Next** → tick **I agree** → **Continue** → **Create**.

✅ *You should see "OAuth configuration created".*

## Step 4: Publish the app (only if you chose External)

1. In the left menu click **Audience**.
2. Under **Publishing status** click **Publish app** → **Confirm**.

✅ *Publishing status shows "In production".*

> **Why:** while an app is in "Testing", Google ends each sign-in after **7 days**.
>
> You do **not** need to send the app to Google for verification if it is for your own use, or for a few people you know. Unverified apps show a warning at sign-in, and Google limits them to 100 users.

## Step 5: Allow read-only Gmail access

1. In the left menu click **Data Access** → **Add or remove scopes**.
2. In the filter box type `gmail.readonly`.
3. Tick the row `.../auth/gmail.readonly` ("View your email messages and settings") → **Update** → **Save**.

✅ *`gmail.readonly` is listed under "Your restricted scopes".*

> This only lets the app **read** emails. It can't send, delete or change anything.

## Step 6: Download your credentials file

1. In the left menu click **Clients** → **+ Create client**.
2. **Application type**: **Desktop app** (important: not "Web application").
3. Name: `Invoice Downloader` → **Create**.
4. In the popup click **Download JSON**. (Missed it? Click the client name, then the download icon.)
5. Find the downloaded file (it has a long name like `client_secret_1234…json`). You can rename it to `credentials.json`.
6. Move it somewhere safe, e.g. `Documents`.

✅ *You have a file called `credentials.json`.*

> 🔒 Keep this file private: don't post it online, commit it to GitHub or build it into an `.exe` you share. It's fine to send it to coworkers who will use the app.

## Step 7: Connect the app

1. Start the app: `python invoice_dl.py` (see the [README](../README.md#quick-start)).
2. Click **Choose credentials.json…** and pick your file. The app keeps its own copy.
3. Click **Sign in with Google**. Your browser opens. Choose your Google account.
4. You'll see **"Google hasn't verified this app"**. That's expected: it's *your own* app, which you just created. Click **Advanced → Go to Invoice Downloader (unsafe)**.
5. Tick the box to read your email if one is shown → **Continue**.
6. The browser says *"Signed in. You can close this tab…"*. Go back to the app.

✅ *The app shows the main screen with your address at the top right. Setup is done! 🎉*

---

### Switching to another Google account
**Settings → Sign out**, then **Sign in with Google** and pick the other account.

### Got a new credentials file?
**Settings → Change credentials file…**, then sign in again.

Stuck? See [TROUBLESHOOTING.md](TROUBLESHOOTING.md).
