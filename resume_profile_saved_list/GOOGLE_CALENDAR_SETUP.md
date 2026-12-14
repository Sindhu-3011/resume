# Google Calendar Interview Discovery — Setup Guide (No Google Cloud Experience Needed)

This app can automatically find interviews a recruiter scheduled by hand
directly in their own Google Calendar (not through this app's own
"Schedule Interview" button) and show them on the Dashboard calendar too —
so nothing falls through the cracks just because it wasn't entered here
first.

**Until you finish this guide**, everything else keeps working exactly as
it does today — nothing breaks. The app simply has nothing to show from
Google Calendar until this is set up.

---

## Before you start: do you have what you need?

You need **Super Admin access to your company's Google Workspace account**
(`admin.google.com`) — the same account that manages everyone's
`@vaisesika.in` email and calendars.

- **If you're the person who manages Google Workspace for the company** —
  you're good to go, continue to Step 1.
- **If you're not sure, or someone else handles that** — send them this
  whole document. The steps below take about 10–15 minutes.

This setup is a one-time **organization-wide** grant — once done, the app
can read every recruiter's calendar automatically, with no action needed
from any individual recruiter.

---

## Step 1 — Create a Google Cloud project (or reuse an existing one)

1. Open **[console.cloud.google.com](https://console.cloud.google.com)** and
   sign in with your Workspace admin account.
2. At the top, click the project dropdown and click **"New Project"** (or
   pick an existing one if your company already has one for other tools).
3. Give it any name, e.g. `TalentEdge AI Integration`, and click **"Create"**.

---

## Step 2 — Turn on the Google Calendar API

1. With your project selected, use the search bar at the top and type:
   **Google Calendar API**
2. Click it in the results, then click the blue **"Enable"** button.

---

## Step 3 — Create a Service Account

A "service account" is a robot identity this app uses to call Google's API
on its own — it's not a real person's login.

1. In the search bar, type **"Service Accounts"** and open that page.
2. Click **"+ Create Service Account"**.
3. Give it a name, e.g. `talentedge-calendar-reader`, then click
   **"Create and Continue"**.
4. You can skip the optional "grant access" steps — click **"Done"**.
5. Click on the service account you just created to open its details page.

---

## Step 4 — Create and download its key file

1. Still on the service account's details page, click the **"Keys"** tab.
2. Click **"Add Key"** → **"Create new key"**.
3. Choose **JSON**, then click **"Create"**.
4. A `.json` file downloads automatically — **keep this safe, it's a
   password**. Send it to whoever manages this app's server (not by email —
   use a secure channel like a password manager or encrypted file share).

---

## Step 5 — Copy the service account's Client ID

1. Still on the service account's details page, look for a field called
   **"Unique ID"** (a long number, not the email address). Copy it.

   This is different from the `...@...iam.gserviceaccount.com` email on the
   same page — that's the account's name, this number is what Google
   Workspace needs in the next step.

---

## Step 6 — Authorize it in Google Workspace (the important step)

This is the step that actually grants access — everything above just
created the robot identity, this tells your company's Google Workspace to
trust it.

1. Open **[admin.google.com](https://admin.google.com)** and sign in as a
   Super Admin.
2. Go to **Security** → **Access and data control** → **API controls**.
3. Click **"Manage Domain Wide Delegation"**.
4. Click **"Add new"**.
5. **Client ID**: paste the Unique ID number from Step 5.
6. **OAuth Scopes**: paste exactly this (read-only, nothing can be changed
   or deleted through this access):
   ```
   https://www.googleapis.com/auth/calendar.readonly
   ```
7. Click **"Authorize"**.

> If you don't see "Manage Domain Wide Delegation," your account doesn't
> have Super Admin rights for this step — ask whoever does to complete just
> this one step; everything from Steps 1–5 is already done and saved.

---

## Step 7 — Hand off the key file

Give the `.json` file from Step 4 to whoever manages this app's server.
They'll place it on the server and point the app at it with one setting
(`GOOGLE_SERVICE_ACCOUNT_KEY_FILE`) — no code changes needed on your side.

Once that's done, the app checks every recruiter's calendar automatically
every 15 minutes for anything that looks like an interview (by its title —
e.g. "Interview," "Screening," "Technical Round"), and shows it on the
Dashboard calendar.

---

## What "read-only" means here

The scope used (`calendar.readonly`) can only ever **look at** calendar
events — it cannot create, edit, cancel, or delete anything on anyone's
calendar. It's the same level of access as someone viewing your calendar as
a guest, just automated.
