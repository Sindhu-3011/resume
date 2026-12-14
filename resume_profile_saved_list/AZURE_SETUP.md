# Microsoft Teams Interview Invites — Setup Guide (No Azure Experience Needed)

This app can automatically create a Microsoft Teams meeting and send an
Outlook calendar invite whenever someone schedules an interview. This guide
walks you through turning that on, one click at a time — you don't need to
know anything about Azure beforehand.

**Until you finish this guide**, interview scheduling still works exactly as
it does today — nothing breaks. Every invite attempt is just recorded as
"Skipped (not configured)" with no error, until the setup below is complete.

---

## Before you start: do you have what you need?

**You do NOT need to create a new account.** You need admin access to your
**company's existing Microsoft 365 account** — the same one your company
already uses for Outlook email and Teams meetings. Every organization that
uses Teams already has this sitting in the background, whether anyone has
used its admin side before or not.

- **If you're the person who manages your company's IT/Microsoft 365
  settings** (or you have "Global Administrator" access) — you're good to
  go, continue to Step 1.
- **If you're not sure, or you know someone else handles that** — send them
  this whole document. They can do Steps 1–7 in about 10 minutes and just
  hand you 4 short values at the end (Step 8), which is all this app
  actually needs.
- You'll also need **one email inbox** at your company that can act as the
  "host" of every interview meeting — e.g. `interviews@yourcompany.com`, or
  even an existing mailbox like HR's. More on this in Step 7.

---

## Step 1 — Sign in to the Azure Portal

1. Open **[portal.azure.com](https://portal.azure.com)** in your browser.
2. Sign in with your **work email** — the same one you use for Outlook/Teams
   at your company. (Not a personal Gmail or Outlook.com account.)

---

## Step 2 — Open "Microsoft Entra ID"

1. At the very top of the page, there's a search bar. Click it and type:
   **Microsoft Entra ID**
2. Click it in the results.

> This page represents your whole company's Microsoft account setup — all
> your users, security settings, and (what we need) a list of registered
> apps. (You might also see this called **"Azure Active Directory"** in
> older screenshots or documentation — Microsoft renamed it, but it's the
> exact same thing.)

---

## Step 3 — Register this app

This step is just telling Microsoft: "this piece of software is going to
need permission to create meetings on our behalf."

1. In the menu on the left side of the page, find and click
   **"App registrations"**.
2. Click **"+ New registration"** near the top of the page.
3. Fill in the form that appears:
   | Field | What to enter |
   |---|---|
   | **Name** | `TalentEdge AI - Interview Scheduling` (just a label — doesn't affect anything technical, type whatever helps you recognize it later) |
   | **Supported account types** | Leave it on the first option: **"Accounts in this organizational directory only"** |
   | **Redirect URI** | Leave this completely blank |
4. Click the **"Register"** button at the bottom.

You'll land on a new page for this app — keep it open, you'll need it for
the next two steps.

---

## Step 4 — Copy two ID numbers

You're now on the app's **"Overview"** page. You'll see a list of fields.
Find these two — each looks like a long string of letters and numbers with
dashes, like `a1b2c3d4-5678-90ab-cdef-1234567890ab`:

- **Application (client) ID**
- **Directory (tenant) ID**

Click the small copy icon next to each one, and paste both somewhere safe
for now (a notes app, a password manager) — label them clearly so you don't
mix them up later.

---

## Step 5 — Create a "client secret" (a password for the app)

1. On the left-side menu of the same app page, click
   **"Certificates & secrets"**.
2. Click the **"Client secrets"** tab, then **"+ New client secret"**.
3. A small panel appears:
   | Field | What to enter |
   |---|---|
   | **Description** | `TalentEdge AI Graph secret` |
   | **Expires** | Pick 12 or 24 months if you're not sure what your company normally uses |
4. Click **"Add"**.
5. A new row appears with a **"Value"** column (not "Secret ID" — a
   different column next to it). **Copy that Value right now.**

   ⚠️ This is the *only* time this value is ever shown in full. If you
   navigate away before copying it, you can't get it back — you'd just
   delete that row and make a new secret.

Save this value alongside the two IDs from Step 4.

---

## Step 6 — Give the app permission to create meetings and invites

1. On the left-side menu, click **"API permissions"**.
2. Click **"+ Add a permission"**.
3. A panel slides in showing a list of Microsoft services. Click
   **"Microsoft Graph"** (usually the first, biggest tile).
4. You'll be asked to pick between two types of permission — click
   **"Application permissions"** (not "Delegated"). This matters: it means
   the app works on its own, not pretending to be any one specific person.
5. A search box appears. Type and check the box next to:
   - `OnlineMeetings.ReadWrite.All`
6. Clear the search box, type again, and check the box next to:
   - `Calendars.ReadWrite`
7. Clear the search box, type again, and check the box next to:
   - `OnlineMeetingTranscript.Read.All`

   This one is what lets the app automatically pull the transcript of a
   finished interview (to check candidate fitment) — without it, every
   interview still gets created and the meeting still happens, but the
   app can never read back what was said, and you'll see `403 Forbidden`
   errors in its logs every time it tries.
8. Click **"Add permissions"** at the bottom of the panel.

You'll now see three permissions listed, each with a **yellow warning
triangle** saying something like "Not granted for [your company]." That's
expected — the next step fixes it.

**Grant consent:** Still on this same page, click the button near the top
that says **"Grant admin consent for [your company name]"**, then confirm
**"Yes"** on the popup. The yellow triangles should turn into **green
checkmarks**.

> If that button is greyed out or you don't see it, your account doesn't
> have admin rights for this last click. Everything you've set up so far is
> saved — just ask someone with Global Administrator access to open this
> same "API permissions" page for this app and click that one button.

---

## Step 7 — Pick the mailbox that "hosts" every meeting

Separately from everything above, pick **one real email inbox** at your
company that will show up as the host/organizer of every interview meeting
this app creates — for example `interviews@yourcompany.com`, or an existing
mailbox like HR's. It just needs to:
- already exist in your company's Microsoft 365, and
- have a Teams/Exchange license (the same kind any normal employee mailbox
  has).

Nothing needs to be installed in this mailbox — it's just used as the
"from" identity when creating meetings.

While you're there, also copy this mailbox's **Object ID** (in Microsoft
Entra ID: **Users** → click this user → it's on their profile page, a value
that looks like `b9e0a971-ce54-476a-baac-c095be896020`). This is different
from anything copied in Step 4 — those were IDs for the *app*; this is the
ID for the *mailbox/user*. You'll need both.

---

## Step 7.5 — Grant a Teams "Application Access Policy" (easy to miss)

This is a separate control from everything in Step 6 — the Azure Portal's
"API permissions" screen cannot grant it, and skipping it is the single
most common reason this integration fails with an error like *"No
application access policy found for this app on the user"* even though
every API permission shows a green checkmark.

It requires **Microsoft Teams PowerShell** (a different tool from the Azure
Portal), run by someone with Teams admin rights (usually the same person
who did Steps 1–6):

1. Open PowerShell and install the module (one-time): \
   `Install-Module -Name MicrosoftTeams -Force`
2. Connect: \
   `Connect-MicrosoftTeams`
3. Create a policy naming this app (use the **Application (client) ID**
   from Step 4):
   ```powershell
   New-CsApplicationAccessPolicy -Identity TalentEdgeAIPolicy `
     -AppIds "<Application (client) ID from Step 4>" `
     -Description "Allow TalentEdge AI to create Teams meetings"
   ```
4. Grant that policy to the organizer mailbox from Step 7 (by UPN or email):
   ```powershell
   Grant-CsApplicationAccessPolicy -PolicyName TalentEdgeAIPolicy `
     -Identity "interviews@yourcompany.com"
   ```
5. This can take anywhere from a couple of minutes up to a few hours to
   take effect tenant-wide — if Step 9 still fails right after doing this,
   wait a bit and try again before assuming something else is wrong.

---

## Step 8 — Hand over the 5 values

By now you should have these 5 things written down:

| # | What it is | Where you got it |
|---|---|---|
| 1 | Directory (tenant) ID | Step 4 |
| 2 | Application (client) ID | Step 4 |
| 3 | Client secret **value** | Step 5 |
| 4 | Organizer mailbox email | Step 7 |
| 5 | Organizer mailbox **Object ID** | Step 7 |

Add them to your `.env` file (the same file your database/email settings
already live in), using these exact names:

```env
AZURE_TENANT_ID=<value #1>
AZURE_CLIENT_ID=<value #2>
AZURE_CLIENT_SECRET=<value #3>
TEAMS_ORGANIZER_UPN=<value #4, e.g. interviews@yourcompany.com>
TEAMS_ORGANIZER_OBJECT_ID=<value #5>
```

Then **restart the app** so it picks up the new values.

(If someone else did Steps 1–7 for you, just ask them for these same 4
values — nothing else from the Azure Portal is needed.)

---

## Step 9 — Check that it worked

1. Make sure the app was restarted after adding the values above.
2. On the Dashboard, schedule a test interview for any candidate.
3. Within a few seconds, the **"Teams Meeting Link"** column for that row
   should show a **Join** button, instead of "Not Sent" or "Failed". Click
   it — it should open a real Teams meeting.
4. Check the organizer mailbox's calendar (the one from Step 7) — the
   interview should appear there, with the candidate's and interviewer's
   email listed as attendees (if you entered an interviewer email when
   scheduling).
5. **If it shows "Failed" instead:** the most common causes are —
   - The green checkmarks from Step 6 never appeared (admin consent wasn't
     actually granted).
   - Step 7.5 (the Teams Application Access Policy) was skipped, or hasn't
     finished propagating yet.
   - The organizer mailbox from Step 7 doesn't exist or has no license.
   - One of the 5 values in Step 8 has a typo or extra space.

---

## Keeping it working: rotating the secret

The "client secret" you created in Step 5 has an expiry date you chose.
Before it expires, repeat Step 5 to create a new one, update
`AZURE_CLIENT_SECRET` in your `.env` file with the new value, and restart
the app. Once that's confirmed working, you can delete the old secret from
the **"Certificates & secrets"** page.

---

## Optional: "Sign in with Microsoft" (SSO)

This lets staff log into the app with their existing Vaisesika Microsoft
account instead of (or alongside) a separate username/password. It reuses
the **same app registration** from Steps 1–5 above — no new app needed —
but needs two more things added to it, since logging a *person* in is a
different kind of permission than the app creating meetings on its own.

**Only someone who already has access to that same app registration
(the one from Steps 1–5) needs to do this** — if that was you, continue
below.

1. In the Azure Portal, go back to **"App registrations"** and open the
   same app you used for Steps 1–7 (search its name or the Client ID you
   already have).
2. Click **"Authentication"** in the left-side menu.
3. Click **"Add a platform"** → choose **"Web"**.
4. Under **"Redirect URIs"**, enter the app's sign-in callback address —
   for example `https://your-talentedge-domain.com/auth/microsoft/callback`
   (ask whoever runs the app what its real web address is; for a purely
   local/test setup this would be `http://127.0.0.1:5001/auth/microsoft/callback`).
5. Click **"Configure"**, then **"Save"** at the top.
6. Click **"API permissions"** in the left-side menu (same page as Step 6
   earlier).
7. Click **"Add a permission"** → **"Microsoft Graph"** → **"Delegated
   permissions"** (not "Application permissions" this time).
8. Check the boxes for: **`openid`**, **`profile`**, **`email`**, and
   **`User.Read`**. Click **"Add permissions"**.
9. Click the **"Grant admin consent for [your organization]"** button
   (same one from Step 6) again, and confirm **Yes**. All the new
   permissions should show a green checkmark.

**Then give the app this one additional value**, alongside the 5 from
Step 8 earlier:

```
AZURE_SSO_REDIRECT_URI=<the exact URL you entered in step 4 above>
```

Restart the app. A **"Sign in with Microsoft"** button will now appear on
the login page automatically — the regular username/password login keeps
working too, side by side.

**Important:** signing in with Microsoft only works for people who
**already have an account** set up in this app's User Management screen,
and whose email there **exactly matches their real Vaisesika Microsoft
email**. It's a different way of proving who you are, not a way to let
new people in — someone with a personal Gmail/Outlook.com address on file
instead of their work email won't be able to use this button until that's
corrected.
