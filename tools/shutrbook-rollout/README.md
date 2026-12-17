# Shutrbook rollout

Update every business's Shutrbook back end from your own computer with one command.

The app itself (on Netlify) updates on its own. This tool updates the code behind each
business's Google Sheet (its Apps Script), which the app talks to.

## One-time setup on your PC

1. Install **Node.js LTS** from https://nodejs.org (accept the defaults). Close and reopen PowerShell.
2. Install clasp, Google's Apps Script command-line tool:
   ```
   npm install -g @google/clasp
   ```
3. Sign in with the Google account you use to manage businesses (a browser window opens; click Allow):
   ```
   clasp login
   ```
4. Switch on the **Google Apps Script API** for that account:
   https://script.google.com/home/usersettings
5. Put this folder somewhere private on your PC, for example `C:\Users\pc\shutrbook-rollout`.
   Never put it inside a public repo.

## Adding a business (once per business)

1. Ask the owner to share their Shutrbook Google Sheet with your Google account as **Editor**
   (Share button in the Sheet).
2. Copy `clients.example.json` to `clients.json` (first time only) and add a block for the business:
   - **name**: anything you'll recognise.
   - **scriptId**: in the business's Google Sheet, Extensions > Apps Script > Project Settings
     (gear icon) > IDs > Script ID.
   - **deploymentId**: the long ID inside their app link,
     `https://script.google.com/macros/s/`**`THIS_PART`**`/exec`.
   - **test**: `true` for your own test business. Test businesses are always updated first;
     if one fails, the tool stops before touching real businesses.
   - **skip**: `true` to leave a business out for now.

`clients.json` holds links to your clients' data. Keep it private and never commit it
(the `.gitignore` here already excludes it).

## Sending an update

1. Put the new `Code.gs` in the `backend` folder. Raise `BACKEND_VERSION` at the top of the
   file (for example `2.3.0` to `2.4.0`) so the tool can confirm each business updated.
2. Open PowerShell in this folder:
   ```
   cd C:\Users\pc\shutrbook-rollout
   ```
3. See what everyone is running (changes nothing):
   ```
   node rollout.mjs --check
   ```
4. Test it on your test business:
   ```
   node rollout.mjs --only "My test shop"
   ```
5. Send it to everyone, and type `yes` when asked:
   ```
   node rollout.mjs
   ```
   For each business the tool uploads the code, updates their existing app link (the link and
   installed apps keep working), and checks the business now reports the new version.
   Results are saved to `rollout-log.txt`.

## All commands

| Command | What it does |
|---|---|
| `node rollout.mjs --check` | Shows which version every business is running. Changes nothing. |
| `node rollout.mjs --dry-run` | Shows the order and current versions. Changes nothing. |
| `node rollout.mjs --only "Name"` | Updates one business. |
| `node rollout.mjs` | Updates every business (test ones first). |
| `node rollout.mjs --yes` | Skips the "type yes" question. |

## Good to know

- **The evening email uses new code as soon as it's uploaded.** Google runs timers on the
  latest saved code.
- **New tabs and columns are added automatically** the first time the app talks to an updated
  Sheet, without touching existing data.
- **Who the emails come from:** after an update, open the business's Apps Script, then
  Deploy > Manage deployments, and look at "Execute as". If it shows your account instead of
  the owner's, receipts and invoices sent by email from the app would come from your Gmail.
  The scheduled evening summary keeps sending from whoever ran `setup`.
- **Rolling back:** put the previous `Code.gs` back in `backend` (with a higher version number)
  and run the tool again. Each Sheet also has File > Version history.
- **If a business fails:** the log shows Google's message. The usual causes are that you're not
  an Editor on their Sheet, the Apps Script API is off, or the scriptId or deploymentId is wrong.
