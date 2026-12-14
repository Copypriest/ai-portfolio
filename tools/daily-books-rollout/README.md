# Daily books rollout

Update every client's Daily books back end from your own computer with one command.
The app itself (GitHub Pages) already updates on its own; this tool handles the
Apps Script code that lives in each client's Google Sheet.

## One-time setup on your PC

1. Install **Node.js LTS** from https://nodejs.org (accept the defaults). Close and reopen PowerShell.
2. Install clasp, Google's Apps Script command-line tool:
   ```
   npm install -g @google/clasp
   ```
3. Sign in with the Google account you'll use to manage clients:
   ```
   clasp login
   ```
4. Switch on the **Google Apps Script API** for that account:
   https://script.google.com/home/usersettings
5. Put this folder somewhere private on your PC (not inside a public repo), for example
   `C:\Users\pc\daily-books-rollout`.

## Adding a client (once per client)

1. When you set the client up, ask the owner to share their Google Sheet with your
   Google account as **Editor** (Share button in the Sheet).
2. Copy `clients.example.json` to `clients.json` (first time only) and add a block:
   - **name**: anything you'll recognise.
   - **scriptId**: in the client's Apps Script, Project Settings (gear icon) > IDs > Script ID.
   - **deploymentId**: the long ID inside their web app link,
     `https://script.google.com/macros/s/`**`THIS_PART`**`/exec`.
   - **test**: `true` for your own test shop. Test shops are always updated first; if one
     fails, the tool stops before touching real clients.
   - **skip**: `true` to leave a client out for now.

`clients.json` holds links to your clients' data. Keep it private and never commit it
(the `.gitignore` here already excludes it).

## Shipping an update

1. Put the new `Code.gs` in the `backend` folder. Raise `BACKEND_VERSION` at the top of the
   file (for example `2.1.0` to `2.2.0`) so the tool can confirm each client updated.
2. Test it on your test shop:
   ```
   node rollout.mjs --only "My test shop"
   ```
3. Roll it out to everyone:
   ```
   node rollout.mjs
   ```
   Type `yes` when asked. For each client the tool pushes the code, redeploys their
   existing web app (their link and installed apps keep working), and checks the live
   app now reports the new version. Results are saved to `rollout-log.txt`.

## Other commands

| Command | What it does |
|---|---|
| `node rollout.mjs --check` | Shows which version every client is running. Changes nothing. |
| `node rollout.mjs --dry-run` | Shows the order and current versions. Changes nothing. |
| `node rollout.mjs --only "Name"` | Updates one client. |
| `node rollout.mjs --yes` | Skips the "type yes" question. |

## Good to know

- **The evening email picks up new code as soon as it's pushed.** Google runs timers on the
  latest saved code, not on a deployment.
- **New tabs and columns are added automatically.** The back end upgrades a client's Sheet
  the first time the app talks to it after an update, without touching existing data. If an
  update changes the evening email time logic, run `setup` once in that client's Apps Script.
- **Check who the app runs as after your first rollout.** In the client's Apps Script, open
  Deploy > Manage deployments and look at "Execute as". If it now shows your account rather
  than the owner's, the app still works (you're an Editor), but the "Email it now" button
  would send from your address. The scheduled evening email keeps running as whoever ran
  `setup`.
- **Rolling back:** put the previous `Code.gs` back in `backend` (with a higher version
  number) and run the tool again. Each client's Sheet also has File > Version history.
- **If a client fails:** the log shows clasp's message. The usual causes are that you're not
  an Editor on their Sheet, the Apps Script API is off, or the scriptId or deploymentId
  is wrong.
