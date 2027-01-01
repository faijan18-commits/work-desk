# Google Drive as the single data inbox — one-time setup

This lets the cloud build read your data files from **one private Google Drive
folder** instead of email. No 25 MB limit (the 44 MB V Score works), one place
to drop/update everything. You do this **once**; after that you just keep the
files in the folder up to date.

Until you finish all the steps, nothing changes — the system keeps reading from
email exactly as before. Drive only switches on once both secrets below exist.

---

## Step 1 — Create a "service account" (a robot that can read the folder)

1. Go to **https://console.cloud.google.com/** and sign in with your
   **faijan.labs** Google account.
2. Top bar → **project picker** → **New Project** → name it `workdesk` → **Create**.
   (If you already have a project, you can reuse it.)
3. Left menu (≡) → **APIs & Services → Library** → search **Google Drive API** →
   open it → **Enable**.
4. Left menu → **APIs & Services → Credentials** → **Create credentials** →
   **Service account**.
   - Name: `workdesk-reader` → **Create and continue** → **Done** (skip the
     optional role steps).
5. On the Credentials page, click the new `workdesk-reader@...` service account →
   **Keys** tab → **Add key → Create new key → JSON → Create**.
   A `.json` file downloads. **Keep it safe — it's like a password.**
6. Open that `.json` file in Notepad and **copy its entire contents**. Also note
   the `client_email` line inside it — it looks like
   `workdesk-reader@workdesk-xxxxx.iam.gserviceaccount.com`.

## Step 2 — Make the Drive folder and share it with the robot

1. In **Google Drive** (same account), create a folder, e.g. **`WorkDesk Data`**.
2. Right-click it → **Share** → paste the `client_email` from Step 1 →
   set it to **Viewer** → **Send**.
3. Open the folder. Its web address looks like
   `https://drive.google.com/drive/folders/XXXXXXXXXXXXXXXXX`.
   The part after `/folders/` is the **folder ID** — copy it.

## Step 3 — Add two secrets to GitHub

1. Go to your repo → **Settings → Secrets and variables → Actions →
   New repository secret**. Add these two:
   - **`GOOGLE_SA_KEY`** → paste the *entire* JSON contents from Step 1.5.
   - **`DRIVE_FOLDER_ID`** → paste the folder ID from Step 2.3.

That's it. The build already runs every 15 minutes, so it will start reading
the folder automatically.

## Step 4 — How to name the files in the folder

The system picks each file by what's in its **file name** (case doesn't matter):

| Put this file in the folder | Name must contain |
|---|---|
| PSP Tracker | `PSP` (and end in `.xlsb` or `.xlsx`) |
| Channel update (WOA) | `Channel` |
| H&B V Score | `V Score` or `VScore` or `V_Score` |
| Party master (per RS) | `Party Master` **and** the RS code (e.g. `10C253`) |
| Beat utility (per RS) | `Beat Mapping` **and** the RS code |

To update a month, just **replace the file in the folder** (or drop a new one) —
the next build uses the newest matching file. Email still works as a backup for
anything not in the folder.

## Notes
- The folder and files stay **private** (shared only with the robot). What the
  app downloads is still encrypted.
- Right now Drive is wired for the **KPI channel** (PSP / V Score / Channel) and
  **Monthly** (Party master / Beat utility) builds — the files that were too big
  or awkward for email. The other reports (QOC, SGSA, ATP, Primary…) still come
  by email; each can be switched to the same folder later with a one-line change.
