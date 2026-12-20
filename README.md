# Docx Sync

**One-way sync from Word `.docx` files to Google Docs, built on Google Apps Script.**

Save or upload a `.docx`, and within about 5 minutes its Google Doc is updated to match. The `.docx` is always the source of truth. Each Google Doc is overwritten **in place**, so its link, sharing settings and location in Drive stay the same, and every sync appears in *File → Version history*.

A small web dashboard shows every synced pair, its status and history, and lets you upload files, force a sync or change settings.

![Apps Script](https://img.shields.io/badge/Google%20Apps%20Script-V8-4285F4) ![License: MIT](https://img.shields.io/badge/license-MIT-green)

---

## Features

- **Watch folder.** Every `.docx` placed in a chosen Drive folder automatically gets its own Google Doc. Works well with Google Drive for desktop: save from Word, and the Google Doc follows.
- **Upload from the dashboard.** Drop a local `.docx`. If its name matches an existing pair, it replaces that source and syncs; a new name creates a new pair.
- **Manual pairs.** Point any `.docx` in Drive at any existing Google Doc you want it to overwrite.
- **Change detection.** Uses each file's MD5 checksum, so a Google Doc is only touched when the `.docx` actually changed.
- **Conflict protection.** If someone edited the Google Doc directly since the last sync, you choose what happens: save a backup copy and overwrite (default), overwrite, or skip and notify.
- **Email alerts** for conflicts and errors (optional).
- **Auto-sync** every 1, 5 (default), 10, 15 or 30 minutes, plus a **Run sync now** button.
- **Shared drives** supported.
- No external servers, no API keys: it runs entirely in your own Google account.

## How it works

```mermaid
flowchart LR
    A[".docx in Drive<br/>(watch folder, upload or manual pair)"] -->|time trigger| B{MD5 changed?}
    B -- no --> Z[Skip]
    B -- yes --> C{Google Doc edited<br/>directly since last sync?}
    C -- no --> E[Overwrite Google Doc in place]
    C -- yes --> D{Conflict setting}
    D -- backup --> D1[Copy Google Doc] --> E
    D -- overwrite --> E
    D -- skip --> D2[Skip and email you]
    E --> F[Record checksum,<br/>time and history]
```

1. A time-driven trigger runs `runSync()` on your chosen interval. A script lock prevents overlapping runs.
2. New `.docx` files in the watch folder are added as pairs.
3. For each pair, the script compares the `.docx` MD5 checksum with the last synced one. Unchanged files are skipped.
4. It compares the Google Doc's `modifiedTime` with the time recorded after the last sync to detect direct edits, then applies your conflict setting.
5. It writes the `.docx` into the existing Google Doc with the Drive API (`Drive.Files.update`), which converts it using Google's own Word import.
6. The pair's status, checksum and a short history (last 15 entries) are stored in Script Properties.

Edits made only in Google Docs are kept until the `.docx` changes again.

## Requirements

- A Google account (personal or Google Workspace).
- Access to [script.google.com](https://script.google.com).
- The **Drive API** advanced service (v3). It is already declared in `appsscript.json`, so you do not need to add it by hand.

## Setup

1. Go to [script.google.com](https://script.google.com) and click **New project**. Rename it `Docx Sync`.
2. Open **Project Settings** (gear icon) and tick **Show "appsscript.json" manifest file in editor**.
3. Back in the **Editor**, replace the contents of:
   - `appsscript.json` with [`appsscript.json`](appsscript.json)
   - `Code.gs` with [`Code.gs`](Code.gs)
4. Click **+** next to *Files* → **HTML**, name it `Index` (no extension), and paste [`Index.html`](Index.html). Save.
5. Click **Code.gs** in the Files sidebar, then click **Run** in the toolbar at the top. The function dropdown next to Run should show `setup`, because it is the first function in the file. Approve the permissions when asked. The execution log shows `Setup done` and auto-sync is now on every 5 minutes.
6. Click **Deploy → New deployment**, choose type **Web app**, set *Execute as* to **Me** and *Who has access* to **Only myself**, then **Deploy**. Open the web app URL: that is your dashboard. Bookmark it.
7. In the dashboard, open **Settings**, paste the link of the Drive folder you want to watch, and click **Save settings**.

<details>
<summary>Alternative: push with clasp</summary>

```bash
npm install -g @google/clasp
```

```bash
clasp login
```

```bash
clasp create --type standalone --title "Docx Sync"
```

```bash
clasp push
```

Then continue from step 5 above. `.clasp.json` and `.clasprc.json` are git-ignored because they hold your script ID and login token.
</details>

## Usage

### Dashboard

| Area | What it does |
|---|---|
| **Header** | Shows whether auto-sync is on and how often. **Run sync now** checks every pair immediately. |
| **Last run** | Time of the last run and counts of synced, newly created, conflicted and failed pairs. |
| **Upload a .docx** | Drag in a local file. Same name as an existing pair → replaces its source and syncs. New name → saved to the watch folder and paired. Max 40 MB. |
| **Synced pairs** | Each `.docx → Google Doc` pair with links, status, last sync time and checksum. Buttons: **Sync now**, **Force sync** (overwrite even if unchanged or in conflict), **History**, **Remove** (stops syncing; files stay in Drive). |
| **Add a pair manually** | Link a `.docx` in Drive to an existing Google Doc, or leave the Google Doc empty to create a new one. |
| **Settings** | Watch folder, folder for new Google Docs, conflict policy, title sync, email alerts, auto-sync on/off and interval. |

### Pair statuses

| Status | Meaning |
|---|---|
| **Synced** | The Google Doc matches the latest `.docx`. |
| **Created** | A new Google Doc was just made from the `.docx`. |
| **Pending** | Added but not synced yet (runs on the next cycle). |
| **Conflict** | The Google Doc was edited directly and the policy is *skip*. Use **Force sync** to overwrite. |
| **Source missing** | The `.docx` was deleted or trashed. The Google Doc is left untouched. |
| **Error** | The last attempt failed. The message and **History** show why. |

### Conflict policies

| Policy | What happens when the Google Doc was edited directly |
|---|---|
| **Save a copy, then overwrite** (default) | The Google Doc is copied as `Title (Google edits yyyy-MM-dd HH:mm)` in the same folder, then overwritten. |
| **Overwrite without a copy** | Direct edits are replaced. They can still be found in *Version history*. |
| **Skip and notify me** | Nothing is overwritten until you press **Force sync**. You get one email per conflict. |

## Project structure

```
.
├── Code.gs           # Sync engine, trigger handling and the functions the dashboard calls
├── Index.html        # Web dashboard (HTML, CSS and JS in one file)
├── appsscript.json   # Manifest: V8 runtime, Drive API v3, OAuth scopes, web app settings
├── LICENSE
└── README.md
```

### Permissions requested

| Scope | Why |
|---|---|
| `drive` | Read `.docx` files and overwrite or create Google Docs anywhere you choose. |
| `script.scriptapp` | Create and remove the auto-sync trigger. |
| `script.send_mail` | Email you about conflicts and errors. |
| `userinfo.email` | Find your address for those emails. |

## Limits and notes

- Formatting comes from Google's Word import, the same result as opening a `.docx` in Google Docs. Most styles, tables, images, headers and footers carry over. Some Word-only features (certain fields, SmartArt, tracked changes) may not.
- Comments anchored to text in the Google Doc may lose their anchors when the content is replaced.
- If the Google Doc is deleted, the next sync creates a new one and updates the pair's link.
- Apps Script quotas apply: triggers run at most every minute and each run stops after about 5 minutes. Remaining pairs are handled on the next run.
- Settings and history live in the script's Script Properties, not in the files.
- Backup names use the time zone in `appsscript.json` (`Etc/UTC` by default). Change `timeZone` there if you prefer local time, for example `Asia/Jakarta`.

## Uninstall

1. In the dashboard, untick **Check for changes automatically** and save (or delete the trigger under **Triggers** in the Apps Script editor).
2. Archive the web app deployment under **Deploy → Manage deployments**.
3. Delete the Apps Script project. Your `.docx` files and Google Docs stay in Drive.

## License

[MIT](LICENSE) © 2026 Achmad Norcholis
