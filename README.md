# OneHive — Hive & Seek for Microsoft 365

One place to find **every file shared with you** and **every file you've shared**, wherever it came from:

| Source | What OneHive finds |
|---|---|
| OneDrive & SharePoint | Files and folders explicitly shared with you (via Microsoft Search) |
| Your OneDrive | Everything you've shared, plus **who can open it** (anyone-with-the-link and org-wide links are flagged) |
| Outlook | OneDrive/SharePoint links in email (both directions). Optionally, files attached to emails (Settings); attached emails themselves are never listed |
| Teams chats | Files attached to chats and SharePoint links pasted into chats |

The same file showing up in several places (shared + emailed + posted in Teams) is merged into **one row**, which lists everywhere it was mentioned.

It also tracks files that are **gone missing**. When someone stops sharing a file with you, OneHive keeps a record of it under *Gone missing* instead of letting it disappear without a trace.

**Privacy:** OneHive runs on your own PC (a desktop app, like HDS) and signs in as you. It only *reads* (all permissions are read-only), never downloads file contents, and stores its index, pins and notes only on your PC. It has no server.

---

## Install (desktop app)

Download **OneHive-Setup.exe** from the [latest release](../../releases/tag/latest) and run it. It installs for your Windows account only, so no admin rights are needed. IT can use **OneHive.msi** instead.

The installer isn't code-signed yet. If Windows shows "Windows protected your PC", choose **More info**, then **Run anyway**.

Sign-in opens your normal browser, so passwords, MFA and passkeys never pass through OneHive. You sign in once per computer.

### Updates
Every push to `main` builds a new version (0.1.*build number*) and publishes it as the `latest` release. Installed copies check for updates shortly after they start and every 4 hours while open. When there's a new version, they show **An update is available · Update now**. If you choose **Later**, an **Update available** button stays in the status bar. **Check for updates** is also in the account menu (top right). Pins, notes and settings are kept across updates.

---

## One-time setup (admin)

### Microsoft Entra
The app registration (client ID `501e41c8-…`) needs these:
1. **Authentication > Add a platform > Mobile and desktop applications**, with the redirect URI `http://localhost`. The desktop app signs in through this redirect, the same way HDS does.
2. **API permissions** (Microsoft Graph, delegated): `User.Read`, `Files.Read.All`, `Sites.Read.All`, `Mail.Read`, `Chat.Read`. Then click **Grant admin consent**.
3. The old **Single-page application** redirect (`http://localhost:5173/redirect.html`) is no longer used. You can delete it.

No Azure subscription, hosting or client secret is needed.

### GitHub (auto-update signing)
Updates are signed, so installed copies only accept builds that come from you.
- Add a repository secret named **`TAURI_SIGNING_PRIVATE_KEY`** (Settings > Secrets and variables > Actions) whose value is the contents of the OneHive signing key file. The key has no password.
- Keep a backup of that key somewhere safe, such as a password manager. If it's lost, installed copies can't verify new builds and everyone has to reinstall once by hand.
- The public half of the key is already in `src-tauri/tauri.conf.json`.
- Auto-update downloads from this repo's releases, so the releases must be downloadable without a GitHub login. That means the repository has to be **public**, like HDS.

### Making a release
Push to `main` and wait about 10 minutes. GitHub Actions runs the tests, builds the installer, and replaces the `latest` release. Everyone gets the update prompt. Tag `v1.2.3` if you want a permanent, named release as well.

---

## Development

OneHive is built the same way as HDS: **TypeScript + Vite** for the UI, and **Tauri (Rust)** for the Windows app.

```bash
npm install
npm run dev          # UI in a browser at http://localhost:1420 (use ?demo for sample data; sign-in needs the app)
npm run tauri dev    # the desktop app, with hot reload (needs the Tauri prerequisites: Rust + WebView2)
npm test             # unit tests (node:test, like HDS)
npm run build        # strict type-check + production bundle
npm run tauri build  # Windows installers in src-tauri/target/release/bundle/
```

Settings (app name, Entra IDs, scan limits) are in `src/config.ts`.

---

## Using it

- **Click OneHive** (top left) to go home: back to Everything, with search and filters cleared.
- **`/`** jumps to search. Search matches file names, people, email subjects, chat names, locations and your notes. Use several words to narrow results (`priya budget`).
- **Category** (ribbon dropdown, or click a summary tile): Everything · Shared with me · Shared by me · Email · Teams · Pinned · Open links · Gone missing.
- **Group by** date, person, where it came from, or file type. **Filter** by person, type and time range.
- **☆ Pin** keeps important files at the top. **✎ Note** adds a private note (it's searchable).
- **Export CSV** downloads whatever you're currently looking at.
- **Settings** (account menu, top right): list layout (**Comfortable** or **Compact**, one line per file), how far back to read email (3 months to **All mail**, the default), whether to include email attachments (off by default, so only real OneDrive/SharePoint files are listed), and whether and how many Teams chats to check. Choosing a longer email period runs one full scan to fill the gap; after that, refreshes only read new mail.
- **Rescan everything** (account menu): forget the email/Teams scan history and read it all again.
- **Light / dark theme:** use the moon/sun button in the top bar. Your choice is remembered; the first time, OneHive follows your Windows setting.

---

## How it works (for the technically curious)

| Need | Graph API used |
|---|---|
| Shared with me | `POST /search/query` with KQL `SharedWithUsersOWSUSER:"<you>"`. It also tries `/me/insights/shared` and `/me/drive/sharedWithMe` while they still respond. |
| Shared by me | `/me/drive/root/delta` with `Prefer: hierarchicalsharing` (incremental after the first run) + `/permissions` via `$batch` |
| Email | `/me/messages` (bodies scanned for SharePoint/OneDrive links, with Safe Links unwrapped) + attachment metadata |
| Teams | `/me/chats` + `/chats/{id}/messages` via `$batch` |
| Matching links to files | `/shares/{encoded-url}/driveItem` (read-only; never redeems links) |

Why not just call `sharedWithMe`? Microsoft deprecated `/me/drive/sharedWithMe` and the insights APIs, and they stop returning data after November 2026. Search is the supported replacement.

**Known limits**
- *Shared by me* covers your OneDrive. Files you shared from inside a SharePoint team site show up when you sent them by email or Teams, but not from the site's own sharing list.
- Teams **channel** posts aren't scanned (channel files already live in team sites you belong to). Only chats are.
- Search results depend on Microsoft's search index, which can lag a few minutes behind a brand-new share.

## Files

```
index.html            app shell
src/
  main.ts             UI: cards, ribbon, list, start-up
  config.ts           defaults (app name, Entra IDs, scan limits)
  settings.ts         user settings (Settings dialog), stored per PC
  types.ts            shared data shapes
  collect.ts          Microsoft Graph collectors + refresh
  model.ts            parsing, merging, gone-detection (no network)
  graph.ts            Graph client: retries, paging, $batch, search
  auth.ts             sign-in wiring
  desktop-auth.ts     sign-in: system browser + loopback redirect + PKCE (like HDS)
  desktop.ts          desktop bridge: open links, version, update dialog
  icons.ts            Lucide icons (same set as HDS)
  store.ts            on-PC storage (IndexedDB)
  demo.ts             sample data
  styles.css          Hive theme, light + dark (same tokens as HDS)
public/               logo, favicon
src-tauri/            desktop shell (Rust): sign-in listener, updater, single instance
test/                 npm test
.github/workflows/    test, build, sign and publish on every push to main
```
