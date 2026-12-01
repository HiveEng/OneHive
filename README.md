# OneHive — Hive & Seek for Microsoft 365

One place to find **every file shared with you** and **every file you've shared**, wherever it came from:

| Source | What OneHive finds |
|---|---|
| OneDrive & SharePoint | Files and folders explicitly shared with you (via Microsoft Search) |
| Your OneDrive | Everything you've shared, plus **who can open it** (anyone-with-the-link and org-wide links are flagged) |
| Outlook | OneDrive/SharePoint links in email (both directions) and real attachments (logos and signature images are skipped) |
| Teams chats | Files attached to chats and SharePoint links pasted into chats |

The same file showing up in several places (shared + emailed + posted in Teams) is merged into **one row**, which lists everywhere it was mentioned.

It also tracks files that are **gone missing**. When someone stops sharing a file with you, OneHive keeps a record of it under *Gone missing* instead of letting it disappear without a trace.

**Privacy:** OneHive is a static web page that runs in your browser and signs in as you. It only *reads* (all permissions are read-only), never downloads file contents, and stores its index, pins and notes only in your browser (IndexedDB). It has no server.

---

## 1. Try it first (no setup)

```bash
cd onehive
python3 -m http.server 5173
```
Open **http://localhost:5173/?demo** to explore it with sample data.

> No Python? Use `npx serve -l 5173` instead. On Windows you can also double-click `start-windows.bat`, and on macOS `start-mac.command`.

---

## 2. Register the app in Microsoft Entra (about 5 minutes)

1. Go to **https://entra.microsoft.com**, then **Applications › App registrations › New registration**.
2. Fill in:
   - **Name:** `OneHive`
   - **Supported account types:** *Accounts in this organizational directory only (single tenant)*
   - **Redirect URI:** platform **Single-page application (SPA)**, value `http://localhost:5173/redirect.html`
3. Click **Register**. On the **Overview** page, copy:
   - **Application (client) ID**
   - **Directory (tenant) ID**
4. Go to **API permissions › Add a permission › Microsoft Graph › Delegated permissions** and add:

   | Permission | Why |
   |---|---|
   | `User.Read` | Sign you in and read your name/email |
   | `Files.Read.All` | Read files shared with you, and sharing info on your own files |
   | `Sites.Read.All` | Search SharePoint for items shared with you |
   | `Mail.Read` | Find file links and attachments in your email (metadata only) |
   | `Chat.Read` | Find files shared in your Teams chats |

5. Optional, but recommended if you're an admin: click **Grant admin consent for <your org>**. Otherwise each person sees a consent prompt the first time they sign in. Whether users can consent on their own depends on your tenant's user-consent settings.

> Don't want email or Teams scanning? Leave out `Mail.Read` / `Chat.Read`. OneHive will show a "couldn't be fully read" note for that source and keep working. To silence the Teams note, set `scanTeamsChats: false` in `config.js`.

## 3. Configure

Open `config.js` and paste in your IDs:

```js
clientId: "00000000-0000-0000-0000-000000000000",
tenantId: "00000000-0000-0000-0000-000000000000",
```

The name, tagline and search placeholder are set in the same file (`appName`, `tagline`, `searchPlaceholder`). Scan limits (email lookback days, number of chats, and so on) are there too.

## 4. Run

```bash
python3 -m http.server 5173
```
Open **http://localhost:5173** and click **Sign in with Microsoft**. The first scan of a large OneDrive can take a minute. After that, refreshes are incremental and fast. OneHive refreshes itself automatically when the data is more than 30 minutes old.

---

## Using it

- **`/`** jumps to search. Search matches file names, people, email subjects, chat names, locations and your notes. Use several words to narrow results (`priya budget`).
- **Category** (ribbon dropdown, or click a summary tile): Everything · Shared with me · Shared by me · Email · Teams · Pinned · Open links · Gone missing.
- **Group by** date, person, where it came from, or file type. **Filter** by person, type and time range.
- **☆ Pin** keeps important files at the top. **✎ Note** adds a private note (it's searchable).
- **Export CSV** downloads whatever you're currently looking at.
- **Light / dark theme:** use the moon/sun button in the top bar. Your choice is remembered; the first time, OneHive follows your Windows setting.

---

## Rolling it out to your team

Host the folder on any static host (Azure Static Web Apps, an internal IIS/nginx server, SharePoint is **not** suitable). Then:
1. Add the hosted address as another **SPA redirect URI** in the app registration, e.g. `https://onehive.yourcompany.com/redirect.html`.
2. Grant admin consent so people aren't prompted.
3. Each person signs in as themselves and sees only what they already have access to.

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

## Tests

```bash
node tests/model.test.mjs     # parsing, merging, gone-detection
node tests/collect.test.mjs   # full refresh against a mocked Microsoft Graph
```

## Files

```
index.html        app shell
styles.css        Hive Engineering theme; same design tokens as HDS (light + dark)
config.js         ← your settings
redirect.html     sign-in landing page (required by MSAL.js v5)
js/app.js         UI
js/collect.js     Graph collectors + refresh orchestration
js/model.js       parsing, merging, gone-detection (no network)
js/graph.js       Graph client: retries, paging, $batch, search
js/auth.js        Microsoft sign-in (MSAL.js)
js/store.js       IndexedDB storage
js/demo.js        sample data
js/icons.js       Lucide icons (same set as HDS)
assets/           Hive Engineering logo, icon, favicon
vendor/           MSAL.js 5.30.0 (Microsoft, MIT licence)
```
