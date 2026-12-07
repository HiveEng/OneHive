// Collectors: gather shared files from every corner of Microsoft 365, then merge.
import { gfetch, pages, batchGet, searchDriveItems, encodeShareUrl, GraphError, type Json } from "./graph";
import * as store from "./store";
import {
  SOURCES, extractFileLinks, isFileLink, nameFromUrl, parseSharedWithDetails, describePermission,
  mergeRecords, carryGone, normUrl,
} from "./model";
import type { Config } from "./config";
import type { Access, Context, FileRecord, Person, RawRecord, Snapshot } from "./types";

type Report = (msg: string) => void;
interface Ctx {
  me: { id: string; displayName: string; mail?: string; userPrincipalName?: string };
  accountId: string;
  myDriveId?: string;
  myDriveUrl?: string;
}
interface LaneResult { records: RawRecord[]; warnings: string[]; ok: boolean }

const SEARCH_FIELDS = [
  "SharedWithDetails", "SharedWithUsersOWSUSER", "Path", "Title", "FileName", "FileExtension",
  "Author", "LastModifiedTime", "SiteTitle", "IsContainer",
];

const lowerKeys = (o: Json): Record<string, Json> => Object.fromEntries(Object.entries(o || {}).map(([k, v]) => [k.toLowerCase(), v]));
const person = (u: Json): Person | null =>
  u ? { name: u.displayName || "", email: String(u.email || u.address || u.userPrincipalName || "").toLowerCase() } : null;
const errMsg = (e: unknown) => (e instanceof Error ? e.message : String(e));
const statusOf = (e: unknown) => (e instanceof GraphError ? e.status : 0);

function cleanSender(addr: Json): Person | null {
  if (!addr) return null;
  let email = String(addr.address || "").toLowerCase();
  if (/no-?reply@(sharepointonline|onedrive|microsoft)|@sharepointonline\.com/i.test(email)) email = "";
  const name = String(addr.name || "").replace(/\s*\((via|in) [^)]*\)\s*$/i, "").trim();
  return { name, email };
}

function siteFromUrl(url: string): string {
  try {
    const p = decodeURIComponent(new URL(url).pathname).split("/").filter(Boolean);
    if (p[0] === "personal") return "OneDrive";
    if (p[0] === "sites" || p[0] === "teams") return p[1];
  } catch { /* ignore */ }
  return "";
}

function warn(list: string[], where: string, e: unknown): void {
  const status = statusOf(e);
  let hint = "";
  if (status === 403 || status === 401) hint = " Check that the app has this permission and that consent was granted.";
  if (status === 410) hint = " The item or feature is no longer available.";
  list.push(`${where}: ${errMsg(e)}.${hint}`);
}

// ---------- Shared WITH me ----------
async function collectSharedWithMe(ctx: Ctx, report: Report): Promise<LaneResult> {
  const { me, myDriveUrl } = ctx;
  const out: RawRecord[] = []; const warnings: string[] = []; let anyOk = false;
  const myIds = [me.userPrincipalName, me.mail].filter((x): x is string => !!x);
  const notMine = (url: string) => !(myDriveUrl && url && url.toLowerCase().startsWith(myDriveUrl.toLowerCase()));

  // 1) Microsoft Search (the supported route now that sharedWithMe is retired)
  report("Searching files shared with you…");
  const terms = [...new Set([...myIds, me.displayName].filter(Boolean))];
  const q = terms.map((t) => `SharedWithUsersOWSUSER:"${t.replace(/"/g, "")}"`).join(" OR ");
  let hits: Json[] = [];
  try {
    hits = await searchDriveItems(q, { fields: SEARCH_FIELDS });
    anyOk = true;
  } catch {
    try { hits = await searchDriveItems(q); anyOk = true; } catch (e2) { warn(warnings, "Microsoft Search", e2); }
  }
  for (const h of hits) {
    const res = h.resource || {};
    const f = lowerKeys(res.listItem?.fields || res.fields);
    const url: string = res.webUrl || f.path || "";
    if (!url || !notMine(url)) continue;
    const name = res.name || f.filename || (f.title && f.fileextension ? `${f.title}.${f.fileextension}` : f.title) || nameFromUrl(url);
    const det = parseSharedWithDetails(f.sharedwithdetails, myIds);
    const sharer = det?.sharedBy || person(res.createdBy?.user) || (f.author ? { name: String(f.author).split(";")[0], email: "" } : null);
    out.push({
      driveId: res.parentReference?.driveId,
      itemId: res.id,
      url, name,
      direction: "in",
      people: sharer ? [sharer] : [],
      date: det?.date || res.lastModifiedDateTime || f.lastmodifiedtime || null,
      source: SOURCES.SHARED_WITH_ME,
      location: f.sitetitle || siteFromUrl(url),
      isFolder: !!res.folder || f.iscontainer === true || f.iscontainer === "true",
    });
  }

  // 2) Insights "shared": retiring, but used while it still answers.
  try {
    report("Checking sharing insights…");
    for await (const it of pages("/me/insights/shared?$top=100", { max: 500 })) {
      const ref = it.resourceReference || {}; const vis = it.resourceVisualization || {}; const ls = it.lastShared || {};
      const sharedBy = person(ls.sharedBy);
      const byMe = !!sharedBy && myIds.some((id) => id.toLowerCase() === sharedBy.email);
      const m = /drives\/([^/]+)\/items\/([^/?]+)/i.exec(ref.id || "");
      const url: string | undefined = ref.webUrl || ls.sharingReference?.webUrl;
      if (!url) continue;
      // Only real OneDrive/SharePoint files: this feed also includes emails and pages shared by email.
      if (!m && !isFileLink(url)) continue;
      if (/^(email|message|spsite|web)/i.test(vis.type || "")) continue;
      out.push({
        driveId: m?.[1], itemId: m?.[2], url,
        name: vis.title || nameFromUrl(url),
        direction: byMe ? "out" : "in",
        people: byMe ? [] : sharedBy ? [sharedBy] : [],
        date: ls.sharedDateTime || null,
        source: byMe ? SOURCES.MY_ONEDRIVE : SOURCES.SHARED_WITH_ME,
        location: vis.containerDisplayName || siteFromUrl(url),
        context: ls.sharingSubject ? { type: ls.sharingType === "Email" ? "email" : "share", title: ls.sharingSubject, date: ls.sharedDateTime } : null,
      });
    }
    anyOk = true;
  } catch { /* retired or blocked: fine */ }

  // 3) Legacy drive/sharedWithMe: same story.
  try {
    for await (const it of pages("/me/drive/sharedWithMe?allowexternal=true", { max: 1000 })) {
      const ri = it.remoteItem || it;
      const sh = ri.shared || {};
      const sharer = person(sh.sharedBy?.user) || person(sh.owner?.user);
      out.push({
        driveId: ri.parentReference?.driveId, itemId: ri.id,
        url: ri.webUrl || it.webUrl, name: ri.name || it.name,
        direction: "in",
        people: sharer ? [sharer] : [],
        date: sh.sharedDateTime || ri.lastModifiedDateTime || null,
        source: SOURCES.SHARED_WITH_ME,
        location: siteFromUrl(ri.webUrl || ""),
        isFolder: !!ri.folder,
      });
    }
    anyOk = true;
  } catch { /* retired: fine */ }

  return { records: out, warnings, ok: anyOk && !warnings.length };
}

// ---------- Shared BY me (your OneDrive) ----------
interface SharedItem {
  id: string; name: string; webUrl: string; isFolder: boolean;
  sharedDateTime: string | null; lastModifiedDateTime: string; path: string; access: Access[];
  /** When this file's access list was last fetched. */
  checkedAt?: string;
}
interface DeltaState {
  driveId?: string;
  link: string | null;
  items: Record<string, SharedItem>;
  /** When every shared file's access list was last checked (a daily safety net). */
  lastFullCheck?: string;
}
const FULL_CHECK_EVERY_MS = 24 * 60 * 60 * 1000;

async function collectSharedByMe(ctx: Ctx, cfg: Config, report: Report): Promise<LaneResult> {
  const warnings: string[] = [];
  const key = store.ns(ctx.accountId, "deltaState");
  let state = await store.get<DeltaState | null>(key, null);
  if (!state || state.driveId !== ctx.myDriveId) state = { driveId: ctx.myDriveId, link: null, items: {} };

  const select = "id,name,webUrl,file,folder,size,shared,deleted,root,lastModifiedDateTime,parentReference";
  const startUrl = `/me/drive/root/delta?$select=${select}`;
  let url: string | null = state.link || startUrl;
  let scanned = 0;
  const recheck = new Set<string>(); // files whose sharing (may have) changed since the last scan
  // OneDrive flags files whose sharing changed (deltashowsharingchanges), so only those get re-checked.
  // It only accepts that together with deltashowremovedasdeleted + deltatraversepermissiongaps.
  // If it ever refuses, fall back to plain change tracking and a full access check.
  const SHARING_PREFER = "hierarchicalsharing, deltashowremovedasdeleted, deltatraversepermissiongaps, deltashowsharingchanges";
  let sharingMarkers = true;
  let failed = false;
  for (let guard = 0; url && guard < 5000; guard++) {
    let j: Json;
    try {
      j = await gfetch(url, { headers: { Prefer: sharingMarkers ? SHARING_PREFER : "hierarchicalsharing" } });
    } catch (e) {
      if (statusOf(e) === 410 && url !== startUrl) { // delta token expired: full resync
        state = { driveId: ctx.myDriveId, link: null, items: {} }; url = startUrl; continue;
      }
      if (statusOf(e) === 400 && sharingMarkers && /prefer/i.test(errMsg(e))) { sharingMarkers = false; continue; }
      warn(warnings, "Your OneDrive", e);
      failed = true; // keep showing what was found last time
      break;
    }
    for (const it of j.value || []) {
      scanned++;
      if (it.root) continue;
      if (it.deleted) { delete state.items[it.id]; continue; }
      const prev = state.items[it.id];
      const sharingChanged = String(it["@microsoft.graph.sharedChanged"] ?? "").toLowerCase() === "true";
      if (it.shared) {
        if (!prev || sharingChanged || prev.sharedDateTime !== (it.shared.sharedDateTime || null)) recheck.add(it.id);
        state.items[it.id] = {
          id: it.id, name: it.name, webUrl: it.webUrl, isFolder: !!it.folder,
          sharedDateTime: it.shared.sharedDateTime || null,
          lastModifiedDateTime: it.lastModifiedDateTime,
          path: String(it.parentReference?.path || "").replace(/^\/drive(s\/[^/]+)?\/root:?/, "") || "/",
          access: prev?.access || [],
          checkedAt: prev?.checkedAt,
        };
      } else if (prev) {
        recheck.add(it.id); // no longer reported as shared; the permission check confirms
      }
    }
    report(`Scanning your OneDrive… ${scanned.toLocaleString()} items`);
    if (j["@odata.deltaLink"]) { state.link = j["@odata.deltaLink"]; url = null; }
    else url = j["@odata.nextLink"] || null;
  }

  // Who has access? Only files whose sharing changed (or never checked) are looked up, plus a full
  // re-check once a day as a safety net. Lookups go 20 per batch, 4 batches at a time.
  const items = state.items;
  const now = Date.now();
  const fullCheck = !sharingMarkers || !state.lastFullCheck || now - Date.parse(state.lastFullCheck) > FULL_CHECK_EVERY_MS;
  for (const x of Object.values(items)) if (!x.checkedAt) recheck.add(x.id);
  const byRecent = Object.values(items)
    .sort((a, b) => String(b.sharedDateTime || b.lastModifiedDateTime).localeCompare(String(a.sharedDateTime || a.lastModifiedDateTime)))
    .map((x) => x.id);
  const toCheck = (fullCheck ? [...new Set([...recheck, ...byRecent])] : [...recheck].filter((id) => items[id]))
    .slice(0, cfg.maxSharedByMePermissionChecks);
  if (failed) { /* don't check or save anything; show the saved list */ }
  else if (!toCheck.length) report("Sharing unchanged since last check");
  else {
    try {
      const res = await batchGet(
        toCheck.map((id, i) => ({ id: i, url: `/me/drive/items/${id}/permissions` })),
        (d, t) => report(fullCheck
          ? `Checking who can access your shared files… ${d}/${t}`
          : `Checking ${t} file${t === 1 ? "" : "s"} with changed sharing… ${d}/${t}`),
        { concurrency: 4 },
      );
      const stamp = new Date().toISOString();
      toCheck.forEach((id, i) => {
        const r = res.get(String(i));
        if (!r || !items[id]) return;
        if (r.status === 404) { delete items[id]; return; }
        if (r.status !== 200) return;
        const access = (r.body.value || []).map(describePermission).filter((a: Access | null): a is Access => !!a);
        if (!access.length) delete items[id];
        else { items[id].access = access; items[id].checkedAt = stamp; }
      });
      if (fullCheck) state.lastFullCheck = stamp;
    } catch (e) { warn(warnings, "Sharing permissions", e); }
  }
  if (!failed) await store.set(key, state);

  const records: RawRecord[] = Object.values(items).map((x) => ({
    driveId: ctx.myDriveId, itemId: x.id, url: x.webUrl, name: x.name,
    direction: "out",
    people: x.access.flatMap((a) => (a.people || []).map((n) => ({ name: n, email: "" }))),
    date: x.sharedDateTime || x.lastModifiedDateTime,
    source: SOURCES.MY_ONEDRIVE,
    location: "My OneDrive" + (x.path && x.path !== "/" ? " › " + decodeURIComponent(x.path).replace(/^\//, "").replace(/\//g, " › ") : ""),
    isFolder: x.isFolder,
    access: x.access,
  }));
  return { records, warnings, ok: !warnings.length };
}

// ---------- Incremental scan state (email + Teams) ----------
// The first scan reads the whole look-back window; later scans only ask for what's new since the last one,
// and add it to what was found before. "Rescan everything" (account menu) clears this.
interface ScanState {
  lastScan: string | null;
  records: RawRecord[];
  chats?: Record<string, string>;
  /** Email only: how far back the stored results reach ("all", or the window's start date). */
  coveredFrom?: string;
}
const MAX_STORED = 5000;
const OVERLAP_MS = 10 * 60 * 1000; // re-read the last 10 minutes so nothing that arrived mid-scan slips through
const SCAN_KEYS = ["emailLinks", "emailAttachments", "teamsChats"];

/** Forget the email/Teams scan history so the next refresh reads everything again. */
export async function resetIncrementalScans(accountId: string): Promise<void> {
  await Promise.all(SCAN_KEYS.map((k) => store.del(store.ns(accountId, k))));
}

/** Combine stored and newly found records (new wins), drop ones outside the window, keep the newest. */
function mergeStored(old: RawRecord[], fresh: RawRecord[], { notBefore, dropIds }: { notBefore?: string; dropIds?: Set<string> } = {}): RawRecord[] {
  const byId = new Map<string, RawRecord>();
  for (const r of [...old, ...fresh]) {
    const id = r.sourceId || `${r.url}|${r.date}`;
    if (dropIds && dropIds.has(id.split("|")[0])) continue;
    byId.set(id, r);
  }
  return [...byId.values()]
    .filter((r) => !notBefore || !r.date || r.date >= notBefore)
    .sort((x, y) => String(y.date || "").localeCompare(String(x.date || "")))
    .slice(0, MAX_STORED);
}

const shortTime = (iso: string) => new Date(iso).toLocaleString(undefined, { month: "short", day: "numeric", hour: "numeric", minute: "2-digit" });

/**
 * Read messages from Outlook. A first (full) scan splits the window into date slices read in parallel;
 * an incremental scan is small, so it's one query. Outlook requires the sorted-by property
 * (receivedDateTime) to come first in the filter, or it answers "InefficientFilter".
 */
async function scanMessages(
  since: string, until: string, extraFilter: string, query: string, max: number, slices: number,
  headers: Record<string, string> | undefined, handle: (m: Json) => void,
): Promise<void> {
  const start = Date.parse(since), end = Date.parse(until);
  const n = Math.max(1, slices);
  const per = Math.ceil(max / n);
  await Promise.all(Array.from({ length: n }, async (_, i) => {
    const from = new Date(start + ((end - start) * i) / n).toISOString();
    const to = new Date(start + ((end - start) * (i + 1)) / n).toISOString();
    const filter = `receivedDateTime ge ${from}` + (i < n - 1 ? ` and receivedDateTime lt ${to}` : "") + (extraFilter ? ` and ${extraFilter}` : "");
    for await (const m of pages(`/me/messages?$filter=${filter}&$orderby=receivedDateTime desc&${query}`, { max: per, headers })) handle(m);
  }));
}

/** Date of the oldest message in the mailbox (for "All mail"); falls back to 2000 if Outlook won't say. */
async function oldestMessageDate(): Promise<string> {
  try {
    const j: Json = await gfetch("/me/messages?$orderby=receivedDateTime asc&$top=1&$select=receivedDateTime");
    const d = j?.value?.[0]?.receivedDateTime;
    if (d) return new Date(Date.parse(d) - 864e5).toISOString();
  } catch { /* fall through */ }
  return "2000-01-01T00:00:00Z";
}

// ---------- Outlook: links + attachments ----------
async function collectEmail(ctx: Ctx, cfg: Config, report: Report, part: "links" | "attachments"): Promise<LaneResult> {
  const out: RawRecord[] = []; const warnings: string[] = [];
  const stateKey = store.ns(ctx.accountId, part === "links" ? "emailLinks" : "emailAttachments");
  const state = await store.get<ScanState>(stateKey, { lastScan: null, records: [] });
  const startedAt = new Date().toISOString();
  // emailLookbackDays = 0 means all mail.
  const allMail = !cfg.emailLookbackDays;
  const windowStart = allMail ? null : new Date(Date.now() - cfg.emailLookbackDays * 864e5).toISOString();
  // Incremental only if what's stored already reaches back as far as the setting asks;
  // if the setting was lengthened, do one full scan to fill the gap.
  const covered = state.coveredFrom === "all" || (!!state.coveredFrom && !!windowStart && state.coveredFrom <= windowStart);
  const incremental = !!state.lastScan && covered;
  let since: string;
  if (incremental) since = new Date(Date.parse(state.lastScan!) - OVERLAP_MS).toISOString();
  else if (windowStart) since = windowStart;
  else since = await oldestMessageDate();
  // A full first scan reads several date ranges at once. Outlook allows ~4 simultaneous requests per mailbox,
  // so links (full message bodies, the slow part) get 3 and attachments (small) get 1.
  const slices = incremental ? 1 : part === "links" ? 3 : 1;
  const what = part === "links" ? "email for file links" : "email attachments";
  report(incremental ? `Checking new ${what} since ${shortTime(state.lastScan!)}…` : `Reading ${what} (first full scan)…`);

  const mine = new Set([ctx.me.mail, ctx.me.userPrincipalName].filter((x): x is string => !!x).map((s) => s.toLowerCase()));
  const isMine = (p: Person | null) => !!p && !!p.email && mine.has(p.email);
  const notMe = (p: Person | null): p is Person => !!p && !mine.has(p.email);
  const emailContext = (m: Json, from: Person | null): Context =>
    ({ type: "email", title: m.subject || "(no subject)", url: m.webLink, date: m.receivedDateTime, who: from && (from.name || from.email) });
  let n = 0;
  const counted = () => { if (++n % 25 === 0) report(incremental ? `Checking new ${what}… ${n} new messages` : `Reading ${what}… ${n} messages`); };

  if (part === "links") {
    const sel = "id,subject,from,toRecipients,ccRecipients,receivedDateTime,body,webLink";
    try {
      await scanMessages(since, startedAt, "", `$select=${sel}&$top=50`, cfg.maxEmails, slices,
        { Prefer: 'outlook.body-content-type="html"' }, (m) => {
        counted();
        const links = extractFileLinks(m.body?.content);
        if (!links.length) return;
        const from = cleanSender(m.from?.emailAddress);
        const fromMe = isMine(from);
        const recips = [...(m.toRecipients || []), ...(m.ccRecipients || [])].map((r: Json) => cleanSender(r.emailAddress)).filter(notMe);
        for (const l of links) {
          out.push({
            sourceId: `${m.id}|${l.url}`,
            url: l.url, name: nameFromUrl(l.url, l.text),
            direction: fromMe ? "out" : "in",
            people: fromMe ? recips : from ? [from] : [],
            date: m.receivedDateTime,
            source: SOURCES.EMAIL_LINK,
            location: siteFromUrl(l.url),
            context: emailContext(m, from),
          });
        }
      });
    } catch (e) { warn(warnings, "Outlook messages", e); }
  } else {
    // Attachments (metadata only: file contents are never downloaded)
    const attSel = "id,subject,from,toRecipients,receivedDateTime,webLink";
    const attQuery = (inner: string) => `$select=${attSel}&$expand=attachments(${inner})&$top=25`;
    const handle = (m: Json) => {
      counted();
      const from = cleanSender(m.from?.emailAddress);
      const fromMe = isMine(from);
      const recips = (m.toRecipients || []).map((r: Json) => cleanSender(r.emailAddress)).filter(notMe);
      for (const a of m.attachments || []) {
        if (a.isInline) continue;
        // Attached emails (forwarded messages, .msg/.eml) and calendar items aren't files: skip them.
        if (/itemAttachment/i.test(a["@odata.type"] || "") || /^message\/|^text\/calendar/i.test(a.contentType || "")) continue;
        const name: string = a.name || "attachment";
        if (/\.(msg|eml|ics)$/i.test(name)) continue;
        const isImg = /^image\//i.test(a.contentType || "");
        if (isImg && (a.size || 0) < 40000) continue; // signature logos
        if (/^(winmail\.dat|smime\.p7s)$/i.test(name)) continue;
        out.push({
          sourceId: `${m.id}|${a.id || name}`,
          attachmentKey: `${name.toLowerCase()}|${a.size || 0}`,
          url: m.webLink, name,
          direction: fromMe ? "out" : "in",
          people: fromMe ? recips : from ? [from] : [],
          date: m.receivedDateTime,
          source: SOURCES.EMAIL_ATTACHMENT,
          location: "Outlook",
          context: emailContext(m, from),
        });
      }
    };
    try {
      await scanMessages(since, startedAt, "hasAttachments eq true", attQuery("$select=id,name,size,contentType,isInline"), cfg.maxEmails, slices, undefined, handle);
    } catch (e) {
      if (statusOf(e) === 400 && !/InefficientFilter/i.test(errMsg(e))) {
        // Some mailboxes refuse $select inside $expand: try the simpler form once.
        out.length = 0;
        try { await scanMessages(since, startedAt, "hasAttachments eq true", attQuery("$select=id,name,size,isInline"), cfg.maxEmails, slices, undefined, handle); }
        catch (e2) { warn(warnings, "Email attachments", e2); }
      } else warn(warnings, "Email attachments", e);
    }
  }

  const records = mergeStored(state.records, out, { notBefore: windowStart ?? undefined });
  // Only move the bookmark forward when the scan completed, so a failed scan is retried next time.
  const coveredFrom = incremental ? state.coveredFrom : allMail ? "all" : windowStart!;
  if (!warnings.length) await store.set(stateKey, { lastScan: startedAt, records, coveredFrom });
  if (incremental) report(`${n} new message${n === 1 ? "" : "s"} checked`);
  return { records, warnings, ok: !warnings.length };
}

// ---------- Teams chats ----------
async function collectTeams(ctx: Ctx, cfg: Config, report: Report): Promise<LaneResult> {
  const out: RawRecord[] = []; const warnings: string[] = [];
  if (!cfg.scanTeamsChats) return { records: out, warnings, ok: true };
  const stateKey = store.ns(ctx.accountId, "teamsChats");
  const state = await store.get<ScanState>(stateKey, { lastScan: null, records: [], chats: {} });
  const seenChats = state.chats || {};
  const startedAt = new Date().toISOString();

  report("Listing your Teams chats…");
  const chats: Json[] = [];
  const tries = [
    "/me/chats?$expand=members,lastMessagePreview&$orderby=lastMessagePreview/createdDateTime desc&$top=50",
    "/me/chats?$expand=members,lastMessagePreview&$top=50",
    "/me/chats?$expand=members&$top=50",
  ];
  try {
    for (let i = 0; ; i++) {
      try { for await (const c of pages(tries[i], { max: cfg.maxChats })) chats.push(c); break; }
      catch (e) { if (statusOf(e) !== 400 || i === tries.length - 1) throw e; chats.length = 0; }
    }
  } catch (e) { warn(warnings, "Teams chats", e); return { records: state.records, warnings, ok: false }; }

  // Only open chats with something new since the last scan.
  const lastActivity = (c: Json): string | null => c.lastMessagePreview?.createdDateTime || null;
  const changed = chats.filter((c) => {
    const seen = seenChats[c.id];
    const last = lastActivity(c);
    return !seen || !last || last > seen;
  });
  const incremental = !!state.lastScan;
  report(incremental
    ? (changed.length ? `${changed.length} chat${changed.length === 1 ? "" : "s"} with new messages…` : "No new chat messages")
    : `Reading Teams chats (first full scan)…`);

  const msgUrl = (c: Json, filtered: boolean) => {
    const seen = seenChats[c.id];
    return filtered && seen
      ? `/chats/${c.id}/messages?$top=50&$orderby=lastModifiedDateTime desc&$filter=lastModifiedDateTime gt ${new Date(Date.parse(seen) - OVERLAP_MS).toISOString()}`
      : `/chats/${c.id}/messages?$top=50`;
  };
  const fetchAll = async (list: Json[], filtered: boolean) => batchGet(
    list.map((c, i) => ({ id: i, url: msgUrl(c, filtered) })),
    (d, t) => report(`Reading Teams chats… ${d}/${t}`),
  );
  let res = new Map<string, { status: number; body: Json }>();
  try {
    res = await fetchAll(changed, true);
    // If the filtered form isn't accepted, read those chats' latest messages instead (duplicates are merged away).
    const rejected = changed.map((c, i) => ({ c, i })).filter(({ i }) => res.get(String(i))?.status === 400);
    if (rejected.length) {
      const retry = await fetchAll(rejected.map((x) => x.c), false);
      rejected.forEach(({ i }, j) => { const r = retry.get(String(j)); if (r) res.set(String(i), r); });
    }
  } catch (e) { warn(warnings, "Teams messages", e); }

  const deleted = new Set<string>();
  changed.forEach((chat, i) => {
    const r = res.get(String(i));
    if (!r || r.status !== 200) return;
    seenChats[chat.id] = lastActivity(chat) || startedAt;
    const others: Person[] = (chat.members || []).filter((m: Json) => m.userId !== ctx.me.id)
      .map((m: Json) => ({ name: m.displayName || "", email: String(m.email || "").toLowerCase() }));
    const label = chat.topic || others.map((o) => o.name).filter(Boolean).slice(0, 4).join(", ") || "Chat";
    for (const msg of r.body.value || []) {
      if (msg.deletedDateTime) { deleted.add(msg.id); continue; }
      if (msg.messageType && msg.messageType !== "message") continue;
      const u = msg.from?.user;
      const fromMe = !!u && u.id === ctx.me.id;
      const sender: Person | null = u ? { name: u.displayName || "", email: "" } : null;
      const base = {
        direction: (fromMe ? "out" : "in") as "in" | "out",
        people: fromMe ? others : sender ? [sender] : [],
        date: msg.createdDateTime as string,
        source: SOURCES.TEAMS,
        context: { type: "chat", title: label, url: chat.webUrl, date: msg.createdDateTime, who: sender?.name } as Context,
      };
      const seen = new Set<string>();
      for (const a of msg.attachments || []) {
        if (a.contentType === "reference" && a.contentUrl) {
          seen.add(normUrl(a.contentUrl));
          out.push({ ...base, sourceId: `${msg.id}|${a.contentUrl}`, url: a.contentUrl, name: a.name || nameFromUrl(a.contentUrl), location: siteFromUrl(a.contentUrl) });
        }
      }
      for (const l of extractFileLinks(msg.body?.content)) {
        if (seen.has(normUrl(l.url))) continue;
        out.push({ ...base, sourceId: `${msg.id}|${l.url}`, url: l.url, name: nameFromUrl(l.url, l.text), location: siteFromUrl(l.url) });
      }
    }
  });

  const records = mergeStored(state.records, out, { dropIds: deleted });
  if (!warnings.length) await store.set(stateKey, { lastScan: startedAt, records, chats: seenChats });
  return { records, warnings, ok: !warnings.length };
}

// ---------- Turn raw links into real files ----------
interface Resolved { driveId?: string; itemId: string; name?: string; webUrl?: string; isFolder: boolean }

async function resolveLinks(ctx: Ctx, cfg: Config, raws: RawRecord[], report: Report): Promise<void> {
  const cacheKey = store.ns(ctx.accountId, "resolved");
  const cache = await store.get<Record<string, Resolved | null>>(cacheKey, {});
  const pending: { k: string; url: string }[] = [];
  for (const r of raws) {
    if (r.driveId || r.attachmentKey || !r.url) continue;
    const k = normUrl(r.url);
    if (!(k in cache) && !pending.some((p) => p.k === k)) pending.push({ k, url: r.url });
  }
  const batch = pending.slice(0, cfg.resolveLinksLimit);
  if (batch.length) {
    try {
      const res = await batchGet(
        batch.map((p, i) => ({ id: i, url: `/shares/${encodeShareUrl(p.url)}/driveItem?$select=id,name,webUrl,folder,parentReference` })),
        (d, t) => report(`Matching links to files… ${d}/${t}`),
      );
      batch.forEach((p, i) => {
        const r = res.get(String(i));
        if (r && r.status === 200 && r.body?.id) {
          cache[p.k] = { driveId: r.body.parentReference?.driveId, itemId: r.body.id, name: r.body.name, webUrl: r.body.webUrl, isFolder: !!r.body.folder };
        } else if (r && (r.status === 403 || r.status === 404 || r.status === 400)) {
          cache[p.k] = null; // no access / gone: don't retry every time
        }
      });
      await store.set(cacheKey, cache);
    } catch { /* best effort */ }
  }
  for (const r of raws) {
    if (r.driveId || r.attachmentKey || !r.url) continue;
    const hit = cache[normUrl(r.url)];
    if (hit && hit.itemId) {
      r.driveId = hit.driveId; r.itemId = hit.itemId; r.name = hit.name || r.name; r.url = hit.webUrl || r.url; r.isFolder = hit.isFolder;
      if (r.driveId === ctx.myDriveId && r.direction === "in") r.location = "My OneDrive";
    }
  }
}

// ---------- Orchestrator ----------
/** Drop SharePoint pages (not files) and remove you from the "who" lists of your own files. */
export function tidyRecords(records: FileRecord[], me: { name: string }, myEmails: (string | undefined)[]): FileRecord[] {
  const emails = new Set(myEmails.filter(Boolean).map((e) => e!.toLowerCase()));
  const myName = (me.name || "").trim().toLowerCase();
  return records
    .filter((r) => !/\.aspx$/i.test(r.name))
    .map((r) => ({ ...r, people: r.people.filter((p) => !(p.email && emails.has(p.email.toLowerCase())) && !(myName && p.name.trim().toLowerCase() === myName)) }));
}

/** A file known only as an email attachment (clicking it opens the email, not a OneDrive/SharePoint file). */
export function isAttachmentOnly(r: FileRecord): boolean {
  return r.key.startsWith("att:") || (r.sources.length > 0 && r.sources.every((s) => s === SOURCES.EMAIL_ATTACHMENT));
}

export type LaneStatus = Record<string, string>;

export async function refreshAll(
  cfg: Config,
  accountId: string,
  onProgress?: (status: LaneStatus) => void,
  /** Called each time a source finishes, with everything found so far, so the list fills in as it goes. */
  onPartial?: (snapshot: Snapshot) => void,
): Promise<Snapshot> {
  const status: LaneStatus = {};
  const report = (lane: string): Report => (msg) => { status[lane] = msg; onProgress?.({ ...status }); };

  report("setup")("Connecting to Microsoft 365…");
  const me = await gfetch("/me?$select=id,displayName,mail,userPrincipalName");
  const drive: Json = await gfetch("/me/drive?$select=id,webUrl").catch(() => ({}));
  const ctx: Ctx = { me, accountId, myDriveId: drive.id, myDriveUrl: drive.webUrl };
  delete status.setup;
  const meInfo = { name: me.displayName, email: me.mail || me.userPrincipalName };

  const lanes: [string, () => Promise<LaneResult>][] = [
    ["withMe", () => collectSharedWithMe(ctx, report("withMe"))],
    ["byMe", () => collectSharedByMe(ctx, cfg, report("byMe"))],
    ["email", () => collectEmail(ctx, cfg, report("email"), "links")],
    ...(cfg.includeEmailAttachments ? [["attach", () => collectEmail(ctx, cfg, report("attach"), "attachments")] as [string, () => Promise<LaneResult>]] : []),
    ["teams", () => collectTeams(ctx, cfg, report("teams"))],
  ];
  const finished: LaneResult[] = [];
  const results = await Promise.all(lanes.map(async ([lane, fn]): Promise<LaneResult> => {
    let r: LaneResult;
    try { r = await fn(); report(lane)("Done"); }
    catch (e) { report(lane)("Failed"); r = { records: [], warnings: [`${lane}: ${errMsg(e)}`], ok: false }; }
    finished.push(r);
    if (onPartial && finished.length < lanes.length) {
      // Show what's in so far (links aren't matched to files yet; the final pass does that).
      onPartial({
        records: mergeRecords(finished.flatMap((x) => x.records.map((rec) => ({ ...rec })))),
        warnings: finished.flatMap((x) => x.warnings),
        refreshedAt: new Date().toISOString(), me: meInfo, partial: true,
      });
    }
    return r;
  }));
  const [withMe] = results;
  const raws = results.flatMap((r) => r.records);
  const warnings = results.flatMap((r) => r.warnings);

  report("resolve")("Matching links to files…");
  await resolveLinks(ctx, cfg, raws, report("resolve"));

  let records = mergeRecords(raws);
  const prevKey = store.ns(accountId, "records");
  // With email attachments switched off, drop any found earlier too (they'd otherwise be kept as history).
  const keep = (r: FileRecord) => cfg.includeEmailAttachments || !isAttachmentOnly(r);
  const previous = (await store.get<FileRecord[]>(prevKey, [])).filter(keep);
  if (withMe.ok) records = carryGone(previous, records);
  else { // keep known gone items, but don't mark new ones when the scan was incomplete
    const have = new Set(records.map((r) => r.key));
    records = records.concat(previous.filter((p) => p.gone && !have.has(p.key)));
  }

  records = tidyRecords(records.filter(keep), meInfo, [me.mail, me.userPrincipalName]);
  const snapshot: Snapshot = { records, warnings, refreshedAt: new Date().toISOString(), me: meInfo };
  await store.set(prevKey, records);
  await store.set(store.ns(accountId, "snapshot"), snapshot);
  return snapshot;
}
