// Collectors: gather shared files from every corner of Microsoft 365, then merge.
import { gfetch, pages, batchGet, searchDriveItems, encodeShareUrl, GraphError } from "./graph.js";
import * as store from "./store.js";
import {
  SOURCES, extractFileLinks, nameFromUrl, parseSharedWithDetails, describePermission,
  mergeRecords, carryGone, normUrl,
} from "./model.js";

const SEARCH_FIELDS = [
  "SharedWithDetails", "SharedWithUsersOWSUSER", "Path", "Title", "FileName", "FileExtension",
  "Author", "LastModifiedTime", "SiteTitle", "IsContainer",
];

const lowerKeys = (o) => Object.fromEntries(Object.entries(o || {}).map(([k, v]) => [k.toLowerCase(), v]));
const person = (u) => (u ? { name: u.displayName || "", email: (u.email || u.address || u.userPrincipalName || "").toLowerCase() } : null);

function cleanSender(addr) {
  if (!addr) return null;
  let name = addr.name || "";
  let email = (addr.address || "").toLowerCase();
  if (/no-?reply@(sharepointonline|onedrive|microsoft)|@sharepointonline\.com/i.test(email)) email = "";
  name = name.replace(/\s*\((via|in) [^)]*\)\s*$/i, "").trim();
  return { name, email };
}

function siteFromUrl(url) {
  try {
    const p = decodeURIComponent(new URL(url).pathname).split("/").filter(Boolean);
    if (p[0] === "personal") return "OneDrive";
    if (p[0] === "sites" || p[0] === "teams") return p[1];
  } catch { /* ignore */ }
  return "";
}

function warn(list, where, e) {
  const status = e instanceof GraphError ? e.status : "";
  let hint = "";
  if (status === 403 || status === 401) hint = " Check that the app has this permission and that consent was granted.";
  if (status === 410) hint = " The item or feature is no longer available.";
  list.push(`${where}: ${e.message || e}.${hint}`);
}

// ---------- Shared WITH me ----------
async function collectSharedWithMe(ctx, report) {
  const { me, myDriveUrl } = ctx;
  const out = []; const warnings = []; let anyOk = false;
  const myIds = [me.userPrincipalName, me.mail].filter(Boolean);
  const notMine = (url) => !(myDriveUrl && url && url.toLowerCase().startsWith(myDriveUrl.toLowerCase()));

  // 1) Microsoft Search (the supported route now that sharedWithMe is retired)
  report("Searching files shared with you…");
  const terms = [...new Set([...myIds, me.displayName].filter(Boolean))];
  const q = terms.map((t) => `SharedWithUsersOWSUSER:"${t.replace(/"/g, "")}"`).join(" OR ");
  let hits = [];
  try {
    hits = await searchDriveItems(q, { fields: SEARCH_FIELDS });
    anyOk = true;
  } catch (e) {
    try { hits = await searchDriveItems(q); anyOk = true; } catch (e2) { warn(warnings, "Microsoft Search", e2); }
  }
  for (const h of hits) {
    const res = h.resource || {};
    const f = lowerKeys((res.listItem && res.listItem.fields) || res.fields);
    const url = res.webUrl || f.path || "";
    if (!url || !notMine(url)) continue;
    const name = res.name || f.filename || (f.title && f.fileextension ? `${f.title}.${f.fileextension}` : f.title) || nameFromUrl(url);
    const det = parseSharedWithDetails(f.sharedwithdetails, myIds);
    const sharer = (det && det.sharedBy) || person(res.createdBy && res.createdBy.user) || (f.author ? { name: String(f.author).split(";")[0], email: "" } : null);
    out.push({
      driveId: res.parentReference && res.parentReference.driveId,
      itemId: res.id,
      url, name,
      direction: "in",
      people: sharer ? [sharer] : [],
      date: (det && det.date) || res.lastModifiedDateTime || f.lastmodifiedtime || null,
      source: SOURCES.SHARED_WITH_ME,
      location: f.sitetitle || siteFromUrl(url),
      isFolder: !!res.folder || f.iscontainer === true || f.iscontainer === "true",
    });
  }

  // 2) Insights "shared" — retiring, but use it while it still answers.
  try {
    report("Checking sharing insights…");
    for await (const it of pages("/me/insights/shared?$top=100", { max: 500 })) {
      const ref = it.resourceReference || {}; const vis = it.resourceVisualization || {}; const ls = it.lastShared || {};
      const sharedBy = person(ls.sharedBy);
      const byMe = sharedBy && myIds.some((id) => id.toLowerCase() === sharedBy.email);
      const m = /drives\/([^/]+)\/items\/([^/?]+)/i.exec(ref.id || "");
      const url = ref.webUrl || (ls.sharingReference && ls.sharingReference.webUrl);
      if (!url) continue;
      out.push({
        driveId: m && m[1], itemId: m && m[2], url,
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
  } catch { /* retired or blocked — fine */ }

  // 3) Legacy drive/sharedWithMe — same story.
  try {
    for await (const it of pages("/me/drive/sharedWithMe?allowexternal=true", { max: 1000 })) {
      const ri = it.remoteItem || it;
      const sh = ri.shared || {};
      out.push({
        driveId: ri.parentReference && ri.parentReference.driveId, itemId: ri.id,
        url: ri.webUrl || it.webUrl, name: ri.name || it.name,
        direction: "in",
        people: [person(sh.sharedBy && sh.sharedBy.user) || person(sh.owner && sh.owner.user)].filter(Boolean),
        date: sh.sharedDateTime || ri.lastModifiedDateTime || null,
        source: SOURCES.SHARED_WITH_ME,
        location: siteFromUrl(ri.webUrl || ""),
        isFolder: !!ri.folder,
      });
    }
    anyOk = true;
  } catch { /* retired — fine */ }

  return { records: out, warnings, ok: anyOk && !warnings.length };
}

// ---------- Shared BY me (your OneDrive) ----------
async function collectSharedByMe(ctx, cfg, report) {
  const warnings = [];
  const key = store.ns(ctx.accountId, "deltaState");
  let state = await store.get(key, null);
  if (!state || state.driveId !== ctx.myDriveId) state = { driveId: ctx.myDriveId, link: null, items: {} };

  const select = "id,name,webUrl,file,folder,size,shared,deleted,root,lastModifiedDateTime,parentReference";
  const startUrl = `/me/drive/root/delta?$select=${select}`;
  let url = state.link || startUrl;
  let scanned = 0; const recheck = new Set();
  for (let guard = 0; url && guard < 5000; guard++) {
    let j;
    try {
      j = await gfetch(url, { headers: { Prefer: "hierarchicalsharing" } });
    } catch (e) {
      if (e.status === 410 && url !== startUrl) { // delta token expired: full resync
        state = { driveId: ctx.myDriveId, link: null, items: {} }; url = startUrl; continue;
      }
      warn(warnings, "Your OneDrive", e);
      return { records: [], warnings, ok: false };
    }
    for (const it of j.value || []) {
      scanned++;
      if (it.root) continue;
      if (it.deleted) { delete state.items[it.id]; continue; }
      if (it.shared) {
        state.items[it.id] = {
          id: it.id, name: it.name, webUrl: it.webUrl, isFolder: !!it.folder,
          sharedDateTime: it.shared.sharedDateTime || null,
          lastModifiedDateTime: it.lastModifiedDateTime,
          path: ((it.parentReference && it.parentReference.path) || "").replace(/^\/drive(s\/[^/]+)?\/root:?/, "") || "/",
          access: (state.items[it.id] && state.items[it.id].access) || [],
        };
      } else if (state.items[it.id]) {
        recheck.add(it.id); // changed; let the permission check decide if it's still shared
      }
    }
    report(`Scanning your OneDrive… ${scanned.toLocaleString()} items`);
    if (j["@odata.deltaLink"]) { state.link = j["@odata.deltaLink"]; url = null; }
    else url = j["@odata.nextLink"];
  }

  // Who has access? (one batched call per 20 items)
  const ids = Object.values(state.items)
    .sort((a, b) => String(b.sharedDateTime || b.lastModifiedDateTime).localeCompare(String(a.sharedDateTime || a.lastModifiedDateTime)))
    .map((x) => x.id);
  const toCheck = [...new Set([...recheck, ...ids])].slice(0, cfg.maxSharedByMePermissionChecks);
  if (toCheck.length) {
    try {
      const res = await batchGet(
        toCheck.map((id, i) => ({ id: i, url: `/me/drive/items/${id}/permissions` })),
        (d, t) => report(`Checking who can access your shared files… ${d}/${t}`),
      );
      toCheck.forEach((id, i) => {
        const r = res.get(String(i));
        if (!r || !state.items[id]) return;
        if (r.status === 404) { delete state.items[id]; return; }
        if (r.status !== 200) return;
        const access = (r.body.value || []).map(describePermission).filter(Boolean);
        if (!access.length) delete state.items[id];
        else state.items[id].access = access;
      });
    } catch (e) { warn(warnings, "Sharing permissions", e); }
  }
  await store.set(key, state);

  const records = Object.values(state.items).map((x) => ({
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

// ---------- Outlook: links + attachments ----------
async function collectEmail(ctx, cfg, report) {
  const out = []; const warnings = [];
  const since = new Date(Date.now() - cfg.emailLookbackDays * 864e5).toISOString();
  const mine = new Set([ctx.me.mail, ctx.me.userPrincipalName].filter(Boolean).map((s) => s.toLowerCase()));
  const sel = "id,subject,from,toRecipients,ccRecipients,receivedDateTime,body,webLink";
  let n = 0;
  try {
    const it = pages(
      `/me/messages?$filter=receivedDateTime ge ${since}&$orderby=receivedDateTime desc&$select=${sel}&$top=50`,
      { max: cfg.maxEmails, headers: { Prefer: 'outlook.body-content-type="html"' } },
    );
    for await (const m of it) {
      if (++n % 50 === 0) report(`Reading email for file links… ${n} messages`);
      const links = extractFileLinks(m.body && m.body.content);
      if (!links.length) continue;
      const from = cleanSender(m.from && m.from.emailAddress);
      const fromMe = from && from.email && mine.has(from.email);
      const recips = [...(m.toRecipients || []), ...(m.ccRecipients || [])].map((r) => cleanSender(r.emailAddress)).filter((p) => p && !mine.has(p.email));
      for (const l of links) {
        out.push({
          url: l.url, name: nameFromUrl(l.url, l.text),
          direction: fromMe ? "out" : "in",
          people: fromMe ? recips : from ? [from] : [],
          date: m.receivedDateTime,
          source: SOURCES.EMAIL_LINK,
          location: siteFromUrl(l.url),
          context: { type: "email", title: m.subject || "(no subject)", url: m.webLink, date: m.receivedDateTime, who: from && (from.name || from.email) },
        });
      }
    }
  } catch (e) { warn(warnings, "Outlook messages", e); }

  // Attachments (metadata only — never downloads file contents)
  report("Collecting email attachments…");
  const attSel = "id,subject,from,toRecipients,receivedDateTime,webLink";
  const attUrl = (inner) => `/me/messages?$filter=hasAttachments eq true and receivedDateTime ge ${since}&$orderby=receivedDateTime desc&$select=${attSel}&$expand=attachments(${inner})&$top=25`;
  const handle = (m) => {
    const from = cleanSender(m.from && m.from.emailAddress);
    const fromMe = from && from.email && mine.has(from.email);
    const recips = (m.toRecipients || []).map((r) => cleanSender(r.emailAddress)).filter((p) => p && !mine.has(p.email));
    for (const a of m.attachments || []) {
      if (a.isInline) continue;
      const name = a.name || "attachment";
      const isImg = /^image\//i.test(a.contentType || "");
      if (isImg && (a.size || 0) < 40000) continue; // signature logos
      if (/^(winmail\.dat|smime\.p7s)$/i.test(name)) continue;
      out.push({
        attachmentKey: `${name.toLowerCase()}|${a.size || 0}`,
        url: m.webLink, name,
        direction: fromMe ? "out" : "in",
        people: fromMe ? recips : from ? [from] : [],
        date: m.receivedDateTime,
        source: SOURCES.EMAIL_ATTACHMENT,
        location: "Outlook",
        context: { type: "email", title: m.subject || "(no subject)", url: m.webLink, date: m.receivedDateTime, who: from && (from.name || from.email) },
      });
    }
  };
  try {
    for await (const m of pages(attUrl("$select=id,name,size,contentType,isInline"), { max: cfg.maxEmails })) handle(m);
  } catch (e) {
    if (e.status === 400) {
      try { for await (const m of pages(attUrl("$select=id,name,size,isInline"), { max: Math.min(cfg.maxEmails, 300) })) handle(m); }
      catch (e2) { warn(warnings, "Email attachments", e2); }
    } else warn(warnings, "Email attachments", e);
  }
  return { records: out, warnings, ok: !warnings.length };
}

// ---------- Teams chats ----------
async function collectTeams(ctx, cfg, report) {
  const out = []; const warnings = [];
  if (!cfg.scanTeamsChats) return { records: out, warnings, ok: true };
  report("Listing your Teams chats…");
  const chats = [];
  try {
    try {
      for await (const c of pages("/me/chats?$expand=members&$orderby=lastMessagePreview/createdDateTime desc&$top=50", { max: cfg.maxChats })) chats.push(c);
    } catch (e) {
      if (e.status !== 400) throw e;
      for await (const c of pages("/me/chats?$expand=members&$top=50", { max: cfg.maxChats })) chats.push(c);
    }
  } catch (e) { warn(warnings, "Teams chats", e); return { records: out, warnings, ok: false }; }

  const res = await batchGet(
    chats.map((c, i) => ({ id: i, url: `/chats/${c.id}/messages?$top=50` })),
    (d, t) => report(`Reading Teams chats… ${d}/${t}`),
  ).catch((e) => { warn(warnings, "Teams messages", e); return new Map(); });

  chats.forEach((chat, i) => {
    const r = res.get(String(i));
    if (!r || r.status !== 200) return;
    const others = (chat.members || []).filter((m) => m.userId !== ctx.me.id).map((m) => ({ name: m.displayName || "", email: (m.email || "").toLowerCase() }));
    const label = chat.topic || others.map((o) => o.name).filter(Boolean).slice(0, 4).join(", ") || "Chat";
    for (const msg of r.body.value || []) {
      if (msg.messageType && msg.messageType !== "message") continue;
      if (msg.deletedDateTime) continue;
      const u = msg.from && msg.from.user;
      const fromMe = u && u.id === ctx.me.id;
      const sender = u ? { name: u.displayName || "", email: "" } : null;
      const ctxInfo = { type: "chat", title: label, url: chat.webUrl, date: msg.createdDateTime, who: sender && sender.name };
      const base = {
        direction: fromMe ? "out" : "in",
        people: fromMe ? others : sender ? [sender] : [],
        date: msg.createdDateTime,
        source: SOURCES.TEAMS,
        context: ctxInfo,
      };
      const seen = new Set();
      for (const a of msg.attachments || []) {
        if (a.contentType === "reference" && a.contentUrl) {
          seen.add(normUrl(a.contentUrl));
          out.push({ ...base, url: a.contentUrl, name: a.name || nameFromUrl(a.contentUrl), location: siteFromUrl(a.contentUrl) });
        }
      }
      for (const l of extractFileLinks(msg.body && msg.body.content)) {
        if (seen.has(normUrl(l.url))) continue;
        out.push({ ...base, url: l.url, name: nameFromUrl(l.url, l.text), location: siteFromUrl(l.url) });
      }
    }
  });
  return { records: out, warnings, ok: !warnings.length };
}

// ---------- Turn raw links into real files ----------
async function resolveLinks(ctx, cfg, raws, report) {
  const cacheKey = store.ns(ctx.accountId, "resolved");
  const cache = await store.get(cacheKey, {});
  const pending = [];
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
        if (r && r.status === 200 && r.body && r.body.id) {
          cache[p.k] = { driveId: r.body.parentReference && r.body.parentReference.driveId, itemId: r.body.id, name: r.body.name, webUrl: r.body.webUrl, isFolder: !!r.body.folder };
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
export async function refreshAll(cfg, accountId, onProgress) {
  const status = {};
  const report = (lane) => (msg) => { status[lane] = msg; onProgress && onProgress({ ...status }); };

  report("setup")("Connecting to Microsoft 365…");
  const me = await gfetch("/me?$select=id,displayName,mail,userPrincipalName");
  const drive = await gfetch("/me/drive?$select=id,webUrl").catch(() => ({}));
  const ctx = { me, accountId, myDriveId: drive.id, myDriveUrl: drive.webUrl };
  delete status.setup;

  const lanes = [
    ["withMe", () => collectSharedWithMe(ctx, report("withMe"))],
    ["byMe", () => collectSharedByMe(ctx, cfg, report("byMe"))],
    ["email", () => collectEmail(ctx, cfg, report("email"))],
    ["teams", () => collectTeams(ctx, cfg, report("teams"))],
  ];
  const results = await Promise.all(lanes.map(async ([lane, fn]) => {
    try { const r = await fn(); report(lane)("Done"); return r; }
    catch (e) { report(lane)("Failed"); return { records: [], warnings: [`${lane}: ${e.message || e}`], ok: false }; }
  }));
  const [withMe] = results;
  const raws = results.flatMap((r) => r.records);
  const warnings = results.flatMap((r) => r.warnings);

  report("resolve")("Matching links to files…");
  await resolveLinks(ctx, cfg, raws, report("resolve"));

  let records = mergeRecords(raws);
  const prevKey = store.ns(accountId, "records");
  const previous = await store.get(prevKey, []);
  if (withMe.ok) records = carryGone(previous, records);
  else { // keep known gone items, but don't mark new ones when the scan was incomplete
    const have = new Set(records.map((r) => r.key));
    records = records.concat(previous.filter((p) => p.gone && !have.has(p.key)));
  }

  const snapshot = { records, warnings, refreshedAt: new Date().toISOString(), me: { name: me.displayName, email: me.mail || me.userPrincipalName } };
  await store.set(prevKey, records);
  await store.set(store.ns(accountId, "snapshot"), snapshot);
  return snapshot;
}
