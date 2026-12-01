// Pure data helpers (no network) — parsing, classification, merging. Unit-testable in Node.

export const SOURCES = {
  SHARED_WITH_ME: "Shared with me",
  MY_ONEDRIVE: "Shared from my OneDrive",
  EMAIL_LINK: "Email link",
  EMAIL_ATTACHMENT: "Email attachment",
  TEAMS: "Teams chat",
};

// ---------- URLs & file types ----------

export function normUrl(url) {
  if (!url) return "";
  try {
    const u = new URL(url);
    let p = u.pathname;
    try { p = decodeURIComponent(p); } catch { /* keep raw */ }
    return (u.host + p).toLowerCase().replace(/\/+$/, "");
  } catch {
    return String(url).toLowerCase().split(/[?#]/)[0].replace(/\/+$/, "");
  }
}

export function extOf(name) {
  const m = /\.([a-z0-9]{1,6})$/i.exec(name || "");
  return m ? m[1].toLowerCase() : "";
}

const KINDS = {
  word: ["doc", "docx", "docm", "dot", "dotx", "rtf", "odt"],
  excel: ["xls", "xlsx", "xlsm", "xlsb", "csv", "ods"],
  powerpoint: ["ppt", "pptx", "pptm", "pps", "ppsx", "odp"],
  pdf: ["pdf"],
  onenote: ["one", "onetoc2"],
  loop: ["loop", "fluid"],
  image: ["png", "jpg", "jpeg", "gif", "bmp", "svg", "webp", "heic", "tif", "tiff"],
  video: ["mp4", "mov", "avi", "wmv", "mkv", "webm", "m4v"],
  archive: ["zip", "7z", "rar", "gz", "tar"],
  text: ["txt", "md", "json", "xml", "log"],
};

export function kindOf(name, { isFolder = false, url = "" } = {}) {
  if (isFolder) return "folder";
  const ext = extOf(name);
  for (const [k, list] of Object.entries(KINDS)) if (list.includes(ext)) return k;
  // SharePoint short links carry the type: /:w:/ /:x:/ /:p:/ /:b:/ /:f:/ /:o:/
  const m = /\/:([wxpbfoliuv]):\//i.exec(url || "");
  if (m) return { w: "word", x: "excel", p: "powerpoint", b: "pdf", f: "folder", o: "onenote", l: "loop", i: "image", v: "video" }[m[1].toLowerCase()] || "other";
  return "other";
}

export const KIND_LABELS = {
  word: "Word", excel: "Excel", powerpoint: "PowerPoint", pdf: "PDF", onenote: "OneNote",
  loop: "Loop", image: "Image", video: "Video", archive: "Archive", text: "Text",
  folder: "Folder", other: "Other",
};

const FILE_HOST = /(\.sharepoint\.com|\.sharepoint\.us|1drv\.ms|onedrive\.live\.com|\.sharepoint\.cn)/i;
const NOISE = /\/_layouts\/15\/(?!doc\.aspx|doc2\.aspx|wopiframe|onedrive\.aspx|guestaccess\.aspx|stream\.aspx)|\/_api\/|\/_vti_bin\/|userphoto|\/siteassets\/|\.(png|gif|jpe?g)(\?|$)|\/lists\/|\/sitepages\/|\/_forms\//i;

export function isFileLink(url) {
  if (!url || !/^https?:\/\//i.test(url)) return false;
  let host = "";
  try { host = new URL(url).host; } catch { return false; }
  if (!FILE_HOST.test(host)) return false;
  if (NOISE.test(url)) return false;
  try {
    const p = new URL(url).pathname;
    if (p === "/" || p === "") return false;          // bare tenant links
    if (/^\/(sites|teams)\/[^/]+\/?$/i.test(p)) return false;  // site home pages
    if (/^\/personal\/[^/]+\/?$/i.test(p)) return false;       // someone's OneDrive root
  } catch { /* ignore */ }
  return true;
}

function decodeEntities(s) {
  return s.replace(/&amp;/g, "&").replace(/&#58;/g, ":").replace(/&#x3a;/gi, ":").replace(/&quot;/g, '"').replace(/&#39;/g, "'");
}

// Pull file links from an HTML body: href targets, plus bare URLs in text.
export function extractFileLinks(html) {
  if (!html) return [];
  const found = new Map(); // url -> anchor text
  const hrefRe = /<a\b[^>]*?href\s*=\s*["']([^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi;
  let m;
  while ((m = hrefRe.exec(html))) {
    let url = decodeEntities(m[1].trim());
    url = unwrapSafeLink(url);
    const text = m[2].replace(/<[^>]+>/g, "").replace(/\s+/g, " ").trim();
    if (isFileLink(url) && !found.has(url)) found.set(url, decodeEntities(text));
  }
  const textOnly = html.replace(/<a\b[\s\S]*?<\/a>/gi, " ").replace(/<[^>]+>/g, " ");
  const bareRe = /https?:\/\/[^\s"'<>()]+/gi;
  while ((m = bareRe.exec(textOnly))) {
    let url = decodeEntities(m[0]).replace(/[.,;:!?]+$/, "");
    url = unwrapSafeLink(url);
    if (isFileLink(url) && !found.has(url)) found.set(url, "");
  }
  return [...found].map(([url, text]) => ({ url, text }));
}

// Defender "Safe Links" wrap real URLs: https://*.safelinks.protection.outlook.com/?url=<encoded>
export function unwrapSafeLink(url) {
  try {
    const u = new URL(url);
    if (/safelinks\.protection\.outlook\.com$/i.test(u.host) && u.searchParams.get("url")) {
      return u.searchParams.get("url");
    }
  } catch { /* ignore */ }
  return url;
}

// Make a readable name for a link we couldn't resolve.
export function nameFromUrl(url, anchorText) {
  if (anchorText && anchorText.length > 2 && !/^https?:/i.test(anchorText)) return anchorText;
  try {
    const u = new URL(url);
    const file = u.searchParams.get("file");
    if (file) return file;
    const parts = decodeURIComponent(u.pathname).split("/").filter(Boolean);
    const last = parts[parts.length - 1] || u.host;
    if (/^(doc|doc2|onedrive|wopiframe|guestaccess|stream)\.aspx$/i.test(last)) return "Linked document";
    if (/^[A-Za-z0-9_-]{20,}$/.test(last)) return "Shared link (" + u.host.split(".")[0] + ")";
    return last;
  } catch {
    return url;
  }
}

// ---------- People ----------

export function emailFromLogin(login) {
  if (!login) return "";
  const s = String(login);
  const parts = s.split("|");
  const last = parts[parts.length - 1];
  return /@/.test(last) ? last.toLowerCase() : "";
}

export function personKey(p) {
  return (p && (p.email || p.name || "")).toLowerCase();
}

// SharedWithDetails is a JSON map keyed by recipient login:
//   {"i:0#.f|membership|me@contoso.com":{"DateTime":"\/Date(1700000000000)\/","LoginName":"i:0#.f|membership|sharer@contoso.com"}}
// Format varies between tenants, so parse defensively.
export function parseSharedWithDetails(raw, myIds = []) {
  if (!raw) return null;
  let obj = raw;
  if (typeof raw === "string") {
    try { obj = JSON.parse(raw); } catch { return null; }
  }
  if (!obj || typeof obj !== "object") return null;
  const mine = myIds.filter(Boolean).map((x) => x.toLowerCase());
  const entries = Object.entries(obj);
  const pick = entries.find(([k]) => mine.some((id) => k.toLowerCase().includes(id))) || entries[0];
  if (!pick) return null;
  const v = pick[1] || {};
  let date = null;
  const dt = v.DateTime || v.dateTime || v.SharedDateTime || v.Date;
  if (dt) {
    const ms = /Date\((\d+)/.exec(String(dt));
    date = ms ? new Date(Number(ms[1])).toISOString() : (isNaN(Date.parse(dt)) ? null : new Date(dt).toISOString());
  }
  const by = v.LoginName || v.SharedBy || v.sharedBy || "";
  const email = emailFromLogin(by);
  return { date, sharedBy: email ? { name: v.DisplayName || "", email } : null };
}

// ---------- Permissions ----------

// Turn a Graph permission into a human label. Returns null for owner entries.
export function describePermission(perm) {
  if (!perm) return null;
  const roles = perm.roles || [];
  if (roles.includes("owner")) return null;
  const role = roles.includes("write") ? "can edit" : roles.includes("read") ? "can view" : roles.join("/");
  const inherited = !!perm.inheritedFrom;
  if (perm.link) {
    const scope = perm.link.scope;
    if (scope === "anonymous") return { label: `Anyone with the link (${role || perm.link.type})`, risk: "high", inherited };
    if (scope === "organization") return { label: `Everyone in your organization (${role || perm.link.type})`, risk: "medium", inherited };
    const ids = perm.grantedToIdentitiesV2 || perm.grantedToIdentities || [];
    const names = ids.map((i) => nameOfIdentity(i)).filter(Boolean);
    return { label: names.length ? `${names.join(", ")} via link (${role})` : `Specific people link (${role})`, risk: "low", inherited, people: names };
  }
  const g = perm.grantedToV2 || perm.grantedTo;
  const n = nameOfIdentity(g) || (perm.invitation && perm.invitation.email) || "";
  if (!n) return null;
  return { label: `${n} (${role})`, risk: "low", inherited, people: [n] };
}

function nameOfIdentity(set) {
  if (!set) return "";
  const x = set.user || set.siteUser || set.group || set.siteGroup || set.application || set.device;
  return x ? (x.displayName || x.email || x.loginName || "") : "";
}

// ---------- Records ----------
// A raw record:
// { driveId, itemId, url, name, direction:'in'|'out', people:[{name,email}], date, source,
//   context:{type,title,url,date,who}, location, isFolder, access:[{label,risk}] }

export function recordKey(r) {
  if (r.driveId && r.itemId) return `id:${r.driveId}:${r.itemId}`.toLowerCase();
  if (r.attachmentKey) return `att:${r.attachmentKey}`;
  return `url:${normUrl(r.url)}`;
}

function uniqBy(list, keyFn) {
  const seen = new Set(); const out = [];
  for (const x of list) { const k = keyFn(x); if (!k || seen.has(k)) continue; seen.add(k); out.push(x); }
  return out;
}

function betterName(a, b) {
  const bad = (s) => !s || /^(linked document|shared link)/i.test(s) || /^https?:/i.test(s);
  if (bad(a)) return b || a;
  if (bad(b)) return a;
  return extOf(a) ? a : extOf(b) ? b : a;
}

export function mergeRecords(raws) {
  const byKey = new Map();
  const urlIndex = new Map(); // normUrl(webUrl) -> key, so link-only records can join id records

  const add = (r, key) => {
    const existing = byKey.get(key);
    if (!existing) {
      const rec = {
        key,
        driveId: r.driveId || "", itemId: r.itemId || "",
        url: r.url, name: r.name || nameFromUrl(r.url),
        direction: r.direction,
        people: uniqBy(r.people || [], personKey),
        date: r.date || null,
        sources: [r.source].filter(Boolean),
        contexts: r.context ? [r.context] : [],
        location: r.location || "",
        isFolder: !!r.isFolder,
        access: r.access || [],
        kind: kindOf(r.name, { isFolder: r.isFolder, url: r.url }),
      };
      byKey.set(key, rec);
      return rec;
    }
    existing.name = betterName(existing.name, r.name);
    if (r.direction === "out" && existing.direction === "in") existing.direction = "both";
    else if (r.direction === "in" && existing.direction === "out") existing.direction = "both";
    existing.people = uniqBy([...existing.people, ...(r.people || [])], personKey);
    if (r.date && (!existing.date || r.date > existing.date)) existing.date = r.date;
    if (r.source && !existing.sources.includes(r.source)) existing.sources.push(r.source);
    if (r.context) existing.contexts = uniqBy([...existing.contexts, r.context], (c) => `${c.type}|${c.title}|${c.date}`);
    if (!existing.location && r.location) existing.location = r.location;
    if (r.access && r.access.length) existing.access = r.access;
    if (!existing.driveId && r.driveId) { existing.driveId = r.driveId; existing.itemId = r.itemId; }
    if ((!existing.url || /\/:[a-z]:\//i.test(existing.url)) && r.url && !/\/:[a-z]:\//i.test(r.url)) existing.url = r.url;
    existing.kind = kindOf(existing.name, { isFolder: existing.isFolder || r.isFolder, url: existing.url });
    return existing;
  };

  // Pass 1: records with real ids
  for (const r of raws) {
    if (!(r.driveId && r.itemId)) continue;
    const rec = add(r, recordKey(r));
    if (r.url) urlIndex.set(normUrl(r.url), rec.key);
  }
  // Pass 2: everything else, joining by URL where possible
  for (const r of raws) {
    if (r.driveId && r.itemId) continue;
    const viaUrl = !r.attachmentKey && urlIndex.get(normUrl(r.url));
    const key = viaUrl || recordKey(r);
    add(r, key);
  }
  for (const rec of byKey.values()) {
    rec.contexts.sort((a, b) => String(b.date || "").localeCompare(String(a.date || "")));
  }
  return [...byKey.values()];
}

// Reconcile with the previous snapshot:
//  - a file that was "Shared with me" but is no longer visible anywhere is marked gone (owner unshared or deleted)
//  - files found only via email/Teams are kept as history, so they don't vanish when they age out of the scan window
export function carryGone(previous, current, nowIso = new Date().toISOString()) {
  const currentKeys = new Set(current.map((r) => r.key));
  const out = [...current];
  for (const p of previous || []) {
    if (currentKeys.has(p.key)) continue;
    const wasSharedWithMe = p.gone || (p.sources || []).includes(SOURCES.SHARED_WITH_ME);
    if (wasSharedWithMe) out.push({ ...p, gone: true, goneSince: p.goneSince || nowIso });
    else if (p.direction !== "out" || !(p.sources || []).includes(SOURCES.MY_ONEDRIVE)) out.push(p);
  }
  return out;
}

// ---------- Filtering ----------

export function haystack(r, note = "") {
  return [
    r.name, r.location, note,
    ...(r.people || []).flatMap((p) => [p.name, p.email]),
    ...(r.contexts || []).map((c) => c.title),
    ...(r.access || []).map((a) => a.label),
    ...(r.sources || []),
    KIND_LABELS[r.kind],
  ].filter(Boolean).join(" ").toLowerCase();
}

export function matchesQuery(r, q, note = "") {
  const terms = (q || "").toLowerCase().split(/\s+/).filter(Boolean);
  if (!terms.length) return true;
  const h = haystack(r, note);
  return terms.every((t) => h.includes(t));
}
