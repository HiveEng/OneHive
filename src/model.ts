// Pure data helpers (no network): parsing, classification, merging. Unit-tested in Node.
import type { Access, Context, FileRecord, Kind, Person, RawRecord, Source } from "./types";

export const SOURCES = {
  SHARED_WITH_ME: "Shared with me",
  MY_ONEDRIVE: "Shared from my OneDrive",
  EMAIL_LINK: "Email link",
  EMAIL_ATTACHMENT: "Email attachment",
  TEAMS: "Teams chat",
} as const satisfies Record<string, Source>;

// ---------- URLs & file types ----------

export function normUrl(url: string | null | undefined): string {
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

export function extOf(name: string | null | undefined): string {
  const m = /\.([a-z0-9]{1,6})$/i.exec(name || "");
  return m ? m[1].toLowerCase() : "";
}

const KINDS: Partial<Record<Kind, string[]>> = {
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

// SharePoint short links carry the type: /:w:/ /:x:/ /:p:/ /:b:/ /:f:/ /:o:/
const LINK_KINDS: Record<string, Kind> = { w: "word", x: "excel", p: "powerpoint", b: "pdf", f: "folder", o: "onenote", l: "loop", i: "image", v: "video" };

export function kindOf(name: string | null | undefined, { isFolder = false, url = "" }: { isFolder?: boolean; url?: string } = {}): Kind {
  if (isFolder) return "folder";
  const ext = extOf(name);
  for (const [k, list] of Object.entries(KINDS) as [Kind, string[]][]) if (list.includes(ext)) return k;
  const m = /\/:([wxpbfoliuv]):\//i.exec(url || "");
  return m ? LINK_KINDS[m[1].toLowerCase()] || "other" : "other";
}

export const KIND_LABELS: Record<Kind, string> = {
  word: "Word", excel: "Excel", powerpoint: "PowerPoint", pdf: "PDF", onenote: "OneNote",
  loop: "Loop", image: "Image", video: "Video", archive: "Archive", text: "Text",
  folder: "Folder", other: "Other",
};

const FILE_HOST = /(\.sharepoint\.com|\.sharepoint\.us|1drv\.ms|onedrive\.live\.com|\.sharepoint\.cn)/i;
const NOISE = /\/_layouts\/15\/(?!doc\.aspx|doc2\.aspx|wopiframe|onedrive\.aspx|guestaccess\.aspx|stream\.aspx)|\/_api\/|\/_vti_bin\/|userphoto|\/siteassets\/|\.(png|gif|jpe?g)(\?|$)|\/lists\/|\/sitepages\/|\/_forms\//i;

export function isFileLink(url: string): boolean {
  if (!url || !/^https?:\/\//i.test(url)) return false;
  let u: URL;
  try { u = new URL(url); } catch { return false; }
  if (!FILE_HOST.test(u.host)) return false;
  if (NOISE.test(url)) return false;
  const p = u.pathname;
  if (p === "/" || p === "") return false;                    // bare tenant links
  if (/^\/(sites|teams)\/[^/]+\/?$/i.test(p)) return false;    // site home pages
  if (/^\/personal\/[^/]+\/?$/i.test(p)) return false;         // someone's OneDrive root
  return true;
}

function decodeEntities(s: string): string {
  return s.replace(/&amp;/g, "&").replace(/&#58;/g, ":").replace(/&#x3a;/gi, ":").replace(/&quot;/g, '"').replace(/&#39;/g, "'");
}

/** Defender "Safe Links" wrap real URLs: https://*.safelinks.protection.outlook.com/?url=<encoded> */
export function unwrapSafeLink(url: string): string {
  try {
    const u = new URL(url);
    const inner = u.searchParams.get("url");
    if (/safelinks\.protection\.outlook\.com$/i.test(u.host) && inner) return inner;
  } catch { /* ignore */ }
  return url;
}

/** Pull file links from an HTML body: href targets, plus bare URLs in text. */
export function extractFileLinks(html: string | null | undefined): { url: string; text: string }[] {
  if (!html) return [];
  const found = new Map<string, string>(); // url -> anchor text
  const hrefRe = /<a\b[^>]*?href\s*=\s*["']([^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi;
  let m: RegExpExecArray | null;
  while ((m = hrefRe.exec(html))) {
    const url = unwrapSafeLink(decodeEntities(m[1].trim()));
    const text = m[2].replace(/<[^>]+>/g, "").replace(/\s+/g, " ").trim();
    if (isFileLink(url) && !found.has(url)) found.set(url, decodeEntities(text));
  }
  const textOnly = html.replace(/<a\b[\s\S]*?<\/a>/gi, " ").replace(/<[^>]+>/g, " ");
  const bareRe = /https?:\/\/[^\s"'<>()]+/gi;
  while ((m = bareRe.exec(textOnly))) {
    const url = unwrapSafeLink(decodeEntities(m[0]).replace(/[.,;:!?]+$/, ""));
    if (isFileLink(url) && !found.has(url)) found.set(url, "");
  }
  return [...found].map(([url, text]) => ({ url, text }));
}

/** A readable name for a link we couldn't match to a file. */
export function nameFromUrl(url: string, anchorText?: string): string {
  if (anchorText && anchorText.length > 2 && !/^https?:/i.test(anchorText)) return anchorText;
  try {
    const u = new URL(url);
    const file = u.searchParams.get("file");
    if (file) return file;
    const parts = decodeURIComponent(u.pathname).split("/").filter(Boolean);
    const last = parts[parts.length - 1] || u.host;
    if (/^(doc|doc2|onedrive|wopiframe|guestaccess|stream)\.aspx$/i.test(last)) return "Linked document";
    if (/^[A-Za-z0-9_-]{20,}$/.test(last)) return `Shared link (${u.host.split(".")[0]})`;
    return last;
  } catch {
    return url;
  }
}

// ---------- People ----------

export function emailFromLogin(login: string | null | undefined): string {
  if (!login) return "";
  const parts = String(login).split("|");
  const last = parts[parts.length - 1];
  return /@/.test(last) ? last.toLowerCase() : "";
}

export function personKey(p: Partial<Person> | null | undefined): string {
  return (p && (p.email || p.name || "") || "").toLowerCase();
}

/**
 * SharedWithDetails is a JSON map keyed by recipient login:
 *   {"i:0#.f|membership|me@contoso.com":{"DateTime":"\/Date(1700000000000)\/","LoginName":"i:0#.f|membership|sharer@contoso.com"}}
 * Its format varies between tenants, so it's parsed defensively.
 */
export function parseSharedWithDetails(raw: unknown, myIds: string[] = []): { date: string | null; sharedBy: Person | null } | null {
  if (!raw) return null;
  let obj: unknown = raw;
  if (typeof raw === "string") {
    try { obj = JSON.parse(raw); } catch { return null; }
  }
  if (!obj || typeof obj !== "object") return null;
  const mine = myIds.filter(Boolean).map((x) => x.toLowerCase());
  const entries = Object.entries(obj as Record<string, Record<string, unknown>>);
  const pick = entries.find(([k]) => mine.some((id) => k.toLowerCase().includes(id))) || entries[0];
  if (!pick) return null;
  const v = pick[1] || {};
  let date: string | null = null;
  const dt = v.DateTime ?? v.dateTime ?? v.SharedDateTime ?? v.Date;
  if (dt) {
    const ms = /Date\((\d+)/.exec(String(dt));
    date = ms ? new Date(Number(ms[1])).toISOString() : isNaN(Date.parse(String(dt))) ? null : new Date(String(dt)).toISOString();
  }
  const email = emailFromLogin(String(v.LoginName ?? v.SharedBy ?? v.sharedBy ?? ""));
  return { date, sharedBy: email ? { name: String(v.DisplayName ?? ""), email } : null };
}

// ---------- Permissions ----------

interface IdentitySet {
  user?: { displayName?: string; email?: string };
  siteUser?: { displayName?: string; email?: string; loginName?: string };
  group?: { displayName?: string; email?: string };
  siteGroup?: { displayName?: string; loginName?: string };
  application?: { displayName?: string };
  device?: { displayName?: string };
}
export interface GraphPermission {
  roles?: string[];
  link?: { scope?: string; type?: string };
  inheritedFrom?: unknown;
  grantedToV2?: IdentitySet;
  grantedTo?: IdentitySet;
  grantedToIdentitiesV2?: IdentitySet[];
  grantedToIdentities?: IdentitySet[];
  invitation?: { email?: string };
}

function nameOfIdentity(set: IdentitySet | undefined): string {
  if (!set) return "";
  const x = set.user || set.siteUser || set.group || set.siteGroup || set.application || set.device;
  if (!x) return "";
  const r = x as { displayName?: string; email?: string; loginName?: string };
  return r.displayName || r.email || r.loginName || "";
}

/** Turn a Graph permission into a human label. Returns null for owner entries. */
export function describePermission(perm: GraphPermission | null | undefined): Access | null {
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
    const names = ids.map(nameOfIdentity).filter(Boolean);
    return { label: names.length ? `${names.join(", ")} via link (${role})` : `Specific people link (${role})`, risk: "low", inherited, people: names };
  }
  const n = nameOfIdentity(perm.grantedToV2 || perm.grantedTo) || perm.invitation?.email || "";
  if (!n) return null;
  return { label: `${n} (${role})`, risk: "low", inherited, people: [n] };
}

// ---------- Records ----------

export function recordKey(r: RawRecord): string {
  if (r.driveId && r.itemId) return `id:${r.driveId}:${r.itemId}`.toLowerCase();
  if (r.attachmentKey) return `att:${r.attachmentKey}`;
  return `url:${normUrl(r.url)}`;
}

/** Merge people lists: the same person given once by email and once by name only counts once. */
export function mergePeople(list: Person[]): Person[] {
  const out: Person[] = [];
  for (const p of list) {
    if (!p || (!p.name && !p.email)) continue;
    const email = (p.email || "").toLowerCase();
    const name = (p.name || "").trim().toLowerCase();
    const same = out.find((o) => (email && o.email.toLowerCase() === email) || (name && o.name.trim().toLowerCase() === name));
    if (same) { if (!same.email && p.email) same.email = p.email; if (!same.name && p.name) same.name = p.name; }
    else out.push({ name: p.name || "", email: p.email || "" });
  }
  return out;
}

function uniqBy<T>(list: T[], keyFn: (x: T) => string): T[] {
  const seen = new Set<string>(); const out: T[] = [];
  for (const x of list) { const k = keyFn(x); if (!k || seen.has(k)) continue; seen.add(k); out.push(x); }
  return out;
}

function betterName(a: string, b: string | undefined): string {
  const bad = (s: string | undefined) => !s || /^(linked document|shared link)/i.test(s) || /^https?:/i.test(s);
  if (bad(a)) return b || a;
  if (bad(b)) return a;
  return extOf(a) ? a : extOf(b) ? b! : a;
}

/** Merge every sighting of the same file (shared + emailed + posted in Teams) into one record. */
export function mergeRecords(raws: RawRecord[]): FileRecord[] {
  const byKey = new Map<string, FileRecord>();
  const urlIndex = new Map<string, string>(); // normUrl(webUrl) -> key, so link-only records can join id records

  const add = (r: RawRecord, key: string): FileRecord => {
    const existing = byKey.get(key);
    if (!existing) {
      const rec: FileRecord = {
        key,
        driveId: r.driveId || "", itemId: r.itemId || "",
        url: r.url, name: r.name || nameFromUrl(r.url),
        direction: r.direction,
        people: mergePeople(r.people || []),
        date: r.date || null,
        sources: r.source ? [r.source] : [],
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
    if (existing.direction !== r.direction && existing.direction !== "both") existing.direction = "both";
    existing.people = mergePeople([...existing.people, ...(r.people || [])]);
    if (r.date && (!existing.date || r.date > existing.date)) existing.date = r.date;
    if (r.source && !existing.sources.includes(r.source)) existing.sources.push(r.source);
    if (r.context) existing.contexts = uniqBy<Context>([...existing.contexts, r.context], (c) => `${c.type}|${c.title}|${c.date}`);
    if (!existing.location && r.location) existing.location = r.location;
    if (r.access && r.access.length) existing.access = r.access;
    if (!existing.driveId && r.driveId && r.itemId) { existing.driveId = r.driveId; existing.itemId = r.itemId; }
    if ((!existing.url || /\/:[a-z]:\//i.test(existing.url)) && r.url && !/\/:[a-z]:\//i.test(r.url)) existing.url = r.url;
    existing.isFolder = existing.isFolder || !!r.isFolder;
    existing.kind = kindOf(existing.name, { isFolder: existing.isFolder, url: existing.url });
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
    const viaUrl = !r.attachmentKey ? urlIndex.get(normUrl(r.url)) : undefined;
    add(r, viaUrl || recordKey(r));
  }
  for (const rec of byKey.values()) {
    rec.contexts.sort((a, b) => String(b.date || "").localeCompare(String(a.date || "")));
  }
  return [...byKey.values()];
}

/**
 * Reconcile with the previous snapshot:
 *  - a file that was "Shared with me" but is no longer visible anywhere is marked gone (owner unshared or deleted)
 *  - files found only via email/Teams are kept as history, so they don't vanish when they age out of the scan window
 */
export function carryGone(previous: FileRecord[] | null | undefined, current: FileRecord[], nowIso = new Date().toISOString()): FileRecord[] {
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

export function haystack(r: FileRecord, note = ""): string {
  return [
    r.name, r.location, note,
    ...(r.people || []).flatMap((p) => [p.name, p.email]),
    ...(r.contexts || []).map((c) => c.title),
    ...(r.access || []).map((a) => a.label),
    ...(r.sources || []),
    KIND_LABELS[r.kind],
  ].filter(Boolean).join(" ").toLowerCase();
}

export function matchesQuery(r: FileRecord, q: string, note = ""): boolean {
  const terms = (q || "").toLowerCase().split(/\s+/).filter(Boolean);
  if (!terms.length) return true;
  const h = haystack(r, note);
  return terms.every((t) => h.includes(t));
}
