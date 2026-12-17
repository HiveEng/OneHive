// OneHive UI: summary cards, ribbon filters, the file list, and start-up.
import { config as cfg, isConfigured } from "./config";
import { initAuth, signIn, signOut, canSignIn } from "./auth";
import { refreshAll, resetIncrementalScans, isAttachmentOnly, type LaneStatus } from "./collect";
import * as store from "./store";
import { SOURCES, KIND_LABELS, matchesQuery, personKey } from "./model";
import { demoSnapshot } from "./demo";
import { icon, isIconName, type IconName } from "./icons";
import { isDesktop, routeLinks, startUpdateChecks, checkForUpdates, onUpdateState, showPendingUpdate, appVersion } from "./desktop";
import type { Account, FileRecord, Kind, Snapshot } from "./types";
import type { Update } from "@tauri-apps/plugin-updater";
import { loadSettings, saveSettings, effectiveConfig, EMAIL_HISTORY_OPTIONS, CHAT_OPTIONS, emailHistoryLabel, type UserSettings } from "./settings";

// ---------- DOM helpers ----------
const $ = <T extends HTMLElement = HTMLElement>(id: string) => document.getElementById(id) as T;
const $maybe = <T extends HTMLElement = HTMLElement>(id: string) => document.getElementById(id) as T | null;
const esc = (s: unknown) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]!);
const safeUrl = (u: string | undefined) => (/^https?:\/\//i.test(u || "") ? u! : "#");
const errText = (e: unknown) => (e instanceof Error ? e.message : String(e));

// ---------- state ----------
type View = "all" | "in" | "out" | "email" | "teams" | "pinned" | "open" | "gone";
type Group = "date" | "person" | "source" | "kind" | "none";
type Sort = "new" | "old" | "name";
interface UserData { pins: Record<string, number>; notes: Record<string, string>; dismissed: Record<string, number> }

const S = {
  mode: null as "live" | "demo" | null,
  account: null as Account | null,
  accountId: "demo",
  snapshot: null as Snapshot | null,
  view: "all" as View,
  q: "", person: "", kind: "" as Kind | "", range: "",
  group: "date" as Group, sort: "new" as Sort,
  limit: 200,
  lastCount: 0,
  user: { pins: {}, notes: {}, dismissed: {} } as UserData,
  editing: null as string | null,
  busy: false,
  statusMsg: "",
  version: "",
  update: null as Update | null,
};

const VIEWS: [View, string][] = [
  ["all", "Everything"],
  ["in", "Shared with me"],
  ["out", "Shared by me"],
  ["email", "Email"],
  ["teams", "Teams"],
  ["pinned", "Pinned"],
  ["open", "Open links"],
  ["gone", "Gone missing"],
];

const KIND_LETTER: Record<Kind, string> = { word: "W", excel: "X", powerpoint: "P", pdf: "PDF", onenote: "N", loop: "L", image: "IMG", video: "VID", archive: "ZIP", text: "TXT", folder: "▤", other: "•" };
// Email attachments are hidden unless switched on in Settings (applies straight away, even to saved results).
let showAttachments = false;
const records = (): FileRecord[] => (S.snapshot?.records ?? []).filter((r) => showAttachments || !isAttachmentOnly(r));

// ---------- helpers ----------
function rel(iso: string | null | undefined): string {
  if (!iso) return "";
  const d = new Date(iso); const s = (Date.now() - d.getTime()) / 1000;
  if (s < 60) return "just now";
  if (s < 3600) return `${Math.floor(s / 60)} min ago`;
  if (s < 86400) return `${Math.floor(s / 3600)} h ago`;
  if (s < 86400 * 2) return "yesterday";
  if (s < 86400 * 7) return `${Math.floor(s / 86400)} days ago`;
  return d.toLocaleDateString(undefined, { month: "short", day: "numeric", year: d.getFullYear() === new Date().getFullYear() ? undefined : "numeric" });
}
function dateBucket(iso: string | null): string {
  if (!iso) return "Undated";
  const days = (Date.now() - new Date(iso).getTime()) / 864e5;
  if (days < 1) return "Today";
  if (days < 7) return "This week";
  if (days < 31) return "This month";
  if (days < 92) return "Last 3 months";
  return "Older";
}
let toastTimer: ReturnType<typeof setTimeout> | undefined;
function toast(msg: string): void {
  const t = $("toast"); t.textContent = msg; t.classList.add("show");
  clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove("show"), 1800);
}
const peopleNames = (r: FileRecord) => r.people.map((p) => p.name || p.email).filter(Boolean);
const isRisky = (r: FileRecord) => r.access.some((a) => a.risk === "high" || a.risk === "medium");
const saveUser = () => store.set(store.ns(S.accountId, "user"), S.user);

// ---------- views ----------
function inView(r: FileRecord, view: View): boolean {
  const dismissed = !!S.user.dismissed[r.key];
  if (view === "gone") return !!r.gone && !dismissed;
  if (r.gone || dismissed) return false;
  switch (view) {
    case "in": return r.direction === "in" || r.direction === "both";
    case "out": return r.direction === "out" || r.direction === "both";
    case "email": return r.sources.some((s) => s === SOURCES.EMAIL_LINK || s === SOURCES.EMAIL_ATTACHMENT);
    case "teams": return r.sources.includes(SOURCES.TEAMS);
    case "pinned": return !!S.user.pins[r.key];
    case "open": return isRisky(r);
    default: return true;
  }
}

function filtered(): FileRecord[] {
  const since = S.range ? Date.now() - Number(S.range) * 864e5 : 0;
  const list = records().filter((r) =>
    inView(r, S.view) &&
    (!S.person || r.people.some((p) => personKey(p) === S.person)) &&
    (!S.kind || r.kind === S.kind) &&
    (!since || (!!r.date && new Date(r.date).getTime() >= since)) &&
    matchesQuery(r, S.q, S.user.notes[r.key]));
  const pinned = (r: FileRecord) => (S.user.pins[r.key] ? 1 : 0);
  if (S.sort === "name") list.sort((a, b) => a.name.localeCompare(b.name));
  else if (S.sort === "old") list.sort((a, b) => String(a.date || "").localeCompare(String(b.date || "")));
  else list.sort((a, b) => pinned(b) - pinned(a) || String(b.date || "").localeCompare(String(a.date || "")));
  return list;
}

// ---------- rendering ----------
function initials(name: string): string {
  const parts = name.replace(/\(.*?\)/g, "").trim().split(/[\s@._-]+/).filter(Boolean);
  return ((parts[0] || "?")[0] + (parts.length > 1 ? parts[parts.length - 1][0] : "")).toUpperCase();
}

function renderAccount(): void {
  const el = $("account");
  if (!S.mode) { el.innerHTML = ""; return; }
  const demo = S.mode === "demo";
  const name = demo ? "Demo mode" : S.account?.name || S.account?.username || "";
  const sub = demo ? "Showing sample data" : S.account?.username || "";
  el.innerHTML = `<button class="avatar ${demo ? "demo" : ""}" id="avatarBtn" title="${esc(name)}">${demo ? icon("sparkles", 15) : esc(initials(name))}</button>
    <div class="menu" id="acctMenu" hidden>
      <div class="who"><b>${esc(name)}</b><small>${esc(sub)}</small></div>
      <button id="menuSettingsBtn">${icon("settings", 16)} Settings</button>
      ${!demo ? `<button id="rescanBtn" title="Read all email and Teams chats again, instead of only what's new">${icon("search", 16)} Rescan everything</button>` : ""}
      ${isDesktop ? `<button id="updatesBtn">${icon("refresh-cw", 16)} Check for updates</button>` : ""}
      <button id="signOutBtn">${icon(demo ? "x" : "log-out", 16)} ${demo ? "Exit demo" : "Sign out"}</button>
      ${S.version ? `<div class="menu-foot muted">OneHive ${esc(S.version)}</div>` : ""}
    </div>`;
  const menu = $("acctMenu");
  const updatesBtn = $maybe("updatesBtn");
  if (updatesBtn) updatesBtn.onclick = async () => {
    menu.hidden = true; toast("Checking for updates…");
    const msg = await checkForUpdates({ manual: true }); if (msg) toast(msg);
  };
  $("menuSettingsBtn").onclick = () => { menu.hidden = true; openSettings(); };
  const rescanBtn = $maybe("rescanBtn");
  if (rescanBtn) rescanBtn.onclick = async () => {
    menu.hidden = true;
    if (S.busy) { toast("A refresh is already running"); return; }
    await resetIncrementalScans(S.accountId);
    toast("Rescanning all email and Teams chats…");
    void refresh();
  };
  $("avatarBtn").onclick = (e) => { e.stopPropagation(); menu.hidden = !menu.hidden; };
  $("signOutBtn").onclick = () => {
    if (demo) { location.href = location.pathname; return; }
    signOut();
  };
}
document.addEventListener("click", (e) => {
  const m = $maybe("acctMenu");
  if (m && !m.hidden && !(e.target as Element).closest(".account")) m.hidden = true;
});

function renderTiles(): void {
  const live = records().filter((r) => !r.gone && !S.user.dismissed[r.key]);
  const week = Date.now() - 7 * 864e5;
  const tiles: [View | "new", IconName, string, number, string][] = [
    ["in", "inbox", "", live.filter((r) => inView(r, "in")).length, "Shared with me"],
    ["out", "send", "c-cyan", live.filter((r) => inView(r, "out")).length, "Shared by me"],
    ["new", "sparkles", "c-yellow", live.filter((r) => !!r.date && new Date(r.date).getTime() >= week && r.direction !== "out").length, "New to you this week"],
    ["open", "link", "c-danger", live.filter(isRisky).length, "Open links (anyone / org)"],
    ["gone", "eye-off", "c-grey", records().filter((r) => r.gone && !S.user.dismissed[r.key]).length, "Gone missing"],
  ];
  $("tiles").innerHTML = tiles.map(([v, ic, cls, n, l]) =>
    `<button class="card ${cls} ${S.view === v ? "selected" : ""}" data-view="${v}"><span>${icon(ic, 20)}</span><b class="${v === "open" && n ? "hot" : ""}">${n}</b><small>${esc(l)}</small></button>`).join("");
}

function renderCategories(): void {
  $("fCategory").innerHTML = VIEWS.map(([v, label]) => {
    const c = records().filter((r) => inView(r, v)).length;
    const flag = (v === "open" || v === "gone") && c > 0 ? " ⚠" : "";
    return `<option value="${v}" ${S.view === v ? "selected" : ""}>${esc(label)} (${c})${flag}</option>`;
  }).join("");
}

function renderFilterOptions(): void {
  const recs = records().filter((r) => !r.gone);
  const counts = new Map<string, { label: string; n: number }>();
  for (const r of recs) for (const p of r.people) {
    const k = personKey(p); if (!k) continue;
    const e = counts.get(k) || { label: p.name || p.email, n: 0 };
    if (!e.label && p.name) e.label = p.name;
    e.n++; counts.set(k, e);
  }
  const people = [...counts].sort((a, b) => b[1].n - a[1].n).slice(0, 150);
  $("fPerson").innerHTML = `<option value="">Anyone</option>` + people.map(([k, e]) =>
    `<option value="${esc(k)}" ${S.person === k ? "selected" : ""}>${esc(e.label)} (${e.n})</option>`).join("");
  const kinds = [...new Set(recs.map((r) => r.kind))].sort();
  $("fKind").innerHTML = `<option value="">Any type</option>` + kinds.map((k) =>
    `<option value="${k}" ${S.kind === k ? "selected" : ""}>${esc(KIND_LABELS[k])}</option>`).join("");
}

function rowHtml(r: FileRecord): string {
  const pinned = !!S.user.pins[r.key];
  const note = S.user.notes[r.key];
  const names = peopleNames(r);
  const who = names.length > 3 ? `${names.slice(0, 3).join(", ")} +${names.length - 3}` : names.join(", ");
  const dir = r.direction === "out" ? `<span class="dir out">${icon("send", 12)} You shared${who ? " with " + esc(who) : ""}</span>`
    : r.direction === "both" ? `<span class="dir both">${icon("arrow-up-down", 12)} Shared both ways${who ? " · " + esc(who) : ""}</span>`
    : `<span class="dir in">${icon("inbox", 12)} ${who ? "From " + esc(who) : "Shared with you"}</span>`;
  const chips = [
    ...(r.gone ? [`<span class="chip gone">No longer accessible · noticed ${esc(rel(r.goneSince))}</span>`] : []),
    ...r.sources.map((s) => `<span class="chip src ${s === SOURCES.TEAMS ? "s-teams" : /Email/.test(s) ? "s-email" : ""}">${esc(s)}</span>`),
    ...r.access.map((a) => `<span class="chip ${a.risk === "high" ? "risk-high" : a.risk === "medium" ? "risk-medium" : ""}">${esc(a.label)}${a.inherited ? " · inherited" : ""}</span>`),
  ].join("");
  const ctxIcon = (t: string) => icon(t === "chat" ? "message-square" : t === "email" ? "mail" : "share-2", 13);
  const ctxs = r.contexts.slice(0, 2).map((c) =>
    `<div>${ctxIcon(c.type)}<a href="${esc(safeUrl(c.url))}" target="_blank" rel="noopener">${esc(c.type === "chat" ? "Chat: " : c.type === "email" ? "Email: " : "")}${esc(c.title)}</a>${c.who ? `<span class="cw who">· ${esc(c.who)}</span>` : ""}<span class="cw">· ${esc(rel(c.date))}</span></div>`).join("")
    + (r.contexts.length > 2 ? `<div>+${r.contexts.length - 2} more mentions</div>` : "");
  const editing = S.editing === r.key;
  return `<article class="row ${r.gone ? "is-gone" : ""} ${pinned ? "pinned" : ""}" data-key="${esc(r.key)}">
    <div class="ficon" style="background:var(--k-${r.kind})" title="${esc(KIND_LABELS[r.kind])}">${KIND_LETTER[r.kind]}</div>
    <div class="body">
      <a class="name" href="${esc(safeUrl(r.url))}" target="_blank" rel="noopener">${esc(r.name)}</a>
      <div class="meta">${dir}<span>· ${esc(rel(r.date))}</span>${r.location ? `<span>· ${esc(r.location)}</span>` : ""}</div>
      <div class="chips">${chips}</div>
      ${ctxs ? `<div class="ctx">${ctxs}</div>` : ""}
      ${note && !editing ? `<div class="note-view">${esc(note)}</div>` : ""}
      ${editing ? `<div class="note-edit"><textarea data-note-input placeholder="Add a private note (stored only on this PC)">${esc(note || "")}</textarea><button class="primary" data-act="save-note">Save</button></div>` : ""}
    </div>
    <div class="actions">
      <button class="icon-btn ${pinned ? "on" : ""}" data-act="pin" title="${pinned ? "Unpin" : "Pin to top"}">${icon("star", 17)}</button>
      <button class="icon-btn ${note ? "on" : ""}" data-act="note" title="Note">${icon("pencil", 16)}</button>
      <button class="icon-btn" data-act="copy" title="Copy link">${icon("copy", 16)}</button>
      ${r.gone ? `<button class="icon-btn" data-act="dismiss" title="Dismiss">${icon("x", 17)}</button>` : ""}
    </div>
  </article>`;
}

function groupLabel(r: FileRecord): string {
  switch (S.group) {
    case "person": return peopleNames(r)[0] || "Unknown person";
    case "source": return r.sources[0] || "Other";
    case "kind": return KIND_LABELS[r.kind];
    case "date": return dateBucket(r.date);
    default: return "";
  }
}

function renderList(): void {
  const list = filtered();
  const shown = list.slice(0, S.limit);
  S.lastCount = list.length;
  if (!list.length) {
    const msg = S.view === "gone" ? "Nothing has gone missing. When someone stops sharing a file with you, it shows up here instead of silently vanishing."
      : S.view === "open" ? "No anyone-with-the-link or org-wide links on files you've shared. Nice."
      : S.view === "pinned" ? "Pin files with the star button to keep them here."
      : "No files match. Try clearing filters or a different search.";
    $("list").innerHTML = `<div class="empty">${icon("search", 28)}<div>${esc(msg)}</div></div>`;
    $("more").innerHTML = ""; renderStatus(); return;
  }
  const grouped = S.group !== "none";
  const groups = new Map<string, FileRecord[]>();
  for (const r of shown) { const g = grouped ? groupLabel(r) : ""; if (!groups.has(g)) groups.set(g, []); groups.get(g)!.push(r); }
  const totals = new Map<string, number>();
  if (grouped) for (const r of list) { const g = groupLabel(r); totals.set(g, (totals.get(g) || 0) + 1); }
  let html = "";
  for (const [g, rows] of groups) {
    if (grouped) html += `<div class="group-h">${esc(g)}<span class="gc">${totals.get(g)}</span></div>`;
    html += `<div class="group">${rows.map(rowHtml).join("")}</div>`;
  }
  $("list").innerHTML = html;
  $("more").innerHTML = list.length > S.limit ? `<button id="moreBtn">Show ${Math.min(200, list.length - S.limit)} more</button>` : "";
  const more = $maybe("moreBtn");
  if (more) more.onclick = () => { S.limit += 200; renderList(); };
  renderStatus();
}

function renderStatus(): void {
  const snap = S.snapshot;
  const n = S.lastCount;
  const label = VIEWS.find(([v]) => v === S.view)?.[1] || "";
  $("statusText").textContent = !S.mode ? (canSignIn ? "Not signed in" : "Browser preview: sign in from the installed OneHive app")
    : S.busy ? `${n.toLocaleString()} found so far · ${S.statusMsg || "Refreshing…"}`
    : `${label}: ${n.toLocaleString()} ${n === 1 ? "item" : "items"}${S.q ? ` matching “${S.q}”` : ""}`;
  $("statusRight").innerHTML =
    (S.update ? `<button class="update-chip" id="updateChip" title="Install OneHive ${esc(S.update.version)}">${icon("download", 13)} Update available</button>` : "")
    + (snap?.demo ? '<span class="badge">Sample data</span>' : "")
    + (snap?.partial ? `<span>Scanning…</span>` : snap ? `<span>Updated ${esc(rel(snap.refreshedAt))}</span>` : "")
    + (S.version ? `<span class="version">v${esc(S.version)}</span>` : "");
  const chip = $maybe("updateChip");
  if (chip) chip.onclick = showPendingUpdate;
  const w = snap?.warnings ?? [];
  const box = $<HTMLDetailsElement>("warnings");
  box.hidden = !w.length;
  if (w.length) {
    box.querySelector("summary")!.textContent = `${w.length} source${w.length > 1 ? "s" : ""} couldn't be fully read, so results may be incomplete.`;
    box.querySelector("ul")!.innerHTML = w.map((x) => `<li>${esc(x)}</li>`).join("");
  }
}

function renderAll(): void {
  renderAccount(); renderTiles(); renderCategories(); renderFilterOptions(); renderList();
}

// ---------- theme ----------
function setTheme(dark: boolean): void {
  document.documentElement.classList.toggle("dark", dark);
  try { localStorage.setItem("onehive.theme", dark ? "dark" : "light"); } catch { /* private mode */ }
  const btn = $("themeBtn");
  btn.innerHTML = icon(dark ? "sun" : "moon", 18);
  btn.title = dark ? "Switch to light theme" : "Switch to dark theme";
}

// ---------- settings ----------
function applyDensity(s: UserSettings = loadSettings()): void {
  document.body.classList.toggle("compact", s.density === "compact");
  showAttachments = s.includeEmailAttachments;
}

function openSettings(): void {
  if (document.querySelector(".modal-back.settings")) return;
  const cur = loadSettings();
  const back = document.createElement("div");
  back.className = "modal-back settings";
  const opts = (list: [number, string][], v: number) => list.map(([n, l]) => `<option value="${n}" ${n === v ? "selected" : ""}>${esc(l)}</option>`).join("");
  back.innerHTML = `<div class="modal settings-modal" role="dialog" aria-modal="true" aria-labelledby="setTitle">
    <div class="modal-head"><span class="modal-icon">${icon("settings", 20)}</span>
      <div><h2 id="setTitle">Settings</h2><p class="muted">Saved on this PC for your account.</p></div></div>

    <section class="set-group">
      <h3>List layout</h3>
      <div class="seg" role="radiogroup" aria-label="List layout">
        <button type="button" role="radio" data-density="comfortable" aria-checked="${cur.density === "comfortable"}">${icon("rows-3", 16)} Comfortable</button>
        <button type="button" role="radio" data-density="compact" aria-checked="${cur.density === "compact"}">${icon("rows-4", 16)} Compact</button>
      </div>
      <p class="muted small">Comfortable shows where each file was mentioned and who can open it. Compact shows one line per file.</p>
    </section>

    <section class="set-group">
      <h3>Email</h3>
      <label class="set-row">How far back to look <select id="setEmail">${opts(EMAIL_HISTORY_OPTIONS, cur.emailLookbackDays)}</select></label>
      <label class="set-check"><input type="checkbox" id="setAttach" ${cur.includeEmailAttachments ? "checked" : ""}> Include email attachments <span class="muted small">(opening one opens the email)</span></label>
      <p class="muted small">Choosing a longer period runs one full email scan to fill the gap; after that, refreshes only read new mail.</p>
    </section>

    <section class="set-group">
      <h3>Teams</h3>
      <label class="set-check"><input type="checkbox" id="setTeams" ${cur.scanTeamsChats ? "checked" : ""}> Look for files shared in Teams chats</label>
      <label class="set-row">Chats to check <select id="setChats" ${cur.scanTeamsChats ? "" : "disabled"}>${opts(CHAT_OPTIONS, cur.maxChats)}</select></label>
    </section>

    <div class="modal-buttons"><button type="button" data-act="cancel">Cancel</button>
      <button type="button" class="primary" data-act="save">Save</button></div>
  </div>`;
  document.body.append(back);
  let density = cur.density;
  const segs = back.querySelectorAll<HTMLButtonElement>("[data-density]");
  segs.forEach((b) => b.onclick = () => {
    density = b.dataset.density as UserSettings["density"];
    segs.forEach((x) => x.setAttribute("aria-checked", String(x === b)));
    applyDensity({ ...cur, density }); // preview straight away
  });
  const teams = back.querySelector<HTMLInputElement>("#setTeams")!;
  const chats = back.querySelector<HTMLSelectElement>("#setChats")!;
  teams.onchange = () => { chats.disabled = !teams.checked; };
  const close = () => { applyDensity(); back.remove(); };
  back.querySelector<HTMLButtonElement>('[data-act="cancel"]')!.onclick = close;
  back.addEventListener("keydown", (e) => { if (e.key === "Escape") close(); });
  back.addEventListener("mousedown", (e) => { if (e.target === back) close(); });
  back.querySelector<HTMLButtonElement>('[data-act="save"]')!.onclick = () => {
    const next: UserSettings = {
      density,
      emailLookbackDays: Number(back.querySelector<HTMLSelectElement>("#setEmail")!.value),
      includeEmailAttachments: back.querySelector<HTMLInputElement>("#setAttach")!.checked,
      scanTeamsChats: teams.checked,
      maxChats: Number(chats.value),
    };
    saveSettings(next);
    back.remove();
    applyDensity(next);
    if (next.includeEmailAttachments !== cur.includeEmailAttachments) renderAll();
    const scanChanged = next.emailLookbackDays !== cur.emailLookbackDays || (next.includeEmailAttachments && !cur.includeEmailAttachments) || next.scanTeamsChats !== cur.scanTeamsChats || next.maxChats !== cur.maxChats;
    if (scanChanged && S.mode === "live") {
      const longer = next.emailLookbackDays === 0 ? cur.emailLookbackDays !== 0 : cur.emailLookbackDays !== 0 && next.emailLookbackDays > cur.emailLookbackDays;
      toast(longer ? `Saved. Scanning email: ${emailHistoryLabel(next.emailLookbackDays).toLowerCase()}…` : "Saved. Refreshing…");
      void refresh();
    } else toast("Settings saved");
  };
  back.querySelector<HTMLElement>('[aria-checked="true"]')?.focus();
}

// ---------- welcome ----------
function showWelcome(): void {
  document.body.classList.add("signed-out");
  $("workspace").hidden = true;
  const ready = isConfigured(cfg) && canSignIn;
  const hint = !canSignIn ? "Sign-in works in the installed OneHive app" : "Opens your browser to sign in";
  $("welcome").hidden = false;
  $("welcome").innerHTML = `<div class="start">
    <img class="start-logo" src="/hive-logo.png" alt="Hive Engineering">
    <h1>${esc(cfg.appName)}</h1>
    <div class="tagline">Hive &amp; Seek for Microsoft 365</div>
    <p>Every file shared with you, and by you, from OneDrive, SharePoint, Outlook and Teams, in one place.</p>
    <div class="cards">
      <button class="card" id="signInBtn" ${ready ? "" : "disabled"}><span>${icon("log-in", 20)}</span><b>Sign in with Microsoft</b><small>${esc(hint)}</small></button>
      <button class="card c-cyan" id="demoBtn"><span>${icon("sparkles", 20)}</span><b>Try it with sample data</b><small>No sign-in needed</small></button>
    </div>
    ${isConfigured(cfg) ? "" : `<div class="setup-box"><b>One step left:</b> put the Entra <code>clientId</code> and <code>tenantId</code> in <code>src/config.ts</code>. README.md walks through it.</div>`}
    <div class="features">
      <div class="feature"><b>${icon("inbox", 15)} Shared with you</b>Files shared from OneDrive and SharePoint, plus links and attachments sent in Outlook and Teams.</div>
      <div class="feature"><b>${icon("send", 15)} Shared by you</b>Everything you've shared from your OneDrive and who can open it, with open links flagged.</div>
      <div class="feature"><b>${icon("eye-off", 15)} Gone missing</b>When someone stops sharing a file, it's listed here instead of vanishing.</div>
      <div class="feature"><b>${icon("circle-alert", 15)} Private, read-only</b>Signs in as you, never changes anything, and keeps its index only on this PC.</div>
    </div>
    <p class="hint">Once signed in, press <kbd>/</kbd> to search everything.</p>
  </div>`;
  $("signInBtn").onclick = async () => {
    if (!ready) return;
    toast("Finish signing in in your browser, then come back here");
    try { const acc = await signIn(); if (acc) await startLive(acc); }
    catch (e) { toast("Sign-in failed: " + errText(e)); }
  };
  $("demoBtn").onclick = () => { location.search = "?demo"; };
  renderStatus();
}

// ---------- start ----------
async function enterWorkspace(): Promise<void> {
  document.body.classList.remove("signed-out");
  $("welcome").hidden = true; $("workspace").hidden = false;
  S.user = { pins: {}, notes: {}, dismissed: {}, ...(await store.get<Partial<UserData>>(store.ns(S.accountId, "user"), {})) };
  const prefs = await store.get<{ group?: Group; sort?: Sort }>(store.ns(S.accountId, "prefs"), {});
  S.group = prefs.group || "date"; S.sort = prefs.sort || "new";
  $<HTMLSelectElement>("fGroup").value = S.group; $<HTMLSelectElement>("fSort").value = S.sort;
  renderAll();
}

async function startLive(account: Account): Promise<void> {
  S.mode = "live"; S.account = account; S.accountId = account.homeAccountId;
  S.snapshot = await store.get<Snapshot | null>(store.ns(S.accountId, "snapshot"), null);
  await enterWorkspace();
  const stale = !S.snapshot || Date.now() - new Date(S.snapshot.refreshedAt).getTime() > 30 * 60 * 1000;
  if (stale) void refresh();
}

async function startDemo(): Promise<void> {
  S.mode = "demo"; S.accountId = "demo";
  S.snapshot = demoSnapshot();
  await enterWorkspace();
}

const LANE_NAMES: Record<string, string> = { setup: "Connecting", withMe: "Shared with me", byMe: "Shared by me", email: "Email links", attach: "Email attachments", teams: "Teams chats", resolve: "Matching links" };

async function refresh(): Promise<void> {
  if (S.busy) return;
  if (S.mode === "demo") { S.snapshot = demoSnapshot(); renderAll(); toast("Sample data reloaded"); return; }
  const btn = $<HTMLButtonElement>("refreshBtn");
  S.busy = true; btn.disabled = true; btn.classList.add("busy");
  const prog = $("progress"); prog.hidden = false; prog.innerHTML = "";
  renderStatus();
  // First scan: fill the list in as each source finishes. Later refreshes keep the current list until done.
  const firstScan = !S.snapshot || !S.snapshot.records.length;
  try {
    S.snapshot = await refreshAll(effectiveConfig(), S.accountId, (status: LaneStatus) => {
      prog.innerHTML = Object.entries(status).map(([k, v]) =>
        `<div class="lane ${v === "Done" ? "done" : ""}"><span class="dot"></span><b>${esc(LANE_NAMES[k] || k)}</b><span class="muted">${esc(v)}</span></div>`).join("");
      S.statusMsg = Object.values(status).find((v) => v !== "Done") || "Finishing…";
      renderStatus();
    }, firstScan ? (partial) => {
      S.snapshot = partial;
      renderTiles(); renderCategories(); renderFilterOptions(); renderList();
    } : undefined);
    S.busy = false;
    renderAll();
    toast(`Found ${S.snapshot.records.filter((r) => !r.gone).length.toLocaleString()} shared files`);
  } catch (e) {
    toast("Refresh failed: " + errText(e));
    console.error(e);
  } finally {
    S.busy = false; btn.disabled = false; btn.classList.remove("busy");
    renderStatus();
    setTimeout(() => { prog.hidden = true; }, 1200);
  }
}

function exportCsv(): void {
  const cell = (v: unknown) => `"${String(v ?? "").replace(/"/g, '""')}"`;
  const head = ["Name", "Direction", "People", "Date", "Where it came from", "Location", "Access", "Mentioned in", "Link", "Note", "Status"];
  const lines = [head.map(cell).join(",")].concat(filtered().map((r) => [
    r.name, r.direction, peopleNames(r).join("; "), r.date || "", r.sources.join("; "), r.location,
    r.access.map((a) => a.label).join("; "), r.contexts.map((c) => c.title).join("; "),
    r.url, S.user.notes[r.key] || "", r.gone ? "No longer accessible" : "",
  ].map(cell).join(",")));
  const blob = new Blob(["﻿" + lines.join("\r\n")], { type: "text/csv" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `${cfg.appName.replace(/\W+/g, "")}-${S.view}-${new Date().toISOString().slice(0, 10)}.csv`;
  a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}

// ---------- events ----------
function wire(): void {
  const q = $<HTMLInputElement>("q");
  let qt: ReturnType<typeof setTimeout> | undefined;
  q.placeholder = cfg.searchPlaceholder || "Search";
  q.addEventListener("input", () => { clearTimeout(qt); qt = setTimeout(() => { S.q = q.value.trim(); S.limit = 200; renderList(); }, 120); });
  document.addEventListener("keydown", (e) => {
    const tag = document.activeElement?.tagName;
    if (e.key === "/" && tag !== "INPUT" && tag !== "TEXTAREA") { e.preventDefault(); q.focus(); }
    if (e.key === "Escape" && document.activeElement === q) { q.value = ""; S.q = ""; renderList(); }
  });
  const setView = (v: View | "new") => {
    if (v === "new") { S.view = "in"; S.range = "7"; $<HTMLSelectElement>("fRange").value = "7"; } else S.view = v;
    S.limit = 200; renderCategories(); renderTiles(); renderList();
    $("main").scrollTop = 0;
  };
  $<HTMLSelectElement>("fCategory").addEventListener("change", (e) => setView((e.target as HTMLSelectElement).value as View));
  $("tiles").addEventListener("click", (e) => {
    const b = (e.target as Element).closest<HTMLElement>("[data-view]");
    if (b) setView(b.dataset.view as View | "new");
  });
  const bind = (id: string, apply: (v: string) => void, persist = false) => $<HTMLSelectElement>(id).addEventListener("change", (e) => {
    apply((e.target as HTMLSelectElement).value); S.limit = 200; renderList();
    if (persist) void store.set(store.ns(S.accountId, "prefs"), { group: S.group, sort: S.sort });
  });
  bind("fPerson", (v) => (S.person = v));
  bind("fKind", (v) => (S.kind = v as Kind | ""));
  bind("fRange", (v) => (S.range = v));
  bind("fGroup", (v) => (S.group = v as Group), true);
  bind("fSort", (v) => (S.sort = v as Sort), true);
  /** Back to the start: Everything, no search or filters, scrolled to the top. Group by / sort are kept. */
  const goHome = () => {
    Object.assign(S, { person: "", kind: "", range: "", q: "", view: "all", limit: 200, editing: null });
    q.value = ""; $<HTMLSelectElement>("fRange").value = "";
    renderFilterOptions(); renderCategories(); renderTiles(); renderList();
    $("main").scrollTo({ top: 0, behavior: "smooth" });
  };
  $("clearFilters").onclick = () => { goHome(); toast("Filters cleared"); };
  $("homeBtn").onclick = () => { if (S.mode) goHome(); };
  $("refreshBtn").onclick = () => void refresh();
  $("exportBtn").onclick = exportCsv;
  $("list").addEventListener("click", async (e) => {
    const btn = (e.target as Element).closest<HTMLElement>("[data-act]"); if (!btn) return;
    const key = btn.closest<HTMLElement>(".row")!.dataset.key!;
    const rec = records().find((r) => r.key === key);
    switch (btn.dataset.act) {
      case "pin":
        if (S.user.pins[key]) delete S.user.pins[key]; else S.user.pins[key] = Date.now();
        await saveUser(); renderCategories(); renderList(); break;
      case "note": {
        S.editing = S.editing === key ? null : key; renderList();
        document.querySelector<HTMLTextAreaElement>("[data-note-input]")?.focus(); break;
      }
      case "save-note": {
        const v = btn.parentElement!.querySelector("textarea")!.value.trim();
        if (v) S.user.notes[key] = v; else delete S.user.notes[key];
        S.editing = null; await saveUser(); renderList(); toast("Note saved"); break;
      }
      case "copy":
        try { await navigator.clipboard.writeText(rec?.url || ""); toast("Link copied"); } catch { toast("Couldn't copy"); }
        break;
      case "dismiss":
        S.user.dismissed[key] = Date.now(); await saveUser(); renderAll(); break;
    }
  });
}

async function boot(): Promise<void> {
  document.title = cfg.appName;
  $("appName").innerHTML = /hive$/i.test(cfg.appName) ? `${esc(cfg.appName.slice(0, -4))}<b>${esc(cfg.appName.slice(-4))}</b>` : `<b>${esc(cfg.appName)}</b>`;
  document.querySelectorAll<HTMLElement>("[data-icon]").forEach((el) => {
    const name = el.dataset.icon || "";
    if (isIconName(name)) el.innerHTML = icon(name, Number(el.dataset.size) || 16);
  });
  setTheme(document.documentElement.classList.contains("dark"));
  applyDensity();
  $("themeBtn").onclick = () => setTheme(!document.documentElement.classList.contains("dark"));
  wire();
  if (isDesktop) {
    document.body.classList.add("desktop");
    routeLinks();
    onUpdateState((u) => { S.update = u; renderStatus(); });
    appVersion().then((v) => { S.version = v; renderStatus(); renderAccount(); }).catch(() => {});
    startUpdateChecks();
  }
  if (new URLSearchParams(location.search).has("demo")) return startDemo();
  if (!isConfigured(cfg)) return showWelcome();
  try {
    const acc = initAuth(cfg);
    if (acc) return startLive(acc);
  } catch (e) {
    console.error(e);
    toast("Sign-in problem: " + errText(e));
  }
  showWelcome();
}

void boot();
