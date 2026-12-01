import { initAuth, signIn, signOut, isConfigured } from "./auth.js";
import { refreshAll } from "./collect.js";
import * as store from "./store.js";
import { SOURCES, KIND_LABELS, matchesQuery, personKey } from "./model.js";
import { demoSnapshot } from "./demo.js";
import { icon } from "./icons.js";
import { isDesktop, routeLinks, startUpdateChecks, checkForUpdates, onUpdateState, showPendingUpdate, appVersion } from "./desktop.js";

const cfg = window.ONEHIVE_CONFIG;
const $ = (id) => document.getElementById(id);
const esc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const safeUrl = (u) => (/^https?:\/\//i.test(u || "") ? u : "#");

const S = {
  mode: null,          // 'live' | 'demo'
  account: null,
  accountId: "demo",
  snapshot: null,
  view: "all",
  q: "", person: "", kind: "", range: "", group: "date", sort: "new",
  limit: 200,
  user: { pins: {}, notes: {}, dismissed: {} },
  editing: null,
  busy: false,
  version: "",
  update: null,
};

const VIEWS = [
  ["all", "Everything"],
  ["in", "Shared with me"],
  ["out", "Shared by me"],
  ["email", "Email"],
  ["teams", "Teams"],
  ["pinned", "Pinned"],
  ["open", "Open links"],
  ["gone", "Gone missing"],
];

const ICON = {
  pin: icon("star", 17), note: icon("pencil", 16), copy: icon("copy", 16), hide: icon("x", 17),
  mail: icon("mail", 13), chat: icon("message-square", 13), share: icon("share-2", 13),
};
const KIND_LETTER = { word: "W", excel: "X", powerpoint: "P", pdf: "PDF", onenote: "N", loop: "L", image: "IMG", video: "VID", archive: "ZIP", text: "TXT", folder: "▤", other: "•" };

// ---------- helpers ----------
function rel(iso) {
  if (!iso) return "";
  const d = new Date(iso); const s = (Date.now() - d) / 1000;
  if (s < 60) return "just now";
  if (s < 3600) return `${Math.floor(s / 60)} min ago`;
  if (s < 86400) return `${Math.floor(s / 3600)} h ago`;
  if (s < 86400 * 2) return "yesterday";
  if (s < 86400 * 7) return `${Math.floor(s / 86400)} days ago`;
  return d.toLocaleDateString(undefined, { month: "short", day: "numeric", year: d.getFullYear() === new Date().getFullYear() ? undefined : "numeric" });
}
function dateBucket(iso) {
  if (!iso) return "Undated";
  const days = (Date.now() - new Date(iso)) / 864e5;
  if (days < 1) return "Today";
  if (days < 7) return "This week";
  if (days < 31) return "This month";
  if (days < 92) return "Last 3 months";
  return "Older";
}
function toast(msg) {
  const t = $("toast"); t.textContent = msg; t.classList.add("show");
  clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.remove("show"), 1800);
}
const peopleNames = (r) => (r.people || []).map((p) => p.name || p.email).filter(Boolean);
const isRisky = (r) => (r.access || []).some((a) => a.risk === "high" || a.risk === "medium");

async function saveUser() { await store.set(store.ns(S.accountId, "user"), S.user); }

// ---------- views ----------
function inView(r, view) {
  const dismissed = S.user.dismissed[r.key];
  if (view === "gone") return r.gone && !dismissed;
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

function filtered() {
  const recs = (S.snapshot && S.snapshot.records) || [];
  const since = S.range ? Date.now() - Number(S.range) * 864e5 : 0;
  let list = recs.filter((r) =>
    inView(r, S.view) &&
    (!S.person || (r.people || []).some((p) => personKey(p) === S.person)) &&
    (!S.kind || r.kind === S.kind) &&
    (!since || (r.date && new Date(r.date) >= since)) &&
    matchesQuery(r, S.q, S.user.notes[r.key]));
  const pinned = (r) => (S.user.pins[r.key] ? 1 : 0);
  if (S.sort === "name") list.sort((a, b) => a.name.localeCompare(b.name));
  else if (S.sort === "old") list.sort((a, b) => String(a.date || "").localeCompare(String(b.date || "")));
  else list.sort((a, b) => pinned(b) - pinned(a) || String(b.date || "").localeCompare(String(a.date || "")));
  return list;
}

// ---------- rendering ----------
function initials(name) {
  const parts = String(name || "").replace(/\(.*?\)/g, "").trim().split(/[\s@._-]+/).filter(Boolean);
  return ((parts[0] || "?")[0] + (parts.length > 1 ? parts[parts.length - 1][0] : "")).toUpperCase();
}
function renderAccount() {
  const el = $("account");
  if (!S.mode) { el.innerHTML = ""; return; }
  const demo = S.mode === "demo";
  const name = demo ? "Demo mode" : (S.account && (S.account.name || S.account.username)) || "";
  const sub = demo ? "Showing sample data" : (S.account && S.account.username) || "";
  el.innerHTML = `<button class="avatar ${demo ? "demo" : ""}" id="avatarBtn" title="${esc(name)}">${demo ? icon("sparkles", 15) : esc(initials(name))}</button>
    <div class="menu" id="acctMenu" hidden>
      <div class="who"><b>${esc(name)}</b><small>${esc(sub)}</small></div>
      ${isDesktop ? `<button id="updatesBtn">${icon("refresh-cw", 16)} Check for updates</button>` : ""}
      <button id="signOutBtn">${icon(demo ? "x" : "log-out", 16)} ${demo ? "Exit demo" : "Sign out"}</button>
      ${S.version ? `<div class="menu-foot muted">OneHive ${esc(S.version)}</div>` : ""}
    </div>`;
  if ($("updatesBtn")) $("updatesBtn").onclick = async () => {
    $("acctMenu").hidden = true; toast("Checking for updates…");
    const msg = await checkForUpdates({ manual: true }); if (msg) toast(msg);
  };
  $("avatarBtn").onclick = (e) => { e.stopPropagation(); $("acctMenu").hidden = !$("acctMenu").hidden; };
  $("signOutBtn").onclick = async () => {
    if (demo) { location.href = location.pathname; return; }
    await signOut();
  };
}
document.addEventListener("click", (e) => { const m = $("acctMenu"); if (m && !m.hidden && !e.target.closest(".account")) m.hidden = true; });

function renderTiles() {
  const recs = (S.snapshot && S.snapshot.records) || [];
  const live = recs.filter((r) => !r.gone && !S.user.dismissed[r.key]);
  const week = Date.now() - 7 * 864e5;
  const open = live.filter(isRisky).length;
  const tiles = [
    ["in", "inbox", "", live.filter((r) => inView(r, "in")).length, "Shared with me"],
    ["out", "send", "c-cyan", live.filter((r) => inView(r, "out")).length, "Shared by me"],
    ["new", "sparkles", "c-yellow", live.filter((r) => r.date && new Date(r.date) >= week && r.direction !== "out").length, "New to you this week"],
    ["open", "link", "c-danger", open, "Open links (anyone / org)"],
    ["gone", "eye-off", "c-grey", recs.filter((r) => r.gone && !S.user.dismissed[r.key]).length, "Gone missing"],
  ];
  $("tiles").innerHTML = tiles.map(([v, ic, cls, n, l]) =>
    `<button class="card ${cls} ${S.view === v ? "selected" : ""}" data-view="${v}"><span>${icon(ic, 20)}</span><b class="${v === "open" && n ? "hot" : ""}">${n}</b><small>${esc(l)}</small></button>`).join("");
}

function renderTabs() {
  const recs = (S.snapshot && S.snapshot.records) || [];
  $("fCategory").innerHTML = VIEWS.map(([v, label]) => {
    const c = recs.filter((r) => inView(r, v)).length;
    const flag = (v === "open" || v === "gone") && c > 0 ? " ⚠" : "";
    return `<option value="${v}" ${S.view === v ? "selected" : ""}>${esc(label)} (${c})${flag}</option>`;
  }).join("");
}

function renderFilterOptions() {
  const recs = ((S.snapshot && S.snapshot.records) || []).filter((r) => !r.gone);
  const counts = new Map();
  for (const r of recs) for (const p of r.people || []) {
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
    `<option value="${k}" ${S.kind === k ? "selected" : ""}>${esc(KIND_LABELS[k] || k)}</option>`).join("");
}

function rowHtml(r) {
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
    ...(r.access || []).map((a) => `<span class="chip ${a.risk === "high" ? "risk-high" : a.risk === "medium" ? "risk-medium" : ""}">${esc(a.label)}${a.inherited ? " · inherited" : ""}</span>`),
  ].join("");
  const ctxs = (r.contexts || []).slice(0, 2).map((c) =>
    `<div>${c.type === "chat" ? ICON.chat : c.type === "email" ? ICON.mail : ICON.share}<a href="${esc(safeUrl(c.url))}" target="_blank" rel="noopener">${esc(c.type === "chat" ? "Chat: " : c.type === "email" ? "Email: " : "")}${esc(c.title)}</a>${c.who ? `<span class="cw who">· ${esc(c.who)}</span>` : ""}<span class="cw">· ${esc(rel(c.date))}</span></div>`).join("")
    + ((r.contexts || []).length > 2 ? `<div>+${r.contexts.length - 2} more mentions</div>` : "");
  const editing = S.editing === r.key;
  return `<article class="row ${r.gone ? "is-gone" : ""} ${pinned ? "pinned" : ""}" data-key="${esc(r.key)}">
    <div class="ficon" style="background:var(--k-${r.kind})" title="${esc(KIND_LABELS[r.kind] || "")}">${KIND_LETTER[r.kind] || "•"}</div>
    <div class="body">
      <a class="name" href="${esc(safeUrl(r.url))}" target="_blank" rel="noopener">${esc(r.name)}</a>
      <div class="meta">${dir}<span>· ${esc(rel(r.date))}</span>${r.location ? `<span>· ${esc(r.location)}</span>` : ""}</div>
      <div class="chips">${chips}</div>
      ${ctxs ? `<div class="ctx">${ctxs}</div>` : ""}
      ${note && !editing ? `<div class="note-view">${esc(note)}</div>` : ""}
      ${editing ? `<div class="note-edit"><textarea data-note-input placeholder="Add a private note (only stored in this browser)">${esc(note || "")}</textarea><button class="primary" data-act="save-note">Save</button></div>` : ""}
    </div>
    <div class="actions">
      <button class="icon-btn ${pinned ? "on" : ""}" data-act="pin" title="${pinned ? "Unpin" : "Pin to top"}">${ICON.pin}</button>
      <button class="icon-btn ${note ? "on" : ""}" data-act="note" title="Note">${ICON.note}</button>
      <button class="icon-btn" data-act="copy" title="Copy link">${ICON.copy}</button>
      ${r.gone ? `<button class="icon-btn" data-act="dismiss" title="Dismiss">${ICON.hide}</button>` : ""}
    </div>
  </article>`;
}

function groupLabel(r) {
  switch (S.group) {
    case "person": return peopleNames(r)[0] || "Unknown person";
    case "source": return r.sources[0] || "Other";
    case "kind": return KIND_LABELS[r.kind] || "Other";
    case "date": return dateBucket(r.date);
    default: return "";
  }
}

function renderList() {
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
  const groups = new Map();
  const grouped = S.group !== "none";
  for (const r of shown) { const g = grouped ? groupLabel(r) : ""; if (!groups.has(g)) groups.set(g, []); groups.get(g).push(r); }
  const totals = new Map();
  if (grouped) for (const r of list) { const g = groupLabel(r); totals.set(g, (totals.get(g) || 0) + 1); }
  let html = "";
  for (const [g, rows] of groups) {
    if (grouped) html += `<div class="group-h">${esc(g)}<span class="gc">${totals.get(g)}</span></div>`;
    html += `<div class="group">${rows.map(rowHtml).join("")}</div>`;
  }
  $("list").innerHTML = html;
  $("more").innerHTML = list.length > S.limit ? `<button id="moreBtn">Show ${Math.min(200, list.length - S.limit)} more</button>` : "";
  if ($("moreBtn")) $("moreBtn").onclick = () => { S.limit += 200; renderList(); };
  renderStatus();
}

function renderStatus() {
  const snap = S.snapshot;
  const n = S.lastCount || 0;
  const label = (VIEWS.find(([v]) => v === S.view) || [])[1] || "";
  $("statusText").textContent = !S.mode ? "Not signed in"
    : S.busy ? (S.statusMsg || "Refreshing…")
    : `${label}: ${n.toLocaleString()} ${n === 1 ? "item" : "items"}${S.q ? ` matching “${S.q}”` : ""}`;
  $("statusRight").innerHTML =
    (S.update ? `<button class="update-chip" id="updateChip" title="Install OneHive ${esc(S.update.version)}">${icon("download", 13)} Update available</button>` : "")
    + (snap && snap.demo ? '<span class="badge">Sample data</span>' : "")
    + (snap ? `<span>Updated ${esc(rel(snap.refreshedAt))}</span>` : "")
    + (S.version ? `<span class="version">v${esc(S.version)}</span>` : "");
  if ($("updateChip")) $("updateChip").onclick = showPendingUpdate;
  const w = (snap && snap.warnings) || [];
  const box = $("warnings");
  box.hidden = !w.length;
  if (w.length) {
    box.querySelector("summary").textContent = `${w.length} source${w.length > 1 ? "s" : ""} couldn't be fully read, so results may be incomplete.`;
    box.querySelector("ul").innerHTML = w.map((x) => `<li>${esc(x)}</li>`).join("");
  }
}

function renderAll() {
  renderAccount(); renderTiles(); renderTabs(); renderFilterOptions(); renderList();
}

// ---------- theme ----------
function setTheme(dark) {
  document.documentElement.classList.toggle("dark", dark);
  try { localStorage.setItem("onehive.theme", dark ? "dark" : "light"); } catch { /* private mode */ }
  $("themeBtn").innerHTML = icon(dark ? "sun" : "moon", 18);
  $("themeBtn").title = dark ? "Switch to light theme" : "Switch to dark theme";
}

// ---------- welcome ----------
function showWelcome() {
  document.body.classList.add("signed-out");
  $("workspace").hidden = true;
  const configured = isConfigured(cfg);
  $("welcome").hidden = false;
  $("welcome").innerHTML = `<div class="start">
    <img class="start-logo" src="assets/hive-logo.png" alt="Hive Engineering">
    <h1>${esc(cfg.appName)}</h1>
    <div class="tagline">Hive &amp; Seek for Microsoft 365</div>
    <p>Every file shared with you, and by you, from OneDrive, SharePoint, Outlook and Teams, in one place.</p>
    <div class="cards">
      <button class="card" id="signInBtn" ${configured ? "" : "disabled"}><span>${icon("log-in", 20)}</span><b>Sign in with Microsoft</b><small>${isDesktop ? "Opens your browser to sign in" : "Use your Hive Engineering account"}</small></button>
      <button class="card c-cyan" id="demoBtn"><span>${icon("sparkles", 20)}</span><b>Try it with sample data</b><small>No sign-in needed</small></button>
    </div>
    ${configured ? "" : `<div class="setup-box"><b>One step left:</b> register the app in Microsoft Entra and paste the
      <code>clientId</code> and <code>tenantId</code> into <code>config.js</code>. README.md walks through it.</div>`}
    <div class="features">
      <div class="feature"><b>${icon("inbox", 15)} Shared with you</b>Files shared from OneDrive and SharePoint, plus links and attachments sent in Outlook and Teams.</div>
      <div class="feature"><b>${icon("send", 15)} Shared by you</b>Everything you've shared from your OneDrive and who can open it, with open links flagged.</div>
      <div class="feature"><b>${icon("eye-off", 15)} Gone missing</b>When someone stops sharing a file, it's listed here instead of vanishing.</div>
      <div class="feature"><b>${icon("circle-alert", 15)} Private, read-only</b>Signs in as you, never changes anything, and stores its index only in this browser.</div>
    </div>
    <p class="hint">Once signed in, press <kbd>/</kbd> to search everything.</p>
  </div>`;
  $("signInBtn").onclick = async () => {
    if (!configured) return;
    if (isDesktop) toast("Finish signing in in your browser, then come back here");
    try { const acc = await signIn(); if (acc) await startLive(acc); }
    catch (e) { toast("Sign-in failed: " + (e.errorCode || e.message)); }
  };
  $("demoBtn").onclick = () => { location.search = "?demo"; };
  renderStatus();
}

// ---------- start ----------
async function enterWorkspace() {
  document.body.classList.remove("signed-out");
  $("welcome").hidden = true; $("workspace").hidden = false;
  S.user = Object.assign({ pins: {}, notes: {}, dismissed: {} }, await store.get(store.ns(S.accountId, "user"), {}));
  const prefs = await store.get(store.ns(S.accountId, "prefs"), {});
  Object.assign(S, { group: prefs.group || "date", sort: prefs.sort || "new" });
  $("fGroup").value = S.group; $("fSort").value = S.sort;
  renderAll();
}

async function startLive(account) {
  S.mode = "live"; S.account = account; S.accountId = account.homeAccountId;
  S.snapshot = await store.get(store.ns(S.accountId, "snapshot"), null);
  await enterWorkspace();
  const stale = !S.snapshot || Date.now() - new Date(S.snapshot.refreshedAt) > 30 * 60 * 1000;
  if (stale) refresh();
}

async function startDemo() {
  S.mode = "demo"; S.accountId = "demo";
  S.snapshot = demoSnapshot();
  await enterWorkspace();
}

const LANE_NAMES = { setup: "Connecting", withMe: "Shared with me", byMe: "Shared by me", email: "Outlook", teams: "Teams chats", resolve: "Matching links" };
async function refresh() {
  if (S.busy) return;
  if (S.mode === "demo") { S.snapshot = demoSnapshot(); renderAll(); toast("Sample data reloaded"); return; }
  const btn = $("refreshBtn");
  S.busy = true; btn.disabled = true; btn.classList.add("busy");
  const prog = $("progress"); prog.hidden = false; prog.innerHTML = "";
  renderStatus();
  try {
    S.snapshot = await refreshAll(cfg, S.accountId, (status) => {
      prog.innerHTML = Object.entries(status).map(([k, v]) =>
        `<div class="lane ${v === "Done" ? "done" : ""}"><span class="dot"></span><b>${esc(LANE_NAMES[k] || k)}</b><span class="muted">${esc(v)}</span></div>`).join("");
      const active = Object.values(status).find((v) => v !== "Done");
      S.statusMsg = active || "Finishing…"; renderStatus();
    });
    S.busy = false;
    renderAll();
    toast(`Found ${S.snapshot.records.filter((r) => !r.gone).length.toLocaleString()} shared files`);
  } catch (e) {
    toast("Refresh failed: " + (e.message || e));
    console.error(e);
  } finally {
    S.busy = false; btn.disabled = false; btn.classList.remove("busy");
    renderStatus();
    setTimeout(() => { prog.hidden = true; }, 1200);
  }
}

function exportCsv() {
  const rows = filtered();
  const cell = (v) => `"${String(v == null ? "" : v).replace(/"/g, '""')}"`;
  const head = ["Name", "Direction", "People", "Date", "Where it came from", "Location", "Access", "Mentioned in", "Link", "Note", "Status"];
  const lines = [head.map(cell).join(",")].concat(rows.map((r) => [
    r.name, r.direction, peopleNames(r).join("; "), r.date || "", r.sources.join("; "), r.location,
    (r.access || []).map((a) => a.label).join("; "), (r.contexts || []).map((c) => c.title).join("; "),
    r.url, S.user.notes[r.key] || "", r.gone ? "No longer accessible" : "",
  ].map(cell).join(",")));
  const blob = new Blob(["﻿" + lines.join("\r\n")], { type: "text/csv" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `${cfg.appName.replace(/\W+/g, "")}-${S.view}-${new Date().toISOString().slice(0, 10)}.csv`;
  a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}

// ---------- events ----------
function wire() {
  let qt;
  $("q").placeholder = cfg.searchPlaceholder || "Search";
  $("q").addEventListener("input", (e) => { clearTimeout(qt); qt = setTimeout(() => { S.q = e.target.value.trim(); S.limit = 200; renderList(); }, 120); });
  document.addEventListener("keydown", (e) => {
    if (e.key === "/" && document.activeElement.tagName !== "INPUT" && document.activeElement.tagName !== "TEXTAREA") { e.preventDefault(); $("q").focus(); }
    if (e.key === "Escape" && document.activeElement === $("q")) { $("q").value = ""; S.q = ""; renderList(); }
  });
  const setView = (v) => {
    if (v === "new") { S.view = "in"; S.range = "7"; $("fRange").value = "7"; } else S.view = v;
    S.limit = 200; renderTabs(); renderTiles(); renderList();
    $("main").scrollTop = 0;
  };
  $("fCategory").addEventListener("change", (e) => setView(e.target.value));
  $("tiles").addEventListener("click", (e) => { const b = e.target.closest("[data-view]"); if (b) setView(b.dataset.view); });
  const bind = (id, key, persist) => $(id).addEventListener("change", (e) => {
    S[key] = e.target.value; S.limit = 200; renderList();
    if (persist) store.set(store.ns(S.accountId, "prefs"), { group: S.group, sort: S.sort });
  });
  bind("fPerson", "person"); bind("fKind", "kind"); bind("fRange", "range"); bind("fGroup", "group", true); bind("fSort", "sort", true);
  $("clearFilters").onclick = () => {
    Object.assign(S, { person: "", kind: "", range: "", q: "", view: "all" });
    $("q").value = ""; $("fRange").value = ""; renderFilterOptions(); renderTabs(); renderTiles(); renderList(); toast("Filters cleared");
  };
  $("refreshBtn").onclick = refresh;
  $("exportBtn").onclick = exportCsv;
  $("list").addEventListener("click", async (e) => {
    const btn = e.target.closest("[data-act]"); if (!btn) return;
    const key = btn.closest(".row").dataset.key;
    const rec = S.snapshot.records.find((r) => r.key === key);
    switch (btn.dataset.act) {
      case "pin":
        if (S.user.pins[key]) delete S.user.pins[key]; else S.user.pins[key] = Date.now();
        await saveUser(); renderTabs(); renderList(); break;
      case "note":
        S.editing = S.editing === key ? null : key; renderList();
        const ta = document.querySelector("[data-note-input]"); if (ta) ta.focus(); break;
      case "save-note": {
        const v = btn.parentElement.querySelector("textarea").value.trim();
        if (v) S.user.notes[key] = v; else delete S.user.notes[key];
        S.editing = null; await saveUser(); renderList(); toast("Note saved"); break;
      }
      case "copy":
        try { await navigator.clipboard.writeText(rec.url); toast("Link copied"); } catch { toast("Couldn't copy"); }
        break;
      case "dismiss":
        S.user.dismissed[key] = Date.now(); await saveUser(); renderAll(); break;
    }
  });
}

async function boot() {
  document.title = cfg.appName;
  $("appName").innerHTML = /hive$/i.test(cfg.appName) ? `${esc(cfg.appName.slice(0, -4))}<b>${esc(cfg.appName.slice(-4))}</b>` : `<b>${esc(cfg.appName)}</b>`;
  document.querySelectorAll("[data-icon]").forEach((el) => { el.innerHTML = icon(el.dataset.icon, Number(el.dataset.size) || 16); });
  setTheme(document.documentElement.classList.contains("dark"));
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
    const acc = await initAuth(cfg);
    if (acc) return startLive(acc);
  } catch (e) {
    console.error(e);
    toast("Sign-in setup problem: " + (e.errorCode || e.message));
  }
  showWelcome();
}

boot();
