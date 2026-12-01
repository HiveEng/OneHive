import { initAuth, signIn, signOut, isConfigured } from "./auth.js";
import { refreshAll } from "./collect.js";
import * as store from "./store.js";
import { SOURCES, KIND_LABELS, matchesQuery, personKey } from "./model.js";
import { demoSnapshot } from "./demo.js";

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
};

const VIEWS = [
  ["all", "Everything"],
  ["in", "Shared with me"],
  ["out", "Shared by me"],
  ["email", "From email"],
  ["teams", "From Teams"],
  ["pinned", "Pinned"],
  ["open", "Open links"],
  ["gone", "Gone missing"],
];

const ICON = {
  pin: '<svg viewBox="0 0 24 24"><path d="M12 3l2.6 5.5 6 .8-4.4 4.2 1.1 6L12 16.6 6.7 19.5l1.1-6L3.4 9.3l6-.8z" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/></svg>',
  pinOn: '<svg viewBox="0 0 24 24"><path d="M12 3l2.6 5.5 6 .8-4.4 4.2 1.1 6L12 16.6 6.7 19.5l1.1-6L3.4 9.3l6-.8z" fill="currentColor"/></svg>',
  note: '<svg viewBox="0 0 24 24"><path d="M4 20h4L19 9l-4-4L4 16z M14 6l4 4" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/></svg>',
  copy: '<svg viewBox="0 0 24 24"><rect x="8" y="8" width="12" height="12" rx="2" fill="none" stroke="currentColor" stroke-width="1.8"/><path d="M16 8V5a1 1 0 0 0-1-1H5a1 1 0 0 0-1 1v10a1 1 0 0 0 1 1h3" fill="none" stroke="currentColor" stroke-width="1.8"/></svg>',
  hide: '<svg viewBox="0 0 24 24"><path d="M6 6l12 12M18 6L6 18" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>',
  mail: '<svg viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="14" rx="2" fill="none" stroke="currentColor" stroke-width="1.8"/><path d="M3 7l9 6 9-6" fill="none" stroke="currentColor" stroke-width="1.8"/></svg>',
  chat: '<svg viewBox="0 0 24 24"><path d="M4 5h16v11H9l-5 4z" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/></svg>',
  share: '<svg viewBox="0 0 24 24"><circle cx="6" cy="12" r="2.5" fill="none" stroke="currentColor" stroke-width="1.8"/><circle cx="18" cy="6" r="2.5" fill="none" stroke="currentColor" stroke-width="1.8"/><circle cx="18" cy="18" r="2.5" fill="none" stroke="currentColor" stroke-width="1.8"/><path d="M8.2 11l7.6-3.8M8.2 13l7.6 3.8" stroke="currentColor" stroke-width="1.8"/></svg>',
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
function renderAccount() {
  const el = $("account");
  if (!S.mode) { el.innerHTML = ""; return; }
  const me = S.snapshot && S.snapshot.me;
  const name = S.mode === "demo" ? "Demo mode" : (S.account && (S.account.name || S.account.username)) || (me && me.name) || "";
  const sub = S.mode === "demo" ? "sample data" : (S.account && S.account.username) || "";
  el.innerHTML = `<div class="who">${esc(name)}<small>${esc(sub)}</small></div>
    <button class="btn dark" id="signOutBtn">${S.mode === "demo" ? "Exit demo" : "Sign out"}</button>`;
  $("signOutBtn").onclick = async () => {
    if (S.mode === "demo") { location.href = location.pathname; return; }
    await signOut();
  };
}

function renderTiles() {
  const recs = (S.snapshot && S.snapshot.records) || [];
  const live = recs.filter((r) => !r.gone && !S.user.dismissed[r.key]);
  const week = Date.now() - 7 * 864e5;
  const tiles = [
    ["in", live.filter((r) => inView(r, "in")).length, "Shared with me"],
    ["out", live.filter((r) => inView(r, "out")).length, "Shared by me"],
    ["new", live.filter((r) => r.date && new Date(r.date) >= week && r.direction !== "out").length, "New to you this week"],
    ["open", live.filter(isRisky).length, "Open links (anyone / org-wide)", "risk"],
    ["gone", recs.filter((r) => r.gone && !S.user.dismissed[r.key]).length, "Gone missing"],
  ];
  $("tiles").innerHTML = tiles.map(([v, n, l, cls]) =>
    `<button class="tile ${cls || ""}" data-view="${v}"><div class="n">${n}</div><div class="l">${esc(l)}</div></button>`).join("");
}

function renderTabs() {
  const recs = (S.snapshot && S.snapshot.records) || [];
  $("tabs").innerHTML = VIEWS.map(([v, label]) => {
    const c = recs.filter((r) => inView(r, v)).length;
    return `<button class="tab" role="tab" data-view="${v}" aria-selected="${S.view === v}">${esc(label)}<span class="c">${c}</span></button>`;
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
  const dir = r.direction === "out" ? `<span class="dir out">↗ You shared${who ? " with " + esc(who) : ""}</span>`
    : r.direction === "both" ? `<span class="dir both">⇄ Shared both ways${who ? " · " + esc(who) : ""}</span>`
    : `<span class="dir in">↘ ${who ? "From " + esc(who) : "Shared with you"}</span>`;
  const chips = [
    ...(r.gone ? [`<span class="chip gone">No longer accessible · noticed ${esc(rel(r.goneSince))}</span>`] : []),
    ...r.sources.map((s) => `<span class="chip src">${esc(s)}</span>`),
    ...(r.access || []).map((a) => `<span class="chip ${a.risk === "high" ? "risk-high" : a.risk === "medium" ? "risk-medium" : ""}">${esc(a.label)}${a.inherited ? " · inherited" : ""}</span>`),
  ].join("");
  const ctxs = (r.contexts || []).slice(0, 2).map((c) =>
    `<div>${c.type === "chat" ? ICON.chat : c.type === "email" ? ICON.mail : ICON.share}<a href="${esc(safeUrl(c.url))}" target="_blank" rel="noopener">${esc(c.type === "chat" ? "Chat: " : c.type === "email" ? "Email: " : "")}${esc(c.title)}</a>${c.who ? ` <span>· ${esc(c.who)}</span>` : ""} <span>· ${esc(rel(c.date))}</span></div>`).join("")
    + ((r.contexts || []).length > 2 ? `<div>+${r.contexts.length - 2} more mentions</div>` : "");
  const editing = S.editing === r.key;
  return `<article class="row ${r.gone ? "is-gone" : ""}" data-key="${esc(r.key)}">
    <div class="ficon" style="background:var(--k-${r.kind})" title="${esc(KIND_LABELS[r.kind] || "")}">${KIND_LETTER[r.kind] || "•"}</div>
    <div class="body">
      <a class="name" href="${esc(safeUrl(r.url))}" target="_blank" rel="noopener">${esc(r.name)}</a>
      <div class="meta">${dir}<span>· ${esc(rel(r.date))}</span>${r.location ? `<span>· ${esc(r.location)}</span>` : ""}</div>
      <div class="chips">${chips}</div>
      ${ctxs ? `<div class="ctx">${ctxs}</div>` : ""}
      ${note && !editing ? `<div class="note-view">${esc(note)}</div>` : ""}
      ${editing ? `<div class="note-edit"><textarea data-note-input placeholder="Add a private note (only stored in this browser)">${esc(note || "")}</textarea><button class="btn primary" data-act="save-note">Save</button></div>` : ""}
    </div>
    <div class="actions">
      <button class="icon-btn ${pinned ? "on" : ""}" data-act="pin" title="${pinned ? "Unpin" : "Pin to top"}">${pinned ? ICON.pinOn : ICON.pin}</button>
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
  $("count").textContent = `${list.length.toLocaleString()} ${list.length === 1 ? "item" : "items"}${S.q ? ` matching “${S.q}”` : ""}`;
  if (!list.length) {
    const msg = S.view === "gone" ? "Nothing has gone missing. When someone stops sharing a file with you, it shows up here instead of silently vanishing."
      : S.view === "open" ? "No anyone-with-the-link or org-wide links on files you've shared. Nice."
      : S.view === "pinned" ? "Pin files with the ☆ button to keep them here."
      : "No files match. Try clearing filters or a different search.";
    $("list").innerHTML = `<div class="empty"><div class="big">⬡</div>${esc(msg)}</div>`;
    $("more").innerHTML = ""; return;
  }
  let html = ""; let current = null; const groups = new Map();
  if (S.group !== "none") for (const r of list) { const g = groupLabel(r); groups.set(g, (groups.get(g) || 0) + 1); }
  // Cluster rows by group, keeping groups in order of first appearance
  let ordered = shown;
  if (S.group !== "none") {
    const order = [...groups.keys()];
    ordered = [...shown].sort((a, b) => order.indexOf(groupLabel(a)) - order.indexOf(groupLabel(b)));
  }
  for (const r of ordered) {
    if (S.group !== "none") {
      const g = groupLabel(r);
      if (g !== current) { current = g; html += `<div class="group-h">${esc(g)}<span class="gc">${groups.get(g)}</span></div>`; }
    }
    html += rowHtml(r);
  }
  $("list").innerHTML = html;
  $("more").innerHTML = list.length > S.limit ? `<button class="btn" id="moreBtn">Show ${Math.min(200, list.length - S.limit)} more</button>` : "";
  if ($("moreBtn")) $("moreBtn").onclick = () => { S.limit += 200; renderList(); };
}

function renderStatus() {
  const snap = S.snapshot;
  $("refreshedAt").innerHTML = snap
    ? `Updated ${esc(rel(snap.refreshedAt))}${snap.demo ? '<span class="demo-pill">Sample data</span>' : ""}`
    : "Not loaded yet";
  const w = (snap && snap.warnings) || [];
  const box = $("warnings");
  box.hidden = !w.length;
  if (w.length) {
    box.querySelector("summary").textContent = `${w.length} source${w.length > 1 ? "s" : ""} couldn't be fully read. Results may be incomplete.`;
    box.querySelector("ul").innerHTML = w.map((x) => `<li>${esc(x)}</li>`).join("");
  }
}

function renderAll() {
  renderAccount(); renderStatus(); renderTiles(); renderTabs(); renderFilterOptions(); renderList();
}

// ---------- welcome ----------
function showWelcome() {
  $("workspace").hidden = true; $("searchWrap").hidden = true;
  const configured = isConfigured(cfg);
  $("welcome").hidden = false;
  $("welcome").innerHTML = `
    <img class="hero-logo" src="assets/hive-logo.png" alt="Hive Engineering">
    <h1>${esc(cfg.appName)}</h1>
    <p>${esc(cfg.tagline)}</p>
    <div class="cta">
      ${configured ? `<button class="btn primary" id="signInBtn">Sign in with Microsoft</button>` : ""}
      <button class="btn" id="demoBtn">Try it with sample data</button>
    </div>
    ${configured ? "" : `<div class="setup-box"><b>One step left:</b> register the app in Microsoft Entra and paste the
      <code>clientId</code> and <code>tenantId</code> into <code>config.js</code>. README.md walks through it (about 5 minutes).</div>`}
    <div class="feature-grid">
      <div class="feature"><b>Shared with you</b>Files from OneDrive and SharePoint shared with you, plus links and attachments people sent in Outlook and Teams.</div>
      <div class="feature"><b>Shared by you</b>Everything you've shared from your OneDrive and who can open it. Anyone-with-the-link shares are flagged.</div>
      <div class="feature"><b>Gone missing</b>When someone stops sharing a file, it shows up here instead of disappearing without a trace.</div>
      <div class="feature"><b>Private & read-only</b>Runs in your browser with your own sign-in. It reads, never changes, and stores nothing outside this browser.</div>
    </div>`;
  if ($("signInBtn")) $("signInBtn").onclick = async () => {
    try { const acc = await signIn(); if (acc) await startLive(acc); }
    catch (e) { toast("Sign-in failed: " + (e.errorCode || e.message)); }
  };
  $("demoBtn").onclick = () => { location.search = "?demo"; };
}

// ---------- start ----------
async function enterWorkspace() {
  $("welcome").hidden = true; $("workspace").hidden = false; $("searchWrap").hidden = false;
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
  S.busy = true; $("refreshBtn").disabled = true; $("refreshBtn").textContent = "Refreshing…";
  const prog = $("progress"); prog.hidden = false; prog.innerHTML = "";
  try {
    S.snapshot = await refreshAll(cfg, S.accountId, (status) => {
      prog.innerHTML = Object.entries(status).map(([k, v]) =>
        `<div class="lane ${v === "Done" ? "done" : ""}"><span class="spin"></span><b>${esc(LANE_NAMES[k] || k)}</b><span>${esc(v)}</span></div>`).join("");
    });
    renderAll();
    toast(`Found ${S.snapshot.records.filter((r) => !r.gone).length.toLocaleString()} shared files`);
  } catch (e) {
    toast("Refresh failed: " + (e.message || e));
    console.error(e);
  } finally {
    S.busy = false; $("refreshBtn").disabled = false; $("refreshBtn").textContent = "Refresh";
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
    S.limit = 200; renderTabs(); renderList();
  };
  $("tabs").addEventListener("click", (e) => { const b = e.target.closest("[data-view]"); if (b) setView(b.dataset.view); });
  $("tiles").addEventListener("click", (e) => { const b = e.target.closest("[data-view]"); if (b) setView(b.dataset.view); });
  const bind = (id, key, persist) => $(id).addEventListener("change", (e) => {
    S[key] = e.target.value; S.limit = 200; renderList();
    if (persist) store.set(store.ns(S.accountId, "prefs"), { group: S.group, sort: S.sort });
  });
  bind("fPerson", "person"); bind("fKind", "kind"); bind("fRange", "range"); bind("fGroup", "group", true); bind("fSort", "sort", true);
  $("clearFilters").onclick = () => {
    Object.assign(S, { person: "", kind: "", range: "", q: "" });
    $("q").value = ""; $("fRange").value = ""; renderFilterOptions(); renderList();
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
  $("appName").textContent = cfg.appName;
  $("tagline").textContent = cfg.tagline || "";
  wire();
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
