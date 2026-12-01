// Desktop (Tauri) integration: detection, opening links in the right app, and auto-updates.
// When the UI runs in a plain browser (npm run dev), none of this does anything.
import type { Update } from "@tauri-apps/plugin-updater";
import { icon } from "./icons";
import type { AuthIO } from "./desktop-auth";

export const isDesktop = typeof window !== "undefined" && "__TAURI_INTERNALS__" in window;

export async function invoke<T>(cmd: string, args?: Record<string, unknown>): Promise<T> {
  const { invoke } = await import("@tauri-apps/api/core");
  return invoke<T>(cmd, args);
}

export async function openUrl(url: string): Promise<void> {
  const { openUrl } = await import("@tauri-apps/plugin-opener");
  return openUrl(url);
}

export async function appVersion(): Promise<string> {
  if (!isDesktop) return "";
  const { getVersion } = await import("@tauri-apps/api/app");
  return getVersion();
}

/** I/O for DesktopAuth, backed by the Rust commands in src-tauri/src/lib.rs. */
export const authIO: AuthIO = {
  listen: () => invoke<number>("oauth_listen"),
  wait: (timeoutSecs) => invoke<string>("oauth_wait", { timeoutSecs }),
  openUrl,
  postForm: (url, body) => invoke<string>("http_post_form", { url, body }),
  store: typeof localStorage !== "undefined" ? localStorage : { getItem: () => null, setItem: () => {}, removeItem: () => {} },
};

/** In the desktop app, web links open in the default browser / Office instead of inside OneHive. */
export function routeLinks(): void {
  if (!isDesktop) return;
  document.addEventListener("click", (e) => {
    const a = (e.target as Element | null)?.closest?.("a[href]");
    if (!a) return;
    const href = a.getAttribute("href") || "";
    if (!/^(https?:|mailto:)/i.test(href)) return;
    e.preventDefault();
    openUrl(href).catch(() => {});
  });
}

// ---------- Updates ----------
const esc = (s: unknown) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]!);
let pendingUpdate: Update | null = null;
let installing = false;
const listeners = new Set<(u: Update | null) => void>();
export function onUpdateState(fn: (u: Update | null) => void): void { listeners.add(fn); }
const emit = () => listeners.forEach((fn) => fn(pendingUpdate));

/**
 * Ask GitHub for a newer signed build. When there is one, show the "Update available" dialog
 * (unless `quiet`, e.g. a background re-check after the user chose "Later").
 * Returns a short status message for manual checks.
 */
export async function checkForUpdates({ manual = false, quiet = false } = {}): Promise<string> {
  if (!isDesktop) return "Updates are handled by the installed desktop app.";
  try {
    const { check } = await import("@tauri-apps/plugin-updater");
    const update = await check();
    if (!update) {
      pendingUpdate = null; emit();
      return manual ? `OneHive ${await appVersion()} is up to date.` : "";
    }
    pendingUpdate = update; emit();
    if (!quiet || manual) showUpdateDialog(update);
    return `OneHive ${update.version} is available.`;
  } catch (e) {
    return manual ? `Couldn't check for updates: ${e instanceof Error ? e.message : e}` : "";
  }
}

export function showPendingUpdate(): void { if (pendingUpdate) showUpdateDialog(pendingUpdate); }

function showUpdateDialog(update: Update): void {
  if (installing || document.querySelector(".modal-back.update")) return;
  const back = document.createElement("div");
  back.className = "modal-back update";
  const notes = update.body && !/^Built from [0-9a-f]{7}$/i.test(update.body.trim()) ? `<div class="notes">${esc(update.body)}</div>` : "";
  back.innerHTML = `<div class="modal" role="dialog" aria-modal="true" aria-labelledby="updTitle">
    <div class="modal-head"><span class="modal-icon">${icon("sparkles", 20)}</span>
      <div><h2 id="updTitle">An update is available</h2>
      <p class="muted">OneHive ${esc(update.version)} is ready (you have ${esc(update.currentVersion)}).</p></div></div>
    ${notes}
    <p class="muted small">Updating takes a few seconds. OneHive restarts when it's done, and your pins and notes are kept.</p>
    <div class="bar" hidden><i></i></div><div class="bar-label muted small" hidden></div>
    <div class="modal-buttons"><button type="button" data-act="later">Later</button>
      <button type="button" class="primary" data-act="now">${icon("download", 15)} Update now</button></div>
  </div>`;
  document.body.append(back);
  const close = () => back.remove();
  const later = back.querySelector<HTMLButtonElement>('[data-act="later"]')!;
  const now = back.querySelector<HTMLButtonElement>('[data-act="now"]')!;
  later.onclick = close;
  back.addEventListener("keydown", (e) => { if (e.key === "Escape" && !installing) close(); });
  now.onclick = () => install(update, back);
  now.focus();
}

async function install(update: Update, back: HTMLElement): Promise<void> {
  installing = true;
  const bar = back.querySelector<HTMLElement>(".bar")!;
  const fill = bar.querySelector<HTMLElement>("i")!;
  const label = back.querySelector<HTMLElement>(".bar-label")!;
  const buttons = back.querySelectorAll<HTMLButtonElement>("button");
  bar.hidden = false; label.hidden = false;
  buttons.forEach((b) => (b.disabled = true));
  let total = 0, got = 0;
  try {
    await update.downloadAndInstall((ev) => {
      if (ev.event === "Started") { total = ev.data.contentLength || 0; label.textContent = "Downloading…"; }
      else if (ev.event === "Progress") {
        got += ev.data.chunkLength;
        fill.style.width = `${total ? Math.min(100, (got / total) * 100) : 50}%`;
        label.textContent = total ? `${(got / 1048576).toFixed(1)} of ${(total / 1048576).toFixed(1)} MB` : "Downloading…";
      } else if (ev.event === "Finished") { fill.style.width = "100%"; label.textContent = "Installing…"; }
    });
    label.textContent = "Restarting…";
    const { relaunch } = await import("@tauri-apps/plugin-process");
    await relaunch();
  } catch (e) {
    installing = false;
    label.textContent = `The update didn't install: ${e instanceof Error ? e.message : e}`;
    buttons.forEach((b) => (b.disabled = false));
  }
}

/** Check shortly after start-up, then every few hours while OneHive stays open. */
export function startUpdateChecks(): void {
  if (!isDesktop) return;
  setTimeout(() => void checkForUpdates(), 4000);
  setInterval(() => void checkForUpdates({ quiet: true }), 4 * 60 * 60 * 1000);
}
