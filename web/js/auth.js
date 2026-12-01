// Microsoft sign-in.
//  - Desktop app (Tauri): system browser + loopback redirect, like HDS (see desktop-auth.js).
//  - Web/dev version in a browser: MSAL.js (loaded globally as `msal` from vendor/).
import { isDesktop, authIO } from "./desktop.js";
import { DesktopAuth } from "./desktop-auth.js";

export const SCOPES = [
  "User.Read",
  "Files.Read.All",
  "Sites.Read.All",
  "Mail.Read",
  "Chat.Read",
];

let pca = null;
let desk = null;

export function isConfigured(cfg) {
  return cfg.clientId && !cfg.clientId.startsWith("PASTE") &&
         cfg.tenantId && !cfg.tenantId.startsWith("PASTE");
}

export async function initAuth(cfg) {
  if (isDesktop) {
    desk = new DesktopAuth(cfg, authIO);
    return desk.account();
  }
  pca = new msal.PublicClientApplication({
    auth: {
      clientId: cfg.clientId,
      authority: `https://login.microsoftonline.com/${cfg.tenantId}`,
      redirectUri: location.origin + cfg.redirectPath,
      postLogoutRedirectUri: location.origin + location.pathname,
    },
    cache: { cacheLocation: "localStorage" },
  });
  await pca.initialize();
  const result = await pca.handleRedirectPromise().catch(() => null);
  if (result && result.account) pca.setActiveAccount(result.account);
  const account = pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
  if (account) pca.setActiveAccount(account);
  return account;
}

export async function signIn() {
  if (desk) return desk.signIn();
  try {
    const r = await pca.loginPopup({ scopes: SCOPES, prompt: "select_account" });
    pca.setActiveAccount(r.account);
    return r.account;
  } catch (e) {
    // Popup blocked or closed: fall back to a full-page redirect.
    if (/popup_window_error|empty_window_error|popup/i.test(String(e && (e.errorCode || e.message)))) {
      await pca.loginRedirect({ scopes: SCOPES, prompt: "select_account" });
      return null;
    }
    throw e;
  }
}

export async function signOut() {
  if (desk) { desk.signOut(); location.reload(); return; }
  const account = pca.getActiveAccount();
  await pca.logoutPopup({ account }).catch(() => pca.logoutRedirect({ account }));
}

export async function getToken() {
  if (desk) return desk.getToken();
  const account = pca.getActiveAccount();
  if (!account) throw new Error("Not signed in");
  try {
    const r = await pca.acquireTokenSilent({ scopes: SCOPES, account });
    return r.accessToken;
  } catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError || /interaction_required|consent_required|login_required/i.test(e.errorCode || "")) {
      const r = await pca.acquireTokenPopup({ scopes: SCOPES, account });
      return r.accessToken;
    }
    throw e;
  }
}
