// Microsoft 365 sign-in for the desktop app: authorization code + PKCE with a loopback redirect,
// the same approach HDS uses. The system browser does the sign-in (passwords, MFA and passkeys
// never pass through OneHive); a one-shot listener on 127.0.0.1 catches the answer.
// Everything that touches the OS is injected (AuthIO), so this runs in tests too.
import type { Account } from "./types";

export const BASE_SCOPES = "openid profile email offline_access";
export const GRAPH_SCOPES = ["User.Read", "Files.Read.All", "Sites.Read.All", "Mail.Read", "Chat.Read"]
  .map((s) => `https://graph.microsoft.com/${s}`).join(" ");

export interface AuthIO {
  /** Start a one-shot web server on 127.0.0.1 and return its port. */
  listen(): Promise<number>;
  /** Wait for the browser redirect and return its query string ("code=…&state=…"). */
  wait(timeoutSecs: number): Promise<string>;
  openUrl(url: string): Promise<void>;
  /** POST application/x-www-form-urlencoded and return the response text. */
  postForm(url: string, body: string): Promise<string>;
  store: Pick<Storage, "getItem" | "setItem" | "removeItem">;
  now?: () => number;
  random?: (n: number) => Uint8Array;
}

interface Saved { id: string; name: string; email: string; refreshToken: string }
type AuthError = Error & { code?: string; description?: string };

const b64url = (b: Uint8Array) => btoa(String.fromCharCode(...b)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");

export function decodeJwt(t: string): Record<string, unknown> {
  const p = String(t || "").split(".")[1] || "";
  const bin = atob(p.replace(/-/g, "+").replace(/_/g, "/") + "===".slice((p.length + 3) % 4));
  return JSON.parse(new TextDecoder().decode(Uint8Array.from(bin, (c) => c.charCodeAt(0))));
}

export class DesktopAuth {
  private key: string;
  private access: { token: string; exp: number } | null = null; // memory only
  private pending: Promise<string> | null = null;

  constructor(readonly cfg: { clientId: string; tenantId: string }, private io: AuthIO) {
    this.key = `onehive.ms.${cfg.tenantId}.${cfg.clientId}`;
  }
  private get base() { return `https://login.microsoftonline.com/${encodeURIComponent(this.cfg.tenantId)}/oauth2/v2.0`; }
  private now() { return (this.io.now ?? Date.now)(); }
  private rand(n: number) { return this.io.random ? this.io.random(n) : crypto.getRandomValues(new Uint8Array(n)); }
  private load(): Saved | null {
    try { return JSON.parse(this.io.store.getItem(this.key) ?? "null"); } catch { return null; }
  }

  /** The signed-in account, or null. */
  account(): Account | null {
    const s = this.load();
    return s ? { homeAccountId: s.id, name: s.name, username: s.email } : null;
  }

  signOut(): void { this.io.store.removeItem(this.key); this.access = null; }

  /** Turn a token response into a saved session (refresh token + profile) and a cached access token. */
  private accept(text: string, oldRefresh?: string): Saved {
    let j: Record<string, string>;
    try { j = JSON.parse(text); } catch { throw new Error("Microsoft sign-in sent an unexpected answer"); }
    if (j.error) {
      throw Object.assign(new Error(`Microsoft sign-in failed: ${(j.error_description || j.error).split("\r\n")[0]}`),
        { code: j.error, description: j.error_description || "" });
    }
    const prev = this.load();
    let profile = prev ? { id: prev.id, name: prev.name, email: prev.email } : null;
    if (j.id_token) {
      const c = decodeJwt(j.id_token);
      if (/^[0-9a-f-]{36}$/i.test(this.cfg.tenantId) && c.tid && String(c.tid).toLowerCase() !== this.cfg.tenantId.toLowerCase()) {
        throw new Error("Sign in with your Hive Engineering work account (that account belongs to another organization)");
      }
      const email = String(c.preferred_username || c.email || c.upn || "").toLowerCase();
      profile = { id: `${c.oid || email}.${c.tid || ""}`, name: String(c.name || email), email };
    }
    if (!profile) throw new Error("Microsoft sign-in did not say who you are; sign in again");
    const saved: Saved = { ...profile, refreshToken: j.refresh_token || oldRefresh || "" };
    this.io.store.setItem(this.key, JSON.stringify(saved));
    if (j.access_token) this.access = { token: j.access_token, exp: this.now() + Number(j.expires_in || 3600) * 1000 };
    return saved;
  }

  /** Open the system browser, sign in, and return the account. */
  async signIn(): Promise<Account | null> {
    const scope = `${BASE_SCOPES} ${GRAPH_SCOPES}`;
    const verifier = b64url(this.rand(32));
    const challenge = b64url(new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier))));
    const state = b64url(this.rand(16));
    const port = await this.io.listen();
    const redirect = `http://localhost:${port}`;
    const q = new URLSearchParams({
      client_id: this.cfg.clientId, response_type: "code", redirect_uri: redirect, response_mode: "query",
      scope, code_challenge: challenge, code_challenge_method: "S256", state, prompt: "select_account",
    });
    const back = this.io.wait(300);
    await this.io.openUrl(`${this.base}/authorize?${q}`);
    const r = new URLSearchParams(await back);
    if (r.get("error")) {
      throw new Error(r.get("error") === "access_denied" ? "Sign-in was cancelled" : `Microsoft sign-in failed: ${r.get("error_description") || r.get("error")}`);
    }
    if (r.get("state") !== state) throw new Error("Sign-in answer did not match the request; try again");
    const body = new URLSearchParams({
      client_id: this.cfg.clientId, grant_type: "authorization_code", code: r.get("code") || "",
      redirect_uri: redirect, code_verifier: verifier, scope,
    });
    this.accept(await this.io.postForm(`${this.base}/token`, body.toString()));
    return this.account();
  }

  /** A Microsoft Graph access token: cached, refreshed silently, or (when needed) a fresh browser sign-in. */
  getToken(): Promise<string> {
    if (this.access && this.access.exp - 5 * 60_000 > this.now()) return Promise.resolve(this.access.token);
    if (this.pending) return this.pending;
    const run = async (): Promise<string> => {
      const s = this.load();
      if (s?.refreshToken) {
        try {
          const body = new URLSearchParams({
            client_id: this.cfg.clientId, grant_type: "refresh_token", refresh_token: s.refreshToken,
            scope: `${BASE_SCOPES} ${GRAPH_SCOPES}`,
          });
          this.accept(await this.io.postForm(`${this.base}/token`, body.toString()), s.refreshToken);
          if (this.access) return this.access.token;
        } catch (err) {
          const e = err as AuthError;
          const code = e.code || "";
          if (/AADSTS65001|AADSTS90094|AADSTS90008/.test(e.description || "")) {
            throw new Error("OneHive needs permission to read your files. Ask your Microsoft 365 admin to grant consent for OneHive.");
          }
          if (!code) throw e; // offline or similar: don't pop up a browser window
          if (!/invalid_grant|interaction_required|consent_required|login_required/.test(code)) throw e;
          /* expired or revoked: sign in again below */
        }
      }
      await this.signIn();
      if (!this.access) throw new Error("Microsoft did not grant access to your files");
      return this.access.token;
    };
    this.pending = run().finally(() => { this.pending = null; });
    return this.pending;
  }
}
