// Desktop sign-in (PKCE + loopback) against a fake Microsoft, plus the desktop bridge in Node.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DesktopAuth, GRAPH_SCOPES, type AuthIO } from "../src/desktop-auth";

const TENANT = "2cc319ea-c91f-4964-92a2-807a20ffe7b6";
const b64 = (o: unknown) => Buffer.from(JSON.stringify(o)).toString("base64url");
const idToken = (claims: Record<string, unknown>) => `${b64({ alg: "none" })}.${b64(claims)}.sig`;
const mem = () => { const m = new Map<string, string>(); return { getItem: (k: string) => m.get(k) ?? null, setItem: (k: string, v: string) => void m.set(k, String(v)), removeItem: (k: string) => void m.delete(k) }; };

function fakeIO({ tid = TENANT, refreshFails = null as string | null } = {}) {
  const calls = { opened: [] as string[], posts: [] as Record<string, string>[] };
  let state = "";
  let now = 1_000_000;
  const io: AuthIO & { advance: (ms: number) => number; store: ReturnType<typeof mem> } = {
    store: mem(),
    now: () => now,
    advance: (ms: number) => (now += ms),
    listen: async () => 51234,
    wait: async (_secs: number) => { await new Promise((r) => setTimeout(r, 5)); return `code=abc123&state=${state}`; },
    openUrl: async (u: string) => { calls.opened.push(u); state = new URL(u).searchParams.get("state") ?? ""; },
    postForm: async (url: string, body: string) => {
      const p = new URLSearchParams(body); calls.posts.push(Object.fromEntries(p));
      assert.ok(url.startsWith(`https://login.microsoftonline.com/${TENANT}/oauth2/v2.0/token`));
      if (p.get("grant_type") === "refresh_token" && refreshFails) return JSON.stringify({ error: refreshFails, error_description: "AADSTS70008: expired" });
      return JSON.stringify({
        access_token: `AT-${calls.posts.length}`, expires_in: 3600, refresh_token: `RT-${calls.posts.length}`,
        id_token: idToken({ tid, oid: "user-oid", name: "Sean Test", preferred_username: "Sean@HiveEng.ca" }),
      });
    },
  };
  return { io, calls };
}

test("browser sign-in with PKCE + loopback redirect, then silent refresh and restore after restart", async () => {
  const { io, calls } = fakeIO();
  const a = new DesktopAuth({ clientId: "client-1", tenantId: TENANT }, io);
  assert.equal(a.account(), null);
  const acc = await a.signIn();
  assert.deepEqual(acc, { homeAccountId: `user-oid.${TENANT}`, name: "Sean Test", username: "sean@hiveeng.ca" });
  const auth = new URL(calls.opened[0]);
  assert.equal(auth.searchParams.get("redirect_uri"), "http://localhost:51234");
  assert.equal(auth.searchParams.get("code_challenge_method"), "S256");
  assert.ok((auth.searchParams.get("scope") ?? "").includes("offline_access"));
  assert.ok((auth.searchParams.get("scope") ?? "").includes("https://graph.microsoft.com/Files.Read.All"));
  assert.equal(calls.posts[0].grant_type, "authorization_code");
  assert.equal(calls.posts[0].redirect_uri, "http://localhost:51234");
  assert.ok(calls.posts[0].code_verifier.length >= 43);
  assert.equal(await a.getToken(), "AT-1", "uses cached access token");
  // 2) Expiry -> silent refresh, no browser
  io.advance(3600 * 1000);
  assert.equal(await a.getToken(), "AT-2");
  assert.equal(calls.opened.length, 1, "no new browser window on refresh");
  assert.equal(calls.posts[1].refresh_token, "RT-1");
  assert.equal(calls.posts[1].scope.split(" ").length, 4 + GRAPH_SCOPES.split(" ").length);
  // 3) A new instance (app restart) restores the account and refreshes silently
  const b = new DesktopAuth({ clientId: "client-1", tenantId: TENANT }, io);
  assert.equal(b.account()?.username, "sean@hiveeng.ca");
  assert.equal(await b.getToken(), "AT-3");
  assert.equal(calls.opened.length, 1);
  b.signOut(); assert.equal(b.account(), null);
});

test("a revoked session falls back to signing in again in the browser", async () => {
  const { io, calls } = fakeIO({ refreshFails: "invalid_grant" });
  io.store.setItem(`onehive.ms.${TENANT}.c`, JSON.stringify({ id: "x", name: "S", email: "s@x", refreshToken: "old" }));
  const a = new DesktopAuth({ clientId: "c", tenantId: TENANT }, io);
  const t = await a.getToken();
  assert.equal(calls.opened.length, 1, "opened the browser once");
  assert.ok(t.startsWith("AT-"));
});

test("accounts from another organization are refused", async () => {
  const { io } = fakeIO({ tid: "11111111-1111-1111-1111-111111111111" });
  const a = new DesktopAuth({ clientId: "c", tenantId: TENANT }, io);
  await assert.rejects(a.signIn(), /work account/);
  assert.equal(a.account(), null);
});

test("the desktop bridge stays inert outside the desktop app", async () => {
  const d = await import("../src/desktop");
  assert.equal(d.isDesktop, false);
  assert.match(await d.checkForUpdates({ manual: true }), /desktop app/);
});
