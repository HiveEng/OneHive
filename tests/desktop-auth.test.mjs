// Desktop sign-in (PKCE + loopback) against a fake Microsoft, plus the desktop bridge in Node.
import assert from "node:assert";
import { DesktopAuth, GRAPH_SCOPES } from "../web/js/desktop-auth.js";

const TENANT = "2cc319ea-c91f-4964-92a2-807a20ffe7b6";
const b64 = (o) => Buffer.from(JSON.stringify(o)).toString("base64url");
const idToken = (claims) => `${b64({ alg: "none" })}.${b64(claims)}.sig`;
const mem = () => { const m = new Map(); return { getItem: (k) => (m.has(k) ? m.get(k) : null), setItem: (k, v) => m.set(k, String(v)), removeItem: (k) => m.delete(k) }; };

function fakeIO({ tid = TENANT, refreshFails = null } = {}) {
  const calls = { opened: [], posts: [] };
  let state = "";
  let now = 1_000_000;
  const io = {
    store: mem(),
    now: () => now,
    advance: (ms) => (now += ms),
    listen: async () => 51234,
    wait: async () => { await new Promise((r) => setTimeout(r, 5)); return `code=abc123&state=${state}`; },
    openUrl: async (u) => { calls.opened.push(u); state = new URL(u).searchParams.get("state"); },
    postForm: async (url, body) => {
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

// 1) Interactive sign-in: PKCE + loopback redirect + correct scopes
{
  const { io, calls } = fakeIO();
  const a = new DesktopAuth({ clientId: "client-1", tenantId: TENANT }, io);
  assert.equal(a.account(), null);
  const acc = await a.signIn();
  assert.deepEqual(acc, { homeAccountId: `user-oid.${TENANT}`, name: "Sean Test", username: "sean@hiveeng.ca" });
  const auth = new URL(calls.opened[0]);
  assert.equal(auth.searchParams.get("redirect_uri"), "http://localhost:51234");
  assert.equal(auth.searchParams.get("code_challenge_method"), "S256");
  assert.ok(auth.searchParams.get("scope").includes("offline_access"));
  assert.ok(auth.searchParams.get("scope").includes("https://graph.microsoft.com/Files.Read.All"));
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
  assert.equal(b.account().username, "sean@hiveeng.ca");
  assert.equal(await b.getToken(), "AT-3");
  assert.equal(calls.opened.length, 1);
  b.signOut(); assert.equal(b.account(), null);
}

// 4) Revoked refresh token -> falls back to browser sign-in
{
  const { io, calls } = fakeIO({ refreshFails: "invalid_grant" });
  io.store.setItem(`onehive.ms.${TENANT}.c`, JSON.stringify({ id: "x", name: "S", email: "s@x", refreshToken: "old" }));
  const a = new DesktopAuth({ clientId: "c", tenantId: TENANT }, io);
  const t = await a.getToken();
  assert.equal(calls.opened.length, 1, "opened the browser once");
  assert.ok(t.startsWith("AT-"));
}

// 5) Account from another organization is refused
{
  const { io } = fakeIO({ tid: "11111111-1111-1111-1111-111111111111" });
  const a = new DesktopAuth({ clientId: "c", tenantId: TENANT }, io);
  await assert.rejects(a.signIn(), /work account/);
  assert.equal(a.account(), null);
}

// 6) The desktop bridge stays inert outside the desktop app
{
  const d = await import("../web/js/desktop.js");
  assert.equal(d.isDesktop, false);
  assert.match(await d.checkForUpdates({ manual: true }), /desktop app/);
}

console.log("ALL DESKTOP AUTH TESTS PASSED");
