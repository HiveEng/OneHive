// A full refresh against a fake Microsoft Graph: every collector, link matching, merging,
// the incremental OneDrive scan, and gone-missing detection.
import { test } from "node:test";
import assert from "node:assert/strict";
import { refreshAll } from "../src/collect";
import { setTokenProvider } from "../src/graph";
import type { Config } from "../src/config";

type Handler = (url: string, opts: RequestInit) => unknown;
const J = (o: unknown, status = 200) => ({ ok: status < 400, status, headers: new Headers(), json: async () => o }) as unknown as Response;

function decodeShare(url: string): string {
  const enc = url.split("/")[2].slice(2).replace(/_/g, "/").replace(/-/g, "+");
  return Buffer.from(enc, "base64").toString();
}

const graph: Handler = (u, opts) => {
  if (u.includes("/me?$select")) return { id: "ME", displayName: "Me Person", mail: "me@c.com", userPrincipalName: "me@c.com" };
  if (u.includes("/me/drive?$select")) return { id: "MYDRIVE", webUrl: "https://c-my.sharepoint.com/personal/me_c_com/Documents" };
  if (u.endsWith("/search/query")) {
    const body = JSON.parse(String(opts.body));
    assert.match(body.requests[0].query.queryString, /SharedWithUsersOWSUSER:"me@c.com"/);
    return { value: [{ hitsContainers: [{ moreResultsAvailable: false, hits: [
      { resource: { id: "S1", name: "Plan.docx", webUrl: "https://c.sharepoint.com/sites/Ops/Shared Documents/Plan.docx", parentReference: { driveId: "OPS" }, createdBy: { user: { displayName: "Ann", email: "ann@c.com" } }, lastModifiedDateTime: "2026-11-20T00:00:00Z",
        listItem: { fields: { sharedWithDetails: '{"i:0#.f|membership|me@c.com":{"DateTime":"/Date(1764000000000)/","LoginName":"i:0#.f|membership|bob@c.com"}}', siteTitle: "Operations" } } } },
      { resource: { id: "S2", name: "Budget.xlsx", webUrl: "https://c.sharepoint.com/sites/Fin/Shared Documents/Budget.xlsx", parentReference: { driveId: "FIN" }, createdBy: { user: { displayName: "Fay", email: "fay@c.com" } }, lastModifiedDateTime: "2026-11-21T00:00:00Z" } },
    ] }] }] };
  }
  if (u.includes("/insights/shared") || u.includes("/drive/sharedWithMe")) return [{ error: { code: "Gone", message: "retired" } }, 410];
  if (u.includes("/me/drive/root/delta")) {
    assert.match((opts.headers as Record<string, string>).Prefer, /hierarchicalsharing.*deltashowsharingchanges/);
    return { value: [
      { id: "R", root: {} },
      { id: "M1", name: "Mine.xlsx", webUrl: "https://c-my.sharepoint.com/personal/me_c_com/Documents/Mine.xlsx", file: {}, shared: { scope: "users", sharedDateTime: "2026-11-25T00:00:00Z" }, parentReference: { path: "/drive/root:/Clients" } },
      { id: "M2", name: "Private.docx", webUrl: "x", file: {} },
    ], "@odata.deltaLink": "https://graph.microsoft.com/v1.0/me/drive/root/delta?token=abc" };
  }
  if (u.endsWith("/$batch")) {
    const reqs: { id: string; url: string }[] = JSON.parse(String(opts.body)).requests;
    return { responses: reqs.map((r) => {
      if (r.url.includes("/permissions")) return { id: r.id, status: 200, body: { value: [{ roles: ["owner"] }, { roles: ["read"], link: { scope: "anonymous", type: "view" } }, { roles: ["write"], grantedToV2: { user: { displayName: "Carl" } } }] } };
      if (r.url.startsWith("/chats/")) return { id: r.id, status: 200, body: { value: [{ messageType: "message", createdDateTime: "2026-11-29T10:00:00Z", from: { user: { id: "U2", displayName: "Dana" } },
        attachments: [{ contentType: "reference", contentUrl: "https://c.sharepoint.com/sites/Ops/Shared Documents/Plan.docx", name: "Plan.docx" }], body: { content: "<p>see attached</p>" } }] } };
      if (r.url.startsWith("/shares/")) {
        const orig = decodeShare(r.url);
        if (orig.includes("Plan.docx")) return { id: r.id, status: 200, body: { id: "S1", name: "Plan.docx", webUrl: "https://c.sharepoint.com/sites/Ops/Shared Documents/Plan.docx", parentReference: { driveId: "OPS" } } };
        if (!orig.includes("/:b:/s/Eng/")) return { id: r.id, status: 404, body: {} };
        return { id: r.id, status: 200, body: { id: "S9", name: "Specs.pdf", webUrl: "https://c.sharepoint.com/sites/Eng/Shared Documents/Specs.pdf", parentReference: { driveId: "ENG" } } };
      }
      return { id: r.id, status: 404, body: {} };
    }) };
  }
  if (u.includes("/me/messages") && u.includes("hasAttachments")) return { value: [{ id: "E2", subject: "Invoice", from: { emailAddress: { name: "Vendor", address: "v@x.com" } }, receivedDateTime: "2026-11-28T00:00:00Z", webLink: "https://outlook/E2",
    attachments: [{ id: "a1", name: "Invoice.pdf", size: 120000, contentType: "application/pdf", isInline: false }, { id: "a2", name: "logo.png", size: 3000, contentType: "image/png", isInline: true },
      { id: "a3", name: "RE: Site visit", "@odata.type": "#microsoft.graph.itemAttachment", size: 50000, isInline: false }, { id: "a4", name: "Fw_ Minutes.msg", size: 90000, contentType: "application/octet-stream", isInline: false }] }] };
  if (u.includes("/me/messages")) return { value: [{ id: "E1", subject: "Specs", from: { emailAddress: { name: "Eve", address: "eve@c.com" } }, receivedDateTime: "2026-11-30T00:00:00Z", webLink: "https://outlook/E1",
    body: { content: '<a href="https://c.sharepoint.com/:b:/s/Eng/EabcdefghijklmnopqrstuvwXYZ">the specs</a>' } }] };
  if (u.includes("/me/chats")) return { value: [{ id: "C1", topic: null, webUrl: "https://teams/C1", lastMessagePreview: { createdDateTime: "2026-11-29T10:00:00Z" }, members: [{ userId: "ME", displayName: "Me" }, { userId: "U2", displayName: "Dana" }] }] };
  return [{ error: { code: "NotMocked", message: u } }, 404];
};

let handler: Handler = graph;
const messageQueries: string[] = [];
globalThis.fetch = (async (url: string | URL, opts: RequestInit = {}) => {
  const u = decodeURIComponent(String(url));
  // Real Outlook rule: when sorting by receivedDateTime, it must come first in the filter.
  if (u.includes("/me/messages")) {
    messageQueries.push(u);
    const f = /\$filter=([^&]*)/.exec(u)?.[1] || "";
    if (f && u.includes("$orderby=receivedDateTime") && !f.startsWith("receivedDateTime")) {
      return J({ error: { code: "InefficientFilter", message: "The restriction or sort order is too complex for this operation." } }, 400);
    }
  }
  // Real OneDrive rule: deltashowsharingchanges needs deltashowremovedasdeleted + deltatraversepermissiongaps.
  const prefer = String((opts.headers as Record<string, string> | undefined)?.Prefer ?? "");
  if (u.includes("/drive/root/delta") && prefer.includes("deltashowsharingchanges") && !(prefer.includes("deltashowremovedasdeleted") && prefer.includes("deltatraversepermissiongaps"))) {
    return J({ error: { code: "invalidRequest", message: "Must also prefer deltashowremovedasdeleted and deltatraversepermissiongaps when preferring deltashowsharingchanges for a user request." } }, 400);
  }
  const r = handler(u, opts);
  return Array.isArray(r) ? J(r[0], r[1] as number) : J(r);
}) as typeof fetch;
setTokenProvider(async () => "tok");

const cfg: Config = {
  appName: "OneHive", tagline: "", searchPlaceholder: "", clientId: "x", tenantId: "y",
  emailLookbackDays: 30, maxEmails: 100, includeEmailAttachments: true, scanTeamsChats: true, maxChats: 10, maxSharedByMePermissionChecks: 50, resolveLinksLimit: 50,
};

test("a full refresh finds, matches and merges files from every source", async () => {
  messageQueries.length = 0;
  const partials: number[] = [];
  const snap = await refreshAll(cfg, "acc1", undefined, (p) => { assert.equal(p.partial, true); partials.push(p.records.length); });
  assert.equal(partials.length, 4, "a partial result after each source except the last (5 sources)");
  assert.ok(partials.every((n, i) => i === 0 || n >= partials[i - 1]), "partial results only grow");
  assert.ok(!snap.partial);
  const by = (n: string) => snap.records.find((r) => r.name === n)!;
  assert.equal(snap.warnings.length, 0);
  assert.equal(snap.records.length, 5);
  assert.deepEqual([...by("Plan.docx").sources].sort(), ["Shared with me", "Teams chat"]);
  assert.ok(by("Plan.docx").people.some((p) => p.email === "bob@c.com"), "sharer comes from SharedWithDetails");
  assert.deepEqual(by("Specs.pdf").sources, ["Email link"]);
  assert.equal(by("Mine.xlsx").direction, "out");
  assert.equal(by("Mine.xlsx").access.length, 2);
  assert.equal(by("Mine.xlsx").access[0].risk, "high");
  assert.equal(by("Mine.xlsx").location, "My OneDrive › Clients");
  assert.ok(by("Invoice.pdf"));
  assert.ok(!snap.records.some((r) => r.name === "logo.png"), "inline signature images are skipped");
  assert.ok(!snap.records.some((r) => /Site visit|Minutes\.msg/.test(r.name)), "attached emails are never listed");
  const linkQueries = messageQueries.filter((q) => !q.includes("hasAttachments"));
  assert.equal(linkQueries.length, 3, "the first email scan reads 3 date ranges in parallel");
  assert.equal(messageQueries.filter((q) => q.includes("hasAttachments")).length, 1);
});

test("the next refresh only reads what's new, keeps earlier finds, and notices unshared files", async () => {
  const seen: string[] = [];
  handler = (u, opts) => {
    seen.push(u);
    if (u.endsWith("/search/query")) return { value: [{ hitsContainers: [{ moreResultsAvailable: false, hits: [] }] }] };
    if (u.includes("/me/drive/root/delta")) {
      assert.ok(u.includes("token=abc"), "OneDrive uses the saved delta link");
      return { value: [], "@odata.deltaLink": "https://graph.microsoft.com/v1.0/me/drive/root/delta?token=def" };
    }
    if (u.includes("/me/messages")) {
      const since = Date.parse(/receivedDateTime ge ([^&\s]+)/.exec(u)![1]);
      assert.ok(Date.now() - since < 15 * 60 * 1000, "email asks only for messages since the last scan (minus a 10 min overlap)");
      return { value: [] };
    }
    if (u.endsWith("/$batch")) {
      const reqs: { url: string }[] = JSON.parse(String(opts.body)).requests;
      assert.ok(!reqs.some((r) => r.url.startsWith("/chats/")), "unchanged Teams chats are not re-read");
      assert.ok(!reqs.some((r) => r.url.includes("/permissions")), "unchanged shared files are not re-checked");
    }
    return graph(u, opts);
  };
  const snap = await refreshAll(cfg, "acc1");
  const by = (n: string) => snap.records.find((r) => r.name === n);
  assert.equal(by("Budget.xlsx")?.gone, true, "a file no longer shared with you is flagged");
  assert.ok(by("Specs.pdf"), "email links found earlier are kept");
  assert.ok(by("Invoice.pdf"), "attachments found earlier are kept");
  assert.ok(by("Plan.docx")?.sources.includes("Teams chat"), "Teams finds are kept");
  assert.ok(!by("Plan.docx")?.gone, "still mentioned in Teams, so not gone");
  assert.ok(by("Mine.xlsx"), "shared-by-me items are kept from the saved scan");
});

test("a chat with a new message is re-read, asking only for messages since last time", async () => {
  let asked = "";
  handler = (u, opts) => {
    if (u.includes("/me/chats")) return { value: [{ id: "C1", webUrl: "https://teams/C1", lastMessagePreview: { createdDateTime: new Date().toISOString() }, members: [{ userId: "ME", displayName: "Me" }, { userId: "U2", displayName: "Dana" }] }] };
    if (u.endsWith("/$batch")) {
      const reqs: { id: string; url: string }[] = JSON.parse(String(opts.body)).requests;
      const chat = reqs.find((r) => r.url.startsWith("/chats/"));
      if (chat) {
        asked = chat.url;
        return { responses: [{ id: chat.id, status: 200, body: { value: [{ id: "M9", messageType: "message", createdDateTime: new Date().toISOString(), from: { user: { id: "U2", displayName: "Dana" } },
          body: { content: '<a href="https://c.sharepoint.com/sites/Ops/Shared%20Documents/New.docx">new one</a>' } }] } }] };
      }
    }
    if (u.includes("/me/messages")) return { value: [] };
    if (u.endsWith("/search/query")) return { value: [{ hitsContainers: [{ moreResultsAvailable: false, hits: [] }] }] };
    if (u.includes("/me/drive/root/delta")) return { value: [], "@odata.deltaLink": "https://graph.microsoft.com/v1.0/me/drive/root/delta?token=ghi" };
    return graph(u, opts);
  };
  const snap = await refreshAll(cfg, "acc1");
  assert.match(asked, /\$filter=lastModifiedDateTime gt /);
  assert.ok(snap.records.some((r) => r.url.includes("New.docx")), "the new Teams link is added");
  assert.ok(snap.records.some((r) => r.name === "Plan.docx" && r.sources.includes("Teams chat")), "older Teams finds are still there");
});

test("'Rescan everything' makes the next refresh read the full window again", async () => {
  const { resetIncrementalScans } = await import("../src/collect");
  await resetIncrementalScans("acc1");
  let full = false;
  handler = (u, opts) => {
    if (u.includes("/me/messages") && !u.includes("hasAttachments")) {
      const since = Date.parse(/receivedDateTime ge ([^&\s]+)/.exec(u)![1]);
      full = full || Date.now() - since > 29 * 864e5;
    }
    return graph(u, opts);
  };
  await refreshAll(cfg, "acc1");
  assert.ok(full, "reads the whole look-back window");
});

test("'All mail' starts from the oldest message, then later refreshes are incremental", async () => {
  const queries: string[] = [];
  handler = (u, opts) => { if (u.includes("/me/messages")) queries.push(u); return graph(u, opts); };
  const all = { ...cfg, emailLookbackDays: 0 };
  await refreshAll(all, "acc1");
  assert.ok(queries.some((q) => q.includes("$orderby=receivedDateTime asc&$top=1")), "asks Outlook for the oldest message");
  assert.ok(queries.some((q) => q.includes("receivedDateTime ge 2026-11-29")), "scans from just before the oldest message (Nov 30 in the fake mailbox)");

  queries.length = 0;
  await refreshAll(all, "acc1");
  assert.ok(!queries.some((q) => q.includes("$orderby=receivedDateTime asc")), "no oldest-message lookup once covered");
  assert.ok(queries.filter((q) => q.includes("receivedDateTime ge")).every((q) => Date.now() - Date.parse(/receivedDateTime ge ([^&\s]+)/.exec(q)![1]) < 15 * 60 * 1000), "incremental");

  queries.length = 0;
  await refreshAll({ ...cfg, emailLookbackDays: 365 }, "acc1");
  assert.ok(queries.filter((q) => q.includes("receivedDateTime ge")).every((q) => Date.now() - Date.parse(/receivedDateTime ge ([^&\s]+)/.exec(q)![1]) < 15 * 60 * 1000), "a shorter period stays incremental");
});

test("lengthening the email period runs one full scan to fill the gap", async () => {
  const { resetIncrementalScans } = await import("../src/collect");
  await resetIncrementalScans("acc1");
  await refreshAll({ ...cfg, emailLookbackDays: 30 }, "acc1");
  const queries: string[] = [];
  handler = (u, opts) => { if (u.includes("/me/messages")) queries.push(u); return graph(u, opts); };
  await refreshAll({ ...cfg, emailLookbackDays: 365 }, "acc1");
  const starts = queries.map((q) => /receivedDateTime ge ([^&\s]+)/.exec(q)?.[1]).filter(Boolean).map((d) => Date.parse(d!));
  assert.ok(starts.some((t) => Date.now() - t > 360 * 864e5), "reads back a full year");
});

test("shared by me: only files whose sharing changed are re-checked; a daily full check is the safety net", async () => {
  const store = await import("../src/store");
  const checked: string[] = [];
  const delta = (items: unknown[]) => ({ value: items, "@odata.deltaLink": "https://graph.microsoft.com/v1.0/me/drive/root/delta?token=" + Math.random() });
  const base = (u: string, opts: RequestInit) => {
    if (u.endsWith("/$batch")) {
      const reqs: { url: string }[] = JSON.parse(String(opts.body)).requests;
      for (const r of reqs) if (r.url.includes("/permissions")) checked.push(r.url.split("/")[4]);
    }
    return graph(u, opts);
  };

  // OneDrive flags M1's sharing as changed (and an edit to an unshared file is ignored).
  handler = (u, opts) => u.includes("/me/drive/root/delta")
    ? delta([{ id: "M1", name: "Mine.xlsx", webUrl: "w", file: {}, "@microsoft.graph.sharedChanged": "True", shared: { sharedDateTime: "2026-11-25T00:00:00Z" }, parentReference: { path: "/drive/root:/Clients" } }])
    : base(u, opts);
  await refreshAll(cfg, "acc1");
  assert.deepEqual(checked, ["M1"], "only the changed file's access is looked up");

  // A day later, everything is checked again even with no changes reported.
  const key = store.ns("acc1", "deltaState");
  const st = await store.get<{ lastFullCheck?: string }>(key, {});
  await store.set(key, { ...st, lastFullCheck: new Date(Date.now() - 25 * 3600 * 1000).toISOString() });
  checked.length = 0;
  handler = (u, opts) => u.includes("/me/drive/root/delta") ? delta([]) : base(u, opts);
  await refreshAll(cfg, "acc1");
  assert.ok(checked.includes("M1"), "the daily full check looks at every shared file");

  // ...and right after that, nothing is re-checked.
  checked.length = 0;
  await refreshAll(cfg, "acc1");
  assert.equal(checked.length, 0);
});

test("with email attachments off (the default), they aren't scanned or shown, including ones found before", async () => {
  const { isAttachmentOnly } = await import("../src/collect");
  handler = graph; messageQueries.length = 0;
  const snap = await refreshAll({ ...cfg, includeEmailAttachments: false }, "acc1");
  assert.ok(!messageQueries.some((q) => q.includes("hasAttachments")), "the attachment scan doesn't run");
  assert.ok(!snap.records.some((r) => r.name === "Invoice.pdf"), "attachments found by earlier scans are dropped");
  assert.ok(!snap.records.some(isAttachmentOnly));
  assert.ok(snap.records.some((r) => r.name === "Specs.pdf"), "links to real files in email are still found");
});

test("if OneDrive refuses the sharing-change markers, the scan falls back instead of failing", async () => {
  const checked: string[] = [];
  handler = (u, opts) => {
    const prefer = String((opts.headers as Record<string, string> | undefined)?.Prefer ?? "");
    if (u.includes("/me/drive/root/delta") && prefer.includes("deltashowsharingchanges")) return [{ error: { code: "invalidRequest", message: "Unsupported prefer header" } }, 400];
    if (u.includes("/me/drive/root/delta")) return { value: [], "@odata.deltaLink": "https://graph.microsoft.com/v1.0/me/drive/root/delta?token=fb" };
    if (u.endsWith("/$batch")) for (const r of JSON.parse(String(opts.body)).requests) if (r.url.includes("/permissions")) checked.push(r.url);
    return graph(u, opts);
  };
  const snap = await refreshAll(cfg, "acc1");
  assert.ok(!snap.warnings.some((w) => w.includes("OneDrive")), "no error shown");
  assert.ok(checked.length > 0, "without change markers, every shared file is checked");
  assert.ok(snap.records.some((r) => r.name === "Mine.xlsx"));
});

test("if the OneDrive scan fails outright, the files found last time stay listed", async () => {
  handler = (u, opts) => u.includes("/me/drive/root/delta") ? [{ error: { code: "serviceNotAvailable", message: "down" } }, 500] : graph(u, opts);
  const snap = await refreshAll(cfg, "acc1");
  assert.ok(snap.warnings.some((w) => w.includes("Your OneDrive")));
  assert.ok(snap.records.some((r) => r.name === "Mine.xlsx"), "shared-by-me files are kept");
});

test("emails and pages from the 'recently shared' feed are ignored; only files are kept", async () => {
  handler = (u, opts) => {
    if (u.includes("/insights/shared")) return { value: [
      { resourceReference: { webUrl: "https://outlook.office365.com/owa/?ItemID=AAA", id: "messages/AAA" }, resourceVisualization: { title: "Re: A.C.R.E.S", type: "Email" }, lastShared: { sharedBy: { displayName: "Andi", address: "andi@c.com" }, sharingSubject: "Fw: Holiday Hours", sharingType: "Email" } },
      { resourceReference: { webUrl: "https://c.sharepoint.com/sites/HQ/SitePages/Home.aspx" }, resourceVisualization: { title: "Home.aspx", type: "spsite" }, lastShared: { sharedBy: { displayName: "Andi", address: "andi@c.com" } } },
      { resourceReference: { webUrl: "https://c.sharepoint.com/sites/Eng/Shared Documents/Calc.xlsx", id: "drives/ENG/items/C1" }, resourceVisualization: { title: "Calc.xlsx", type: "Excel" }, lastShared: { sharedBy: { displayName: "Andi", address: "andi@c.com" }, sharedDateTime: "2026-12-01T00:00:00Z" } },
    ] };
    return graph(u, opts);
  };
  const snap = await refreshAll(cfg, "acc1");
  assert.ok(!snap.records.some((r) => /A\.C\.R\.E\.S|Home\.aspx/.test(r.name)));
  assert.ok(snap.records.some((r) => r.name === "Calc.xlsx"));
});

test("you're not listed among the people on your own files, and SharePoint pages are dropped", async () => {
  const { tidyRecords } = await import("../src/collect");
  const rec = (name: string, people: { name: string; email: string }[]) => ({ key: name, driveId: "", itemId: "", url: "u", name, direction: "both" as const, people, date: null, sources: [], contexts: [], location: "", isFolder: false, access: [], kind: "other" as const });
  const out = tidyRecords([
    rec("Annual Staff Project Predictions.xlsm", [{ name: "Sean O'Brien, P.Eng.", email: "" }, { name: "Bryan Gallant", email: "" }, { name: "", email: "sean.obrien@hiveeng.ca" }]),
    rec("Home.aspx", []),
  ], { name: "Sean O'Brien, P.Eng." }, ["sean.obrien@hiveeng.ca"]);
  assert.equal(out.length, 1);
  assert.deepEqual(out[0].people.map((p) => p.name), ["Bryan Gallant"]);
});
