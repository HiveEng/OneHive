import { test } from "node:test";
import assert from "node:assert/strict";
import * as m from "../src/model";
import type { FileRecord } from "../src/types";

test("finds file links in email/chat HTML, unwraps Safe Links, skips noise", () => {
  const html = `<p>See <a href="https://nam02.safelinks.protection.outlook.com/?url=https%3A%2F%2Fcontoso.sharepoint.com%2F%3Aw%3A%2Fr%2Fsites%2FFin%2FShared%2520Documents%2FBudget.docx&data=x">Budget doc</a>
   and https://contoso-my.sharepoint.com/:x:/g/personal/jane_contoso_com/EabcDEFghijklmnopQRSTuvw. Logo <img src="https://contoso.sharepoint.com/SiteAssets/logo.png">
   <a href="https://contoso.sharepoint.com/sites/Fin">site home</a> <a href="https://contoso.sharepoint.com/_layouts/15/userphoto.aspx?x=1">p</a></p>`;
  const links = m.extractFileLinks(html);
  assert.equal(links.length, 2);
  assert.equal(links[0].text, "Budget doc");
  assert.match(links[0].url, /^https:\/\/contoso\.sharepoint\.com\/:w:\//);
  assert.equal(m.kindOf("", { url: links[1].url }), "excel");
  assert.equal(m.isFileLink("https://contoso-my.sharepoint.com/personal/jane_contoso_com"), false);
});

test("classifies file types", () => {
  assert.equal(m.kindOf("a.PPTX"), "powerpoint");
  assert.equal(m.kindOf("Plans", { isFolder: true }), "folder");
  assert.equal(m.kindOf("weird.xyz"), "other");
});

test("reads SharedWithDetails (who shared it, when)", () => {
  const d = m.parseSharedWithDetails('{"i:0#.f|membership|me@contoso.com":{"DateTime":"\\/Date(1700000000000)\\/","LoginName":"i:0#.f|membership|bob@contoso.com"}}', ["me@contoso.com"]);
  assert.equal(d?.sharedBy?.email, "bob@contoso.com");
  assert.ok(d?.date?.startsWith("2023-11-14"));
  assert.equal(m.parseSharedWithDetails("not json"), null);
});

test("describes permissions in plain words and flags open links", () => {
  assert.equal(m.describePermission({ roles: ["owner"] }), null);
  assert.equal(m.describePermission({ roles: ["read"], link: { scope: "anonymous", type: "view" } })?.risk, "high");
  assert.equal(m.describePermission({ roles: ["read"], link: { scope: "organization", type: "view" } })?.risk, "medium");
  assert.match(m.describePermission({ roles: ["write"], grantedToV2: { user: { displayName: "Ann" } } })!.label, /Ann \(can edit\)/);
});

test("merges sightings of the same file and dedupes forwarded attachments", () => {
  const merged = m.mergeRecords([
    { driveId: "d", itemId: "1", url: "https://c.sharepoint.com/sites/x/Shared Documents/A.docx", name: "A.docx", direction: "in", people: [{ name: "Bob", email: "b@x" }], date: "2026-01-01", source: m.SOURCES.SHARED_WITH_ME },
    { url: "https://c.sharepoint.com/sites/x/Shared%20Documents/A.docx?web=1", name: "Linked document", direction: "in", people: [{ name: "Bob", email: "b@x" }], date: "2026-02-01", source: m.SOURCES.EMAIL_LINK, context: { type: "email", title: "hi", date: "2026-02-01" } },
    { attachmentKey: "x.pdf|10", url: "#", name: "x.pdf", direction: "in", source: m.SOURCES.EMAIL_ATTACHMENT },
    { attachmentKey: "x.pdf|10", url: "#", name: "x.pdf", direction: "in", source: m.SOURCES.EMAIL_ATTACHMENT },
  ]);
  assert.equal(merged.length, 2);
  assert.equal(merged[0].name, "A.docx");
  assert.deepEqual(merged[0].sources, ["Shared with me", "Email link"]);
  assert.equal(merged[0].date, "2026-02-01");
  assert.equal(merged[0].people.length, 1);
  assert.ok(m.matchesQuery(merged[0], "bob a.docx"));
  assert.ok(!m.matchesQuery(merged[0], "zebra"));
});

test("a file shared both ways is marked 'both'", () => {
  const [r] = m.mergeRecords([
    { driveId: "d", itemId: "1", url: "u", name: "A.docx", direction: "in", source: m.SOURCES.SHARED_WITH_ME },
    { driveId: "d", itemId: "1", url: "u", name: "A.docx", direction: "out", source: m.SOURCES.EMAIL_LINK },
  ]);
  assert.equal(r.direction, "both");
});

test("gone-missing: unshared files are kept and flagged; email-only files are kept as history", () => {
  const prev = [
    { key: "k1", sources: [m.SOURCES.SHARED_WITH_ME] },
    { key: "k2", sources: [m.SOURCES.EMAIL_LINK], direction: "in" },
    { key: "k3", sources: [m.SOURCES.MY_ONEDRIVE], direction: "out" },
  ] as unknown as FileRecord[];
  const out = m.carryGone(prev, [], "2026-12-01T00:00:00Z");
  assert.equal(out.length, 2);
  assert.equal(out[0].gone, true);
  assert.equal(out[0].goneSince, "2026-12-01T00:00:00Z");
  assert.ok(!out[1].gone);
});

test("the same person given by email and by name only is listed once", () => {
  const people = m.mergePeople([
    { name: "Lauren Daigle, B.Sc.Eng., EIT", email: "" },
    { name: "Lauren Daigle, B.Sc.Eng., EIT", email: "lauren@c.com" },
    { name: "", email: "LAUREN@c.com" },
    { name: "Steve Schaller", email: "" },
  ]);
  assert.equal(people.length, 2);
  assert.equal(people[0].email, "lauren@c.com", "the email is kept when one source has it");
});
