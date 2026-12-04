import { test } from "node:test";
import assert from "node:assert/strict";
import { loadSettings, saveSettings, effectiveConfig, defaults, emailHistoryLabel } from "../src/settings";
import { config } from "../src/config";

const mem = () => { const m = new Map<string, string>(); return { getItem: (k: string) => m.get(k) ?? null, setItem: (k: string, v: string) => void m.set(k, v) }; };

test("defaults: all mail, Teams on, comfortable layout", () => {
  const d = defaults();
  assert.equal(d.emailLookbackDays, 0);
  assert.equal(emailHistoryLabel(d.emailLookbackDays), "All mail");
  assert.equal(d.scanTeamsChats, true);
  assert.equal(d.includeEmailAttachments, false, "only real OneDrive/SharePoint files by default");
  assert.equal(d.density, "comfortable");
  assert.deepEqual(loadSettings(mem()), d);
});

test("settings round-trip and feed the collectors", () => {
  const st = mem();
  saveSettings({ emailLookbackDays: 365, includeEmailAttachments: true, scanTeamsChats: false, maxChats: 150, density: "compact" }, st);
  const s = loadSettings(st);
  assert.equal(s.density, "compact");
  const c = effectiveConfig(s);
  assert.equal(c.emailLookbackDays, 365);
  assert.equal(c.scanTeamsChats, false);
  assert.equal(c.includeEmailAttachments, true);
  assert.equal(c.maxChats, 150);
  assert.equal(c.clientId, config.clientId, "everything else comes from config.ts");
  assert.ok(!("density" in c), "display settings don't leak into the scan config");
});

test("bad or old saved values fall back to defaults", () => {
  const st = mem();
  st.setItem("onehive.settings", JSON.stringify({ emailLookbackDays: -5, maxChats: "lots", density: "huge" }));
  assert.deepEqual(loadSettings(st), defaults());
  st.setItem("onehive.settings", "{not json");
  assert.deepEqual(loadSettings(st), defaults());
});
