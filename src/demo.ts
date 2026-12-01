// Fictional sample data so you can try OneHive before connecting Microsoft 365.
import { SOURCES, mergeRecords } from "./model";
import type { Access, Person, RawRecord, Snapshot } from "./types";

const P = {
  priya: { name: "Priya Nair", email: "priya.nair@contoso.example" },
  marc: { name: "Marc Thibodeau", email: "marc.thibodeau@contoso.example" },
  lena: { name: "Lena Okafor", email: "lena.okafor@contoso.example" },
  sam: { name: "Sam Whitford", email: "sam.whitford@contoso.example" },
  aiko: { name: "Aiko Tanaka", email: "aiko.tanaka@contoso.example" },
  dev: { name: "Devon MacIsaac", email: "devon.macisaac@contoso.example" },
  ext: { name: "Rosa Delgado (Fabrikam)", email: "rosa@fabrikam.example" },
};
const ago = (d: number, h = 0) => new Date(Date.now() - d * 864e5 - h * 36e5).toISOString();
const sp = (site: string, file: string) => `https://contoso.sharepoint.com/sites/${site}/Shared%20Documents/${encodeURIComponent(file)}`;
const od = (who: string, file: string) => `https://contoso-my.sharepoint.com/personal/${who}_contoso_example/Documents/${encodeURIComponent(file)}`;
const mine = (file: string) => `https://contoso-my.sharepoint.com/personal/me_contoso_example/Documents/${encodeURIComponent(file)}`;
let n = 0; const id = () => `ITEM${++n}`;

export function demoSnapshot(): Snapshot {
  n = 0;
  const raws: RawRecord[] = [];
  const inShare = (name: string, who: Person, d: number, site: string | null, extra: Partial<RawRecord> = {}) => raws.push({
    driveId: site ? `drv-${site}` : `drv-${who.email}`, itemId: extra.itemId || id(),
    url: site ? sp(site, name) : od(who.email.split("@")[0].replace(".", "_"), name), name, direction: "in",
    people: [who], date: ago(d, 3), source: SOURCES.SHARED_WITH_ME, location: site || "OneDrive", ...extra,
  });
  inShare("Q4 Budget Forecast.xlsx", P.priya, 0.2, "Finance", { itemId: "BUDGET" });
  inShare("Board Deck - December.pptx", P.marc, 1, "Leadership", { itemId: "BOARD" });
  inShare("Vendor Contract - Fabrikam.pdf", P.ext, 2, null);
  inShare("Onboarding Checklist.docx", P.lena, 4, "People-Ops");
  inShare("Brand Refresh", P.aiko, 6, "Marketing", { isFolder: true });
  inShare("Site Survey Photos", P.dev, 9, "Operations", { isFolder: true });
  inShare("2027 Hiring Plan.xlsx", P.lena, 12, "People-Ops");
  inShare("Customer Interview Notes.docx", P.sam, 15, null);
  inShare("Pricing Model v3.xlsx", P.priya, 21, "Finance", { itemId: "PRICING" });
  inShare("Security Questionnaire.docx", P.ext, 33, null);
  inShare("Roadmap H1.pptx", P.marc, 40, "Product");
  inShare("Team Offsite Agenda.docx", P.aiko, 55, null);

  // Same budget file also arrived by email and in Teams — OneHive merges them.
  raws.push({ driveId: "drv-Finance", itemId: "BUDGET", url: sp("Finance", "Q4 Budget Forecast.xlsx"), name: "Q4 Budget Forecast.xlsx", direction: "in", people: [P.priya], date: ago(0.1), source: SOURCES.EMAIL_LINK,
    context: { type: "email", title: "Re: Q4 numbers — final pass before Thursday", url: "#", date: ago(0.1), who: "Priya Nair" } });
  raws.push({ driveId: "drv-Finance", itemId: "BUDGET", url: sp("Finance", "Q4 Budget Forecast.xlsx"), name: "Q4 Budget Forecast.xlsx", direction: "in", people: [P.priya], date: ago(0.15), source: SOURCES.TEAMS,
    context: { type: "chat", title: "Finance leads", url: "#", date: ago(0.15), who: "Priya Nair" } });
  raws.push({ driveId: "drv-Leadership", itemId: "BOARD", url: sp("Leadership", "Board Deck - December.pptx"), name: "Board Deck - December.pptx", direction: "in", people: [P.marc], date: ago(1), source: SOURCES.TEAMS,
    context: { type: "chat", title: "Marc Thibodeau", url: "#", date: ago(1), who: "Marc Thibodeau" } });

  // Email attachments
  const att = (name: string, who: Person, d: number, subject: string, size: number) => raws.push({ attachmentKey: `${name.toLowerCase()}|${size}`, url: "#", name, direction: "in", people: [who], date: ago(d), source: SOURCES.EMAIL_ATTACHMENT, location: "Outlook",
    context: { type: "email", title: subject, url: "#", date: ago(d), who: who.name } });
  att("Signed SOW - Fabrikam.pdf", P.ext, 3, "Signed SOW attached", 482113);
  att("Expense Report Nov.xlsx", P.dev, 5, "November expenses", 38211);
  att("Floor Plan Rev C.pdf", P.dev, 18, "Updated floor plan", 2209331);

  // Teams-only links
  raws.push({ url: sp("Product", "Release Notes 4.2.docx"), name: "Release Notes 4.2.docx", direction: "in", people: [P.sam], date: ago(2, 5), source: SOURCES.TEAMS, location: "Product",
    context: { type: "chat", title: "Launch crew", url: "#", date: ago(2, 5), who: "Sam Whitford" } });
  raws.push({ url: sp("Marketing", "Social Calendar Jan.xlsx"), name: "Social Calendar Jan.xlsx", direction: "in", people: [P.aiko], date: ago(7), source: SOURCES.TEAMS, location: "Marketing",
    context: { type: "chat", title: "Aiko Tanaka", url: "#", date: ago(7), who: "Aiko Tanaka" } });

  // Shared BY me
  const out = (name: string, d: number, access: Access[], extra: Partial<RawRecord> & { path?: string } = {}) => raws.push({ driveId: "drv-me", itemId: id(), url: mine(name), name, direction: "out",
    people: access.flatMap((a) => (a.people || []).map((p) => ({ name: p, email: "" }))), date: ago(d), source: SOURCES.MY_ONEDRIVE, location: "My OneDrive" + (extra.path ? " › " + extra.path : ""), access, ...extra });
  out("Proposal - Northwind.docx", 0.5, [{ label: "Lena Okafor (can edit)", risk: "low", people: ["Lena Okafor"] }, { label: "Marc Thibodeau (can view)", risk: "low", people: ["Marc Thibodeau"] }], { path: "Clients" });
  out("Team Photos 2026", 3, [{ label: "Anyone with the link (can view)", risk: "high" }], { isFolder: true });
  out("Ops Dashboard.xlsx", 8, [{ label: "Everyone in your organization (can view)", risk: "medium" }]);
  out("Interview Scorecard.docx", 10, [{ label: "Sam Whitford (can edit)", risk: "low", people: ["Sam Whitford"] }], { path: "Hiring" });
  out("Fabrikam Data Export.csv", 26, [{ label: "Anyone with the link (can edit)", risk: "high" }, { label: "Rosa Delgado (Fabrikam) (can view)", risk: "low", people: ["Rosa Delgado (Fabrikam)"] }], { path: "Clients › Fabrikam" });
  out("Quarterly Review.pptx", 44, [{ label: "Priya Nair, Devon MacIsaac via link (can view)", risk: "low", people: ["Priya Nair", "Devon MacIsaac"] }]);

  // Sent by me in email
  raws.push({ driveId: "drv-me", itemId: "ITEMX", url: mine("Pricing Feedback.docx"), name: "Pricing Feedback.docx", direction: "out", people: [P.priya], date: ago(20), source: SOURCES.EMAIL_LINK, location: "My OneDrive",
    context: { type: "email", title: "My notes on pricing v3", url: "#", date: ago(20), who: "You" } });

  const records = mergeRecords(raws);
  records.push({
    key: "id:drv-old:gone1", driveId: "drv-old", itemId: "gone1", name: "Merger Timeline (draft).docx", url: "#", direction: "in", people: [P.marc], date: ago(30),
    sources: [SOURCES.SHARED_WITH_ME], contexts: [], location: "Leadership", isFolder: false, access: [], kind: "word", gone: true, goneSince: ago(2),
  });
  return {
    records,
    warnings: [],
    refreshedAt: new Date().toISOString(),
    me: { name: "You (demo)", email: "me@contoso.example" },
    demo: true,
  };
}
