import * as m from "../web/js/model.js";
import assert from "node:assert";
const html = `<p>See <a href="https://nam02.safelinks.protection.outlook.com/?url=https%3A%2F%2Fcontoso.sharepoint.com%2F%3Aw%3A%2Fr%2Fsites%2FFin%2FShared%2520Documents%2FBudget.docx&data=x">Budget doc</a>
 and https://contoso-my.sharepoint.com/:x:/g/personal/jane_contoso_com/EabcDEFghijklmnopQRSTuvw. Logo <img src="https://contoso.sharepoint.com/SiteAssets/logo.png">
 <a href="https://contoso.sharepoint.com/sites/Fin">site home</a> <a href="https://contoso.sharepoint.com/_layouts/15/userphoto.aspx?x=1">p</a></p>`;
const links = m.extractFileLinks(html);
console.log(links);
assert.equal(links.length, 2);
assert.equal(links[0].text, "Budget doc");
assert.equal(m.kindOf("", {url: links[1].url}), "excel");
assert.equal(m.kindOf("a.PPTX"), "powerpoint");
const d = m.parseSharedWithDetails('{"i:0#.f|membership|me@contoso.com":{"DateTime":"\\/Date(1700000000000)\\/","LoginName":"i:0#.f|membership|bob@contoso.com"}}', ["me@contoso.com"]);
console.log(d); assert.equal(d.sharedBy.email, "bob@contoso.com"); assert.ok(d.date.startsWith("2023-11-14"));
assert.equal(m.describePermission({roles:["owner"]}), null);
assert.equal(m.describePermission({roles:["read"], link:{scope:"anonymous",type:"view"}}).risk, "high");
assert.match(m.describePermission({roles:["write"], grantedToV2:{user:{displayName:"Ann"}}}).label, /Ann \(can edit\)/);
const merged = m.mergeRecords([
 {driveId:"d",itemId:"1",url:"https://c.sharepoint.com/sites/x/Shared Documents/A.docx",name:"A.docx",direction:"in",people:[{name:"Bob",email:"b@x"}],date:"2026-01-01",source:m.SOURCES.SHARED_WITH_ME},
 {url:"https://c.sharepoint.com/sites/x/Shared%20Documents/A.docx?web=1",name:"Linked document",direction:"in",people:[{name:"Bob",email:"b@x"}],date:"2026-02-01",source:m.SOURCES.EMAIL_LINK,context:{type:"email",title:"hi",date:"2026-02-01"}},
 {attachmentKey:"x.pdf|10",url:"#",name:"x.pdf",direction:"in",source:m.SOURCES.EMAIL_ATTACHMENT},
 {attachmentKey:"x.pdf|10",url:"#",name:"x.pdf",direction:"in",source:m.SOURCES.EMAIL_ATTACHMENT},
]);
console.log(merged.map(r=>[r.key,r.name,r.sources,r.date]));
assert.equal(merged.length, 2);
assert.equal(merged[0].name, "A.docx"); assert.equal(merged[0].sources.length, 2); assert.equal(merged[0].date, "2026-02-01");
const gone = m.carryGone([{key:"k1",sources:[m.SOURCES.SHARED_WITH_ME]},{key:"k2",sources:[m.SOURCES.EMAIL_LINK]}], []);
assert.equal(gone.length, 2); assert.ok(gone[0].gone); assert.ok(!gone[1].gone);
assert.ok(m.matchesQuery(merged[0], "bob a.docx"));
assert.ok(!m.isFileLink("https://contoso-my.sharepoint.com/personal/jane_contoso_com"));
console.log("ALL MODEL TESTS PASSED");
