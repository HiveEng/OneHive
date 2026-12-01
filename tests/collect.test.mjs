import assert from "node:assert";
globalThis.location = { origin: "http://localhost:5173", pathname: "/" };
globalThis.btoa = (s) => Buffer.from(s, "binary").toString("base64");
globalThis.msal = { PublicClientApplication: class { async initialize(){} async handleRedirectPromise(){return null}
  getActiveAccount(){return {homeAccountId:"acc1"}} getAllAccounts(){return []} setActiveAccount(){}
  async acquireTokenSilent(){return {accessToken:"tok"}} }, InteractionRequiredAuthError: class extends Error{} };
const calls = [];
const J = (o, status=200) => ({ ok: status<400, status, headers:{get:()=>null}, json: async()=>o });
globalThis.fetch = async (url, opts={}) => {
  const u = decodeURIComponent(url); calls.push(u.replace("https://graph.microsoft.com/v1.0",""));
  if (u.includes("/me?$select")) return J({id:"ME", displayName:"Me Person", mail:"me@c.com", userPrincipalName:"me@c.com"});
  if (u.includes("/me/drive?$select")) return J({id:"MYDRIVE", webUrl:"https://c-my.sharepoint.com/personal/me_c_com/Documents"});
  if (u.endsWith("/search/query")) {
    const body = JSON.parse(opts.body);
    assert.match(body.requests[0].query.queryString, /SharedWithUsersOWSUSER:"me@c.com"/);
    return J({value:[{hitsContainers:[{moreResultsAvailable:false, hits:[
      {resource:{id:"S1", name:"Plan.docx", webUrl:"https://c.sharepoint.com/sites/Ops/Shared Documents/Plan.docx", parentReference:{driveId:"OPS"}, createdBy:{user:{displayName:"Ann", email:"ann@c.com"}}, lastModifiedDateTime:"2026-11-20T00:00:00Z",
        listItem:{fields:{sharedWithDetails:'{"i:0#.f|membership|me@c.com":{"DateTime":"/Date(1764000000000)/","LoginName":"i:0#.f|membership|bob@c.com"}}', siteTitle:"Operations"}}}}]}]}]});
  }
  if (u.includes("/insights/shared")) return J({error:{code:"Gone",message:"retired"}}, 410);
  if (u.includes("/drive/sharedWithMe")) return J({error:{code:"Gone",message:"retired"}}, 410);
  if (u.includes("/me/drive/root/delta")) { assert.equal(opts.headers.Prefer, "hierarchicalsharing");
    return J({value:[{id:"R",root:{}},{id:"M1",name:"Mine.xlsx",webUrl:"https://c-my.sharepoint.com/personal/me_c_com/Documents/Mine.xlsx",file:{},shared:{scope:"users",sharedDateTime:"2026-11-25T00:00:00Z"},parentReference:{path:"/drive/root:/Clients"}},
      {id:"M2",name:"Private.docx",webUrl:"x",file:{}}], "@odata.deltaLink":"https://graph.microsoft.com/v1.0/me/drive/root/delta?token=abc"}); }
  if (u.endsWith("/$batch")) {
    const reqs = JSON.parse(opts.body).requests;
    return J({responses: reqs.map(r => {
      if (r.url.includes("/permissions")) return {id:r.id,status:200,body:{value:[{roles:["owner"]},{roles:["read"],link:{scope:"anonymous",type:"view"}},{roles:["write"],grantedToV2:{user:{displayName:"Carl"}}}]}};
      if (r.url.startsWith("/chats/")) return {id:r.id,status:200,body:{value:[{messageType:"message",createdDateTime:"2026-11-29T10:00:00Z",from:{user:{id:"U2",displayName:"Dana"}},
        attachments:[{contentType:"reference",contentUrl:"https://c.sharepoint.com/sites/Ops/Shared Documents/Plan.docx",name:"Plan.docx"}], body:{content:"<p>see attached</p>"}}]}};
      if (r.url.startsWith("/shares/")) { const enc=r.url.split("/")[2].slice(2).replace(/_/g,"/").replace(/-/g,"+"); const orig=Buffer.from(enc,"base64").toString();
        if (orig.includes("Plan.docx")) return {id:r.id,status:200,body:{id:"S1",name:"Plan.docx",webUrl:"https://c.sharepoint.com/sites/Ops/Shared Documents/Plan.docx",parentReference:{driveId:"OPS"}}}; }
      if (r.url.startsWith("/shares/")) return {id:r.id,status:200,body:{id:"S9",name:"Specs.pdf",webUrl:"https://c.sharepoint.com/sites/Eng/Shared Documents/Specs.pdf",parentReference:{driveId:"ENG"}}};
      return {id:r.id,status:404,body:{}};
    })});
  }
  if (u.includes("/me/messages") && u.includes("hasAttachments")) return J({value:[{id:"E2",subject:"Invoice",from:{emailAddress:{name:"Vendor",address:"v@x.com"}},receivedDateTime:"2026-11-28T00:00:00Z",webLink:"https://outlook/E2",
     attachments:[{id:"a1",name:"Invoice.pdf",size:120000,contentType:"application/pdf",isInline:false},{id:"a2",name:"logo.png",size:3000,contentType:"image/png",isInline:true}]}]});
  if (u.includes("/me/messages")) return J({value:[{id:"E1",subject:"Specs",from:{emailAddress:{name:"Eve",address:"eve@c.com"}},receivedDateTime:"2026-11-30T00:00:00Z",webLink:"https://outlook/E1",
     body:{content:'<a href="https://c.sharepoint.com/:b:/s/Eng/EabcdefghijklmnopqrstuvwXYZ">the specs</a>'}}]});
  if (u.includes("/me/chats")) return J({value:[{id:"C1",topic:null,webUrl:"https://teams/C1",members:[{userId:"ME",displayName:"Me"},{userId:"U2",displayName:"Dana"}]}]});
  return J({error:{code:"NotMocked",message:u}},404);
};
const { initAuth } = await import("../web/js/auth.js");
const { refreshAll } = await import("../web/js/collect.js");
const cfg = { clientId:"x", tenantId:"y", redirectPath:"/redirect.html", emailLookbackDays:30, maxEmails:100, scanTeamsChats:true, maxChats:10, maxSharedByMePermissionChecks:50, resolveLinksLimit:50 };
await initAuth(cfg);
const snap = await refreshAll(cfg, "acc1", ()=>{});
for (const r of snap.records) console.log(r.direction.padEnd(4), r.name.padEnd(14), "|", r.sources.join(", "), "|", r.people.map(p=>p.name||p.email).join(", "), "|", (r.access||[]).map(a=>a.label).join("; "), "|", r.date);
console.log("warnings:", snap.warnings);
const plan = snap.records.find(r=>r.name==="Plan.docx");
assert.deepEqual(plan.sources.sort(), ["Shared with me","Teams chat"]);
assert.ok(plan.people.some(p=>p.email==="bob@c.com"));
assert.equal(snap.records.find(r=>r.name==="Specs.pdf").sources[0], "Email link");
const mine = snap.records.find(r=>r.name==="Mine.xlsx"); assert.equal(mine.access.length, 2); assert.equal(mine.access[0].risk,"high");
assert.ok(!snap.records.some(r=>r.name==="logo.png")); assert.ok(snap.records.some(r=>r.name==="Invoice.pdf"));
assert.equal(snap.records.length, 4);
assert.equal(snap.warnings.length, 0);
// second refresh: Plan.docx disappears from search -> should be marked gone
console.log("PASS 1");
// Second refresh: search no longer returns Plan.docx and teams no longer mentions it -> gone
const realFetch = globalThis.fetch;
globalThis.fetch = async (url, opts) => { const u=decodeURIComponent(url);
  if (u.endsWith("/search/query")) return {ok:true,status:200,headers:{get:()=>null},json:async()=>({value:[{hitsContainers:[{moreResultsAvailable:false,hits:[]}]}]})};
  if (u.includes("/me/chats")) return {ok:true,status:200,headers:{get:()=>null},json:async()=>({value:[]})};
  if (u.includes("/me/drive/root/delta")) { assert.ok(u.includes("token=abc"), "uses saved delta link"); return {ok:true,status:200,headers:{get:()=>null},json:async()=>({value:[], "@odata.deltaLink":"https://graph.microsoft.com/v1.0/me/drive/root/delta?token=def"})}; }
  return realFetch(url, opts); };
const snap2 = await refreshAll(cfg, "acc1", ()=>{});
const g = snap2.records.find(r=>r.name==="Plan.docx");
console.log("second:", snap2.records.map(r=>r.name+(r.gone?" [GONE]":"")));
assert.ok(g && g.gone);
assert.ok(snap2.records.find(r=>r.name==="Mine.xlsx"), "shared-by-me kept from cache via delta");
console.log("ALL COLLECTOR TESTS PASSED");
