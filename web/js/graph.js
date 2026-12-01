// Minimal Microsoft Graph client: retries on throttling, paging, $batch, Search API.
import { getToken } from "./auth.js";

const BASE = "https://graph.microsoft.com/v1.0";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

export class GraphError extends Error {
  constructor(status, code, message, path) {
    super(`${status} ${code || ""}: ${message}`.trim());
    this.status = status; this.code = code; this.path = path;
  }
}

export async function gfetch(path, { method = "GET", body, headers = {} } = {}, attempt = 0) {
  const token = await getToken();
  const url = path.startsWith("http") ? path : BASE + path;
  const res = await fetch(url, {
    method,
    headers: {
      Authorization: `Bearer ${token}`,
      ...(body ? { "Content-Type": "application/json" } : {}),
      ...headers,
    },
    body: body ? JSON.stringify(body) : undefined,
  });
  if ((res.status === 429 || res.status === 503 || res.status === 504) && attempt < 5) {
    const ra = Number(res.headers.get("Retry-After"));
    await sleep((ra > 0 ? ra : 2 ** attempt) * 1000);
    return gfetch(path, { method, body, headers }, attempt + 1);
  }
  if (res.status === 204) return null;
  let json = null;
  try { json = await res.json(); } catch { /* non-JSON */ }
  if (!res.ok) {
    const err = json && json.error;
    throw new GraphError(res.status, err && err.code, (err && err.message) || res.statusText, path);
  }
  return json;
}

// Iterate every item across @odata.nextLink pages, up to `max`.
export async function* pages(path, { max = Infinity, headers } = {}) {
  let url = path, n = 0;
  while (url) {
    const j = await gfetch(url, { headers });
    for (const v of (j && j.value) || []) {
      yield v;
      if (++n >= max) return;
    }
    url = j && j["@odata.nextLink"];
  }
}

// Run GET requests through /$batch, 20 at a time. Returns Map(id -> {status, body}).
export async function batchGet(requests, onProgress) {
  const out = new Map();
  for (let i = 0; i < requests.length; i += 20) {
    let chunk = requests.slice(i, i + 20).map((r) => ({ id: String(r.id), method: "GET", url: r.url, headers: r.headers }));
    for (let attempt = 0; chunk.length && attempt < 4; attempt++) {
      const j = await gfetch("/$batch", { method: "POST", body: { requests: chunk } });
      const retry = [];
      let wait = 0;
      for (const r of (j && j.responses) || []) {
        if (r.status === 429 || r.status === 503) {
          retry.push(chunk.find((c) => c.id === r.id));
          wait = Math.max(wait, Number(r.headers && r.headers["Retry-After"]) || 2);
        } else {
          out.set(r.id, { status: r.status, body: r.body });
        }
      }
      chunk = retry.filter(Boolean);
      if (chunk.length) await sleep(wait * 1000);
    }
    if (onProgress) onProgress(Math.min(i + 20, requests.length), requests.length);
  }
  return out;
}

// Microsoft Search API over OneDrive/SharePoint files. Returns array of hits.
export async function searchDriveItems(queryString, { fields, cap = 1500 } = {}) {
  const hits = [];
  const size = 200;
  for (let from = 0; from < cap; from += size) {
    const req = { entityTypes: ["driveItem"], query: { queryString }, from, size };
    if (fields) req.fields = fields;
    const j = await gfetch("/search/query", { method: "POST", body: { requests: [req] } });
    const container = j && j.value && j.value[0] && j.value[0].hitsContainers && j.value[0].hitsContainers[0];
    if (!container) break;
    hits.push(...(container.hits || []));
    if (!container.moreResultsAvailable) break;
  }
  return hits;
}

// Encode a sharing URL for /shares/{id}
export function encodeShareUrl(url) {
  const b64 = btoa(unescape(encodeURIComponent(url)));
  return "u!" + b64.replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
}
