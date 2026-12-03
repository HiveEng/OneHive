// Minimal Microsoft Graph client: retries on throttling, paging, $batch, Search API.
// The access token comes from whoever calls setTokenProvider (the desktop sign-in, or a test).

const BASE = "https://graph.microsoft.com/v1.0";
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

let tokenProvider: () => Promise<string> = async () => { throw new Error("Not signed in"); };
export function setTokenProvider(fn: () => Promise<string>): void { tokenProvider = fn; }

export class GraphError extends Error {
  constructor(readonly status: number, readonly code: string | undefined, message: string, readonly path: string) {
    super(`${status} ${code || ""}: ${message}`.replace(/\s+:/, ":").trim());
  }
}

/** Graph JSON is loosely typed on purpose: collectors read it defensively. */
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export type Json = any;

interface Options { method?: string; body?: unknown; headers?: Record<string, string> }

export async function gfetch(path: string, { method = "GET", body, headers = {} }: Options = {}, attempt = 0): Promise<Json> {
  const token = await tokenProvider();
  const url = path.startsWith("http") ? path : BASE + path;
  const res = await fetch(url, {
    method,
    headers: { Authorization: `Bearer ${token}`, ...(body ? { "Content-Type": "application/json" } : {}), ...headers },
    body: body ? JSON.stringify(body) : undefined,
  });
  if ((res.status === 429 || res.status === 503 || res.status === 504) && attempt < 5) {
    const ra = Number(res.headers.get("Retry-After"));
    await sleep((ra > 0 ? ra : 2 ** attempt) * 1000);
    return gfetch(path, { method, body, headers }, attempt + 1);
  }
  if (res.status === 204) return null;
  let json: Json = null;
  try { json = await res.json(); } catch { /* non-JSON */ }
  if (!res.ok) {
    const err = json && json.error;
    throw new GraphError(res.status, err && err.code, (err && err.message) || res.statusText, path);
  }
  return json;
}

/** Iterate every item across @odata.nextLink pages, up to `max`. */
export async function* pages(path: string, { max = Infinity, headers }: { max?: number; headers?: Record<string, string> } = {}): AsyncGenerator<Json> {
  let url: string | undefined = path;
  let n = 0;
  while (url) {
    const j: Json = await gfetch(url, { headers });
    for (const v of (j && j.value) || []) {
      yield v;
      if (++n >= max) return;
    }
    url = j && j["@odata.nextLink"];
  }
}

export interface BatchResult { status: number; body: Json }

/**
 * Run GET requests through /$batch, 20 per batch, `concurrency` batches at a time.
 * Throttled requests (429/503) are retried. Returns Map(id -> {status, body}).
 */
export async function batchGet(
  requests: { id: string | number; url: string; headers?: Record<string, string> }[],
  onProgress?: (done: number, total: number) => void,
  { concurrency = 1 }: { concurrency?: number } = {},
): Promise<Map<string, BatchResult>> {
  const out = new Map<string, BatchResult>();
  const chunks: { id: string; method: string; url: string; headers?: Record<string, string> }[][] = [];
  for (let i = 0; i < requests.length; i += 20) {
    chunks.push(requests.slice(i, i + 20).map((r) => ({ id: String(r.id), method: "GET", url: r.url, headers: r.headers })));
  }
  let done = 0;
  const runChunk = async (first: (typeof chunks)[number]) => {
    let chunk = first;
    for (let attempt = 0; chunk.length && attempt < 4; attempt++) {
      const j: Json = await gfetch("/$batch", { method: "POST", body: { requests: chunk } });
      const retry: typeof chunk = [];
      let wait = 0;
      for (const r of (j && j.responses) || []) {
        if (r.status === 429 || r.status === 503) {
          const c = chunk.find((x) => x.id === r.id);
          if (c) retry.push(c);
          wait = Math.max(wait, Number(r.headers && r.headers["Retry-After"]) || 2);
        } else {
          out.set(r.id, { status: r.status, body: r.body });
        }
      }
      chunk = retry;
      if (chunk.length) await sleep(wait * 1000);
    }
    done += first.length;
    onProgress?.(done, requests.length);
  };
  let next = 0;
  await Promise.all(Array.from({ length: Math.max(1, Math.min(concurrency, chunks.length)) }, async () => {
    while (next < chunks.length) await runChunk(chunks[next++]);
  }));
  return out;
}

/** Microsoft Search over OneDrive/SharePoint files. Returns the hits. */
export async function searchDriveItems(queryString: string, { fields, cap = 1500 }: { fields?: string[]; cap?: number } = {}): Promise<Json[]> {
  const hits: Json[] = [];
  const size = 200;
  for (let from = 0; from < cap; from += size) {
    const req: Json = { entityTypes: ["driveItem"], query: { queryString }, from, size };
    if (fields) req.fields = fields;
    const j: Json = await gfetch("/search/query", { method: "POST", body: { requests: [req] } });
    const container = j?.value?.[0]?.hitsContainers?.[0];
    if (!container) break;
    hits.push(...(container.hits || []));
    if (!container.moreResultsAvailable) break;
  }
  return hits;
}

/** Encode a sharing URL for /shares/{id}. */
export function encodeShareUrl(url: string): string {
  const b64 = btoa(String.fromCharCode(...new TextEncoder().encode(url)));
  return "u!" + b64.replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
}
