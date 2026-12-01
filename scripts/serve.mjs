// Serve the web version for development: node scripts/serve.mjs  ->  http://localhost:5173
import http from "node:http"; import fs from "node:fs"; import path from "node:path"; import url from "node:url";
const root = path.join(path.dirname(url.fileURLToPath(import.meta.url)), "..", "web");
const types = { ".html": "text/html", ".js": "text/javascript", ".css": "text/css", ".png": "image/png", ".svg": "image/svg+xml", ".json": "application/json" };
http.createServer((req, res) => {
  const p = path.normalize(path.join(root, decodeURIComponent(new URL(req.url, "http://x").pathname)));
  const file = p.startsWith(root) && fs.existsSync(p) && fs.statSync(p).isDirectory() ? path.join(p, "index.html") : p;
  if (!file.startsWith(root) || !fs.existsSync(file)) { res.writeHead(404).end("Not found"); return; }
  res.writeHead(200, { "Content-Type": types[path.extname(file)] || "application/octet-stream" });
  fs.createReadStream(file).pipe(res);
}).listen(5173, () => console.log("OneHive web version: http://localhost:5173"));
