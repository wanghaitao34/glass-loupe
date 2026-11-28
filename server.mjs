// Tiny HTTPS static server for the Glass Loupe add-in (localhost only, no deps).
import https from "node:https";
import { readFile, stat } from "node:fs/promises";
import path from "node:path";
import os from "node:os";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const PORT = Number(process.env.GLASS_LOUPE_PORT || 3077);
const ROOT = path.resolve(process.env.GLASS_LOUPE_WWW || path.join(here, "src"));
const CERTS = process.env.GLASS_LOUPE_CERTS || path.join(os.homedir(), "Library/Application Support/GlassLoupe/certs");

const TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".mjs": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".ico": "image/x-icon",
  ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
};

const [key, cert] = await Promise.all([
  readFile(path.join(CERTS, "localhost.key")),
  readFile(path.join(CERTS, "localhost.crt")),
]);

const log = (req, code) => console.log(`${new Date().toISOString()} ${code} ${req.method} ${req.url}`);

const handler = async (req, res) => {
    try {
      const url = new URL(req.url, "https://localhost");
      let rel = decodeURIComponent(url.pathname);
      if (rel.endsWith("/")) rel += "taskpane.html";
      const file = path.resolve(ROOT, "." + rel);
      if (!file.startsWith(ROOT + path.sep)) throw Object.assign(new Error("forbidden"), { code: 403 });
      const info = await stat(file);
      if (!info.isFile()) throw Object.assign(new Error("not found"), { code: 404 });
      res.writeHead(200, {
        "Content-Type": TYPES[path.extname(file).toLowerCase()] || "application/octet-stream",
        "Cache-Control": "no-cache",
      });
      res.end(await readFile(file));
      log(req, 200);
    } catch (e) {
      const code = e.code === 403 ? 403 : 404;
      log(req, code);
      res.writeHead(code, { "Content-Type": "text/plain; charset=utf-8" });
      res.end(code === 403 ? "Forbidden" : "Not found");
    }
};

// "localhost" may resolve to IPv4 or IPv6 – listen on both loopbacks only.
for (const host of ["127.0.0.1", "::1"]) {
  https
    .createServer({ key, cert }, handler)
    .on("error", (e) => console.warn(`listen ${host}:${PORT} failed: ${e.message}`))
    .listen(PORT, host, () => console.log(`Glass Loupe add-in on https://${host.includes(":") ? `[${host}]` : host}:${PORT}/  (root ${ROOT})`));
}
