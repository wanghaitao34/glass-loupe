// Render store screenshots (1366 x 768) of compose.html with headless Chrome over CDP.
//   1. serve the repo root on http://127.0.0.1:3079   2. node store/shots/capture.mjs
import { spawn } from "node:child_process";
import { writeFile, mkdtemp } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const CHROME = process.env.CHROME || "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome";
const BASE = process.env.BASE || "http://127.0.0.1:3079/store/shots/compose.html";
const PORT = 9333;
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

const prof = await mkdtemp(path.join(tmpdir(), "gl-shot-"));
const chrome = spawn(CHROME, ["--headless=new", `--remote-debugging-port=${PORT}`, `--user-data-dir=${prof}`, "--hide-scrollbars", "about:blank"], { stdio: "ignore" });
try {
  let targets;
  for (let i = 0; i < 50 && !targets; i++) {
    try { targets = await (await fetch(`http://127.0.0.1:${PORT}/json`)).json(); } catch { await sleep(200); }
  }
  const page = targets.find((t) => t.type === "page");
  const ws = new WebSocket(page.webSocketDebuggerUrl);
  await new Promise((r) => ws.addEventListener("open", r, { once: true }));
  let id = 0;
  const pending = new Map();
  ws.addEventListener("message", (m) => {
    const msg = JSON.parse(m.data);
    if (msg.id && pending.has(msg.id)) { pending.get(msg.id)(msg); pending.delete(msg.id); }
  });
  const send = (method, params = {}) => new Promise((r) => { const n = ++id; pending.set(n, r); ws.send(JSON.stringify({ id: n, method, params })); });

  await send("Emulation.setDeviceMetricsOverride", { width: 1366, height: 768, deviceScaleFactor: 1, mobile: false });
  for (const lang of ["en", "zh"]) {
    await send("Page.navigate", { url: `${BASE}?lang=${lang}` });
    let ok = false;
    for (let i = 0; i < 100 && !ok; i++) {
      await sleep(200);
      const r = await send("Runtime.evaluate", { expression: "document.body && document.body.dataset.ready === '1'", returnByValue: true });
      ok = r.result?.result?.value === true;
    }
    if (!ok) throw new Error(`${lang}: page never became ready`);
    await sleep(500);
    const shot = await send("Page.captureScreenshot", { format: "png", clip: { x: 0, y: 0, width: 1366, height: 768, scale: 1 } });
    const out = path.join(here, "..", `${lang}-1-overview.png`);
    await writeFile(out, Buffer.from(shot.result.data, "base64"));
    console.log("wrote", out);
  }
  ws.close();
} finally {
  chrome.kill();
}
