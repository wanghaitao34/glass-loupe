// Build test/out/demo.pptx: a multi-keyframe glass-loupe deck from sample.pptx,
// exactly the way the add-in writes slides (same engine).
import { readFile, writeFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import path from "node:path";
import * as E from "../src/engine/glass-engine.js";
import { deps, cloneFirstSlide } from "./deck-utils.mjs";

const here = path.dirname(fileURLToPath(import.meta.url));
const sample = await readFile(path.join(here, "out/sample.pptx"));

// Points of interest in screenshot pixels (2400×1500 image).
const IMG_W = 2400, IMG_H = 1500;
const POIS = {
  card: [790, 480],
  chart: [1120, 900],
  list: [1880, 900],
  sidebar: [380, 330],
};

const plan = [
  { poi: "card", collapsed: true },
  { poi: "card", morph: true },
  { poi: "chart", morph: true },
  { poi: "list", morph: true, zoom: 2.2, brightness: -0.55 },
  { poi: "list", morph: true, collapsed: true },
  { poi: "sidebar", morph: true, shape: "roundRect", w: 0.5, h: 0.3, radius: 0.25, brightness: 0.45, preset: "frost" },
  { poi: "chart", morph: true, shape: "roundRect", w: 0.5, h: 0.3, radius: 0.25, brightness: 0.45, preset: "frost" },
];

const bytes = await cloneFirstSlide(sample, plan.length);
const pkg = await E.openPackage(bytes, deps);
const slides = [];
for (let i = 0; i < plan.length; i++) {
  const step = plan[i];
  const slide = await E.openSlide(pkg, i);
  const src = E.sourceCandidates(slide)[0];
  const [px, py] = POIS[step.poi];
  let st = E.defaultLoupe(src, E.PRESETS[step.preset || "clear"]);
  st.cx = src.x + (px / IMG_W) * src.w;
  st.cy = src.y + (py / IMG_H) * src.h;
  if (step.shape) st.shape = step.shape;
  if (step.radius != null) st.radius = step.radius;
  if (step.w) st.w = Math.round(src.h * step.w);
  if (step.h) st.h = Math.round(src.h * step.h);
  if (step.zoom) st.zoom = step.zoom;
  if (step.brightness != null) st.brightness = step.brightness;
  if (step.collapsed) st = E.collapsedLoupe(st);
  E.applyLoupe(slide, st);
  if (step.morph) E.setMorph(slide, { durationMs: 1200 });
  slides.push(slide);
}
const out = await E.savePackage(pkg, slides, "nodebuffer");
const outPath = path.join(here, "out/demo.pptx");
await writeFile(outPath, out);
console.log("wrote", outPath, (out.length / 1024).toFixed(0) + " KB");
