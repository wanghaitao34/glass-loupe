// 2-slide deck with a long Morph so mid-transition frames can be inspected.
import { readFile, writeFile } from "node:fs/promises";
import * as E from "../src/engine/glass-engine.js";
import { deps, cloneFirstSlide } from "./deck-utils.mjs";
const dur = Number(process.argv[2] || 8000);
const bytes = await cloneFirstSlide(await readFile(new URL("./out/sample.pptx", import.meta.url)), 2);
const pkg = await E.openPackage(bytes, deps);
const pts = [[790, 480], [1880, 900]];
const slides = [];
for (let i = 0; i < 2; i++) {
  const s = await E.openSlide(pkg, i);
  const src = E.sourceCandidates(s)[0];
  const st = E.defaultLoupe(src);
  st.cx = src.x + (pts[i][0] / 2400) * src.w;
  st.cy = src.y + (pts[i][1] / 1500) * src.h;
  E.applyLoupe(s, st);
  if (i === 1) E.setMorph(s, { durationMs: dur });
  slides.push(s);
}
await writeFile(new URL("./out/morph-test.pptx", import.meta.url), await E.savePackage(pkg, slides, "nodebuffer"));
console.log("ok");
