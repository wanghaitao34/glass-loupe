// 3 slides: grow-in page → full loupe → shrink-out page (long Morph to inspect frames).
import { readFile, writeFile } from "node:fs/promises";
import * as E from "../src/engine/glass-engine.js";
import { deps, cloneFirstSlide } from "./deck-utils.mjs";
const dur = Number(process.argv[2] || 3000);
const bytes = await cloneFirstSlide(await readFile(new URL("./out/sample.pptx", import.meta.url)), 3);
const pkg = await E.openPackage(bytes, deps);
const slides = [];
for (let i = 0; i < 3; i++) {
  const s = await E.openSlide(pkg, i);
  const src = E.sourceCandidates(s)[0];
  const st = E.defaultLoupe(src, E.PRESETS.frost);
  st.cx = src.x + (1880 / 2400) * src.w;
  st.cy = src.y + (900 / 1500) * src.h;
  E.applyLoupe(s, i === 1 ? st : E.collapsedLoupe(st));
  if (i > 0) E.setMorph(s, { durationMs: dur });
  slides.push(s);
}
await writeFile(new URL("./out/intro-test.pptx", import.meta.url), await E.savePackage(pkg, slides, "nodebuffer"));
console.log("ok");
