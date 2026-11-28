// Engine tests: node test/engine.test.mjs  (needs test/out/sample.pptx → npm run sample)
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import * as E from "../src/engine/glass-engine.js";
import { deps } from "./deck-utils.mjs";

const bytes = await readFile(new URL("./out/sample.pptx", import.meta.url));
let pass = 0;
const test = async (name, fn) => {
  await fn();
  pass++;
  console.log("✓", name);
};
const near = (a, b, eps = 1e-3) => assert.ok(Math.abs(a - b) < eps, `${a} ≉ ${b}`);
const open = async (data = bytes) => {
  const pkg = await E.openPackage(data, deps);
  return E.openSlide(pkg, 0);
};
const reopen = async (slide) => open(await E.savePackage(slide.pkg, slide, "uint8array"));

await test("finds the screenshot as source", async () => {
  const s = await open();
  const c = E.sourceCandidates(s);
  assert.equal(c.length, 1);
  assert.equal(c[0].name, "Screenshot");
  assert.equal(E.readLoupe(s), null);
});

await test("crop math: centred lens shows the middle 1/zoom of its footprint", async () => {
  const s = await open();
  const src = E.sourceCandidates(s)[0];
  const st = { cx: src.x + src.w / 2, cy: src.y + src.h / 2, w: src.w / 2, h: src.h / 2, zoom: 2 };
  const c = E.lensCrop(src, st);
  near(c.l, 0.375);
  near(c.r, 0.375);
  near(c.t, 0.375);
  near(c.b, 0.375);
});

await test("crop math honours an already-cropped, flipped source", async () => {
  const src = { x: 0, y: 0, w: 1000, h: 1000, crop: { l: 0.2, r: 0.2, t: 0, b: 0 }, flipH: true, flipV: false };
  const c = E.lensCrop(src, { cx: 250, cy: 500, w: 200, h: 200, zoom: 2 });
  // slide x 200..300 → f 0.2..0.3 → flipped 0.8..0.7 → u = 0.2 + f*0.6 → 0.62..0.68
  near(c.l, 0.62);
  near(1 - c.r, 0.68);
});

await test("apply → read round-trips geometry and look", async () => {
  const s = await open();
  const src = E.sourceCandidates(s)[0];
  const st = { ...E.defaultLoupe(src), cx: src.x + src.w * 0.3, cy: src.y + src.h * 0.4, zoom: 2.25, shape: "roundRect", radius: 0.3, w: 3e6, h: 1.8e6, edge: 0.9, brightness: 0.4 };
  E.applyLoupe(s, st);
  const r = E.readLoupe(await reopen(s));
  assert.equal(r.shape, "roundRect");
  near(r.radius, 0.3);
  near(r.zoom, 2.25, 0.01);
  near(r.cx, st.cx, 2);
  near(r.cy, st.cy, 2);
  near(r.w, 3e6, 2);
  near(r.h, 1.8e6, 2);
  near(r.edge, 0.9);
  near(r.brightness, 0.4);
  assert.equal(r.src, src.id);
});

await test("re-applying keeps layer ids and z-order, adds nothing", async () => {
  const s = await open();
  const src = E.sourceCandidates(s)[0];
  E.applyLoupe(s, E.defaultLoupe(src));
  const s2 = await reopen(s);
  const names = () =>
    [...s2.doc.getElementsByTagNameNS(E.NS.p, "cNvPr")].map((n) => `${n.getAttribute("id")}:${n.getAttribute("name")}`);
  const before = names();
  E.applyLoupe(s2, { ...E.readLoupe(s2), cx: src.x + 100000 });
  assert.deepEqual(names(), before);
  assert.deepEqual(
    before.filter((n) => n.includes(E.PREFIX)).map((n) => n.split(" ").pop()),
    E.LAYERS,
  );
});

await test("morph transition is written in schema order and read back", async () => {
  const s = await open();
  E.applyLoupe(s, E.defaultLoupe(E.sourceCandidates(s)[0]));
  E.setMorph(s, { durationMs: 1400, advanceAfterMs: 2000 });
  E.setMorph(s, { durationMs: 900 }); // replaces, never duplicates
  const s2 = await reopen(s);
  const t = E.readTransition(s2);
  assert.equal(t.morph, true);
  assert.equal(t.durationMs, 900);
  assert.equal(t.advanceAfterMs, null);
  const order = [...s2.doc.documentElement.childNodes].filter((n) => n.nodeType === 1).map((n) => n.localName);
  assert.deepEqual(order.slice(0, 3), ["cSld", "clrMapOvr", "AlternateContent"]);
  E.setAdvance(s2, 1500);
  assert.equal(E.readTransition(s2).advanceAfterMs, 1500);
});

await test("remove deletes every loupe layer", async () => {
  const s = await open();
  E.applyLoupe(s, E.defaultLoupe(E.sourceCandidates(s)[0]));
  E.removeLoupe(s);
  const s2 = await reopen(s);
  assert.equal(E.readLoupe(s2), null);
  assert.equal(E.sourceCandidates(s2).length, 1);
});

await test("collapsed loupe keeps centre, size and look, only sets scale", async () => {
  const st = { ...E.DEFAULTS, cx: 5e6, cy: 3e6, w: 2e6, h: 2e6 };
  const c = E.collapsedLoupe(st);
  assert.equal(c.cx, st.cx);
  assert.equal(c.w, st.w); // full size kept; drawn at `scale`
  assert.equal(c.hidden, true);
  assert.equal(c.scale, E.HIDDEN_SCALE);
  assert.equal(c.brightness, st.brightness); // look kept; the veil is simply not drawn
});

await test("presets: only 清透 / 磨砂, matched exactly, custom matches none", async () => {
  assert.deepEqual(Object.keys(E.PRESETS), ["clear", "frost"]);
  assert.equal(E.matchPreset(E.DEFAULTS), "clear");
  assert.equal(E.matchPreset({ ...E.DEFAULTS, ...E.PRESETS.frost }), "frost");
  assert.equal(E.matchPreset({ ...E.DEFAULTS, edge: 0.26 }), null);
  assert.equal(E.matchPreset({ ...E.DEFAULTS, ...E.PRESETS.frost, prism: 0.59 }), null);
});

await test("hidden pages: opaque 1× lens at half size, decorations/veil/shadow transparent, no soft edge", async () => {
  const s = await open();
  const src = E.sourceCandidates(s)[0];
  const st = { ...E.defaultLoupe(src, E.PRESETS.frost), zoom: 2 };
  E.applyLoupe(s, E.collapsedLoupe(st));
  const s2 = await reopen(s);
  assert.equal(s2.doc.getElementsByTagNameNS(E.NS.a, "softEdge").length, 0);
  assert.equal(s2.doc.getElementsByTagNameNS(E.NS.a, "alphaModFix").length, 0); // lens stays opaque
  const layer = (L) =>
    [...s2.doc.getElementsByTagNameNS(E.NS.p, "cNvPr")].find((n) => n.getAttribute("name") === `${E.PREFIX} ${L}`).parentNode.parentNode;
  // every colour on the glass layers, the lens outline/shadows and the veil is fully transparent
  for (const L of ["Dim", "Edge", "Shine", "Prism", "Rim"]) {
    for (const a of layer(L).getElementsByTagNameNS(E.NS.a, "alpha")) assert.equal(a.getAttribute("val"), "0", L);
  }
  for (const a of layer("Lens").getElementsByTagNameNS(E.NS.a, "alpha")) assert.equal(a.getAttribute("val"), "0", "lens fx");
  // the lens is drawn at HIDDEN_SCALE and shows the area under it at 1× (same image span as its footprint)
  const lens = E.sourceCandidates(s2).length && s2.pictures.find((p) => p.name === `${E.PREFIX} Lens`);
  near(lens.w, st.w * E.HIDDEN_SCALE, 2);
  near(((1 - lens.crop.l - lens.crop.r) * src.w), lens.w, 2);
  // read back: full size, real zoom and look, hidden
  const r = E.readLoupe(s2);
  assert.equal(r.hidden, true);
  near(r.w, st.w, 4);
  near(r.zoom, 2);
  assert.equal(E.matchPreset(r), "frost");
  near(r.brightness, st.brightness);
  // making it visible again restores the real keyframe
  E.applyLoupe(s2, E.visibleLoupe(r));
  const r3 = E.readLoupe(await reopen(s2));
  assert.equal(r3.hidden, false);
  near(r3.zoom, 2, 0.01);
  near(r3.w, st.w, 2);
});

// ---------------------------------------------------------------- rotated sources
// Phone photos land in PowerPoint as raw landscape pixels in a frame rotated 90°.
const rotateSource = (slide, deg) => {
  const src = E.sourceCandidates(slide)[0];
  const xfrm = src.el.getElementsByTagNameNS(E.NS.a, "xfrm").item(0);
  xfrm.setAttribute("rot", String(deg * 60000));
  return src;
};
const lensXfrm = (slide, layer = "Lens") => {
  const el = [...slide.doc.getElementsByTagNameNS(E.NS.p, "cNvPr")].find((c) => c.getAttribute("name") === `${E.PREFIX} ${layer}`);
  const x = el.parentNode.parentNode.getElementsByTagNameNS(E.NS.a, "xfrm").item(0);
  const off = x.getElementsByTagNameNS(E.NS.a, "off").item(0), ext = x.getElementsByTagNameNS(E.NS.a, "ext").item(0);
  return { rot: Number(x.getAttribute("rot") || 0), x: +off.getAttribute("x"), y: +off.getAttribute("y"), w: +ext.getAttribute("cx"), h: +ext.getAttribute("cy") };
};

await test("visual box of a 90° frame swaps width and height about the centre", async () => {
  const b = E.visualBox({ x: 0, y: 0, w: 2000, h: 1000, rot: 90 });
  near(b.x, 500); near(b.y, -500); near(b.w, 1000); near(b.h, 2000);
  const b0 = E.visualBox({ x: 10, y: 20, w: 30, h: 40 });
  near(b0.x, 10); near(b0.w, 30);
});

await test("crop math maps on-screen lens into a 90°-rotated source's local frame", async () => {
  const src = { x: 0, y: 0, w: 2000, h: 1000, rot: 90, crop: { l: 0, r: 0, t: 0, b: 0 }, flipH: false, flipV: false };
  // 500 EMU below the centre on screen = 500 EMU right of centre in the local (unrotated) frame.
  const c = E.lensCrop(src, { cx: 1000, cy: 1000, w: 200, h: 400, zoom: 2 });
  near(c.l, 0.7); near(c.r, 0.2); near(c.t, 0.45); near(c.b, 0.45);
  const c270 = E.lensCrop({ ...src, rot: 270 }, { cx: 1000, cy: 1000, w: 200, h: 400, zoom: 2 });
  near(c270.l, 0.2); near(c270.r, 0.7);
});

await test("rotated source: lens + veil take its rotation, read back in screen space", async () => {
  const s = await open();
  const src = rotateSource(s, 90);
  s.pictures = undefined;
  const s2 = await reopen(s);
  const src2 = E.sourceCandidates(s2)[0];
  assert.equal(src2.rot, 90);
  near(src2.box.w, src.h, 2); near(src2.box.h, src.w, 2);
  const st = { ...E.defaultLoupe(src2), shape: "roundRect", w: 1.2e6, h: 0.6e6, zoom: 2 };
  E.applyLoupe(s2, st);
  const s3 = await reopen(s2);
  const L = lensXfrm(s3);
  assert.equal(L.rot, 5400000);
  near(L.w, 0.6e6, 2); near(L.h, 1.2e6, 2); // local frame: w/h swapped
  near(L.x + L.w / 2, st.cx, 2); near(L.y + L.h / 2, st.cy, 2);
  assert.equal(lensXfrm(s3, "Dim").rot, 5400000);
  assert.equal(lensXfrm(s3, "Edge").rot, 0); // glass decorations stay upright
  const r = E.readLoupe(s3);
  near(r.w, 1.2e6, 2); near(r.h, 0.6e6, 2);
  near(r.zoom, 2, 0.01);
});

await test("EXIF orientation is reset to 1 (little- and big-endian), other bytes untouched", async () => {
  const jpeg = (le) => {
    const w16 = (v) => (le ? [v & 255, v >> 8] : [v >> 8, v & 255]);
    const w32 = (v) => (le ? [v & 255, (v >> 8) & 255, (v >> 16) & 255, v >>> 24] : [v >>> 24, (v >> 16) & 255, (v >> 8) & 255, v & 255]);
    const tiff = [...(le ? [0x49, 0x49] : [0x4d, 0x4d]), ...w16(42), ...w32(8), ...w16(1), ...w16(0x0112), ...w16(3), ...w32(1), ...w16(6), 0, 0, ...w32(0)];
    const body = [0x45, 0x78, 0x69, 0x66, 0, 0, ...tiff];
    const len = body.length + 2;
    return Uint8Array.from([0xff, 0xd8, 0xff, 0xe1, len >> 8, len & 255, ...body, 0xff, 0xda, 0, 2, 0xff, 0xd9]);
  };
  for (const le of [true, false]) {
    const inp = jpeg(le);
    const out = E.withoutExifOrientation(inp);
    const at = 4 + 2 + 6 + 8 + 2 + 8; // value of the first IFD entry
    assert.deepEqual([...out.slice(at, at + 2)], le ? [1, 0] : [0, 1]);
    assert.deepEqual([...inp.slice(at, at + 2)], le ? [6, 0] : [0, 6]); // input not mutated
    assert.equal(out.length, inp.length);
  }
  const png = Uint8Array.from([0x89, 0x50, 0x4e, 0x47]);
  assert.equal(E.withoutExifOrientation(png), png);
});

console.log(`\n${pass} tests passed`);
