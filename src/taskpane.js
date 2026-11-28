// Glass Loupe · task pane (PowerPoint for Mac / Windows / Web)
import * as E from "./engine/glass-engine.js";
import { LoupePreview } from "./engine/preview.js";
import { t, setLanguage, applyDom, engineMsg } from "./i18n.js";

const $ = (id) => document.getElementById(id);
const deps = () => ({ JSZip: window.JSZip, DOMParser: window.DOMParser, XMLSerializer: window.XMLSerializer });
const EMU_PT = E.EMU_PER_PT;
const LOOK_KEYS = ["shape", "radius", "zoom", "brightness", "dimScope", "edge", "shine", "prism", "shadow", "rim"];

const store = {
  get(k, d) {
    try {
      const v = localStorage.getItem("glassloupe:" + k);
      return v == null ? d : JSON.parse(v);
    } catch {
      return d;
    }
  },
  set(k, v) {
    try {
      localStorage.setItem("glassloupe:" + k, JSON.stringify(v));
    } catch {
      /* storage unavailable – fine */
    }
  },
};

const settings = {
  durationSec: store.get("durationSec", 1.0),
  morphOnApply: store.get("morphOnApply", false),
  autoAdvance: store.get("autoAdvance", false),
  advanceSec: store.get("advanceSec", 1.5),
};

const ctx = {
  demo: false,
  slideId: null, // Office slide id ("267#…")
  slideNo: 0,
  data: null, // exported package (base64 string or bytes)
  full: false, // data is the whole presentation (fallback path)
  slide: null, // engine slide
  sources: [],
  src: null,
  image: null,
  imageUrl: null,
  state: null,
  hadLoupe: false,
  transition: null,
  dirty: false,
  busy: false,
};

let preview;

// ---------------------------------------------------------------- utilities
function setStatus(text, kind = "") {
  const el = $("status");
  el.textContent = text;
  el.className = "status" + (kind ? " " + kind : "");
}
function setBusy(on, text = t("busy")) {
  ctx.busy = on;
  $("busy").hidden = !on;
  $("busyText").textContent = text;
}
function errText(e) {
  if (!e) return t("unknownError");
  const dbg = e.debugInfo ? ` (${e.debugInfo.code || ""}${e.debugInfo.message ? ": " + e.debugInfo.message : ""})` : "";
  return engineMsg(e.message || String(e)) + dbg;
}
function lastLook() {
  return store.get("look", {});
}
function rememberLook() {
  if (!ctx.state) return;
  const look = {};
  for (const k of LOOK_KEYS) look[k] = ctx.state[k];
  store.set("look", look);
}
const fmtPct = (v) => `${Math.round(v)}%`;

// ---------------------------------------------------------------- controls
// Lens size is relative to the picture as it appears on the slide (its frame may be rotated).
const boxOf = (src) => src.box || src;
const SLIDERS = {
  size: { get: (s, src) => (s.w / boxOf(src).h) * 100, set: (s, v, src) => { s.w = s.h = (v / 100) * boxOf(src).h; }, fmt: fmtPct },
  width: { get: (s, src) => (s.w / boxOf(src).w) * 100, set: (s, v, src) => { s.w = (v / 100) * boxOf(src).w; }, fmt: fmtPct },
  height: { get: (s, src) => (s.h / boxOf(src).h) * 100, set: (s, v, src) => { s.h = (v / 100) * boxOf(src).h; }, fmt: fmtPct },
  radius: { get: (s) => s.radius * 100, set: (s, v) => { s.radius = v / 100; }, fmt: (v) => `${Math.round(v * 2)}%` },
  zoom: { get: (s) => s.zoom, set: (s, v) => { s.zoom = v; }, fmt: (v) => `${Number(v).toFixed(2)}×` },
  brightness: {
    get: (s) => s.brightness * 100,
    set: (s, v) => { s.brightness = v / 100; },
    fmt: (v) => (Math.abs(v) < 1 ? t("brightNone") : v < 0 ? t("brightDark", { n: Math.round(-v) }) : t("brightLight", { n: Math.round(v) })),
  },
  edge: { get: (s) => s.edge * 100, set: (s, v) => { s.edge = v / 100; }, fmt: (v) => Math.round(v) },
  shine: { get: (s) => s.shine * 100, set: (s, v) => { s.shine = v / 100; }, fmt: (v) => Math.round(v) },
  prism: { get: (s) => s.prism * 100, set: (s, v) => { s.prism = v / 100; }, fmt: (v) => Math.round(v) },
  rim: { get: (s) => s.rim * 100, set: (s, v) => { s.rim = v / 100; }, fmt: (v) => Math.round(v) },
  shadow: { get: (s) => s.shadow * 100, set: (s, v) => { s.shadow = v / 100; }, fmt: (v) => Math.round(v) },
};

function output(id, text) {
  const o = document.querySelector(`output[for="${id}"]`);
  if (o) o.textContent = text;
}

/** Highlight 清透 / 磨砂 only while the five glass parameters match that preset exactly. */
function syncPresetChips() {
  const on = E.matchPreset(ctx.state);
  for (const b of $("presets").querySelectorAll("button")) {
    const sel = b.dataset.preset === on;
    b.classList.toggle("on", sel);
    b.setAttribute("aria-pressed", String(sel));
  }
}

function syncControls() {
  const s = ctx.state;
  const src = ctx.src;
  syncPresetChips();
  if (s && src) {
    for (const [id, def] of Object.entries(SLIDERS)) {
      const v = def.get(s, src);
      $(id).value = v;
      output(id, def.fmt(Number($(id).value)));
    }
    for (const b of $("shape").querySelectorAll("button")) b.classList.toggle("on", b.dataset.v === s.shape);
    for (const b of $("dimScope").querySelectorAll("button")) b.classList.toggle("on", b.dataset.v === s.dimScope);
    for (const el of document.querySelectorAll("[data-only]")) el.hidden = el.dataset.only !== s.shape;
  }
  $("duration").value = settings.durationSec;
  output("duration", t("seconds", { n: Number(settings.durationSec).toFixed(1) }));
  $("morphOnApply").checked = settings.morphOnApply;
  $("autoAdvance").checked = settings.autoAdvance;
  $("advanceSec").value = settings.advanceSec;
}

function edited({ look = false } = {}) {
  ctx.dirty = true;
  preview.setState(ctx.state);
  if (look) rememberLook();
}

function bindControls() {
  for (const [id, def] of Object.entries(SLIDERS)) {
    $(id).addEventListener("input", (e) => {
      if (!ctx.state || !ctx.src) return;
      def.set(ctx.state, Number(e.target.value), ctx.src);
      output(id, def.fmt(Number(e.target.value)));
      if (E.PRESET_KEYS.includes(id)) syncPresetChips();
      edited({ look: LOOK_KEYS.includes(id) });
    });
  }
  $("shape").addEventListener("click", (e) => {
    const v = e.target.closest("button")?.dataset.v;
    const s = ctx.state;
    if (!v || !s || s.shape === v) return;
    if (v === "roundRect") {
      const d = s.w;
      s.w = d * 1.3;
      s.h = d * 0.72;
    } else {
      s.w = s.h = Math.sqrt(s.w * s.h);
    }
    s.shape = v;
    syncControls();
    edited({ look: true });
  });
  $("dimScope").addEventListener("click", (e) => {
    const v = e.target.closest("button")?.dataset.v;
    if (!v || !ctx.state) return;
    ctx.state.dimScope = v;
    syncControls();
    edited({ look: true });
  });
  $("presets").addEventListener("click", (e) => {
    const p = E.PRESETS[e.target.closest("button")?.dataset.preset];
    if (!p || !ctx.state) return;
    Object.assign(ctx.state, p);
    syncControls();
    edited({ look: true });
  });
  $("duration").addEventListener("input", (e) => {
    settings.durationSec = Number(e.target.value);
    store.set("durationSec", settings.durationSec);
    output("duration", t("seconds", { n: settings.durationSec.toFixed(1) }));
  });
  $("morphOnApply").addEventListener("change", (e) => {
    settings.morphOnApply = e.target.checked;
    store.set("morphOnApply", settings.morphOnApply);
  });
  $("autoAdvance").addEventListener("change", (e) => {
    settings.autoAdvance = e.target.checked;
    store.set("autoAdvance", settings.autoAdvance);
  });
  $("advanceSec").addEventListener("change", (e) => {
    settings.advanceSec = Math.max(0, Number(e.target.value) || 0);
    store.set("advanceSec", settings.advanceSec);
  });
  $("source").addEventListener("change", async (e) => {
    const src = ctx.sources.find((p) => p.id === e.target.value);
    if (src) await useSource(src, { keepGeometry: false });
  });
  $("reload").addEventListener("click", () => loadCurrent({ force: true }));
  $("apply").addEventListener("click", () => run("apply"));
  $("keyframe").addEventListener("click", () => run("keyframe"));
  $("intro").addEventListener("click", () => run("intro"));
  $("outro").addEventListener("click", () => run("outro"));
  $("remove").addEventListener("click", () => run("remove"));
}

function enableActions(on) {
  $("controls").inert = !on;
  for (const id of ["apply", "keyframe", "intro", "outro"]) $(id).disabled = !on || ctx.demo;
  $("remove").disabled = !on || ctx.demo || !ctx.hadLoupe;
}

// ---------------------------------------------------------------- loading
async function loadImage(slide, pic) {
  if (ctx.imageUrl) URL.revokeObjectURL(ctx.imageUrl);
  ctx.imageUrl = null;
  const media = await E.getPictureImage(slide, pic);
  if (!media) return null;
  // PowerPoint ignores EXIF orientation (it rotates the frame instead) – decode the raw pixels too.
  const bytes = media.mime === "image/jpeg" ? E.withoutExifOrientation(media.bytes) : media.bytes;
  const url = URL.createObjectURL(new Blob([bytes], { type: media.mime }));
  ctx.imageUrl = url;
  const img = new Image();
  img.src = url;
  try {
    await img.decode();
    return img;
  } catch {
    return null; // e.g. EMF/TIFF – preview shows a placeholder, output still works
  }
}

async function useSource(src, { keepGeometry }) {
  ctx.src = src;
  if (!ctx.state || !keepGeometry) {
    const look = ctx.state ? Object.fromEntries(LOOK_KEYS.map((k) => [k, ctx.state[k]])) : lastLook();
    ctx.state = E.defaultLoupe(src, look);
  }
  ctx.state.src = src.id;
  ctx.image = await loadImage(ctx.slide, src);
  preview.setScene({ slideSize: ctx.slide.pkg.slideSize, src, image: ctx.image });
  preview.setState(ctx.state);
  $("source").value = src.id;
  syncControls();
}

function fillSourceList() {
  const sel = $("source");
  sel.innerHTML = "";
  ctx.sources.forEach((p, i) => {
    const o = document.createElement("option");
    o.value = p.id;
    o.textContent = `${p.name || t("pictureN", { n: i + 1 })} (${Math.round(boxOf(p).w / EMU_PT)}×${Math.round(boxOf(p).h / EMU_PT)} pt)`;
    sel.appendChild(o);
  });
  $("sourceRow").hidden = ctx.sources.length < 2;
}

/** Load an exported package into the pane. */
async function loadPackage(data, which, { selectedShapes = [] } = {}) {
  const pkg = await E.openPackage(data, deps());
  const slide = await E.openSlide(pkg, which);
  ctx.slide = slide;
  ctx.sources = E.sourceCandidates(slide);
  ctx.transition = E.readTransition(slide);
  const existing = E.readLoupe(slide);
  ctx.hadLoupe = !!existing;
  fillSourceList();

  if (!ctx.sources.length) {
    ctx.src = null;
    ctx.state = null;
    preview.setScene({ slideSize: pkg.slideSize, src: null, image: null });
    preview.setState(null);
    enableActions(false);
    $("remove").disabled = ctx.demo || !ctx.hadLoupe;
    setStatus(t("noPicture", { n: ctx.slideNo }), "err");
    return;
  }

  // Which picture to magnify: the existing loupe's source, else a selected picture, else the largest.
  const picked = selectedShapes
    .map((sh) =>
      ctx.sources.find(
        (p) => p.name === sh.name && Math.abs(p.x / EMU_PT - sh.left) < 2 && Math.abs(p.y / EMU_PT - sh.top) < 2,
      ),
    )
    .find(Boolean);
  const src = (existing && ctx.sources.find((p) => p.id === existing.src)) || picked || ctx.sources[0];
  ctx.state = existing ? { ...existing } : null;
  await useSource(src, { keepGeometry: !!existing });
  ctx.dirty = false;
  enableActions(true);

  const tn = ctx.transition;
  const tr = tn.morph ? t("morphOn", { s: ((tn.durationMs || 1000) / 1000).toFixed(1) }) : t("morphOff");
  setStatus(
    existing
      ? existing.hidden
        ? t("stHidden", { n: ctx.slideNo, tr })
        : t("stExisting", { n: ctx.slideNo, z: existing.zoom.toFixed(2), tr })
      : t("stNew", { n: ctx.slideNo }),
    existing ? "ok" : "",
  );
}

async function exportSlide(context, slide) {
  if (Office.context.requirements.isSetSupported("PowerPointApi", "1.8")) {
    const r = slide.exportAsBase64();
    await context.sync();
    return { data: r.value, which: 0, full: false };
  }
  const bytes = await wholeFile();
  return { data: bytes, which: String(parseInt(slide.id, 10)), full: true };
}

function wholeFile() {
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4 * 1024 * 1024 }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) return reject(res.error);
      const file = res.value;
      const parts = [];
      let i = 0;
      const next = () =>
        file.getSliceAsync(i, (r) => {
          if (r.status !== Office.AsyncResultStatus.Succeeded) {
            file.closeAsync();
            return reject(r.error);
          }
          parts.push(r.value.data);
          if (++i < file.sliceCount) next();
          else {
            file.closeAsync();
            const len = parts.reduce((n, p) => n + p.length, 0);
            const out = new Uint8Array(len);
            let o = 0;
            for (const p of parts) {
              out.set(p, o);
              o += p.length;
            }
            resolve(out);
          }
        });
      next();
    });
  });
}

let loadSeq = 0;
async function loadCurrent({ force = false } = {}) {
  if (ctx.demo || ctx.busy) return;
  const seq = ++loadSeq;
  try {
    await PowerPoint.run(async (context) => {
      const P = context.presentation;
      const selSlides = P.getSelectedSlides();
      selSlides.load("items/id");
      const selShapes = P.getSelectedShapes();
      selShapes.load("items/name,items/left,items/top");
      const all = P.slides;
      all.load("items/id");
      await context.sync();
      if (seq !== loadSeq) return;
      const slide = selSlides.items[0];
      if (!slide) {
        setStatus(t("selectSlide"));
        enableActions(false);
        return;
      }
      const shapes = selShapes.items.map((s) => ({ name: s.name, left: s.left, top: s.top }));
      const same = slide.id === ctx.slideId;
      if (same && !force && ctx.dirty) {
        // Unsaved edits: only follow a newly selected source picture.
        const pick = ctx.sources.find((p) =>
          shapes.some((sh) => p.name === sh.name && Math.abs(p.x / EMU_PT - sh.left) < 2 && Math.abs(p.y / EMU_PT - sh.top) < 2),
        );
        if (pick && pick !== ctx.src) await useSource(pick, { keepGeometry: false });
        return;
      }
      if (!same) setStatus(t("reading"));
      const exp = await exportSlide(context, slide);
      if (seq !== loadSeq) return;
      ctx.slideId = slide.id;
      ctx.slideNo = all.items.findIndex((s) => s.id === slide.id) + 1;
      ctx.data = exp.data;
      ctx.full = exp.full;
      ctx.which = exp.which;
      await loadPackage(exp.data, exp.which, { selectedShapes: shapes });
    });
  } catch (e) {
    console.error(e);
    setStatus(t("readFailed") + errText(e), "err");
  }
}

// ---------------------------------------------------------------- writing
async function variant(mutate) {
  const pkg = await E.openPackage(ctx.data, deps());
  const slide = await E.openSlide(pkg, ctx.which);
  mutate(slide);
  return E.savePackage(pkg, slide, "base64");
}

/**
 * Insert `datas` (in order) right after the current slide; optionally delete the
 * current slide; then select `select` (index into inserted, or "current").
 */
async function commit(datas, { replace, select }) {
  await PowerPoint.run(async (context) => {
    const P = context.presentation;
    let target = ctx.slideId;
    const inserted = [];
    for (const d of datas) {
      const opts = { formatting: "UseDestinationTheme", targetSlideId: target };
      if (ctx.full) opts.sourceSlideIds = [ctx.slideId];
      P.insertSlidesFromBase64(d, opts);
      await context.sync();
      const all = P.slides;
      all.load("items/id");
      await context.sync();
      const i = all.items.findIndex((s) => s.id === target);
      const next = all.items[i + 1];
      if (i < 0 || !next) throw new Error(t("locateFailed"));
      target = next.id;
      inserted.push(target);
    }
    if (replace) {
      P.slides.getItem(ctx.slideId).delete();
      await context.sync();
    }
    const selId = select === "current" ? ctx.slideId : inserted[select];
    if (selId) {
      P.setSelectedSlides([selId]);
      await context.sync();
    }
  });
}

async function run(op) {
  if (!ctx.state || !ctx.src || ctx.busy) return;
  const dur = Math.round(settings.durationSec * 1000);
  const adv = settings.autoAdvance ? Math.round(settings.advanceSec * 1000) : null;
  // `st` keeps a grow-in / shrink-out page hidden when that page itself is re-applied;
  // every visible keyframe is written from `visible`.
  const st = { ...ctx.state, src: ctx.src.id };
  const visible = E.visibleLoupe(st);
  const main = (s, state = st) => {
    E.applyLoupe(s, state);
    if (settings.morphOnApply) E.setMorph(s, { durationMs: dur, advanceAfterMs: adv });
    else if (adv != null) E.setAdvance(s, adv);
  };
  const labels = {
    apply: t("opApply"),
    keyframe: t("opKeyframe"),
    intro: t("opIntro"),
    outro: t("opOutro"),
    remove: t("opRemove"),
  };
  setBusy(true, labels[op]);
  try {
    if (op === "apply") {
      await commit([await variant(main)], { replace: true, select: 0 });
    } else if (op === "keyframe") {
      const d = await variant((s) => {
        E.applyLoupe(s, visible);
        E.setMorph(s, { durationMs: dur, advanceAfterMs: adv });
      });
      await commit([d], { replace: false, select: 0 });
    } else if (op === "intro") {
      const pre = await variant((s) => {
        E.applyLoupe(s, E.collapsedLoupe(visible));
        if (adv != null) E.setAdvance(s, adv);
      });
      const cur = await variant((s) => {
        E.applyLoupe(s, visible);
        E.setMorph(s, { durationMs: dur, advanceAfterMs: adv });
      });
      await commit([pre, cur], { replace: true, select: 1 });
    } else if (op === "outro") {
      const cur = await variant((s) => main(s, visible));
      const post = await variant((s) => {
        E.applyLoupe(s, E.collapsedLoupe(visible));
        E.setMorph(s, { durationMs: dur, advanceAfterMs: adv });
      });
      await commit([cur, post], { replace: true, select: 0 });
    } else if (op === "remove") {
      await commit([await variant((s) => E.removeLoupe(s))], { replace: true, select: 0 });
    }
    ctx.slideId = null;
    setBusy(false);
    await loadCurrent({ force: true });
    const done = {
      apply: t("doneApply"),
      keyframe: t("doneKeyframe"),
      intro: t("doneIntro"),
      outro: t("doneOutro"),
      remove: t("doneRemove"),
    }[op];
    setStatus(done, "ok");
  } catch (e) {
    console.error(e);
    setBusy(false);
    setStatus(t("failed") + errText(e), "err");
  }
}

// ---------------------------------------------------------------- boot
const IS_MAC = (() => {
  try {
    if (window.Office?.context?.platform) return Office.context.platform === Office.PlatformType.Mac;
  } catch {
    /* not in Office */
  }
  return /Mac|iPhone|iPad/i.test(navigator.platform || navigator.userAgent);
});

function setupCommon() {
  $("hint").textContent = t(IS_MAC() ? "hintMac" : "hintWin");
  preview = new LoupePreview($("preview"), {
    onChange: (st) => {
      ctx.state = st;
      ctx.dirty = true;
      syncControls();
    },
  });
  bindControls();
  syncControls();
}

async function startDemo() {
  ctx.demo = true;
  setupCommon();
  try {
    const res = await fetch("assets/demo.pptx");
    if (!res.ok) throw new Error(res.statusText);
    ctx.slideNo = 1;
    await loadPackage(new Uint8Array(await res.arrayBuffer()), 0);
    setStatus(t("demo"));
  } catch (e) {
    setStatus(t("openInPpt"), "err");
  }
}

function start() {
  applyDom();
  if (!window.Office) return startDemo();
  Office.onReady((info) => {
    try {
      if (Office.context?.displayLanguage) setLanguage(Office.context.displayLanguage);
    } catch {
      /* keep browser language */
    }
    if (info.host !== Office.HostType.PowerPoint) return startDemo();
    if (!Office.context.requirements.isSetSupported("PowerPointApi", "1.5")) {
      setStatus(t("tooOld"), "err");
      return;
    }
    setupCommon();
    let timer = 0;
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => {
      clearTimeout(timer);
      timer = setTimeout(() => loadCurrent(), 350);
    });
    loadCurrent({ force: true });
  });
}

start();
