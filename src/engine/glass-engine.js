// Glass Loupe · OOXML engine
// ---------------------------------------------------------------------------
// Pure, dependency-injected engine that edits a PowerPoint slide (.pptx package)
// to add a glass magnifier:
//
//   Dim    – full-picture (or full-slide) black/white veil  → background brightness
//   Lens   – the SAME image as the source picture, cropped to a circle / rounded
//            rectangle with a srcRect that magnifies the area under the lens
//   Edge   – path-gradient white frosting along the inside of the glass
//   Shine  – soft specular highlight near the top
//   Prism  – faint rainbow (chromatic aberration) streak along the top edge
//   Rim    – thin gradient outline of the glass
//
// Every layer is named "!!GlassLoupe <Layer>". The "!!" prefix makes PowerPoint's
// Morph (平滑) transition pair the layers across slides, so moving the lens
// between two slides animates both its position and its crop – the magnified
// content glides under the glass.
//
// Works in the browser (Office add-in) and in Node (tests). Pass
// { JSZip, DOMParser, XMLSerializer } as `deps`.
// ---------------------------------------------------------------------------

export const NS = {
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  p14: "http://schemas.microsoft.com/office/powerpoint/2010/main",
  p159: "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
  rel: "http://schemas.openxmlformats.org/package/2006/relationships",
  adec: "http://schemas.microsoft.com/office/drawing/2017/decorative",
};

export const PREFIX = "!!GlassLoupe";
/** Bottom → top z-order of the loupe layers. */
export const LAYERS = ["Dim", "Lens", "Edge", "Shine", "Prism", "Rim"];
export const EMU_PER_PT = 12700;
const PARAMS_TAG = "GlassLoupe:";

/** Look parameters (geometry – cx, cy, w, h – is added per slide). */
export const DEFAULTS = Object.freeze({
  shape: "circle", // "circle" | "roundRect"
  radius: 0.22, // roundRect corner radius, fraction of the short side (0 – 0.5)
  zoom: 1.6, // magnification
  brightness: -0.35, // -1 (dark) … 0 … +1 (bright) veil over the background
  dimScope: "picture", // "picture" | "slide"
  // glass look – defaults to the 清透 preset
  edge: 0.25, // white frosting along the glass edge
  shine: 0.1, // top specular highlight
  prism: 0, // rainbow fringe
  shadow: 0.7, // drop shadow
  rim: 0.5, // thin glass outline
});

/** Glass-look presets: 清透 (clear) and 磨砂 (frost). */
export const PRESETS = Object.freeze({
  clear: Object.freeze({ edge: 0.25, shine: 0.1, prism: 0, shadow: 0.7, rim: 0.5 }),
  frost: Object.freeze({ edge: 1.0, shine: 0.55, prism: 0.6, shadow: 0.45, rim: 1.0 }),
});
export const PRESET_KEYS = Object.freeze(["edge", "shine", "prism", "shadow", "rim"]);

/** The preset whose look parameters the state matches exactly (slider precision), else null. */
export function matchPreset(state) {
  if (!state) return null;
  for (const [name, p] of Object.entries(PRESETS)) {
    if (PRESET_KEYS.every((k) => Math.abs((Number(state[k]) || 0) - p[k]) < 0.005)) return name;
  }
  return null;
}

/**
 * Grow-in / shrink-out ("hidden") pages draw the lens at 1× magnification with every glass
 * decoration, the veil and the shadow at zero opacity, and at HIDDEN_SCALE of its size.
 * A 1× lens shows exactly the pixels underneath, so the page looks untouched; Morph then
 * grows the lens while the magnification rises to its target. The lens stays opaque the
 * whole way (no ghosting) and the size ratio stays moderate (no streaky up-scaling, which
 * PowerPoint produces for near-zero start sizes or soft edges).
 */
export const HIDDEN_SCALE = 0.5;

// ---------------------------------------------------------------------------
// small helpers
// ---------------------------------------------------------------------------
const clamp = (v, lo, hi) => Math.min(hi, Math.max(lo, v));
const emu = (v) => Math.round(v);
const pct = (v) => Math.round(v * 100000);
const esc = (s) =>
  String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

function toArray(list) {
  const out = [];
  for (let i = 0; i < list.length; i++) out.push(list.item ? list.item(i) : list[i]);
  return out;
}
function kids(node) {
  const out = [];
  for (let c = node.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) out.push(c);
  return out;
}
function kid(node, ns, local) {
  if (!node) return null;
  for (let c = node.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1 && c.namespaceURI === ns && c.localName === local) return c;
  }
  return null;
}
function walk(node, ...steps) {
  let cur = node;
  for (const [ns, local] of steps) {
    cur = kid(cur, ns, local);
    if (!cur) return null;
  }
  return cur;
}
const num = (el, attr, dflt = 0) => {
  if (!el || !el.hasAttribute(attr)) return dflt;
  const v = Number(el.getAttribute(attr));
  return Number.isFinite(v) ? v : dflt;
};

function resolvePartPath(baseDir, target) {
  if (target.startsWith("/")) return target.slice(1);
  const parts = (baseDir ? baseDir.split("/") : []).filter(Boolean);
  for (const seg of target.split("/")) {
    if (seg === "..") parts.pop();
    else if (seg !== "." && seg !== "") parts.push(seg);
  }
  return parts.join("/");
}
const dirOf = (p) => p.slice(0, p.lastIndexOf("/"));
const relsPathOf = (p) => `${dirOf(p)}/_rels/${p.slice(p.lastIndexOf("/") + 1)}.rels`;

function parseXml(deps, text) {
  const doc = new deps.DOMParser().parseFromString(text, "application/xml");
  const root = doc.documentElement;
  if (!root || root.localName === "parsererror" || doc.getElementsByTagName("parsererror").length) {
    throw new Error("XML 解析失败");
  }
  return doc;
}
function serializeXml(deps, doc) {
  let s = new deps.XMLSerializer().serializeToString(doc);
  s = s.replace(/^<\?xml[^>]*\?>\s*/, "");
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + s;
}

// ---------------------------------------------------------------------------
// package / slide access
// ---------------------------------------------------------------------------

/**
 * Open a .pptx (base64 string, ArrayBuffer, Uint8Array or Blob).
 * Returns { zip, deps, slideSize: {cx, cy}, slides: [{ sldId, path }] }.
 */
export async function openPackage(data, deps) {
  const zip = await deps.JSZip.loadAsync(data, { base64: typeof data === "string" });
  const presPath = "ppt/presentation.xml";
  const presDoc = parseXml(deps, await zip.file(presPath).async("string"));
  const presRels = await readRels(zip, deps, presPath);
  const sz = presDoc.getElementsByTagNameNS(NS.p, "sldSz").item(0);
  const slideSize = { cx: num(sz, "cx", 12192000), cy: num(sz, "cy", 6858000) };
  const slides = toArray(presDoc.getElementsByTagNameNS(NS.p, "sldId")).map((el) => {
    const rid = el.getAttributeNS(NS.r, "id") || el.getAttribute("r:id");
    return { sldId: el.getAttribute("id"), path: presRels.get(rid)?.path };
  });
  return { zip, deps, slideSize, slides, presDoc, presRels };
}

async function readRels(zip, deps, partPath) {
  const map = new Map();
  const relsFile = zip.file(relsPathOf(partPath));
  if (!relsFile) return map;
  const doc = parseXml(deps, await relsFile.async("string"));
  for (const el of toArray(doc.getElementsByTagNameNS(NS.rel, "Relationship"))) {
    const target = el.getAttribute("Target");
    const external = el.getAttribute("TargetMode") === "External";
    map.set(el.getAttribute("Id"), {
      type: el.getAttribute("Type"),
      target,
      external,
      path: external ? null : resolvePartPath(dirOf(partPath), target),
    });
  }
  return map;
}

/**
 * Open one slide of a package. `which` = slide index (number) or sldId (string).
 * Returns a slide context used by every other call.
 */
export async function openSlide(pkg, which = 0) {
  const entry =
    typeof which === "string"
      ? pkg.slides.find((s) => s.sldId === String(parseInt(which, 10)))
      : pkg.slides[which];
  if (!entry || !entry.path) throw new Error("找不到幻灯片");
  const doc = parseXml(pkg.deps, await pkg.zip.file(entry.path).async("string"));
  const rels = await readRels(pkg.zip, pkg.deps, entry.path);
  const slide = { pkg, ...entry, doc, rels };
  slide.pictures = listPictures(slide);
  return slide;
}

export async function savePackage(pkg, slides, type = "base64") {
  for (const s of [].concat(slides)) pkg.zip.file(s.path, serializeXml(pkg.deps, s.doc));
  return pkg.zip.generateAsync({ type, compression: "DEFLATE", compressionOptions: { level: 6 } });
}

function spTreeOf(slide) {
  const tree = walk(slide.doc.documentElement, [NS.p, "cSld"], [NS.p, "spTree"]);
  if (!tree) throw new Error("幻灯片结构异常（缺少 spTree）");
  return tree;
}
function cNvPrOf(el) {
  const nv = kids(el).find((k) => k.localName.startsWith("nv"));
  return nv ? kid(nv, NS.p, "cNvPr") : null;
}
const nameOf = (el) => cNvPrOf(el)?.getAttribute("name") || "";
const isLoupeEl = (el) => nameOf(el).startsWith(PREFIX);

function readXfrm(spPr) {
  const xfrm = kid(spPr, NS.a, "xfrm");
  if (!xfrm) return null;
  const off = kid(xfrm, NS.a, "off");
  const ext = kid(xfrm, NS.a, "ext");
  if (!off || !ext) return null;
  return {
    x: num(off, "x"),
    y: num(off, "y"),
    w: num(ext, "cx"),
    h: num(ext, "cy"),
    rot: num(xfrm, "rot") / 60000,
    flipH: xfrm.getAttribute("flipH") === "1" || xfrm.getAttribute("flipH") === "true",
    flipV: xfrm.getAttribute("flipV") === "1" || xfrm.getAttribute("flipV") === "true",
  };
}

/** Top-level pictures on the slide that can act as the magnification source. */
function listPictures(slide) {
  const out = [];
  for (const el of kids(spTreeOf(slide))) {
    if (el.namespaceURI !== NS.p || el.localName !== "pic") continue;
    const blipFill = kid(el, NS.p, "blipFill");
    const blip = kid(blipFill, NS.a, "blip");
    const spPr = kid(el, NS.p, "spPr");
    const frame = spPr && readXfrm(spPr);
    const embed = blip && (blip.getAttributeNS(NS.r, "embed") || blip.getAttribute("r:embed"));
    if (!frame || !embed) continue;
    const nvPr = walk(el, [NS.p, "nvPicPr"], [NS.p, "nvPr"]);
    const isMedia = nvPr && kids(nvPr).some((k) => /^(videoFile|audioFile|quickTimeFile)$/.test(k.localName));
    const src = kid(blipFill, NS.a, "srcRect");
    const c = (a) => num(src, a) / 100000;
    const cNvPr = cNvPrOf(el);
    const rel = slide.rels.get(embed);
    out.push({
      el,
      id: cNvPr.getAttribute("id"),
      name: cNvPr.getAttribute("name") || "",
      isLoupe: (cNvPr.getAttribute("name") || "").startsWith(PREFIX),
      isMedia,
      embed,
      mediaPath: rel?.path || null,
      crop: { l: c("l"), t: c("t"), r: c("r"), b: c("b") },
      ...frame,
      box: visualBox(frame),
    });
  }
  return out;
}

/** Candidate source pictures (not loupe layers, not video/audio). Largest first. */
export function sourceCandidates(slide) {
  return slide.pictures.filter((p) => !p.isLoupe && !p.isMedia).sort((a, b) => b.w * b.h - a.w * a.h);
}

/** Raw bytes + mime of a picture's image, for previews. */
export async function getPictureImage(slide, pic) {
  if (!pic?.mediaPath) return null;
  const f = slide.pkg.zip.file(pic.mediaPath);
  if (!f) return null;
  const ext = pic.mediaPath.split(".").pop().toLowerCase();
  const mime =
    { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", webp: "image/webp", svg: "image/svg+xml", tif: "image/tiff", tiff: "image/tiff" }[ext] ||
    "application/octet-stream";
  return { bytes: await f.async("uint8array"), mime, path: pic.mediaPath };
}

// ---------------------------------------------------------------------------
// geometry: slide <-> image mapping
// ---------------------------------------------------------------------------

// A picture's xfrm is its *unrotated* frame; PowerPoint flips it, then rotates it by
// `rot` degrees about its centre (photos with EXIF orientation are inserted this way:
// raw landscape pixels in a frame rotated 90°). The loupe itself is laid out in visual
// (on-screen) slide coordinates, so everything below converts between the two.

const normDeg = (deg) => (((Number(deg) || 0) % 360) + 360) % 360;
/** True when the frame is turned sideways (≈90° / 270°): local width runs vertically. */
export const isSideways = (rot) => Math.round(normDeg(rot) / 90) % 2 === 1;

/** Axis-aligned on-screen bounding box of a (possibly rotated) frame. */
export function visualBox({ x, y, w, h, rot = 0 }) {
  const a = (normDeg(rot) * Math.PI) / 180;
  const c = Math.abs(Math.cos(a)), s = Math.abs(Math.sin(a));
  const bw = w * c + h * s, bh = w * s + h * c;
  const cx = x + w / 2, cy = y + h / 2;
  return { x: cx - bw / 2, y: cy - bh / 2, w: bw, h: bh };
}

/** Lens frame size in the source's local (unrotated) axes for an on-screen w×h lens. */
const localSize = (src, w, h) => (isSideways(src.rot) ? { w: h, h: w } : { w, h });

/** srcRect (fractions) for a lens centred at (cx, cy) of on-screen size w×h with `zoom`. */
export function lensCrop(src, { cx, cy, w, h, zoom }) {
  // Lens centre in the source's local frame, relative to the source centre.
  const a = (-normDeg(src.rot) * Math.PI) / 180;
  const dx = cx - (src.x + src.w / 2), dy = cy - (src.y + src.h / 2);
  const lx = dx * Math.cos(a) - dy * Math.sin(a);
  const ly = dx * Math.sin(a) + dy * Math.cos(a);
  const L = localSize(src, w, h);
  const uSpan = 1 - src.crop.l - src.crop.r;
  const vSpan = 1 - src.crop.t - src.crop.b;
  const u = (f) => src.crop.l + (src.flipH ? 1 - f : f) * uSpan;
  const v = (f) => src.crop.t + (src.flipV ? 1 - f : f) * vSpan;
  const fx = 0.5 + lx / src.w, fy = 0.5 + ly / src.h;
  const hx = L.w / (2 * zoom * src.w), hy = L.h / (2 * zoom * src.h);
  const u0 = u(fx - hx), u1 = u(fx + hx);
  const v0 = v(fy - hy), v1 = v(fy + hy);
  return { l: Math.min(u0, u1), r: 1 - Math.max(u0, u1), t: Math.min(v0, v1), b: 1 - Math.max(v0, v1) };
}

/**
 * Copy of image bytes with any JPEG EXIF orientation reset to 1 (as stored).
 * PowerPoint ignores EXIF orientation (it rotates the frame instead), but browsers
 * apply it when decoding – the preview must see the raw pixels like PowerPoint does.
 */
export function withoutExifOrientation(bytes) {
  const b = bytes;
  if (!(b && b.length > 4 && b[0] === 0xff && b[1] === 0xd8)) return bytes;
  let p = 2;
  while (p + 4 <= b.length && b[p] === 0xff) {
    const marker = b[p + 1];
    if (marker === 0xda || marker === 0xd9) break; // start of scan / end of image
    const len = (b[p + 2] << 8) | b[p + 3];
    const seg = p + 4;
    const isExif = marker === 0xe1 && b[seg] === 0x45 && b[seg + 1] === 0x78 && b[seg + 2] === 0x69 && b[seg + 3] === 0x66 && b[seg + 4] === 0 && b[seg + 5] === 0;
    if (isExif) {
      const t = seg + 6; // TIFF header
      const le = b[t] === 0x49 && b[t + 1] === 0x49;
      const u16 = (o) => (le ? b[o] | (b[o + 1] << 8) : (b[o] << 8) | b[o + 1]);
      const u32 = (o) => (le ? (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16)) + b[o + 3] * 2 ** 24 : b[o] * 2 ** 24 + ((b[o + 1] << 16) | (b[o + 2] << 8) | b[o + 3]));
      const ifd = t + u32(t + 4);
      const end = p + 2 + len;
      if (ifd + 2 > end) return bytes;
      const n = u16(ifd);
      for (let i = 0; i < n; i++) {
        const e = ifd + 2 + i * 12;
        if (e + 12 > end) break;
        if (u16(e) === 0x0112) {
          if (u16(e + 8) === 1) return bytes;
          const out = b.slice();
          out[e + 8] = le ? 1 : 0;
          out[e + 9] = le ? 0 : 1;
          return out;
        }
      }
      return bytes;
    }
    p += 2 + len;
  }
  return bytes;
}

// ---------------------------------------------------------------------------
// reading an existing loupe
// ---------------------------------------------------------------------------

function loupeLayers(slide) {
  const map = {};
  for (const el of kids(spTreeOf(slide))) {
    const n = nameOf(el);
    if (n.startsWith(PREFIX + " ")) map[n.slice(PREFIX.length + 1)] = el;
  }
  return map;
}

export function hasLoupe(slide) {
  return !!loupeLayers(slide).Lens;
}

/** Read the loupe state from the slide (or null). Geometry comes from the Lens frame. */
export function readLoupe(slide) {
  const layers = loupeLayers(slide);
  const lensEl = layers.Lens;
  if (!lensEl) return null;
  const spPr = kid(lensEl, NS.p, "spPr");
  const fr = readXfrm(spPr);
  if (!fr) return null;

  let params = {};
  const descr = layers.Edge && cNvPrOf(layers.Edge)?.getAttribute("descr");
  if (descr && descr.startsWith(PARAMS_TAG)) {
    try {
      params = JSON.parse(descr.slice(PARAMS_TAG.length));
    } catch {
      params = {};
    }
  }
  const prst = kid(spPr, NS.a, "prstGeom");
  const shape = prst?.getAttribute("prst") === "roundRect" ? "roundRect" : "circle";
  let radius = params.radius ?? DEFAULTS.radius;
  if (shape === "roundRect") {
    const gd = toArray(prst.getElementsByTagNameNS(NS.a, "gd")).find((g) => g.getAttribute("name") === "adj");
    const m = gd && /val\s+(-?\d+)/.exec(gd.getAttribute("fmla") || "");
    radius = m ? clamp(Number(m[1]) / 100000, 0, 0.5) : 16667 / 100000;
  }

  const lensPic = slide.pictures.find((p) => p.el === lensEl);
  const cands = sourceCandidates(slide);
  const src =
    cands.find((p) => p.id === String(params.src)) ||
    cands.find((p) => lensPic && p.mediaPath && p.mediaPath === lensPic.mediaPath) ||
    cands[0] ||
    null;

  // Hidden (grow-in / shrink-out) page – drawn at 1× and `scale`; report the full loupe.
  // Pages from v1.1 (2 % frame + 50 pt soft edge) and v1.2 (scale < 1) count too.
  const legacySoft = spPr.getElementsByTagNameNS(NS.a, "softEdge").length > 0;
  const hidden = !!params.hidden || legacySoft || Number(params.scale) < 1;
  let scale = hidden ? Number(params.scale) || (legacySoft ? 0.02 : HIDDEN_SCALE) : 1;
  scale = clamp(scale, 0.0001, 1);

  // Derive zoom from the actual crop so manual resizing in PowerPoint is honoured.
  // (Lens and source share one rotation, so their local widths are comparable.)
  let zoom = params.zoom ?? DEFAULTS.zoom;
  if (src && lensPic && !params.hidden && isSideways(fr.rot) === isSideways(src.rot)) {
    const lensU = 1 - lensPic.crop.l - lensPic.crop.r;
    const srcU = 1 - src.crop.l - src.crop.r;
    if (lensU > 1e-6 && srcU > 1e-6) {
      const contentW = (lensU / srcU) * src.w;
      const z = fr.w / contentW;
      if (Number.isFinite(z) && z > 0.2 && z < 20) zoom = Math.round(z * 100) / 100;
    }
  }

  return {
    ...DEFAULTS,
    ...params,
    shape,
    radius,
    zoom,
    hidden,
    scale,
    src: src ? src.id : null,
    cx: fr.x + fr.w / 2,
    cy: fr.y + fr.h / 2,
    // The lens frame carries the source's rotation – report its on-screen size.
    w: (isSideways(fr.rot) ? fr.h : fr.w) / scale,
    h: (isSideways(fr.rot) ? fr.w : fr.h) / scale,
  };
}

/** A sensible starting loupe for a source picture. */
export function defaultLoupe(src, look = {}) {
  const d = Math.round(Math.min(src.w, src.h) * 0.42);
  return {
    ...DEFAULTS,
    ...look,
    src: src.id,
    cx: src.x + src.w / 2,
    cy: src.y + src.h / 2,
    w: d,
    h: d,
  };
}

/** The invisible start / end state for grow-in / shrink-out pages (see HIDDEN_SCALE). */
export function collapsedLoupe(state, scale = HIDDEN_SCALE) {
  // Look parameters (zoom, brightness, glass) are kept so they survive a round-trip
  // through this page; buildLayers decides what is actually drawn.
  return { ...state, hidden: true, scale };
}

/** The same loupe as a normal, visible keyframe. */
export function visibleLoupe(state) {
  return { ...state, hidden: false, scale: 1 };
}

// ---------------------------------------------------------------------------
// building the loupe layers
// ---------------------------------------------------------------------------

const ROOT_NS = `xmlns:a="${NS.a}" xmlns:p="${NS.p}" xmlns:r="${NS.r}"`;
const DECORATIVE = `<a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="${NS.adec}" val="1"/></a:ext></a:extLst>`;

function clr(hex, alpha = 1) {
  const a = clamp(alpha, 0, 1);
  return a >= 0.99999
    ? `<a:srgbClr val="${hex}"/>`
    : `<a:srgbClr val="${hex}"><a:alpha val="${pct(a)}"/></a:srgbClr>`;
}
const rotAttr = (deg) => {
  const r = Math.round(normDeg(deg) * 60000) % 21600000;
  return r ? ` rot="${r}"` : "";
};
const xfrmXml = (x, y, w, h, extra = "") =>
  `<a:xfrm${extra}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${Math.max(1, emu(w))}" cy="${Math.max(1, emu(h))}"/></a:xfrm>`;

function geomXml(shape, radius) {
  if (shape === "circle") return `<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>`;
  return `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${pct(clamp(radius, 0, 0.5))}"/></a:avLst></a:prstGeom>`;
}
function stops(list) {
  return `<a:gsLst>${list.map(([pos, hex, a]) => `<a:gs pos="${pct(pos)}">${clr(hex, a)}</a:gs>`).join("")}</a:gsLst>`;
}
function spXml({ id, name, descr, x, y, w, h, rot = 0, geom, fill = "<a:noFill/>", ln = "<a:ln><a:noFill/></a:ln>", effects = "" }) {
  const d = descr ? ` descr="${esc(descr)}"` : "";
  return (
    `<p:sp ${ROOT_NS}><p:nvSpPr><p:cNvPr id="${id}" name="${esc(name)}"${d}>${DECORATIVE}</p:cNvPr>` +
    `<p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr>${xfrmXml(x, y, w, h, rotAttr(rot))}${geom}${fill}${ln}${effects}</p:spPr></p:sp>`
  );
}

/**
 * Path-gradient stop order. In DrawingML path gradients PowerPoint draws pos 0
 * at the centre (focus rect) and pos 100000 at the outline.
 */
const PATH_CENTER_FIRST = true;

function buildLayers(slide, state, src, ids, blipXml) {
  const W = slide.pkg.slideSize.cx;
  const H = slide.pkg.slideSize.cy;
  // Everything below is laid out at the drawn size; `sc` < 1 only on transition pages,
  // and also scales the outline widths so the whole loupe shrinks as one.
  const hidden = !!state.hidden;
  const sc = hidden ? clamp(Number(state.scale) || HIDDEN_SCALE, 0.0001, 1) : 1;
  const Dfull = Math.min(state.w, state.h);
  const s = { ...state, w: state.w * sc, h: state.h * sc };
  const D = Math.min(s.w, s.h);
  const x = s.cx - s.w / 2;
  const y = s.cy - s.h / 2;
  const geom = geomXml(s.shape, s.radius);
  const rAbs = s.shape === "circle" ? D / 2 : clamp(s.radius, 0, 0.5) * D;
  const out = {};

  // --- Dim --------------------------------------------------------------
  // "Picture only" veil = the source's own (possibly rotated) frame.
  const dimBox = s.dimScope === "slide" ? { x: 0, y: 0, w: W, h: H } : { x: src.x, y: src.y, w: src.w, h: src.h, rot: src.rot };
  const b = hidden ? 0 : clamp(s.brightness, -1, 1); // hidden pages: veil fades in / out with Morph
  out.Dim = spXml({
    id: ids.Dim,
    name: `${PREFIX} Dim`,
    ...dimBox,
    geom: `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`,
    fill: `<a:solidFill>${clr(b < 0 ? "000000" : "FFFFFF", Math.abs(b) * 0.85)}</a:solidFill>`,
  });

  // --- Lens -------------------------------------------------------------
  const c = lensCrop(src, { ...s, zoom: hidden ? 1 : s.zoom });
  // The lens is the same image, so it takes the source's rotation and flips too;
  // its frame is laid out in the source's local axes (w/h swap when sideways).
  const flip = `${rotAttr(src.rot)}${src.flipH ? ' flipH="1"' : ""}${src.flipV ? ' flipV="1"' : ""}`;
  const L = localSize(src, s.w, s.h);
  // Hidden pages: the lens stays opaque; only the glass decorations fade (op = 0).
  const op = hidden ? 0 : 1;
  const sh = clamp(s.shadow, 0, 1);
  const shA = sh * op;
  const e = clamp(s.edge, 0, 1) * op;
  const lensEffects =
    `<a:effectLst>` +
    `<a:innerShdw blurRad="${emu(D * 0.035)}" dist="0" dir="0">${clr("FFFFFF", 0.55 * e)}</a:innerShdw>` +
    `<a:outerShdw blurRad="${emu(D * 0.16 * sh)}" dist="${emu(D * 0.035 * sh)}" dir="5400000" algn="ctr" rotWithShape="0">${clr("000000", 0.4 * shA)}</a:outerShdw>` +
    `</a:effectLst>`;
  out.Lens =
    `<p:pic ${ROOT_NS}><p:nvPicPr><p:cNvPr id="${ids.Lens}" name="${PREFIX} Lens" descr="${esc(`Glass Loupe (${s.zoom.toFixed(1)}×)`)}"/>` +
    `<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
    `<p:blipFill>${blipXml}<a:srcRect l="${pct(c.l)}" t="${pct(c.t)}" r="${pct(c.r)}" b="${pct(c.b)}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr>${xfrmXml(s.cx - L.w / 2, s.cy - L.h / 2, L.w, L.h, flip)}${geom}` +
    `<a:ln w="${Math.max(1, emu(9525 * sc))}"><a:solidFill>${clr("000000", 0.1 * op)}</a:solidFill></a:ln>${lensEffects}</p:spPr></p:pic>`;

  // --- Edge (frosted inner rim) – also stores the look parameters ---------
  const edgeStops = [
    [0, "FFFFFF", 0],
    [0.56, "FFFFFF", 0],
    [0.83, "FFFFFF", 0.14 * e],
    [0.95, "FFFFFF", 0.42 * e],
    [1, "FFFFFF", 0.78 * e],
  ];
  const params = {
    v: 1,
    src: src.id,
    shape: s.shape,
    radius: s.radius,
    zoom: s.zoom,
    brightness: s.brightness,
    dimScope: s.dimScope,
    edge: s.edge,
    shine: s.shine,
    prism: s.prism,
    shadow: s.shadow,
    rim: s.rim,
    hidden,
    scale: sc,
  };
  out.Edge = spXml({
    id: ids.Edge,
    name: `${PREFIX} Edge`,
    descr: PARAMS_TAG + JSON.stringify(params),
    x,
    y,
    w: s.w,
    h: s.h,
    geom,
    fill:
      `<a:gradFill flip="none" rotWithShape="1">` +
      stops(PATH_CENTER_FIRST ? edgeStops : edgeStops.map(([p, h2, a]) => [1 - p, h2, a]).reverse()) +
      `<a:path path="shape"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>`,
  });

  // --- Shine (top specular highlight) ------------------------------------
  const sn = clamp(s.shine, 0, 1) * op;
  let shine;
  if (s.shape === "circle") {
    shine = { x: x + s.w * 0.17, y: y + s.h * 0.045, w: s.w * 0.66, h: s.h * 0.34, geom: geomXml("circle") };
  } else {
    const i = D * 0.04;
    const sw = s.w - 2 * i;
    const shh = s.h * 0.42;
    const adj = clamp(Math.max(0, rAbs - i) / Math.max(1, Math.min(sw, shh)), 0, 0.5);
    shine = { x: x + i, y: y + i, w: sw, h: shh, geom: geomXml("roundRect", adj) };
  }
  out.Shine = spXml({
    id: ids.Shine,
    name: `${PREFIX} Shine`,
    ...shine,
    fill:
      `<a:gradFill flip="none" rotWithShape="1">` +
      stops([
        [0, "FFFFFF", 0.5 * sn],
        [0.45, "FFFFFF", 0.14 * sn],
        [1, "FFFFFF", 0],
      ]) +
      `<a:lin ang="5400000" scaled="0"/></a:gradFill>`,
  });

  // --- Prism (rainbow streak along the top edge) --------------------------
  const pr = clamp(s.prism, 0, 1) * op;
  const rimW = clamp(Dfull * 0.0075, 9525, 38100) * sc;
  const prismW = clamp(Dfull * 0.012, 12700, 50800) * sc;
  const inset = rimW + D * 0.02;
  const rainbow = stops([
    [0, "FF5A7A", 0],
    [0.16, "FF5A7A", 0.55 * pr],
    [0.32, "FFC857", 0.55 * pr],
    [0.48, "7CFFB2", 0.5 * pr],
    [0.64, "5AC8FF", 0.55 * pr],
    [0.82, "A07CFF", 0.5 * pr],
    [1, "A07CFF", 0],
  ]);
  const prismLn = `<a:ln w="${Math.max(1, emu(prismW))}" cap="rnd"><a:gradFill flip="none" rotWithShape="1">${rainbow}<a:lin ang="0" scaled="0"/></a:gradFill><a:round/></a:ln>`;
  if (s.shape === "circle") {
    out.Prism = spXml({
      id: ids.Prism,
      name: `${PREFIX} Prism`,
      x: x + inset,
      y: y + inset,
      w: s.w - 2 * inset,
      h: s.h - 2 * inset,
      geom: `<a:prstGeom prst="arc"><a:avLst><a:gd name="adj1" fmla="val 12600000"/><a:gd name="adj2" fmla="val 19800000"/></a:avLst></a:prstGeom>`,
      ln: prismLn,
    });
  } else {
    const pw = Math.max(1, s.w - 2 * inset);
    const R = Math.max(0, rAbs - inset);
    const ph = Math.max(1, emu(R));
    const P = emu(pw);
    const path =
      R < 2000 * sc
        ? `<a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="${P}" y="0"/></a:lnTo>`
        : `<a:moveTo><a:pt x="0" y="${ph}"/></a:moveTo>` +
          `<a:arcTo wR="${ph}" hR="${ph}" stAng="10800000" swAng="5400000"/>` +
          `<a:lnTo><a:pt x="${P - ph}" y="0"/></a:lnTo>` +
          `<a:arcTo wR="${ph}" hR="${ph}" stAng="16200000" swAng="5400000"/>`;
    out.Prism = spXml({
      id: ids.Prism,
      name: `${PREFIX} Prism`,
      x: x + inset,
      y: y + inset,
      w: pw,
      h: ph,
      geom:
        `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>` +
        `<a:pathLst><a:path w="${P}" h="${ph}" fill="none">${path}</a:path></a:pathLst></a:custGeom>`,
      ln: prismLn,
    });
  }

  // --- Rim (thin gradient outline) ----------------------------------------
  const rm = clamp(s.rim, 0, 1) * op;
  out.Rim = spXml({
    id: ids.Rim,
    name: `${PREFIX} Rim`,
    x,
    y,
    w: s.w,
    h: s.h,
    geom,
    ln:
      `<a:ln w="${Math.max(1, emu(rimW))}"><a:gradFill flip="none" rotWithShape="1">` +
      stops([
        [0, "FFFFFF", 0.95 * rm],
        [0.5, "FFFFFF", 0.3 * rm],
        [1, "FFFFFF", 0.7 * rm],
      ]) +
      `<a:lin ang="2700000" scaled="0"/></a:gradFill></a:ln>`,
  });

  return out;
}

function appendShape(spTree, el) {
  const last = kids(spTree).pop();
  if (last && last.localName === "extLst") spTree.insertBefore(el, last);
  else spTree.appendChild(el);
}

/**
 * Write (or rewrite) the loupe on the slide. `state` = defaultLoupe()/readLoupe() shape.
 */
export function applyLoupe(slide, state) {
  const deps = slide.pkg.deps;
  const doc = slide.doc;
  const spTree = spTreeOf(slide);
  slide.pictures = listPictures(slide);
  const cands = sourceCandidates(slide);
  const src = cands.find((p) => p.id === String(state.src)) || cands[0];
  if (!src) throw new Error("本页没有可放大的图片：请先插入截图或图片。");

  const s = { ...DEFAULTS, ...state, src: src.id };
  if (s.shape === "circle") s.h = s.w;
  s.zoom = clamp(Number(s.zoom) || DEFAULTS.zoom, 1, 10);

  // Reuse ids of existing layers (keeps animation references valid); new ids above max.
  const existing = loupeLayers(slide);
  let maxId = 1;
  for (const el of toArray(doc.getElementsByTagNameNS(NS.p, "cNvPr"))) maxId = Math.max(maxId, Number(el.getAttribute("id")) || 0);
  const ids = {};
  for (const L of LAYERS) ids[L] = existing[L] ? cNvPrOf(existing[L]).getAttribute("id") : String(++maxId);

  // Clone the source blip (keeps SVG / image adjustments), drop nothing else.
  const blipEl = kid(kid(src.el, NS.p, "blipFill"), NS.a, "blip");
  let blipXml = new deps.XMLSerializer().serializeToString(blipEl);
  if (!/xmlns:r=/.test(blipXml)) blipXml = blipXml.replace(/^<a:blip\b/, `<a:blip xmlns:r="${NS.r}"`);

  const xml = buildLayers(slide, s, src, ids, blipXml);
  const anchor = LAYERS.map((L) => existing[L]).find(Boolean) || null;
  let last = null;
  for (const L of LAYERS) {
    const frag = parseXml(deps, xml[L]).documentElement;
    const el = doc.importNode(frag, true);
    if (existing[L]) {
      spTree.replaceChild(el, existing[L]);
    } else if (last) {
      spTree.insertBefore(el, last.nextSibling);
    } else if (anchor) {
      spTree.insertBefore(el, anchor);
    } else {
      appendShape(spTree, el);
    }
    last = el;
  }
  slide.pictures = listPictures(slide);
  return s;
}

/** Remove all loupe layers from the slide. */
export function removeLoupe(slide) {
  const spTree = spTreeOf(slide);
  for (const el of kids(spTree)) if (isLoupeEl(el)) spTree.removeChild(el);
  slide.pictures = listPictures(slide);
}

// ---------------------------------------------------------------------------
// transitions
// ---------------------------------------------------------------------------

function isTransitionNode(el) {
  if (el.namespaceURI === NS.p && el.localName === "transition") return true;
  if (el.namespaceURI === NS.mc && el.localName === "AlternateContent") {
    return el.getElementsByTagNameNS(NS.p, "transition").length > 0;
  }
  return false;
}
function insertTransitionNode(root, node) {
  const before = kids(root).find(
    (k) => k.namespaceURI === NS.p && (k.localName === "timing" || k.localName === "extLst"),
  );
  if (before) root.insertBefore(node, before);
  else root.appendChild(node);
}

/** Read the slide's current transition: { morph, durationMs, advanceAfterMs }. */
export function readTransition(slide) {
  const root = slide.doc.documentElement;
  const morph = root.getElementsByTagNameNS(NS.p159, "morph").length > 0;
  const t = root.getElementsByTagNameNS(NS.p, "transition").item(0);
  const dur = t && (t.getAttributeNS(NS.p14, "dur") || t.getAttribute("p14:dur"));
  return {
    morph,
    durationMs: dur ? Number(dur) : null,
    advanceAfterMs: t && t.hasAttribute("advTm") ? Number(t.getAttribute("advTm")) : null,
  };
}

/**
 * Replace the slide's entry transition with Morph (平滑, by object).
 * advanceAfterMs: auto-advance after N ms (null = on click only).
 */
export function setMorph(slide, { durationMs = 1000, advanceAfterMs = null } = {}) {
  const root = slide.doc.documentElement;
  for (const k of kids(root)) if (isTransitionNode(k)) root.removeChild(k);
  const adv = advanceAfterMs != null ? ` advTm="${Math.round(advanceAfterMs)}"` : "";
  const xml =
    `<mc:AlternateContent xmlns:mc="${NS.mc}" xmlns:p="${NS.p}">` +
    `<mc:Choice xmlns:p159="${NS.p159}" xmlns:p14="${NS.p14}" Requires="p159">` +
    `<p:transition spd="slow" p14:dur="${Math.round(clamp(durationMs, 100, 60000))}"${adv}><p159:morph option="byObject"/></p:transition>` +
    `</mc:Choice><mc:Fallback><p:transition spd="slow"${adv}><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>`;
  const node = slide.doc.importNode(parseXml(slide.pkg.deps, xml).documentElement, true);
  insertTransitionNode(root, node);
}

/** Set / clear auto-advance on whatever transition the slide has. */
export function setAdvance(slide, advanceAfterMs) {
  const root = slide.doc.documentElement;
  const ts = toArray(root.getElementsByTagNameNS(NS.p, "transition"));
  if (!ts.length) {
    if (advanceAfterMs == null) return;
    const node = slide.doc.importNode(
      parseXml(slide.pkg.deps, `<p:transition xmlns:p="${NS.p}" advTm="${Math.round(advanceAfterMs)}"/>`).documentElement,
      true,
    );
    insertTransitionNode(root, node);
    return;
  }
  for (const t of ts) {
    if (advanceAfterMs == null) t.removeAttribute("advTm");
    else t.setAttribute("advTm", String(Math.round(advanceAfterMs)));
  }
}

/** Remove any transition from the slide. */
export function clearTransition(slide) {
  const root = slide.doc.documentElement;
  for (const k of kids(root)) if (isTransitionNode(k)) root.removeChild(k);
}
