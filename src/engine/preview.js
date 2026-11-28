// Glass Loupe · live canvas preview
// Mirrors the layers written by glass-engine.js so what you drag in the task
// pane is what PowerPoint renders. Coordinates are slide EMU throughout.

const clamp = (v, lo, hi) => Math.min(hi, Math.max(lo, v));

export class LoupePreview {
  /**
   * @param {HTMLCanvasElement} canvas
   * @param {{ onChange?: (state, meta) => void, onCommit?: (state) => void }} opts
   */
  constructor(canvas, opts = {}) {
    this.canvas = canvas;
    this.ctx = canvas.getContext("2d");
    this.onChange = opts.onChange || (() => {});
    this.scene = null; // { slideSize, src, image }
    this.state = null;
    this.drag = null;
    this._raf = 0;
    this._bind();
    this._ro = new ResizeObserver(() => this.resize());
    this._ro.observe(canvas.parentElement);
  }

  setScene(scene) {
    this.scene = scene;
    this.resize();
  }

  setState(state) {
    this.state = state ? { ...state } : null;
    this.requestDraw();
  }

  resize() {
    const host = this.canvas.parentElement;
    const cssW = Math.max(120, host.clientWidth);
    const ss = this.scene?.slideSize || { cx: 16, cy: 9 };
    const cssH = Math.round((cssW * ss.cy) / ss.cx);
    const dpr = window.devicePixelRatio || 1;
    this.canvas.style.width = cssW + "px";
    this.canvas.style.height = cssH + "px";
    this.canvas.width = Math.round(cssW * dpr);
    this.canvas.height = Math.round(cssH * dpr);
    this.k = (cssW * dpr) / ss.cx; // device px per EMU
    this.dpr = dpr;
    this.requestDraw();
  }

  requestDraw() {
    if (this._raf) return;
    this._raf = requestAnimationFrame(() => {
      this._raf = 0;
      this.draw();
    });
  }

  // ------------------------------------------------------------------ input
  _toSlide(e) {
    const r = this.canvas.getBoundingClientRect();
    return {
      x: ((e.clientX - r.left) * this.dpr) / this.k,
      y: ((e.clientY - r.top) * this.dpr) / this.k,
    };
  }
  _insideLens(p) {
    const s = this.state;
    if (!s) return false;
    const dx = (p.x - s.cx) / (s.w / 2);
    const dy = (p.y - s.cy) / (s.h / 2);
    return s.shape === "circle" ? dx * dx + dy * dy <= 1 : Math.abs(dx) <= 1 && Math.abs(dy) <= 1;
  }
  _clampCenter(s) {
    const box = this._box();
    if (!box) return;
    s.cx = clamp(s.cx, box.x, box.x + box.w);
    s.cy = clamp(s.cy, box.y, box.y + box.h);
  }
  /** On-screen bounding box of the source picture (its frame may be rotated). */
  _box() {
    const src = this.scene?.src;
    return src ? src.box || src : null;
  }
  _emit(meta) {
    this.requestDraw();
    this.onChange(this.state, meta);
  }
  _bind() {
    const c = this.canvas;
    c.addEventListener("pointerdown", (e) => {
      if (!this.state || !this.scene) return;
      c.setPointerCapture(e.pointerId);
      const p = this._toSlide(e);
      if (this._insideLens(p)) {
        this.drag = { dx: p.x - this.state.cx, dy: p.y - this.state.cy };
      } else {
        this.drag = { dx: 0, dy: 0 };
        this.state.cx = p.x;
        this.state.cy = p.y;
        this._clampCenter(this.state);
        this._emit({ geometry: true });
      }
      c.classList.add("dragging");
    });
    c.addEventListener("pointermove", (e) => {
      if (!this.state) return;
      const p = this._toSlide(e);
      if (!this.drag) {
        c.style.cursor = this._insideLens(p) ? "grab" : "crosshair";
        return;
      }
      this.state.cx = p.x - this.drag.dx;
      this.state.cy = p.y - this.drag.dy;
      this._clampCenter(this.state);
      this._emit({ geometry: true });
    });
    const end = () => {
      this.drag = null;
      c.classList.remove("dragging");
    };
    c.addEventListener("pointerup", end);
    c.addEventListener("pointercancel", end);
    c.addEventListener(
      "wheel",
      (e) => {
        if (!this.state || !this.scene) return;
        // Plain wheel scrolls the pane as usual.
        //   Ctrl (Windows) / ⌘ Command (Mac) + wheel → lens size (a trackpad pinch arrives as Ctrl + wheel too)
        //   Alt (Windows) / ⌥ Option (Mac) + wheel → magnification
        if (!(e.ctrlKey || e.metaKey || e.altKey)) return;
        e.preventDefault();
        const dy = e.deltaMode === 1 ? e.deltaY * 33 : e.deltaMode === 2 ? e.deltaY * 400 : e.deltaY;
        const f = Math.exp(-dy * 0.0015);
        if (e.altKey) {
          this.state.zoom = Math.round(clamp(this.state.zoom * f, 1.1, 4) * 100) / 100;
        } else {
          const bh = this._box().h;
          const lim = bh * 1.2;
          this.state.w = clamp(this.state.w * f, bh * 0.06, lim * 1.6);
          this.state.h = this.state.shape === "circle" ? this.state.w : clamp(this.state.h * f, bh * 0.06, lim);
        }
        this._emit({ geometry: true });
      },
      { passive: false },
    );
    c.addEventListener("keydown", (e) => {
      if (!this.state || !this.scene) return;
      const step = (e.shiftKey ? 0.05 : 0.01) * this._box().w;
      const d = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[e.key];
      if (!d) return;
      e.preventDefault();
      this.state.cx += d[0] * step;
      this.state.cy += d[1] * step;
      this._clampCenter(this.state);
      this._emit({ geometry: true });
    });
  }

  // ------------------------------------------------------------------ draw
  _shapePath(ctx, x, y, w, h, shape, radius) {
    ctx.beginPath();
    if (shape === "circle") {
      ctx.ellipse(x + w / 2, y + h / 2, Math.max(0, w / 2), Math.max(0, h / 2), 0, 0, Math.PI * 2);
    } else {
      const r = clamp(radius, 0, 0.5) * Math.min(w, h);
      ctx.roundRect(x, y, w, h, r);
    }
  }

  /** Move ctx into the picture's frame: origin at its top-left corner, rotated like PowerPoint draws it. */
  _enterFrame(ctx, src) {
    const k = this.k;
    const W = src.w * k, H = src.h * k;
    ctx.translate((src.x + src.w / 2) * k, (src.y + src.h / 2) * k);
    if (src.rot) ctx.rotate((src.rot * Math.PI) / 180);
    ctx.translate(-W / 2, -H / 2);
  }

  _drawPicture(ctx, src, img) {
    const k = this.k;
    const W = src.w * k, H = src.h * k;
    ctx.save();
    this._enterFrame(ctx, src);
    if (!img) {
      ctx.fillStyle = "#d9dbe2";
      ctx.fillRect(0, 0, W, H);
      ctx.strokeStyle = "#b9bcc6";
      ctx.lineWidth = 1;
      for (let i = -H; i < W; i += 14 * this.dpr) {
        ctx.beginPath();
        ctx.moveTo(i, 0);
        ctx.lineTo(i + H, H);
        ctx.stroke();
      }
      ctx.restore();
      return;
    }
    const { l, t, r, b } = src.crop;
    const uSpan = 1 - l - r, vSpan = 1 - t - b;
    const u0 = Math.max(0, l), u1 = Math.min(1, 1 - r);
    const v0 = Math.max(0, t), v1 = Math.min(1, 1 - b);
    if (u1 <= u0 || v1 <= v0) return void ctx.restore();
    const dx0 = ((u0 - l) / uSpan) * W, dx1 = ((u1 - l) / uSpan) * W;
    const dy0 = ((v0 - t) / vSpan) * H, dy1 = ((v1 - t) / vSpan) * H;
    const iw = img.naturalWidth || img.width, ih = img.naturalHeight || img.height;
    ctx.translate(src.flipH ? W : 0, src.flipV ? H : 0);
    ctx.scale(src.flipH ? -1 : 1, src.flipV ? -1 : 1);
    ctx.drawImage(img, u0 * iw, v0 * ih, (u1 - u0) * iw, (v1 - v0) * ih, dx0, dy0, dx1 - dx0, dy1 - dy0);
    ctx.restore();
  }

  draw() {
    const ctx = this.ctx;
    const { width: CW, height: CH } = this.canvas;
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.clearRect(0, 0, CW, CH);
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, CW, CH);
    if (!this.scene?.src) return;
    const { src, image, slideSize } = this.scene;
    const k = this.k;
    this._drawPicture(ctx, src, image);

    const s = this.state;
    if (!s) return;

    // Dim veil
    const b = clamp(s.brightness, -1, 1);
    if (Math.abs(b) > 0.001) {
      ctx.fillStyle = b < 0 ? `rgba(0,0,0,${-b * 0.85})` : `rgba(255,255,255,${b * 0.85})`;
      if (s.dimScope === "slide") ctx.fillRect(0, 0, slideSize.cx * k, slideSize.cy * k);
      else {
        ctx.save();
        this._enterFrame(ctx, src);
        ctx.fillRect(0, 0, src.w * k, src.h * k);
        ctx.restore();
      }
    }

    const w = s.w * k, h = s.shape === "circle" ? s.w * k : s.h * k;
    const x = s.cx * k - w / 2, y = s.cy * k - h / 2;
    const D = Math.min(w, h);

    // Grow-in / shrink-out page: the loupe is hidden here – mark its centre and full outline.
    if (s.hidden) {
      ctx.save();
      ctx.setLineDash([4 * this.dpr, 4 * this.dpr]);
      ctx.lineWidth = 1.5 * this.dpr;
      ctx.strokeStyle = "rgba(59,108,246,0.9)";
      this._shapePath(ctx, x, y, w, h, s.shape, s.radius);
      ctx.stroke();
      ctx.setLineDash([]);
      ctx.fillStyle = "rgba(59,108,246,0.95)";
      ctx.beginPath();
      ctx.arc(s.cx * k, s.cy * k, 3 * this.dpr, 0, Math.PI * 2);
      ctx.fill();
      ctx.restore();
      return;
    }

    const e = clamp(s.edge, 0, 1), sh = clamp(s.shadow, 0, 1);
    const path = () => this._shapePath(ctx, x, y, w, h, s.shape, s.radius);

    // Drop shadow
    ctx.save();
    ctx.shadowColor = `rgba(0,0,0,${0.4 * sh})`;
    ctx.shadowBlur = D * 0.16 * sh;
    ctx.shadowOffsetY = D * 0.035 * sh;
    path();
    ctx.fillStyle = "#ffffff";
    ctx.fill();
    ctx.restore();

    // Magnified content
    ctx.save();
    path();
    ctx.clip();
    ctx.translate(s.cx * k, s.cy * k);
    ctx.scale(s.zoom, s.zoom);
    ctx.translate(-s.cx * k, -s.cy * k);
    this._drawPicture(ctx, src, image);
    ctx.restore();

    // Inner white glow (innerShdw)
    ctx.save();
    path();
    ctx.clip();
    const off = 10000;
    ctx.shadowColor = `rgba(255,255,255,${0.55 * e})`;
    ctx.shadowBlur = D * 0.035;
    ctx.shadowOffsetX = off;
    ctx.beginPath();
    ctx.rect(x - D - off, y - D, w + 2 * D, h + 2 * D);
    if (s.shape === "circle") ctx.ellipse(x + w / 2 - off, y + h / 2, w / 2, h / 2, 0, 0, Math.PI * 2, true);
    else ctx.roundRect(x - off, y, w, h, clamp(s.radius, 0, 0.5) * D);
    ctx.fillStyle = "#fff";
    ctx.fill("evenodd");
    ctx.restore();

    // Edge frosting: path gradient centre → outline, as concentric rings
    const stops = [
      [0, 0],
      [0.56, 0],
      [0.83, 0.14 * e],
      [0.95, 0.42 * e],
      [1, 0.78 * e],
    ];
    const alphaAt = (t) => {
      for (let i = 1; i < stops.length; i++) {
        if (t <= stops[i][0]) {
          const [t0, a0] = stops[i - 1], [t1, a1] = stops[i];
          return a0 + ((t - t0) / (t1 - t0)) * (a1 - a0);
        }
      }
      return stops[stops.length - 1][1];
    };
    const N = 36;
    const cx = x + w / 2, cy = y + h / 2;
    for (let i = 0; i < N; i++) {
      const t1 = 1 - (i / N) * 0.44;
      const t0 = 1 - ((i + 1) / N) * 0.44;
      const a = alphaAt((t0 + t1) / 2);
      if (a <= 0.002) continue;
      ctx.beginPath();
      for (const t of [t1, t0]) {
        const ww = w * t, hh = h * t;
        if (s.shape === "circle") {
          ctx.moveTo(cx + ww / 2, cy);
          ctx.ellipse(cx, cy, ww / 2, hh / 2, 0, 0, Math.PI * 2);
        } else {
          ctx.roundRect(cx - ww / 2, cy - hh / 2, ww, hh, clamp(s.radius, 0, 0.5) * Math.min(ww, hh));
        }
      }
      ctx.fillStyle = `rgba(255,255,255,${a})`;
      ctx.fill("evenodd");
    }

    // Shine
    const sn = clamp(s.shine, 0, 1);
    if (sn > 0.001) {
      let sx, sy, sw, shh, rr;
      if (s.shape === "circle") {
        sx = x + w * 0.17; sy = y + h * 0.045; sw = w * 0.66; shh = h * 0.34;
      } else {
        const i = D * 0.04;
        sx = x + i; sy = y + i; sw = w - 2 * i; shh = h * 0.42;
        rr = Math.max(0, clamp(s.radius, 0, 0.5) * D - i);
      }
      const g = ctx.createLinearGradient(0, sy, 0, sy + shh);
      g.addColorStop(0, `rgba(255,255,255,${0.5 * sn})`);
      g.addColorStop(0.45, `rgba(255,255,255,${0.14 * sn})`);
      g.addColorStop(1, "rgba(255,255,255,0)");
      ctx.beginPath();
      if (s.shape === "circle") ctx.ellipse(sx + sw / 2, sy + shh / 2, sw / 2, shh / 2, 0, 0, Math.PI * 2);
      else ctx.roundRect(sx, sy, sw, shh, Math.min(rr, sw / 2, shh / 2));
      ctx.fillStyle = g;
      ctx.fill();
    }

    // Prism
    const pr = clamp(s.prism, 0, 1);
    const rimW = clamp(D * 0.0075, 9525 * k, 38100 * k);
    const prismW = clamp(D * 0.012, 12700 * k, 50800 * k);
    if (pr > 0.001) {
      const inset = rimW + D * 0.02;
      const px = x + inset, py = y + inset, pw = w - 2 * inset, ph = h - 2 * inset;
      const g = ctx.createLinearGradient(px, 0, px + pw, 0);
      const rb = [
        [0, "255,90,122", 0],
        [0.16, "255,90,122", 0.55],
        [0.32, "255,200,87", 0.55],
        [0.48, "124,255,178", 0.5],
        [0.64, "90,200,255", 0.55],
        [0.82, "160,124,255", 0.5],
        [1, "160,124,255", 0],
      ];
      for (const [p, c, a] of rb) g.addColorStop(p, `rgba(${c},${a * pr})`);
      ctx.save();
      ctx.strokeStyle = g;
      ctx.lineWidth = prismW;
      ctx.lineCap = "round";
      ctx.beginPath();
      if (s.shape === "circle") {
        ctx.ellipse(px + pw / 2, py + ph / 2, pw / 2, ph / 2, 0, (210 * Math.PI) / 180, (330 * Math.PI) / 180);
      } else {
        const R = Math.max(0, clamp(s.radius, 0, 0.5) * D - inset);
        ctx.moveTo(px, py + R);
        if (R > 0) ctx.arc(px + R, py + R, R, Math.PI, 1.5 * Math.PI);
        ctx.lineTo(px + pw - R, py);
        if (R > 0) ctx.arc(px + pw - R, py + R, R, 1.5 * Math.PI, 2 * Math.PI);
      }
      ctx.stroke();
      ctx.restore();
    }

    // Lens hairline + rim
    ctx.save();
    path();
    ctx.lineWidth = 9525 * k;
    ctx.strokeStyle = "rgba(0,0,0,0.1)";
    ctx.stroke();
    const rm = clamp(s.rim, 0, 1);
    if (rm > 0.001) {
      const g = ctx.createLinearGradient(x, y, x + w, y + h);
      g.addColorStop(0, `rgba(255,255,255,${0.95 * rm})`);
      g.addColorStop(0.5, `rgba(255,255,255,${0.3 * rm})`);
      g.addColorStop(1, `rgba(255,255,255,${0.7 * rm})`);
      path();
      ctx.lineWidth = rimW;
      ctx.strokeStyle = g;
      ctx.stroke();
    }
    ctx.restore();
  }
}
