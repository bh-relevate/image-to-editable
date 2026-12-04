/*
 * Conversion engine: a browser port of image_to_editable_app.py.
 *
 *   image -> OCR lines (Tesseract.js) -> estimate text colours
 *         -> erase old text from the background (mask + inpaint)
 *         -> .pptx with one editable text box per line (PptxGenJS)
 */
(function () {
  "use strict";

  const SLIDE_WIDTH_IN = 13.333; // 16:9 width, same as the desktop app
  const MAX_SLIDE_IN = 56;       // PowerPoint's largest allowed slide dimension

  // ------------------------------------------------------------------ helpers
  function median(arr) {
    if (!arr.length) return 0;
    const s = Float64Array.from(arr).sort();
    const m = s.length >> 1;
    return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
  }

  function percentile(arr, p) {
    const s = Float64Array.from(arr).sort();
    const idx = (p / 100) * (s.length - 1);
    const lo = Math.floor(idx), hi = Math.ceil(idx);
    return s[lo] + (s[hi] - s[lo]) * (idx - lo);
  }

  function clippedRect(line, w, h, pad = 2) {
    return {
      x0: Math.max(0, Math.floor(line.x0) - pad),
      y0: Math.max(0, Math.floor(line.y0) - pad),
      x1: Math.min(w, Math.ceil(line.x1) + pad),
      y1: Math.min(h, Math.ceil(line.y1) + pad),
    };
  }

  function toHex(rgb) {
    return rgb.map((v) => Math.round(v).toString(16).padStart(2, "0")).join("").toUpperCase();
  }

  // ------------------------------------------------------------ image loading
  async function loadImage(file) {
    // createImageBitmap honours EXIF orientation by default in current browsers.
    const bmp = await createImageBitmap(file, { imageOrientation: "from-image" });
    const canvas = document.createElement("canvas");
    canvas.width = bmp.width;
    canvas.height = bmp.height;
    const ctx = canvas.getContext("2d", { willReadFrequently: true });
    ctx.fillStyle = "#fff"; // flatten transparency onto white, like PIL .convert("RGB")
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(bmp, 0, 0);
    bmp.close && bmp.close();
    return { canvas, imageData: ctx.getImageData(0, 0, canvas.width, canvas.height) };
  }

  // ---------------------------------------------------------------------- OCR
  async function runOcr(worker, canvas, minConf) {
    const { data } = await worker.recognize(canvas);
    const lines = [];
    for (const ln of data.lines || []) {
      const text = (ln.text || "").replace(/\s+/g, " ").trim();
      if (!text || ln.confidence < minConf) continue;
      // Drop lines that are only punctuation or symbols: usually noise from graphics.
      if (!/[\p{L}\p{N}]/u.test(text)) continue;
      const b = ln.bbox;
      lines.push({ text, x0: b.x0, y0: b.y0, x1: b.x1, y1: b.y1 });
    }
    return lines;
  }

  function readingOrder(lines) {
    const key = (ln) => {
      const cy = (ln.y0 + ln.y1) / 2;
      const bh = ln.y1 - ln.y0;
      return [Math.round(cy / Math.max(bh * 0.5, 1)), (ln.x0 + ln.x1) / 2];
    };
    return lines
      .map((ln) => ({ ln, k: key(ln) }))
      .sort((a, b) => a.k[0] - b.k[0] || a.k[1] - b.k[1])
      .map((o) => o.ln);
  }

  // ------------------------------------------------------------------ colours
  /** Background = median of the box border; text colour = median of the most "inky" pixels. */
  function estimateColors(img, r) {
    const { width: W, data: d } = img;
    const cw = r.x1 - r.x0, ch = r.y1 - r.y0;
    if (cw < 3 || ch < 3) return { bg: [255, 255, 255], fg: [0, 0, 0] };

    const ring = [[], [], []];
    const push = (x, y) => {
      const i = (y * W + x) * 4;
      ring[0].push(d[i]); ring[1].push(d[i + 1]); ring[2].push(d[i + 2]);
    };
    for (let x = r.x0; x < r.x1; x++) { push(x, r.y0); push(x, r.y1 - 1); }
    for (let y = r.y0; y < r.y1; y++) { push(r.x0, y); push(r.x1 - 1, y); }
    const bg = ring.map(median);

    const dists = [], idx = [];
    for (let y = r.y0; y < r.y1; y++) {
      for (let x = r.x0; x < r.x1; x++) {
        const i = (y * W + x) * 4;
        const dr = d[i] - bg[0], dg = d[i + 1] - bg[1], db = d[i + 2] - bg[2];
        const dist = Math.sqrt(dr * dr + dg * dg + db * db);
        if (dist > 60) { dists.push(dist); idx.push(i); }
      }
    }
    let fg;
    if (dists.length < 3) {
      fg = (bg[0] + bg[1] + bg[2]) / 3 > 128 ? [0, 0, 0] : [255, 255, 255];
    } else {
      const cutoff = percentile(dists, 50);
      const sel = [[], [], []];
      for (let k = 0; k < dists.length; k++) {
        if (dists[k] >= cutoff) {
          const i = idx[k];
          sel[0].push(d[i]); sel[1].push(d[i + 1]); sel[2].push(d[i + 2]);
        }
      }
      fg = sel.map((c) => Math.round(median(c)));
    }
    return { bg, fg };
  }

  // ---------------------------------------------------------------- erase text
  function dilate(mask, W, H, k) {
    const r = k >> 1;
    const tmp = new Uint8Array(W * H);
    const out = new Uint8Array(W * H);
    for (let y = 0; y < H; y++) {            // horizontal pass (running count)
      const row = y * W;
      let count = 0;
      for (let x = 0; x < Math.min(r, W); x++) count += mask[row + x];
      for (let x = 0; x < W; x++) {
        if (x + r < W) count += mask[row + x + r];
        if (x - r - 1 >= 0) count -= mask[row + x - r - 1];
        tmp[row + x] = count > 0 ? 1 : 0;
      }
    }
    for (let x = 0; x < W; x++) {            // vertical pass
      let count = 0;
      for (let y = 0; y < Math.min(r, H); y++) count += tmp[y * W + x];
      for (let y = 0; y < H; y++) {
        if (y + r < H) count += tmp[(y + r) * W + x];
        if (y - r - 1 >= 0) count -= tmp[(y - r - 1) * W + x];
        out[y * W + x] = count > 0 ? 1 : 0;
      }
    }
    return out;
  }

  /**
   * Fill masked pixels from the outside in ("onion peel"), each from the average of
   * its already-known neighbours, then smooth the filled area a little.
   */
  function inpaint(img, mask) {
    const W = img.width, H = img.height;
    const src = img.data;
    const out = new Uint8ClampedArray(src);
    const known = new Uint8Array(W * H);
    const queued = new Uint8Array(W * H);
    for (let i = 0; i < W * H; i++) known[i] = mask[i] ? 0 : 1;

    const N8 = [[-1, 0, 1], [1, 0, 1], [0, -1, 1], [0, 1, 1],
                [-1, -1, 0.7], [1, -1, 0.7], [-1, 1, 0.7], [1, 1, 0.7]];

    let frontier = [];
    for (let y = 0; y < H; y++) {
      for (let x = 0; x < W; x++) {
        const i = y * W + x;
        if (known[i]) continue;
        for (const [dx, dy] of N8) {
          const nx = x + dx, ny = y + dy;
          if (nx >= 0 && ny >= 0 && nx < W && ny < H && known[ny * W + nx]) {
            frontier.push(i); queued[i] = 1; break;
          }
        }
      }
    }

    while (frontier.length) {
      const colors = new Float32Array(frontier.length * 3);
      for (let f = 0; f < frontier.length; f++) {
        const i = frontier[f], x = i % W, y = (i / W) | 0;
        let r = 0, g = 0, b = 0, wsum = 0;
        for (const [dx, dy, w] of N8) {
          const nx = x + dx, ny = y + dy;
          if (nx < 0 || ny < 0 || nx >= W || ny >= H) continue;
          const n = ny * W + nx;
          if (!known[n]) continue;
          r += out[n * 4] * w; g += out[n * 4 + 1] * w; b += out[n * 4 + 2] * w; wsum += w;
        }
        if (wsum) { colors[f * 3] = r / wsum; colors[f * 3 + 1] = g / wsum; colors[f * 3 + 2] = b / wsum; }
      }
      const next = [];
      for (let f = 0; f < frontier.length; f++) {
        const i = frontier[f];
        out[i * 4] = colors[f * 3]; out[i * 4 + 1] = colors[f * 3 + 1]; out[i * 4 + 2] = colors[f * 3 + 2];
        known[i] = 1;
      }
      for (let f = 0; f < frontier.length; f++) {
        const i = frontier[f], x = i % W, y = (i / W) | 0;
        for (const [dx, dy] of N8) {
          const nx = x + dx, ny = y + dy;
          if (nx < 0 || ny < 0 || nx >= W || ny >= H) continue;
          const n = ny * W + nx;
          if (!known[n] && !queued[n]) { queued[n] = 1; next.push(n); }
        }
      }
      frontier = next;
    }

    // Two passes of a 3x3 box blur, only inside the filled area, to hide the onion rings.
    for (let pass = 0; pass < 2; pass++) {
      const copy = new Uint8ClampedArray(out);
      for (let y = 1; y < H - 1; y++) {
        for (let x = 1; x < W - 1; x++) {
          const i = y * W + x;
          if (!mask[i]) continue;
          for (let c = 0; c < 3; c++) {
            let s = 0;
            for (let dy = -1; dy <= 1; dy++)
              for (let dx = -1; dx <= 1; dx++) s += copy[((y + dy) * W + x + dx) * 4 + c];
            out[i * 4 + c] = s / 9;
          }
        }
      }
    }
    return new ImageData(out, W, H);
  }

  function eraseText(img, lines) {
    const W = img.width, H = img.height, d = img.data;
    const mask = new Uint8Array(W * H);
    let maxLineH = 0;
    for (const ln of lines) {
      const r = clippedRect(ln, W, H);
      if (r.x1 <= r.x0 || r.y1 <= r.y0) continue;
      const { bg } = estimateColors(img, r);
      // The OCR box is axis-aligned, so "inside the polygon" is just the unpadded box.
      const bx0 = Math.max(0, Math.floor(ln.x0)), by0 = Math.max(0, Math.floor(ln.y0));
      const bx1 = Math.min(W, Math.ceil(ln.x1)), by1 = Math.min(H, Math.ceil(ln.y1));
      for (let y = by0; y < by1; y++) {
        for (let x = bx0; x < bx1; x++) {
          const i = y * W + x, p = i * 4;
          const dr = d[p] - bg[0], dg = d[p + 1] - bg[1], db = d[p + 2] - bg[2];
          if (dr * dr + dg * dg + db * db > 35 * 35) mask[i] = 1;
        }
      }
      maxLineH = Math.max(maxLineH, r.y1 - r.y0);
    }
    const k = Math.max(3, Math.floor(maxLineH * 0.08) | 1);
    return inpaint(img, dilate(mask, W, H, k));
  }

  function imageDataToPngDataUrl(imgData) {
    const c = document.createElement("canvas");
    c.width = imgData.width;
    c.height = imgData.height;
    c.getContext("2d").putImageData(imgData, 0, 0);
    return c.toDataURL("image/png");
  }

  // ---------------------------------------------------------------- pptx build
  async function buildPptx(img, lines, opts) {
    const W = img.width, H = img.height;
    let slideW = SLIDE_WIDTH_IN, slideH = (SLIDE_WIDTH_IN * H) / W;
    if (slideH > MAX_SLIDE_IN) { slideW *= MAX_SLIDE_IN / slideH; slideH = MAX_SLIDE_IN; }
    const inPerPx = slideW / W;

    const pptx = new PptxGenJS();
    pptx.defineLayout({ name: "IMAGE", width: slideW, height: slideH });
    pptx.layout = "IMAGE";
    const slide = pptx.addSlide();

    let backgroundUrl = null;
    if (opts.background !== "none") {
      const bgImg = opts.background === "clean" ? eraseText(img, lines) : img;
      backgroundUrl = imageDataToPngDataUrl(bgImg);
      slide.addImage({ data: backgroundUrl, x: 0, y: 0, w: slideW, h: slideH });
    }

    for (const ln of lines) {
      const { fg } = estimateColors(img, clippedRect(ln, W, H));
      const bw = ln.x1 - ln.x0, bh = ln.y1 - ln.y0;
      const sizePt = Math.max(6, bh * inPerPx * 72 * opts.fontScale);
      slide.addText(ln.text, {
        x: ln.x0 * inPerPx,
        y: ln.y0 * inPerPx,
        w: Math.max(bw * inPerPx, 0.01),
        h: Math.max(bh * inPerPx, 0.01),
        fontFace: opts.font,
        fontSize: Math.round(sizePt * 2) / 2,
        color: toHex(fg),
        margin: 0,
        align: "left",
        valign: "middle",
        wrap: false,
        fit: "none",
      });
    }

    const blob = await pptx.write({ outputType: "blob" });
    return { blob, backgroundUrl };
  }

  /** Full pipeline for one file. Returns { blob, text, lines, previewUrl } or { lines: [] }. */
  async function convertImage(worker, file, opts) {
    const { canvas, imageData } = await loadImage(file);
    const lines = readingOrder(await runOcr(worker, canvas, opts.minConf));
    if (!lines.length) return { lines };
    // Yield so the UI can repaint before the heavy erase step.
    await new Promise((r) => setTimeout(r, 0));
    const { blob, backgroundUrl } = await buildPptx(imageData, lines, opts);
    return { blob, lines, text: lines.map((l) => l.text).join("\n"), previewUrl: backgroundUrl };
  }

  window.ImageToEditable = { convertImage };
})();
