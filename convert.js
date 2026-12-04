/*
 * Conversion engine: a browser port of image_to_editable_app.py, extended for PDFs and more outputs.
 *
 *   analyze():  image or PDF -> pages -> OCR lines (Tesseract.js) -> text colours
 *               -> cleaned background with the old text erased (mask + inpaint)
 *   build*():   pages -> .pptx (PptxGenJS) | .pdf (jsPDF) | .docx (docx) | .md
 *
 * Recognition runs once per file; every output format is built from the same analysis,
 * so changing format, font, size or background never needs another OCR pass.
 */
(function () {
  "use strict";

  const SLIDE_WIDTH_IN = 13.333; // 16:9 width used for plain images, same as the desktop app
  const MAX_SLIDE_IN = 56;       // PowerPoint's largest allowed slide dimension
  const PDF_TARGET_PX = 2400;    // long side, in pixels, that PDF pages are rendered at for OCR

  const LIBS = {
    pptx: "https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js",
    jspdf: "https://cdn.jsdelivr.net/npm/jspdf@2.5.2/dist/jspdf.umd.min.js",
    docx: "https://cdn.jsdelivr.net/npm/docx@9.0.2/build/index.umd.js",
    pdfjs: "https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.min.js",
    pdfjsWorker: "https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js",
  };

  // ------------------------------------------------------------------ helpers
  const scriptCache = {};
  function loadScript(src) {
    if (!scriptCache[src]) {
      scriptCache[src] = new Promise((resolve, reject) => {
        const s = document.createElement("script");
        s.src = src;
        s.onload = resolve;
        s.onerror = () => { delete scriptCache[src]; reject(new Error("Couldn't load " + src.split("/npm/")[1] + ". Check your connection.")); };
        document.head.appendChild(s);
      });
    }
    return scriptCache[src];
  }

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

  /** For outputs on a white page (Word, Markdown): keep dark colours, turn light ones black. */
  function readableOnWhite(rgb) {
    const lum = (0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]) / 255;
    return lum < 0.55 ? rgb : [0, 0, 0];
  }

  function isPdf(file) {
    return file.type === "application/pdf" || /\.pdf$/i.test(file.name || "");
  }

  function canvasToPng(canvas) { return canvas.toDataURL("image/png"); }

  function imageDataToPng(imgData) {
    const c = document.createElement("canvas");
    c.width = imgData.width;
    c.height = imgData.height;
    c.getContext("2d").putImageData(imgData, 0, 0);
    return canvasToPng(c);
  }

  const tick = () => new Promise((r) => setTimeout(r, 0));

  // ------------------------------------------------------------ page sources
  async function imagePage(file) {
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
    return { canvas, inPerPx: SLIDE_WIDTH_IN / canvas.width };
  }

  async function openPdf(file) {
    await loadScript(LIBS.pdfjs);
    const pdfjsLib = window.pdfjsLib;
    pdfjsLib.GlobalWorkerOptions.workerSrc = LIBS.pdfjsWorker;
    const data = new Uint8Array(await file.arrayBuffer());
    try {
      return await pdfjsLib.getDocument({ data }).promise;
    } catch (err) {
      if (err && err.name === "PasswordException") throw new Error("This PDF is password-protected.");
      throw err;
    }
  }

  async function pdfPage(pdf, n) {
    const page = await pdf.getPage(n);
    const base = page.getViewport({ scale: 1 }); // 1 unit = 1 point = 1/72 in
    const scale = Math.min(4, Math.max(1.5, PDF_TARGET_PX / Math.max(base.width, base.height)));
    const vp = page.getViewport({ scale });
    const canvas = document.createElement("canvas");
    canvas.width = Math.round(vp.width);
    canvas.height = Math.round(vp.height);
    const ctx = canvas.getContext("2d", { willReadFrequently: true });
    ctx.fillStyle = "#fff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    page.cleanup();
    return { canvas, inPerPx: 1 / (72 * scale) };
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
    const out = new Uint8ClampedArray(img.data);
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

  // ------------------------------------------------------------------ analyze
  /**
   * Read every page of an image or PDF.
   * onStage(pageIndex, pageCount, stage) is called as work progresses; stage is "ocr" or "clean".
   * Returns { pages: [{ width, height, inPerPx, lines, originalUrl, cleanUrl }], lineCount }.
   */
  async function analyze(worker, file, opts, onStage = () => {}) {
    let count = 1, getPage;
    if (isPdf(file)) {
      const pdf = await openPdf(file);
      count = pdf.numPages;
      getPage = (i) => pdfPage(pdf, i + 1);
    } else {
      getPage = () => imagePage(file);
    }

    const pages = [];
    let lineCount = 0;
    for (let i = 0; i < count; i++) {
      onStage(i, count, "render");
      const { canvas, inPerPx } = await getPage(i);
      const W = canvas.width, H = canvas.height;
      const imageData = canvas.getContext("2d").getImageData(0, 0, W, H);

      onStage(i, count, "ocr");
      const lines = readingOrder(await runOcr(worker, canvas, opts.minConf));
      for (const ln of lines) ln.fg = estimateColors(imageData, clippedRect(ln, W, H)).fg;

      onStage(i, count, "clean");
      await tick(); // let the UI repaint before the heavy erase step
      const originalUrl = canvasToPng(canvas);
      const cleanUrl = lines.length ? imageDataToPng(eraseText(imageData, lines)) : originalUrl;

      pages.push({ width: W, height: H, inPerPx, lines, originalUrl, cleanUrl });
      lineCount += lines.length;
      canvas.width = canvas.height = 0; // free the pixel buffer
    }
    return { pages, lineCount };
  }

  // --------------------------------------------------------- text structure
  const LIST_RE = /^\s*([•·▪◦‣●○■□\-–—*]|\d{1,3}[.)])\s+/;

  /**
   * Group a page's lines into blocks (paragraphs, headings, list items) for the
   * flowing outputs. Uses only geometry: spacing, size changes and alignment.
   */
  function groupBlocks(lines, bodyHeight) {
    if (!lines.length) return [];
    const hMed = bodyHeight || median(lines.map((l) => l.y1 - l.y0));
    const blocks = [];
    let cur = null, prev = null;

    for (const ln of lines) {
      const h = ln.y1 - ln.y0;
      const list = LIST_RE.exec(ln.text);
      let startNew = !cur || !!list || !!cur.list;
      if (!startNew) {
        const ph = prev.y1 - prev.y0;
        const gap = ln.y0 - prev.y1;
        const sameRow = ln.y0 < prev.y1 - 0.3 * Math.min(h, ph);
        const sizeJump = Math.max(h, ph) / Math.max(1, Math.min(h, ph)) > 1.3;
        const shifted = Math.abs(ln.x0 - cur.x0) > 2 * hMed;
        startNew = sameRow || gap > 0.9 * Math.max(h, ph) || sizeJump || shifted;
      }
      if (startNew) {
        cur = { lines: [], x0: ln.x0, list: list ? { ordered: /\d/.test(list[1]) } : null };
        blocks.push(cur);
      }
      cur.lines.push(ln);
      prev = ln;
    }

    return blocks.map((b) => {
      let text = "";
      for (const ln of b.lines) {
        if (!text) text = ln.text;
        else if (/[A-Za-z]-$/.test(text) && /^[a-z]/.test(ln.text)) text = text.slice(0, -1) + ln.text; // re-join hyphenated words
        else text += " " + ln.text;
      }
      if (b.list) text = text.replace(LIST_RE, "");
      const h = median(b.lines.map((l) => l.y1 - l.y0));
      const ratio = h / hMed;
      const short = b.lines.length <= 2 && !b.list;
      const level = short && ratio >= 1.8 ? 1 : short && ratio >= 1.3 ? 2 : 0;
      return { text, level, list: b.list, height: h, fg: b.lines[0].fg };
    });
  }

  /** Typical body-text line height across the whole document, so headings are judged consistently. */
  function bodyHeight(doc) {
    return median(doc.pages.flatMap((p) => p.lines.map((l) => l.y1 - l.y0)));
  }

  function fontSizePt(pxHeight, inPerPx, fontScale) {
    return Math.round(Math.max(6, pxHeight * inPerPx * 72 * fontScale) * 2) / 2;
  }

  // ------------------------------------------------------------- PowerPoint
  async function buildPptx(doc, opts) {
    await loadScript(LIBS.pptx);
    const first = doc.pages[0];
    let slideW = first.width * first.inPerPx, slideH = first.height * first.inPerPx;
    const fit = Math.min(1, MAX_SLIDE_IN / slideW, MAX_SLIDE_IN / slideH);
    slideW *= fit; slideH *= fit;

    const pptx = new PptxGenJS();
    pptx.defineLayout({ name: "PAGE", width: slideW, height: slideH });
    pptx.layout = "PAGE";

    for (const page of doc.pages) {
      // Fit each page inside the slide (pages of a PDF can differ in size).
      const ipp = Math.min(slideW / page.width, slideH / page.height);
      const ox = (slideW - page.width * ipp) / 2, oy = (slideH - page.height * ipp) / 2;
      const slide = pptx.addSlide();
      if (opts.background !== "none") {
        const data = opts.background === "clean" ? page.cleanUrl : page.originalUrl;
        slide.addImage({ data, x: ox, y: oy, w: page.width * ipp, h: page.height * ipp });
      }
      for (const ln of page.lines) {
        const bw = ln.x1 - ln.x0, bh = ln.y1 - ln.y0;
        slide.addText(ln.text, {
          x: ox + ln.x0 * ipp,
          y: oy + ln.y0 * ipp,
          w: Math.max(bw * ipp, 0.01),
          h: Math.max(bh * ipp, 0.01),
          fontFace: opts.font,
          fontSize: fontSizePt(bh, ipp, opts.fontScale),
          color: toHex(ln.fg),
          margin: 0,
          align: "left",
          valign: "middle",
          wrap: false,
          fit: "none",
        });
      }
    }
    return pptx.write({ outputType: "blob" });
  }

  // -------------------------------------------------------------------- PDF
  function pdfFontFor(name) {
    const n = name.toLowerCase();
    if (/times|georgia|garamond|serif|cambria|book/.test(n) && !/sans/.test(n)) return "times";
    if (/courier|mono|consol/.test(n)) return "courier";
    return "helvetica";
  }

  async function buildPdf(doc, opts) {
    await loadScript(LIBS.jspdf);
    const { jsPDF } = window.jspdf;
    const font = pdfFontFor(opts.font);
    let pdf = null;

    for (const page of doc.pages) {
      const ptPerPx = page.inPerPx * 72;
      const w = page.width * ptPerPx, h = page.height * ptPerPx;
      const orientation = w > h ? "landscape" : "portrait";
      if (!pdf) pdf = new jsPDF({ unit: "pt", format: [w, h], orientation, compress: true });
      else pdf.addPage([w, h], orientation);

      if (opts.background !== "none") {
        const data = opts.background === "clean" ? page.cleanUrl : page.originalUrl;
        pdf.addImage(data, "PNG", 0, 0, w, h, undefined, "FAST");
      }
      pdf.setFont(font, "normal");
      for (const ln of page.lines) {
        const bh = ln.y1 - ln.y0;
        pdf.setFontSize(fontSizePt(bh, page.inPerPx, opts.fontScale));
        pdf.setTextColor(ln.fg[0], ln.fg[1], ln.fg[2]);
        pdf.text(ln.text, ln.x0 * ptPerPx, ((ln.y0 + ln.y1) / 2) * ptPerPx, { baseline: "middle" });
      }
    }
    return pdf.output("blob");
  }

  // ------------------------------------------------------------------- Word
  async function buildDocx(doc, opts) {
    await loadScript(LIBS.docx);
    const { Document, Packer, Paragraph, TextRun, HeadingLevel } = window.docx;
    const children = [];
    const body = bodyHeight(doc);

    doc.pages.forEach((page, i) => {
      const blocks = groupBlocks(page.lines, body);
      blocks.forEach((b, j) => {
        const size = Math.min(48, Math.max(8, fontSizePt(b.height, page.inPerPx, opts.fontScale)));
        const run = new TextRun({
          text: b.text,
          font: opts.font,
          size: Math.round(size * 2), // half-points
          color: toHex(readableOnWhite(b.fg)),
          bold: b.level > 0,
        });
        children.push(new Paragraph({
          children: [run],
          heading: b.level === 1 ? HeadingLevel.HEADING_1 : b.level === 2 ? HeadingLevel.HEADING_2 : undefined,
          bullet: b.list && !b.list.ordered ? { level: 0 } : undefined,
          pageBreakBefore: i > 0 && j === 0,
          spacing: { after: 120 },
        }));
      });
      if (!blocks.length && i > 0) children.push(new Paragraph({ children: [], pageBreakBefore: true }));
    });

    const document = new Document({
      creator: "Image → Editable",
      styles: { default: { document: { run: { font: opts.font } } } },
      sections: [{ properties: {}, children }],
    });
    return Packer.toBlob(document);
  }

  // --------------------------------------------------------------- Markdown
  function toMarkdown(doc) {
    // Stop paragraph text from being read as a heading, quote or list.
    const esc = (t) => t.replace(/^([#>+])/, "\\$1").replace(/^(\d+)([.)])(\s)/, "$1\\$2$3");
    const body = bodyHeight(doc);
    const parts = doc.pages.map((page) => {
      let n = 0, out = "", prevList = false;
      for (const b of groupBlocks(page.lines, body)) {
        let md;
        if (b.level) md = "#".repeat(b.level) + " " + b.text;
        else if (b.list) md = b.list.ordered ? `${++n}. ${b.text}` : `- ${b.text}`;
        else md = esc(b.text);
        if (!b.list) n = 0;
        out += (out ? (prevList && b.list ? "\n" : "\n\n") : "") + md; // keep list items together
        prevList = !!b.list;
      }
      return out;
    });
    return parts.join("\n\n---\n\n") + "\n";
  }

  function plainText(doc) {
    return doc.pages.map((p) => p.lines.map((l) => l.text).join("\n")).join("\n\n");
  }

  // ------------------------------------------------------------------ export
  const FORMATS = {
    pptx: { label: "PowerPoint", ext: "pptx", build: buildPptx },
    pdf: { label: "PDF", ext: "pdf", build: buildPdf },
    docx: { label: "Word", ext: "docx", build: buildDocx },
    md: { label: "Markdown", ext: "md", build: async (doc) => new Blob([toMarkdown(doc)], { type: "text/markdown" }) },
  };

  async function build(doc, format, opts) {
    const f = FORMATS[format];
    if (!f) throw new Error("Unknown format: " + format);
    return f.build(doc, opts);
  }

  window.ImageToEditable = { analyze, build, FORMATS, plainText, isPdf };
})();
