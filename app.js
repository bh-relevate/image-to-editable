(function () {
  "use strict";

  const $ = (id) => document.getElementById(id);
  const drop = $("drop"), fileInput = $("file"), queueEl = $("queue"), queueHead = $("queueHead");
  const engineStatus = $("engineStatus");
  const { analyze, build, FORMATS, plainText, isPdf } = window.ImageToEditable;

  // ------------------------------------------------------------------ theme
  // Solar Data (light) or Deep Space (dark). index.html sets the first value before paint.
  const THEME_KEY = "image-to-editable:theme";
  const themeBtn = $("themeToggle");
  function syncThemeButton() {
    const deep = document.documentElement.dataset.theme === "deep";
    themeBtn.setAttribute("aria-label", deep ? "Switch to light theme" : "Switch to dark theme");
    themeBtn.title = deep ? "Switch to light theme" : "Switch to dark theme";
  }
  themeBtn.addEventListener("click", () => {
    const next = document.documentElement.dataset.theme === "deep" ? "solar" : "deep";
    document.documentElement.dataset.theme = next;
    try { localStorage.setItem(THEME_KEY, next); } catch (_) { /* ignore */ }
    syncThemeButton();
  });
  syncThemeButton();

  // Top-nav tabs: mark the section in view as current.
  const navTabs = [...document.querySelectorAll(".nav-tab")];
  const howSection = $("how");
  function syncNav() {
    const inHow = howSection.getBoundingClientRect().top < window.innerHeight * 0.4;
    navTabs.forEach((a) => a.toggleAttribute("aria-current", (a.getAttribute("href") === "#how") === inHow));
    navTabs.forEach((a) => a.hasAttribute("aria-current") && a.setAttribute("aria-current", "page"));
  }
  window.addEventListener("scroll", syncNav, { passive: true });
  syncNav();

  const items = [];          // { id, file, name, status, doc, cache, el }
  let nextId = 1;
  let running = false;

  // ------------------------------------------------------------------ options
  const scale = $("scale"), scaleOut = $("scaleOut"), conf = $("conf"), confOut = $("confOut");
  scale.addEventListener("input", () => (scaleOut.value = Number(scale.value).toFixed(2) + "×"));
  conf.addEventListener("input", () => (confOut.value = conf.value));

  const FORMAT_HELP = {
    pptx: "One slide per image or PDF page. Each line of text is an editable text box over the image.",
    pdf: "Keeps the original layout, with real, selectable and searchable text over the image.",
    docx: "The text in reading order, with headings and bullet lists picked up from the layout. Images aren't included.",
    md: "Plain text with # headings and - lists. Good for wikis, docs and AI tools. Images aren't included.",
  };

  const format = () => document.querySelector("input[name=format]:checked").value;

  function onFormatChange() {
    const f = format();
    $("formatHelp").textContent = FORMAT_HELP[f];
    const flowing = f === "docx" || f === "md";
    $("bgField").dataset.off = flowing;
    $("bgField").querySelectorAll("input").forEach((i) => (i.disabled = flowing));
    items.forEach((i) => updateItem(i));
    saveSettings();
  }
  document.querySelectorAll("input[name=format]").forEach((r) => r.addEventListener("change", onFormatChange));

  // Remember settings between visits.
  const SETTINGS_KEY = "image-to-editable:settings";
  try {
    const s = JSON.parse(localStorage.getItem(SETTINGS_KEY) || "{}");
    if (s.font) $("font").value = s.font;
    if (s.scale) scale.value = s.scale;
    if (s.conf != null) conf.value = s.conf;
    if (s.lang) $("lang").value = s.lang;
    if (s.bg) { const r = document.querySelector(`input[name=bg][value="${s.bg}"]`); if (r) r.checked = true; }
    if (s.format) { const r = document.querySelector(`input[name=format][value="${s.format}"]`); if (r) r.checked = true; }
  } catch (_) { /* ignore */ }
  scale.dispatchEvent(new Event("input"));
  conf.dispatchEvent(new Event("input"));
  onFormatChange();

  function saveSettings() {
    try {
      localStorage.setItem(SETTINGS_KEY, JSON.stringify({
        font: $("font").value.trim(), scale: scale.value, conf: conf.value, lang: $("lang").value,
        bg: document.querySelector("input[name=bg]:checked").value, format: format(),
      }));
    } catch (_) { /* ignore */ }
  }
  ["font", "scale", "conf", "lang"].forEach((id) => $(id).addEventListener("change", saveSettings));
  document.querySelectorAll("input[name=bg]").forEach((r) => r.addEventListener("change", saveSettings));

  /** Settings that only affect how files are built (no re-run needed). */
  function buildOpts() {
    return {
      font: $("font").value.trim() || "Arial",
      fontScale: Number(scale.value),
      background: document.querySelector("input[name=bg]:checked").value,
    };
  }
  /** Settings that affect text recognition (need a re-run). */
  function ocrOpts() {
    return { minConf: Number(conf.value), lang: $("lang").value };
  }

  // ------------------------------------------------------------- OCR worker
  let worker = null, workerLang = null, progressCb = null;
  async function getWorker(lang) {
    if (worker && workerLang === lang) return worker;
    if (worker) { await worker.terminate(); worker = null; }
    showEngine("Loading text recognition…");
    worker = await Tesseract.createWorker(lang, 1, {
      logger: (m) => progressCb && progressCb(m),
    });
    workerLang = lang;
    hideEngine();
    return worker;
  }
  function showEngine(msg) { engineStatus.textContent = msg; engineStatus.hidden = false; }
  function hideEngine() { engineStatus.hidden = true; }

  // ---------------------------------------------------------------- adding
  const TYPE_RE = /^(image\/(png|jpe?g|bmp|webp|gif|tiff)|application\/pdf)$/i;
  const EXT_RE = /\.(png|jpe?g|bmp|webp|gif|tiff?|pdf)$/i;

  function addFiles(fileList) {
    const files = [...fileList].filter((f) => TYPE_RE.test(f.type) || EXT_RE.test(f.name));
    if (!files.length) return;
    for (const file of files) {
      const name = file.name && file.name !== "image.png"
        ? file.name
        : `pasted-${new Date().toISOString().slice(0, 19).replace(/[:T]/g, "-")}.png`;
      const item = { id: nextId++, file, name, status: "queued", doc: null, cache: new Map() };
      item.el = renderItem(item);
      queueEl.appendChild(item.el);
      items.push(item);
    }
    queueHead.hidden = false;
    processQueue();
  }

  drop.addEventListener("click", (e) => { if (e.target !== fileInput) { e.preventDefault(); fileInput.click(); } });
  drop.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") { e.preventDefault(); fileInput.click(); }
  });
  fileInput.addEventListener("change", () => { addFiles(fileInput.files); fileInput.value = ""; });

  ["dragenter", "dragover"].forEach((t) => document.addEventListener(t, (e) => {
    e.preventDefault(); drop.classList.add("over");
  }));
  ["dragleave", "drop"].forEach((t) => document.addEventListener(t, (e) => {
    e.preventDefault();
    if (t === "drop" || !e.relatedTarget) drop.classList.remove("over");
  }));
  document.addEventListener("drop", (e) => addFiles(e.dataTransfer.files));
  document.addEventListener("paste", (e) => {
    const files = [...(e.clipboardData?.items || [])]
      .filter((it) => it.kind === "file").map((it) => it.getAsFile()).filter(Boolean);
    if (files.length) addFiles(files);
  });

  // -------------------------------------------------------------- rendering
  function renderItem(item) {
    const li = document.createElement("li");
    li.className = "item";
    li.innerHTML = `
      <div class="thumb"></div>
      <div class="meta">
        <div class="name"></div>
        <div class="status"></div>
        <div class="bar"><span></span></div>
      </div>
      <div class="actions"></div>`;
    setThumb(li, isPdf(item.file) ? null : URL.createObjectURL(item.file));
    li.querySelector(".name").textContent = item.name;
    updateItem(item, li);
    return li;
  }

  function setThumb(li, src) {
    const box = li.querySelector(".thumb");
    if (box.dataset.url) URL.revokeObjectURL(box.dataset.url);
    if (!src) { box.className = "thumb pdf"; box.textContent = "PDF"; return; }
    const img = document.createElement("img");
    img.alt = "";
    img.src = src;
    if (src.startsWith("blob:")) box.dataset.url = src;
    box.className = "thumb";
    box.replaceChildren(img);
  }

  function statusText(item) {
    switch (item.status) {
      case "queued": return "Waiting…";
      case "working": return item.stage || "Working…";
      case "done": {
        const pages = item.doc.pages.length, lines = item.doc.lineCount;
        const p = pages > 1 ? `${pages} pages · ` : "";
        return `${p}${lines} text line${lines === 1 ? "" : "s"} found`;
      }
      case "empty": return "No text found. Try lowering the minimum confidence under Advanced, then Re-run.";
      case "error": return "Something went wrong: " + item.error;
    }
    return "";
  }

  function updateItem(item, li = item.el, progress) {
    if (!li) return;
    const bar = li.querySelector(".bar");
    const actions = li.querySelector(".actions");
    li.dataset.state = item.status;
    li.querySelector(".status").textContent = statusText(item);
    bar.hidden = item.status !== "working";
    if (progress != null) bar.firstElementChild.style.width = Math.round(progress * 100) + "%";

    actions.replaceChildren();
    if (item.status === "done") {
      const f = format();
      const main = button(`Download ${FORMATS[f].label}`, "btn btn-ghost btn-sm", (b) => downloadItem(item, f, b));
      const also = document.createElement("div");
      also.className = "also";
      also.append("Also:");
      for (const other of Object.keys(FORMATS)) {
        if (other !== f) also.append(button(FORMATS[other].label, "btn-link", (b) => downloadItem(item, other, b)));
      }
      also.append(button("Copy text", "btn-link", (b) => copyText(plainText(item.doc), b)));
      const col = document.createElement("div");
      col.className = "download-col";
      col.append(main, also);
      actions.append(col);
    }
    if (item.status !== "working") actions.append(button("Remove", "btn-link subtle", () => removeItem(item)));
    $("downloadAll").disabled = !items.some((i) => i.status === "done");
    $("downloadAll").textContent = `Download all (${FORMATS[format()].label})`;
  }

  function button(label, cls, onClick) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = cls;
    b.textContent = label;
    b.addEventListener("click", () => onClick(b));
    return b;
  }

  // -------------------------------------------------------------- downloads
  function stem(name) { return name.replace(/\.[^.]+$/, ""); }
  function outName(item, f) {
    return f === "md" ? `${stem(item.name)}.md` : `${stem(item.name)}_editable.${FORMATS[f].ext}`;
  }

  async function getBlob(item, f) {
    const opts = buildOpts();
    const key = f + JSON.stringify(f === "md" ? {} : opts);
    if (!item.cache.has(key)) item.cache.set(key, build(item.doc, f, opts));
    try {
      return await item.cache.get(key);
    } catch (err) {
      item.cache.delete(key);
      throw err;
    }
  }

  async function downloadItem(item, f, btn) {
    const old = btn && btn.textContent;
    if (btn) { btn.disabled = true; btn.textContent = "Preparing…"; }
    try {
      download(await getBlob(item, f), outName(item, f));
    } catch (err) {
      console.error(err);
      item.status = "error";
      item.error = `couldn't build the ${FORMATS[f].label} file (${err?.message || err})`;
      updateItem(item);
      return;
    } finally {
      if (btn && btn.isConnected) { btn.disabled = false; btn.textContent = old; }
    }
  }

  function download(blob, filename) {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10_000);
  }

  async function copyText(text, btn) {
    try {
      await navigator.clipboard.writeText(text);
      const old = btn.textContent;
      btn.textContent = "Copied ✓";
      setTimeout(() => (btn.textContent = old), 1500);
    } catch (_) {
      download(new Blob([text], { type: "text/plain" }), "text.txt");
    }
  }

  function removeItem(item) {
    const i = items.indexOf(item);
    if (i >= 0) items.splice(i, 1);
    setThumb(item.el, null);
    item.el.remove();
    if (!items.length) queueHead.hidden = true;
    $("downloadAll").disabled = !items.some((i) => i.status === "done");
  }

  $("clearAll").addEventListener("click", () => {
    [...items].filter((i) => i.status !== "working").forEach(removeItem);
  });

  $("downloadAll").addEventListener("click", async (e) => {
    const btn = e.currentTarget, f = format(), label = btn.textContent;
    btn.disabled = true;
    btn.textContent = "Preparing…";
    // Browsers may ask once to allow multiple downloads.
    for (const item of items.filter((i) => i.status === "done")) {
      await downloadItem(item, f);
      await new Promise((r) => setTimeout(r, 400));
    }
    btn.disabled = false;
    btn.textContent = label;
  });

  $("rerun").addEventListener("click", () => {
    items.forEach((i) => {
      if (i.status !== "working") { i.status = "queued"; i.doc = null; i.cache.clear(); updateItem(i); }
    });
    processQueue();
  });

  // -------------------------------------------------------------- processing
  const STAGE_LABEL = { render: "Opening page…", ocr: "Reading text…", clean: "Cleaning background…" };

  async function processQueue() {
    if (running) return;
    running = true;
    try {
      let item;
      while ((item = items.find((i) => i.status === "queued"))) {
        const opts = ocrOpts();
        item.status = "working";
        item.stage = isPdf(item.file) ? "Opening PDF…" : "Reading text…";
        updateItem(item, item.el, 0);

        let page = 0, pages = 1, stage = "render";
        const report = (frac) => {
          const pre = pages > 1 ? `Page ${page + 1} of ${pages}: ` : "";
          item.stage = pre + STAGE_LABEL[stage];
          updateItem(item, item.el, (page + frac) / pages);
        };
        progressCb = (m) => { if (stage === "ocr" && m.status === "recognizing text") report(0.1 + m.progress * 0.75); };

        try {
          const w = await getWorker(opts.lang);
          const doc = await analyze(w, item.file, opts, (i, n, s) => {
            page = i; pages = n; stage = s;
            report(s === "render" ? 0 : s === "ocr" ? 0.1 : 0.88);
          });
          item.doc = doc;
          item.status = doc.lineCount ? "done" : "empty";
          if (isPdf(item.file) && doc.pages[0]) setThumb(item.el, doc.pages[0].originalUrl);
        } catch (err) {
          console.error(err);
          item.status = "error";
          item.error = err?.message || String(err);
          hideEngine();
        }
        progressCb = null;
        updateItem(item);
      }
    } finally {
      running = false;
      items.forEach((i) => updateItem(i));
    }
  }
})();
