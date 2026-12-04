(function () {
  "use strict";

  const $ = (id) => document.getElementById(id);
  const drop = $("drop"), fileInput = $("file"), queueEl = $("queue"), queueHead = $("queueHead");
  const engineStatus = $("engineStatus");

  const items = [];          // { id, file, name, status, result, el }
  let nextId = 1;
  let running = false;

  // ------------------------------------------------------------------ options
  const scale = $("scale"), scaleOut = $("scaleOut"), conf = $("conf"), confOut = $("confOut");
  scale.addEventListener("input", () => (scaleOut.value = Number(scale.value).toFixed(2) + "×"));
  conf.addEventListener("input", () => (confOut.value = conf.value));

  // Remember settings between visits.
  const SETTINGS_KEY = "image-to-editable:settings";
  try {
    const s = JSON.parse(localStorage.getItem(SETTINGS_KEY) || "{}");
    if (s.font) $("font").value = s.font;
    if (s.scale) scale.value = s.scale;
    if (s.conf != null) conf.value = s.conf;
    if (s.lang) $("lang").value = s.lang;
    if (s.bg) document.querySelector(`input[name=bg][value="${s.bg}"]`)?.click();
  } catch (_) { /* ignore */ }
  scale.dispatchEvent(new Event("input"));
  conf.dispatchEvent(new Event("input"));

  function currentOpts() {
    const opts = {
      font: $("font").value.trim() || "Arial",
      fontScale: Number(scale.value),
      background: document.querySelector("input[name=bg]:checked").value,
      minConf: Number(conf.value),
      lang: $("lang").value,
    };
    try {
      localStorage.setItem(SETTINGS_KEY, JSON.stringify({
        font: opts.font, scale: scale.value, conf: conf.value, lang: opts.lang, bg: opts.background,
      }));
    } catch (_) { /* ignore */ }
    return opts;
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
  const IMAGE_RE = /^image\/(png|jpe?g|bmp|webp|gif|tiff)$/i;
  const EXT_RE = /\.(png|jpe?g|bmp|webp|gif|tiff?)$/i;

  function addFiles(fileList) {
    const files = [...fileList].filter((f) => IMAGE_RE.test(f.type) || EXT_RE.test(f.name));
    if (!files.length) return;
    for (const file of files) {
      const name = file.name && file.name !== "image.png"
        ? file.name
        : `pasted-${new Date().toISOString().slice(0, 19).replace(/[:T]/g, "-")}.png`;
      const item = { id: nextId++, file, name, status: "queued", result: null };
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
    const thumb = document.createElement("img");
    thumb.className = "thumb";
    thumb.alt = "";
    thumb.src = URL.createObjectURL(item.file);
    li.innerHTML = `
      <div class="meta">
        <div class="name"></div>
        <div class="status"></div>
        <div class="bar"><span></span></div>
      </div>
      <div class="actions"></div>`;
    li.prepend(thumb);
    li.querySelector(".name").textContent = item.name;
    updateItem(item, li);
    return li;
  }

  function updateItem(item, li = item.el, progress) {
    const status = li.querySelector(".status");
    const bar = li.querySelector(".bar");
    const actions = li.querySelector(".actions");
    li.dataset.state = item.status;
    bar.hidden = item.status !== "working";
    if (progress != null) bar.firstElementChild.style.width = Math.round(progress * 100) + "%";

    switch (item.status) {
      case "queued": status.textContent = "Waiting…"; break;
      case "working": status.textContent = item.stage || "Working…"; break;
      case "done": status.textContent = `${item.result.lines.length} text line${item.result.lines.length === 1 ? "" : "s"} found`; break;
      case "empty": status.textContent = "No text found. Try lowering the minimum confidence under Advanced."; break;
      case "error": status.textContent = "Something went wrong: " + item.error; break;
    }

    actions.replaceChildren();
    if (item.status === "done") {
      actions.append(
        button("Download .pptx", "primary", () => download(item.result.blob, pptxName(item))),
        button("Copy text", "ghost", (b) => copyText(item.result.text, b)),
      );
    }
    if (!running || item.status !== "working") {
      actions.append(button("Remove", "link", () => removeItem(item)));
    }
    $("downloadAll").disabled = !items.some((i) => i.status === "done");
  }

  function button(label, cls, onClick) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = cls;
    b.textContent = label;
    b.addEventListener("click", () => onClick(b));
    return b;
  }

  function stem(name) { return name.replace(/\.[^.]+$/, ""); }
  function pptxName(item) { return `${stem(item.name)}_editable.pptx`; }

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
    URL.revokeObjectURL(item.el.querySelector(".thumb").src);
    item.el.remove();
    if (!items.length) queueHead.hidden = true;
    $("downloadAll").disabled = !items.some((i) => i.status === "done");
  }

  $("clearAll").addEventListener("click", () => {
    [...items].filter((i) => i.status !== "working").forEach(removeItem);
  });

  $("downloadAll").addEventListener("click", async () => {
    // Browsers may ask once to allow multiple downloads.
    for (const item of items.filter((i) => i.status === "done")) {
      download(item.result.blob, pptxName(item));
      await new Promise((r) => setTimeout(r, 400));
    }
  });

  $("rerun").addEventListener("click", () => {
    items.forEach((i) => { if (i.status !== "working") { i.status = "queued"; i.result = null; updateItem(i); } });
    processQueue();
  });

  // -------------------------------------------------------------- processing
  async function processQueue() {
    if (running) return;
    running = true;
    try {
      let item;
      while ((item = items.find((i) => i.status === "queued"))) {
        const opts = currentOpts();
        item.status = "working";
        item.stage = "Reading text…";
        updateItem(item, item.el, 0);
        progressCb = (m) => {
          if (m.status === "recognizing text") updateItem(item, item.el, m.progress * 0.85);
        };
        try {
          const w = await getWorker(opts.lang);
          const run = window.ImageToEditable.convertImage(w, item.file, opts);
          // After OCR finishes, the remaining time is spent building the slide.
          const stageTimer = setInterval(() => {
            if (item.el.querySelector(".bar span").style.width === "85%") {
              item.stage = "Building slide…";
              updateItem(item, item.el, 0.9);
              clearInterval(stageTimer);
            }
          }, 150);
          const result = await run;
          clearInterval(stageTimer);
          item.result = result;
          item.status = result.lines.length ? "done" : "empty";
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
