#!/usr/bin/env python3
"""
Image -> Editable PowerPoint  (drag & drop tool, Mac + Windows)
v1.0 - 2026-11-24

Drop one or more images on the window. For each image it creates a .pptx where
every line of text is a real, editable text box over a cleaned copy of the image.
"""
import io
import math
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

try:
    import cv2
    import numpy as np
    from PIL import Image, ImageOps
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
    from pptx.util import Emu, Pt
except ImportError as exc:
    _r = tk.Tk()
    _r.withdraw()
    messagebox.showerror(
        "Missing libraries",
        f"{exc}\n\nPlease reinstall the app or contact the tool owner.",
    )
    sys.exit(1)

APP_TITLE = "Image → Editable PowerPoint"
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp"}
SLIDE_WIDTH_EMU = 12192000  # 13.333 in (16:9)


# =========================================================================== #
# Conversion engine
# =========================================================================== #
def load_image(path):
    img = Image.open(path)
    img = ImageOps.exif_transpose(img).convert("RGB")
    return np.array(img)


def run_ocr(engine, img_rgb, min_conf):
    bgr = cv2.cvtColor(img_rgb, cv2.COLOR_RGB2BGR)
    result, _ = engine(bgr)
    lines = []
    for box, text, conf in (result or []):
        if float(conf) < min_conf or not str(text).strip():
            continue
        lines.append({"text": str(text), "pts": np.array(box, dtype=np.float32)})
    return lines


def box_geometry(pts):
    p0, p1, _, p3 = pts
    width = float(np.linalg.norm(p1 - p0))
    height = float(np.linalg.norm(p3 - p0))
    angle = math.degrees(math.atan2(p1[1] - p0[1], p1[0] - p0[0]))
    if abs(angle) < 1.5:
        angle = 0.0
    cx, cy = pts.mean(axis=0)
    return float(cx), float(cy), width, height, angle


def clipped_rect(pts, shape, pad=2):
    h, w = shape[:2]
    x0 = max(0, int(math.floor(pts[:, 0].min())) - pad)
    y0 = max(0, int(math.floor(pts[:, 1].min())) - pad)
    x1 = min(w, int(math.ceil(pts[:, 0].max())) + pad)
    y1 = min(h, int(math.ceil(pts[:, 1].max())) + pad)
    return x0, y0, x1, y1


def estimate_colors(img, rect):
    x0, y0, x1, y1 = rect
    crop = img[y0:y1, x0:x1].astype(np.float32)
    if crop.shape[0] < 3 or crop.shape[1] < 3:
        return np.array([255, 255, 255], np.float32), (0, 0, 0)
    ring = np.concatenate([crop[0], crop[-1], crop[:, 0], crop[:, -1]])
    bg = np.median(ring, axis=0)
    dist = np.linalg.norm(crop - bg, axis=2)
    fg_mask = dist > 60
    if fg_mask.sum() < 3:
        fg = (0, 0, 0) if bg.mean() > 128 else (255, 255, 255)
    else:
        cutoff = np.percentile(dist[fg_mask], 50)
        sel = fg_mask & (dist >= cutoff)
        fg = tuple(int(v) for v in np.median(crop[sel], axis=0))
    return bg, fg


def erase_text(img, lines):
    h, w = img.shape[:2]
    mask = np.zeros((h, w), np.uint8)
    max_line_h = 0
    for ln in lines:
        x0, y0, x1, y1 = clipped_rect(ln["pts"], img.shape)
        if x1 <= x0 or y1 <= y0:
            continue
        bg, _ = estimate_colors(img, (x0, y0, x1, y1))
        crop = img[y0:y1, x0:x1].astype(np.float32)
        dist = np.linalg.norm(crop - bg, axis=2)
        poly = np.zeros((y1 - y0, x1 - x0), np.uint8)
        cv2.fillPoly(poly, [(ln["pts"] - [x0, y0]).astype(np.int32)], 255)
        ink = ((dist > 35) & (poly > 0)).astype(np.uint8) * 255
        mask[y0:y1, x0:x1] |= ink
        max_line_h = max(max_line_h, y1 - y0)
    k = max(3, int(max_line_h * 0.08) | 1)
    mask = cv2.dilate(mask, np.ones((k, k), np.uint8))
    return cv2.inpaint(img, mask, 3, cv2.INPAINT_TELEA)


def reading_order(lines):
    def key(ln):
        cx, cy, _, bh, _ = box_geometry(ln["pts"])
        return (round(cy / max(bh * 0.5, 1)), cx)
    return sorted(lines, key=key)


def build_pptx(img_rgb, lines, out_path, font_name, font_scale, background):
    h, w = img_rgb.shape[:2]
    emu_per_px = SLIDE_WIDTH_EMU / w
    prs = Presentation()
    prs.slide_width = Emu(SLIDE_WIDTH_EMU)
    prs.slide_height = Emu(int(h * emu_per_px))
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    if background != "none":
        pic = erase_text(img_rgb, lines) if background == "clean" else img_rgb
        buf = io.BytesIO()
        Image.fromarray(pic).save(buf, format="PNG")
        buf.seek(0)
        slide.shapes.add_picture(buf, 0, 0, prs.slide_width, prs.slide_height)

    for ln in lines:
        cx, cy, bw, bh, angle = box_geometry(ln["pts"])
        _, fg = estimate_colors(img_rgb, clipped_rect(ln["pts"], img_rgb.shape))
        left = int((cx - bw / 2) * emu_per_px)
        top = int((cy - bh / 2) * emu_per_px)
        tb = slide.shapes.add_textbox(left, top, max(int(bw * emu_per_px), 1),
                                      max(int(bh * emu_per_px), 1))
        tf = tb.text_frame
        tf.word_wrap = False
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.LEFT
        run = para.add_run()
        run.text = ln["text"]
        size_pt = max(6.0, (bh * emu_per_px / 12700.0) * font_scale)
        run.font.size = Pt(round(size_pt * 2) / 2)
        run.font.name = font_name
        run.font.color.rgb = RGBColor(*fg)
        if angle:
            tb.rotation = angle
    prs.save(str(out_path))


def convert_image(engine, path, outdir, opts):
    """Returns (pptx_path, n_lines) or (None, 0) if no text was found."""
    img = load_image(path)
    lines = reading_order(run_ocr(engine, img, opts["min_conf"]))
    if not lines:
        return None, 0
    outdir.mkdir(parents=True, exist_ok=True)
    pptx_path = outdir / f"{path.stem}_editable.pptx"
    build_pptx(img, lines, pptx_path, opts["font"], opts["font_scale"], opts["background"])
    (outdir / f"{path.stem}_text.txt").write_text(
        "\n".join(l["text"] for l in lines), encoding="utf-8")
    return pptx_path, len(lines)


def open_folder(path):
    path = str(path)
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa
    elif sys.platform == "darwin":
        subprocess.run(["open", path])
    else:
        subprocess.run(["xdg-open", path])


# =========================================================================== #
# GUI
# =========================================================================== #
class App:
    def __init__(self, root, dnd_ok):
        self.root = root
        self.dnd_ok = dnd_ok
        self.q = queue.Queue()
        self.engine = None
        self.busy = False
        self.files = []
        self.out_folder = None
        self.last_out = None
        self.build_ui()
        self.root.after(100, self.poll)

    def build_ui(self):
        r = self.root
        r.title(APP_TITLE)
        r.geometry("660x700")
        r.minsize(580, 620)

        text = ("Drag & drop images here\nor click to browse" if self.dnd_ok
                else "Click here to choose images\n(drag & drop isn't available on this machine)")
        self.drop = tk.Label(r, text=text, relief="groove", bd=3, height=6, bg="#f1f3f6",
                             font=("Helvetica", 15), cursor="hand2")
        self.drop.pack(fill="x", padx=14, pady=(14, 8))
        self.drop.bind("<Button-1>", lambda e: self.browse())
        if self.dnd_ok:
            from tkinterdnd2 import DND_FILES
            self.drop.drop_target_register(DND_FILES)
            self.drop.dnd_bind("<<Drop>>", self.on_drop)

        lf = ttk.LabelFrame(r, text="Images to convert")
        lf.pack(fill="both", expand=False, padx=14, pady=4)
        self.listbox = tk.Listbox(lf, height=6, selectmode="extended")
        sb = ttk.Scrollbar(lf, orient="vertical", command=self.listbox.yview)
        self.listbox.config(yscrollcommand=sb.set)
        self.listbox.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=6)
        sb.pack(side="right", fill="y", pady=6, padx=(0, 6))

        row = ttk.Frame(r)
        row.pack(fill="x", padx=14)
        ttk.Button(row, text="Add images…", command=self.browse).pack(side="left")
        ttk.Button(row, text="Remove selected", command=self.remove_selected).pack(side="left", padx=6)
        ttk.Button(row, text="Clear all", command=self.clear).pack(side="left")

        of = ttk.LabelFrame(r, text="Options")
        of.pack(fill="x", padx=14, pady=8)

        ttk.Label(of, text="Font:").grid(row=0, column=0, sticky="w", padx=8, pady=4)
        self.font_var = tk.StringVar(value="Arial")
        ttk.Combobox(of, textvariable=self.font_var, width=22,
                     values=["Arial", "Calibri", "Helvetica", "Verdana", "Times New Roman",
                             "Segoe UI", "Georgia"]).grid(row=0, column=1, sticky="w", pady=4)

        ttk.Label(of, text="Text size:").grid(row=1, column=0, sticky="w", padx=8, pady=4)
        self.scale_var = tk.DoubleVar(value=0.75)
        ttk.Scale(of, from_=0.5, to=1.1, variable=self.scale_var, length=180).grid(
            row=1, column=1, sticky="w", pady=4)
        ttk.Label(of, text="(smaller ← → larger)").grid(row=1, column=2, sticky="w", padx=6)

        ttk.Label(of, text="Background:").grid(row=2, column=0, sticky="nw", padx=8, pady=4)
        self.bg_var = tk.StringVar(value="clean")
        bgf = ttk.Frame(of)
        bgf.grid(row=2, column=1, columnspan=2, sticky="w", pady=4)
        ttk.Radiobutton(bgf, text="Keep image, erase old text (recommended)",
                        variable=self.bg_var, value="clean").pack(anchor="w")
        ttk.Radiobutton(bgf, text="Keep image exactly as is (text will look doubled)",
                        variable=self.bg_var, value="original").pack(anchor="w")
        ttk.Radiobutton(bgf, text="No image, just the text on a blank slide",
                        variable=self.bg_var, value="none").pack(anchor="w")

        ttk.Label(of, text="Save to:").grid(row=3, column=0, sticky="nw", padx=8, pady=4)
        self.out_mode = tk.StringVar(value="same")
        sf = ttk.Frame(of)
        sf.grid(row=3, column=1, columnspan=2, sticky="w", pady=4)
        ttk.Radiobutton(sf, text="Same folder as each image", variable=self.out_mode,
                        value="same").pack(anchor="w")
        cf = ttk.Frame(sf)
        cf.pack(anchor="w")
        ttk.Radiobutton(cf, text="Another folder:", variable=self.out_mode,
                        value="choose").pack(side="left")
        ttk.Button(cf, text="Choose…", command=self.choose_out).pack(side="left", padx=6)
        self.out_label = ttk.Label(cf, text="(none chosen)")
        self.out_label.pack(side="left")

        self.go = ttk.Button(r, text="Convert to PowerPoint", command=self.start)
        self.go.pack(fill="x", padx=14, pady=(2, 6), ipady=6)
        self.progress = ttk.Progressbar(r, mode="determinate")
        self.progress.pack(fill="x", padx=14)

        self.log_box = tk.Text(r, height=7, state="disabled", wrap="word", bg="#fafafa")
        self.log_box.pack(fill="both", expand=True, padx=14, pady=8)
        self.open_btn = ttk.Button(r, text="Open output folder", command=self.open_out,
                                   state="disabled")
        self.open_btn.pack(pady=(0, 12))

    def on_drop(self, event):
        self.add_paths(self.root.tk.splitlist(event.data))

    def browse(self):
        if self.busy:
            return
        paths = filedialog.askopenfilenames(
            title="Choose images",
            filetypes=[("Images", "*.png *.jpg *.jpeg *.bmp *.tif *.tiff *.webp"),
                       ("All files", "*.*")])
        self.add_paths(paths)

    def add_paths(self, paths):
        added = 0
        for raw in paths:
            p = Path(raw)
            cands = sorted(p.iterdir()) if p.is_dir() else [p]
            for c in cands:
                if c.is_file() and c.suffix.lower() in IMAGE_EXTS and c not in self.files:
                    self.files.append(c)
                    self.listbox.insert("end", str(c))
                    added += 1
        if added:
            self.log(f"Added {added} image(s).")

    def remove_selected(self):
        for i in reversed(self.listbox.curselection()):
            self.listbox.delete(i)
            del self.files[i]

    def clear(self):
        if not self.busy:
            self.listbox.delete(0, "end")
            self.files.clear()

    def choose_out(self):
        d = filedialog.askdirectory(title="Choose output folder")
        if d:
            self.out_folder = Path(d)
            self.out_label.config(text=d if len(d) < 40 else "…" + d[-38:])
            self.out_mode.set("choose")

    def open_out(self):
        if self.last_out:
            open_folder(self.last_out)

    def log(self, msg):
        self.log_box.config(state="normal")
        self.log_box.insert("end", msg + "\n")
        self.log_box.see("end")
        self.log_box.config(state="disabled")

    def poll(self):
        try:
            while True:
                kind, val = self.q.get_nowait()
                if kind == "log":
                    self.log(val)
                elif kind == "progress":
                    self.progress["value"] = val
                elif kind == "done":
                    self.busy = False
                    self.go.config(state="normal")
                    if val:
                        self.last_out = val
                        self.open_btn.config(state="normal")
        except queue.Empty:
            pass
        self.root.after(100, self.poll)

    def start(self):
        if self.busy:
            return
        if not self.files:
            messagebox.showinfo(APP_TITLE, "Drop or add at least one image first.")
            return
        if self.out_mode.get() == "choose" and not self.out_folder:
            messagebox.showinfo(APP_TITLE, "Click 'Choose…' to pick an output folder.")
            return
        opts = {"font": self.font_var.get() or "Arial",
                "font_scale": float(self.scale_var.get()),
                "background": self.bg_var.get(),
                "min_conf": 0.5}
        self.busy = True
        self.go.config(state="disabled")
        self.open_btn.config(state="disabled")
        self.progress.config(maximum=len(self.files), value=0)
        threading.Thread(
            target=self.worker,
            args=(list(self.files), self.out_mode.get(), self.out_folder, opts),
            daemon=True).start()

    def worker(self, files, mode, out_folder, opts):
        last_dir = None
        try:
            if self.engine is None:
                self.q.put(("log", "Loading text-recognition engine (first time takes a moment)…"))
                from rapidocr_onnxruntime import RapidOCR
                self.engine = RapidOCR()
            ok = 0
            for i, f in enumerate(files, 1):
                self.q.put(("log", f"[{i}/{len(files)}] {f.name} …"))
                try:
                    outdir = f.parent if mode == "same" else out_folder
                    pptx, n = convert_image(self.engine, f, outdir, opts)
                    if pptx:
                        ok += 1
                        last_dir = outdir
                        self.q.put(("log", f"    ✓ {n} text lines → {pptx.name}"))
                    else:
                        self.q.put(("log", "    ! No text found in this image."))
                except Exception as e:
                    self.q.put(("log", f"    ✗ Failed: {e}"))
                self.q.put(("progress", i))
            self.q.put(("log", f"Done. {ok} of {len(files)} converted."))
        except Exception as e:
            self.q.put(("log", f"Error: {e}"))
        finally:
            self.q.put(("done", last_dir))


def main():
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    dnd_ok = False
    try:
        from tkinterdnd2 import TkinterDnD
        root = TkinterDnD.Tk()
        dnd_ok = True
    except Exception:
        root = tk.Tk()
    App(root, dnd_ok)
    root.mainloop()


if __name__ == "__main__":
    main()