# image-to-editable
take an image and convert the text to live editable text

Turn images and PDFs into files with real, editable text: PowerPoint, PDF, Word or Markdown.
It runs entirely in your browser, so nothing is uploaded or installed.

**Open it:** https://bh-relevate.github.io/image-to-editable/

## How to use

1. **Add your files.** Drag images (PNG, JPG, WebP, BMP, GIF, TIFF) or PDFs onto the drop box, click the
   box to browse, or paste a screenshot with ⌘V / Ctrl+V. You can add several at once.
2. **Choose how to save.** Under **Save as** on the right, pick PowerPoint, PDF, Word or Markdown.
3. **Adjust if needed** (optional):
   - **Font**: the font used for the new text.
   - **Text size**: make the new text smaller or larger to match the original.
   - **Background**: keep the image and erase the old text (recommended), keep the image exactly as is,
     or use a blank page.
   - **Advanced → Text language** and **Minimum confidence**: click **Re-run** after changing these.
4. **Download.** When a file says "text lines found", click **Download**. The **Also** links give you
   the other formats, **Copy text** copies the plain text, and **Download all** saves every file at once.

You can change the format, font, text size or background after a file is done and download again. There's
no need to re-add it.

### Which format should I pick?

| Format | What you get | Use it when |
| --- | --- | --- |
| PowerPoint (`.pptx`) | One slide per image or PDF page. Each line of text is an editable text box over a cleaned copy of the image | You want to edit the words on a slide while keeping the design |
| PDF (`.pdf`) | The same layout, with real, selectable and searchable text over the image | You want it to look the same, but with searchable and copyable text |
| Word (`.docx`) | The text in reading order, with headings and bullet lists picked up from the layout (no images) | You only need the words, for example to rewrite or reuse copy |
| Markdown (`.md`) | The same structure as plain text, with `#` headings and `-` lists | Wikis, docs tools, or pasting into an AI chat |

### Tips and troubleshooting

- **Best results** come from sharp, high-resolution images with clear contrast between the text and the
  background. Screenshots work better than photos of screens.
- **The first file is slower.** The page downloads its text-recognition data (about 10 MB) once. Later
  files and visits are faster.
- **Text is too big or too small** in PowerPoint or PDF? Move the **Text size** slider and download again.
- **The old text shows through or looks doubled?** Set **Background** to "erase old text". On busy photos,
  the erased area can look a little smudged.
- **Junk text boxes** from logos or pictures? Open **Advanced**, raise **Minimum confidence**, then click
  **Re-run**.
- **"No text found"?** Lower **Minimum confidence**, or check that **Text language** matches the image,
  then click **Re-run**.
- **Some words are wrong.** Text recognition isn't perfect, so check names, numbers and figures before
  sharing.
- **Long PDFs** are processed one page at a time and can take a while. Keep the tab open until they finish.
- **Download all only saves one file?** Your browser may ask once to allow multiple downloads. Allow it,
  then try again.

## How it works

Text is read once per file, so you can switch format, font, text size or background and download again
without waiting. Changing the language or minimum confidence needs **Re-run**.

Everything runs in the browser, so files are never uploaded anywhere. The page loads its libraries from
jsDelivr: Tesseract.js (text recognition), PDF.js (reading PDFs), PptxGenJS, jsPDF and docx (writing files).
On first use it also downloads the language data (about 10 MB), which the browser then caches.

PDF pages are rendered as images and read the same way as images, so scanned PDFs work too. PDF output
uses standard fonts (Helvetica, Times or Courier, chosen from the font setting), which cover Western
European characters only.

## Files

| File | What it is |
| --- | --- |
| `index.html`, `style.css`, `app.js` | The web page and its UI |
| `convert.js` | Conversion engine: reading PDFs, OCR, text-colour detection, erasing the old text, and writing each output format |
| `image_to_editable_app.py` | The original desktop (Tkinter) version, kept for reference |

## Publish on GitHub Pages

1. Push to `main`.
2. In the repo, go to **Settings → Pages**. Under **Build and deployment**, choose **Deploy from a branch**,
   then `main` and `/ (root)`, and save.
3. After a minute or so the site is live at `https://<owner>.github.io/image-to-editable/`.

Pages on a private repo needs a paid GitHub plan. The site itself is public to anyone with the link,
unless you're on GitHub Enterprise Cloud.

## Look and feel

The page follows the ELE Cosmic Design System (the `ai-design-system` repo). It uses Montserrat, the system's
spacing, radius, colour and effect tokens, the Top Nav app shell, and its button hierarchy: only one solid
button (**Choose files**) is on screen, and everything else is outlined.

It has both of the system's themes: **Solar Data** (light) and **Deep Space** (dark). On the first visit
it follows the computer's light or dark setting. The moon/sun button in the top bar switches themes, and
the choice is remembered.

In `style.css`, tokens that have a CSS name in Figma use that exact name (`--md-*`, `--rh-*`,
`--color-border-*`, `--spacing-*`, `--radius-*`). Tokens with no CSS name in Figma use a local `--app-*`
name, with the token path in a comment beside it.

## Making changes

GitHub Pages lets browsers cache files for 10 minutes. When you change `style.css`, `convert.js` or
`app.js`, bump the `?v=` number on all three in `index.html`. Otherwise people can get the new page with
old scripts, which shows up as errors like "PptxGenJS is not defined".

## Run locally

Browsers won't run the page from `file://`. Serve the folder instead:

```sh
python3 -m http.server 8000
# then open http://localhost:8000
```
