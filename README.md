# image-to-editable
take an image and convert the text to live editable text

## Use it

Open the GitHub Pages site, then drag images in, click to browse, or paste a screenshot. Each image becomes a
`.pptx` where every line of text is a real, editable text box over a cleaned copy of the image.

Everything runs in the browser, so images are never uploaded anywhere. The page loads two libraries from
jsDelivr (Tesseract.js for text recognition, PptxGenJS for slides). On first use it also downloads the
language data (about 10 MB), which the browser then caches.

## Files

| File | What it is |
| --- | --- |
| `index.html`, `style.css`, `app.js` | The web page and its UI |
| `convert.js` | Conversion engine: OCR, text-colour detection, erasing the old text, building the slide |
| `image_to_editable_app.py` | The original desktop (Tkinter) version, kept for reference |

## Publish on GitHub Pages

1. Push to `main`.
2. In the repo, go to **Settings → Pages**. Under **Build and deployment**, choose **Deploy from a branch**,
   then `main` and `/ (root)`, and save.
3. After a minute or so the site is live at `https://<owner>.github.io/image-to-editable/`.

Pages on a private repo needs a paid GitHub plan. The site itself is public to anyone with the link,
unless you're on GitHub Enterprise Cloud.

## Run locally

Browsers won't run the page from `file://`. Serve the folder instead:

```sh
python3 -m http.server 8000
# then open http://localhost:8000
```
