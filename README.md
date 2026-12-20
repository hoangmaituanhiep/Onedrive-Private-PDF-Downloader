# Onedrive-Private-PDF-Downloader
Some greedy people make pdf on onedrive watch-only so I made a script to download pdf. U just need to copy-paste

# Extract slides from an OneDrive/SharePoint viewer into a PDF

## How it works

- The viewer renders each slide as an image whose `src` is a `blob:` URL. A blob URL is a pointer to data in the tab's memory, not a downloadable API, so it only works inside that page.
- The viewer is virtualized (only visible slides are rendered), so you have to scroll through all slides while a script captures each blob as it appears.
- The captured blobs are kept in a JS variable (`store`). A second script reads `store`, converts each image to JPEG, and writes a PDF file by hand, with no libraries.
- Everything lives in the page's memory. If you reload or close the tab, the blobs are gone.

## Requirements

- Chrome or Edge, with DevTools (F12).
- No installs needed.

## Workflow

### Step 1: Open the file and select the right Console context

1. Open the OneDrive link so the slides show in the viewer.
2. Press F12 and open the **Console** tab.
3. In the dropdown at the top-left of the Console (it says `top`), switch to the viewer's iframe. It's usually named something like `WopiFrame`, or has a `sharepoint.com` / `officeapps.live.com` domain.
4. Use the same context for both scripts. If you switch contexts between steps, `store` won't be found.
5. In the console, type **'allow pasting'** exactly even the quote so you can paste my code.

### Step 2: Paste the collector and scroll

Optionally zoom the viewer in first (Ctrl +) so slides render at a higher resolution.

```js
const store = new Map();
setInterval(async () => {
  for (const img of document.querySelectorAll('img')) {
    if (img.src.startsWith('blob:') && !store.has(img.src) && img.naturalWidth > 300) {
      store.set(img.src, null);
      try {
        store.set(img.src, await (await fetch(img.src)).blob());
        console.log('Saved', store.size);
      } catch (e) { store.delete(img.src); }
    }
  }
}, 300);
```

Scroll slowly from the first slide to the last, once, top to bottom. Watch the counter in the Console and compare it to the real page count.

### Step 3: Paste the PDF builder

```js
(async () => {
  let blobs = [];
  if (typeof store !== 'undefined' && store instanceof Map) {
    blobs = [...store.values()].filter(Boolean);
    console.log(`Using store: ${blobs.length} blobs`);
  } else {
    console.warn('No `store` found, scanning the DOM (only visible slides)');
    for (const img of document.querySelectorAll('img')) {
      if (img.src.startsWith('blob:') && img.naturalWidth > 300) {
        try { blobs.push(await (await fetch(img.src)).blob()); } catch (e) {}
      }
    }
    for (const c of document.querySelectorAll('canvas')) {
      if (c.width > 300) blobs.push(await new Promise(r => c.toBlob(r, 'image/png')));
    }
  }
  if (!blobs.length) return console.error('No images found');

  const pages = [];
  for (const b of blobs) {
    const bmp = await createImageBitmap(b);
    const cv = document.createElement('canvas');
    cv.width = bmp.width; cv.height = bmp.height;
    const ctx = cv.getContext('2d');
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height);
    ctx.drawImage(bmp, 0, 0);
    const jpg = await new Promise(r => cv.toBlob(r, 'image/jpeg', 0.92));
    pages.push({ w: bmp.width, h: bmp.height, data: new Uint8Array(await jpg.arrayBuffer()) });
  }

  const enc = new TextEncoder();
  const parts = [], offsets = [];
  let len = 0;
  const push = x => { const u = typeof x === 'string' ? enc.encode(x) : x; parts.push(u); len += u.length; };
  const obj = (id, fn) => { offsets[id] = len; push(`${id} 0 obj\n`); fn(); push('\nendobj\n'); };

  const n = pages.length;
  push('%PDF-1.4\n');
  obj(1, () => push('<< /Type /Catalog /Pages 2 0 R >>'));
  obj(2, () => push(`<< /Type /Pages /Count ${n} /Kids [${pages.map((_, i) => `${3 + 3 * i} 0 R`).join(' ')}] >>`));
  pages.forEach((p, i) => {
    const pg = 3 + 3 * i, ct = pg + 1, im = pg + 2;
    obj(pg, () => push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${p.w} ${p.h}] /Resources << /XObject << /Im0 ${im} 0 R >> >> /Contents ${ct} 0 R >>`));
    const content = `q ${p.w} 0 0 ${p.h} 0 0 cm /Im0 Do Q`;
    obj(ct, () => push(`<< /Length ${content.length} >>\nstream\n${content}\nendstream`));
    obj(im, () => {
      push(`<< /Type /XObject /Subtype /Image /Width ${p.w} /Height ${p.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${p.data.length} >>\nstream\n`);
      push(p.data);
      push('\nendstream');
    });
  });

  const total = 3 + 3 * n;
  const xrefPos = len;
  push(`xref\n0 ${total}\n0000000000 65535 f \n`);
  for (let i = 1; i < total; i++) push(String(offsets[i]).padStart(10, '0') + ' 00000 n \n');
  push(`trailer\n<< /Size ${total} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF`);

  const url = URL.createObjectURL(new Blob(parts, { type: 'application/pdf' }));
  const a = document.createElement('a');
  a.href = url; a.download = 'Tuan14.pdf';
  document.body.appendChild(a); a.click(); a.remove();
  console.log(`Done: ${n} pages`);
})();
```

The PDF downloads automatically. Change `Tuan14.pdf` to rename it.

## Troubleshooting

| Problem | Cause | Fix |
|---|---|---|
| `store is not defined` or the script says "No `store` found" | Different Console context, or the page was reloaded | Select the same iframe as in Step 2. If you reloaded, redo Steps 2 and 3. |
| Fewer pages than the real total | Scrolled too fast, so some slides were never rendered | Reload, run the collector again, and scroll more slowly. |
| Duplicate pages | Viewer created a new blob each time a slide re-rendered | Scroll only once, top to bottom. If it still happens, ask for a dedupe version. |
| Wrong order | Order is the order slides were first detected | Scroll strictly top to bottom. |
| No `<img>` captured at all | Viewer draws on `<canvas>` | Use the fallback in Step 3 for visible slides, or ask for a canvas-based collector. |
| Blurry slides | Low render resolution | Zoom the viewer in before scrolling and re-collect. |
| Download doesn't start | Iframe sandbox blocks downloads | Switch the Console to `top` and open the PDF in a new tab with `window.open(url)`, then save from there. |

## Notes

- The result is image-only: slide text isn't selectable or searchable in the PDF.
