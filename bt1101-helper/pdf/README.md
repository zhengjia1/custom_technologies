# BT1101 Prose Lab — PDF edition

`npm run build` turns `../index.html` into `../BT1101 Prose Lab.pdf`, a fillable PDF that runs the website's own JavaScript inside **Adobe Acrobat Reader** (desktop, JavaScript enabled). Browser PDF viewers, macOS Preview and phone apps can open the file but cannot run it.

## Using the PDF

- Each operation has its own page (24 in all), laid out like the website. Click an operation in the sidebar, or type into the sidebar search and press Tab.
- Type into a box and the rest of the page follows about a third of a second after you pause; leaving the box (Tab, or a click elsewhere) finishes it. The Universal detector's input and the sidebar search act only when you leave them, because both can turn the page.
- Dropdowns open a pop-up menu with the current choice ticked; plot types are grouped under their categories.
- Acrobat cannot write to the clipboard or select a whole field from a script. A Copy button puts the exact copied text into the yellow box in its panel; click the box, press Ctrl+A, then Ctrl+C (Cmd+A, Cmd+C on a Mac). Each box and the status line say so.
- The website's warnings (chart axes, regression units, placeholder names, K-means scaling, known population SD) appear as Acrobat dialogs.
- The status line at the top right shows the website's messages ("Sample loaded", "Prose copied") and any errors.

Differences a PDF cannot avoid: pages do not reflow, so fields that appear only for some choices keep their space; the Paste buttons, dark mode and sidebar resizing are left out; completed cards stay open and show **Done!** instead of collapsing.

## How it works

1. `src/extract.js` takes the page markup and scripts from `index.html` unchanged.
2. `src/minidom.js` and `src/env.js` provide the browser objects the website needs (DOM, events, selectors, timers, clipboard) so its code runs in Acrobat, which has JavaScript but no web page.
3. `src/explore.js` tries every option, toggle and sample of each operation to learn which elements can appear, and every combination of the controls that change the layout (plot type, interval type, …). A PDF cannot reflow, so each distinct layout is drawn separately. The PDF has one page per operation, in the website's order; an operation's layouts are layers of its page, each holding that layout's drawing and fields, and the script shows the layer your choices call for. The search is cached in `.build/layouts-cache.json` until `index.html` changes.
4. `src/capture-page.js` opens `index.html` in headless Edge or Chrome and measures every box, word and control.
5. `src/pdfwriter.js` draws those pages with the website's Source Sans Pro and colours, and places form fields over the controls.
6. `src/bridge.js` connects the fields to the website: edits and clicks become DOM events, and the page's state is copied back into the fields.
7. `src/lowering.js` compiles everything to ES5 and `src/polyfills.js` supplies the few newer built-ins the website uses (Acrobat's engine dates from 2013); `build.js` embeds the result as a document-level script.

## Building and testing

```bash
npm install
npm run build            # version from package.json "pdfVersion" (ddmmyy_hhmm)
npm run build:dark       # dark theme, written to "../BT1101 Prose Lab (Dark Mode).pdf"
node build.js 021126_2300 --theme=dark
node build.js --theme=dark "--out=BT1101 Prose Lab (Dark Mode) v2.pdf"   # write to another file
npm test
```

## Speed

Measured in Acrobat Reader 26 (test/acrobat-bench.js), these are the costs that matter, and what the build does about each:

- **Acrobat interprets the script** (there is no JIT), at roughly 0.1 microseconds a step, and a function call costs several. The compiled code therefore uses index loops and direct calls, and minidom answers searches from indexes. General-purpose polyfills and iterator-based output were about half of every action.
- **The first text a script changes costs 0.3 to 1.1 seconds**, once, in any PDF: Acrobat starts its text engine. Nothing is written while the file opens; the program starts just after the first page has appeared, or when something is used before that.
- **Changing a field costs 0.4 to 5 ms** (a button's colour 5, long text 3, short text 1, showing or hiding 0.4). The build runs the PDF's own program on a fresh copy of the website and draws every page in that starting state: text, hidden fields, greyed-out controls. The bridge then changes only what differs, and fills a hidden field in before showing it. Acrobat's echo of the program's own writes is ignored. The first symbol Acrobat needs a substitute font for (≤, β, H₀) costs another 0.1 s, so the program meets those while idle.
- **Turning to a blank page takes Acrobat 60 to 70 ms**, which no page can beat; more fields on a page add to its first display. Layouts of an operation share every field that is the same in the same place.

Each operation is shown one page at a time. A sidebar click opens the operation and fills in its page before showing it.

To time the PDF in Acrobat itself, build with `--append-script=test/acrobat-bench.js` (see that file) and open the result with its window visible.

Building needs Microsoft Edge or Google Chrome installed. The first build after `index.html` changes searches every layout and takes several minutes; later builds reuse `.build/layouts-cache.json` and `.build/captures-<theme>.json` and take seconds. If the PDF is open in Acrobat (which locks it), the build writes `… (new).pdf` beside it instead. Tests compare minidom with jsdom step by step, run the PDF's own script in an ES5 sandbox that imitates Acrobat's API, and give that script and the real `index.html` the same input to check that every field shows the same output (`test/parity.js`; `node test/parity.js fuzz <seed> <steps>` tries random use). `node test/live-preview.mjs <dir> [operation…]` renders pages as Acrobat would show them after loading samples.

Rebuild the PDF after every change to `index.html`; it embeds a copy of the website.
