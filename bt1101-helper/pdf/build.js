// Builds "BT1101 Prose Lab.pdf" from ../index.html.
//   node build.js              uses pdfVersion from package.json
//   node build.js 021126_2300  sets the version (ddmmyy_hhmm)
//
// 1. Run the website on minidom to learn which elements each operation can show.
// 2. Open the website in headless Edge and measure every box, word and control.
// 3. Draw those pages into the PDF and lay form fields over the controls.
// 4. Compile the website script, minidom and the bridge to ES5 for Acrobat.

const fs = require("fs");
const path = require("path");
const { pathToFileURL } = require("url");
const esbuild = require("esbuild");
const acorn = require("acorn");
const { extractWebsite, writeAppModule } = require("./src/extract.js");
const { buildPdf, labelFields } = require("./src/pdfwriter.js");
const { lowerToES5 } = require("./src/lowering.js");
const { loadWebsiteFonts, drawableCodePoints } = require("./src/fonts.js");

const ROOT = __dirname;
const BUILD = path.join(ROOT, ".build");
const INDEX = path.join(ROOT, "..", "index.html");
// node build.js [ddmmyy_hhmm] [--theme=dark]
const THEME = (process.argv.find(arg => arg.startsWith("--theme=")) || "--theme=light").slice(8) === "dark" ? "dark" : "light";
// --out=<file> writes somewhere else (a path relative to the repository's bt1101-helper folder).
const OUT_ARG = (process.argv.find(arg => arg.startsWith("--out=")) || "").slice(6);
const OUTPUT = OUT_ARG ? path.resolve(ROOT, "..", OUT_ARG) : path.join(ROOT, "..", THEME === "dark" ? "BT1101 Prose Lab (Dark Mode).pdf" : "BT1101 Prose Lab.pdf");
// --append-script=<file> adds a script after the program (test/acrobat-bench.js measures in Acrobat).
const APPEND_SCRIPT = (process.argv.find(arg => arg.startsWith("--append-script=")) || "").slice(16);
const BROWSERS = ["C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe", "C:/Program Files/Google/Chrome/Application/chrome.exe", "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome", "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge", "/usr/bin/google-chrome", "/usr/bin/chromium"];
const VIEWPORT_WIDTH = 1280;
const NO_SCRIPT_MESSAGE = "Starting. If this message stays, JavaScript is not running: open this file in Adobe Acrobat Reader on a computer, with JavaScript enabled.";

function parseVersion(value) {
  const match = String(value || "").trim().match(/^v?(\d{2})(\d{2})(\d{2})_(\d{2})(\d{2})h?$/i);
  if (!match) throw new Error(`Version must look like ddmmyy_hhmm, got "${value}"`);
  const [, day, month, year, hour, minute] = match.map(Number);
  const date = new Date(Date.UTC(2000 + year, month - 1, day, hour, minute));
  if (date.getUTCDate() !== day || date.getUTCMonth() !== month - 1 || date.getUTCHours() !== hour || date.getUTCMinutes() !== minute) throw new Error(`Version "${value}" is not a real date and time`);
  return `${match[1]}${match[2]}${match[3]}_${match[4]}${match[5]}`;
}

function bundleNodeLibraries(site) {
  writeAppModule(site, path.join(BUILD, "app.js"));
  esbuild.buildSync({ entryPoints: [path.join(ROOT, "src", "refs.js")], bundle: true, format: "cjs", platform: "node", outfile: path.join(BUILD, "refs-node.js"), logLevel: "error" });
  fs.writeFileSync(path.join(BUILD, "node-entry.js"), `
    import * as dom from "../src/minidom.js";
    import { createBrowser, installNumberLocale } from "../src/env.js";
    import { runApp } from "./app.js";
    import { createBridge } from "../src/bridge.js";
    export { dom, createBrowser, installNumberLocale, runApp, createBridge };
  `);
  esbuild.buildSync({ entryPoints: [path.join(BUILD, "node-entry.js")], bundle: true, format: "cjs", platform: "node", outfile: path.join(BUILD, "node-bundle.js"), logLevel: "error" });
  [path.join(BUILD, "refs-node.js"), path.join(BUILD, "node-bundle.js")].forEach(file => { delete require.cache[file]; });
  return require(path.join(BUILD, "node-bundle.js"));
}

function makeBoot(lib, site) {
  return () => {
    const tasks = { micro: [], timers: [], seq: 0, now: 0 };
    const errors = [];
    const browser = lib.createBrowser(site.body, tasks, { reportError: error => errors.push(error) });
    const app = lib.runApp(browser.globals);
    browser.drain();
    if (errors.length) throw errors[0];
    return { document: browser.document, drain: browser.drain, app, Event: lib.dom.Event, browser };
  };
}

function operationList(boot) {
  const { app } = boot();
  const list = [{ id: "universal", title: "Universal detector" }];
  app.groups.forEach(group => group.items.forEach(([id, title]) => list.push({ id, title })));
  return list;
}

// Pages to capture: each layout of each operation, plus, where an operation has more than
// one layout, a catch-all page with every element visible for any state not foreseen.
// The document reads as the website's operation list: each operation's default layout, in
// order. Other layouts follow at the end, reached only when the operation's state needs them,
// so scrolling never passes through an operation's alternative layouts.
function pagePlan(operations, explorations, layouts) {
  const main = [], extra = [];
  operations.forEach(operation => {
    const layout = layouts[operation.id];
    layout.variants.forEach((variant, index) => (index === 0 ? main : extra).push({ operation, settings: variant.settings, sig: variant.sig, unhide: false, first: index === 0 }));
    if (layout.variants.length > 1) extra.push({ operation, settings: [], sig: null, unhide: true, first: false });
  });
  return main.concat(extra);
}

// What the PDF's own program would set a layout's fields to when it is first shown: the
// program is run here, on a fresh copy of the website, against stand-in fields. The PDF is
// then drawn in that state, so that in Acrobat the first visit finds almost nothing to change.
function startingState(lib, boot, refs, registry, plan, pageIndex, mainIndex) {
  const session = boot();
  const fields = {};
  const host = {
    getField: name => fields[name] || (fields[name] = { name, value: "", display: 0, readonly: false, buttonSetCaption() {}, setFocus() {} }),
    setPage() {}, getPage: () => -1, setDelay() {}, setLayer() {}, popUp: () => null, alert: options => (options && options.nType === 2 ? 4 : 1),
    display: { visible: 0, hidden: 1 }, log() {}
  };
  const bridge = lib.createBridge({ host, document: session.document, app: session.app, browser: session.browser, registry, readyMessage: "", pristine: false });
  bridge.pageOpen(mainIndex);
  if (pageIndex !== mainIndex) {
    // Another layout of the operation: reach it the way the layout search did.
    plan[pageIndex].settings.forEach(setting => refs.applySetting(session.document, setting, session.Event));
    refs.acceptAlerts(session.document);
    session.drain();
    bridge.syncPage(pageIndex);
  }
  return bridge.appliedState();
}
// Draws every layout as the website has it when first shown (see startingState), and notes
// that in the registry, so that a first visit has little left to change: each change costs
// Acrobat a few milliseconds.
function drawStartingStates(pages, registry, palette, stateOf) {
  const colour = name => (palette[name] ? { r: palette[name][0], g: palette[name][1], b: palette[name][2], a: 1 } : null);
  const inColour = (field, name) => { if (colour(name)) field.text = Object.assign({}, field.text, { colour: colour(name) }); };
  let hidden = 0, filled = 0, stateful = 0;
  // The website picks its answer options at random. The same picks on every build make
  // builds repeatable; the finished PDF makes its own each time it is opened.
  const random = Math.random;
  let seed = 1101;
  Math.random = () => { seed = (seed * 48271) % 2147483647; return seed / 2147483647; };
  const states = [];
  try { pages.forEach((page, pageIndex) => states.push(stateOf(pageIndex))); } finally { Math.random = random; }
  pages.forEach((page, pageIndex) => {
    const state = states[pageIndex];
    page.fields.forEach(field => {
      const set = state[field.name], spec = registry.fields[field.name];
      if (field.k === "badge") { field.value = "Done!"; field.paint = colour("badge"); inColour(field, "badgeText"); return; }
      if (!set || !spec || field.k === "status" || field.k === "clip") return;
      if (set.visible === false) { field.hidden = true; spec.h = 1; hidden++; return; }
      const mode = set.state;
      // The same colours the program itself gives these states (syncField in src/bridge.js).
      if (mode && mode !== "normal") {
        spec.st = mode; stateful++;
        if (mode === "disabled") {
          if (field.k !== "select") field.locked = true;
          if (field.k === "button" || field.k === "select") inColour(field, "muted");
          if (field.k !== "button") field.paint = colour("disabled");
        } else field.paint = colour(mode === "invalid" ? "errorFill" : mode);
      }
      if ((field.k === "pick" || field.k === "check") && set.readonly) { spec.ro = 1; field.locked = true; }
      if (set.size && spec.b) { spec.z = set.size; field.points = set.size; }
      if (set.fill && (field.k === "out" || field.k === "cardbody") && set.fill !== JSON.stringify(spec.f ? ["RGB"].concat(spec.f) : ["T"])) {
        const parts = JSON.parse(set.fill);
        spec.fl = set.fill; field.paint = { r: parts[1], g: parts[2], b: parts[3], a: 1 };
      }
      if (DRAWN_WITH_TEXT.indexOf(field.k) < 0 || typeof set.value !== "string") return;
      if (set.value === (field.k === "check" ? "Off" : "") && field.k !== "note") return;
      field.value = set.value; spec.v = set.value; filled++;
    });
  });
  console.log(`Starting state: ${hidden} fields drawn hidden, ${filled} with their text, ${stateful} greyed out or highlighted`);
}
// The layouts of one operation are layers of one page, and most of their fields are the
// same thing in the same place. Those are made once and belong to every layer that has
// them: Acrobat loads far fewer fields per page, and changing layout leaves them alone.
function shareFields(pages, registry) {
  const NAMES = { name: 1, pick: 1, d: 1, clip: 1, hover: 1 }, REFERENCES = { c: 1, d: 1, p: 1 };
  const without = (object, keys) => JSON.stringify(object, Object.keys(object).filter(key => !keys[key]).sort().concat(["x", "y", "w", "h", "r", "g", "b", "a", "size", "weight", "colour", "spacing", "transform", "align", "text", "fill", "border"]));
  let shared = 0;
  const known = {};
  pages.forEach((page, pageIndex) => {
    if (!page.layer) return;
    const entry = registry.pages[pageIndex], rename = {}, pool = known[page.phys] || (known[page.phys] = {});
    const ordered = page.fields.filter(field => field.k !== "button" && field.k !== "pick").concat(page.fields.filter(field => field.k === "button" || field.k === "pick"));
    const kept = [];
    ordered.forEach(field => {
      const spec = registry.fields[field.name];
      ["c", "d"].forEach(key => { if (spec[key]) spec[key] = rename[spec[key]] || spec[key]; });
      const id = without(field, NAMES) + without(spec, REFERENCES) + (spec.c || "") + (spec.d || "");
      const twin = pool[id];
      if (twin && twin.layouts.indexOf(pageIndex) < 0) { twin.layouts.push(pageIndex); rename[field.name] = twin.name; delete registry.fields[field.name]; shared++; return; }
      field.layouts = [pageIndex]; pool[id] = field; kept.push(field);
    });
    // A dropdown and the button over it name each other; both are shared, or neither.
    kept.forEach(field => { const spec = registry.fields[field.name]; if (spec.p && rename[spec.p]) spec.p = rename[spec.p]; });
    page.fields = page.fields.filter(field => kept.indexOf(field) >= 0);
    entry.fields = entry.fields.map(name => rename[name] || name);
    if (entry.clip) entry.clip = rename[entry.clip] || entry.clip;
  });
  return shared;
}
const DRAWN_WITH_TEXT = ["text", "search", "select", "plot", "out", "cardbody", "note", "check"];

// Icons the embedded font cannot draw are copied from the browser at 3x and stored as RGB.
async function decodeIcon(png) {
  const { loadImage, createCanvas } = require("@napi-rs/canvas");
  const image = await loadImage(png);
  const canvas = createCanvas(image.width, image.height);
  const context = canvas.getContext("2d");
  context.drawImage(image, 0, 0);
  const rgba = context.getImageData(0, 0, image.width, image.height).data;
  const rgb = Buffer.alloc(image.width * image.height * 3);
  for (let i = 0, j = 0; i < rgba.length; i += 4, j += 3) { rgb[j] = rgba[i]; rgb[j + 1] = rgba[i + 1]; rgb[j + 2] = rgba[i + 2]; }
  return { width: image.width, height: image.height, rgb, key: require("crypto").createHash("sha1").update(rgb).digest("hex").slice(0, 12) };
}

async function captureAll(plan, explorations, layouts, version, drawable) {
  const puppeteer = require("puppeteer-core");
  const executablePath = BROWSERS.find(file => fs.existsSync(file));
  if (!executablePath) throw new Error("Install Microsoft Edge or Google Chrome to capture the page layout.");
  const script = esbuild.buildSync({ entryPoints: [path.join(ROOT, "src", "capture-page.js")], bundle: true, format: "iife", globalName: "PDFCapture", write: false, target: "es2020", logLevel: "error" }).outputFiles[0].text;
  // The first installed browser that starts (an Edge update can leave it refusing to).
  let browser = null;
  for (const file of BROWSERS.filter(name => fs.existsSync(name))) {
    try { browser = await puppeteer.launch({ executablePath: file, headless: true, args: ["--no-first-run", "--disable-extensions", "--force-color-profile=srgb"] }); break; }
    catch (error) { console.log(`${path.basename(file)} did not start; trying the next browser`); }
  }
  if (!browser) throw new Error("No installed browser could be started");
  const captures = [];
  try {
    for (const entry of plan) {
      const operation = entry.operation;
      const page = await browser.newPage();
      await page.setViewport({ width: VIEWPORT_WIDTH, height: 900 });
      await page.emulateMediaFeatures([{ name: "prefers-color-scheme", value: THEME }]);
      // Keep the build offline: the website's update check must not reach the network.
      await page.setRequestInterception(true);
      page.on("request", request => (/^(file|data|blob):/.test(request.url()) ? request.continue() : request.abort()));
      await page.goto(pathToFileURL(INDEX).href, { waitUntil: "load" });
      await page.evaluate(theme => { localStorage.setItem("bt1101-theme", theme); document.documentElement.dataset.theme = theme; }, THEME);
      await page.addScriptTag({ content: script });
      await page.evaluate(() => document.fonts.ready);
      const config = Object.assign({ version: `v${version}h`, unhide: entry.unhide, drawable }, explorations[operation.id]);
      await page.evaluate(id => PDFCapture.open(id), operation.id);
      // Reach the layout, load samples for realistic content, then make sure the layout held.
      await page.evaluate(settings => PDFCapture.applySettings(settings), entry.settings);
      await page.evaluate(id => PDFCapture.loadSamples(id), operation.id);
      await page.evaluate(settings => PDFCapture.applySettings(settings), entry.settings);
      if (entry.sig) {
        const reached = await page.evaluate(tracked => PDFCapture.signature(tracked), layouts[operation.id].tracked);
        if (reached.join("|") !== entry.sig.join("|")) {
          const onlyEdge = reached.filter(ref => entry.sig.indexOf(ref) < 0), onlyNode = entry.sig.filter(ref => reached.indexOf(ref) < 0);
          console.log(`\n  note: ${operation.id} layout ${captures.length} differs in Edge: shown only in Edge ${onlyEdge.join(", ") || "-"}; only in Node ${onlyNode.join(", ") || "-"}`);
        }
      }
      await page.evaluate(value => PDFCapture.prepare(value), config);
      // A viewport as tall as the page, at 3x, so icons can be copied anywhere on it, crisply.
      const fullHeight = await page.evaluate(() => document.documentElement.scrollHeight);
      await page.setViewport({ width: VIEWPORT_WIDTH, height: fullHeight, deviceScaleFactor: 3 });
      await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))));
      const capture = await page.evaluate(value => PDFCapture.measure(value), config);
      capture.palette = await page.evaluate(() => PDFCapture.palette());
      for (const icon of capture.icons) {
        icon.image = await decodeIcon(await page.screenshot({ type: "png", clip: { x: icon.x, y: icon.y, width: icon.w, height: icon.h } }));
      }
      // Hover over each button and sidebar entry and record the colours the browser applies.
      const hovers = [];
      for (let index = 0; index < capture.hovers; index++) {
        const handle = await page.$(`[data-pdf-hover="${index}"]`);
        if (!handle) { hovers.push(null); continue; }
        try { await handle.hover(); hovers.push(await page.evaluate(i => PDFCapture.hoverStyle(i), index)); } catch (error) { hovers.push(null); }
      }
      await page.mouse.move(0, 0);
      capture.fields.forEach(field => { if (field.hover !== undefined && field.hover !== null) field.hoverStyle = hovers[field.hover]; });
      capture.links.forEach(link => { link.hoverStyle = hovers[link.hover]; });
      captures.push(capture);
      await page.close();
      process.stdout.write(".");
    }
  } finally {
    await browser.close();
  }
  process.stdout.write("\n");
  return captures;
}

// Compiles the program for Acrobat: bundle it with the built-ins Acrobat lacks
// (src/polyfills.js), lower it to ES5 (src/lowering.js), and prove that it parses as ES5.
function transpileForAcrobat(entryPath) {
  const modern = esbuild.buildSync({ entryPoints: [entryPath], inject: [path.join(ROOT, "src", "polyfills.js")], bundle: true, format: "iife", globalName: "BT_LIB", write: false, target: "es2020", charset: "utf8", logLevel: "error" }).outputFiles[0].text;
  // One function around everything, so that nothing is looked up on the global object.
  const readable = "var BT_LIB = function () {\n  var BT_toList, BT_spread, BT_Promise;\n" + lowerToES5(modern) + "\n  return BT_LIB;\n}();\n";
  acorn.parse(readable, { ecmaVersion: 5, sourceType: "script" });
  // Acrobat is given the program without spacing, comments or long local names. The
  // readable copy is kept for debugging.
  fs.writeFileSync(path.join(BUILD, "acrobat-readable.js"), readable);
  const final = esbuild.transformSync(readable, { minify: true, target: "es5", charset: "ascii", legalComments: "none" }).code;
  acorn.parse(final, { ecmaVersion: 5, sourceType: "script" });
  return final;
}

// Acrobat has no queueMicrotask or setTimeout; both feed BT_tasks, which src/env.js runs.
const PRELUDE = [
  "var BT_tasks = { micro: [], timers: [], seq: 0, now: 0 };",
  "(function (g) {",
  "  g.queueMicrotask = function (callback) { BT_tasks.micro.push(callback); };",
  "  if (typeof g.setTimeout !== 'function') {",
  "    g.setTimeout = function (callback, delay) { var id = ++BT_tasks.seq; if (typeof callback === 'function') BT_tasks.timers.push({ id: id, due: BT_tasks.now + Math.max(0, Number(delay) || 0), seq: id, fn: callback, args: Array.prototype.slice.call(arguments, 2), interval: 0 }); return id; };",
  "    g.clearTimeout = function (id) { for (var i = 0; i < BT_tasks.timers.length; i++) if (BT_tasks.timers[i].id === id) { BT_tasks.timers.splice(i, 1); return; } };",
  "  }",
  "})(Function('return this')());"
].join("\n");
// Every stage reports into the status line, so a failure in Acrobat says where it stopped:
// "Starting…" stuck means the program failed to load; the build-time text still showing
// means the document script never ran (the page actions then say JavaScript is blocked).
const statusScript = pageCount => [
  "var BT_doc = this, BT_loadStarted = Date.now(), BT_pristine = false;",
  // Only the first page can be in view while the program loads; the others report through
  // their page-open action if it failed.
  "function BT_status(text, all) { for (var i = 0; i < (all ? " + pageCount + " : 1); i++) { try { var f = BT_doc.getField('p' + i + '.status'); if (f) f.value = text; } catch (ignored) {} } }",
  // Nothing is written while the file opens: the first field a script changes costs Acrobat
  // 0.3 to 1.1 s (it starts its text engine), which would hold back the first page.
  "var BT_loadError = null;"
].join("\n");
const pageOpenScript = page => `if (typeof BT_page === 'function') BT_page(${page}); else { try { this.getField('p${page}.status').value = 'The document script did not run. Check Preferences > JavaScript > Enable Acrobat JavaScript, and that the file is not open in Protected View.'; } catch (e) {} }`;
// How long a page must stay in view before its operation opens (scrolling past is free).
const PAGE_SETTLE_MS = 120;
// How long typing must pause before the page is brought up to date with it.
const LIVE_PAUSE_MS = 300;
// Acrobat tints every field blue ("Highlight Existing Fields"). Turn that off while this
// document is open so it looks like the website; the close script restores the setting.
const RESTORE_HIGHLIGHT = "try { if (typeof BT_highlight === 'boolean') app.runtimeHighlight = BT_highlight; } catch (ignored) {}";
const GLUE = [
  "var BT1101 = null, BT_message = '', BT_highlight = null;",
  // The program starts just after the first page has appeared, or when something is used
  // before then. Looking up the first field, starting the website and Acrobat's first text
  // change take about a second together; none of it may hold back opening the file.
  "var BT_startTimer = null, BT_started = false;",
  "function BT_start() {",
  "  if (BT_started) return; BT_started = true;",
  // A file saved after use holds the fields as they were left, not as the build drew them.
  "  try { BT_pristine = BT_doc.getField('p0.status').value === " + JSON.stringify(NO_SCRIPT_MESSAGE) + "; } catch (ignored) {}",
  "  if (BT_loadError || typeof BT_LIB === 'undefined') BT_message = 'Could not load: ' + BT_describe(BT_loadError);",
  "  else { try { BT1101 = BT_LIB.boot({ doc: BT_doc, app: app, display: display, console: console, pristine: BT_pristine }); } catch (error) { BT_message = 'Could not start: ' + BT_describe(error); } }",
  "  if (BT_message) { BT_status(BT_message, true); try { console.println(BT_message); app.alert('BT1101 Prose Lab ' + BT_message); } catch (ignored) {} }",
  "  else { try { BT_idleTimer = app.setTimeOut('BT_idle()', 1500); } catch (ignored) {} }",
  "}",
  "function BT_commit(e) { BT_start(); BT_livePending = null; if (BT1101) BT1101.commit(e.target.name, e.value, e); }",
  // A keystroke in a text box: work out the text as it will be, and once typing pauses let
  // the website see it. Leaving the box commits it as before.
  "var BT_liveTimer = null, BT_livePending = null;",
  "function BT_key(e) {",
  "  if (e.willCommit) return; BT_start(); if (!BT1101) return;",
  "  var text = String(e.value), from = e.selStart, to = e.selEnd;",
  "  if (!(from >= 0)) from = text.length; if (!(to >= from)) to = from;",
  "  BT_livePending = { name: e.target.name, value: text.substring(0, from) + e.change + text.substring(to) };",
  "  try { if (BT_liveTimer) app.clearTimeOut(BT_liveTimer); BT_liveTimer = app.setTimeOut('BT_live()', " + LIVE_PAUSE_MS + "); } catch (ignored) {}",
  "}",
  "function BT_live() { BT_liveTimer = null; var p = BT_livePending; BT_livePending = null; if (BT1101 && p) BT1101.live(p.name, p.value); }",
  "function BT_toggle(e) { BT_start(); if (BT1101) BT1101.toggle(e.target.name, e.target.value !== 'Off'); }",
  "function BT_press(e) { BT_start(); if (BT1101) BT1101.press(e.target.name); }",
  "var BT_pendingPage = null, BT_pageTimer = null;",
  "function BT_pageNow() { BT_start(); BT_pageTimer = null; var n = BT_pendingPage; BT_pendingPage = null; if (BT1101 && n !== null) BT1101.pageOpen(n); }",
  "function BT_page(n) {",
  "  if (BT_started && !BT1101) return;",
  "  BT_pendingPage = n;",
  "  try { if (BT_pageTimer) app.clearTimeOut(BT_pageTimer); BT_pageTimer = app.setTimeOut('BT_pageNow()', " + PAGE_SETTLE_MS + "); }",
  "  catch (error) { BT_pageNow(); }",
  "}",
  // Sidebar entries: the operation opens and its page is filled in before the page is shown.
  // (Before the program has started, the page as drawn is right: show it, then start.)
  "function BT_nav(n) { if (!BT1101) { BT_doc.pageNum = n; BT_page(n); return; } BT_pendingPage = null; BT1101.navigate(n); }",
  // Shortly after loading, while nothing else is happening, the other pages' status lines
  // are filled in. (Acrobat discards a timer whose handle is not kept.)
  "var BT_idleTimer = null;",
  "function BT_idle() { BT_idleTimer = null; if (BT1101) BT1101.idle(); BT_warm(); }",
  // The first symbol Acrobat lacks in a font costs it about 0.1 s, while it finds a
  // substitute. Meet the usual ones now rather than in the middle of an answer.
  "function BT_warm() { for (var i = 0; i < 2; i++) { try { var f = BT_doc.getField('warm' + i); f.value = '\u2264\u2265\u2260\u2212\u03b2\u03bc\u03c3\u2080\u2081\u2208\u2192'; f.value = ''; } catch (ignored) {} } }",
  "function BT_describe(error) { return String(error) + (error && error.lineNumber ? ' (line ' + error.lineNumber + ')' : ''); }",
  "try { BT_highlight = app.runtimeHighlight; app.runtimeHighlight = false; } catch (ignored) {}",
  "try { BT_startTimer = app.setTimeOut('BT_start()', 40); } catch (error) { BT_start(); }"
].join("\n");

const colourList = colour => (colour && colour.a !== 0 ? [colour.r, colour.g, colour.b].map(value => Math.round(value * 1000) / 1000) : null);

async function main() {
  const packageJson = JSON.parse(fs.readFileSync(path.join(ROOT, "package.json"), "utf8"));
  const version = parseVersion((process.argv.slice(2).filter(arg => !arg.startsWith("--"))[0]) || packageJson.pdfVersion);
  fs.mkdirSync(BUILD, { recursive: true });
  const site = extractWebsite(INDEX);
  const lib = bundleNodeLibraries(site);
  const { explore, layoutVariants } = require("./src/explore.js");
  const refs = require(path.join(BUILD, "refs-node.js"));
  const { resolveRef } = refs;
  const boot = makeBoot(lib, site);
  const operations = operationList(boot);

  console.log("Exploring operations on minidom…");
  // Exploring every layout takes a while; the result depends only on the website and the
  // exploring code, so it is cached against a hash of both.
  const cacheFile = path.join(BUILD, "layouts-cache.json");
  const cacheKey = require("crypto").createHash("sha1").update(site.html).update(fs.readFileSync(path.join(ROOT, "src", "explore.js"))).update(fs.readFileSync(path.join(ROOT, "src", "refs.js"))).update(fs.readFileSync(path.join(ROOT, "src", "minidom.js"))).digest("hex");
  let cached = null;
  try { cached = JSON.parse(fs.readFileSync(cacheFile, "utf8")); } catch (error) { cached = null; }
  let explorations = {}, layouts = {};
  if (cached && cached.key === cacheKey) {
    ({ explorations, layouts } = cached);
    console.log("Using cached layouts (website unchanged)");
  } else {
    operations.forEach(operation => {
      const started = Date.now();
      explorations[operation.id] = explore(boot, operation.id);
      layouts[operation.id] = layoutVariants(boot, operation.id, explorations[operation.id]);
      console.log(`  ${operation.id.padEnd(20)} ${layouts[operation.id].variants.length} layout(s)  ${((Date.now() - started) / 1000).toFixed(1)} s`);
    });
    fs.writeFileSync(cacheFile, JSON.stringify({ key: cacheKey, explorations, layouts }));
  }
  const plan = pagePlan(operations, explorations, layouts);
  const siteFonts = loadWebsiteFonts(site.html);
  // Measuring in the browser takes minutes and depends only on the website, the capturing
  // code, the theme, the version shown on the page and the page plan; cache it against those.
  const captureFile = path.join(BUILD, `captures-${THEME}.json`);
  const captureKey = require("crypto").createHash("sha1").update(cacheKey).update(fs.readFileSync(path.join(ROOT, "src", "capture-page.js"))).update(JSON.stringify([THEME, version, VIEWPORT_WIDTH, plan.map(entry => [entry.operation.id, entry.settings, entry.sig, entry.unhide])])).digest("hex");
  let captures = null;
  try {
    const stored = JSON.parse(fs.readFileSync(captureFile, "utf8"));
    if (stored.key === captureKey) captures = JSON.parse(JSON.stringify(stored.captures), (key, value) => (key === "rgb" && typeof value === "string" ? Buffer.from(value, "base64") : value));
  } catch (error) { captures = null; }
  if (captures) console.log("Using cached measurements (website unchanged)");
  else {
    console.log(`Measuring the website in headless Edge (${plan.length} pages)`);
    captures = await captureAll(plan, explorations, layouts, version, drawableCodePoints(siteFonts.regular));
    fs.writeFileSync(captureFile, JSON.stringify({ key: captureKey, captures }, (key, value) => (key === "rgb" && value && value.type === "Buffer" ? Buffer.from(value.data).toString("base64") : value)));
  }

  const registry = { pages: [], fields: {}, layout: {}, palette: captures[0].palette };
  const pageOfOperation = {};
  plan.forEach((entry, index) => { if (entry.first) pageOfOperation[entry.operation.id] = index; });
  operations.forEach(operation => { if (layouts[operation.id].variants.length > 1) registry.layout[operation.id] = layouts[operation.id].tracked; });
  const problems = [];
  const pages = captures.map((capture, pageIndex) => {
    const operation = plan[pageIndex].operation;
    const session = boot();
    const entry = operation.id === "universal" ? session.document.querySelector(".universal-entry") : session.document.querySelector(`#tutorialList .operation[data-id="${operation.id}"]`);
    entry.click(); session.drain();
    let count = 0;
    const clipNames = {};
    capture.fields.forEach(field => { field.name = `p${pageIndex}.${field.k}${++count}`; if (field.k === "clip") clipNames[field.clip] = field.name; });
    const muted = capture.palette.muted || [0.373, 0.388, 0.408];
    const status = { k: "status", name: `p${pageIndex}.status`, rect: capture.status, text: { size: 12, weight: 600, colour: { r: muted[0], g: muted[1], b: muted[2] }, align: "right" }, value: NO_SCRIPT_MESSAGE, multiline: true };
    const pickers = [];
    capture.fields.forEach(field => {
      if (field.k !== "select" && field.k !== "plot") return;
      field.pick = field.name.replace(/\.(select|plot)(\d+)$/, ".pick$2");
      pickers.push({ k: "pick", name: field.pick, r: field.r, rect: field.rect, d: field.name, plot: field.k === "plot", text: field.text, label: field.label });
    });
    const fields = capture.fields.concat(pickers, [status]);
    const names = [];
    fields.forEach(field => {
      const spec = { k: field.k, r: field.r || null };
      if (field.k === "button") { spec.c = clipNames[field.clip] || null; spec.t = colourList(field.text && field.text.colour); spec.cap = field.caption; }
      if (field.fill && !field.backdrop && ["button", "out", "text", "search", "select", "cardbody"].indexOf(field.k) >= 0) spec.f = colourList(field.fill);
      if (field.last) spec.last = true;
      if (field.pick) { spec.p = field.pick; spec.t = colourList(field.text && field.text.colour); }
      if (field.k === "pick") { spec.d = field.d; if (field.plot) spec.plot = true; }
      if (field.k === "note" && field.value) spec.v = field.value;
      // Room for text in an output box (width, height, font size, in CSS pixels): the
      // script uses smaller type when the text would not fit.
      if (field.k === "cardbody" || field.k === "out") {
        let width = field.rect.w, height = field.rect.h;
        if (field.inset && field.backdrop) { const [top, right, bottom, left] = field.inset.map(value => Math.max(0, value - 3)); width -= left + right; height -= top + bottom; }
        spec.b = [Math.round(width), Math.round(height), (field.text && field.text.size) || 13];
      }
      registry.fields[field.name] = spec;
      names.push(field.name);
      // Every reference must find its element in the page Acrobat will run. Rows the
      // website appends while typing (summary columns, constraints) appear later.
      const appendedRow = /^q:#(columnFields|lpConstraintRows)\|/.test(spec.r || "");
      if (spec.r && !/^(slot|row):/.test(spec.r) && !appendedRow && field.k !== "label" && !resolveRef(session.document, spec.r)) problems.push(`${operation.id}: ${field.k} ${spec.r} does not resolve`);
    });
    // Words that come and go are turned into label fields by the writer; register them too.
    const owners = [];
    capture.words.forEach(word => { if (word.owner && owners.indexOf(word.owner) < 0) owners.push(word.owner); });
    owners.forEach(owner => { if (!resolveRef(session.document, owner)) problems.push(`${operation.id}: label owner ${owner} does not resolve`); });
    // Layouts of one operation are layers of one PDF page (phys); the layout an operation
    // starts in carries the page-open action and is the layer shown at first.
    const phys = operations.indexOf(operation);
    const layer = layouts[operation.id].variants.length > 1 ? "L" + pageIndex : null;
    const page = { op: operation.id, fields: names, clip: Object.values(clipNames)[0] || null, sig: plan[pageIndex].sig, phys };
    if (layer) { page.layer = layer; if (plan[pageIndex].first) page.first = true; }
    registry.pages.push(page);
    return Object.assign(capture, { fields, phys, layer, open: plan[pageIndex].first ? pageOpenScript(pageIndex) : null });
  });

  const fontSet = loadWebsiteFonts(site.html);
  const fonts = { SSP: fontSet.regular, SSPS: fontSet.semibold, SSPB: fontSet.bold };
  pages.forEach((page, pageIndex) => {
    labelFields(page, fonts).forEach((label, index) => {
      label.name = `p${pageIndex}.label${index + 1}`;
      page.fields.push(label);
      registry.fields[label.name] = { k: "label", r: label.r };
      registry.pages[pageIndex].fields.push(label.name);
    });
  });
  const shared = shareFields(pages, registry);
  console.log(`${shared} fields shared between layouts of the same operation`);
  drawStartingStates(pages, registry, captures[0].palette, pageIndex => startingState(lib, boot, refs, registry, plan, pageIndex, pageOfOperation[plan[pageIndex].operation.id]));
  const outline = operations.map(operation => ({ title: operation.title, page: pageOfOperation[operation.id] }));
  const assemble = scripts => buildPdf({
    pages, fonts, scripts, outline, pageOfOperation, closeScript: RESTORE_HIGHLIGHT, palette: captures[0].palette,
    title: "BT1101 Prose Lab", subject: "RStudio output to prose and R code, for Adobe Acrobat Reader",
    version: `v${version}h`, headerComment: `BT1101 Prose Lab version: v${version}h`
  });
  fs.writeFileSync(path.join(BUILD, "site-data.js"), `export const BODY = ${JSON.stringify(site.body)};\nexport const REGISTRY = ${JSON.stringify(registry)};\nexport const VERSION = ${JSON.stringify("v" + version + "h")};\n`);
  const runtime = transpileForAcrobat(path.join(ROOT, "src", "acrobat-entry.js"));
  // A load failure inside the program must not stop the status reporting that follows it.
  // Acrobat reads the script bytes with the system's text encoding, not UTF-8; on a
  // double-byte code page a non-ASCII character can swallow a closing quote. Every such
  // character is written as \uXXXX, which means the same in strings and regular expressions.
  const docScript = `${statusScript(pages.length)}
${PRELUDE}
try {
${runtime}
} catch (BT_error) { BT_loadError = BT_error; }
${GLUE}
${APPEND_SCRIPT ? fs.readFileSync(path.resolve(APPEND_SCRIPT), "utf8") : ""}
`.replace(/[^\x00-\x7e]/g, char => "\\u" + char.charCodeAt(0).toString(16).padStart(4, "0"));
  if (/[^\x09\x0a\x0d\x20-\x7e]/.test(docScript)) throw new Error("The document script must be plain ASCII for Acrobat.");
  acorn.parse(docScript, { ecmaVersion: 5, sourceType: "script" });
  // The tests run this copy; a benchmark build must not take its place.
  if (!APPEND_SCRIPT) fs.writeFileSync(path.join(BUILD, "document-script.js"), docScript);
  const pdf = assemble([{ name: "BT1101 Prose Lab", code: docScript }]);
  // How each field stands in the finished file, read back from it for the tests' Acrobat.
  const drawn = {};
  for (const [, flags, rest] of pdf.toString("latin1").matchAll(/\/Subtype \/Widget \/F (\d+)([^\n]*)/g)) {
    const name = /\/T \((p\d+\.[a-z]+\d*)\)/.exec(rest), kind = /\/Ff (\d+)/.exec(rest);
    if (name) drawn[name[1]] = { hidden: Boolean(Number(flags) & 2), readonly: Boolean(kind && Number(kind[1]) & 1) };
  }
  fs.writeFileSync(path.join(BUILD, "drawn-fields.json"), JSON.stringify(drawn));
  // Acrobat locks a PDF it has open; write a second copy rather than lose the build.
  let written = OUTPUT;
  try { fs.writeFileSync(OUTPUT, pdf); }
  catch (error) {
    if (error.code !== "EBUSY" && error.code !== "EPERM") throw error;
    written = OUTPUT.replace(/\.pdf$/, " (new).pdf");
    fs.writeFileSync(written, pdf);
    console.log(`\n${path.basename(OUTPUT)} is open in another program, so this build went to ${path.basename(written)}.`);
  }
  pages.forEach((page, index) => console.log(`page ${String(page.phys + 1).padStart(2)}  ${plan[index].operation.id.padEnd(20)} ${plan[index].sig ? "layout  " : "catch-all"} ${String(registry.pages[index].fields.length).padStart(3)} fields  ${page.width}x${page.height}px`));
  if (problems.length) { console.log("\nReference problems:\n" + problems.join("\n")); process.exitCode = 1; }
  console.log(`\nWrote ${written} (${operations.length} pages, ${(pdf.length / 1024).toFixed(0)} KB, script ${(docScript.length / 1024).toFixed(0)} KB, ${Object.keys(registry.fields).length} fields)`);
}

if (require.main === module) main().catch(error => { console.error(error); process.exit(1); });
module.exports = { parseVersion, transpileForAcrobat };
