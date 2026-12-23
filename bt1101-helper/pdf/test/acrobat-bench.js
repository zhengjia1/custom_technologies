// Measures the PDF inside Adobe Acrobat itself (ES5; appended to the document script).
//   node build.js --theme=dark --out=pdf/.build/bench.pdf --append-script=test/acrobat-bench.js
// Open the result in Acrobat and keep its window visible: it runs typical actions one per
// timer tick, then writes the timings into the Universal detector's input box (and the
// JavaScript console). Each line reads
//   action: total ms [w website ms, f field-update ms, c Acrobat calls, r page-turn ms] g gap
// where the gap is the time Acrobat took before the next step could start (its redraw).
// Twenty-five seconds later it walks through a few pages, eight seconds each, so their
// rendering can be looked over.
var BT_trace = typeof BT_trace === "undefined" ? [] : BT_trace;
// Acrobat discards a timer whose handle is not kept in a variable.
var BT_bench = { steps: [], out: [], index: 0, ended: 0, timer: null, box: null, tour: ["summarize", "interval", "glm", "confusion", "lpsolve"] };
function BT_benchPage(id) { for (var i = 0; i < BT_LIB.REGISTRY.pages.length; i++) if (BT_LIB.REGISTRY.pages[i].op === id) return i; return -1; }
function BT_benchPrepare() {
  var started = Date.now();
  BT_start();
  if (!BT1101) return;
  BT_bench.out.push("opening held up " + BT_bench.held + ", program start " + (Date.now() - started) + " (website " + BT1101.startup.boot + ")");
  var registry = BT_LIB.REGISTRY, bench = BT_bench;
  function find(page, test) { var names = registry.pages[page].fields; for (var i = 0; i < names.length; i++) if (test(registry.fields[names[i]], names[i])) return names[i]; return null; }
  function step(label, action) { bench.steps.push({ label: label, action: action }); }
  // A page coming into view by scrolling, and a click on a sidebar entry.
  function open(id) { step("open " + id, function () { if (BT_pageTimer) app.clearTimeOut(BT_pageTimer); BT1101.pageOpen(BT_benchPage(id)); }); }
  function nav(id) { step("sidebar " + id, function () { BT_nav(BT_benchPage(id)); }); }
  ["universal", "ggplot", "one-sample", "lpsolve", "multi-regression"].forEach(open);
  ["universal", "ggplot", "lpsolve", "pca", "anova-many", "kmeans", "pca"].forEach(nav);
  open("one-sample");
  var one = BT_benchPage("one-sample");
  var dataset = find(one, function (spec) { return spec.r === "#oneSampleDataset"; });
  step("type text", function () { BT1101.commit(dataset, "survey", null); });
  step("type text again", function () { BT1101.commit(dataset, "survey2", null); });
  var sample = find(one, function (spec) { return spec.k === "button" && /^Use sample/.test(spec.cap || ""); });
  if (sample) step("use sample (one-sample)", function () { BT1101.press(sample); });
  open("universal");
  var input = find(BT_benchPage("universal"), function (spec) { return spec.r === "#inputText"; });
  step("paste shapiro", function () { BT1101.commit(input, "##  Shapiro-Wilk normality test\n## data:  dataset$column1\n## W = 0.41, p-value < 2.2e-16", null); });
  step("paste shapiro 2", function () { BT1101.commit(input, "##  Shapiro-Wilk normality test\n## data:  dataset$column1\n## W = 0.42, p-value = 0.21", null); });
  open("lpsolve");
  var lpSample = find(BT_benchPage("lpsolve"), function (spec) { return spec.k === "button" && /sample/i.test(spec.cap || ""); });
  if (lpSample) step("use sample (lpsolve)", function () { BT1101.press(lpSample); });
  step("idle", function () {});
  bench.box = input;
}
function BT_benchNext() {
  var bench = BT_bench, now = Date.now();
  if (bench.index > 0) bench.out[bench.out.length - 1] += " g" + (now - bench.ended);
  if (bench.index >= bench.steps.length) {
    var text = bench.out.join("\n");
    try { console.println(text); } catch (ignored) {}
    try { var box = BT_doc.getField(bench.box); box.textSize = 7; box.value = text; BT_doc.pageNum = 0; } catch (ignored) {}
    bench.timer = app.setTimeOut("BT_benchTour()", 25000);
    return;
  }
  var step = bench.steps[bench.index++];
  var before = BT_trace.length, started = Date.now(), failure = "";
  try { step.action(); } catch (error) { failure = " ERROR " + error; }
  var line = step.label + ": " + (Date.now() - started) + failure;
  for (var i = before; i < BT_trace.length; i++) {
    var detail = /website (\d+) ms, fields (\d+) ms with (\d+) Acrobat calls, redraw (\d+)/.exec(BT_trace[i]);
    if (detail) line += " [w" + detail[1] + " f" + detail[2] + " c" + detail[3] + " r" + detail[4] + "]";
  }
  bench.out.push(line);
  bench.ended = Date.now();
  bench.timer = app.setTimeOut("BT_benchNext()", 30);
}
function BT_benchTour() {
  var id = BT_bench.tour.shift();
  if (!id) return;
  BT_nav(BT_benchPage(id));
  BT_bench.timer = app.setTimeOut("BT_benchTour()", 8000);
}
// Give Acrobat time to finish opening the file before the first step. The first "open"
// includes Acrobat's one-off cost for the first text a script changes.
BT_bench.held = Date.now() - BT_loadStarted;
try { app.clearTimeOut(BT_startTimer); } catch (ignored) {}
function BT_benchStart() { BT_benchPrepare(); if (BT1101) BT_bench.timer = app.setTimeOut("BT_benchNext()", 300); }
BT_bench.timer = app.setTimeOut("BT_benchStart()", 2500);
