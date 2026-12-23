// The same input must give the same output in the PDF as on the website. This drives the
// real index.html (in jsdom) and the PDF's own document script (in the Acrobat sandbox)
// with identical actions and random numbers, and compares every field after every step.
//   node test/parity.js                 a pass over every operation, then every pasted sample
//   node test/parity.js fuzz <seed> [n]  n random actions from that seed

const fs = require("fs");
const path = require("path");
const { bootJsdom, settleJsdom, seededRandom } = require("./differential.js");
const { extractWebsite } = require("../src/extract.js");
const { loadPdfScript } = require("./acrobat-sim.js");

const BUILD = path.join(__dirname, "..", ".build");
const squash = text => String(text).replace(/\s+/g, " ").trim();

// R output as students paste it: prompts, comment prefixes, stray spaces, wrong or cut-off text.
const PASTES = [
  "Call:\nlm(formula = sleep ~ age + educ + income + totwrk, data = sleepdata)\n\nResiduals:\n     Min       1Q   Median       3Q      Max \n-2407.90  -234.26    15.11   248.27  1302.72 \n\nCoefficients:\n              Estimate Std. Error t value Pr(>|t|)    \n(Intercept)  3.624e+03  1.139e+02  31.813   <2e-16 ***\nage          2.377e+00  1.465e+00   1.623    0.105    \neduc        -9.742e+00  6.162e+00  -1.581    0.114    \nincome      -1.368e-03  1.791e-03  -0.764    0.445    \ntotwrk      -1.468e-01  1.682e-02  -8.731   <2e-16 ***\n---\nSignif. codes:  0 '***' 0.001 '**' 0.01 '*' 0.05 '.' 0.1 ' ' 1\n\nResidual standard error: 419.5 on 701 degrees of freedom\nMultiple R-squared:  0.1141,\tAdjusted R-squared:  0.109 \nF-statistic: 22.57 on 4 and 701 DF,  p-value: < 2.2e-16",
  "\n\tShapiro-Wilk normality test\n\ndata:  dataset$column1\nW = 0.98112, p-value = 0.1642\n",
  "##  Shapiro-Wilk normality test\n## data:  dataset$column1\n## W = 0.41, p-value < 2.2e-16",
  "> cor.test(df$x, df$y)\n\n\tPearson's product-moment correlation\n\ndata:  df$x and df$y\nt = 8.1, df = 98, p-value = 1.5e-12\nalternative hypothesis: true correlation is not equal to 0\n95 percent confidence interval:\n 0.4959 0.7353\nsample estimates:\n      cor \n0.6331",
  "Pearson's product-moment correlation\ndata:  a and b\nt = 0.52, df = 48, p-value = 0.6055\nalternative hypothesis: true correlation is not equal to 0\nsample estimates:\n cor\n0.0749",
  "\tOne Sample t-test\n\ndata:  dataset$score\nt = 2.4, df = 29, p-value = 0.0231\nalternative hypothesis: true mean is not equal to 50\n95 percent confidence interval:\n 50.6 58.1\nsample estimates:\nmean of x \n54.35",
  "\tWelch Two Sample t-test\n\ndata:  a and b\nt = -1.2, df = 37.6, p-value = 0.2376\nalternative hypothesis: true difference in means is not equal to 0\n95 percent confidence interval:\n -5.1  1.3\nsample estimates:\nmean of x mean of y \n 20.1  22.0",
  "\tF test to compare two variances\n\ndata:  a and b\nF = 2.9, num df = 24, denom df = 24, p-value = 0.0112\nalternative hypothesis: true ratio of variances is not equal to 1\nsample estimates:\nratio of variances \n 2.9",
  "nothing here is R output", "p-value", "W = , p-value = "
];

function boot(seed) {
  const site = extractWebsite(path.join(__dirname, "..", "..", "index.html"));
  const refs = require(path.join(BUILD, "refs-node.js"));
  const web = bootJsdom(site, seed);
  const pdf = loadPdfScript(seed);
  return { web, pdf, refs, active: null, problems: [], steps: 0, fields: 0 };
}

// The website's warning dialogs are answered as the sandbox answers Acrobat's: accept.
async function settleWeb(state) {
  await settleJsdom(state.web);
  for (let guard = 0; guard < 6; guard++) {
    const open = state.web.document.querySelectorAll(".variable-rename-alert:not(.hidden)");
    if (!open.length) return;
    const buttons = open[open.length - 1].querySelectorAll("button");
    if (buttons.length) buttons[buttons.length - 1].click();
    await settleJsdom(state.web);
  }
}

// What the website shows for a field, read from the real page.
function expected(state, spec) {
  const { refs } = state, document = state.web.document;
  const target = refs.resolveRef(document, spec.k === "plot" ? "#plotWorkflowSearch" : spec.r);
  if (!target || !refs.isRendered(target, true)) return { visible: false };
  if (spec.k === "badge") return { visible: target.classList.contains("is-complete") };
  const seen = { visible: true };
  if (spec.k === "text" || spec.k === "search") { seen.value = target.value; seen.readonly = target.disabled || target.readOnly; }
  else if (spec.k === "select") { const option = target.options[target.selectedIndex]; seen.value = option ? squash(option.textContent) : ""; }
  else if (spec.k === "plot") seen.value = target.value.trim();
  else if (spec.k === "pick") seen.readonly = spec.plot ? false : target.disabled;
  else if (spec.k === "check") { seen.value = target.checked ? "Yes" : "Off"; seen.readonly = target.disabled; }
  else if (spec.k === "button") { seen.readonly = target.disabled; const raw = squash(target.textContent); seen.caption = spec.cap !== undefined && raw === spec.cap ? spec.cap : refs.buttonCaption(target); }
  else if (spec.k === "note") seen.value = squash(target.textContent);
  else if (spec.k === "out") seen.value = refs.visibleText(target);
  else if (spec.k === "cardbody") {
    seen.value = refs.visibleText(target, ".sensitivity-prose-head");
    if (spec.last) for (let next = target.nextElementSibling; next; next = next.nextElementSibling) if (refs.isRendered(next, true)) seen.value += "\n\n" + refs.visibleText(next);
  }
  return seen;
}

function compare(state, label) {
  const { pdf, web } = state, page = pdf.current(), entry = pdf.registry.pages[page];
  const fail = text => state.problems.push(`[${label}] ${text}`);
  state.steps++;
  if (entry.op !== state.active) fail(`the PDF shows ${entry.op}, the website ${state.active}`);
  if (pdf.randomCalls() !== web.counter.calls) fail(`random numbers used: PDF ${pdf.randomCalls()}, website ${web.counter.calls}`);
  const heading = web.document.querySelector("#activeTitle");
  if (!heading) fail("no page title");
  entry.fields.forEach(name => {
    const spec = pdf.registry.fields[name], field = pdf.acrobat.fields[name];
    if (!spec.r || spec.k === "label" || spec.k === "clip" || spec.k === "status") return;
    state.fields++;
    const want = expected(state, spec), shown = !field || field.display === 0;
    if (shown !== want.visible) { fail(`${name} (${spec.r}) is ${shown ? "shown" : "hidden"}, the website has it ${want.visible ? "shown" : "hidden"}`); return; }
    if (!shown) return;
    if (want.value !== undefined && String(field.value).replace(/\r\n?/g, "\n") !== want.value) fail(`${name} (${spec.r})\n      PDF     ${JSON.stringify(String(field.value).slice(0, 300))}\n      website ${JSON.stringify(want.value.slice(0, 300))}`);
    if (want.readonly !== undefined && Boolean(field.readonly) !== Boolean(want.readonly)) fail(`${name} (${spec.r}) read-only ${field.readonly}, website ${want.readonly}`);
    if (want.caption !== undefined && (field.caption === null || field.caption === undefined ? spec.cap : field.caption) !== want.caption) fail(`${name} (${spec.r}) reads "${field.caption}", website "${want.caption}"`);
  });
  pdf.errors().forEach(error => fail("PDF error: " + error));
}

async function act(state, label, onPdf, onWeb) {
  const copies = state.web.clipboard.length;
  onPdf(); onWeb(state.web.document); await settleWeb(state);
  const current = state.web.window.eval("state.id");
  state.active = current;
  compare(state, label);
  if (state.web.clipboard.length > copies) {
    const want = state.web.clipboard[state.web.clipboard.length - 1], clips = Object.keys(state.pdf.registry.fields).filter(name => state.pdf.registry.fields[name].k === "clip").map(name => state.pdf.acrobat.fields[name].value);
    if (clips.indexOf(want) < 0) state.problems.push(`[${label}] the copied text is not in any copy box`);
  }
}
const fire = (state, target, type) => target.dispatchEvent(new state.web.window.Event(type, { bubbles: true }));

const go = (state, id) => act(state, "open " + id, () => state.pdf.nav(state.pdf.pageOf(id)), document => {
  if (state.active === id) return;
  (id === "universal" ? document.querySelector(".universal-entry") : document.querySelector(`#tutorialList .operation[data-id="${id}"]`)).click();
});
const type = (state, field, text) => act(state, `type ${JSON.stringify(text.slice(0, 40))} into ${field.spec.r}`, () => state.pdf.type(field.name, text), document => {
  const target = state.refs.resolveRef(document, field.spec.r);
  if (!target || target.disabled || target.value === text) return;
  if (target.localName === "textarea") fire(state, target, "paste");
  target.value = text; fire(state, target, "input"); fire(state, target, "change");
});
const choose = (state, field, index) => act(state, `choose ${index} in ${field.spec.r}`, () => state.pdf.choose(field.name, "@" + index), document => {
  if (field.spec.k === "plot") {
    const option = document.querySelector("#plotWorkflow").options[index], search = document.querySelector("#plotWorkflowSearch");
    if (!option || search.value.trim() === option.textContent.trim()) return;
    search.value = option.textContent.trim(); fire(state, search, "input"); fire(state, search, "change"); document.body.click();
    return;
  }
  const target = state.refs.resolveRef(document, field.spec.r), option = target && target.options[index];
  if (!option || option.disabled || target.disabled || target.selectedIndex === index) return;
  target.value = option.value; fire(state, target, "input"); fire(state, target, "change");
});
const press = (state, field) => act(state, `press ${field.spec.cap || field.name} (${field.spec.r})`, () => state.pdf.click(field.name), document => {
  const target = state.refs.resolveRef(document, field.spec.r);
  if (target && !target.disabled && state.refs.isRendered(target, true)) target.click();
});
const check = (state, field) => { const on = state.pdf.acrobat.fields[field.name].value === "Off"; return act(state, `${on ? "tick" : "untick"} ${field.spec.r}`, () => state.pdf.check(field.name, on), document => { const target = state.refs.resolveRef(document, field.spec.r); if (target && !target.disabled && target.checked !== on) target.click(); }); };

const usable = state => state.pdf.fieldsOn(state.pdf.current()).filter(field => field.display === 0 && !field.readonly);
const optionCount = (state, field) => (field.spec.k === "plot" ? state.web.document.querySelector("#plotWorkflow") : state.refs.resolveRef(state.web.document, field.spec.r)).options.length;

async function start(seed) {
  const state = boot(seed);
  await settleWeb(state);
  state.active = state.web.window.eval("state.id");
  state.pdf.page(state.pdf.pageOf(state.active));
  compare(state, "start");
  return state;
}

async function tour(state) {
  const operations = [...new Set(state.pdf.registry.pages.map(page => page.op))];
  for (const id of operations) {
    await go(state, id);
    for (const field of usable(state).filter(item => item.spec.k === "button" && /^Use (sample|parser)/i.test(item.spec.cap || ""))) await press(state, field);
    if (state.active !== id) await go(state, id);
    for (const field of usable(state).filter(item => item.spec.k === "plot" || item.spec.k === "select")) {
      const count = optionCount(state, field), picks = field.spec.k === "plot" ? Array.from({ length: count }, (_, i) => i) : [count - 1, 0];
      for (const index of picks) { const live = usable(state).find(item => item.spec.k === field.spec.k && item.spec.r === field.spec.r); if (live) await choose(state, live, index); if (state.active !== id) await go(state, id); }
    }
    for (const field of usable(state).filter(item => item.spec.k === "check").slice(0, 5)) await check(state, field);
    for (const field of usable(state).filter(item => item.spec.k === "text").slice(0, 3)) { await type(state, field, (field.value || "column") + "_2"); if (state.active !== id) await go(state, id); }
    for (const field of usable(state).filter(item => item.spec.k === "button" && /^Copy\b/i.test(item.spec.cap || "")).slice(0, 4)) await press(state, field);
  }
}

async function pastes(state) {
  const samples = JSON.parse(state.web.window.eval("JSON.stringify(universalSamples.map(function (sample) { return sample.input; }))"));
  for (const text of samples.concat(PASTES)) {
    for (const variant of [text, text.split("\n").map(line => "## " + line).join("\n"), text.replace(/ = /g, "  =   ")]) {
      await go(state, "universal");
      const box = usable(state).find(field => field.spec.r === "#inputText");
      await type(state, box, variant);
    }
  }
}

async function fuzz(state, seed, count) {
  const random = seededRandom(seed * 7919 + 13), pick = list => list[Math.floor(random() * list.length)];
  const operations = [...new Set(state.pdf.registry.pages.map(page => page.op))];
  const words = ["dataset", "column1", "my_data", "Amount > 22", "0.05", "0.01", "12", "-3.5", "100", "", "a, b, c", "X1, X2", "1, 0", "é ü 数据", "<b>&amp;</b>", "x\"y'z\\", "   spaced   ", "1e-5"];
  for (let i = 0; i < count; i++) {
    const roll = random();
    if (roll < 0.14) { await go(state, pick(operations)); continue; }
    const field = pick(usable(state).filter(item => /^(text|select|plot|button|check)$/.test(item.spec.k)));
    if (!field) { await go(state, pick(operations)); continue; }
    if (field.spec.k === "text") await type(state, field, /Output|inputText|Smart|Matrix/i.test(field.spec.r) && random() < 0.75 ? pick(PASTES) : pick(words));
    else if (field.spec.k === "button") await press(state, field);
    else if (field.spec.k === "check") await check(state, field);
    else await choose(state, field, Math.floor(random() * optionCount(state, field)));
    if (state.problems.length > 12) break;
  }
}

async function parity(mode, seed, count) {
  const state = await start(seed);
  if (mode === "tour") await tour(state);
  if (mode === "pastes") await pastes(state);
  if (mode === "fuzz") await fuzz(state, seed, count);
  state.web.errors.forEach(error => state.problems.push("website error: " + (error && error.message ? error.message : error)));
  return state;
}

module.exports = { parity };

if (require.main === module) (async () => {
  const [mode, seed, count] = process.argv.slice(2), started = Date.now();
  let failed = false;
  for (const name of mode ? [mode] : ["tour", "pastes"]) {
    const state = await parity(name, Number(seed) || 4242, Number(count) || 200);
    console.log(`${name}${seed ? " " + seed : ""}: ${state.steps} steps, ${state.fields} field comparisons, ${state.problems.length} differences (${((Date.now() - started) / 1000).toFixed(0)} s)`);
    state.problems.slice(0, 8).forEach(problem => console.log("   " + problem));
    if (state.problems.length) failed = true;
  }
  process.exit(failed ? 1 : 0);
})();
