// Drives every operation page of the PDF script in the ES5 Acrobat sandbox:
// load samples, change answer options, press copy buttons, and check the results.

const { loadPdfScript } = require("./acrobat-sim.js");

function sweep(seed, options) {
  const session = loadPdfScript(seed, options);
  const problems = [];
  const report = [];
  session.page(0);
  const status = session.acrobat.fields["p0.status"];
  if (!status || !/^Ready/.test(status.value)) problems.push("status line: " + (status && status.value));
  const visible = page => session.fieldsOn(page).filter(field => field.display === 0);
  const buttons = (page, pattern) => visible(page).filter(field => field.spec.k === "button" && !field.readonly && pattern.test(field.caption || field.spec.cap || ""));

  // A page in its exact layout shows all of its input fields; hidden ones mean a mismatch.
  // (Rows the website adds while typing are left out: they appear one at a time.)
  const hiddenInputs = page => session.fieldsOn(page).filter(field => /^(text|select|plot|check)$/.test(field.spec.k) && field.display !== 0 && !/#(columnFields|lpConstraintRows)\|/.test(field.spec.r || "")).length;
  const operations = session.registry.pages.map(page => page.op).filter((op, index, all) => all.indexOf(op) === index);

  for (const op of operations) {
    session.page(session.pageOf(op));
    let page = session.current();
    if (session.registry.pages[page].op !== op) problems.push(`${op}: opening it showed page ${page} of ${session.registry.pages[page].op}`);
    // Acrobat must be displaying exactly the layout the program is filling in.
    const checkLayer = when => { const showing = session.showing(); if (showing.length !== 1 || showing[0] !== session.current()) problems.push(`${op}: ${when}, Acrobat shows layout(s) ${showing.join(",") || "none"} but the program uses ${session.current()}`); };
    checkLayer("on opening");
    buttons(page, /^Use sample/i).forEach(field => session.click(field.name));
    page = session.current();
    if (op === "universal") {
      const select = visible(page).find(field => field.spec.r === "#universalSampleSelect");
      if (select) { session.choose(select.name, "@1"); session.page(session.pageOf(op)); page = session.current(); }
    }
    if (op === "shapiro" || op === "pearson") buttons(page, /^Use sample/i).forEach(field => session.click(field.name));
    // Every layout-changing choice must land on a page captured in that layout.
    if (session.registry.layout && session.registry.layout[op]) {
      const pickers = visible(page).filter(field => (field.spec.k === "select" || field.spec.k === "plot") && field.spec.p && !/^Option \d/.test(field.value || ""));
      const layouts = new Set();
      pickers.forEach(picker => {
        const count = session.menuFor(picker.name).filter(item => item.cReturn).length;
        for (let index = 0; index < count; index++) {
          if (!session.choose(picker.name, "@" + index)) continue;
          const here = session.current(), entry = session.registry.pages[here];
          layouts.add(here);
          if (entry.op !== op) problems.push(`${op}: choosing option ${index} of ${picker.name} left the operation`);
          else if (!entry.sig) report.push(`${"".padEnd(20)} option ${index} of ${picker.spec.r || picker.name} used the catch-all page`);
          else if (hiddenInputs(here)) problems.push(`${op}: option ${index} of ${picker.spec.r || picker.name} shows page ${here} with ${hiddenInputs(here)} hidden input fields`);
        }
        session.choose(picker.name, "@0");
      });
      report.push(`${op.padEnd(20)} reached ${layouts.size} layout pages from its dropdowns`);
      session.page(session.pageOf(op));
    }
    page = session.current();
    // Change every visible answer option, then copy.
    visible(page).filter(field => field.spec.k === "select" && /^Option \d/.test(field.value || "")).forEach((field, index) => {
      const target = (index + 2) % 6;
      if (session.choose(field.name, "@" + target) && !session.acrobat.fields[field.name].value.startsWith("Option " + (target + 1))) problems.push(`${op}: answer option ${field.name} shows "${session.acrobat.fields[field.name].value}", expected Option ${target + 1}`);
    });
    // The pop-up menu lists the select's options with the current one ticked.
    const anyPicker = visible(page).find(field => field.spec.k === "select" && field.spec.p);
    if (anyPicker) {
      const menu = session.menuFor(anyPicker.name);
      if (!menu.length || menu.filter(item => item.bMarked).length !== 1) problems.push(`${op}: pop-up menu for ${anyPicker.name} has ${menu.length} items and ${menu.filter(item => item.bMarked).length} ticked`);
    }
    page = session.current();
    let copies = 0, emptyCopies = 0;
    const uncopied = [];
    buttons(page, /^(Copy\b|⧉)/i).forEach(field => {
      const clip = field.spec.c;
      if (clip) session.acrobat.field(clip).value = "";
      session.acrobat.clearFocus();
      session.click(field.name);
      if (clip && session.acrobat.focused === clip) { copies++; if (!session.acrobat.fields[clip].value.trim()) emptyCopies++; }
      else if (!session.acrobat.fields[field.name] || !session.acrobat.fields[field.name].readonly) uncopied.push(field.spec.cap || field.caption);
    });
    const outputs = visible(page).filter(field => field.spec.k === "out");
    const filled = outputs.filter(field => String(field.value).trim()).length;
    checkLayer("after use");
    session.nav(session.pageOf(op));
    checkLayer("after a sidebar click");
    report.push(`${op.padEnd(20)} outputs ${filled}/${outputs.length}  copies ${copies}  alerts ${session.acrobat.alerts.length}`);
    if (emptyCopies) problems.push(`${op}: ${emptyCopies} copy boxes were empty`);
    if (uncopied.length) report.push(`${"".padEnd(20)} no copy from: ${uncopied.join(", ")}`);
  }
  // The detector must route regression output to its interpretation page.
  const universal = session.pageOf("universal");
  session.page(universal);
  const textarea = session.fieldsOn(universal).find(field => field.spec.k === "text" && field.spec.r === "#inputText");
  session.type(textarea.name, "Call:\nlm(formula = y ~ x1 + x2, data = d)\n\nCoefficients:\n            Estimate Std. Error t value Pr(>|t|)\n(Intercept)   1.0000     0.5000   2.000   0.0500\nx1            0.5000     0.1000   5.000 2.0e-05\nx2           -0.2000     0.1000  -2.000   0.0510\n\nResidual standard error: 1 on 47 degrees of freedom\nMultiple R-squared:  0.5,\tAdjusted R-squared:  0.48\nF-statistic: 23.5 on 2 and 47 DF,  p-value: 7.9e-08");
  const regressionPage = session.pageOf("multi-regression");
  if (session.acrobat.doc.pageNum !== regressionPage) problems.push(`detector routed regression output to page ${session.acrobat.doc.pageNum}, expected ${regressionPage}`);
  // The generated coefficient prose, not the static guide (which also says "holding").
  const prose = session.fieldsOn(regressionPage).filter(field => field.spec.k === "cardbody" && /^slot:#multiRegressionProse/.test(field.spec.r || "") && /\bx1\b[\s\S]*holding/i.test(session.acrobat.fields[field.name].value || ""));
  if (!prose.length) problems.push("regression prose missing after detector routing");
  // Removing a constraint row moves every later row up one; each row of fields must then
  // show the row now in its place, and the freed last row must empty.
  const lpPage = session.pageOf("lpsolve");
  session.nav(lpPage);
  const lpNow = () => session.fieldsOn(session.current());
  const lpSample = lpNow().find(field => field.spec.k === "button" && /^Use sample$/i.test(field.spec.cap || ""));
  if (lpSample) session.click(lpSample.name);
  const rowValues = selector => lpNow().filter(field => field.spec.k === "text" && (field.spec.r || "").indexOf("q:#lpConstraintRows|" + selector) === 0).sort((a, b) => Number(a.spec.r.split("|")[2]) - Number(b.spec.r.split("|")[2])).map(field => (field.display === 0 ? String(field.value) : null));
  const coefficientsBefore = rowValues("input.column-input.lp-row-input.lp-coefficients");
  const firstRemove = lpNow().find(field => field.spec.k === "button" && /^q:#lpConstraintRows\|button[^|]*lp-remove-constraint\|0$/.test(field.spec.r || ""));
  if (!firstRemove || coefficientsBefore.filter(Boolean).length < 2) problems.push("lpsolve: no sample constraint rows to remove");
  else {
    session.click(firstRemove.name);
    const after = rowValues("input.column-input.lp-row-input.lp-coefficients");
    const filled = coefficientsBefore.filter(Boolean);
    const expected = filled.slice(1);
    if (after.filter(Boolean).join(" / ") !== expected.join(" / ")) problems.push(`lpsolve: after removing the first constraint the rows show "${after.filter(Boolean).join(" / ")}", expected "${expected.join(" / ")}"`);
  }
  // Typing in a box updates the rest of the page before the box is left, and never
  // writes to the box itself.
  const onePage = session.pageOf("one-sample");
  session.nav(onePage);
  const typingPage = session.current();
  const datasetBox = session.fieldsOn(typingPage).find(field => field.spec.r === "#oneSampleDataset");
  const codeOf = () => session.fieldsOn(typingPage).filter(field => field.spec.k === "out").map(field => String(field.value)).join("\n");
  session.type(datasetBox.name, "");
  const typedText = session.keys(datasetBox.name, "surveydata");
  if (codeOf().indexOf("surveydata") < 0) problems.push("typing: the generated code did not follow the typing");
  if (session.acrobat.fields[datasetBox.name].value !== "") problems.push("typing: the box being typed in was written to");
  session.type(datasetBox.name, typedText);
  if (codeOf().indexOf("surveydata") < 0 || session.acrobat.fields[datasetBox.name].value !== "surveydata") problems.push("typing: leaving the box lost the text");
  session.errors().forEach(error => problems.push("bridge error: " + error));
  // Timing lines and skipped polyfills (expected where the engine locks a built-in) are
  // information, not failures.
  session.acrobat.log.filter(line => !/^BT1101 timing:/.test(line)).forEach(line => (/^BT1101: \d+ polyfill/.test(line) ? report : problems).push("console: " + line.split("\n")[0]));
  return { problems, report, bootMs: session.bootMs, alerts: session.acrobat.alerts };
}

// The program starts just after the page appears; whatever is used before then starts it.
function earlyUse(seed) {
  const problems = [];
  const attempt = (label, use, check) => {
    const session = loadPdfScript(seed, { early: true });
    if (session.api.bridge) problems.push(`${label}: the program started while the file was opening`);
    use(session);
    if (!session.api.bridge) problems.push(`${label}: the program did not start`);
    else { check(session); session.errors().forEach(error => problems.push(`${label}: ${error}`)); }
  };
  const field = (session, op, test) => session.fieldsOn(session.pageOf(op)).find(test);
  attempt("sidebar click at once", session => session.nav(session.pageOf("glm")), session => { if (session.registry.pages[session.current()].op !== "glm" || session.acrobat.doc.pageNum !== session.registry.pages[session.current()].phys) problems.push("sidebar click at once: did not open the operation"); });
  attempt("paste at once", session => session.type(field(session, "universal", item => item.spec.r === "#inputText").name, "Shapiro-Wilk normality test\ndata:  x\nW = 0.98, p-value = 0.41"), session => { if (!/fail to reject|not reject|insufficient|not enough|do not provide/i.test(field(session, "universal", item => item.spec.r === "#outputBody").value)) problems.push("paste at once: no interpretation"); });
  attempt("button at once", session => session.click(field(session, "universal", item => item.spec.r === "#copyBtn").name), () => {});
  return problems;
}

module.exports = { sweep, earlyUse };

if (require.main === module) {
  const result = sweep(Number(process.argv[2]) || 31);
  console.log(`boot ${result.bootMs} ms`);
  result.report.forEach(line => console.log(line));
  console.log(`alerts shown: ${result.alerts.map(alert => alert.cTitle).join(" | ")}`);
  console.log(result.problems.length ? "PROBLEMS:\n" + result.problems.join("\n") : "No problems.");
}
