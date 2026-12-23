// npm test: checks the PDF built by `npm run build`.
//   1. minidom runs the website exactly like a real DOM (jsdom), step for step.
//   2. The PDF's own document script, in an ES5 Acrobat-like sandbox, drives every page.
//   3. That script and the real index.html, given the same input, show the same output.

const { runDifferential } = require("./differential.js");
const { sweep, earlyUse } = require("./sweep.js");
const { parity } = require("./parity.js");

(async () => {
  let failed = false;
  console.log("1. Website on minidom vs jsdom");
  const differential = await runDifferential();
  console.log(`   ${differential.steps} steps, ${differential.differences.length} differences, ${differential.minidomErrors.length} minidom errors`);
  differential.differences.slice(0, 5).forEach(d => console.log(`   [${d.step}]\n     jsdom:   ${String(d.jsdom).slice(0, 200)}\n     minidom: ${String(d.minidom).slice(0, 200)}`));
  if (differential.differences.length || differential.minidomErrors.length) failed = true;

  console.log("2. PDF script in the Acrobat sandbox");
  const result = sweep(31);
  console.log(`   boot ${result.bootMs} ms, ${result.alerts.length} warning dialogs`);
  result.problems.forEach(problem => console.log("   " + problem));
  if (result.problems.length) failed = true;

  console.log("3. The same, on a copy saved after use (fields no longer as built)");
  const saved = sweep(31, { saved: true });
  saved.problems.forEach(problem => console.log("   " + problem));
  if (saved.problems.length) failed = true;

  console.log("4. Something used before the program has started");
  const early = earlyUse(31);
  early.forEach(problem => console.log("   " + problem));
  if (early.length) failed = true;

  console.log("5. The same input in the PDF and on the website gives the same output");
  for (const [mode, seed, count] of [["tour", 4242], ["pastes", 4242], ["fuzz", 1, 150], ["fuzz", 2, 150]]) {
    const state = await parity(mode, seed, count);
    console.log(`   ${mode} ${seed}: ${state.steps} steps, ${state.fields} fields compared, ${state.problems.length} differences`);
    state.problems.slice(0, 5).forEach(problem => console.log("   " + problem));
    if (state.problems.length) failed = true;
  }

  console.log(failed ? "\nFAILED" : "\nAll checks passed.");
  process.exit(failed ? 1 : 0);
})();
