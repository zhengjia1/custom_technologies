// Runs inside Adobe Acrobat as a document-level script. BT_tasks is created by the
// prelude before any polyfill loads, so promises and timers share one queue.

import { createBrowser, installNumberLocale } from "./env.js";
import { createBridge } from "./bridge.js";
import { runApp } from "../.build/app.js";
import { BODY, REGISTRY, VERSION } from "../.build/site-data.js";

export { REGISTRY };

export function boot(acrobat) {
  const started = Date.now();
  const doc = acrobat.doc;
  // BT_trace, when a test defines it, collects the log lines.
  const log = message => { if (typeof BT_trace !== "undefined") BT_trace.push(String(message)); try { acrobat.console.println(message); } catch (error) { /* console closed */ } };
  const bootErrors = [];
  installNumberLocale();
  const browser = createBrowser(BODY, BT_tasks, { reportError: error => { bootErrors.push(error); log("BT1101 error: " + (error && error.stack ? error.stack : error)); } });
  const app = runApp(browser.globals);
  browser.drain();
  let layers = null;
  const host = {
    getField: name => doc.getField(name),
    setPage: page => { doc.pageNum = page; },
    getPage: () => doc.pageNum,
    setLayer: (name, on) => {
      if (!layers) { layers = {}; const all = doc.getOCGs() || []; for (let i = 0; i < all.length; i++) layers[all[i].name] = all[i]; }
      if (layers[name]) layers[name].state = on;
    },
    setDelay: on => { try { doc.delay = on; } catch (error) { /* older viewers */ } },
    popUp: items => acrobat.app.popUpMenuEx.apply(acrobat.app, items),
    alert: options => acrobat.app.alert(options),
    display: acrobat.display,
    log
  };
  const readyMessage = bootErrors.length
    ? "Started with an error: " + (bootErrors[0] && bootErrors[0].message ? bootErrors[0].message : bootErrors[0])
    : "Ready · " + VERSION + " · The page follows your typing; after pasting R output, press Tab.";
  const bridge = createBridge({ host, document: browser.document, app, browser, registry: REGISTRY, readyMessage, pristine: Boolean(acrobat.pristine) });
  log("BT1101 timing: start-up " + (Date.now() - started) + " ms (program loaded in " + (started - BT_loadStarted) + " ms before that)");
  // For test/acrobat-bench.js: time for Acrobat to load the program, then for it to start.
  bridge.startup = { program: started - BT_loadStarted, boot: Date.now() - started };
  return bridge;
}
