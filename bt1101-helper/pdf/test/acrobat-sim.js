// Runs the exact document-level script from the PDF in a sandbox shaped like Acrobat:
// an ES5-era global (no Promise, Map, Symbol, timers…) plus mock Doc, Field, app,
// display and console objects. Field events are delivered the way Acrobat does.

const fs = require("fs");
const path = require("path");
const vm = require("vm");
const { seededRandom } = require("./differential.js");

const MODERN = {
  global: ["Promise", "Map", "Set", "WeakMap", "WeakSet", "WeakRef", "FinalizationRegistry", "Symbol", "Reflect", "Proxy", "globalThis",
    "queueMicrotask", "setTimeout", "clearTimeout", "setInterval", "clearInterval", "setImmediate", "structuredClone", "URL", "URLSearchParams",
    "TextEncoder", "TextDecoder", "AggregateError", "BigInt", "Intl", "SharedArrayBuffer", "Atomics", "Iterator", "AsyncIterator"],
  Object: ["assign", "entries", "values", "fromEntries", "getOwnPropertySymbols", "is", "setPrototypeOf", "getOwnPropertyDescriptors", "hasOwn", "groupBy"],
  Array: ["from", "of"],
  "Array.prototype": ["find", "findIndex", "findLast", "findLastIndex", "includes", "flat", "flatMap", "fill", "copyWithin", "at", "entries", "keys", "values", "toSorted", "toReversed", "with"],
  String: ["fromCodePoint", "raw"],
  "String.prototype": ["includes", "startsWith", "endsWith", "padStart", "padEnd", "repeat", "at", "codePointAt", "normalize", "trimStart", "trimEnd", "replaceAll", "matchAll"],
  Number: ["isFinite", "isInteger", "isNaN", "isSafeInteger", "parseFloat", "parseInt", "EPSILON", "MAX_SAFE_INTEGER", "MIN_SAFE_INTEGER"],
  Math: ["trunc", "sign", "log10", "log2", "log1p", "expm1", "cbrt", "hypot", "imul", "clz32", "fround", "sinh", "cosh", "tanh", "asinh", "acosh", "atanh"]
};

function stripToES5(context) {
  vm.runInContext(`(function (spec) {
    var g = Function('return this')();
    function target(path) { var parts = path.split('.'), node = g; for (var i = 0; i < parts.length; i++) node = node[parts[i]]; return node; }
    Object.keys(spec).forEach(function (key) {
      var holder = key === 'global' ? g : target(key);
      spec[key].forEach(function (name) { try { delete holder[name]; } catch (e) {} if (name in holder) { try { Object.defineProperty(holder, name, { value: undefined, configurable: true, writable: true }); } catch (e) {} } });
    });
  })(${JSON.stringify(MODERN)});`, context);
}

// Acrobat locks at least Function.prototype.toString. Lock every existing built-in method
// read-only and non-configurable, the strictest case, so core-js must cope.
function lockBuiltIns(context) {
  vm.runInContext(`(function () {
    var names = ['Object', 'Function', 'Array', 'String', 'Number', 'Boolean', 'Math', 'RegExp', 'Date', 'JSON', 'Error'];
    names.forEach(function (name) {
      var holder = this[name];
      [holder, holder && holder.prototype].forEach(function (target) {
        if (!target) return;
        Object.getOwnPropertyNames(target).forEach(function (key) {
          var descriptor = Object.getOwnPropertyDescriptor(target, key);
          if (!descriptor || typeof descriptor.value !== 'function') return;
          try { Object.defineProperty(target, key, { writable: false, configurable: false }); } catch (e) {}
        });
      });
    }, Function('return this')());
  })();`, context);
}

function createAcrobat(options) {
  options = options || {};
  const fields = {};
  const log = [];
  const alerts = [];
  let focused = null, pageNum = 0, pendingPage = null;
  const display = { visible: 0, hidden: 1, noPrint: 2, noView: 3 };
  function field(name) {
    if (!fields[name]) fields[name] = {
      name, _value: "",
      // Acrobat runs a text field's Validate action when a script sets its value.
      get value() { return this._value; },
      set value(next) { this._value = next; if (options.onScriptSet) options.onScriptSet(this, next); },
      display: 0, readonly: false, items: null, caption: null, fillColor: null, textColor: null,
      setItems(items) { this.items = items.map(item => Array.isArray(item) ? item.slice() : [item, item]); this.value = ""; },
      buttonSetCaption(caption) { this.caption = String(caption); },
      buttonGetCaption() { return this.caption; },
      setFocus() { focused = name; }
    };
    return fields[name];
  }
  const layers = (options.layers || []).map(layer => ({ name: layer.name, state: layer.on }));
  const doc = {
    delay: false,
    getOCGs: () => layers,
    getField: name => (options.known && !options.known.has(name) ? null : field(name)),
    get pageNum() { return pageNum; },
    set pageNum(value) { pageNum = value; pendingPage = value; }
  };
  const app = {
    viewerType: "Reader", viewerVersion: 24,
    alert(options) { alerts.push(options); return options.nType === 2 ? (this.answer || 4) : 1; },
    menus: [], nextMenuChoice: null,
    popUpMenuEx() { const items = Array.prototype.slice.call(arguments); this.menus.push(items); const choice = this.nextMenuChoice; this.nextMenuChoice = null; return choice; },
    timers: [],
    setTimeOut(code) { const timer = { code }; this.timers.push(timer); return timer; },
    clearTimeOut(timer) { const index = this.timers.indexOf(timer); if (index >= 0) this.timers.splice(index, 1); }
  };
  const console = { println: message => log.push(String(message)), show() {}, clear() {} };
  return { doc, app, display, console, fields, log, alerts, field, layers, get focused() { return focused; }, clearFocus() { focused = null; }, takePendingPage() { const page = pendingPage; pendingPage = null; return page; } };
}

// options.saved: behave like a copy of the PDF saved after use, whose fields no longer hold
// what the build drew (the program must then write every field instead of assuming).
function loadPdfScript(seed, options) {
  options = options || {};
  const script = fs.readFileSync(path.join(__dirname, "..", ".build", "document-script.js"), "utf8");
  const registry = JSON.parse(/export const REGISTRY = (.*);\n/.exec(fs.readFileSync(path.join(__dirname, "..", ".build", "site-data.js"), "utf8"))[1]);
  let api = null;
  const echoes = { count: 0 }, randomCounter = { calls: 0 };
  const acrobat = createAcrobat({
    known: new Set(Object.keys(registry.fields)),
    // As the file opens: each operation's first layout showing. Acrobat does not save layer
    // states, so a saved copy opens the same way.
    layers: registry.pages.filter(page => page.layer).map(page => ({ name: page.layer, on: Boolean(page.first) })),
    onScriptSet(target, value) {
      const spec = registry.fields[target.name];
      if (!api || !spec || (spec.k !== "text" && spec.k !== "search")) return;
      echoes.count++;
      api.commit({ target, value: String(value), rc: true });
    }
  });
  // The fields as the build drew them: shown and empty, badges hidden, switches off, notes
  // and the status line holding their built-in text.
  const drawn = JSON.parse(fs.readFileSync(path.join(__dirname, "..", ".build", "drawn-fields.json"), "utf8"));
  const builtStatus = JSON.parse(/BT_pristine = BT_doc\.getField\('p0\.status'\)\.value === ("(?:[^"\\]|\\.)*")/.exec(script)[1]);
  Object.keys(registry.fields).forEach(name => {
    const spec = registry.fields[name], target = acrobat.field(name);
    if (!drawn[name]) throw new Error(name + " is not in the PDF");
    if (drawn[name].hidden) target.display = acrobat.display.hidden;
    if (["status", "note", "label", "badge", "select", "plot"].indexOf(spec.k) < 0) target.readonly = drawn[name].readonly;
    if (spec.k === "badge") target._value = "Done!";
    if (spec.k === "button") target.caption = spec.cap;
    if (spec.k === "check") target._value = "Off";
    if (spec.v !== undefined) target._value = spec.v;
    if (spec.k === "status") target._value = options.saved ? "Ready" : builtStatus;
    if (options.saved && (spec.k === "out" || spec.k === "text")) target._value = "left over from an earlier session";
  });
  const sandbox = { app: acrobat.app, display: acrobat.display, console: acrobat.console, color: {}, util: {} };
  const context = vm.createContext(sandbox);
  stripToES5(context);
  // Before the built-ins are locked, or the seeded generator would not take effect.
  vm.runInContext("Math.random = __random;", Object.assign(context, { __random: seededRandom(seed || 777, randomCounter) }));
  if (process.env.BT_LOCK_BUILTINS !== "0") lockBuiltIns(context);
  // Acrobat runs document scripts with `this` bound to the Doc.
  Object.defineProperty(context, "getField", { value: acrobat.doc.getField });
  Object.defineProperty(context, "getOCGs", { value: acrobat.doc.getOCGs });
  Object.defineProperty(context, "pageNum", { get: () => acrobat.doc.pageNum, set: value => { acrobat.doc.pageNum = value; } });
  const started = Date.now();
  vm.runInContext(script, context, { filename: "document-script.js" });
  // options.early: leave the program not yet started, as when something is clicked at once.
  if (!options.early) vm.runInContext("BT_start()", context);
  const bootMs = Date.now() - started;
  api = vm.runInContext("({ commit: BT_commit, toggle: BT_toggle, press: BT_press, page: BT_page, nav: BT_nav, key: BT_key, get bridge() { return BT1101; } })", context);

  // Delivers events like Acrobat: Validate for text/combo, Mouse Up for buttons and checkboxes,
  // then Page Open for any page the script navigated to.
  // Runs Acrobat timers (deferred page opens) and follows any navigation they cause.
  const runTimers = () => { for (let guard = 0; guard < 20 && acrobat.app.timers.length; guard++) { const timer = acrobat.app.timers.shift(); vm.runInContext(timer.code, context); } };
  const followNavigation = () => { let page; runTimers(); while ((page = acrobat.takePendingPage()) !== null) { api.page(page); runTimers(); } };
  const session = {
    acrobat, registry, api, bootMs, context, echoes,
    // A click on a sidebar entry.
    nav(index) { api.nav(index); followNavigation(); },
    page(index) { acrobat.doc.pageNum = index; acrobat.takePendingPage(); api.page(index); followNavigation(); },
    // Opens pages in quick succession, as scrolling does, without letting time pass between them.
    scrollThrough(indexes) { indexes.forEach(index => { acrobat.doc.pageNum = index; api.page(index); }); acrobat.takePendingPage(); followNavigation(); },
    // Acrobat hands a multi-line field's text to scripts with "\r" between lines.
    type(name, value) { value = String(value).replace(/\r?\n/g, "\r"); const event = { target: acrobat.fields[name] || acrobat.field(name), value, rc: true }; api.commit(event); acrobat.field(name)._value = event.value; followNavigation(); },
    // Types into a box one key at a time without leaving it, then lets the typing pause.
    // The field keeps its old value (Acrobat stores the new one only on leaving the box).
    keys(name, text) {
      const target = acrobat.field(name);
      let shown = String(target._value || "");
      String(text).split("").forEach(char => { api.key({ target, value: shown, change: char, selStart: shown.length, selEnd: shown.length, willCommit: false, rc: true }); shown += char; });
      runTimers();
      return shown;
    },
    // Opens a dropdown's pop-up menu and picks the item with that return value ("@index").
    choose(name, exportValue) { const spec = registry.fields[name]; const picker = acrobat.field(spec && spec.p ? spec.p : name); if (picker.readonly) return false; acrobat.app.nextMenuChoice = exportValue; api.press({ target: picker }); followNavigation(); return true; },
    menuFor(name) { const spec = registry.fields[name]; acrobat.app.nextMenuChoice = null; api.press({ target: acrobat.field(spec.p) }); return acrobat.app.menus[acrobat.app.menus.length - 1] || []; },
    // Acrobat does not run actions on read-only buttons.
    click(name) { if (acrobat.field(name).readonly) return; api.press({ target: acrobat.field(name) }); followNavigation(); },
    check(name, on) { const target = acrobat.field(name); target._value = on ? "Yes" : "Off"; api.toggle({ target }); followNavigation(); },
    fieldsOn(pageIndex) { return registry.pages[pageIndex].fields.map(name => Object.assign({ spec: registry.fields[name] }, acrobat.fields[name] || { name })); },
    pageOf(id) { return registry.pages.findIndex(page => page.op === id); },
    // The layout in use (an index into registry.pages); its PDF page is registry.pages[n].phys.
    current() { return api.bridge.currentPage(); },
    // Which layouts Acrobat is displaying on the page in view: exactly one for a layered page.
    showing() { return registry.pages.map((page, index) => index).filter(index => registry.pages[index].phys === acrobat.doc.pageNum && (!registry.pages[index].layer || acrobat.layers.some(layer => layer.name === registry.pages[index].layer && layer.state))); },
    randomCalls() { return randomCounter.calls; },
    errors() { return api.bridge ? api.bridge.errors.slice() : ["bridge did not start"]; }
  };
  return session;
}

module.exports = { loadPdfScript, createAcrobat, stripToES5 };
