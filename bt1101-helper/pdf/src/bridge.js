// Connects Acrobat form fields to the website running on minidom. Field actions call
// commit/toggle/press/pageOpen; each turns into the DOM events a browser would fire,
// lets the website react, then copies the resulting page state back into the fields.

import { resolveRef, isRendered, visibleText, buttonCaption } from "./refs.js";

const EXPORT_PREFIX = "@";
// Website colour tokens: --c-e9f6ed (copied), --c-fce8e6 (error), --c-d3e3fd (active),
// --c-f1f3f4 (disabled), --c-1f1f1f (ink), --c-5f6368 (muted), --c-b3261e (error text).
const COLOURS = {
  done: ["RGB", 0.914, 0.965, 0.929], errorFill: ["RGB", 0.988, 0.91, 0.902], active: ["RGB", 0.827, 0.89, 0.992],
  disabled: ["RGB", 0.945, 0.953, 0.957], ink: ["RGB", 0.122, 0.122, 0.122], muted: ["RGB", 0.373, 0.388, 0.408],
  error: ["RGB", 0.702, 0.149, 0.118], transparent: ["T"]
};

export function createBridge(options) {
  const host = options.host, document = options.document, app = options.app, browser = options.browser, registry = options.registry;
  // The theme's colours, captured from the website; COLOURS holds the light-theme defaults.
  const palette = registry.palette || {};
  const tone = (name, fallback) => (palette[name] ? ["RGB"].concat(palette[name]) : fallback);
  const theme = {
    done: tone("done", COLOURS.done), errorFill: tone("errorFill", COLOURS.errorFill), active: tone("active", COLOURS.active), disabled: tone("disabled", COLOURS.disabled),
    ink: tone("ink", COLOURS.ink), muted: tone("muted", COLOURS.muted), error: tone("error", COLOURS.error), badge: tone("badge", ["RGB", 0.184, 0.49, 0.322]), badgeText: tone("badgeText", ["RGB", 1, 1, 1]),
    transparent: COLOURS.transparent
  };
  const Event = browser.globals.Event;
  const applied = {};
  const errors = [];
  let currentPage = -1, busy = false, toastMessage = "", toastChanged = false;
  // Acrobat runs a text field's Validate action when a script sets its value, exactly as
  // when the user edits it. While the fields are being written, those events are echoes
  // of this program's own writes and are ignored; answering each one would open the
  // website and rewrite the whole page again, once per field written.
  let writing = 0;
  // Text boxes whose latest text reached the website through typing, not yet through leaving.
  const typed = {};

  // Every field starts as the build drew it: enabled, in its own colours, and shown and
  // filled as the website has it when the operation is first opened (spec.h: hidden,
  // spec.v: its text; see startingState in build.js). That state is recorded here, so the first visit to a page
  // touches only the fields that differ from it; each Acrobat call skipped is time saved,
  // and an untouched field keeps its crisper built-in appearance. A copy of the PDF saved
  // after use holds other values, so there nothing is assumed and everything is written.
  if (options.pristine) Object.keys(registry.fields).forEach(name => {
    const spec = registry.fields[name], own = JSON.stringify(spec.f ? ["RGB"].concat(spec.f) : COLOURS.transparent);
    const state = applied[name] = { visible: spec.k !== "badge" && !spec.h };
    const value = spec.v !== undefined ? spec.v : "";
    if (spec.k === "text" || spec.k === "search") { state.value = value; state.look = "normal"; }
    else if (spec.k === "select") { state.value = value; if (spec.t) state.look = "normal"; }
    else if (spec.k === "plot") state.value = value;
    else if (spec.k === "pick") state.readonly = false;
    else if (spec.k === "check") { state.value = spec.v || "Off"; state.readonly = false; }
    else if (spec.k === "out" || spec.k === "cardbody") { state.value = value; state.fill = own; if (spec.b) state.size = Math.max(6, Math.round(spec.b[2] * 0.75 * 4) / 4); }
    else if (spec.k === "note" && spec.v !== undefined) state.value = spec.v;
  });
  // Buttons keep the appearance drawn at build time until their caption or state changes.
  Object.keys(registry.fields).forEach(name => {
    const spec = registry.fields[name];
    if (spec.k === "button" && spec.cap !== undefined) { const state = applied[name] || (applied[name] = {}); state.caption = spec.cap; state.state = "normal"; }
  });

  const toast = document.getElementById("toast");
  if (toast) new browser.globals.MutationObserver(() => { toastChanged = true; }).observe(toast, { childList: true, subtree: true });

  function recordError(error) {
    const message = error && error.message ? error.message : String(error);
    errors.push(message);
    if (errors.length > 5) errors.shift();
    host.log("BT1101 error: " + message + (error && error.stack ? "\n" + error.stack : ""));
  }

  // A reference such as "the third remove button in the constraint list" names a position,
  // and positions move when the website adds or removes elements: after the first row is
  // removed, the element that was third is second. So what a reference resolved to is kept
  // only until the website next runs (forgetRefs); "#id" references go straight to the
  // document's id index. References that share a container and selector share one search.
  let cache = {}, lists = {};
  function forgetRefs() { cache = {}; lists = {}; }
  function matches(scopeRef, selector) {
    const key = scopeRef + "\n" + selector;
    if (lists[key]) return lists[key];
    const scope = scopeRef ? element(scopeRef) : document;
    return (lists[key] = scope ? scope.querySelectorAll(selector) : []);
  }
  function element(ref) {
    if (!ref) return null;
    if (ref[0] === "#") return document.getElementById(ref.slice(1));
    if (ref in cache) return cache[ref];
    const colon = ref.indexOf(":"), kind = ref.slice(0, colon);
    const parts = ref.slice(colon + 1).split(kind === "q" ? "|" : "~");
    let found = null;
    if (kind === "q" || kind === "slot") found = matches(parts[0], parts[1])[Number(parts[2])] || null;
    else if (kind === "row") { const row = matches(parts[0], parts[1])[Number(parts[2])]; found = row ? row.querySelector(parts[3]) : null; }
    else found = resolveRef(document, ref);
    cache[ref] = found;
    return found;
  }

  function fire(target, type) { target.dispatchEvent(new Event(type, { bubbles: true })); }

  function settle() {
    browser.drain();
    for (let guard = 0; guard < 6; guard++) {
      const alerts = document.querySelectorAll(".variable-rename-alert:not(.hidden)");
      if (!alerts.length) break;
      showAlert(alerts[alerts.length - 1]);
      browser.drain();
    }
  }

  // The website's warning modals become Acrobat alerts; two-button dialogs become Yes/No.
  function showAlert(dialog) {
    const body = dialog.querySelector(".variable-rename-dialog") || dialog;
    const kicker = body.querySelector(".variable-rename-kicker");
    const title = kicker ? kicker.textContent.trim() : "BT1101 Prose Lab";
    const message = visibleText(body).replace(title, "").trim();
    const buttons = dialog.querySelectorAll("button");
    if (buttons.length <= 1) {
      host.alert({ cTitle: title, cMsg: message, nIcon: 1, nType: 0 });
      if (buttons[0]) buttons[0].click();
      return;
    }
    const decline = buttons[0], accept = buttons[buttons.length - 1];
    const answer = host.alert({ cTitle: title, cMsg: message + "\n\nYes: " + buttonCaption(accept) + "\nNo: " + buttonCaption(decline), nIcon: 2, nType: 2 });
    (answer === 4 ? accept : decline).click();
  }

  // The page for an operation in its current layout: the smallest captured layout that
  // includes every element now showing; the catch-all page (no sig) includes them all.
  function pageOfOperation(id) {
    const tracked = registry.layout && registry.layout[id];
    let best = -1, bestSize = Infinity;
    const showing = tracked ? tracked.filter(ref => { const target = element(ref); return target && isRendered(target, true); }) : [];
    for (let i = 0; i < registry.pages.length; i++) {
      const page = registry.pages[i];
      if (page.op !== id) continue;
      if (!tracked) return i;
      const size = page.sig ? page.sig.length : Infinity;
      if (page.sig && showing.some(ref => page.sig.indexOf(ref) < 0)) continue;
      if (best < 0 || size < bestSize) { best = i; bestSize = size; }
    }
    return best;
  }

  // Layouts of one operation are layers of the same PDF page. Showing a layout turns its
  // layer on and its siblings off, then goes to the page unless it is already in view
  // (going to it again would scroll back to the top). A fresh file starts with each
  // operation's first layout showing; in a saved copy nothing is assumed.
  const layerOn = {};
  if (options.pristine) registry.pages.forEach(entry => { if (entry.layer) layerOn[entry.layer] = Boolean(entry.first); });
  function showLayer(page) {
    const entry = registry.pages[page];
    if (entry && entry.layer) {
      if (layerOn[entry.layer] !== true) { layerOn[entry.layer] = true; fieldCalls++; host.setLayer(entry.layer, true); }
      for (let i = 0; i < registry.pages.length; i++) {
        const other = registry.pages[i];
        if (i === page || other.phys !== entry.phys || !other.layer || layerOn[other.layer] === false) continue;
        layerOn[other.layer] = false;
        fieldCalls++;
        host.setLayer(other.layer, false);
      }
    }
  }
  function showPage(page) {
    const entry = registry.pages[page];
    if (!entry) return;
    showLayer(page);
    if (host.getPage() !== entry.phys) host.setPage(entry.phys);
  }

  function openOperation(id) {
    const entry = id === "universal" ? document.querySelector(".universal-entry") : document.querySelector('#tutorialList .operation[data-id="' + id + '"]');
    if (entry) entry.click();
  }

  // One console line per action: time in the website's code, in updating the PDF's
  // fields (and how many Acrobat calls that took), and in Acrobat's redraw.
  let fieldCalls = 0;
  function timed(label, work) {
    const started = Date.now();
    fieldCalls = 0;
    const result = work();
    host.log("BT1101 timing: " + label + " " + (Date.now() - started) + " ms" + (result ? " (" + result + ")" : ""));
  }

  function run(action, context, label) {
    if (busy || writing) return;
    busy = true;
    const started = Date.now();
    fieldCalls = 0;
    const writes = browser.clipboard.writes.length;
    const before = app.state.id;
    toastChanged = false;
    try { action(); settle(); } catch (error) { recordError(error); }
    forgetRefs();
    const website = Date.now();
    busy = false;
    // Acrobat redraws each field as it changes; hold redrawing until all fields are updated.
    host.setDelay(true);
    if (toastChanged && toast) toastMessage = toast.textContent.trim();
    const after = app.state.id;
    const target = pageOfOperation(after);
    // A different operation, or the same one in a different layout, lives on another page.
    // Its fields are brought up to date first, so the page is already right when it appears.
    // While a box is being typed in, its page and layout stay put: the box must not vanish
    // from under the cursor. Leaving the box runs this again and makes the turn then.
    const turn = !(context && context.live) && target >= 0 && target !== currentPage && (after !== before || (registry.pages[currentPage] && registry.pages[currentPage].op === after));
    if (turn) currentPage = target;
    let synced = website;
    writing++;
    try { syncPage(currentPage, context); synced = Date.now(); } finally { host.setDelay(false); writing--; }
    if (turn) showPage(target); else if (!(context && context.live)) showLayer(currentPage);
    if (browser.clipboard.writes.length > writes) deliverClipboard(browser.clipboard.writes[browser.clipboard.writes.length - 1], context);
    const done = Date.now();
    host.log("BT1101 timing: " + (label || (context && context.name) || "action") + " " + (done - started) + " ms (website " + (website - started) + " ms, fields " + (synced - website) + " ms with " + fieldCalls + " Acrobat calls, redraw " + (done - synced) + " ms)");
  }

  // Dropdowns are a value box plus a button that opens Acrobat's pop-up menu: the current
  // choice is ticked, unavailable options are greyed out, plot types sit under headings.
  function menuItems(spec) {
    if (spec.k === "plot") {
      const select = element("#plotWorkflow"), search = element("#plotWorkflowSearch");
      const current = search ? search.value.trim() : "";
      const items = [];
      let category = null;
      select._options().forEach((option, index) => {
        const next = option.dataset.category || "";
        if (next !== category) { if (category !== null) items.push({ cName: "-" }); category = next; items.push({ cName: next, bEnabled: false }); }
        const label = option.textContent.trim();
        items.push({ cName: "   " + label, cReturn: EXPORT_PREFIX + index, bMarked: label === current });
      });
      return items;
    }
    const target = element(spec.r);
    if (!target) return [];
    const selected = target.selectedIndex;
    return target._options().map((option, index) => ({ cName: option.textContent.replace(/\s+/g, " ").trim() || " ", cReturn: EXPORT_PREFIX + index, bMarked: index === selected, bEnabled: !option.disabled }));
  }

  // Acrobat cannot write to the clipboard, so the exact copied text goes into the copy box
  // beside the button and is focused, ready for Ctrl+C.
  function deliverClipboard(text, context) {
    let clip = context && context.spec && context.spec.c;
    if (!clip && currentPage >= 0) clip = registry.pages[currentPage].clip;
    if (!clip) return;
    const field = fieldObject(clip);
    if (!field) return;
    writing++;
    try {
      field.value = text;
      setDisplay(clip, true);
      toastMessage = "Copied text is in the yellow box: click it, press Ctrl+A, then Ctrl+C.";
      const status = registry.pages[currentPage] && registry.pages[currentPage].fields.filter(name => registry.fields[name].k === "status")[0];
      if (status) syncField(status, null);
    } finally { writing--; }
    try { field.setFocus(); } catch (error) { recordError(error); }
  }

  // Each setter asks Acrobat for the field only when there is something to change.
  function setDisplay(name, visible) {
    const state = applied[name] || (applied[name] = {});
    if (state.visible === visible) return;
    const field = fieldObject(name);
    if (!field) return;
    state.visible = visible;
    fieldCalls++;
    field.display = visible ? host.display.visible : host.display.hidden;
  }
  function setProperty(name, key, value, apply) {
    const state = applied[name] || (applied[name] = {});
    const signature = typeof value === "object" ? JSON.stringify(value) : value;
    if (state[key] === signature) return;
    const field = fieldObject(name);
    if (!field) return;
    state[key] = signature;
    fieldCalls++;
    apply(field, value);
  }
  function setValue(name, value, context) {
    if (context && context.name === name && context.event) {
      context.event.value = value;
      (applied[name] || (applied[name] = {})).value = value;
      return;
    }
    setProperty(name, "value", value, (target, text) => { if (String(target.value) !== String(text)) target.value = text; });
  }

  // The type size (in points) for an output box: its own size while the text fits, smaller
  // when it would run past the bottom (the box would then scroll and hide its last lines),
  // down to a size that is still readable. Line lengths are estimated from an average
  // character width, as the script cannot measure text.
  const PX_TO_PT = 0.75, SMALLEST_PX = 9;
  function fittedSize(text, box) {
    const width = Math.max(40, box[0] - 6), height = box[1], paragraphs = String(text).split("\n");
    const fits = size => {
      const perLine = Math.max(8, Math.floor(width / (size * 0.5)));
      let lines = 0;
      for (let i = 0; i < paragraphs.length; i++) lines += Math.max(1, Math.ceil(paragraphs[i].length / perLine));
      return lines * size * 1.2 <= height;
    };
    let size = box[2];
    while (size > SMALLEST_PX && !fits(size)) size -= 0.5;
    return Math.max(6, Math.round(size * PX_TO_PT * 4) / 4);
  }

  function optionLabel(option) {
    const label = option.textContent.replace(/\s+/g, " ").trim();
    return option.disabled ? label + " (not applicable)" : label;
  }

  function stateColour(target, fallback) {
    if (target.closest(".is-copy-complete") || target.closest(".lp-collapsible.is-complete")) return theme.done;
    if (target.closest(".is-error") || target.querySelector(".is-error")) return theme.errorFill;
    return fallback;
  }

  // Acrobat's getField is a costly call; each field object is fetched once.
  const fieldObjects = {};
  function fieldObject(name) {
    if (!(name in fieldObjects)) { fieldObjects[name] = host.getField(name); fieldCalls++; }
    return fieldObjects[name];
  }

  function syncField(name, context) {
    const spec = registry.fields[name];
    if (!spec) return;
    // The box being typed in is left entirely alone; it is brought up to date when left.
    if (context && context.live && context.name === name) return;
    if (spec.k === "clip") return;
    if (spec.k === "status") {
      const text = errors.length ? "Error: " + errors[errors.length - 1] : toastMessage || options.readyMessage || "";
      setValue(name, text, null);
      setProperty(name, "text", errors.length ? "error" : "ok", (target, kind) => { target.textColor = kind === "error" ? theme.error : theme.muted; });
      return;
    }
    const target = element(spec.k === "plot" ? "#plotWorkflowSearch" : spec.r);
    const visible = Boolean(target) && isRendered(target, true);
    setDisplay(name, spec.k === "badge" ? visible && target.classList.contains("is-complete") : visible);
    if (!target || !visible) return;
    const own = spec.f ? ["RGB"].concat(spec.f) : theme.transparent;
    if (spec.k === "text" || spec.k === "search") {
      setValue(name, target.value, context);
      // Disabled inputs are grey; the website's invalid constraint cells are red.
      const look = target.disabled || target.readOnly ? "disabled" : target.classList.contains("input-error") || target.getAttribute("aria-invalid") === "true" ? "invalid" : "normal";
      setProperty(name, "look", look, (f, value) => { f.readonly = value === "disabled"; f.fillColor = value === "disabled" ? theme.disabled : value === "invalid" ? theme.errorFill : own; });
    } else if (spec.k === "select") {
      const option = target._options()[target.selectedIndex];
      setValue(name, option ? option.textContent.replace(/\s+/g, " ").trim() : "", null);
      setProperty(name, "look", target.disabled ? "disabled" : "normal", (f, value) => { f.textColor = value === "disabled" ? theme.muted : spec.t ? ["RGB"].concat(spec.t) : theme.ink; f.fillColor = value === "disabled" ? theme.disabled : own; });
    } else if (spec.k === "plot") {
      setValue(name, target.value.trim(), null);
    } else if (spec.k === "pick") {
      setProperty(name, "readonly", spec.plot ? false : Boolean(target.disabled), (f, value) => { f.readonly = value; });
    } else if (spec.k === "check") {
      setValue(name, target.checked ? "Yes" : "Off", null);
      setProperty(name, "readonly", Boolean(target.disabled), (f, value) => { f.readonly = value; });
    } else if (spec.k === "button") {
      // Keep the website's own caption (and the drawn icon) until the website changes it.
      const raw = target.textContent.replace(/\s+/g, " ").trim();
      setProperty(name, "caption", spec.cap !== undefined && raw === spec.cap ? spec.cap : buttonCaption(target), (f, caption) => { f.buttonSetCaption(caption); });
      const disabled = Boolean(target.disabled);
      const active = target.classList.contains("active") || target.getAttribute("aria-pressed") === "true";
      const done = /^Copied$/i.test(target.textContent.trim()) || Boolean(target.closest(".is-copy-complete"));
      setProperty(name, "state", disabled ? "disabled" : active ? "active" : done ? "done" : "normal", (f, state) => {
        f.readonly = state === "disabled";
        f.textColor = state === "disabled" ? theme.muted : spec.t ? ["RGB"].concat(spec.t) : theme.ink;
        f.fillColor = state === "active" ? theme.active : state === "done" ? theme.done : own;
      });
    } else if (spec.k === "badge") {
      // --c-2f7d52, the website's completion-badge green.
      setValue(name, "Done!", null);
      setProperty(name, "fill", "badge", (f) => { f.fillColor = theme.badge; f.textColor = theme.badgeText; });
    } else if (spec.k === "label") {
      return;
    } else if (spec.k === "out" || spec.k === "note" || spec.k === "cardbody") {
      let text;
      if (spec.k === "note") text = target.textContent.replace(/\s+/g, " ").trim();
      else if (spec.k === "cardbody") {
        text = visibleText(target, ".sensitivity-prose-head");
        // More sections than the page has room for: the last box carries the rest.
        if (spec.last) for (let next = target.nextElementSibling; next; next = next.nextElementSibling) if (isRendered(next, true)) text += "\n\n" + visibleText(next);
      } else text = visibleText(target);
      setValue(name, text, null);
      if (spec.k !== "note" && spec.b) setProperty(name, "size", fittedSize(text, spec.b), (f, points) => { f.textSize = points; });
      if (spec.k !== "note") setProperty(name, "fill", JSON.stringify(stateColour(target, own)), (f, colour) => { f.fillColor = JSON.parse(colour); });
    }
  }

  function syncPage(page, context) {
    const entry = registry.pages[page];
    if (!entry) return;
    writing++;
    try {
      for (let i = 0; i < entry.fields.length; i++) {
        try { syncField(entry.fields[i], context); } catch (error) { recordError(error); }
      }
    } finally { writing--; }
  }

  function decodeIndex(value) {
    const text = String(value);
    return text.charAt(0) === EXPORT_PREFIX && /^\d+$/.test(text.slice(1)) ? Number(text.slice(1)) : -1;
  }

  return {
    errors,
    // A sidebar click: open the operation and fill in its page, then show it.
    navigate(page) {
      const id = registry.pages[page] && registry.pages[page].op;
      if (!id) return;
      if (app.state.id === id && pageOfOperation(id) === currentPage) { showPage(currentPage); return; }
      if (app.state.id === id) { currentPage = pageOfOperation(id); timed("show " + id, () => { host.setDelay(true); try { syncPage(currentPage, null); } finally { host.setDelay(false); } showPage(currentPage); return fieldCalls + " Acrobat calls"; }); return; }
      // Leave the page being left as "current" so run() sees the turn and switches page.
      run(() => openOperation(id), null, "go to " + id);
    },
    pageOpen(page) {
      if (writing) return;
      currentPage = page;
      const id = registry.pages[page] && registry.pages[page].op;
      if (id && app.state.id !== id) { run(() => openOperation(id), null, "open " + id); return; }
      const layoutPage = id ? pageOfOperation(id) : page;
      // The page came into view showing whichever layout was left on it; bring up the one
      // the operation's state needs.
      if (layoutPage >= 0 && layoutPage !== page) { currentPage = page = layoutPage; }
      timed("show " + id, () => { host.setDelay(true); try { syncPage(page, null); } finally { host.setDelay(false); } showPage(page); return fieldCalls + " Acrobat calls"; });
    },
    commit(name, value, event) {
      const spec = registry.fields[name];
      if (!spec || writing) return;
      this.catchUp(name);
      // Acrobat separates the lines of a multi-line field with "\r"; a browser's textarea
      // gives the website "\n", which its parsers split on.
      if (typeof value === "string") value = value.replace(/\r\n?/g, "\n");
      const context = { name, event, spec };
      run(() => {
        const target = element(spec.r);
        if (spec.k === "text" || spec.k === "search") {
          // Typing already gave the website this text; leaving the box is its "change".
          if (target && !target.disabled && target.value === value && typed[name]) { delete typed[name]; fire(target, "change"); return; }
          delete typed[name];
          if (!target || target.disabled || target.value === value) return;
          if (target.localName === "textarea") fire(target, "paste");
          target.value = value;
          fire(target, "input");
          fire(target, "change");
          // Searching opens the best match, as the website does when you press Enter.
          if (spec.k === "search" && value.trim()) {
            browser.drain();
            const match = document.querySelector("#rankedSearchResults .operation, #rankedSearchResults button") || document.querySelector("#tutorialList .operation:not(.hidden)");
            if (match) match.click();
          }
        } else if (spec.k === "select") {
          const options = target ? target._options() : [];
          let index = decodeIndex(value);
          if (index < 0) for (let i = 0; i < options.length; i++) if (optionLabel(options[i]) === value) index = i;
          const option = options[index];
          if (!option || option.disabled || target.disabled || target.selectedIndex === index) return;
          target.value = option.value;
          fire(target, "input");
          fire(target, "change");
        } else if (spec.k === "plot") {
          const options = element("#plotWorkflow")._options();
          const index = decodeIndex(value);
          const search = element("#plotWorkflowSearch");
          if (!options[index] || !search || search.value.trim() === options[index].textContent.trim()) return;
          search.value = options[index].textContent.trim();
          fire(search, "input");
          fire(search, "change");
          document.body.click();
        }
      }, context);
    },
    // Typing paused in a text box: the website gets the text so far, as a browser's
    // "input" event, and every other field on the page is brought up to date.
    live(name, value) {
      const spec = registry.fields[name];
      const match = /^p(\d+)\./.exec(name);
      if (!spec || spec.k !== "text" || writing || busy || !match || Number(match[1]) !== currentPage) return;
      value = String(value).replace(/\r\n?/g, "\n");
      run(() => {
        const target = element(spec.r);
        if (!target || target.disabled || target.value === value) return;
        typed[name] = true;
        target.value = value;
        fire(target, "input");
      }, { name, spec, live: true }, "typing " + name);
    },
    toggle(name, checked) {
      const spec = registry.fields[name];
      if (!spec) return;
      this.catchUp(name);
      run(() => { const target = element(spec.r); if (target && !target.disabled && target.checked !== checked) target.click(); }, { name, spec });
    },
    press(name) {
      const spec = registry.fields[name];
      if (!spec) return;
      this.catchUp(name);
      if (spec.k === "pick") {
        const display = registry.fields[spec.d];
        const items = menuItems(display);
        if (!items.length) return;
        const choice = host.popUp(items);
        if (choice) this.commit(spec.d, choice, null);
        return;
      }
      run(() => { const target = element(spec.r); if (target && !target.disabled && isRendered(target, true)) target.click(); }, { name, spec });
    },
    syncPage(page) { forgetRefs(); syncPage(page === undefined ? currentPage : page, null); },
    // What each field was last set to (build.js reads this to draw pages in their starting state).
    appliedState() { return applied; },
    // Run once after loading: the status lines of the pages not yet visited.
    idle() {
      if (busy || writing) return;
      writing++;
      host.setDelay(true);
      try { registry.pages.forEach((entry, index) => { if (index !== currentPage) { try { syncField("p" + index + ".status", null); } catch (error) { recordError(error); } } }); }
      finally { host.setDelay(false); writing--; }
    },
    // Page opens wait until scrolling stops; a field used before then brings its page up to date.
    catchUp(name) {
      const match = /^p(\d+)\./.exec(name);
      const page = match ? Number(match[1]) : -1;
      if (page < 0 || page === currentPage) return;
      const id = registry.pages[page] && registry.pages[page].op;
      currentPage = page;
      if (id && app.state.id !== id) run(() => openOperation(id), null, "open " + id);
      else syncPage(page, null);
    },
    currentPage() { return currentPage; }
  };
}
