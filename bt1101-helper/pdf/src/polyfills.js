// The built-ins the website uses that Acrobat's 2013 engine lacks, written for that engine:
// it interprets every step, so the generic core-js versions (iterator protocol, species,
// descriptors) cost many times the work they do. Only what index.html and this folder use
// is here; build.js checks the bundle for anything missing. Loaded before everything else.
//
// Map, Set, WeakMap and Promise are not installed on the global object: build.js points the
// bundle's references at the versions exported here, whatever Acrobat has of its own.

function define(target, name, value) {
  if (typeof target[name] === "function") return;
  try { Object.defineProperty(target, name, { value: value, writable: true, configurable: true, enumerable: false }); }
  catch (error) { try { target[name] = value; } catch (readOnly) { /* reported by the feature check in build.js */ } }
}
const own = Object.prototype.hasOwnProperty;

// ---------------------------------------------------------------- strings and arrays

define(String.prototype, "includes", function (text, from) { return String(this).indexOf(text, from) >= 0; });
define(String.prototype, "startsWith", function (text, from) { const at = from > 0 ? from | 0 : 0; text = String(text); return String(this).substr(at, text.length) === text; });
define(String.prototype, "endsWith", function (text, end) {
  const self = String(this); text = String(text);
  const stop = end === undefined ? self.length : Math.min(Math.max(end | 0, 0), self.length), at = stop - text.length;
  return at >= 0 && self.substr(at, text.length) === text;
});
define(String.prototype, "repeat", function (count) { let result = ""; const self = String(this); for (let i = count | 0; i > 0; i--) result += self; return result; });
function padding(self, length, fill) {
  fill = fill === undefined ? " " : String(fill);
  const missing = (length | 0) - self.length;
  if (missing <= 0 || !fill) return "";
  let pad = "";
  while (pad.length < missing) pad += fill;
  return pad.slice(0, missing);
}
define(String.prototype, "padStart", function (length, fill) { const self = String(this); return padding(self, length, fill) + self; });
define(String.prototype, "padEnd", function (length, fill) { const self = String(this); return self + padding(self, length, fill); });
define(String.prototype, "trimStart", function () { return String(this).replace(/^[\s\uFEFF\xA0]+/, ""); });
define(String.prototype, "trimEnd", function () { return String(this).replace(/[\s\uFEFF\xA0]+$/, ""); });
define(String.prototype, "at", function (index) { index |= 0; const self = String(this); return self[index < 0 ? self.length + index : index]; });
define(String.prototype, "replaceAll", function (search, replacement) {
  if (search instanceof RegExp) return String(this).replace(search, replacement);
  const pattern = new RegExp(String(search).replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "g");
  return String(this).replace(pattern, replacement);
});
// Every match at once, as an array: the website only loops over or spreads the result.
define(String.prototype, "matchAll", function (pattern) {
  const self = String(this), search = new RegExp(pattern.source, "g" + (pattern.ignoreCase ? "i" : "") + (pattern.multiline ? "m" : "")), matches = [];
  search.lastIndex = pattern.lastIndex;
  let match;
  while ((match = search.exec(self))) { matches.push(match); if (match[0] === "") search.lastIndex++; }
  return matches;
});
define(String, "fromCodePoint", function () {
  let text = "";
  for (let i = 0; i < arguments.length; i++) { let code = arguments[i]; if (code > 0xffff) { code -= 0x10000; text += String.fromCharCode(0xd800 + (code >> 10), 0xdc00 + (code & 0x3ff)); } else text += String.fromCharCode(code); }
  return text;
});
define(String, "raw", function (strings) { const raw = strings.raw; let text = ""; for (let i = 0; i < raw.length; i++) text += raw[i] + (i + 1 < raw.length && i + 1 < arguments.length ? arguments[i + 1] : ""); return text; });

define(Array.prototype, "includes", function (value, from) {
  if (value === value) return this.indexOf(value, from || 0) >= 0 || (value === undefined && hasHole(this, from));
  for (let i = from > 0 ? from | 0 : 0; i < this.length; i++) if (this[i] !== this[i]) return true;
  return false;
});
function hasHole(list, from) { for (let i = from > 0 ? from | 0 : 0; i < list.length; i++) if (!(i in list)) return true; return false; }
define(Array.prototype, "find", function (test, self) { for (let i = 0; i < this.length; i++) { const value = this[i]; if (test.call(self, value, i, this)) return value; } return undefined; });
define(Array.prototype, "findIndex", function (test, self) { for (let i = 0; i < this.length; i++) if (test.call(self, this[i], i, this)) return i; return -1; });
define(Array.prototype, "fill", function (value, start, end) {
  const length = this.length, from = start < 0 ? Math.max(length + start, 0) : Math.min(start || 0, length), to = end === undefined ? length : end < 0 ? Math.max(length + end, 0) : Math.min(end, length);
  for (let i = from; i < to; i++) this[i] = value;
  return this;
});
define(Array.prototype, "flatMap", function (change, self) {
  const result = [];
  for (let i = 0; i < this.length; i++) {
    if (!(i in this)) continue;
    const value = change.call(self, this[i], i, this);
    if (Array.isArray(value)) { for (let j = 0; j < value.length; j++) if (j in value) result.push(value[j]); } else result.push(value);
  }
  return result;
});
define(Array.prototype, "at", function (index) { index |= 0; return this[index < 0 ? this.length + index : index]; });
define(Array, "from", function (source, change, self) {
  const list = toList(source), result = [];
  for (let i = 0; i < list.length; i++) result.push(change ? change.call(self, list[i], i) : list[i]);
  return result;
});

// ---------------------------------------------------------------- objects and numbers

define(Object, "entries", function (object) { return Object.keys(object).map(key => [key, object[key]]); });
define(Object, "values", function (object) { return Object.keys(object).map(key => object[key]); });
define(Object, "assign", function (target) {
  for (let i = 1; i < arguments.length; i++) { const source = arguments[i]; if (source !== null && source !== undefined) for (const key in source) if (own.call(source, key)) target[key] = source[key]; }
  return target;
});
define(Object, "is", function (a, b) { return a === b ? a !== 0 || 1 / a === 1 / b : a !== a && b !== b; });
define(Number, "isFinite", function (value) { return typeof value === "number" && isFinite(value); });
define(Number, "isInteger", function (value) { return typeof value === "number" && isFinite(value) && Math.floor(value) === value; });
define(Number, "isNaN", function (value) { return value !== value; });
if (Number.EPSILON === undefined) { try { Object.defineProperty(Number, "EPSILON", { value: Math.pow(2, -52) }); } catch (readOnly) { /* as above */ } }

// ---------------------------------------------------------------- iteration
// build.js compiles "for…of", spread and destructuring to index loops over toList(value).
// An array is used as it is (so items added during a for…of loop are still visited).

export function toList(source) {
  if (Array.isArray(source)) return source;
  if (source === null || source === undefined) throw new TypeError(source + " is not iterable");
  if (source._list) return source._list();
  if (typeof source === "string") {
    const characters = [];
    for (let i = 0; i < source.length; i++) {
      const code = source.charCodeAt(i), next = source.charCodeAt(i + 1);
      if (code >= 0xd800 && code < 0xdc00 && next >= 0xdc00 && next < 0xe000) { characters.push(source[i] + source[i + 1]); i++; } else characters.push(source[i]);
    }
    return characters;
  }
  if (typeof source.length === "number") { const items = []; for (let i = 0; i < source.length; i++) items.push(source[i]); return items; }
  throw new TypeError("value is not iterable");
}
// A new array holding what "[...source]" holds; empty slots become undefined.
export function spread(source) {
  const list = toList(source), copy = list.slice();
  if (list !== source) return copy;
  for (let i = 0; i < copy.length; i++) if (copy[i] === undefined) copy[i] = undefined;
  return copy;
}

// ---------------------------------------------------------------- Map, Set, WeakMap
// Strings (nearly every key the website uses) are looked up directly; other keys by search,
// or for objects by a hidden mark. Entries keep insertion order; removed ones leave a gap
// that iteration skips, so removing while looping behaves as in a browser.

let marks = 0;
function markOf(key) {
  if (own.call(key, "_btMark")) return key._btMark;
  if (!Object.isExtensible(key)) return 0;
  Object.defineProperty(key, "_btMark", { value: ++marks });
  return marks;
}
class Table {
  constructor() { this.keys = []; this.items = []; this.index = Object.create(null); this.count = 0; }
  // The index under which a key is filed; null when it can only be found by searching.
  slot(key) {
    const kind = typeof key;
    if (kind === "string") return "s" + key;
    if (kind === "number") return "n" + key;
    if (kind === "boolean" || key === null || key === undefined) return "x" + key;
    const mark = markOf(key);
    return mark ? "o" + mark : null;
  }
  at(key) {
    const slot = this.slot(key);
    if (slot !== null) { const at = this.index[slot]; return at === undefined ? -1 : at; }
    return this.keys.indexOf(key);
  }
  put(key, item) {
    const at = this.at(key);
    if (at >= 0) { this.items[at] = item; return; }
    const slot = this.slot(key);
    if (slot !== null) this.index[slot] = this.keys.length;
    this.keys.push(key === 0 ? 0 : key); this.items.push(item); this.count++;
  }
  drop(key) {
    const at = this.at(key);
    if (at < 0) return false;
    const slot = this.slot(key);
    if (slot !== null) delete this.index[slot];
    this.keys[at] = this.items[at] = GONE; this.count--;
    return true;
  }
}
const GONE = {};

class BTMap {
  constructor(entries) {
    this._table = new Table();
    if (entries !== null && entries !== undefined) { const list = toList(entries); for (let i = 0; i < list.length; i++) this._table.put(list[i][0], list[i][1]); }
  }
  get size() { return this._table.count; }
  get(key) { const at = this._table.at(key); return at < 0 ? undefined : this._table.items[at]; }
  has(key) { return this._table.at(key) >= 0; }
  set(key, value) { this._table.put(key, value); return this; }
  delete(key) { return this._table.drop(key); }
  clear() { for (let i = 0; i < this._table.keys.length; i++) this._table.keys[i] = this._table.items[i] = GONE; this._table = new Table(); }
  forEach(visit, self) { const table = this._table; for (let i = 0; i < table.keys.length; i++) if (table.keys[i] !== GONE) visit.call(self, table.items[i], table.keys[i], this); }
  _list() { const table = this._table, list = []; for (let i = 0; i < table.keys.length; i++) if (table.keys[i] !== GONE) list.push([table.keys[i], table.items[i]]); return list; }
  keys() { return this._list().map(entry => entry[0]); }
  values() { return this._list().map(entry => entry[1]); }
  entries() { return this._list(); }
}
class BTSet {
  constructor(values) {
    this._table = new Table();
    if (values !== null && values !== undefined) { const list = toList(values); for (let i = 0; i < list.length; i++) this._table.put(list[i], list[i]); }
  }
  get size() { return this._table.count; }
  has(value) { return this._table.at(value) >= 0; }
  add(value) { if (this._table.at(value) < 0) this._table.put(value, value); return this; }
  delete(value) { return this._table.drop(value); }
  clear() { for (let i = 0; i < this._table.keys.length; i++) this._table.keys[i] = this._table.items[i] = GONE; this._table = new Table(); }
  forEach(visit, self) { const table = this._table; for (let i = 0; i < table.keys.length; i++) if (table.keys[i] !== GONE) visit.call(self, table.keys[i], table.keys[i], this); }
  _list() { const table = this._table, list = []; for (let i = 0; i < table.keys.length; i++) if (table.keys[i] !== GONE) list.push(table.keys[i]); return list; }
  keys() { return this._list(); }
  values() { return this._list(); }
  entries() { return this._list().map(value => [value, value]); }
}
// Values live on the key itself, so they go when the key does.
let weakMaps = 0;
class BTWeakMap {
  constructor() { this._name = "_btWeak" + ++weakMaps; }
  get(key) { return key !== null && key !== undefined && own.call(key, this._name) ? key[this._name] : undefined; }
  has(key) { return key !== null && key !== undefined && own.call(key, this._name); }
  set(key, value) {
    if (own.call(key, this._name)) key[this._name] = value;
    else Object.defineProperty(key, this._name, { value, writable: true, configurable: true, enumerable: false });
    return this;
  }
  delete(key) { return this.has(key) ? delete key[this._name] : false; }
}

// ---------------------------------------------------------------- promises
// The steps and queueing of the standard: a callback runs in its own microtask, and
// adopting another promise takes one more, so everything settles in a browser's order.

function settle(promise, state, value) {
  promise._state = state; promise._value = value;
  const waiting = promise._waiting;
  promise._waiting = null;
  for (let i = 0; i < waiting.length; i++) schedule(promise, waiting[i]);
}
function schedule(promise, reaction) {
  queueMicrotask(() => {
    const handler = promise._state === 1 ? reaction.done : reaction.failed;
    if (typeof handler !== "function") { if (promise._state === 1) reaction.resolve(promise._value); else reaction.reject(promise._value); return; }
    let result;
    try { result = handler(promise._value); } catch (error) { reaction.reject(error); return; }
    reaction.resolve(result);
  });
}
function resolvers(promise) {
  let called = false;
  const reject = reason => { if (called) return; called = true; settle(promise, 2, reason); };
  const resolve = value => {
    if (called) return;
    called = true;
    if (value === promise) { settle(promise, 2, new TypeError("A promise cannot resolve to itself")); return; }
    if (value === null || (typeof value !== "object" && typeof value !== "function")) { settle(promise, 1, value); return; }
    let then;
    try { then = value.then; } catch (error) { settle(promise, 2, error); return; }
    if (typeof then !== "function") { settle(promise, 1, value); return; }
    queueMicrotask(() => { const next = resolvers(promise); try { then.call(value, next.resolve, next.reject); } catch (error) { next.reject(error); } });
  };
  return { resolve, reject };
}
class BTPromise {
  constructor(executor) {
    this._state = 0; this._value = undefined; this._waiting = [];
    const { resolve, reject } = resolvers(this);
    try { executor(resolve, reject); } catch (error) { reject(error); }
  }
  then(done, failed) {
    let reaction;
    const next = new BTPromise((resolve, reject) => { reaction = { done, failed, resolve, reject }; });
    if (this._state) schedule(this, reaction); else this._waiting.push(reaction);
    return next;
  }
  catch(failed) { return this.then(undefined, failed); }
  finally(action) { return this.then(value => BTPromise.resolve(action()).then(() => value), reason => BTPromise.resolve(action()).then(() => { throw reason; })); }
}
BTPromise.resolve = value => (value instanceof BTPromise ? value : new BTPromise(resolve => resolve(value)));
BTPromise.reject = reason => new BTPromise((resolve, reject) => reject(reason));

export { BTMap as Map, BTSet as Set, BTWeakMap as WeakMap, BTPromise as Promise };

// Compiled loops, spreads and async functions call these by name (see lowering.js).
BT_toList = toList;
BT_spread = spread;
BT_Promise = BTPromise;
