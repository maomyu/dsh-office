window.__ModuleLoader__.load({id:"dsh-office",factory(require){var module={exports:{}};var exports=module.exports;
var __create = Object.create;
var __defProp = Object.defineProperty;
var __getOwnPropDesc = Object.getOwnPropertyDescriptor;
var __getOwnPropNames = Object.getOwnPropertyNames;
var __getProtoOf = Object.getPrototypeOf;
var __hasOwnProp = Object.prototype.hasOwnProperty;
var __export = (target, all) => {
  for (var name in all)
    __defProp(target, name, { get: all[name], enumerable: true });
};
var __copyProps = (to, from, except, desc) => {
  if (from && typeof from === "object" || typeof from === "function") {
    for (let key of __getOwnPropNames(from))
      if (!__hasOwnProp.call(to, key) && key !== except)
        __defProp(to, key, { get: () => from[key], enumerable: !(desc = __getOwnPropDesc(from, key)) || desc.enumerable });
  }
  return to;
};
var __toESM = (mod, isNodeMode, target) => (target = mod != null ? __create(__getProtoOf(mod)) : {}, __copyProps(
  // If the importer is in node compatibility mode or this is not an ESM
  // file that has been converted to a CommonJS file using a Babel-
  // compatible transform (i.e. "__esModule" has not been set), then set
  // "default" to the CommonJS "module.exports" for node compatibility.
  isNodeMode || !mod || !mod.__esModule ? __defProp(target, "default", { value: mod, enumerable: true }) : target,
  mod
));
var __toCommonJS = (mod) => __copyProps(__defProp({}, "__esModule", { value: true }), mod);

// src/client/index.jsx
var index_exports = {};
__export(index_exports, {
  apply: () => apply,
  inject: () => inject
});
module.exports = __toCommonJS(index_exports);
var import_react = __toESM(require("react"), 1);

// src/refs.js
var MAX_ROW = 1048576;
var MAX_COL = 16384;
function colNum(col) {
  return [...col.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
}
function colName(n) {
  let s = "";
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s;
  return s;
}
function refAt(row, col) {
  return colName(col) + row;
}
function parseRef(input) {
  const match = /^(\$?)([A-Z]{1,3})(\$?)([1-9]\d{0,6})$/iu.exec(String(input));
  if (!match) throw Object.assign(new Error(`\u65E0\u6548\u7684\u5355\u5143\u683C\u5730\u5740\uFF1A${input}`), { code: "bad-ref" });
  const col = colNum(match[2]);
  const row = Number(match[4]);
  if (row > MAX_ROW || col > MAX_COL) throw Object.assign(new Error(`\u5355\u5143\u683C\u5730\u5740\u8D85\u51FA Excel \u8303\u56F4\uFF1A${input}`), { code: "bad-ref" });
  return { row, col, ref: refAt(row, col), absCol: Boolean(match[1]), absRow: Boolean(match[3]) };
}
function parseRange(input) {
  const parts = String(input).split(":");
  if (parts.length > 2) throw Object.assign(new Error("\u9009\u533A\u683C\u5F0F\u5E94\u4E3A A1 \u6216 A1:D20"), { code: "bad-ref" });
  const a = parseRef(parts[0]);
  const b = parseRef(parts[1] || parts[0]);
  return { top: Math.min(a.row, b.row), bottom: Math.max(a.row, b.row), left: Math.min(a.col, b.col), right: Math.max(a.col, b.col) };
}
function rangeRefs(input, limit = 1e4) {
  const r = typeof input === "string" ? parseRange(input) : input;
  if ((r.bottom - r.top + 1) * (r.right - r.left + 1) > limit) throw Object.assign(new Error(`\u4E00\u6B21\u6700\u591A\u5904\u7406 ${limit} \u4E2A\u5355\u5143\u683C`), { code: "too-large" });
  const out = [];
  for (let row = r.top; row <= r.bottom; row++) for (let col = r.left; col <= r.right; col++) out.push(refAt(row, col));
  return out;
}
function shiftFormula(formula, dr, dc) {
  return String(formula).split(/("(?:[^"]|"")*")/u).map((part, i) => i % 2 ? part : part.replace(/(^|[^\p{L}\p{N}_.\\])((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?[A-Z]{1,3}\$?[1-9]\d*)(?![\p{L}\p{N}_.\\]|\s*\()/giu, (all, prefix, sheet = "", raw) => {
    let at;
    try {
      at = parseRef(raw);
    } catch {
      return all;
    }
    const row = at.row + (at.absRow ? 0 : dr);
    const col = at.col + (at.absCol ? 0 : dc);
    if (row < 1 || row > MAX_ROW || col < 1 || col > MAX_COL) return prefix + "#REF!";
    return prefix + sheet + (at.absCol ? "$" : "") + colName(col) + (at.absRow ? "$" : "") + row;
  })).join("");
}

// src/client/clipboard.js
function parseTSV(text) {
  const rows = [[]];
  let field = "";
  let quoted = false;
  let start = true;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (quoted) {
      if (c === '"' && text[i + 1] === '"') {
        field += '"';
        i++;
      } else if (c === '"') quoted = false;
      else field += c;
      continue;
    }
    if (c === '"' && start) {
      quoted = true;
      start = false;
      continue;
    }
    if (c === "	") {
      rows.at(-1).push(field);
      field = "";
      start = true;
      continue;
    }
    if (c === "\n" || c === "\r") {
      if (c === "\r" && text[i + 1] === "\n") i++;
      rows.at(-1).push(field);
      rows.push([]);
      field = "";
      start = true;
      continue;
    }
    field += c;
    start = false;
  }
  rows.at(-1).push(field);
  if (rows.length > 1 && rows.at(-1).length === 1 && rows.at(-1)[0] === "") rows.pop();
  return rows;
}
function copyRange(cells, range) {
  const r = parseRange(range);
  rangeRefs(r);
  const quote = (v) => /[\t\n\r"]/u.test(v) ? '"' + v.replaceAll('"', '""') + '"' : v;
  const matrix = [];
  for (let row = r.top; row <= r.bottom; row++) {
    const line = [];
    for (let col = r.left; col <= r.right; col++) line.push(cells[refAt(row, col)]?.input || "");
    matrix.push(line);
  }
  return { text: matrix.map((row) => row.map(quote).join("	")).join("\n"), range, matrix };
}
function pasteEdits(text, at, copied) {
  const start = parseRef(at);
  const rows = parseTSV(text);
  const width = Math.max(...rows.map((r) => r.length));
  if (rows.length * width > 1e4) throw new Error("\u4E00\u6B21\u7C98\u8D34\u6700\u591A 10000 \u4E2A\u5355\u5143\u683C");
  if (start.row + rows.length - 1 > MAX_ROW || start.col + width - 1 > MAX_COL) throw new Error("\u7C98\u8D34\u5185\u5BB9\u8D85\u51FA\u5DE5\u4F5C\u8868\u8FB9\u754C");
  const source = copied?.text === text ? parseRange(copied.range) : null;
  const edits = [];
  rows.forEach((row, r) => {
    for (let c = 0; c < width; c++) {
      let value = row[c] ?? "";
      if (source && value.startsWith("=")) value = shiftFormula(value, start.row - source.top, start.col - source.left);
      edits.push({ ref: refAt(start.row + r, start.col + c), value });
    }
  });
  return edits;
}

// src/client/style.css
var style_default = "[data-office]{position:absolute;inset:0;display:flex;flex-direction:column;min-width:0;min-height:0;background:var(--dsw-alias-bg-base,#fff);color:var(--dsw-alias-label-primary,#222);font:12px var(--dsw-font-sans,system-ui,sans-serif);--of-border:var(--dsw-alias-border-l1,rgba(127,127,127,.22));--of-accent:var(--dsw-alias-state-business-primary,#4d6bfe);--of-muted:var(--dsw-alias-label-tertiary,#888);--of-layer:var(--dsw-alias-bg-layer-1,#f4f4f5);--of-bg:var(--dsw-alias-bg-base,#fff)}\n[data-office] *{box-sizing:border-box}[data-office] button,[data-office] select,[data-office] input{font:inherit;color:inherit}[data-office] button,[data-office] select{border:1px solid var(--of-border);background:var(--of-bg);border-radius:5px;min-height:27px;padding:3px 8px;cursor:pointer}[data-office] button:hover:not(:disabled){background:var(--of-layer)}[data-office] button:disabled,[data-office] select:disabled{opacity:.4;cursor:default}[data-office] button[aria-pressed=true]{color:var(--of-accent);border-color:var(--of-accent)}[data-office] :focus-visible{outline:2px solid var(--of-accent);outline-offset:-1px}\n.of-toolbar{display:flex;flex-wrap:wrap;align-items:center;gap:5px;padding:7px 8px;border-bottom:1px solid var(--of-border);flex:none}.of-toolbar button{min-width:27px}.of-sep{width:1px;height:20px;background:var(--of-border);margin:0 3px}.of-toolbar select{max-width:100px}.of-save{margin-left:auto}.of-color{display:flex;align-items:center;gap:4px;color:var(--of-muted);font-size:11px}.of-color input{width:23px;height:24px;padding:2px;border:1px solid var(--of-border);border-radius:4px;background:transparent;cursor:pointer}\n.of-formula{display:flex;gap:8px;align-items:center;padding:6px 8px;border-bottom:1px solid var(--of-border);flex:none}.of-formula input{height:27px;border:1px solid var(--of-border);border-radius:4px;background:transparent;padding:3px 7px;min-width:0;flex:1;font-family:var(--dsw-font-mono,ui-monospace,monospace)}.of-formula input.of-address{flex:none;width:86px;text-align:center}.of-fx{font-style:italic;color:var(--of-muted);font-size:16px}\n.of-grid{flex:1;min-height:0;overflow:auto;outline:0;overscroll-behavior:contain}.of-canvas{position:relative;user-select:none}.of-cell{position:absolute;display:block;overflow:hidden;text-overflow:ellipsis;border-right:1px solid var(--of-border);border-bottom:1px solid var(--of-border);padding:4px 7px;cursor:cell;line-height:20px;font-variant-numeric:tabular-nums}.of-cell[data-selected=true]{box-shadow:inset 0 0 0 999px color-mix(in srgb,var(--of-accent) 10%,transparent)}.of-cell[data-active=true]{outline:2px solid var(--of-accent);outline-offset:-2px;z-index:1}.of-cell[data-issue=true]:after{content:'';position:absolute;right:0;top:0;border:4px solid transparent;border-top-color:#d99722;border-right-color:#d99722}.of-cell input{position:absolute;inset:0;width:100%;height:100%;border:0;outline:2px solid var(--of-accent);outline-offset:-2px;background:var(--of-bg);padding:4px 7px;text-align:inherit;z-index:2}.of-cell[data-flash=true]{animation:of-flash 1.8s ease-out}.of-rowhead{position:absolute;width:44px;border-right:1px solid var(--of-border);border-bottom:1px solid var(--of-border);background:var(--of-layer);z-index:3;display:grid;place-items:center;color:var(--of-muted);font-size:11px}.of-colheads{position:absolute;height:28px;z-index:4;pointer-events:none}.of-colheads div,.of-colheads span{position:absolute;height:28px;display:grid;place-items:center;border-right:1px solid var(--of-border);border-bottom:1px solid var(--of-border);background:var(--of-layer);color:var(--of-muted);font-size:11px}.of-colheads span{width:44px;z-index:5}\n.of-sheets{flex:none;display:flex;gap:3px;overflow-x:auto;border-top:1px solid var(--of-border);padding:5px 8px;background:var(--of-layer)}.of-sheets button{white-space:nowrap;background:transparent!important;border-color:transparent!important;color:var(--of-muted)}.of-sheets button[aria-selected=true]{color:var(--of-accent);border-bottom:2px solid var(--of-accent)!important;border-radius:0;font-weight:600}.of-status{display:flex;justify-content:space-between;gap:10px;flex:none;min-height:27px;padding:5px 9px;color:var(--of-muted);font-size:11px;border-top:1px solid var(--of-border)}.of-status span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.of-status span[data-busy=true]{color:var(--of-accent)}.of-error,.of-warning{padding:7px 10px;border-bottom:1px solid var(--of-border);font-size:12px;line-height:1.6;flex:none}.of-error{color:var(--dsw-alias-state-error-primary,#c84444)}.of-error button{margin-left:8px}.of-warning{color:var(--dsw-alias-state-warning-primary,#b47d16)}.of-warning button{border:0;background:transparent;padding:0;min-height:0;text-align:left}.of-warning p{max-height:130px;overflow:auto;margin:5px 0}.of-note{margin:auto;max-width:380px;padding:24px;text-align:center;line-height:1.8;color:var(--of-muted,#888)}.of-note button{display:block;margin:12px auto}\n@keyframes of-flash{from{box-shadow:inset 0 0 0 999px color-mix(in srgb,var(--of-accent) 25%,transparent)}to{box-shadow:none}}\n@media(max-width:520px){.of-toolbar{gap:4px}.of-toolbar select{max-width:85px}.of-color{font-size:0}.of-status{font-size:10px}}@media(prefers-reduced-motion:reduce){[data-office] *{animation:none!important;scroll-behavior:auto!important}}\n";

// src/client/index.jsx
var inject = ["slots", "sidebarRightTabs"];
var ID = "dsh-office/sheet";
var API = "api/office";
async function call(path, body) {
  const response = await fetch(new URL(API + "/" + path, document.baseURI), { credentials: "same-origin", cache: "no-store", ...body ? { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) } : {} });
  const json = await response.json();
  if (!json.ok) throw Object.assign(new Error(json.error || "\u8BF7\u6C42\u5931\u8D25"), { code: json.code });
  return json.value;
}
function offsets(count, sizes, hidden, normal) {
  const out = [0];
  const excluded = new Set(hidden);
  for (let i = 1; i <= count; i++) out.push(out.at(-1) + (excluded.has(i) ? 0 : sizes[i] || normal));
  return out;
}
function indexAt(list, n) {
  let lo = 0, hi = list.length - 1;
  while (lo < hi) {
    const mid = Math.floor((lo + hi) / 2);
    if (list[mid] < n) lo = mid + 1;
    else hi = mid;
  }
  return Math.max(1, lo);
}
var rangeOf = (a, b) => {
  const x = parseRef(a), y = parseRef(b);
  return refAt(Math.min(x.row, y.row), Math.min(x.col, y.col)) + ":" + refAt(Math.max(x.row, y.row), Math.max(x.col, y.col));
};
function SheetTab(props) {
  const address = props.useTabInfo().tab.navigation.address;
  const meta = props.useResource(address);
  const direct = /^dsh-resource:\/\/file\/absolute\/(.*)$/u.exec(address || "");
  const path = meta.value?.absolutePath || (direct ? "/" + direct[1].split("/").map(decodeURIComponent).join("/") : void 0);
  const [data, setData] = (0, import_react.useState)(null), [sheet, setSheet] = (0, import_react.useState)(void 0), [status, setStatus] = (0, import_react.useState)("\u6B63\u5728\u6253\u5F00\u2026"), [error, setError] = (0, import_react.useState)("");
  const [selection, setSelection] = (0, import_react.useState)({ anchor: "A1", focus: "A1" }), [edit, setEdit] = (0, import_react.useState)(null), [busy, setBusy] = (0, import_react.useState)(false), [flash, setFlash] = (0, import_react.useState)({}), [warningOpen, setWarningOpen] = (0, import_react.useState)(false);
  const [scroll, setScroll] = (0, import_react.useState)({ top: 0, left: 0, width: 800, height: 500 }), [jump, setJump] = (0, import_react.useState)("A1");
  const shown = (0, import_react.useRef)(null), grid = (0, import_react.useRef)(null), dragging = (0, import_react.useRef)(false), editing = (0, import_react.useRef)(null), pending = (0, import_react.useRef)(false), copied = (0, import_react.useRef)(null), polling = (0, import_react.useRef)(null), currentKey = (0, import_react.useRef)("");
  const loadKey = JSON.stringify([path, sheet]);
  currentKey.current = loadKey;
  const range = rangeOf(selection.anchor, selection.focus), active = selection.anchor;
  const accept = (0, import_react.useCallback)((next) => {
    shown.current = next;
    setData(next);
  }, []);
  const load = (0, import_react.useCallback)(async (poll = false) => {
    if (!path || pending.current || polling.current === loadKey) return;
    polling.current = loadKey;
    const versionBefore = shown.current?.version;
    try {
      const q = new URLSearchParams({ path });
      if (sheet) q.set("sheet", sheet);
      if (poll && shown.current && (!sheet || shown.current.name === sheet)) q.set("version", shown.current.version);
      const next = await call("sheet?" + q);
      if (next.unchanged || currentKey.current !== loadKey || pending.current || poll && shown.current?.version !== versionBefore) return;
      if (poll && shown.current && shown.current.name === next.name) {
        const changed = {};
        for (const r of /* @__PURE__ */ new Set([...Object.keys(shown.current.cells), ...Object.keys(next.cells)])) if (shown.current.cells[r]?.input !== next.cells[r]?.input || shown.current.cells[r]?.value !== next.cells[r]?.value) changed[r] = true;
        setFlash(changed);
        setTimeout(() => setFlash({}), 1800);
        setStatus("\u5DF2\u540C\u6B65\u5916\u90E8\u4FEE\u6539");
        if (editing.current) setError("\u6587\u4EF6\u5DF2\u88AB\u5916\u90E8\u4FEE\u6539\u3002\u5F53\u524D\u8F93\u5165\u4FDD\u7559\uFF0C\u4FDD\u5B58\u65F6\u4F1A\u68C0\u67E5\u7248\u672C\u3002");
      } else setStatus("\u5DF2\u540C\u6B65 \xB7 \u7F16\u8F91\u540E\u81EA\u52A8\u4FDD\u5B58");
      accept(next);
      if (!editing.current) setError("");
    } catch (e) {
      if (currentKey.current === loadKey) setError(e.message);
    } finally {
      if (polling.current === loadKey) polling.current = null;
    }
  }, [path, sheet, accept, loadKey]);
  (0, import_react.useEffect)(() => {
    shown.current = null;
    setData(null);
    setSelection({ anchor: "A1", focus: "A1" });
    load();
  }, [load]);
  (0, import_react.useEffect)(() => {
    const timer = setInterval(() => {
      if (!document.hidden && grid.current?.getClientRects().length) load(true);
    }, 1500);
    return () => clearInterval(timer);
  }, [load]);
  (0, import_react.useEffect)(() => {
    if (meta.value?.version) load(true);
  }, [meta.value?.version, load]);
  (0, import_react.useEffect)(() => {
    const stop = () => {
      dragging.current = false;
    };
    window.addEventListener("mouseup", stop);
    return () => window.removeEventListener("mouseup", stop);
  }, []);
  (0, import_react.useEffect)(() => {
    const timer = setTimeout(() => {
      if (path && data) call("command", { op: "select", path, sheet: data.name, range }).catch(() => {
      });
    }, 180);
    return () => clearTimeout(timer);
  }, [path, data?.name, range]);
  (0, import_react.useEffect)(() => {
    const el = grid.current;
    if (!el) return;
    const ro = new ResizeObserver(() => setScroll((s) => ({ ...s, width: el.clientWidth, height: el.clientHeight })));
    ro.observe(el);
    return () => ro.disconnect();
  }, [Boolean(data)]);
  (0, import_react.useEffect)(() => {
    const warn = (e) => {
      if (editing.current || pending.current) {
        e.preventDefault();
        e.returnValue = "";
      }
    };
    window.addEventListener("beforeunload", warn);
    return () => window.removeEventListener("beforeunload", warn);
  }, []);
  const save = (0, import_react.useCallback)(async (edits, op = "edit", version) => {
    if (pending.current || !shown.current) return false;
    pending.current = true;
    setBusy(true);
    setError("");
    setStatus("\u6B63\u5728\u4FDD\u5B58\u2026");
    try {
      const next = await call("command", { op, path, sheet: shown.current.name, edits, version: version || shown.current.version });
      accept(next);
      setStatus(op === "undo" ? "\u5DF2\u64A4\u9500\u5E76\u4FDD\u5B58" : op === "redo" ? "\u5DF2\u91CD\u505A\u5E76\u4FDD\u5B58" : "\u5DF2\u4FDD\u5B58");
      return true;
    } catch (e) {
      setError(e.message);
      setStatus("\u4FDD\u5B58\u672A\u5B8C\u6210");
      return false;
    } finally {
      pending.current = false;
      setBusy(false);
    }
  }, [path, accept]);
  function begin(ref, value, place = "cell") {
    if (busy || data?.protected) return;
    const next = { ref, value: value ?? shown.current?.cells[ref]?.input ?? "", original: shown.current?.cells[ref]?.input ?? "", version: shown.current?.version, place };
    editing.current = next;
    setEdit(next);
  }
  function input(value) {
    const next = { ...editing.current, value };
    editing.current = next;
    setEdit(next);
  }
  function cancel() {
    editing.current = null;
    setEdit(null);
    grid.current?.focus();
  }
  async function finish() {
    const current = editing.current;
    if (!current) return true;
    editing.current = null;
    setEdit(null);
    if (current.value === current.original) return true;
    const ok = await save([{ ref: current.ref, value: current.value }], "edit", current.version);
    if (!ok) {
      editing.current = current;
      setEdit(current);
    }
    return ok;
  }
  function select(ref, extend = false) {
    if (pending.current) return;
    setSelection((s) => ({ anchor: extend ? s.anchor : ref, focus: ref }));
    setJump(ref);
    grid.current?.focus();
  }
  function move(dr, dc, extend = false) {
    const p = parseRef(selection.focus);
    const ref = refAt(Math.max(1, Math.min(MAX_ROW, p.row + dr)), Math.max(1, Math.min(MAX_COL, p.col + dc)));
    select(ref, extend);
    const a = parseRef(ref), el = grid.current;
    if (el && layout) {
      const x = layout.x[a.col - 1], y = layout.y[a.row - 1];
      if (y < el.scrollTop) el.scrollTop = y;
      if (y + 56 > el.scrollTop + el.clientHeight) el.scrollTop = y + 56 - el.clientHeight;
      if (x < el.scrollLeft) el.scrollLeft = x;
      if (x + (layout.x[a.col] - x) + 44 > el.scrollLeft + el.clientWidth) el.scrollLeft = layout.x[a.col] + 44 - el.clientWidth;
    }
  }
  async function format(style2) {
    try {
      await save(rangeRefs(range).map((ref) => ({ ref, style: style2 })));
    } catch (e) {
      setError(e.message);
    }
  }
  function editKey(e) {
    if (e.nativeEvent.isComposing) return;
    e.stopPropagation();
    if (e.key === "Escape") {
      e.preventDefault();
      cancel();
    } else if (e.key === "Enter" || e.key === "Tab") {
      e.preventDefault();
      finish().then((ok) => {
        if (ok) {
          move(e.key === "Enter" ? e.shiftKey ? -1 : 1 : 0, e.key === "Tab" ? e.shiftKey ? -1 : 1 : 0);
          grid.current?.focus();
        }
      });
    }
  }
  function key(e) {
    if (editing.current) return;
    const mod = e.metaKey || e.ctrlKey;
    if (mod && e.key.toLowerCase() === "s") {
      e.preventDefault();
      finish();
      return;
    }
    if (mod && e.key.toLowerCase() === "z") {
      e.preventDefault();
      save(void 0, e.shiftKey ? "redo" : "undo");
      return;
    }
    if (mod && e.key.toLowerCase() === "y") {
      e.preventDefault();
      save(void 0, "redo");
      return;
    }
    const dirs = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1], Tab: [0, e.shiftKey ? -1 : 1] };
    if (dirs[e.key]) {
      e.preventDefault();
      move(...dirs[e.key], e.shiftKey && e.key !== "Tab");
    } else if (e.key === "Enter" || e.key === "F2") {
      e.preventDefault();
      begin(active);
    } else if (e.key === "Delete" || e.key === "Backspace") {
      e.preventDefault();
      try {
        save(rangeRefs(range).map((ref) => ({ ref, value: "" })));
      } catch (err) {
        setError(err.message);
      }
    } else if (e.key.length === 1 && !mod && !e.altKey) {
      e.preventDefault();
      begin(active, e.key);
    }
  }
  const layout = (0, import_react.useMemo)(() => {
    if (!data) return null;
    const sel = parseRef(selection.focus);
    const rows = Math.min(MAX_ROW, Math.max(100, data.rows + 30, sel.row + 20)), cols = Math.min(MAX_COL, Math.max(16, data.cols + 4, sel.col + 2));
    return { rows, cols, x: offsets(cols, data.columnWidths, data.hiddenColumns, 96), y: offsets(rows, data.rowHeights, data.hiddenRows, 28) };
  }, [data, selection.focus]);
  (0, import_react.useEffect)(() => {
    const el = grid.current;
    if (!el || !layout) return;
    const p = parseRef(selection.focus), x = layout.x[p.col - 1], y = layout.y[p.row - 1];
    if (y < el.scrollTop) el.scrollTop = y;
    else if (layout.y[p.row] + 28 > el.scrollTop + el.clientHeight) el.scrollTop = layout.y[p.row] + 28 - el.clientHeight;
    if (x < el.scrollLeft) el.scrollLeft = x;
    else if (layout.x[p.col] + 44 > el.scrollLeft + el.clientWidth) el.scrollLeft = layout.x[p.col] + 44 - el.clientWidth;
  }, [selection.focus, layout]);
  const visible = (0, import_react.useMemo)(() => {
    if (!layout) return [];
    const r1 = Math.max(1, indexAt(layout.y, scroll.top) - 3), r2 = Math.min(layout.rows, indexAt(layout.y, scroll.top + scroll.height) + 3), c1 = Math.max(1, indexAt(layout.x, scroll.left) - 2), c2 = Math.min(layout.cols, indexAt(layout.x, scroll.left + scroll.width) + 2);
    const merged = (data.merges || []).map(parseRange);
    const refs = /* @__PURE__ */ new Set();
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (layout.y[r] > layout.y[r - 1] && layout.x[c] > layout.x[c - 1]) refs.add(refAt(r, c));
    for (const m of merged) if (m.top <= r2 && m.bottom >= r1 && m.left <= c2 && m.right >= c1) refs.add(refAt(m.top, m.left));
    return [...refs].flatMap((ref) => {
      const p = parseRef(ref);
      const m = merged.find((m2) => p.row >= m2.top && p.row <= m2.bottom && p.col >= m2.left && p.col <= m2.right);
      if (m && (p.row !== m.top || p.col !== m.left)) return [];
      return [{ ref, ...p, bottom: m?.bottom || p.row, right: m?.right || p.col }];
    });
  }, [layout, scroll, data?.merges]);
  const bounds = parseRange(range), cell = data?.cells[active], style = data?.styles[cell?.style || 0] || {};
  const selectionValues = (0, import_react.useMemo)(() => {
    if (!data) return [];
    try {
      return rangeRefs(range).map((r) => data.cells[r]?.value).filter((v) => typeof v === "number");
    } catch {
      return [];
    }
  }, [data, range]);
  if (!path) return /* @__PURE__ */ import_react.default.createElement("div", { className: "of-note" }, "\u6B63\u5728\u5B9A\u4F4D\u6587\u4EF6\u2026", /* @__PURE__ */ import_react.default.createElement("p", null, "\u8BF7\u4ECE\u4F1A\u8BDD\u4E2D\u7684 .xlsx \u6587\u4EF6\u94FE\u63A5\u6253\u5F00\u8868\u683C\u3002"));
  if (!data) return /* @__PURE__ */ import_react.default.createElement("div", { "data-office": "" }, /* @__PURE__ */ import_react.default.createElement("div", { className: "of-note" }, error || status, error && /* @__PURE__ */ import_react.default.createElement("button", { onClick: () => load() }, "\u91CD\u65B0\u6253\u5F00")));
  return /* @__PURE__ */ import_react.default.createElement("section", { "data-office": "", "aria-label": "Office \u8868\u683C" }, /* @__PURE__ */ import_react.default.createElement("div", { className: "of-toolbar", role: "toolbar", "aria-label": "\u8868\u683C\u5DE5\u5177" }, /* @__PURE__ */ import_react.default.createElement("button", { disabled: !data.canUndo || busy || !!edit, onClick: () => save(void 0, "undo"), title: "\u64A4\u9500 Ctrl/\u2318 Z", "aria-label": "\u64A4\u9500" }, "\u21B6"), /* @__PURE__ */ import_react.default.createElement("button", { disabled: !data.canRedo || busy || !!edit, onClick: () => save(void 0, "redo"), title: "\u91CD\u505A Ctrl/\u2318 Shift Z", "aria-label": "\u91CD\u505A" }, "\u21B7"), /* @__PURE__ */ import_react.default.createElement("span", { className: "of-sep" }), /* @__PURE__ */ import_react.default.createElement("button", { disabled: busy || !!edit || data.protected, "aria-pressed": !!style.bold, onClick: () => format({ bold: !style.bold }), title: "\u7C97\u4F53" }, /* @__PURE__ */ import_react.default.createElement("b", null, "B")), /* @__PURE__ */ import_react.default.createElement("button", { disabled: busy || !!edit || data.protected, "aria-pressed": !!style.italic, onClick: () => format({ italic: !style.italic }), title: "\u659C\u4F53" }, /* @__PURE__ */ import_react.default.createElement("i", null, "I")), /* @__PURE__ */ import_react.default.createElement("label", { className: "of-color", title: "\u586B\u5145\u989C\u8272" }, "\u5E95\u8272", /* @__PURE__ */ import_react.default.createElement("input", { type: "color", "aria-label": "\u586B\u5145\u989C\u8272", value: style.fill || "#ffffff", disabled: busy || !!edit || data.protected, onChange: (e) => format({ fill: e.target.value }) })), /* @__PURE__ */ import_react.default.createElement("label", { className: "of-color", title: "\u5B57\u4F53\u989C\u8272" }, "\u5B57\u8272", /* @__PURE__ */ import_react.default.createElement("input", { type: "color", "aria-label": "\u5B57\u4F53\u989C\u8272", value: style.color || "#333333", disabled: busy || !!edit || data.protected, onChange: (e) => format({ color: e.target.value }) })), /* @__PURE__ */ import_react.default.createElement("select", { "aria-label": "\u5BF9\u9F50", value: style.align || "general", disabled: busy || !!edit || data.protected, onChange: (e) => format({ align: e.target.value }) }, /* @__PURE__ */ import_react.default.createElement("option", { value: "general" }, "\u81EA\u52A8\u5BF9\u9F50"), /* @__PURE__ */ import_react.default.createElement("option", { value: "left" }, "\u5DE6\u5BF9\u9F50"), /* @__PURE__ */ import_react.default.createElement("option", { value: "center" }, "\u5C45\u4E2D"), /* @__PURE__ */ import_react.default.createElement("option", { value: "right" }, "\u53F3\u5BF9\u9F50")), /* @__PURE__ */ import_react.default.createElement("select", { "aria-label": "\u6570\u5B57\u683C\u5F0F", value: ["General", "0", "0.00", "0%", "0.00%", "#,##0.00"].includes(style.format) ? style.format : "custom", disabled: busy || !!edit || data.protected, onChange: (e) => format({ format: e.target.value }) }, /* @__PURE__ */ import_react.default.createElement("option", { value: "General" }, "\u5E38\u89C4"), /* @__PURE__ */ import_react.default.createElement("option", { value: "0" }, "\u6574\u6570"), /* @__PURE__ */ import_react.default.createElement("option", { value: "0.00" }, "\u4E24\u4F4D\u5C0F\u6570"), /* @__PURE__ */ import_react.default.createElement("option", { value: "0%" }, "\u767E\u5206\u6BD4"), /* @__PURE__ */ import_react.default.createElement("option", { value: "0.00%" }, "\u767E\u5206\u6BD4 .00"), /* @__PURE__ */ import_react.default.createElement("option", { value: "#,##0.00" }, "\u5343\u5206\u4F4D"), /* @__PURE__ */ import_react.default.createElement("option", { value: "custom", disabled: true }, "\u539F\u683C\u5F0F")), /* @__PURE__ */ import_react.default.createElement("button", { className: "of-save", disabled: busy, onMouseDown: (e) => e.preventDefault(), onClick: () => finish().then((ok) => {
    if (ok) setStatus("\u5DF2\u4FDD\u5B58");
  }) }, "\u4FDD\u5B58")), /* @__PURE__ */ import_react.default.createElement("div", { className: "of-formula" }, /* @__PURE__ */ import_react.default.createElement("input", { className: "of-address", "aria-label": "\u8DF3\u8F6C\u5355\u5143\u683C\u6216\u8303\u56F4", value: jump, onChange: (e) => setJump(e.target.value), onKeyDown: (e) => {
    if (e.key === "Enter") {
      try {
        const r = parseRange(jump);
        setSelection({ anchor: refAt(r.top, r.left), focus: refAt(r.bottom, r.right) });
        grid.current.scrollTop = layout.y[r.top - 1] || 0;
        grid.current.scrollLeft = layout.x[r.left - 1] || 0;
        grid.current.focus();
      } catch (err) {
        setError(err.message);
      }
    }
  } }), /* @__PURE__ */ import_react.default.createElement("span", { className: "of-fx" }, "\u0192x"), /* @__PURE__ */ import_react.default.createElement("input", { "aria-label": "\u516C\u5F0F\u4E0E\u5355\u5143\u683C\u5185\u5BB9", value: edit?.ref === active ? edit.value : cell?.input || "", disabled: busy || data.protected, onFocus: () => {
    if (!editing.current) begin(active, void 0, "bar");
  }, onChange: (e) => input(e.target.value), onBlur: () => {
    if (editing.current?.place === "bar") finish();
  }, onKeyDown: editKey })), error && /* @__PURE__ */ import_react.default.createElement("div", { className: "of-error", role: "alert" }, error, /* @__PURE__ */ import_react.default.createElement("button", { onMouseDown: (e) => e.preventDefault(), onClick: () => {
    cancel();
    setError("");
    load();
  } }, "\u653E\u5F03\u8F93\u5165\u5E76\u5237\u65B0")), data.protected && /* @__PURE__ */ import_react.default.createElement("div", { className: "of-warning" }, "\u5DE5\u4F5C\u8868\u53D7\u4FDD\u62A4\uFF0C\u5F53\u524D\u53EA\u8BFB\u3002"), data.warningCount > 0 && /* @__PURE__ */ import_react.default.createElement("div", { className: "of-warning" }, /* @__PURE__ */ import_react.default.createElement("button", { onClick: () => setWarningOpen(!warningOpen) }, data.warningCount, " \u5904\u516C\u5F0F\u6682\u4E0D\u80FD\u8BA1\u7B97 \xB7 \u4FDD\u7559\u539F\u7F13\u5B58 ", warningOpen ? "\u25B4" : "\u25BE"), warningOpen && /* @__PURE__ */ import_react.default.createElement("p", null, data.warnings.map((w) => w.ref + "\uFF1A" + w.message).join("\uFF1B"), "\u3002\u8BF7\u5728 Excel / WPS \u91CD\u7B97\u786E\u8BA4\u3002")), /* @__PURE__ */ import_react.default.createElement(
    "div",
    {
      className: "of-grid",
      tabIndex: 0,
      ref: grid,
      role: "grid",
      "aria-label": data.name,
      "aria-rowcount": layout.rows,
      "aria-colcount": layout.cols,
      onKeyDown: key,
      onScroll: (e) => setScroll({ top: e.currentTarget.scrollTop, left: e.currentTarget.scrollLeft, width: e.currentTarget.clientWidth, height: e.currentTarget.clientHeight }),
      onCopy: (e) => {
        if (editing.current) return;
        try {
          copied.current = copyRange(data.cells, range);
          e.clipboardData.setData("text/plain", copied.current.text);
          e.preventDefault();
          setStatus("\u5DF2\u590D\u5236 " + range);
        } catch (err) {
          setError(err.message);
        }
      },
      onPaste: (e) => {
        if (editing.current) return;
        e.preventDefault();
        try {
          save(pasteEdits(e.clipboardData.getData("text/plain"), active, copied.current));
        } catch (err) {
          setError(err.message);
        }
      }
    },
    /* @__PURE__ */ import_react.default.createElement("div", { className: "of-canvas", style: { width: layout.x.at(-1) + 44, height: layout.y.at(-1) + 28 } }, visible.map((p) => {
      const v = data.cells[p.ref], s = data.styles[v?.style || 0] || {};
      const selected = p.row >= bounds.top && p.row <= bounds.bottom && p.col >= bounds.left && p.col <= bounds.right;
      const isEditing = edit?.place === "cell" && edit.ref === p.ref;
      const border = Object.fromEntries(Object.entries(s.borders || {}).map(([side, color]) => ["border" + side[0].toUpperCase() + side.slice(1), `1px solid ${color}`]));
      return /* @__PURE__ */ import_react.default.createElement(
        "div",
        {
          key: p.ref,
          role: "gridcell",
          "aria-selected": selected,
          "aria-label": p.ref,
          "aria-rowindex": p.row,
          "aria-colindex": p.col,
          "data-ref": p.ref,
          "data-active": p.ref === active,
          "data-selected": selected,
          "data-flash": !!flash[p.ref],
          "data-issue": !!v?.issue,
          title: v?.issue?.message || v?.input,
          className: "of-cell",
          style: { left: 44 + layout.x[p.col - 1], top: 28 + layout.y[p.row - 1], width: layout.x[Math.min(p.right, layout.cols)] - layout.x[p.col - 1], height: layout.y[Math.min(p.bottom, layout.rows)] - layout.y[p.row - 1], fontWeight: s.bold ? 700 : 400, fontStyle: s.italic ? "italic" : "normal", fontSize: Math.min(28, s.fontSize || 11) * 4 / 3, color: s.colorAuto && !s.fill ? "var(--dsw-alias-label-primary,#222)" : s.color, backgroundColor: s.fill, textAlign: s.align === "general" || !s.align ? typeof v?.value === "number" ? "right" : "left" : s.align, whiteSpace: s.wrap ? "normal" : "nowrap", ...border },
          onMouseDown: (e) => {
            if (isEditing) return;
            e.preventDefault();
            if (editing.current) {
              finish().then((ok) => {
                if (ok) select(p.ref, e.shiftKey);
              });
              return;
            }
            dragging.current = true;
            select(p.ref, e.shiftKey);
          },
          onMouseEnter: () => {
            if (dragging.current && !editing.current) setSelection((s2) => ({ ...s2, focus: p.ref }));
          },
          onDoubleClick: () => begin(p.ref)
        },
        isEditing ? /* @__PURE__ */ import_react.default.createElement("input", { autoFocus: true, "aria-label": "\u7F16\u8F91 " + p.ref, value: edit.value, onChange: (e) => input(e.target.value), onBlur: () => {
          if (editing.current?.place === "cell") finish();
        }, onKeyDown: editKey }) : v?.display || ""
      );
    }), [...new Set(visible.map((p) => p.row))].map((r) => /* @__PURE__ */ import_react.default.createElement("div", { key: "r" + r, className: "of-rowhead", style: { left: scroll.left, top: 28 + layout.y[r - 1], height: layout.y[r] - layout.y[r - 1] } }, r)), /* @__PURE__ */ import_react.default.createElement("div", { className: "of-colheads", style: { top: scroll.top, width: layout.x.at(-1) + 44 } }, [...new Set(visible.map((p) => p.col))].map((c) => /* @__PURE__ */ import_react.default.createElement("div", { key: c, style: { left: 44 + layout.x[c - 1], width: layout.x[c] - layout.x[c - 1] } }, colName(c))), /* @__PURE__ */ import_react.default.createElement("span", { style: { left: scroll.left } }, "\u25A6")))
  ), /* @__PURE__ */ import_react.default.createElement("div", { className: "of-sheets", role: "tablist", "aria-label": "\u5DE5\u4F5C\u8868" }, data.sheets.map((s) => /* @__PURE__ */ import_react.default.createElement("button", { role: "tab", key: s, disabled: busy || !!edit, "aria-selected": s === data.name, onClick: () => setSheet(s) }, s))), /* @__PURE__ */ import_react.default.createElement("footer", { className: "of-status", "aria-live": "polite" }, /* @__PURE__ */ import_react.default.createElement("span", { "data-busy": busy }, error ? "\u4FDD\u5B58\u9700\u8981\u5904\u7406" : status), /* @__PURE__ */ import_react.default.createElement("span", null, selectionValues.length > 1 ? `${selectionValues.length} \u4E2A\u6570\u5B57 \xB7 \u5408\u8BA1 ${Number(selectionValues.reduce((a, b) => a + b, 0).toPrecision(12))}` : range.replace(/:([^:]+)$/u, (m, x) => x === active ? "" : m))));
}
function apply(ctx) {
  ctx.effect(() => {
    const style = document.createElement("style");
    style.textContent = style_default;
    document.head.appendChild(style);
    return () => style.remove();
  }, "office:styles");
  ctx.effect(() => ctx.sidebarRightTabs.register({ id: ID, kind: "office-sheet", patterns: ["*.xlsx"], priority: "extension", canOpen: (a) => String(a).startsWith("dsh-resource://file/"), title: (a) => decodeURIComponent(String(a).split("/").pop() || "\u8868\u683C"), keepMounted: true }), "office:tab");
  ctx.effect(() => ctx.slots.inject("sidebar.right.pane.tab", () => ctx.slots.register({ name: "sidebar.right.pane.tab", key: ID }, SheetTab)), "office:pane");
}
return module.exports;}});
