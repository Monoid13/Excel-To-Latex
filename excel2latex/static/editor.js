/* Excel to LaTeX: a spreadsheet whose cells are LaTeX, typeset with KaTeX as you type. */
'use strict';

const $ = (s) => document.querySelector(s);
const $$ = (s) => [...document.querySelectorAll(s)];
const grid = $('#grid'), wrap = $('#gridwrap'), src = $('#source'), catcher = $('#catcher');

const DEFAULT_OPTIONS = { header_rows: 1, booktabs: true, float_env: true, caption: true, standalone: false };
const KATEX = { throwOnError: true, output: 'html', strict: 'ignore', trust: false, maxExpand: 500 };
const PICTURE_SCALE = 2;      // pictures are drawn at twice their displayed size, for sharp zoom/printing
const PICTURES_PER_PASS = 150;

// The look of the exported pictures; also used, unchanged, to measure them in the page.
const ATLAS_CSS = `
.atlas { position: absolute; left: -30000px; top: 0; width: 1600px; font-size: 12px; line-height: 1.2;
         color: #000; font-family: KaTeX_Main, "Times New Roman", serif; }
.atlas-item { display: inline-block; vertical-align: top; padding: 1px 2px; margin: 0 8px 8px 0; white-space: nowrap; }
.atlas-item.al-c { text-align: center; } .atlas-item.al-r { text-align: right; }
.atlas-item .ln { display: block; }
.atlas-item .tex-error { color: #c62828; font-family: Consolas, monospace; font-size: 11px; }`;
document.head.insertAdjacentHTML('beforeend', `<style>${ATLAS_CSS}</style>`);

// --------------------------------------------------------------------------
// Workbook model
// --------------------------------------------------------------------------

let book = blankBook();
let sel = { r: 0, c: 0, r2: 0, c2: 0 };   // anchor (r, c) and the other corner (r2, c2)
let editing = null;                        // { r, c, old } while a cell is being edited
let dims = { rows: 0, cols: 0 };
let maps = { anchors: new Map(), covered: new Map() };
const undoStack = [], redoStack = [];

function blankSheet(name) { return { name, cells: [], merges: [], aligns: [], widths: [] }; }
function blankBook() { return { name: 'workbook', sheets: [blankSheet('Sheet1')], active: 0, options: { ...DEFAULT_OPTIONS } }; }
const sheet = () => book.sheets[book.active];
const key = (r, c) => r + ',' + c;

function get(s, r, c) { return (s.cells[r] && s.cells[r][c]) || ''; }
function put(s, r, c, v) {
  while (s.cells.length <= r) s.cells.push([]);
  const row = s.cells[r];
  while (row.length <= c) row.push('');
  row[c] = v;
}
function usedSize(s) {
  let rows = 0, cols = 0;
  s.cells.forEach((row, r) => row.forEach((v, c) => { if (v) { rows = Math.max(rows, r + 1); cols = Math.max(cols, c + 1); } }));
  for (const [r, c, nr, nc] of s.merges) { rows = Math.max(rows, r + nr); cols = Math.max(cols, c + nc); }
  return { rows, cols };
}
function colName(c) { let s = ''; c += 1; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }

function buildMaps(s) {
  const anchors = new Map(), covered = new Map();
  for (const [r, c, nr, nc] of s.merges) {
    if (nr < 1 || nc < 1 || (nr === 1 && nc === 1)) continue;
    anchors.set(key(r, c), [nr, nc]);
    for (let i = r; i < r + nr; i++) for (let j = c; j < c + nc; j++) if (i !== r || j !== c) covered.set(key(i, j), [r, c]);
  }
  return { anchors, covered };
}

// Numbers (as the converter writes them) are right-aligned, like in Excel.
const NUMERIC = /^[-+−]?(\\\$)?\d[\d,]*(\.\d+)?(\\%)?$|^\$[^$]*\\times 10\^\{[^}]*\}\$$/;
function firstUsedRow(s) { for (let r = 0; r < s.cells.length; r++) if ((s.cells[r] || []).some((v) => v && v.trim())) return r; return 0; }
function columnAligns(s, ncols) {
  const header = Math.max(0, book.options.header_rows | 0);
  const out = [];
  for (let c = 0; c < ncols; c++) {
    if (s.aligns[c]) { out.push(s.aligns[c]); continue; }
    let n = 0, numeric = 0;
    for (let r = Math.min(header, s.cells.length); r < s.cells.length; r++) {
      const v = get(s, r, c).trim();
      if (v) { n++; if (NUMERIC.test(v)) numeric++; }
    }
    out.push(n && numeric * 2 > n ? 'r' : 'l');
  }
  return out;
}

// --------------------------------------------------------------------------
// Typesetting a cell
// --------------------------------------------------------------------------

const esc = (t) => t.replace(/[&<>"]/g, (m) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[m]));

function matchBrace(s, i) {          // index of the brace closing the one at s[i], or -1
  let depth = 0;
  for (; i < s.length; i++) {
    const ch = s[i];
    if (ch === '\\') { i++; continue; }
    if (ch === '{') depth++;
    else if (ch === '}' && --depth === 0) return i;
  }
  return -1;
}
function splitTop(s) {               // split on \\ outside braces
  const out = []; let depth = 0, start = 0;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (ch === '\\') { if (depth === 0 && s[i + 1] === '\\') { out.push(s.slice(start, i)); start = i + 2; } i++; continue; }
    if (ch === '{') depth++; else if (ch === '}') depth--;
  }
  out.push(s.slice(start));
  return out.map((l) => l.trim());
}
// The lines of a cell: a line break typed in the cell, or a \makecell{a \\ b} around it.
function cellLines(text) {
  const t = text.replace(/\r\n?/g, '\n').trim();
  const m = /^\\makecell\s*(\[[^\]]*\])?\s*\{/.exec(t);
  if (m) {
    const open = m[0].length - 1, close = matchBrace(t, open);
    if (close === t.length - 1) return splitTop(t.slice(open + 1, close));
  }
  return t.split('\n').map((l) => l.trim());
}

const typesetCache = new Map();
function typeset(text) {
  let hit = typesetCache.get(text);
  if (hit) return hit;
  let error = null;
  const html = cellLines(text).map((line) => {
    if (!line) return '<span class="ln">&nbsp;</span>';
    try {
      return '<span class="ln">' + katex.renderToString('\\text{' + line + '}', KATEX) + '</span>';
    } catch (e) {
      let msg = String((e && e.message) || e).replace(/^KaTeX parse error: /, '');
      if (/(^|[^\\])%/.test(line)) msg += ' (a % starts a comment in LaTeX: write \\% for a percent sign)';
      else if (/(^|[^\\])[&#_^]/.test(line.replace(/\$[^$]*\$/g, ''))) msg += ' (outside math, & # _ ^ need a backslash: \\& \\# \\_)';
      error = error || msg;
      return `<span class="ln tex-error" title="${esc(msg)}">${esc(line)}</span>`;
    }
  }).join('');
  hit = { html, error };
  if (typesetCache.size > 20000) typesetCache.clear();
  typesetCache.set(text, hit);
  return hit;
}

// --------------------------------------------------------------------------
// Drawing the grid
// --------------------------------------------------------------------------

let aligns = [];
function render() {
  const s = sheet();
  maps = buildMaps(s);
  const used = usedSize(s);
  dims = { rows: Math.max(used.rows + 25, 40, sel.r2 + 10, sel.r + 10), cols: Math.max(used.cols + 6, 12, sel.c2 + 4, sel.c + 4) };
  aligns = columnAligns(s, dims.cols);
  const hdrEnd = book.options.header_rows > 0 ? firstUsedRow(s) + book.options.header_rows - 1 : -1;
  const parts = ['<thead><tr><th class="corner" title="Select all"></th>'];
  for (let c = 0; c < dims.cols; c++) {
    const w = s.widths[c];
    const style = w ? ` style="width:${w}px;min-width:${w}px"` : '';
    parts.push(`<th data-c="${c}"${style}>${colName(c)}<span class="rz" data-c="${c}"></span></th>`);
  }
  parts.push('</tr></thead><tbody>');
  for (let r = 0; r < dims.rows; r++) {
    parts.push(`<tr${r === hdrEnd ? ' class="hdr-end"' : ''}><th data-r="${r}">${r + 1}</th>`);
    for (let c = 0; c < dims.cols; c++) {
      const k = key(r, c);
      if (maps.covered.has(k)) continue;
      parts.push(cellHTML(s, r, c, maps.anchors.get(k)));
    }
    parts.push('</tr>');
  }
  parts.push('</tbody>');
  grid.innerHTML = parts.join('');
  showSelection();
  renderTabs();
  updateStatus();
}

function cellAlign(s, r, c, span) {
  if (span && span[1] > 1) return s.aligns[c] || 'c';
  return aligns[c] || 'l';
}
function cellHTML(s, r, c, span) {
  const text = get(s, r, c);
  const t = text ? typeset(text) : null;
  let attrs = ` data-r="${r}" data-c="${c}" class="al-${cellAlign(s, r, c, span)}${t && t.error ? ' err' : ''}"`;
  if (span) attrs += (span[0] > 1 ? ` rowspan="${span[0]}"` : '') + (span[1] > 1 ? ` colspan="${span[1]}"` : '');
  return `<td${attrs}>${t ? t.html : ''}</td>`;
}
function tdAt(r, c) { return grid.querySelector(`td[data-r="${r}"][data-c="${c}"]`); }

function refreshCell(r, c) {
  const s = sheet();
  if (r >= dims.rows - 3 || c >= dims.cols - 2) { render(); return; }
  const newAligns = columnAligns(s, dims.cols);
  if (newAligns.join() !== aligns.join()) { render(); return; }   // a column changed between text and numbers
  const td = tdAt(r, c);
  if (!td) return;
  const span = maps.anchors.get(key(r, c));
  const tmp = document.createElement('tbody');
  tmp.innerHTML = `<tr>${cellHTML(s, r, c, span)}</tr>`;
  const fresh = tmp.querySelector('td');
  td.innerHTML = fresh.innerHTML;
  td.className = fresh.className;
  showSelection();
}

// --------------------------------------------------------------------------
// Selection
// --------------------------------------------------------------------------

function anchorOf(r, c) { const a = maps.covered.get(key(r, c)); return a ? { r: a[0], c: a[1] } : { r, c }; }
function selRect() {
  let r0 = Math.min(sel.r, sel.r2), r1 = Math.max(sel.r, sel.r2);
  let c0 = Math.min(sel.c, sel.c2), c1 = Math.max(sel.c, sel.c2);
  for (let changed = true; changed;) {          // grow to whole merged cells
    changed = false;
    for (const [r, c, nr, nc] of sheet().merges) {
      if (r > r1 || r + nr - 1 < r0 || c > c1 || c + nc - 1 < c0) continue;
      if (r < r0) { r0 = r; changed = true; }
      if (c < c0) { c0 = c; changed = true; }
      if (r + nr - 1 > r1) { r1 = r + nr - 1; changed = true; }
      if (c + nc - 1 > c1) { c1 = c + nc - 1; changed = true; }
    }
  }
  return { r0, r1, c0, c1 };
}
function select(r, c, extend = false) {
  r = Math.max(0, r); c = Math.max(0, c);
  if (extend) { sel.r2 = r; sel.c2 = c; } else { const a = anchorOf(r, c); sel = { r: a.r, c: a.c, r2: a.r, c2: a.c }; }
  if (r >= dims.rows - 2 || c >= dims.cols - 1) render(); else showSelection();
  scrollToActive(extend ? { r, c } : null);
}
function showSelection() {
  grid.querySelectorAll('td.sel, td.active, td.editing, th.hl').forEach((el) => el.classList.remove('sel', 'active', 'editing', 'hl'));
  const { r0, r1, c0, c1 } = selRect();
  const multi = r0 !== r1 || c0 !== c1;
  if (multi) {
    for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) { const td = tdAt(r, c); if (td) td.classList.add('sel'); }
  }
  for (let r = r0; r <= r1; r++) { const th = grid.querySelector(`tbody th[data-r="${r}"]`); if (th) th.classList.add('hl'); }
  for (let c = c0; c <= c1; c++) { const th = grid.querySelector(`thead th[data-c="${c}"]`); if (th) th.classList.add('hl'); }
  const td = tdAt(sel.r, sel.c);
  if (td) { td.classList.add('active'); if (editing) td.classList.add('editing'); }
  const name = colName(sel.c) + (sel.r + 1);
  $('#cellname').textContent = multi ? `${colName(c0)}${r0 + 1}:${colName(c1)}${r1 + 1}` : name;
  if (!editing) { src.value = get(sheet(), sel.r, sel.c); fitSource(); }
  placeCatcher(td);
  updateToolbar();
}
function placeCatcher(td) {
  if (!td) return;
  catcher.style.left = td.offsetLeft + 4 + 'px';
  catcher.style.top = td.offsetTop + td.offsetHeight - 6 + 'px';
}
function scrollToActive(cell) {
  const td = tdAt((cell || sel).r, (cell || sel).c) || tdAt(sel.r, sel.c);
  if (!td) return;
  const head = grid.tHead.offsetHeight, side = 46;
  const top = td.offsetTop - head, left = td.offsetLeft - side;
  if (top < wrap.scrollTop) wrap.scrollTop = top;
  else if (td.offsetTop + td.offsetHeight > wrap.scrollTop + wrap.clientHeight) wrap.scrollTop = td.offsetTop + td.offsetHeight - wrap.clientHeight;
  if (left < wrap.scrollLeft) wrap.scrollLeft = left;
  else if (td.offsetLeft + td.offsetWidth > wrap.scrollLeft + wrap.clientWidth) wrap.scrollLeft = td.offsetLeft + td.offsetWidth - wrap.clientWidth;
}
function focusGrid() { catcher.focus({ preventScroll: true }); }

// --------------------------------------------------------------------------
// Undo / redo and saving
// --------------------------------------------------------------------------

function snapshot() { return JSON.stringify({ sheets: book.sheets, active: book.active, options: book.options, name: book.name }); }
function checkpoint() { undoStack.push(snapshot()); if (undoStack.length > 200) undoStack.shift(); redoStack.length = 0; }
function restore(json) {
  const o = JSON.parse(json);
  Object.assign(book, o);
  book.active = Math.min(book.active, book.sheets.length - 1);
  render(); changed();
}
function undo() { finishEdit(); if (!undoStack.length) return; redoStack.push(snapshot()); restore(undoStack.pop()); }
function redo() { finishEdit(); if (!redoStack.length) return; undoStack.push(snapshot()); restore(redoStack.pop()); }

let saveTimer = null, codeTimer = null, saving = Promise.resolve();
function changed() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(saveNow, 700);
  if (!$('#codepanel').hidden) { clearTimeout(codeTimer); codeTimer = setTimeout(refreshCode, 350); }
  updateStatus();
  updateToolbar();
  document.title = `${book.name} – Excel to LaTeX`;
}
function saveNow() {
  clearTimeout(saveTimer);
  saveTimer = null;
  const body = JSON.stringify({ version: 1, book });
  saving = saving.then(() => fetch('/api/state', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body }))
    .catch(() => setStatus('<span class="bad">Could not save your work automatically.</span>'));
}

// --------------------------------------------------------------------------
// Editing
// --------------------------------------------------------------------------

function beginEdit(text, keep) {
  if (editing) return;
  const s = sheet();
  checkpoint();
  editing = { r: sel.r, c: sel.c, old: get(s, sel.r, sel.c), dirty: false };
  src.value = keep ? editing.old : text;
  src.focus();
  src.setSelectionRange(src.value.length, src.value.length);
  live();
}
function live() {
  if (!editing) return;
  put(sheet(), editing.r, editing.c, src.value);
  editing.dirty = editing.dirty || src.value !== editing.old;
  fitSource();
  refreshCell(editing.r, editing.c);
  changed();
}
function finishEdit(move) {
  if (!editing) return;
  const e = editing;
  editing = null;
  if (!e.dirty || get(sheet(), e.r, e.c) === e.old) undoStack.pop();
  if (move) select(e.r + move[0], e.c + move[1]); else showSelection();
  focusGrid();
}
function cancelEdit() {
  if (!editing) return;
  const e = editing;
  editing = null;
  put(sheet(), e.r, e.c, e.old);
  undoStack.pop();
  refreshCell(e.r, e.c);
  changed();
  focusGrid();
}
function fitSource() {
  const lines = Math.min(6, src.value.split('\n').length);
  src.rows = Math.max(1, lines);
}

src.addEventListener('focus', () => { if (!editing) { checkpoint(); editing = { r: sel.r, c: sel.c, old: get(sheet(), sel.r, sel.c), dirty: false }; showSelection(); } });
src.addEventListener('blur', () => { setTimeout(() => { if (editing && document.activeElement !== src) finishEdit(); }, 0); });
src.addEventListener('input', live);
src.addEventListener('keydown', (e) => {
  if (e.key === 'Enter' && (e.altKey || e.shiftKey)) {
    e.preventDefault();
    src.setRangeText('\n', src.selectionStart, src.selectionEnd, 'end');
    live();
  } else if (e.key === 'Enter') { e.preventDefault(); finishEdit([1, 0]); }
  else if (e.key === 'Tab') { e.preventDefault(); finishEdit([0, e.shiftKey ? -1 : 1]); }
  else if (e.key === 'Escape') { e.preventDefault(); cancelEdit(); }
  else if ((e.ctrlKey || e.metaKey) && !e.altKey) {
    const k = e.key.toLowerCase();
    const cmd = { b: 'textbf', i: 'textit', u: 'underline', m: 'math' }[k];
    if (cmd) { e.preventDefault(); wrapSelectionText(cmd); }
  }
});

function wrapOne(text, cmd) {
  if (cmd === 'math') return '$' + text + '$';
  return `\\${cmd}{${text}}`;
}
function unwrapOne(text, cmd) {
  if (cmd === 'math') return text.length > 1 && text.startsWith('$') && text.endsWith('$') && text.indexOf('$', 1) === text.length - 1 ? text.slice(1, -1) : null;
  const head = `\\${cmd}{`;
  if (text.startsWith(head) && matchBrace(text, head.length - 1) === text.length - 1) return text.slice(head.length, -1);
  return null;
}
function wrapSelectionText(cmd) {      // in the formula bar
  const a = src.selectionStart, b = src.selectionEnd;
  if (a === b) { src.value = toggleWrap(src.value, cmd); }
  else { src.setRangeText(wrapOne(src.value.slice(a, b), cmd), a, b, 'select'); }
  live();
}
function toggleWrap(text, cmd) {
  if (!text.trim()) return text;
  const lines = cellLines(text);
  const un = lines.map((l) => (l ? unwrapOne(l, cmd) : ''));
  const all = lines.every((l, i) => !l || un[i] !== null);
  return lines.map((l, i) => (!l ? l : all ? un[i] : wrapOne(l, cmd))).join('\n');
}

// --------------------------------------------------------------------------
// Commands on the selection
// --------------------------------------------------------------------------

function eachSelected(fn) {
  const { r0, r1, c0, c1 } = selRect();
  for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) if (!maps.covered.has(key(r, c))) fn(r, c);
}
function wrapCells(cmd) {
  if (editing) { wrapSelectionText(cmd); return; }
  const s = sheet();
  checkpoint();
  eachSelected((r, c) => { const v = get(s, r, c); if (v.trim()) put(s, r, c, toggleWrap(v, cmd)); });
  render(); changed();
}
function clearCells() {
  const s = sheet();
  checkpoint();
  eachSelected((r, c) => { if (get(s, r, c)) put(s, r, c, ''); });
  render(); changed();
}
function setAlign(a) {
  finishEdit();
  const s = sheet(), { c0, c1 } = selRect();
  checkpoint();
  for (let c = c0; c <= c1; c++) { while (s.aligns.length <= c) s.aligns.push(''); s.aligns[c] = a; }
  render(); changed();
}
function overlaps(m, r0, r1, c0, c1) { const [r, c, nr, nc] = m; return !(r > r1 || r + nr - 1 < r0 || c > c1 || c + nc - 1 < c0); }
function merge() {
  finishEdit();
  const s = sheet(), { r0, r1, c0, c1 } = selRect();
  if (r0 === r1 && c0 === c1) return;
  const others = [];
  for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) if ((r !== r0 || c !== c0) && get(s, r, c).trim()) others.push(get(s, r, c));
  if (others.length && !confirm('Merging keeps only the upper-left value. Merge anyway?')) return;
  checkpoint();
  for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) if (r !== r0 || c !== c0) put(s, r, c, '');
  s.merges = s.merges.filter((m) => !overlaps(m, r0, r1, c0, c1));
  s.merges.push([r0, c0, r1 - r0 + 1, c1 - c0 + 1]);
  sel = { r: r0, c: c0, r2: r0, c2: c0 };
  render(); changed();
}
function unmerge() {
  finishEdit();
  const s = sheet(), { r0, r1, c0, c1 } = selRect();
  const keep = s.merges.filter((m) => !overlaps(m, r0, r1, c0, c1));
  if (keep.length === s.merges.length) return;
  checkpoint();
  s.merges = keep;
  render(); changed();
}

// Insert / delete rows and columns, keeping merges, alignments and widths in step.
function shiftRange(start, len, at, n) {           // insert n at index `at` (n < 0: delete -n from `at`)
  const end = start + len - 1;
  if (n > 0) {
    if (start >= at) return [start + n, len];
    if (end >= at) return [start, len + n];
    return [start, len];
  }
  const k = -n, dEnd = at + k - 1;
  const ns = start < at ? start : start > dEnd ? start - k : at;
  const ne = end < at ? end : end > dEnd ? end - k : at - 1;
  return ne < ns ? null : [ns, ne - ns + 1];
}
function rowsOp(at, n) {
  const s = sheet();
  if (n > 0) s.cells.splice(at, 0, ...Array.from({ length: n }, () => []));
  else s.cells.splice(at, -n);
  s.merges = s.merges.map(([r, c, nr, nc]) => { const x = shiftRange(r, nr, at, n); return x && [x[0], c, x[1], nc]; })
    .filter((m) => m && (m[2] > 1 || m[3] > 1));
}
function colsOp(at, n) {
  const s = sheet();
  for (const row of s.cells) { if (n > 0) { if (row.length > at) row.splice(at, 0, ...Array(n).fill('')); } else row.splice(at, -n); }
  for (const arr of [s.aligns, s.widths]) {
    if (n > 0) { if (arr.length > at) arr.splice(at, 0, ...Array(n).fill(arr === s.aligns ? '' : null)); } else arr.splice(at, -n);
  }
  s.merges = s.merges.map(([r, c, nr, nc]) => { const x = shiftRange(c, nc, at, n); return x && [r, x[0], nr, x[1]]; })
    .filter((m) => m && (m[2] > 1 || m[3] > 1));
}
function structure(op) {
  finishEdit();
  const { r0, r1, c0, c1 } = selRect();
  checkpoint();
  if (op === 'row-above') rowsOp(r0, r1 - r0 + 1);
  else if (op === 'row-below') rowsOp(r1 + 1, r1 - r0 + 1);
  else if (op === 'col-left') colsOp(c0, c1 - c0 + 1);
  else if (op === 'col-right') colsOp(c1 + 1, c1 - c0 + 1);
  else if (op === 'row-delete') { rowsOp(r0, -(r1 - r0 + 1)); sel = { r: r0, c: sel.c, r2: r0, c2: sel.c }; }
  else if (op === 'col-delete') { colsOp(c0, -(c1 - c0 + 1)); sel = { r: sel.r, c: c0, r2: sel.r, c2: c0 }; }
  render(); changed();
}

// --------------------------------------------------------------------------
// Clipboard (tab-separated, like Excel)
// --------------------------------------------------------------------------

const SPECIAL = { '\\': '\\textbackslash{}', '&': '\\&', '%': '\\%', '$': '\\$', '#': '\\#', '_': '\\_', '{': '\\{', '}': '\\}',
  '~': '\\textasciitilde{}', '^': '\\textasciicircum{}', '<': '\\textless{}', '>': '\\textgreater{}', '|': '\\textbar{}' };
const escapeLatex = (t) => t.replace(/[\\&%$#_{}~^<>|]/g, (m) => SPECIAL[m]);

function toTSV(rows) {
  return rows.map((row) => row.map((v) => (/[\t\n"]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v)).join('\t')).join('\r\n');
}
function parseTSV(text) {
  text = text.replace(/\r\n?/g, '\n');
  if (text.endsWith('\n')) text = text.slice(0, -1);
  const rows = []; let row = [], field = '', quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else quoted = false; } else field += ch;
    } else if (ch === '"' && field === '') quoted = true;
    else if (ch === '\t') { row.push(field); field = ''; }
    else if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
    else field += ch;
  }
  row.push(field); rows.push(row);
  return rows;
}
let plainPaste = false;
function copySelection(e, cut) {
  const s = sheet(), { r0, r1, c0, c1 } = selRect();
  const rows = [];
  for (let r = r0; r <= r1; r++) { const row = []; for (let c = c0; c <= c1; c++) row.push(get(s, r, c)); rows.push(row); }
  e.clipboardData.setData('text/plain', toTSV(rows));
  e.preventDefault();
  if (cut) clearCells();
}
function paste(text) {
  const rows = parseTSV(text);
  const s = sheet();
  checkpoint();
  rows.forEach((row, i) => row.forEach((v, j) => {
    const r = sel.r + i, c = sel.c + j;
    if (!maps.covered.has(key(r, c))) put(s, r, c, plainPaste ? escapeLatex(v) : v);
  }));
  sel.r2 = sel.r + rows.length - 1;
  sel.c2 = sel.c + Math.max(...rows.map((r) => r.length)) - 1;
  render(); changed();
  const errors = countErrors();
  if (errors && !plainPaste) setStatus(`${errors} cell(s) are not valid LaTeX. To paste ordinary text, use <b>Ctrl+Shift+V</b> (special characters escaped).`);
}
catcher.addEventListener('copy', (e) => copySelection(e, false));
catcher.addEventListener('cut', (e) => copySelection(e, true));
catcher.addEventListener('paste', (e) => { e.preventDefault(); paste(e.clipboardData.getData('text/plain')); plainPaste = false; });

// --------------------------------------------------------------------------
// Keyboard and mouse on the grid
// --------------------------------------------------------------------------

catcher.addEventListener('keydown', (e) => {
  if (e.isComposing) return;
  const ctrl = e.ctrlKey || e.metaKey, k = e.key;
  const { r0, r1, c0, c1 } = selRect();
  const moves = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
  if (moves[k]) {
    e.preventDefault();
    const [dr, dc] = moves[k];
    if (e.shiftKey) select(sel.r2 + dr, sel.c2 + dc, true);
    else {
      // step out of a merged cell from its far side
      const r = dr > 0 ? r1 + 1 : dr < 0 ? r0 - 1 : sel.r, c = dc > 0 ? c1 + 1 : dc < 0 ? c0 - 1 : sel.c;
      select(r0 === r1 && c0 === c1 ? sel.r + dr : r, r0 === r1 && c0 === c1 ? sel.c + dc : c);
    }
  } else if (k === 'Enter') { e.preventDefault(); select(sel.r + (e.shiftKey ? -1 : (selRect().r1 - sel.r) + 1), sel.c); }
  else if (k === 'Tab') { e.preventDefault(); select(sel.r, sel.c + (e.shiftKey ? -1 : (selRect().c1 - sel.c) + 1)); }
  else if (k === 'F2') { e.preventDefault(); beginEdit('', true); }
  else if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); clearCells(); }
  else if (k === 'Escape') { sel.r2 = sel.r; sel.c2 = sel.c; showSelection(); }
  else if (k === 'Home') { e.preventDefault(); select(ctrl ? 0 : sel.r, 0); }
  else if (k === 'PageDown' || k === 'PageUp') { e.preventDefault(); select(sel.r + (k === 'PageDown' ? 20 : -20), sel.c); }
  else if (ctrl && !e.altKey) {
    const key2 = k.toLowerCase();
    if (key2 === 'z') { e.preventDefault(); e.shiftKey ? redo() : undo(); }
    else if (key2 === 'y') { e.preventDefault(); redo(); }
    else if (key2 === 'a') { e.preventDefault(); sel = { r: 0, c: 0, r2: dims.rows - 1, c2: dims.cols - 1 }; showSelection(); }
    else if (key2 === 'v' && e.shiftKey) { plainPaste = true; }       // the paste event follows
    else if ({ b: 1, i: 1, u: 1, m: 1 }[key2]) { e.preventDefault(); wrapCells({ b: 'textbf', i: 'textit', u: 'underline', m: 'math' }[key2]); }
  }
});
// Typing on a selected cell starts editing it (also after an input method finishes, e.g. Chinese).
catcher.addEventListener('input', (e) => {
  if (e.isComposing) return;
  const text = catcher.value; catcher.value = '';
  if (text) beginEdit(text, false);
});
catcher.addEventListener('compositionend', () => {
  const text = catcher.value; catcher.value = '';
  if (text) beginEdit(text, false);
});

let dragging = false;
grid.addEventListener('mousedown', (e) => {
  const rz = e.target.closest('.rz');
  if (rz) { startResize(e, +rz.dataset.c); return; }
  const td = e.target.closest('td'), th = e.target.closest('th');
  if (editing) finishEdit();
  if (td) {
    e.preventDefault();
    select(+td.dataset.r, +td.dataset.c, e.shiftKey);
    dragging = true;
  } else if (th) {
    e.preventDefault();
    if (th.classList.contains('corner')) sel = { r: 0, c: 0, r2: dims.rows - 1, c2: dims.cols - 1 };
    else if (th.dataset.c !== undefined) { const c = +th.dataset.c; sel = e.shiftKey ? { ...sel, r2: dims.rows - 1, c2: c } : { r: 0, c, r2: dims.rows - 1, c2: c }; }
    else if (th.dataset.r !== undefined) { const r = +th.dataset.r; sel = e.shiftKey ? { ...sel, r2: r, c2: dims.cols - 1 } : { r, c: 0, r2: r, c2: dims.cols - 1 }; }
    showSelection();
  }
  focusGrid();
});
grid.addEventListener('mouseover', (e) => {
  if (!dragging) return;
  const td = e.target.closest('td');
  if (td) { sel.r2 = +td.dataset.r; sel.c2 = +td.dataset.c; showSelection(); }
});
window.addEventListener('mouseup', () => { dragging = false; });
grid.addEventListener('dblclick', (e) => { if (e.target.closest('td')) beginEdit('', true); });

function startResize(e, c) {
  e.preventDefault(); e.stopPropagation();
  const th = grid.querySelector(`thead th[data-c="${c}"]`), x0 = e.clientX, w0 = th.offsetWidth;
  checkpoint();
  const move = (ev) => { const w = Math.max(40, w0 + ev.clientX - x0); th.style.width = th.style.minWidth = w + 'px'; };
  const up = (ev) => {
    window.removeEventListener('mousemove', move); window.removeEventListener('mouseup', up);
    const s = sheet(); while (s.widths.length <= c) s.widths.push(null);
    s.widths[c] = Math.max(40, w0 + ev.clientX - x0);
    render(); changed();
  };
  window.addEventListener('mousemove', move); window.addEventListener('mouseup', up);
}

// --------------------------------------------------------------------------
// Sheets
// --------------------------------------------------------------------------

function renderTabs() {
  $('#tabs').innerHTML = book.sheets.map((s, i) =>
    `<button class="tab${i === book.active ? ' active' : ''}" data-i="${i}" title="Double-click to rename, right-click to delete">${esc(s.name)}</button>`).join('');
}
$('#tabs').addEventListener('click', (e) => {
  const t = e.target.closest('.tab'); if (!t) return;
  finishEdit(); book.active = +t.dataset.i; sel = { r: 0, c: 0, r2: 0, c2: 0 }; render(); changed(); focusGrid();
});
$('#tabs').addEventListener('dblclick', (e) => {
  const t = e.target.closest('.tab'); if (!t) return;
  const s = book.sheets[+t.dataset.i];
  const name = prompt('Sheet name (also the table caption):', s.name);
  if (name && name.trim() && name !== s.name) { checkpoint(); s.name = name.trim(); render(); changed(); }
});
$('#tabs').addEventListener('contextmenu', (e) => {
  const t = e.target.closest('.tab'); if (!t) return;
  e.preventDefault();
  if (book.sheets.length < 2) return;
  const i = +t.dataset.i;
  if (!confirm(`Delete the sheet "${book.sheets[i].name}"?`)) return;
  checkpoint(); book.sheets.splice(i, 1); book.active = Math.min(book.active, book.sheets.length - 1); render(); changed();
});
$('#btn-addsheet').addEventListener('click', () => {
  finishEdit(); checkpoint();
  let n = book.sheets.length + 1; while (book.sheets.some((s) => s.name === 'Sheet' + n)) n++;
  book.sheets.push(blankSheet('Sheet' + n)); book.active = book.sheets.length - 1; sel = { r: 0, c: 0, r2: 0, c2: 0 };
  render(); changed(); focusGrid();
});

// --------------------------------------------------------------------------
// Status bar and toolbar state
// --------------------------------------------------------------------------

function countErrors() {
  let n = 0;
  sheet().cells.forEach((row) => row.forEach((v) => { if (v && typeset(v).error) n++; }));
  return n;
}
let statusMsg = '', statusUntil = 0;
function setStatus(html, seconds = 12) { statusMsg = html; statusUntil = Date.now() + seconds * 1000; updateStatus(); }
function updateStatus() {
  const el = $('#status');
  if (statusMsg && Date.now() < statusUntil) { el.innerHTML = statusMsg; return; }
  const n = countErrors();
  el.innerHTML = n ? `<a id="goto-error" class="bad">${n} cell${n > 1 ? 's' : ''} with a LaTeX error – show</a>` : '';
}
$('#status').addEventListener('click', (e) => {
  if (e.target.id === 'goto-error') {
    const s = sheet();
    for (let r = 0; r < s.cells.length; r++) for (let c = 0; c < (s.cells[r] || []).length; c++) {
      const v = get(s, r, c);
      if (v && typeset(v).error) { select(r, c); focusGrid(); setStatus(esc(typeset(v).error), 15); return; }
    }
  } else if (e.target.dataset.reimport) { importFile(lastFile, e.target.dataset.reimport); }
});
function updateToolbar() {
  $('#btn-undo').disabled = !undoStack.length;
  $('#btn-redo').disabled = !redoStack.length;
  const a = sheet().aligns[sel.c] || '';
  $$('#align-group button').forEach((b) => b.classList.toggle('on', b.dataset.align === a));
  const { r0, r1, c0, c1 } = selRect();
  $('#btn-merge').disabled = r0 === r1 && c0 === c1;
  $('#btn-unmerge').disabled = !sheet().merges.some((m) => overlaps(m, r0, r1, c0, c1));
}

// --------------------------------------------------------------------------
// Menus, options and buttons
// --------------------------------------------------------------------------

function closeMenus() { $$('.menu.open').forEach((m) => m.classList.remove('open')); }
document.addEventListener('click', (e) => {
  const opener = e.target.closest('[data-menu]');
  if (opener) {
    const m = $('#' + opener.dataset.menu), open = m.classList.contains('open');
    closeMenus(); if (!open) m.classList.add('open');
    return;
  }
  if (!e.target.closest('.menu.form')) closeMenus();
});
$$('[data-wrap]').forEach((b) => b.addEventListener('mousedown', (e) => { e.preventDefault(); wrapCells(b.dataset.wrap); }));
$$('[data-align]').forEach((b) => b.addEventListener('click', () => { setAlign(b.dataset.align); focusGrid(); }));
$$('[data-op]').forEach((b) => b.addEventListener('click', () => { structure(b.dataset.op); focusGrid(); }));
$('#btn-merge').addEventListener('click', () => { merge(); focusGrid(); });
$('#btn-unmerge').addEventListener('click', () => { unmerge(); focusGrid(); });
$('#btn-undo').addEventListener('click', () => { undo(); focusGrid(); });
$('#btn-redo').addEventListener('click', () => { redo(); focusGrid(); });
$('#btn-help').addEventListener('click', () => { $('#help').hidden = false; });
$('#help').addEventListener('click', (e) => { if (e.target.id === 'help' || e.target.closest('[data-close]')) $('#help').hidden = true; });
$('#btn-new').addEventListener('click', () => {
  finishEdit();
  if (book.sheets.some((s) => usedSize(s).rows) && !confirm('Start an empty workbook? (Undo brings this one back.)')) return;
  checkpoint(); const options = book.options; book = blankBook(); book.options = options;
  sel = { r: 0, c: 0, r2: 0, c2: 0 }; render(); changed(); focusGrid();
});

function loadOptionsUI() {
  for (const [k, v] of Object.entries(book.options)) {
    const el = $('#opt-' + k); if (!el) continue;
    if (el.type === 'checkbox') el.checked = !!v; else el.value = v;
  }
}
$$('#menu-options input').forEach((el) => el.addEventListener('change', () => {
  const k = el.id.slice(4);
  checkpoint();
  book.options[k] = el.type === 'checkbox' ? el.checked : Math.max(0, parseInt(el.value, 10) || 0);
  render(); changed();
}));

// LaTeX code panel
$('#btn-code').addEventListener('click', () => {
  const p = $('#codepanel'); p.hidden = !p.hidden; $('#btn-code').classList.toggle('on', !p.hidden);
  if (!p.hidden) refreshCode();
});
$('#btn-closecode').addEventListener('click', () => { $('#codepanel').hidden = true; $('#btn-code').classList.remove('on'); });
$('#btn-copy').addEventListener('click', async () => {
  await navigator.clipboard.writeText($('#code').textContent);
  $('#btn-copy').textContent = 'Copied'; setTimeout(() => { $('#btn-copy').textContent = 'Copy'; }, 1400);
});
async function refreshCode() {
  try {
    const res = await api('/api/export', { format: 'preview', name: book.name, sheets: book.sheets, options: book.options });
    const data = await res.json();
    $('#code').textContent = data.latex || '';
    $('#code-warnings').innerHTML = (data.warnings || []).map(esc).join('<br>');
  } catch (e) { $('#code').textContent = String(e.message || e); }
}

// --------------------------------------------------------------------------
// Import
// --------------------------------------------------------------------------

let lastFile = null;
async function api(url, body) {
  const res = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
  if (!res.ok) {
    let msg = res.statusText;
    try { msg = (await res.json()).error || msg; } catch (_) { /* not JSON */ }
    throw new Error(msg);
  }
  return res;
}
function busy(text) { $('#busy-text').textContent = text || ''; $('#busy').hidden = !text; }

async function importFile(file, mode = 'auto') {
  if (!file) return;
  finishEdit();
  lastFile = file;
  busy('Importing ' + file.name + '…');
  try {
    const fd = new FormData(); fd.append('file', file); fd.append('mode', mode);
    const res = await fetch('/api/import', { method: 'POST', body: fd });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || res.statusText);
    checkpoint();
    book = { name: data.name, sheets: data.sheets.length ? data.sheets : [blankSheet('Sheet1')], active: 0, options: book.options };
    sel = { r: 0, c: 0, r2: 0, c2: 0 };
    render(); changed(); focusGrid();
    const other = data.mode === 'latex' ? 'convert' : 'latex';
    setStatus(data.mode === 'latex'
      ? `Opened ${esc(file.name)}: its cells already hold LaTeX. <a data-reimport="convert">Treat them as plain values instead</a>`
      : `Imported ${esc(file.name)}: values converted to LaTeX. <a data-reimport="${other}">Its cells already hold LaTeX? Import them unchanged</a>`, 25);
  } catch (e) {
    setStatus(`<span class="bad">${esc(e.message || String(e))}</span>`, 20);
  } finally { busy(''); }
}
$('#btn-import').addEventListener('click', () => $('#file').click());
$('#file').addEventListener('change', () => { const f = $('#file').files[0]; $('#file').value = ''; importFile(f); });
window.addEventListener('dragover', (e) => { e.preventDefault(); document.body.classList.add('dragging'); });
window.addEventListener('dragleave', (e) => { if (!e.relatedTarget) document.body.classList.remove('dragging'); });
window.addEventListener('drop', (e) => {
  e.preventDefault(); document.body.classList.remove('dragging');
  const f = e.dataTransfer.files[0];
  if (f) importFile(f);
});

// --------------------------------------------------------------------------
// Export
// --------------------------------------------------------------------------

const blobToDataURL = (blob) => new Promise((ok, fail) => { const r = new FileReader(); r.onload = () => ok(r.result); r.onerror = fail; r.readAsDataURL(blob); });
let inlineCss = null;
function katexCssInline() {          // KaTeX's stylesheet with its fonts embedded, for drawing pictures
  inlineCss = inlineCss || (async () => {
    let css = await (await fetch('/static/katex/katex.min.css')).text();
    for (const u of [...new Set(css.match(/fonts\/[^)]+\.woff2/g) || [])]) {
      const data = await blobToDataURL(await (await fetch('/static/katex/' + u)).blob());
      css = css.split('url(' + u + ')').join('url(' + data + ')');
    }
    return css;
  })();
  return inlineCss;
}

// Draws cells exactly as the editor typesets them: lay a batch out off-screen, measure it,
// draw it once through an SVG image onto a canvas, and cut out each cell.
async function drawBatch(items, css) {
  const box = document.createElement('div');
  box.className = 'atlas';
  for (const it of items) {
    const d = document.createElement('div');
    d.className = 'atlas-item al-' + it.align;
    d.innerHTML = it.html;
    box.appendChild(d);
  }
  document.body.appendChild(box);
  const base = box.getBoundingClientRect();
  const W = Math.ceil(base.width), H = Math.ceil(box.scrollHeight);
  const rects = [...box.children].map((el) => {
    const r = el.getBoundingClientRect();
    return { x: r.left - base.left, y: r.top - base.top, w: r.width, h: r.height };
  });
  const clone = box.cloneNode(true);
  clone.setAttribute('style', 'position:static;left:0;top:0');
  box.remove();
  const xhtml = new XMLSerializer().serializeToString(clone);
  const S = PICTURE_SCALE;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${W * S}" height="${H * S}">` +
    `<foreignObject x="0" y="0" width="${W * S}" height="${H * S}">` +
    `<div xmlns="http://www.w3.org/1999/xhtml" style="transform:scale(${S});transform-origin:0 0;width:${W}px">` +
    `<style><![CDATA[${css}${ATLAS_CSS}]]></style>${xhtml}</div></foreignObject></svg>`;
  const img = new Image();
  img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
  await img.decode();
  const canvas = document.createElement('canvas');
  canvas.width = W * S; canvas.height = H * S;
  canvas.getContext('2d').drawImage(img, 0, 0);
  return items.map((it, i) => {
    const r = rects[i];
    const sx = Math.floor(r.x * S), sy = Math.floor(r.y * S);
    const sw = Math.max(1, Math.ceil(r.w * S)), sh = Math.max(1, Math.ceil(r.h * S));
    const piece = document.createElement('canvas');
    piece.width = sw; piece.height = sh;
    piece.getContext('2d').drawImage(canvas, sx, sy, sw, sh, 0, 0, sw, sh);
    return [it.r, it.c, piece.toDataURL('image/png').split(',')[1], Math.ceil(r.w), Math.ceil(r.h)];
  });
}
async function drawPictures() {
  await document.fonts.ready;
  const css = await katexCssInline();
  const out = {};
  for (let i = 0; i < book.sheets.length; i++) {
    const s = book.sheets[i], m = buildMaps(s), used = usedSize(s);
    const al = columnAligns(s, used.cols);
    const items = [];
    for (let r = 0; r < used.rows; r++) for (let c = 0; c < used.cols; c++) {
      const text = get(s, r, c);
      if (!text.trim() || m.covered.has(key(r, c))) continue;
      const span = m.anchors.get(key(r, c));
      items.push({ r, c, align: span && span[1] > 1 ? (s.aligns[c] || 'c') : al[c], html: typeset(text).html });
    }
    const pics = [];
    for (let k = 0; k < items.length; k += PICTURES_PER_PASS) {
      busy(`Drawing ${s.name}: ${Math.min(k + PICTURES_PER_PASS, items.length)} of ${items.length} cells…`);
      pics.push(...await drawBatch(items.slice(k, k + PICTURES_PER_PASS), css));
    }
    if (pics.length) out[i] = pics;
  }
  return out;
}

const EXPORTS = {
  tex: ['.tex', 'LaTeX', 'text/x-tex'],
  pdf: ['.pdf', 'PDF', 'application/pdf'],
  source: ['-latex.xlsx', 'Excel workbook', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'],
  rendered: ['-rendered.xlsx', 'Excel workbook', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'],
};
// Ask where to save right away: browsers allow the Save dialog only just after a click.
async function pickTarget(fmt) {
  const [suffix, desc, mime] = EXPORTS[fmt];
  const filename = book.name + suffix;
  if (!window.showSaveFilePicker) return { filename };
  try {
    const ext = suffix.slice(suffix.lastIndexOf('.'));
    const handle = await window.showSaveFilePicker({ suggestedName: filename, types: [{ description: desc, accept: { [mime]: [ext] } }] });
    return { filename: handle.name, handle };
  } catch (e) {
    return e.name === 'AbortError' ? null : { filename };
  }
}
async function writeTarget(target, blob) {
  if (target.handle) {
    const w = await target.handle.createWritable(); await w.write(blob); await w.close();
    return;
  }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = target.filename;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 30000);
}
async function exportAs(fmt) {
  finishEdit(); closeMenus();
  const errors = book.sheets.reduce((n, s) => n + s.cells.reduce((m, row) => m + row.filter((v) => v && typeset(v).error).length, 0), 0);
  if (errors && !confirm(`${errors} cell(s) have LaTeX errors${fmt === 'rendered' ? ' and will show their source in red' : ''}. Export anyway?`)) return;
  const target = await pickTarget(fmt);
  if (!target) return;
  try {
    busy('Exporting…');
    const body = { format: fmt, name: book.name, sheets: book.sheets, options: book.options };
    if (fmt === 'rendered') body.pictures = await drawPictures();
    busy('Saving…');
    const res = await api('/api/export', body);
    await writeTarget(target, await res.blob());
    setStatus(`Saved ${esc(target.filename)}`);
  } catch (e) {
    setStatus(`<span class="bad">Export failed: ${esc(e.message || String(e))}</span>`, 20);
  } finally { busy(''); focusGrid(); }
}
$$('[data-export]').forEach((b) => b.addEventListener('click', () => exportAs(b.dataset.export)));

// --------------------------------------------------------------------------
// Start-up and app lifetime
// --------------------------------------------------------------------------

function ping() { fetch('/api/ping', { method: 'POST' }).catch(() => {}); }
window.addEventListener('pagehide', () => {
  if (saveTimer) { const body = JSON.stringify({ version: 1, book }); if (body.length < 60000) navigator.sendBeacon('/api/state', new Blob([body], { type: 'application/json' })); }
  navigator.sendBeacon('/api/bye');
});
document.addEventListener('visibilitychange', () => { if (!document.hidden) ping(); });

(async function start() {
  try {
    const info = await (await fetch('/api/info')).json();
    $('#version').textContent = info.version;
    if (!info.pdf) { $('#export-pdf').disabled = true; $('#export-pdf').title = 'Install a TeX distribution (MiKTeX, TeX Live or MacTeX) to export PDF'; }
  } catch (_) { /* offline page */ }
  try {
    const saved = await (await fetch('/api/state')).json();
    if (saved && saved.book && Array.isArray(saved.book.sheets) && saved.book.sheets.length) {
      book = saved.book;
      book.options = { ...DEFAULT_OPTIONS, ...(book.options || {}) };
      book.active = Math.min(book.active || 0, book.sheets.length - 1);
    }
  } catch (_) { /* start empty */ }
  loadOptionsUI();
  render();
  changed();
  clearTimeout(saveTimer); saveTimer = null;
  focusGrid();
  ping();
  setInterval(ping, 15000);
})();
