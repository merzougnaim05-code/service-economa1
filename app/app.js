'use strict';
/* مكتب المحاسب 2026 (برنامج التسيير المالي والمحاسبي للمصالح الاقتصادية)
   منقول من ملف الإكسل: 41 ورقة، وثائق رسمية كما هي، حفظ محلي فقط. */
const M = window.MANIFEST, STYLES = window.STYLES;
const LS_KEY = 'maktab-mohasib2026-empty-v1';
let overrides = {};
try { overrides = JSON.parse(localStorage.getItem(LS_KEY) || '{}'); } catch (e) { overrides = {}; }
const loaded = {};        // i -> sheet data with cellMap
const loading = {};
const computed = new Map();
let engine = null;
let current = -1;         // sheet index, -1 home
let viewState = { scale: 1, fit: true, hideZero: false, selected: null };
const $ = s => document.querySelector(s);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const sheetByName = {};
M.sheets.forEach(s => { sheetByName[s.name] = s.i; });
const rawNameToIdx = {};
// raw names may carry trailing spaces; manifest name is trimmed, deps use raw
M.sheets.forEach(s => { rawNameToIdx[s.name] = s.i; });

function loadSheet(i) {
  if (loaded[i]) return Promise.resolve(loaded[i]);
  if (loading[i]) return loading[i];
  loading[i] = new Promise((res, rej) => {
    const finish = () => {
      const d = window.SHEET_DATA[i];
      d.cellMap = new Map();
      for (const cell of d.cells) d.cellMap.set(cell[0] + ',' + cell[1], cell);
      d.mergeMap = new Map();
      for (const m of d.merges) d.mergeMap.set(m[0] + ',' + m[1], m);
      d.covered = new Set();
      for (const m of d.merges) for (let r = m[0]; r <= m[2]; r++) for (let c = m[1]; c <= m[3]; c++)
        if (r !== m[0] || c !== m[1]) d.covered.add(r + ',' + c);
      loaded[i] = d; rawNameToIdx[d.rawName] = i; rawNameToIdx[d.name] = i;
      computed.clear(); if (engine && engine.clearCache) engine.clearCache();
      res(d);
    };
    // sheet 8 data is split into 3 parts (each part pushes a text chunk)
    const srcs = i === 8
      ? [1, 2, 3].map(k => 'data/sheet-08-part' + k + '.js')
      : ['data/sheet-' + String(i).padStart(2, '0') + '.js'];
    const loadNext = idx => {
      if (idx >= srcs.length) {
        if (i === 8) { (0, eval)(window.__S8.join('')); delete window.__S8; }
        finish();
        return;
      }
      const sc = document.createElement('script');
      sc.src = srcs[idx];
      sc.onload = () => loadNext(idx + 1);
      sc.onerror = rej;
      document.head.appendChild(sc);
    };
    loadNext(0);
  });
  return loading[i];
}
async function loadDeps(i, depth) {
  depth = depth || 0;
  if (depth > 3) return;
  const deps = (M.sheets[i].deps || []).map(n => rawNameToIdx[n.trim()] != null ? rawNameToIdx[n.trim()] : sheetByName[n.trim()])
    .filter(x => x != null && x !== i);
  await Promise.all(deps.map(d => loadSheet(d).catch(() => null)));
  if (depth < 2) await Promise.all(deps.map(d => loadDeps(d, depth + 1)));
}
function cellOf(i, r, c) {
  const d = loaded[i]; if (!d) return null;
  return d.cellMap.get(r + ',' + c) || null;
}
function formulaOf(d, cell) {
  if (!cell || cell[3] == null) return null;
  return typeof cell[3] === 'number' ? d.formulas[cell[3]] : cell[3];
}
function styleOf(cell) {
  if (!cell || cell[4] == null || cell[4] < 0) return null;
  return STYLES[cell[4]];
}
const hasOverrides = () => Object.keys(overrides).length > 0;
function getEngine() {
  if (!engine && window.FormulaEngine) {
    engine = window.FormulaEngine.createEngine((sheetName, row1, col1) => {
      const idx = rawNameToIdx[sheetName] != null ? rawNameToIdx[sheetName] : sheetByName[String(sheetName).trim()];
      if (idx == null || !loaded[idx]) return '';
      return computeCell(idx, row1 - 1, col1 - 1);
    }, { isRowHidden: (sheetName, row1) => {
      const idx = rawNameToIdx[sheetName]; if (idx == null || !loaded[idx]) return false;
      const row = loaded[idx].rows.find(r => r[0] === row1 - 1);
      return !!(row && row[2]);
    }});
  }
  return engine;
}
const inProgress = new Set();
function colLettersToIdx(L) { let n = 0; for (const ch of L) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; }
function fastVlookup(i, formula) {
  const m = formula.match(/^(?:IFERROR\()?VLOOKUP\(([^,]+),\s*(?:'([^']+)'|([^\s!]+))!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+),\s*(\d+),\s*0\)(?:,\s*(.+))?\)?$/);
  if (!m) return undefined;
  const sheetName = m[2] || m[3];
  const ti = rawNameToIdx[sheetName];
  if (ti === undefined || !loaded[ti]) return undefined;
  let key;
  const km = m[1].trim().match(/^\$?([A-Z]+)\$?(\d+)$/);
  if (km) key = computeCell(i, Number(km[2]) - 1, colLettersToIdx(km[1]));
  else if (/^-?\d+(\.\d+)?$/.test(m[1].trim())) key = Number(m[1]);
  else return undefined;
  const c1 = colLettersToIdx(m[4]), r1 = Number(m[5]) - 1, r2 = Number(m[7]) - 1, col = Number(m[8]);
  for (let r = r1; r <= r2; r++) {
    const v = computeCell(ti, r, c1);
    if (v === key || (v != null && key != null && String(v) === String(key))) {
      return computeCell(ti, r, c1 + col - 1);
    }
  }
  if (m[9] !== undefined) {
    const fb = m[9].trim();
    if (fb === '""' || fb === "''") return '';
    if (/^-?\d+(\.\d+)?$/.test(fb)) return Number(fb);
  }
  return '';
}
function computeCell(i, r, c) {
  const key = i + ':' + r + ',' + c;
  if (computed.has(key)) return computed.get(key);
  const ov = overrides[i + '!' + r + ',' + c];
  if (ov !== undefined) { computed.set(key, ov); return ov; }
  const d = loaded[i]; if (!d) return '';
  const cell = cellOf(i, r, c);
  if (!cell) { computed.set(key, ''); return ''; }
  const f = formulaOf(d, cell);
  let v = cell[2];
  if (f) {
    if (!hasOverrides() && v !== null && v !== undefined && !(/TEXT\(/i.test(f) && /(aaa|jj)/i.test(f))) {
      // cached value from the file itself
    } else if (getEngine()) {
      if (inProgress.has(key)) return 0;
      inProgress.add(key);
      try {
        const fast = fastVlookup(i, f);
        const res = fast !== undefined ? fast : engine.evaluate(f, d.rawName, r + 1, c + 1);
        v = (res && typeof res === 'object' && res.error) ? res : res;
      } catch (e) { v = (v == null ? '' : v); }
      inProgress.delete(key);
    }
    if (v === null || v === undefined) v = '';
  }
  computed.set(key, v);
  return v;
}
function saveOverrides() {
  try { localStorage.setItem(LS_KEY, JSON.stringify(overrides)); } catch (e) {}
  const t = new Date();
  $('#save-state').textContent = 'حُفظ محلياً ' + t.toLocaleTimeString('ar-DZ', {hour:'2-digit', minute:'2-digit', second:'2-digit'});
}
function setCell(i, r, c, value) {
  const key = i + '!' + r + ',' + c;
  if (value === '' || value === null) delete overrides[key]; else overrides[key] = value;
  computed.clear();
  if (engine && engine.clearCache) engine.clearCache();
  saveOverrides();
}
/* ---------- formatting ---------- */
function serialToDate(n) {
  // Excel 1900 system (with its leap bug for serials > 59)
  const ms = Math.round((n - 25569) * 86400000);
  return new Date(ms);
}
function fmtNumber(v, fmt) {
  if (typeof v !== 'number' || !isFinite(v)) return v == null ? '' : String(v);
  if (!fmt || fmt === 'General') {
    if (Number.isInteger(v)) return String(v);
    return String(Math.round(v * 100) / 100);
  }
  const f = fmt.replace(/\[\$[^\]]*\]/g, '').replace(/;@$/, '');
  if (/yyyy|dd|mm|mmm|yy/.test(f) && !/#/.test(f)) {
    if (v < 1) return '';
    const d = serialToDate(v);
    const p = (x, n) => String(x).padStart(n || 2, '0');
    return f.replace(/yyyy/g, d.getUTCFullYear()).replace(/yy/g, p(d.getUTCFullYear() % 100))
      .replace(/dd/g, p(d.getUTCDate())).replace(/d/g, d.getUTCDate())
      .replace(/mm/g, p(d.getUTCMonth() + 1)).replace(/m/g, d.getUTCMonth() + 1)
      .replace(/hh/g, p(d.getUTCHours())).replace(/:mm/g, ':' + p(d.getUTCMinutes()));
  }
  if (f.includes('%')) {
    const dec = (f.split('.')[1] || '').replace(/[^0]/g, '').length;
    return (v * 100).toFixed(dec) + '%';
  }
  const parts = f.split(';');
  let part = v < 0 && parts[1] ? parts[1] : parts[0];
  const red = /\[Red\]/i.test(part);
  part = part.replace(/\[[^\]]*\]/g, '').replace(/\\(.)/g, '$1').replace(/"([^"]*)"/g, '$1')
    .replace(/_-/g, ' ').replace(/_./g, ' ').replace(/\*/g, '');
  const m = part.match(/[#0][#0,]*(\.[0#]+)?/);
  if (!m) return String(v);
  const dec = m[1] ? m[1].length - 1 : 0;
  const grouped = m[0].includes(',');
  const intDigits = (m[0].split('.')[0].match(/0/g) || []).length;
  let num = Math.abs(v).toFixed(dec);
  let [ip, fp] = num.split('.');
  if (intDigits > 1) ip = ip.padStart(intDigits, '0');
  if (grouped) ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  num = fp ? ip + '.' + fp : ip;
  let out = part.replace(m[0], num);
  if (v < 0 && !parts[1] && !out.includes('-')) out = '-' + out;
  out = out.trim();
  return red && v < 0 ? '\u0001' + out : out;
}
function displayValue(i, r, c) {
  const cell = cellOf(i, r, c);
  const v = computeCell(i, r, c);
  if (v && typeof v === 'object' && v.error) return ''; // file errors shown blank, documented
  if (typeof v === 'string' && /^#(REF|VALUE|NAME|DIV|N\/A)/.test(v)) return '';
  const st = styleOf(cell);
  const fmt = st ? st.fmt : null;
  if (typeof v === 'number') return fmtNumber(v, fmt);
  return v == null ? '' : String(v);
}
function isEditable(i, cell) {
  if (!cell) return false;
  const d = loaded[i];
  if (formulaOf(d, cell)) return false;
  const st = styleOf(cell);
  if (!st) return false;
  if (st.locked === 0) return true;
  const fill = st.fill && st.fill[0] ? st.fill[1] : null;
  return fill === '#ffff00' || fill === '#ffcc99';
}
/* ---------- style to CSS ---------- */
const BORDER_W = {0:'0',1:'1px solid',2:'2px solid',3:'1px dashed',4:'1px dotted',5:'3px solid',6:'3px double',7:'1px solid',8:'2px dashed',9:'2px dashed',10:'1px dashed',11:'2px dashed',12:'1px dashed',13:'2px dashed'};
function fontStack(name) {
  if (/Sakkal/i.test(name || '')) return "'Sakkal Majalla','Traditional Arabic','Noto Naskh Arabic',serif";
  if (/Traditional/i.test(name || '')) return "'Traditional Arabic','Sakkal Majalla','Noto Naskh Arabic',serif";
  if (/Arial/i.test(name || '')) return "Arial,'Segoe UI',Tahoma,sans-serif";
  if (/Calibri/i.test(name || '')) return "Calibri,'Segoe UI',Tahoma,sans-serif";
  return "'Tajawal','Segoe UI',Tahoma,sans-serif";
}
function cellCss(st, opts) {
  opts = opts || {};
  const scale = opts.scale || 1;
  let css = '';
  if (!st) return css;
  const [fname, fsize, bold, italic, fcolor, underline, strike] = st.font;
  css += `font-family:${fontStack(fname)};font-size:${Math.max(7, (fsize || 11) * 1.333 * scale)}px;`;
  if (bold) css += 'font-weight:700;';
  if (italic) css += 'font-style:italic;';
  if (underline || strike) css += `text-decoration:${underline ? 'underline' : ''} ${strike ? 'line-through' : ''};`;
  let color = fcolor || '#000';
  let fill = st.fill && st.fill[0] ? st.fill[1] : null;
  if (opts.bw) { color = '#000'; fill = null; }
  else if (opts.inputTheme) {
    if (fill === '#ffff00') fill = '#fff3b3';
    else if (fill === '#ffcc99') fill = '#fdeeda';
    else if (fill && fill !== '#ffffff') fill = lighten(fill);
    if (color === '#ffffff' && (!fill || fill === '#ffffff')) color = '#102a4c';
  }
  css += `color:${color};`;
  if (fill && fill !== '#ffffff') css += `background:${fill};`;
  else if (opts.inputTheme && opts.editable) css += 'background:#fff8d6;';
  // Amin's standing rule: only the black borders really drawn in the
  // Excel file, every box one connected closed frame, no stray or
  // doubled vertical lines, no phantom grid. In an RTL sheet Excel
  // displays left/right borders swapped; drawing them unswapped put
  // the frame lines beside the labels instead of at the box edges
  // (Fiche de versement double verticals). Swap them back.
  const sides = opts.rtl ? ['right','left','top','bottom'] : ['left','right','top','bottom'];
  st.border.slice(0, 4).forEach((b, j) => {
    // Dotted borders (style 4) are the stray/phantom lines Amin ordered
    // deleted (e.g. the dotted vertical between the two Fiche copies);
    // only the solid black frame lines drawn in the file are rendered.
    if (b[0] && b[0] !== 4) css += `border-${sides[j]}:${BORDER_W[b[0]] || '1px solid'} ${opts.bw ? '#000' : (b[1] || '#000')};`;
  });
  const [ha, va, wrap, rot, indent, shrink] = st.align;
  const ham = {1:'left',2:'center',3:'right',5:'justify',6:'center',7:'justify'};
  if (ham[ha]) css += `text-align:${ham[ha]};`;
  else css += `text-align:${opts.isNumber ? 'left' : 'right'};`;
  const vam = {0:'flex-start',1:'center',2:'flex-end'};
  css += `display:flex;flex-direction:column;justify-content:${vam[va] || 'center'};`;
  if (indent) css += `padding-inline-start:${3 + indent * 10 * scale}px;`;
  return css;
}
function lighten(hex) {
  const n = parseInt(hex.slice(1), 16);
  let r = (n >> 16) & 255, g = (n >> 8) & 255, b = n & 255;
  r = Math.round(r + (255 - r) * .72); g = Math.round(g + (255 - g) * .72); b = Math.round(b + (255 - b) * .72);
  return `rgb(${r},${g},${b})`;
}
/* ---------- geometry & rendering ---------- */
function viewRange(d) {
  const kind = d.kind;
  if (d.i === 0) return [2, 0, 102, 16];                 // home / institution data
  if (d.i === 5) return [0, 0, 33, 20]; // أعمدة مساعدة بعيدة خارج الوثيقة
  if (d.i === 28) return [0, 0, 70, 19];
  if (d.i === 33) return [0, 0, 236, 16];
  if (d.i === 35) return [0, 0, 34, 26];                 // Fiche de versement: front, two copies
  if (d.i === 16) return [0, 0, 44, 8];                  // حالة التقارب: Arabic part, one page
  const INPUT_RANGE = {1:[0,0,90,24], 2:[1,0,1001,11], 3:[1,0,202,28], 6:[0,0,405,9]};
  if (INPUT_RANGE[d.i]) return INPUT_RANGE[d.i].slice();
  if (kind === 'doc' && d.print.area) return d.print.area.slice();
  if (kind === 'register' && d.print.area) return d.print.area.slice();
  if (kind === 'helper') return [0, 0, Math.min(d.content[2], 120), Math.min(d.content[3], 40)];
  const c = d.content.slice();
  if (kind === 'input') { c[0] = Math.min(c[0], 1); }
  return c;
}
function geometry(d, range, hideZero) {
  const [r1, c1, r2, c2] = range;
  const colMap = new Map(d.cols.map(x => [x[0], x]));
  const rowMap = new Map(d.rows.map(x => [x[0], x]));
  const colW = [], colX = [];
  let x = 0;
  for (let c = c1; c <= c2; c++) {
    const info = colMap.get(c);
    let w = info ? info[1] : d.defColPx;
    if (info && info[2]) w = 0;
    colW.push(w); colX.push(x); x += w;
  }
  const totalW = x;
  const rowH = [], rowY = [];
  let y = 0;
  const zeroRows = hideZero ? findZeroRows(d, range) : null;
  for (let r = r1; r <= r2; r++) {
    const info = rowMap.get(r);
    let h = info && info[1] ? info[1] : d.defRowPx;
    if (info && info[2]) h = 0;
    if (zeroRows && zeroRows.has(r)) h = 0;
    rowH.push(h); rowY.push(y); y += h;
  }
  // Fiche de versement positions are designed on the file's RTL sheet
  // (copy 1 right, copy 2 left, labels left of their values); only the
  // French text direction was wrong, fixed per-cell with direction:ltr.
  return { r1, c1, r2, c2, colW, colX, rowH, rowY, totalW, totalH: y, rtl: d.rtl };
}
function findZeroRows(d, range) {
  const [r1, c1, r2, c2] = range;
  const has = new Set();
  for (const cell of d.cells) {
    const [r, c] = cell;
    if (r < r1 || r > r2 || c < c1 || c > c2) continue;
    const v = computeCell(d.i, r, c);
    if (typeof v === 'string' && v.trim()) has.add(r);
    else if (typeof v === 'number' && v !== 0) has.add(r);
  }
  const zero = new Set();
  for (let r = r1 + 2; r <= r2; r++) if (!has.has(r)) zero.add(r);
  return zero;
}
function cellBox(geo, r, c, merge) {
  const rEnd = merge ? merge[2] : r, cEnd = merge ? merge[3] : c;
  let w = 0; for (let cc = c; cc <= cEnd; cc++) w += geo.colW[cc - geo.c1] || 0;
  let h = 0; for (let rr = r; rr <= rEnd; rr++) h += geo.rowH[rr - geo.r1] || 0;
  const xFromLeft = geo.rtl ? geo.totalW - (geo.colX[c - geo.c1] + w) : geo.colX[c - geo.c1];
  return { x: xFromLeft, y: geo.rowY[r - geo.r1], w, h };
}
function renderCellsHtml(d, geo, opts) {
  // opts: scale, bw, inputTheme, rowFrom,rowTo (pixel window), editable
  const scale = opts.scale || 1;
  const yMin = opts.yMin != null ? opts.yMin : -1e9;
  const yMax = opts.yMax != null ? opts.yMax : 1e9;
  let html = '';
  for (const cell of d.cells) {
    const [r, c] = cell;
    if (r < geo.r1 || r > geo.r2 || c < geo.c1 || c > geo.c2) continue;
    if (d.covered.has(r + ',' + c)) continue;
    const merge = d.mergeMap.get(r + ',' + c);
    const box = cellBox(geo, r, c, merge);
    if (box.w <= 0 || box.h <= 0) continue;
    if (box.y + box.h < yMin || box.y > yMax) continue;
    const st = styleOf(cell);
    const rawV = computeCell(d.i, r, c);
    const isNum = typeof rawV === 'number';
    let text = displayValue(d.i, r, c);
    let red = false;
    if (text.startsWith('\u0001')) { red = true; text = text.slice(1); }
    const editable = opts.editable && isEditable(d.i, cell);
    if (!opts.hajz && !text && !editable && !(st && (st.fill[0] || st.border.slice(0,4).some(b => b[0])))) continue;
    let wrap = st && st.align[2];
    // numbers never wrap in Excel: a numeric value wider than its cell
    // (e.g. 934 «القيمة الفصلية» 10,800.00) shrinks to fit on one line
    let numShrinkFs = null;
    if (isNum && text && st && box.w > 20) {
      const fs0 = (st.font[1] || 11) * 1.333;
      const est0 = text.length * fs0 * 0.58;
      if (est0 > box.w - 6) { wrap = false; numShrinkFs = Math.max(7, fs0 * (box.w - 8) / est0) * scale; }
    }
    const spill = !wrap && !merge && text && typeof rawV === 'string' && !(st && (st.fill[0] || st.border.slice(0,4).some(b => b[0])));
    const rot = st ? st.align[3] : 0;
    let css = `left:${box.x * scale}px;top:${box.y * scale}px;width:${box.w * scale}px;height:${box.h * scale}px;`;
    css += cellCss(st, { scale, bw: opts.bw, inputTheme: opts.inputTheme, editable, isNumber: isNum, rtl: geo.rtl });
    if (d.i === 35) css += 'direction:ltr;unicode-bidi:isolate;';
    if (merge) { // حدود الدمج الخارجية من كل خلايا النطاق
      // Outer borders of a merged frame are stored on the covered cells;
      // aggregate them so boxes close instead of opening (Fiche/تقارب).
      const outer = [null, null, null, null]; // left,right,top,bottom
      for (let rr = merge[0]; rr <= merge[2]; rr++) for (let cc = merge[1]; cc <= merge[3]; cc++) {
        const mc = cellOf(d.i, rr, cc); const ms = styleOf(mc);
        if (!ms) continue;
        const b = ms.border;
        if (cc === merge[1] && b[0][0]) outer[0] = b[0];
        if (cc === merge[3] && b[1][0]) outer[1] = b[1];
        if (rr === merge[0] && b[2][0]) outer[2] = b[2];
        if (rr === merge[2] && b[3][0]) outer[3] = b[3];
      }
      const sides = geo.rtl ? ['right','left','top','bottom'] : ['left','right','top','bottom'];
      outer.forEach((b, j) => {
        if (b && b[0] !== 4) css += `border-${sides[j]}:${BORDER_W[b[0]] || '1px solid'} ${opts.bw ? '#000' : (b[1] || '#000')};`;
      });
    }
    if (opts.hajz) {
      // Light table like the budget app panel: pale header, pale-yellow
      // inputs, light borders, one UI font. Data/formulas untouched.
      const isHead = r === geo.r1;
      const isAmt = (d.i === 2 && c === 3) || (d.i === 3 && c === 21);
      css += `font-family:'Tajawal','Segoe UI',Tahoma,sans-serif;font-size:${Math.max(10.5, 12.5 * scale)}px;line-height:1.15;`
        + `border:1px solid #dde5ee;color:${isHead ? '#23405e' : '#33475e'};`
        + `background:${isHead ? '#e8eef5' : editable ? '#fff8d6' : '#fff'};`
        + (!isNum ? 'white-space:normal;word-break:break-word;' : '')
        + (isHead ? 'font-weight:800;text-align:center;justify-content:center;white-space:normal;' : '')
        + (isAmt && !isHead ? 'font-weight:800;color:#102a4c;' : '');
    }
    if (red && !opts.bw) css += 'color:#c00000;';
    if (rot === 255) css += 'writing-mode:vertical-rl;';
    else if (rot) css += `transform:rotate(${-rot}deg);`;
    const link = cell[5];
    if (spill) {
      // overflow only into empty neighbours, as Excel does
      let extra = 0;
      const dir = geo.rtl ? 1 : -1;
      for (let cc = c + dir; cc >= geo.c1 && cc <= geo.c2; cc += dir) {
        const nb = cellOf(d.i, r, cc);
        if (nb && displayValue(d.i, r, cc)) break;
        extra += geo.colW[cc - geo.c1] || 0;
        if (extra > box.w * 3) break;
      }
      const w2 = (box.w + extra) * scale;
      css = css.replace(/width:[^;]+;/, `width:${w2}px;`);
      if (geo.rtl) css = css.replace(/left:[^;]+;/, `left:${(box.x + box.w) * scale - w2}px;`);
      css += 'overflow:hidden;z-index:3;';
    } else if (numShrinkFs) {
      css = css.replace(/font-size:[^;]+;/, `font-size:${numShrinkFs}px;`);
    } else if (!wrap && text && st) {
      // shrink long text to fit its cell instead of clipping mid-word
      const fs = (st.font[1] || 11) * 1.333;
      const est = text.length * fs * 0.55;
      if (est > box.w && box.w > 20) {
        const nfs = Math.max(7, fs * box.w / est) * scale;
        css = css.replace(/font-size:[^;]+;/, `font-size:${nfs}px;`);
      }
    }
    // Numbers must show complete, decimals included: the file's font
    // (14pt in a 21-23px row) with line-height 1.25 overflowed its box
    // and overflow:hidden cut the digits in half (حالة التقارب totals
    // 0.00, amounts, dates; Fiche account/0.00). Fit the font to the
    // box height and centre it, without touching values or layout.
    const numLike = !!text && /^-?[\d\s.,\/-]+$/.test(text.trim());
    // numeric cells get the fit cap even when the file flags them wrap
    // (row numbers in تعويض الكهرباء / طلب تحويل حوالة overflowed their rows)
    if (text && (numLike || !wrap)) {
      const fsM = [...css.matchAll(/font-size:([\d.]+)px/g)];
      const fsNow = fsM.length ? Number(fsM[fsM.length - 1][1]) : 0;
      if (numLike) {
        css += 'line-height:1.02;justify-content:center;white-space:nowrap;';
        // Sakkal/Traditional fall back to Noto Naskh here, whose digit
        // line box is ~1.45em: cap harder so digits are never cut.
        const arabicFont = st && /Sakkal|Traditional/i.test(st.font[0] || '');
        const cap = box.h * scale * (arabicFont ? 0.58 : 0.80);
        if (fsNow > cap) css += `font-size:${Math.max(4.5, cap)}px;`;
      } else {
        css += 'line-height:1.08;';
        const cap = box.h * scale * 0.88;
        if (fsNow > cap && box.h * scale >= 12) css += `font-size:${Math.max(7, cap)}px;`;
      }
    }
    html += `<div class="cell${wrap ? '' : ' nowrap'}${editable ? ' editable' : ''}" data-r="${r}" data-c="${c}" style="${css}"${link ? ` data-link="${esc(link)}"` : ''}>${esc(text)}</div>`;
  }
  // shapes overlay (buttons, stamps, text boxes) if extracted
  if (window.SHAPES && window.SHAPES[d.i]) {
    for (const sh of window.SHAPES[d.i]) html += shapeHtml(d, geo, sh, opts);
  }
  return html;
}
function shapeHtml(d, geo, sh, opts) {
  const scale = opts.scale || 1;
  if (sh.pic === 7) return ''; // صورة زر الطباعة في الملف، ليست من الوثيقة
  if (sh.type && sh.type.includes('Group') && !sh.pic && !sh.text) return '';
  if (sh.r2 < geo.r1 || sh.r1 > geo.r2 || sh.c2 < geo.c1 || sh.c1 > geo.c2) return '';
  const xAt = cFrac => {
    const c = Math.floor(cFrac);
    if (c < geo.c1) return 0;
    if (c > geo.c2) return geo.totalW;
    return geo.colX[c - geo.c1] + (cFrac - c) * (geo.colW[c - geo.c1] || 0);
  };
  const yAt = rFrac => {
    const r = Math.floor(rFrac);
    if (r < geo.r1) return 0;
    if (r > geo.r2) return geo.totalH;
    return geo.rowY[r - geo.r1] + (rFrac - r) * (geo.rowH[r - geo.r1] || 0);
  };
  let x1 = xAt(sh.c1), x2 = xAt(sh.c2);
  const y1 = yAt(sh.r1), y2 = yAt(sh.r2);
  if (geo.rtl) { const t = geo.totalW - x2; x2 = geo.totalW - x1; x1 = t; }
  const w = x2 - x1, h = y2 - y1;
  if (w <= 1 || h <= 1) return '';
  if (opts.yMin != null && (y2 < opts.yMin || y1 > opts.yMax)) return '';
  let css = `left:${x1 * scale}px;top:${y1 * scale}px;width:${w * scale}px;height:${h * scale}px;`;
  if (sh.pic) {
    const ext = sh.pic === 11 ? 'png' : 'jpg';
    return `<img class="shape" src="media/blip${sh.pic}.${ext}" alt="" style="${css}object-fit:contain;${opts.bw ? 'filter:grayscale(1);' : ''}">`;
  }
  if (sh.fill && !opts.bw && sh.fill !== '#FFFFFF') css += `background:${sh.fill};`;
  if (sh.line) css += `border:1px solid ${opts.bw ? '#000' : sh.line};`;
  if (/Star|Oval|RoundRectangle/.test(sh.type || '')) css += 'border-radius:50%;';
  // DownArrow shapes in the file render as a black blob over the
  // certification text (حالة التقارب total line); they are not part
  // of the official document frame, so they are not drawn.
  if (/DownArrow/.test(sh.type || '')) return '';
  if (sh.fontSize) {
    const fit = Math.min(sh.fontSize * 1.333, h * 0.85, (sh.text ? w / Math.max(4, sh.text.length * 0.42) : 999));
    css += `font-size:${Math.max(7, fit * scale)}px;`;
  }
  if (sh.bold) css += 'font-weight:700;';
  if (sh.color && !opts.bw) css += `color:${sh.color};`;
  if (sh.rot) css += `transform:rotate(${sh.rot}deg);`;
  css += `font-family:${fontStack(sh.font)};white-space:pre-wrap;`;
  return `<div class="shape" style="${css}">${esc(sh.text || '')}</div>`;
}
function controlsFor(d) {
  // editable cells outside the print area (selectors: رقم الحوالة، التاريخ...) with labels
  if (!d.print.area || d.kind === 'input' || d.kind === 'home') return [];
  const [pr1, pc1, pr2, pc2] = d.print.area;
  const out = [];
  for (const cell of d.cells) {
    const [r, c] = cell;
    if (r >= pr1 && r <= pr2 && c >= pc1 && c <= pc2) continue;
    if (r > pr2 + 4 && c > pc2) continue;
    if (!isEditable(d.i, cell)) continue;
    // find label: nearest text cell in same row within 6 cols, or above
    let label = '';
    for (let cc = c + 1; cc <= c + 6 && !label; cc++) {
      const t = displayValue(d.i, r, cc);
      if (t && isNaN(Number(t))) label = t;
    }
    for (let cc = c - 1; cc >= Math.max(0, c - 6) && !label; cc--) {
      const t = displayValue(d.i, r, cc);
      if (t && isNaN(Number(t))) label = t;
    }
    if (!label) {
      const t = displayValue(d.i, r - 1, c);
      if (t && isNaN(Number(t))) label = t;
    }
    const lab = (label || ('خانة ' + (r + 1) + '/' + (c + 1))).slice(0, 60);
    if (out.some(o => o.label === lab)) continue;
    out.push({ r, c, label: lab });
    if (out.length >= 18) break;
  }
  const seen = new Set();
  return out.filter(c => {
    if (!/أدخل|رقم|تاريخ|اختر|عدد/.test(c.label)) return false;
    const k = c.label + '|' + c.value;
    if (seen.has(k)) return false;
    seen.add(k); return true;
  }).slice(0, 6);
}
/* ---------- navigation ---------- */
function norm(s) {
  return String(s).replace(/[إأآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/[\u064b-\u0652]/g, '').trim();
}
function buildNav(filter) {
  const nav = $('#nav');
  let html = `<button class="nav-item${current === -1 ? ' active' : ''}" data-open="-1">الرئيسية</button>`;
  for (const sec of M.sections) {
    const items = sec.sheets.filter(i => !filter || norm(M.sheets[i].display).includes(norm(filter)) || norm(M.sheets[i].name).includes(norm(filter)));
    if (!items.length) continue;
    html += `<div class="nav-sec"><div class="nav-sec-title"><span>${esc(sec.title)}</span><span class="cnt">${sec.sheets.length}</span></div>`;
    for (const i of items) {
      const s = M.sheets[i];
      html += `<button class="nav-item${current === i ? ' active' : ''}" data-open="${i}">${esc(s.display)}</button>`;
    }
    html += '</div>';
  }
  nav.innerHTML = html;
  nav.querySelectorAll('[data-open]').forEach(b => b.onclick = () => {
    $('#sidebar').classList.remove('open');
    const i = Number(b.dataset.open);
    if (i === -1) showHome(); else openSheet(i);
  });
}
function setTopActions(html) { $('#top-actions').innerHTML = html; }
async function showHome() {
  current = -1; buildNav($('#search').value);
  $('#crumb').textContent = 'الرئيسية';
  setTopActions(`<button class="tbtn gold" id="ta-inst">معطيات المؤسسة</button>
    <button class="tbtn" id="ta-export">تصدير نسخة</button>
    <button class="tbtn white" id="ta-import">استيراد</button>
    <button class="tbtn white" id="ta-reset">إعادة للأصلي</button>`);
  $('#ta-inst').onclick = showInstModal;
  $('#ta-export').onclick = exportData;
  $('#ta-import').onclick = () => $('#import-file').click();
  $('#ta-reset').onclick = resetData;
  await Promise.all([loadSheet(0), loadSheet(2), loadSheet(3)]);
  const val = (r, c) => displayValue(0, r, c);
  const inst = [val(4, 7), val(4, 8)].filter(Boolean).join(' ');
  const year = val(2, 12) || '2026';
  let html = `<div id="homePanel"><div class="panelCard">
    <div id="homeHead">
      <div id="homeTitle"><b>مكتب المحاسب</b><small>السنة المالية ${esc(year)} — السنة الدراسية ${esc(val(2, 14))}</small></div>
      <div id="homeTools">
        <button id="homeInst" class="gold"><span class="pIco">◈</span><span>معطيات المؤسسة</span></button>
        <button data-go="2"><span>حجز الإيرادات</span></button>
        <button data-go="3"><span>حجز النفقات</span></button>
        <button data-go="group"><span class="pIco">⎙</span><span>طباعة المجموعة المتتالية</span></button>
        <button id="homeExport"><span>تصدير نسخة</span></button>
        <button id="homeImport"><span>استيراد</span></button>
        <button id="homeReset"><span>إعادة للأصلي</span></button>
      </div>
    </div>
    <div id="homeStats"><span class="hajzStrip" id="homeStrip">${hajzStatsHtml()}</span></div>
    <div id="homeBody">
      <div class="home-inst">
        <div class="hi-name">${esc(inst || 'المؤسسة')}</div>
        <div class="hi-meta">مديرية التربية لولاية ${esc(val(4, 4))} — بلدية ${esc(val(4, 11))}</div>
        <div class="hi-grid">
          <span><small>الرقم الميكانوغرافي</small><b class="ltr">${esc(val(2, 16))}</b></span>
          <span><small>رقم حساب الخزينة</small><b class="ltr acct">${esc(val(6, 7))}</b></span>
          <span><small>السنة المالية</small><b class="ltr">${esc(year)}</b></span>
          <span><small>السنة الدراسية</small><b class="ltr">${esc(val(2, 14))}</b></span>
          <span><small>نوع الميزانية</small><b>${esc(val(7, 4))}</b></span>
          <span><small>فوائض الميزانية للسنة السابقة</small><b class="ltr">${esc(fmtNumber(Number(computeCell(0, 6, 16)) || 0, '#,##0.00'))}</b></span>
        </div>
      </div>
      <div class="home-search"><input id="homeSearch" type="search" placeholder="بحث عن وثيقة أو سجل…" autocomplete="off">
        <span class="home-note">ابدأ بمعطيات المؤسسة ثم حجز الإيرادات والنفقات؛ الوثائق والسجلات تحسب آلياً. الحفظ محلي في هذا المتصفح فقط.</span></div>
      <div class="home-quick" id="homeQuick"><span class="hq-title">الأكثر استعمالاً</span><div class="hq-links">`;
  for (const i of [2, 3, 4, 32, 16, 18]) html += `<button data-go="${i}">${esc(M.sheets[i].display)}</button>`;
  html += `</div></div>
      <div class="home-sections">`;
  M.sections.forEach((sec, si) => {
    html += `<div class="home-sec${si === 1 ? ' sec-input' : ''}" data-sec="${esc(sec.title)}"><h2>${esc(sec.title)}<span class="cnt">${sec.sheets.length}</span></h2><div class="home-links">`;
    for (const i of sec.sheets) html += `<button${si === 1 ? ' class="inp"' : ''} data-go="${i}" data-name="${esc(norm(M.sheets[i].display) + ' ' + norm(M.sheets[i].name))}">${esc(M.sheets[i].display)}</button>`;
    html += '</div></div>';
  });
  html += `</div></div>
    <div id="homeStatus">الأقسام التسعة والوثائق الـ41 — اضغط أي وثيقة لفتحها، والطباعة للوثيقة وحدها أسود على أبيض.</div>
  </div></div>`;
  $('#view').innerHTML = html;
  $('#homeInst').onclick = showInstModal;
  $('#homeExport').onclick = exportData;
  $('#homeImport').onclick = () => $('#import-file').click();
  $('#homeReset').onclick = resetData;
  $('#view').querySelectorAll('[data-go]').forEach(b => b.onclick = () => {
    const g = b.dataset.go;
    if (g === 'group') printGroup();
    else openSheet(Number(g));
  });
  $('#homeSearch').oninput = e => {
    const q = norm(e.target.value);
    const quick = $('#homeQuick'); if (quick) quick.style.display = q ? 'none' : '';
    $('#view').querySelectorAll('.home-sec').forEach(secEl => {
      let visible = 0;
      secEl.querySelectorAll('[data-go]').forEach(b => {
        const show = !q || b.dataset.name.includes(q);
        b.style.display = show ? '' : 'none';
        if (show) visible++;
      });
      secEl.style.display = visible ? '' : 'none';
    });
  };
}
/* ---------- hajz panel (design of the budget app, Amin 2026-12-28) ---------- */
function hajzSum(i, col) {
  const d = loaded[i]; if (!d) return 0;
  let s = 0;
  for (const cell of d.cells) {
    if (cell[1] !== col || cell[0] < 2) continue;
    const v = computeCell(i, cell[0], col);
    if (typeof v === 'number' && isFinite(v)) s += v;
  }
  return s;
}
function hajzStatsHtml() {
  const rev = hajzSum(2, 3);    // حجز الايرادات: مجموع عمود «المبلغ» D
  const exp = hajzSum(3, 21);   // حجز النفقات: مجموع «المبلغ الاجمالي للحوالة» V
  const diff = rev - exp;
  const cov = exp > 0 ? Math.round(rev / exp * 100) : (rev > 0 ? 100 : 0);
  const deg = Math.min(cov, 100) * 3.6;
  const num = v => fmtNumber(v, '#,##0.00');
  return `<span class="hsDonut" style="background:conic-gradient(#2e7d32 ${deg}deg,#dfe7f0 ${deg}deg)"><span>${cov}%<small>تغطية</small></span></span>
    <span class="hsItem rev"><small>الإيرادات المحجوزة</small><b>${num(rev)}</b></span>
    <span class="hsItem exp"><small>النفقات المحجوزة</small><b>${num(exp)}</b></span>
    <span class="hsItem diff ${diff < 0 ? 'neg' : 'pos'}"><small>الفرق <em class="hsState ${diff < 0 ? 'warn' : 'ok'}">${diff < 0 ? 'النفقات أكبر' : 'الإيرادات تغطي النفقات'}</em></small><b>${num(diff)}</b></span>`;
}
async function fiscalYear() {
  const d = await loadSheet(0);
  return displayValue(0, 2, 12) || '2026';
}
/* ---------- sheet view ---------- */
async function openSheet(i) {
  current = i; buildNav($('#search').value);
  const meta = M.sheets[i];
  $('#crumb').textContent = meta.display;
  $('#view').innerHTML = '<div class="note">جارٍ فتح الورقة…</div>';
  const d = await loadSheet(i);
  loadDeps(i).then(() => { if (current === i && loaded[i] && loaded[i].kind !== 'help') renderGrid(loaded[i]); });
  viewState = { scale: 1, fit: true, hideZero: false, selected: null };
  const sec = M.sections.find(s => s.sheets.includes(i));
  const pos = sec ? sec.sheets.indexOf(i) : -1;
  setTopActions('');
  if (d.kind === 'help') { renderHelp(d); return; }
  if (i === 2 || i === 3) { await renderHajzPanel(d, sec, pos); return; }
  const controls = controlsFor(d);
  const kindLabel = {input:'ورقة حجز وإدخال — الخانات الصفراء قابلة للكتابة', doc:'وثيقة رسمية كما في الملف', register:'سجل — يحسب من أوراق الحجز', home:'معطيات المؤسسة والحجز العام', helper:'محرك حساب مساعد — للمعاينة، لا يُطبع'}[d.kind] || '';
  $('#view').innerHTML = `<div id="docPanel"><div class="panelCard">
    <div id="docHead">
      <div id="docTitle"><b>${esc(d.display)}</b><small>${esc(kindLabel)}${d.hiddenInFile ? ' — مخفية في الملف الأصلي' : ''}</small></div>
      <div id="docTools">
        <button id="ta-home" class="backBtn"><span>عودة</span><span class="pIco">➜</span></button>
        ${pos > 0 ? '<button id="ta-prev"><span>‹</span><span>السابق</span></button>' : ''}
        ${sec && pos < sec.sheets.length - 1 ? '<button id="ta-next"><span>التالي</span><span>›</span></button>' : ''}
        <button id="ta-zero"><span>إخفاء الصفوف المنعدمة</span></button>
        <button id="ta-zout"><span>−</span><span>تصغير</span></button>
        <span id="docZoomLbl"></span>
        <button id="ta-zin"><span>تكبير</span><span>+</span></button>
        <button id="ta-print" class="printBtn"><span class="pIco">⎙</span><span>طباعة</span></button>
      </div>
    </div>
    ${i === 1 ? `<div class="controls">
      <button class="tbtn" data-sub="rev">جدول الإيرادات</button>
      <button class="tbtn" data-sub="exp">جدول النفقات</button>
      <button class="tbtn white" data-sub="all">الجدولان معاً</button></div>` : ''}
    ${i === 35 ? `<div class="controls">
      <button class="tbtn" data-sub="front">وجه الوثيقة — نسختان</button>
      <button class="tbtn white" data-sub="verso">التفصيل — الظهر</button></div>` : ''}
    ${i === 16 ? `<div class="controls">
      <button class="tbtn" data-sub="ar">الحالة بالعربية</button>
      <button class="tbtn white" data-sub="fr">État en français</button></div>` : ''}
    ${controls.length ? `<div class="controls">${controls.map(ct =>
      `<label class="ctl">${esc(ct.label)} <input data-ctl="${ct.r},${ct.c}" value="${esc(displayValue(i, ct.r, ct.c))}"></label>`).join('')}</div>` : ''}
    <div class="grid-scroll panel-scroll" id="grid-scroll"><div class="grid-inner" id="grid-inner"></div></div>
    <div class="pager" id="pager"></div>
  </div></div>`;
  $('#ta-home').onclick = showHome;
  if ($('#ta-prev')) $('#ta-prev').onclick = () => openSheet(sec.sheets[pos - 1]);
  if ($('#ta-next')) $('#ta-next').onclick = () => openSheet(sec.sheets[pos + 1]);
  $('#ta-zin').onclick = () => { viewState.fit = false; viewState.scale = Math.min(2.5, viewState.scale * 1.2); renderGrid(d); };
  $('#ta-zout').onclick = () => { viewState.fit = false; viewState.scale = Math.max(.15, viewState.scale / 1.2); renderGrid(d); };
  $('#ta-zero').onclick = e => {
    viewState.hideZero = !viewState.hideZero;
    e.currentTarget.classList.toggle('on', viewState.hideZero);
    renderGrid(d);
  };
  $('#ta-print').onclick = () => printSheet(i);
  $('#view').querySelectorAll('[data-sub]').forEach(b => b.onclick = () => {
    const s = b.dataset.sub;
    viewState.subRange = s === 'rev' ? [0,0,90,7] : s === 'exp' ? [0,9,90,24]
      : s === 'front' ? [0,0,34,26] : s === 'verso' ? [37,0,68,26]
      : s === 'ar' ? [0,0,44,8] : s === 'fr' ? [45,0,94,8] : null;
    viewState.fit = true;
    renderGrid(d);
  });
  $('#view').querySelectorAll('[data-ctl]').forEach(inp => {
    inp.onchange = async () => {
      const [r, c] = inp.dataset.ctl.split(',').map(Number);
      await loadDeps(i);
      setCell(i, r, c, parseInput(inp.value));
      renderGrid(d);
    };
  });
  renderGrid(d);
}
async function renderHajzPanel(d, sec, pos) {
  const i = d.i, other = i === 2 ? 3 : 2;
  await Promise.all([loadSheet(2), loadSheet(3)]);
  const year = await fiscalYear();
  $('#view').innerHTML = `<div id="sheetPanel"><div class="panelCard">
    <div id="panelHead">
      <div id="panelTitle"><b>${esc(d.display)}</b><small>السنة المالية ${esc(year)}</small></div>
      <div id="panelTools">
        <button id="panelClose" class="backBtn" title="عودة إلى الرئيسية"><span>عودة</span><span class="pIco">➜</span></button>
        ${pos > 0 ? '<button id="panelPrev"><span>‹</span><span>السابق</span></button>' : ''}
        ${sec && pos < sec.sheets.length - 1 ? '<button id="panelNext"><span>التالي</span><span>›</span></button>' : ''}
        <button id="panelPrint"><span class="pIco">⎙</span><span>طباعة</span></button>
        <button id="panelZoomOut"><span>−</span><span>تصغير</span></button>
        <span id="panelZoomLbl"></span>
        <button id="panelZoomIn"><span>تكبير</span><span>+</span></button>
        <button id="panelOther" class="gold"><span class="pIco">⇄</span><span>${other === 3 ? 'النفقات' : 'الإيرادات'}</span></button>
      </div>
    </div>
    <div id="panelStats"><span class="hajzStrip" id="hajzStrip">${hajzStatsHtml()}</span></div>
    <div class="grid-scroll panel-scroll" id="grid-scroll"><div class="grid-inner" id="grid-inner"></div></div>
    <div id="panelStatus">ورقة «${esc(d.display)}» — الخانات الصفراء الشاحبة قابلة للإدخال كما في ملف الإكسل، كل الأعمدة الأصلية ظاهرة، وعند التكبير يبقى التمرير متاحاً. الطباعة للجدول فقط.</div>
    <div class="pager" id="pager" hidden></div>
  </div></div>`;
  $('#panelClose').onclick = showHome;
  if ($('#panelPrev')) $('#panelPrev').onclick = () => openSheet(sec.sheets[pos - 1]);
  if ($('#panelNext')) $('#panelNext').onclick = () => openSheet(sec.sheets[pos + 1]);
  $('#panelPrint').onclick = () => printSheet(i);
  $('#panelOther').onclick = () => openSheet(other);
  $('#panelZoomIn').onclick = () => { viewState.fit = false; viewState.scale = Math.min(2.5, viewState.scale * 1.2); renderGrid(d); };
  $('#panelZoomOut').onclick = () => { viewState.fit = false; viewState.scale = Math.max(.15, viewState.scale / 1.2); renderGrid(d); };
  renderGrid(d);
}
function parseInput(s) {
  s = String(s).trim();
  if (s === '') return '';
  const n = Number(s.replace(/\s/g, '').replace(',', '.'));
  if (!isNaN(n) && /^-?[\d\s.,]+$/.test(s)) return n;
  const dm = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/);
  if (dm) return Math.round(Date.UTC(+dm[3], +dm[2] - 1, +dm[1]) / 86400000) + 25569;
  const ym = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (ym) return Math.round(Date.UTC(+ym[1], +ym[2] - 1, +ym[3]) / 86400000) + 25569;
  return s;
}
let gridCtx = null;
function renderGrid(d) {
  const scroll = $('#grid-scroll'), inner = $('#grid-inner');
  if (!scroll || !inner) return;
  const range = viewState.subRange || viewRange(d);
  const geo = geometry(d, range, viewState.hideZero);
  const availW = Math.max(320, scroll.clientWidth - 8);
  const isHajz = d.i === 2 || d.i === 3;
  const pageFit = d.i === 16 || d.i === 35; // whole A4 page visible, coordinated fonts
  if (viewState.fit) {
    viewState.scale = Math.min(1.2, availW / Math.max(geo.totalW, 1));
    if (isHajz) viewState.scale = Math.max(viewState.scale, 0.72); // scroll sideways instead of shrinking text
    else if (d.kind === 'register' || d.kind === 'input') viewState.scale = Math.max(viewState.scale, 0.72);
    else if (d.kind !== 'doc') viewState.scale = Math.max(viewState.scale, 0.5);
    if (pageFit) {
      // Original file proportions: cap the zoom so title/amounts keep
      // their file sizes relative to the text (was 133% and distorted).
      viewState.scale = Math.min(viewState.scale, 1.2); // wide as possible (Amin 2026-12-28), uniform scale keeps proportions
      // On a phone, scroll sideways instead of crushing the page so
      // small that its numbers are cut in half.
      if (availW < 560) viewState.scale = Math.max(viewState.scale, 0.55);
    }
  }
  const strip = $('#hajzStrip');
  if (strip && isHajz) strip.innerHTML = hajzStatsHtml();
  const zl = $('#panelZoomLbl');
  if (zl) zl.textContent = Math.round(viewState.scale * 100) + '%';
  const dzl = $('#docZoomLbl'); if (dzl) dzl.textContent = Math.round(viewState.scale * 100) + '%';
  const scale = viewState.scale;
  inner.style.width = geo.totalW * scale + 'px';
  inner.style.height = geo.totalH * scale + 'px';
  gridCtx = { d, geo, scale };
  const draw = () => {
    const yMin = scroll.scrollTop / scale - 300, yMax = (scroll.scrollTop + scroll.clientHeight) / scale + 300;
    inner.innerHTML = renderCellsHtml(d, geo, {
      scale, yMin, yMax, editable: true, hajz: isHajz,
      inputTheme: d.kind === 'input' || d.kind === 'home' || d.kind === 'register',
    });
    bindCells(d, geo, scale);
  };
  draw();
  let ticking = false;
  scroll.onscroll = () => {
    if (ticking) return; ticking = true;
    requestAnimationFrame(() => { ticking = false; if (gridCtx && gridCtx.d === d) draw(); });
  };
  const rowsVisible = geo.rowH.filter(h => h > 0).length;
  $('#pager').innerHTML = `<span>الأسطر الظاهرة: ${rowsVisible} من ${geo.r2 - geo.r1 + 1}</span>
    <span>المقياس: ${Math.round(scale * 100)}%</span>
    <span>${d.kind === 'doc' ? 'الطباعة أسود على أبيض، الوثيقة فقط' : 'اضغط على خانة صفراء للكتابة فيها'}</span>`;
}
function bindCells(d, geo, scale) {
  const inner = $('#grid-inner');
  inner.querySelectorAll('.cell.editable').forEach(el => {
    el.onclick = () => startEdit(d, geo, scale, Number(el.dataset.r), Number(el.dataset.c), el);
  });
  inner.querySelectorAll('.cell[data-link]').forEach(el => {
    el.style.cursor = 'pointer';
    el.onclick = () => {
      const link = el.dataset.link;
      const m = link.match(/^#'?([^'!]+)'?!/);
      if (m) {
        const idx = sheetByName[m[1].trim()];
        if (idx != null) openSheet(idx);
      }
    };
  });
  inner.querySelectorAll('.shape.btn').forEach(el => {
    el.onclick = () => shapeAction(d, el.dataset.shape, el.dataset.macro);
  });
}
function shapeAction(d, text, macro) {
  const t = (text || '') + ' ' + (macro || '');
  if (/إخفاء|اظهار|إظهار|hide/i.test(t)) { $('#ta-zero') && $('#ta-zero').click(); return; }
  if (/طباعة|print/i.test(t)) { printSheet(d.i); return; }
  if (/رئيسية|رجوع|home/i.test(t)) { showHome(); return; }
  for (const s of M.sheets) if (t.includes(s.name) || t.includes(s.display)) { openSheet(s.i); return; }
}
function startEdit(d, geo, scale, r, c, el) {
  const inner = $('#grid-inner');
  inner.querySelectorAll('.cell-editor').forEach(x => x.remove());
  const merge = d.mergeMap.get(r + ',' + c);
  const box = cellBox(geo, r, c, merge);
  const inp = document.createElement('input');
  inp.className = 'cell-editor';
  inp.style.cssText = `left:${box.x * scale}px;top:${box.y * scale}px;width:${Math.max(box.w * scale, 90)}px;height:${Math.max(box.h * scale, 30)}px;font-size:${Math.max(13, 14 * scale)}px`;
  const cur = computeCell(d.i, r, c);
  const st = styleOf(cellOf(d.i, r, c));
  if (typeof cur === 'number' && st && /yyyy|dd/.test(st.fmt || '') && cur >= 1) {
    const dt = serialToDate(cur);
    inp.value = dt.toISOString().slice(0, 10);
  } else inp.value = cur == null ? '' : cur;
  inner.appendChild(inp);
  inp.focus(); inp.select();
  let done = false;
  const commit = async (move) => {
    if (done) return; done = true;
    await loadDeps(d.i);
    setCell(d.i, r, c, parseInput(inp.value));
    inp.remove();
    renderGrid(d);
    if (move) {
      const nr = r + (move === 'down' ? 1 : move === 'up' ? -1 : 0);
      const nc = c + (move === 'left' ? 1 : move === 'right' ? -1 : 0);
      const target = document.querySelector(`.cell.editable[data-r="${nr}"][data-c="${nc}"]`);
      if (target) target.click();
    }
  };
  inp.onkeydown = e => {
    if (e.key === 'Enter') commit(e.shiftKey ? 'up' : 'down');
    else if (e.key === 'Tab') { e.preventDefault(); commit('left'); }
    else if (e.key === 'ArrowDown') commit('down');
    else if (e.key === 'ArrowUp') commit('up');
    else if (e.key === 'Escape') { done = true; inp.remove(); }
  };
  inp.onblur = () => commit(null);
}
/* ---------- institution data ---------- */
const INST_FIELDS = [
  ['السنة المالية', 2, 12, 'number'], ['السنة الدراسية', 2, 14, 'text'], ['الرقم الميكانوغرافي', 2, 16, 'text'],
  ['قانون المالية رقم', 3, 3, 'text'], ['مؤرخ في', 3, 5, 'text'],
  ['المرسوم التنفيذي رقم', 3, 9, 'text'], ['مؤرخ في (المرسوم)', 3, 11, 'text'],
  ['عنوان المؤسسة', 3, 15, 'text'],
  ['الولاية (مديرية التربية)', 4, 4, 'text'], ['نوع المؤسسة', 4, 7, 'text'], ['اسم المؤسسة', 4, 8, 'text'],
  ['البلدية', 4, 11, 'text'], ['اسم العون المحاسب', 4, 15, 'text'], ['اسم العون المحاسب (فرنسية)', 4, 16, 'text'],
  ['الدائرة', 5, 4, 'text'], ['اسم المؤسسة (فرنسية)', 5, 8, 'text'], ['البلدية (فرنسية)', 5, 11, 'text'],
  ['الخزينة الجهوية لولاية', 6, 4, 'text'], ['رقم حساب الخزينة', 6, 7, 'text'], ['رقم الهاتف', 6, 10, 'text'],
  ['مبلغ فوائض الميزانية للسنة السابقة', 6, 16, 'number'],
  ['نوع الميزانية', 7, 4, 'text'], ['النقود في الصندوق للسنة السابقة', 7, 16, 'number'],
  ['اسم الآمر بالصرف', 8, 10, 'text'],
];
async function showInstModal() {
  const d = await loadSheet(0);
  const root = $('#modal-root');
  root.innerHTML = `<div class="modal-back"><div class="modal">
    <div class="modal-head"><h2>معطيات المؤسسة</h2>
    <div class="sub">السنة المالية ${esc(displayValue(0, 2, 12))} — تُحفظ محلياً في هذا المتصفح فقط، وتنعكس آلياً في كل الوثائق والسجلات.</div></div>
    <div class="modal-body"><div class="form-grid">${INST_FIELDS.map(([label, r, c, type], j) =>
      `<div class="field"><label>${esc(label)}</label><input data-f="${j}" type="${type}" dir="${/^[\d\s\-\/\.]+$/.test(displayValue(0, r, c)) || /^[A-Za-z]/.test(displayValue(0, r, c)) ? 'ltr' : 'rtl'}" value="${esc(displayValue(0, r, c))}"></div>`).join('')}
    </div></div>
    <div class="modal-actions">
      <button class="tbtn gold" id="inst-save">حفظ</button>
      <button class="tbtn" id="inst-open">فتح الصفحة الرئيسية كاملة</button>
      <button class="tbtn white" id="inst-close">إغلاق</button>
    </div></div></div>`;
  const close = () => { root.innerHTML = ''; };
  $('#inst-close').onclick = close;
  root.querySelector('.modal-back').onclick = e => { if (e.target.classList.contains('modal-back')) close(); };
  $('#inst-open').onclick = () => { close(); openSheet(0); };
  $('#inst-save').onclick = async () => {
    await loadDeps(0);
    root.querySelectorAll('[data-f]').forEach(inp => {
      const [label, r, c, type] = INST_FIELDS[Number(inp.dataset.f)];
      setCell(0, r, c, type === 'number' ? parseInput(inp.value) : inp.value.trim());
    });
    close();
    if (current === -1) showHome(); else openSheet(current);
  };
}
/* ---------- help ---------- */
function renderHelp(d) {
  $('#view').innerHTML = `<div id="docPanel"><div class="panelCard">
    <div id="docHead"><div id="docTitle"><b>طريقة استعمال البرنامج</b><small>شرح مختصر</small></div>
    <div id="docTools"><button id="ta-home" class="backBtn"><span>عودة</span><span class="pIco">➜</span></button></div></div>
    <div class="help-scroll"><div class="help-body">
    <h2 style="font-family:Cairo;color:var(--navy)">طريقة استعمال البرنامج</h2>
    <h3>١ — معطيات المؤسسة أولاً</h3>
    <p>اضغط «معطيات المؤسسة» واملأ اسم المؤسسة والولاية والبلدية والرقم الميكانوغرافي ورقم حساب الخزينة والسنة المالية واسم العون المحاسب والآمر بالصرف. تنعكس هذه المعطيات آلياً في كل الوثائق. الحفظ محلي في متصفحك فقط، ولا يتصل البرنامج بأي مركز خارجي.</p>
    <h3>٢ — الحجز</h3>
    <p>املأ «حجز معلومات الميزانية» ثم «حجز الإيرادات» و«حجز النفقات» في الخانات الصفراء بالضغط عليها والكتابة، وEnter للانتقال إلى الخانة أسفلها. «حجز معلومات جدول تصفية المنح» يغذي جدول تصفية المنح.</p>
    <h3>٣ — الوثائق والسجلات</h3>
    <p>الميزانية وملاحقها، الحساب الإداري، حساب التسيير، بطاقة الالتزام، الحوالات، السجلات (الإيرادات، النفقات، النقود، الخزينة، الصندوق) تحسب آلياً من الحجز كما في ملف الإكسل. بعض الوثائق لها خانات اختيار فوقها (رقم الحوالة، التاريخ…) غيّرها فتتغير الوثيقة.</p>
    <h3>٤ — إخفاء الصفوف المنعدمة</h3>
    <p>زر «إخفاء الصفوف المنعدمة» في الأعلى يقوم مقام زر الماكرو في الملف: يخفي الأسطر الفارغة والصفرية ويظهرها عند الضغط ثانية.</p>
    <h3>٥ — الطباعة</h3>
    <p>زر «طباعة» يطبع الوثيقة وحدها أسود على أبيض بلا واجهة ولا أزرار، باتجاه صفحتها كما في الملف. ومن الرئيسية «طباعة المجموعة المتتالية» تطبع الميزانية ثم الحساب الإداري ثم حساب التسيير بترقيم صفحات متصل.</p>
    <h3>٦ — الحفظ والنسخ الاحتياطي</h3>
    <p>كل إدخال يُحفظ آلياً في المتصفح. صدّر نسخة احتياطية من الرئيسية بانتظام، واستوردها عند الحاجة أو على جهاز آخر. «إعادة للأصلي» تمسح إدخالاتك وترجع إلى بيانات الملف كما هي.</p>
    <h3>ملاحظة</h3>
    <p>لا حاجة لتفعيل أي ماكرو في هذا البرنامج؛ وظائف الأزرار مبرمجة داخله. أوراق «محرك مساعد» (واجهة سجلات وchiffre) حسابية داخلية لا تُطبع، وهي ظاهرة للمعاينة فقط.</p>
    </div></div></div></div>`;
  $('#ta-home').onclick = showHome;
}
/* ---------- export / import / reset ---------- */
function exportData() {
  const blob = new Blob([JSON.stringify({ app: 'tasyir2026', version: 1, overrides }, null, 1)], { type: 'application/json' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'نسخة-احتياطية-مكتب-المحاسب-' + new Date().toISOString().slice(0, 10) + '.json';
  a.click();
  URL.revokeObjectURL(a.href);
}
function resetData() {
  if (!confirm('إعادة البرنامج إلى بيانات الملف الأصلي ومسح كل الإدخالات المحلية؟')) return;
  overrides = {}; computed.clear();
  if (engine && engine.clearCache) engine.clearCache();
  saveOverrides(); showHome();
}
$('#import-file').onchange = e => {
  const file = e.target.files[0]; if (!file) return;
  file.text().then(txt => {
    try {
      const data = JSON.parse(txt);
      if (!data.overrides) throw new Error('bad');
      overrides = data.overrides; computed.clear();
      if (engine && engine.clearCache) engine.clearCache();
      saveOverrides(); showHome();
      alert('تم استيراد النسخة الاحتياطية.');
    } catch (err) { alert('الملف غير صالح.'); }
  });
};
/* ---------- printing ---------- */
const PAPER_MM = { 8: [297, 420], 9: [210, 297], 1: [216, 279], 5: [216, 356] };
async function buildPrintPages(i, startPage) {
  const d = await loadSheet(i);
  await loadDeps(i);
  if (i === 35 || i === 16) {
    // One A4 landscape page per part, document only, black on white:
    // Fiche front (two copies) + verso detail; تقارب Arabic + French.
    const ranges = i === 35 ? [[0,0,34,26],[37,0,68,26]] : [[0,0,44,8],[45,0,94,8]];
    const pw = 297, ph = 210, MM = 96 / 25.4, margin = 8;
    let html = '', pageNo = startPage;
    for (const range of ranges) {
      const geo = geometry(d, range, false);
      const scale = Math.min((pw - margin * 2) * MM / geo.totalW, (ph - margin * 2) * MM / geo.totalH);
      const wmm = geo.totalW * scale / MM, hmm = geo.totalH * scale / MM;
      const inner = renderCellsHtml(d, geo, { scale, bw: true, print: true });
      html += `<div class="print-page land" style="width:${pw}mm;height:${ph}mm">
        <div style="position:absolute;left:${(pw - wmm) / 2}mm;top:${(ph - hmm) / 2}mm;width:${wmm}mm;height:${hmm}mm;overflow:hidden">
          <div style="position:absolute;left:0;top:0;width:${geo.totalW * scale}px;height:${geo.totalH * scale}px">${inner}</div>
        </div>
        ${startPage ? `<div class="page-num">${pageNo++}</div>` : ''}
      </div>`;
    }
    return { html, pages: ranges.length, landscape: true, pw, ph };
  }
  const range = d.kind === 'doc' && d.print.area ? d.print.area.slice() : (viewState.subRange && current === i ? viewState.subRange : viewRange(d));
  if (i === 5) range[3] = 20; else if (i === 28) range[3] = 19; else if (i === 33) range[3] = 16;
  const geo = geometry(d, range, viewState.hideZero && current === i);
  const landscape = d.print.landscape;
  let [pw, ph] = PAPER_MM[d.print.paper] || PAPER_MM[9];
  if (landscape) [pw, ph] = [ph, pw];
  const MM = 96 / 25.4;
  const mL = (d.print.left || 0) * 25.4, mR = (d.print.right || 0) * 25.4;
  const mT = (d.print.top || 0) * 25.4, mB = (d.print.bottom || 0) * 25.4;
  const printableW = (pw - mL - mR) * MM, printableH = (ph - mT - mB) * MM;
  let scale = printableW / Math.max(geo.totalW, 1);
  if (d.print.fitw && d.print.fith) scale = Math.min(scale, printableH / Math.max(geo.totalH, 1));
  const pageHpx = printableH / scale;
  // split rows into pages
  const pages = [];
  let pageStartY = 0, r = geo.r1;
  while (r <= geo.r2) {
    let y = geo.rowY[r - geo.r1];
    if (y - pageStartY > pageHpx && r > geo.r1) { pages.push([pageStartY, y]); pageStartY = y; }
    r++;
  }
  pages.push([pageStartY, geo.totalH]);
  const bw = d.kind === 'doc';
  let html = '', pageNo = startPage;
  for (const [y0, y1] of pages) {
    if (y1 - y0 <= 0) continue;
    const inner = renderCellsHtml(d, geo, {
      scale, bw, print: true, yMin: y0, yMax: y1 - 0.01,
      inputTheme: !bw,
    });
    html += `<div class="print-page ${landscape ? 'land' : 'port'}" style="width:${pw}mm;height:${ph}mm">
      <div style="position:absolute;left:${mL}mm;top:${mT}mm;width:${pw - mL - mR}mm;height:${ph - mT - mB}mm;overflow:hidden">
        <div style="position:absolute;left:0;top:${-y0 * scale}px;width:${geo.totalW * scale}px;height:${geo.totalH * scale}px">${inner}</div>
      </div>
      ${startPage ? `<div class="page-num">${pageNo++}</div>` : ''}
    </div>`;
  }
  return { html, pages: pages.length, landscape, pw, ph };
}
async function printSheet(i) {
  const { html, landscape } = await buildPrintPages(i, 0);
  $('#print-root').innerHTML = html;
  const st = document.createElement('style');
  st.textContent = `@page{size:A4 ${landscape ? 'landscape' : 'portrait'};margin:0}`;
  document.head.appendChild(st);
  setTimeout(() => { window.print(); st.remove(); }, 60);
}
async function printGroup() {
  // الميزانية ← الحساب الإداري ← حساب التسيير, continuous numbering
  let html = '', page = 1;
  for (const i of [19, 23, 22]) {
    const r = await buildPrintPages(i, page);
    html += r.html; page += r.pages;
  }
  $('#print-root').innerHTML = html;
  setTimeout(() => window.print(), 60);
}
/* ---------- init ---------- */
$('#btn-menu').onclick = () => $('#sidebar').classList.toggle('open');
$('#btn-inst').onclick = showInstModal;
$('#btn-help').onclick = () => openSheet(40);
$('#search').oninput = e => buildNav(e.target.value);
$('#search').onkeydown = e => {
  if (e.key === 'Enter') {
    const q = norm(e.target.value);
    const hit = M.sheets.find(s => norm(s.display).includes(q) || norm(s.name).includes(q));
    if (hit) { $('#sidebar').classList.remove('open'); openSheet(hit.i); }
  }
};
window.addEventListener('resize', () => {
  if (current >= 0 && loaded[current] && loaded[current].kind !== 'help') renderGrid(loaded[current]);
});
buildNav('');
showHome();
window.__debug = { computeCell, loadSheet, loadDeps, cellOf, displayValue };
