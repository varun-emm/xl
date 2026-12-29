import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import * as XLSX from '@e965/xlsx';
import HFmod from '../node_modules/hyperformula/dist/hyperformula.full.min.js';
const HyperFormula = HFmod.HyperFormula || HFmod;
const SSF = XLSX.SSF;

/* ---------- addresses ---------- */
export const K = 16384, MAXR = 1048576;
export const key = (r, c) => r * K + c, kr = k => Math.floor(k / K), kc = k => k % K;
const CN = [];
export function colName(c) { if (CN[c]) return CN[c]; let s = '', n = c + 1; while (n) { s = String.fromCharCode(65 + (n - 1) % 26) + s; n = Math.floor((n - 1) / 26); } return CN[c] = s; }
export function colIdx(s) { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; }
export const addr = (r, c) => colName(c) + (r + 1);
export const rngName = g => g.r1 === g.r2 && g.c1 === g.c2 ? addr(g.r1, g.c1) : addr(g.r1, g.c1) + ':' + addr(g.r2, g.c2);
export function parseRange(s, sheet) {
  s = String(s).replace(/\$/g, '').trim().replace(/^.*!/, '');
  let m;
  if ((m = /^([A-Za-z]{1,3})(\d+)(?::([A-Za-z]{1,3})(\d+))?$/.exec(s))) {
    const a = { r: +m[2] - 1, c: colIdx(m[1]) }, b = m[3] ? { r: +m[4] - 1, c: colIdx(m[3]) } : a;
    const g = { r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) };
    if (g.r1 < 0 || g.r2 >= MAXR || g.c2 >= K) throw Error('Range is outside the sheet: ' + s);
    return g;
  }
  const u = sheet ? sheet.used() : { r: 0, c: 0 };
  if ((m = /^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/.exec(s))) { const a = colIdx(m[1]), b = colIdx(m[2]); return { r1: 0, r2: Math.max(0, u.r), c1: Math.min(a, b), c2: Math.max(a, b) }; }
  if ((m = /^(\d+):(\d+)$/.exec(s))) return { r1: Math.min(m[1], m[2]) - 1, r2: Math.max(m[1], m[2]) - 1, c1: 0, c2: Math.max(0, u.c) };
  throw Error('Not a valid range: ' + s);
}

/* ---------- formula reference rewriting ---------- */
const RE = /"(?:[^"]|"")*"|\[[^\]]*\]|((?:'(?:[^']|'')+'|[A-Za-z_\u0080-\uffff][\w.\u0080-\uffff]*)!)?(?:(\$?[A-Za-z]{1,3}\$?\d{1,7})(?::(\$?[A-Za-z]{1,3}\$?\d{1,7}))?|(\$?[A-Za-z]{1,3}):(\$?[A-Za-z]{1,3})|(\$?\d{1,7}):(\$?\d{1,7}))(?![\w(.!])|\d+(?:\.\d+)?(?:[eE][+-]?\d+)?|(?:'(?:[^']|'')+'|[A-Za-z_\\\u0080-\uffff][\w.\u0080-\uffff]*)!?/g;
const unq = p => p ? (p = p.slice(0, -1), p[0] === "'" ? p.slice(1, -1).replace(/''/g, "'") : p) : null;
export const quoteSheet = n => /^[A-Za-z_][\w]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) ? n : "'" + n.replace(/'/g, "''") + "'";
const pt = s => { const m = /^(\$?)([A-Za-z]*)(\$?)(\d*)$/.exec(s); if (!m[2]) return { ra: m[1] || m[3], r: +m[4] - 1 }; if (!m[4]) return { ca: m[1], c: colIdx(m[2]) }; return { ca: m[1], c: colIdx(m[2]), ra: m[3], r: +m[4] - 1 }; };
const un = p => (p.c === undefined ? '' : p.ca + colName(p.c)) + (p.r === undefined ? '' : p.ra + (p.r + 1));
const ok = p => (p.c === undefined || (p.c >= 0 && p.c < K)) && (p.r === undefined || (p.r >= 0 && p.r < MAXR));
function mapRefs(f, cb) { // cb(sheetName|null, a, b|null) -> [a,b] | '#REF!' | undefined | {name}
  return f.replace(RE, (m, sh, a, b, c1, c2, r1, r2) => {
    const x = a || c1 || r1; if (!x) return m;
    const y = b || c2 || r2, A = pt(x), B = y ? pt(y) : null;
    const o = cb(unq(sh), A, B); if (!o) return m;
    if (o === '#REF!') return o;
    if (o.name) return quoteSheet(o.name) + '!' + un(A) + (B ? ':' + un(B) : '');
    if (!ok(o[0]) || (o[1] && !ok(o[1]))) return '#REF!';
    return (sh || '') + un(o[0]) + (o[1] ? ':' + un(o[1]) : '');
  });
}
export function shiftRel(f, dr, dc) {
  if (!dr && !dc) return f;
  const s = p => p && { ...p, c: p.c === undefined || p.ca ? p.c : p.c + dc, r: p.r === undefined || p.ra ? p.r : p.r + dr };
  return mapRefs(f, (_, a, b) => [s(a), s(b)]);
}
const adjI = (i, at, n) => n > 0 ? (i >= at ? i + n : i) : (i < at ? i : i >= at - n ? i + n : -1);
function adjSpan(lo, hi, at, n) { // returns [lo,hi] or null if removed
  if (n > 0) return [lo >= at ? lo + n : lo, hi >= at ? hi + n : hi];
  const end = at - n; if (lo >= at && hi < end) return null;
  return [lo < at ? lo : lo >= end ? lo + n : at, hi < at ? hi : hi >= end ? hi + n : at - 1];
}
export function adjustF(f, home, target, ax, at, n) {
  const H = home.toLowerCase(), T = target.toLowerCase();
  return mapRefs(f, (sh, a, b) => {
    if ((sh ? sh.toLowerCase() : H) !== T || a[ax] === undefined) return;
    if (!b) { const i = adjI(a[ax], at, n); return i < 0 ? '#REF!' : [{ ...a, [ax]: i }, null]; }
    const s = adjSpan(Math.min(a[ax], b[ax]), Math.max(a[ax], b[ax]), at, n); if (!s) return '#REF!';
    return [{ ...a, [ax]: s[0] }, { ...b, [ax]: s[1] }];
  });
}
const adjRef = (ref, ax, at, n) => ref.split(/\s+/).map(x => { const o = adjustF(x, 's', 's', ax, at, n); return o === '#REF!' ? '' : o; }).filter(Boolean).join(' ');

/* ---------- xml helpers ---------- */
const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const dec = s => s.indexOf('&') < 0 ? s : s.replace(/&(?:#x([\da-fA-F]+)|#(\d+)|(\w+));/g, (m, h, d, n) => h ? String.fromCodePoint(parseInt(h, 16)) : d ? String.fromCodePoint(+d) : ENT[n] ?? m);
const xs = s => s.indexOf('_x') < 0 ? s : s.replace(/_x([\dA-Fa-f]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, '');
const at = (s, n) => { const m = new RegExp('(?:^|\\s)' + n + '="([^"]*)"').exec(s); return m ? dec(m[1]) : undefined; };
const dom = s => { const d = new DOMParser().parseFromString(s.replace(/^\ufeff/, ''), 'application/xml'); if (d.getElementsByTagName('parsererror').length) throw Error('Damaged file'); return d; };
const els = (d, n) => Array.from(d.getElementsByTagNameNS('*', n));
const kid = (e, n) => e && Array.from(e.children).find(x => x.localName === n);
const ser = d => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + new XMLSerializer().serializeToString(d).replace(/^<\?xml[^>]*\?>\s*/, '');
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const truthy = v => v === '1' || v === 'true';

/* ---------- styles ---------- */
const IDX = '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333'.split(' ');
function tint(hex, t) {
  if (!t) return hex; const n = [0, 2, 4].map(i => parseInt(hex.substr(i, 2), 16) / 255), mx = Math.max(...n), mn = Math.min(...n);
  let l = (mx + mn) / 2, h = 0, s = 0, d = mx - mn;
  if (d) { s = l > .5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === n[0] ? (n[1] - n[2]) / d + (n[1] < n[2] ? 6 : 0) : mx === n[1] ? (n[2] - n[0]) / d + 2 : (n[0] - n[1]) / d + 4; h /= 6; }
  l = t < 0 ? l * (1 + t) : l * (1 - t) + t;
  const q = l < .5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q, f = x => { x = (x + 1) % 1; return x < 1 / 6 ? p + (q - p) * 6 * x : x < .5 ? q : x < 2 / 3 ? p + (q - p) * (2 / 3 - x) * 6 : p; };
  return [f(h + 1 / 3), f(h), f(h - 1 / 3)].map(x => Math.round(Math.max(0, Math.min(1, x)) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}
const BASE = { nf: 'General', b: 0, i: 0, u: 0, st: 0, sz: 11, fn: '', color: null, fill: null, al: '', val: '', wrap: 0, ind: 0, bd: null };
class Styles {
  constructor(xml, themeXml) {
    this.xml = xml; this.theme = [];
    if (themeXml) { const cs = els(dom(themeXml), 'clrScheme')[0]; const v = cs ? Array.from(cs.children).map(e => { const x = e.children[0]; return (x.getAttribute('lastClr') || x.getAttribute('val') || '000000').toUpperCase(); }) : []; if (v.length > 3) this.theme = [v[1], v[0], v[3], v[2], ...v.slice(4)]; }
    const d = this.doc = dom(xml), root = d.documentElement;
    this.nfs = {}; els(d, 'numFmt').forEach(e => { if (e.parentNode.localName === 'numFmts') this.nfs[e.getAttribute('numFmtId')] = e.getAttribute('formatCode'); });
    this.fonts = Array.from(kid(root, 'fonts')?.children || []); this.fills = Array.from(kid(root, 'fills')?.children || []); this.borders = Array.from(kid(root, 'borders')?.children || []);
    const tb = SSF.get_table ? SSF.get_table() : SSF._table;
    const on = (e, n) => { const x = kid(e, n); return x && !['0', 'false', 'none'].includes(x.getAttribute('val')) ? 1 : 0; };
    const fs = this.fonts.map(e => ({ b: on(e, 'b'), i: on(e, 'i'), u: on(e, 'u'), st: on(e, 'strike'), sz: +(kid(e, 'sz')?.getAttribute('val') || 11), fn: kid(e, 'name')?.getAttribute('val') || '', color: this.col(kid(e, 'color')) }));
    const fl = this.fills.map(e => { const p = kid(e, 'patternFill'); if (p) { const t = p.getAttribute('patternType'); return !t || t === 'none' ? null : t === 'solid' ? this.col(kid(p, 'fgColor')) || null : t.startsWith('gray') ? 'D9D9D9' : this.col(kid(p, 'fgColor')); } const g = els(e, 'color')[0]; return g ? this.col(g) : null; });
    const bs = this.borders.map(e => { const o = {}; let any = 0; for (const [n, a] of [['left', 'l'], ['right', 'r'], ['top', 't'], ['bottom', 'b']]) { const x = kid(e, n), s = x?.getAttribute('style'); if (s && s !== 'none') { any = 1; o[a] = { w: /thick/.test(s) ? 3 : /medium|double/.test(s) ? 2 : 1, c: this.col(kid(x, 'color')) || null, s }; } } return any ? o : null; });
    const xfs = Array.from(kid(root, 'cellXfs')?.children || []);
    this.xfs = xfs.map(x => {
      const id = x.getAttribute('numFmtId') || '0', a = kid(x, 'alignment');
      return { ...BASE, ...(fs[+x.getAttribute('fontId') || 0] || {}), nf: this.nfs[id] || tb[id] || 'General', fill: fl[+x.getAttribute('fillId') || 0] || null, bd: bs[+x.getAttribute('borderId') || 0] || null, al: a?.getAttribute('horizontal') || '', val: a?.getAttribute('vertical') || '', wrap: truthy(a?.getAttribute('wrapText')) ? 1 : 0, ind: +(a?.getAttribute('indent') || 0) };
    });
    if (!this.xfs.length) this.xfs = [{ ...BASE }];
    this.n0 = this.xfs.length; this.root = this.xfs.map((_, i) => i); this.idx = new Map();
  }
  col(e) { if (!e || truthy(e.getAttribute('auto'))) return null; let h = e.getAttribute('rgb'); if (h) h = h.slice(-6).toUpperCase(); else if (e.hasAttribute('theme')) h = this.theme[+e.getAttribute('theme')]; else if (e.hasAttribute('indexed')) h = IDX[+e.getAttribute('indexed')]; return h ? tint(h, +(e.getAttribute('tint') || 0)) : null; }
  derive(i, patch) {
    const cur = this.xfs[i] || this.xfs[0], nx = { ...cur, ...patch }, root = this.root[i] ?? 0, id = root + JSON.stringify(nx);
    if (JSON.stringify(cur) === JSON.stringify(nx)) return i;
    let j = this.idx.get(id); if (j === undefined) { j = this.xfs.push(nx) - 1; this.root[j] = root; this.idx.set(id, j); } return j;
  }
  toXml() {
    if (this.xfs.length === this.n0) return this.xml;
    const d = dom(this.xml), root = d.documentElement, mk = (n, a = {}) => { const e = d.createElementNS(NS, n); for (const k in a) e.setAttribute(k, a[k]); return e; };
    const g = n => kid(root, n), cx = g('cellXfs'), base = Array.from(cx.children), F = g('fonts'), L = g('fills'), B = g('borders');
    let N = g('numFmts'); const cache = {}, tb = SSF.get_table ? SSF.get_table() : SSF._table, nfs = { ...this.nfs };
    const add = (p, e) => { const s = p.localName + new XMLSerializer().serializeToString(e); if (cache[s] === undefined) { p.appendChild(e); cache[s] = p.children.length - 1; } return cache[s]; };
    for (let i = this.n0; i < this.xfs.length; i++) {
      const s = this.xfs[i], o = this.xfs[this.root[i]], x = (base[this.root[i]] || base[0]).cloneNode(true);
      if (['b', 'i', 'u', 'st', 'sz', 'color', 'fn'].some(k => s[k] !== o[k])) {
        const f = mk('font'); if (s.b) f.appendChild(mk('b')); if (s.i) f.appendChild(mk('i')); if (s.st) f.appendChild(mk('strike')); if (s.u) f.appendChild(mk('u'));
        f.appendChild(mk('sz', { val: s.sz })); const oc = kid(F.children[+x.getAttribute('fontId') || 0], 'color');
        if (s.color !== o.color) { if (s.color) f.appendChild(mk('color', { rgb: 'FF' + s.color })); } else if (oc) f.appendChild(oc.cloneNode(true));
        f.appendChild(mk('name', { val: s.fn || 'Calibri' })); x.setAttribute('fontId', add(F, f)); x.setAttribute('applyFont', 1);
      }
      if (s.fill !== o.fill) { if (s.fill) { const f = mk('fill'), p = mk('patternFill', { patternType: 'solid' }); p.appendChild(mk('fgColor', { rgb: 'FF' + s.fill })); p.appendChild(mk('bgColor', { indexed: 64 })); f.appendChild(p); x.setAttribute('fillId', add(L, f)); } else x.setAttribute('fillId', 0); x.setAttribute('applyFill', 1); }
      if (JSON.stringify(s.bd) !== JSON.stringify(o.bd)) { const b = mk('border'); for (const [n, a] of [['left', 'l'], ['right', 'r'], ['top', 't'], ['bottom', 'b']]) { const e = mk(n), z = s.bd?.[a]; if (z) { e.setAttribute('style', z.s || 'thin'); e.appendChild(z.c ? mk('color', { rgb: 'FF' + z.c }) : mk('color', { auto: 1 })); } b.appendChild(e); } b.appendChild(mk('diagonal')); x.setAttribute('borderId', add(B, b)); x.setAttribute('applyBorder', 1); }
      if (s.nf !== o.nf) {
        let id = Object.keys(tb).find(k => tb[k] === s.nf && +k < 50) ?? Object.keys(nfs).find(k => nfs[k] === s.nf);
        if (id === undefined) { id = Math.max(163, ...Object.keys(nfs).map(Number)) + 1; nfs[id] = s.nf; if (!N) { N = mk('numFmts'); root.insertBefore(N, root.firstChild); } N.appendChild(mk('numFmt', { numFmtId: id, formatCode: s.nf })); }
        x.setAttribute('numFmtId', id); x.setAttribute('applyNumberFormat', 1);
      }
      if (s.al !== o.al || s.val !== o.val || s.wrap !== o.wrap) { let a = kid(x, 'alignment'); if (!a) { a = mk('alignment'); x.insertBefore(a, x.firstChild); } const p = (n, v) => v ? a.setAttribute(n, v) : a.removeAttribute(n); p('horizontal', s.al); p('vertical', s.val); p('wrapText', s.wrap ? '1' : ''); x.setAttribute('applyAlignment', 1); }
      cx.appendChild(x);
    }
    for (const e of [N, F, L, B, cx]) e && e.setAttribute('count', e.children.length);
    return ser(d);
  }
}

/* ---------- values in and out ---------- */
export const opts = { dmy: true };
const MON = 'jan feb mar apr may jun jul aug sep oct nov dec'.split(' ');
export const serial = (y, m, d) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 864e5);
export const isDateNf = nf => { try { return SSF.is_date(nf); } catch { return false; } };
export const LAKH = '[>=10000000]##\\,##\\,##\\,##0.00;[>=100000]##\\,##\\,##0.00;#,##0.00', RUPEE = '[>=10000000]"₹"##\\,##\\,##\\,##0.00;[>=100000]"₹"##\\,##\\,##0.00;"₹"#,##0.00';
function okDate(y, m, d) { if (y < 100) y += y < 50 ? 2000 : 1900; const t = new Date(Date.UTC(y, m - 1, d)); return y >= 1900 && y < 10000 && t.getUTCMonth() === m - 1 && t.getUTCDate() === d ? serial(y, m, d) : null; }
export function parseInput(s, nf, noFormula) {
  if (s === '' || s == null) return null; s = String(s);
  if (nf === '@' && s[0] !== '=') return { v: s, t: 's' };
  if (s[0] === "'") return { v: s.slice(1), t: 's' };
  if (s[0] === '=' && s.length > 1 && !noFormula) return { f: s.slice(1), v: null, t: 'n' };
  const q = s.trim(); if (/^(true|false)$/i.test(q)) return { v: /^t/i.test(q), t: 'b' };
  if (/^#(REF!|N\/A|DIV\/0!|VALUE!|NAME\?|NUM!|NULL!)$/.test(q)) return { v: q, t: 'e' };
  let m;
  if (q.length < 32 && (m = /^(\()?([-+])?\s*(₹|Rs\.?|INR|\$|€|£)?\s*([-+])?(\d+|\d{1,3}(?:,\d{2,3})+)?(\.\d*)?([eE][-+]?\d+)?\s*(%)?(\))?$/i.exec(q)) && (m[5] || (m[6] && m[6].length > 1)) && !!m[1] === !!m[9]) {
    const int = m[5] || '';
    if (!(/^0\d/.test(int)) && int.replace(/,/g, '').length <= 15 && !(m[2] === '+' && int.length > 9)) {
      let v = +(int.replace(/,/g, '') + (m[6] || '') + (m[7] || '')); if (m[1] || m[2] === '-' || m[4] === '-') v = -v;
      const cur = m[3], dp = m[6] && m[6].length > 1; let f;
      if (m[8]) { v = +(v / 100).toPrecision(15); f = dp ? '0.00%' : '0%'; }
      else if (cur) f = /₹|rs|inr/i.test(cur) ? RUPEE : cur + '#,##0.00';
      else if (int.includes(',')) f = /,\d\d,/.test(int) ? LAKH : dp ? '#,##0.00' : '#,##0';
      return { v, t: 'n', nf: f };
    }
  }
  if (q.length < 40) {
    let d = null, f, tm = 0, tf = '', q2 = q;
    if ((m = /(?:^|[\sT])(\d{1,2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?\s*(am|pm)?Z?$/i.exec(q))) {
      let h = +m[1]; const mi = +m[2], se = +(m[3] || 0);
      if (h < 24 && mi < 60 && se < 60 && !(m[4] && (h > 12 || !h))) { if (m[4]) h = h % 12 + (/p/i.test(m[4]) ? 12 : 0); tm = (h * 3600 + mi * 60 + se) / 86400; tf = m[4] ? 'h:mm AM/PM' : m[3] ? 'hh:mm:ss' : 'hh:mm'; q2 = q.slice(0, m.index).trim(); if (!q2) return { v: tm, t: 'n', nf: tf }; }
    }
    if ((m = /^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/.exec(q2))) { d = okDate(+m[1], +m[2], +m[3]); f = 'yyyy-mm-dd'; }
    else if ((m = /^(\d{1,2})([-\/.])(\d{1,2})\2(\d{4}|\d{2})$/.exec(q2))) { d = opts.dmy ? okDate(+m[4], +m[3], +m[1]) : okDate(+m[4], +m[1], +m[3]); f = opts.dmy ? 'dd/mm/yyyy' : 'mm/dd/yyyy'; }
    else if ((m = /^(\d{1,2})[-\s\/]([A-Za-z]{3,9})\.?(?:[-\s\/,]+(\d{4}|\d{2}))?$/.exec(q2)) || (m = /^([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{4})$/.exec(q2))) { const a = /^\d/.test(m[1]), n = (a ? m[2] : m[1]).toLowerCase(), i = MON.indexOf(n.slice(0, 3)); if (i >= 0 && 'january february march april may june july august september october november december'.split(' ')[i].startsWith(n.replace(/^sept$/, 'sep'))) { d = okDate(m[3] ? +m[3] : new Date().getFullYear(), i + 1, +(a ? m[1] : m[2])); f = 'dd-mmm-yyyy'; } }
    if (d != null) return { v: d + tm, t: 'n', nf: tf ? f + ' ' + tf : f };
  }
  return { v: s, t: 's' };
}
export const num = v => String(+(+v).toPrecision(15));
export function editText(cell, xf) {
  if (!cell) return ''; if (cell.f !== undefined) return '=' + strip(cell.f);
  if (cell.t === 'b') return cell.v ? 'TRUE' : 'FALSE';
  if (cell.t === 'n' && cell.v != null) {
    if (isDateNf(xf.nf) && cell.v >= 0) { const day = cell.v >= 1, tm = cell.v % 1 > 1e-9; try { return SSF.format((day ? (opts.dmy ? 'dd/mm/yyyy' : 'mm/dd/yyyy') : '') + (day && tm ? ' ' : '') + (tm || !day ? 'hh:mm:ss' : ''), cell.v); } catch { } }
    if (/%/.test(xf.nf)) return num(cell.v * 100) + '%'; return num(cell.v);
  }
  const s = String(cell.v ?? ''); const p = xf.nf === '@' ? null : parseInput(s); return p && (p.t !== 's' || p.v !== s) ? "'" + s : s;
}
function condNeg(nf, v) { const sec = nf.match(/(?:"[^"]*"|\\.|[^;])+/g) || [nf]; for (const s of sec) { const m = /\[(<=|>=|<>|<|>|=)(-?[\d.]+)\]/.exec(s), n = m && +m[2]; if (!m || { '<': v < n, '>': v > n, '<=': v <= n, '>=': v >= n, '=': v === n, '<>': v !== n }[m[1]]) return '-' + SSF.format(m ? s.replace(m[0], '') : s, -v); } return num(v); }
export function fmt(cell, xf, d1904) {
  if (!cell || cell.v == null) return '';
  if (cell.t === 'n') { try { const nf = xf.nf.replace(/#{2,},##0/g, '#,##0'); return cell.v < 0 && /\[[<>=]/.test(nf) ? condNeg(nf, cell.v) : SSF.format(nf, cell.v, { date1904: d1904 }); } catch { return num(cell.v); } }
  if (cell.t === 'b') return cell.v ? 'TRUE' : 'FALSE';
  if (cell.t === 's' && xf.nf.includes('@') && xf.nf !== '@') { try { return SSF.format(xf.nf, cell.v); } catch { } }
  return String(cell.v);
}

/* ---------- newer Excel functions carry a prefix inside the file ---------- */
const XF = new Set('XLOOKUP XMATCH IFS SWITCH TEXTJOIN CONCAT MAXIFS MINIFS IFNA UNIQUE SORTBY SEQUENCE RANDARRAY LET LAMBDA STDEV.S STDEV.P VAR.S VAR.P MODE.SNGL RANK.EQ RANK.AVG PERCENTILE.INC PERCENTILE.EXC QUARTILE.INC QUARTILE.EXC NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV T.TEST T.DIST T.INV F.TEST CHISQ.TEST CEILING.MATH FLOOR.MATH DAYS ISOWEEKNUM FORMULATEXT NUMBERVALUE XOR TEXTBEFORE TEXTAFTER TEXTSPLIT VSTACK HSTACK TAKE DROP CHOOSECOLS CHOOSEROWS TOCOL TOROW WRAPROWS WRAPCOLS EXPAND FORECAST.LINEAR CONFIDENCE.NORM COVARIANCE.S COVARIANCE.P BINOM.DIST POISSON.DIST EXPON.DIST'.split(' '));
export const strip = f => f.indexOf('_xl') < 0 ? f : f.replace(/_xl(?:fn|ws|pm)\./g, '');
const prefix = f => f.replace(/"(?:[^"]|"")*"|(_xlfn\.)?(_xlws\.)?([A-Za-z][A-Za-z0-9.]*)(?=\()/g, (m, p, w, n) => { if (!n || p) return m; const u = n.toUpperCase(); return u === 'FILTER' || u === 'SORT' ? '_xlfn._xlws.' + u : XF.has(u) ? '_xlfn.' + u : m; });

/* ---------- sheet ---------- */
const cloneMap = m => new Map(m);
class Sheet {
  constructor(name) { this.name = name; this.cells = new Map(); this.cols = new Map(); this.rows = new Map(); this.merges = []; this.fr = 0; this.fc = 0; this.defW = 8.43; this.defH = 15; this.head = this.tail = ''; this.dirty = false; this.hidden = false; this._u = null; }
  get(r, c) { return this.cells.get(r * K + c); }
  used() { if (this._u) return this._u; let R = -1, C = -1; for (const [k, x] of this.cells) if (x.v != null || x.f !== undefined) { const c = k % K, r = (k - c) / K; if (r > R) R = r; if (c > C) C = c; } return this._u = { r: R, c: C }; }
  clone() { const s = Object.assign(new Sheet(this.name), this); s.cells = cloneMap(this.cells); s.cols = cloneMap(this.cols); s.rows = cloneMap(this.rows); s.merges = this.merges.slice(); return s; }
  colPx(c) { const i = this.cols.get(c); if (i?.hidden) return 0; return Math.round((i?.w ?? this.defW) * 7 + 5); }
  rowPx(r) { if (this.flt && this.flt.has(r)) return 0; const i = this.rows.get(r); if (i?.hidden) return 0; return Math.round((i?.h ?? this.defH) * 4 / 3); }
  mergeAt(r, c) { for (const m of this.merges) if (r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2) return m; return null; }
}
function parseSheet(xml, s, sst) {
  if (!/<(?:sheetData|worksheet|dialogsheet)\b/.test(xml)) throw Error('prefixed');
  let a = xml.indexOf('<sheetData'), e, body = '';
  if (a < 0) throw Error('no data'); const g = xml.indexOf('>', a);
  if (xml[g - 1] === '/') e = g + 1; else { const z = xml.indexOf('</sheetData>', g); body = xml.slice(g + 1, z); e = z + 12; }
  s.head = xml.slice(0, a); s.tail = xml.slice(e);
  const shared = {}; let r = -1, c = -1, m;
  const re = /<row\b([^>]*?)\/?>|<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  while ((m = re.exec(body))) {
    if (m[1] !== undefined) {
      const q = m[1], n = at(q, 'r'); r = n ? +n - 1 : r + 1; c = -1;
      const ht = at(q, 'ht'), hid = truthy(at(q, 'hidden')), st = at(q, 's');
      const rest = q.replace(/(^|\s)(r|spans|ht|customHeight|hidden)="[^"]*"/g, '').trim();
      if (ht || hid || rest) s.rows.set(r, { h: ht ? +ht : undefined, hidden: hid, a: rest, s: st ? +st : undefined, ch: truthy(at(q, 'customHeight')) }); continue;
    }
    const q = m[2]; let ref = /\br="([A-Z]+)/.exec(q); c = ref ? colIdx(ref[1]) : c + 1;
    const sm = /\bs="(\d+)"/.exec(q), tm = /\bt="(\w+)"/.exec(q), T = tm ? tm[1] : 'n', x = { v: null, t: 'n', s: sm ? +sm[1] : 0 }, b = m[3];
    if (b) {
      const vi = b.indexOf('<v'); let v = null; if (vi >= 0) { const p = b.indexOf('>', vi), z = b.indexOf('</v>', p); if (z > 0) v = b.slice(p + 1, z); }
      if (T === 's') { if (v !== null) { const o = sst[+v]; x.v = o ?? ''; x.t = 's'; x.si = +v; } }
      else if (T === 'inlineStr') { let o = ''; const ir = /<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g; let w; while ((w = ir.exec(b))) o += w[1] || ''; x.v = xs(dec(o)); x.t = 's'; }
      else if (v !== null) { if (T === 'n') x.v = v === '' ? null : +v; else if (T === 'b') { x.v = v === '1' || v === 'true'; x.t = 'b'; } else if (T === 'e') { x.v = dec(v); x.t = 'e'; } else if (T === 'd') { const p = parseInput(dec(v)); x.v = p?.v; x.t = p?.t || 's'; } else { x.v = xs(dec(v)); x.t = 's'; } }
      const fi = b.indexOf('<f');
      if (fi >= 0) {
        const fm = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(b);
        if (fm) {
          const ft = at(fm[1], 't'), tx = fm[2] ? dec(fm[2]) : '';
          if (ft === 'shared') { const id = at(fm[1], 'si'); if (tx) { shared[id] = { f: tx, r, c }; x.f = tx; } else if (shared[id]) x.f = shiftRel(shared[id].f, r - shared[id].r, c - shared[id].c); }
          else if (ft === 'array') { x.f = tx; x.af = at(fm[1], 'ref'); } else if (ft === 'dataTable') { } else if (tx) x.f = tx;
        }
      }
    }
    s.cells.set(r * K + c, x);
  }
  const fp = /<sheetFormatPr\b([^>]*)>/.exec(s.head); if (fp) { const w = at(fp[1], 'defaultColWidth') || at(fp[1], 'baseColWidth'), h = at(fp[1], 'defaultRowHeight'); if (w) s.defW = +w + (at(fp[1], 'defaultColWidth') ? 0 : .43); if (h) s.defH = +h; }
  const cs = /<cols>([\s\S]*?)<\/cols>/.exec(s.head);
  if (cs) for (const m2 of cs[1].matchAll(/<col\b([^>]*)>/g)) { const q = m2[1], lo = +at(q, 'min') - 1, hi = Math.min(+at(q, 'max') - 1, K - 1), o = { w: at(q, 'width') ? +at(q, 'width') : undefined, hidden: truthy(at(q, 'hidden')), s: at(q, 'style') ? +at(q, 'style') : undefined, ol: at(q, 'outlineLevel') }; if (hi - lo > 2000) { s.wide = { lo, o }; for (let i = lo; i < lo + 200; i++) s.cols.set(i, o); } else for (let i = lo; i <= hi; i++) s.cols.set(i, o); }
  const pn = /<pane\b([^>]*)>/.exec(s.head); if (pn && /frozen/.test(at(pn[1], 'state') || '')) { s.fr = +(at(pn[1], 'ySplit') || 0); s.fc = +(at(pn[1], 'xSplit') || 0); }
  for (const m2 of s.tail.matchAll(/<mergeCell\b[^>]*ref="([^"]+)"/g)) { try { s.merges.push(parseRange(m2[1])); } catch { } }
}
const errX = e => /^#(REF!|N\/A|DIV\/0!|VALUE!|NAME\?|NUM!|NULL!)$/.test(e) ? e : '#VALUE!';
function writeSheet(s, book) {
  const keys = Array.from(s.cells.keys()).sort((a, b) => a - b), out = [], rowsLeft = Array.from(s.rows.keys()).sort((a, b) => a - b);
  const spill = {}; for (const [k, x] of s.cells) if (x.sp !== undefined) { const o = spill[x.sp] ||= { r: 0, c: 0 }; o.r = Math.max(o.r, kr(k)); o.c = Math.max(o.c, kc(k)); }
  let ri = 0, cur = -1, open = false;
  const rowTag = (r, self) => { const i = s.rows.get(r); out.push('<row r="' + (r + 1) + '"' + (i ? (i.h !== undefined ? ' ht="' + i.h + '" customHeight="1"' : '') + (i.hidden ? ' hidden="1"' : '') + (i.a ? ' ' + i.a : '') : '') + (self ? '/>' : '>')); };
  for (const k of keys) {
    const c = k % K, r = (k - c) / K, x = s.cells.get(k);
    if (r !== cur) { if (open) out.push('</row>'); while (ri < rowsLeft.length && rowsLeft[ri] < r) rowTag(rowsLeft[ri++], true); if (rowsLeft[ri] === r) ri++; rowTag(r); cur = r; open = true; }
    let o = '<c r="' + colName(c) + (r + 1) + '"' + (x.s ? ' s="' + x.s + '"' : ''), b = '';
    if (x.f !== undefined) { const sp = spill[k], ar = sp ? addr(r, c) + ':' + addr(sp.r, sp.c) : x.af; b = '<f' + (ar ? ' t="array" ref="' + ar + '"' : '') + '>' + esc(x.f) + '</f>'; if (x.v != null) { if (x.t === 's') { o += ' t="str"'; b += '<v>' + esc(x.v) + '</v>'; } else if (x.t === 'b') { o += ' t="b"'; b += '<v>' + (x.v ? 1 : 0) + '</v>'; } else if (x.t === 'e') { o += ' t="e"'; b += '<v>' + esc(errX(x.v)) + '</v>'; } else b += '<v>' + x.v + '</v>'; } }
    else if (x.v != null) { if (x.t === 's') { o += ' t="s"'; b = '<v>' + (x.si ?? book.sstIdx(x.v)) + '</v>'; } else if (x.t === 'b') { o += ' t="b"'; b = '<v>' + (x.v ? 1 : 0) + '</v>'; } else if (x.t === 'e') { o += ' t="e"'; b = '<v>' + esc(errX(x.v)) + '</v>'; } else b = '<v>' + x.v + '</v>'; }
    out.push(b ? o + '>' + b + '</c>' : o + '/>');
  }
  if (open) out.push('</row>'); while (ri < rowsLeft.length) rowTag(rowsLeft[ri++], true);
  let cx = ''; const cl = Array.from(s.cols.keys()).sort((a, b) => a - b);
  for (let i = 0; i < cl.length;) { const o = s.cols.get(cl[i]); let j = i; while (j + 1 < cl.length && cl[j + 1] === cl[j] + 1 && s.cols.get(cl[j + 1]) === o) j++; let hi = cl[j]; if (s.wide && s.wide.o === o && j === cl.length - 1) hi = K - 1; cx += '<col min="' + (cl[i] + 1) + '" max="' + (hi + 1) + '" width="' + (o.w ?? s.defW) + '"' + (o.s !== undefined ? ' style="' + o.s + '"' : '') + (o.hidden ? ' hidden="1"' : '') + (o.ol ? ' outlineLevel="' + o.ol + '"' : '') + ' customWidth="1"/>'; i = j + 1; }
  let head = s.head.replace(/<cols>[\s\S]*?<\/cols>|<cols\/>/, '').replace(/<dimension\b[^>]*\/>/, '') + (cx ? '<cols>' + cx + '</cols>' : '');
  if (s.frzDirty) {
    head = head.replace(/<pane\b[^>]*\/>/g, '').replace(/<selection\b[^>]*\/>/g, '');
    if (s.fr || s.fc) { const p = '<pane' + (s.fc ? ' xSplit="' + s.fc + '"' : '') + (s.fr ? ' ySplit="' + s.fr + '"' : '') + ' topLeftCell="' + addr(s.fr, s.fc) + '" activePane="' + (s.fr && s.fc ? 'bottomRight' : s.fr ? 'bottomLeft' : 'topRight') + '" state="frozen"/>'; if (/<sheetView\b[^>]*\/>/.test(head)) head = head.replace(/<sheetView\b([^>]*)\/>/, '<sheetView$1>' + p + '</sheetView>'); else if (/<sheetView\b/.test(head)) head = head.replace(/(<sheetView\b[^>]*>)/, '$1' + p); else { const v = '<sheetViews><sheetView workbookViewId="0">' + p + '</sheetView></sheetViews>'; head = /<sheetFormatPr/.test(head) ? head.replace('<sheetFormatPr', v + '<sheetFormatPr') : /<cols>/.test(head) ? head.replace('<cols>', v + '<cols>') : head + v; } }
  }
  let tail = s.tail.replace(/<mergeCells\b[\s\S]*?<\/mergeCells>/, '');
  if (s.merges.length) { const mx = '<mergeCells count="' + s.merges.length + '">' + s.merges.map(m => '<mergeCell ref="' + rngName(m) + '"/>').join('') + '</mergeCells>'; const p = /^((?:\s*<(sheetCalcPr|sheetProtection|protectedRanges|scenarios|autoFilter|sortState|dataConsolidate|customSheetViews)\b(?:[^>]*\/>|[\s\S]*?<\/\2>))*)/.exec(tail)[0]; tail = p + mx + tail.slice(p.length); }
  return head + '<sheetData>' + out.join('') + '</sheetData>' + tail;
}

/* ---------- blank workbook ---------- */
const HDR = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const BLANK_SHEET = HDR + `<worksheet xmlns="${NS}" xmlns:r="${RNS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;
function blankZip() {
  const T = 'application/vnd.openxmlformats-officedocument.spreadsheetml.', R = 'http://schemas.openxmlformats.org/package/2006/relationships', o = {
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${T}sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${T}worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${T}styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="${T}sharedStrings+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${R}"><Relationship Id="rId1" Type="${RNS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<workbook xmlns="${NS}" xmlns:r="${RNS}"><bookViews><workbookView/></bookViews><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${R}"><Relationship Id="rId1" Type="${RNS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${RNS}/styles" Target="styles.xml"/><Relationship Id="rId3" Type="${RNS}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
    'xl/styles.xml': `<styleSheet xmlns="${NS}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`,
    'xl/sharedStrings.xml': `<sst xmlns="${NS}"></sst>`, 'xl/worksheets/sheet1.xml': BLANK_SHEET.slice(HDR.length)
  }, z = {}; for (const k in o) z[k] = strToU8(HDR + o[k]); return z;
}

/* ---------- workbook ---------- */
const resolve = (base, t) => { if (t[0] === '/') return t.slice(1); const p = base.split('/'); p.pop(); for (const x of t.split('/')) x === '..' ? p.pop() : x !== '.' && p.push(x); return p.join('/'); };
const relsOf = p => p.replace(/([^/]+)$/, '_rels/$1.rels');
export class Book {
  static blank() { return Book.fromZip(blankZip()); }
  static async open(bytes, name = '') {
    const h = bytes, ext = (/\.(\w+)$/.exec(name)?.[1] || '').toLowerCase(), sig = (...a) => a.every((x, i) => h[i] === x);
    if (!h.length) throw Error('This file is empty.');
    const notes = []; let z0, nm = 0;
    if (sig(0x25, 0x50, 0x44, 0x46)) throw Error('That is a PDF, not a spreadsheet.');
    const viaSJ = () => {
      let wb; try { wb = XLSX.read(bytes, { type: 'array', cellNF: true, cellStyles: true, codepage: 1252 }); } catch (e) { if (/password|encrypt/i.test(e.message)) throw Error('This file is password-protected. Remove the password in Excel, then open it here.'); throw Error('This file could not be read as a spreadsheet.'); }
      if (!wb.SheetNames.length) throw Error('No sheets were found in this file.');
      if (wb.Sheets && z0 && (z0['Index.zip'] || Object.keys(z0).some(k => /^Index\//.test(k)))) nm = 1; delete wb.vbaraw;
      if (z0 && z0['content.xml']) for (const n of wb.SheetNames) { const S = wb.Sheets[n]; for (const k in S) { const x = S[k]; if (k[0] === '!') continue; if (x.f) x.f = x.f.replace(/\[((?:'(?:[^']|'')+'|\$?[^\].:']+)?)\.([^\]:]+)(?::(?:[^\].]*)\.([^\]]+))?\]/g, (m, sh, a, b2) => (sh ? sh.replace(/^\$/, '') + '!' : '') + a + (b2 ? ':' + b2 : '')); if (x.t === 'n' && x.w) { const p = x.z && isDateNf(x.z) ? { nf: 'dd-mmm-yyyy' } : parseInput(x.w); if (p?.nf) { const d = /\.(\d+)/.exec(x.w); x.z = /%/.test(p.nf) ? '0' + (d ? '.' + '0'.repeat(d[1].length) : '') + '%' : p.nf; } else if (/^-?\d+\.\d+$/.test(x.w)) x.z = '0.' + '0'.repeat(x.w.split('.')[1].length); } } } notes.push(nm ? 'Numbers file opened as values. Its formulas and styling can\'t be read outside Apple Numbers.' : 'Opened as a converted copy: values and formulas are kept, but colours, fonts and charts may not be.');
      return Book.fromZip(unzipSync(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', bookSST: true, cellStyles: true }))));
    };
    let b;
    if (sig(0x50, 0x4b)) {
      let z; try { z = unzipSync(bytes); } catch { throw Error('This file is damaged and could not be opened.'); }
      z0 = z; if (Object.keys(z).some(k => /^xl\/workbook\w*\.xml$/i.test(k)) || (z['_rels/.rels'] && /officeDocument"[^>]*\.xml"/.test(strFromU8(z['_rels/.rels'])) && !z['word/document.xml'] && !z['ppt/presentation.xml'])) { try { b = Book.fromZip(z); } catch (e) { b = viaSJ(); } }
      else if (z['word/document.xml'] || z['ppt/presentation.xml']) throw Error('That is a document, not a spreadsheet.'); else b = viaSJ();
    } else if (sig(0xd0, 0xcf, 0x11, 0xe0)) b = viaSJ();
    else {
      let tx; if (sig(0xff, 0xfe)) tx = new TextDecoder('utf-16le').decode(bytes); else if (sig(0xfe, 0xff)) tx = new TextDecoder('utf-16be').decode(bytes); else try { tx = new TextDecoder('utf-8', { fatal: true }).decode(bytes); } catch { tx = new TextDecoder('windows-1252').decode(bytes); }
      const st = tx.slice(0, 3000).trimStart();
      if (/^(dbf|wk\d|wks|wq\d|wb\d|qpw|slk|dif|prn|eth|xls|xlsb)$/.test(ext) && (/\0/.test(st) || /^(ID;|TABLE|socialcalc)/.test(st)) || /^<\?xml|^<(Workbook|office:)/.test(st) && !/<html/i.test(st) || /^(ID;P|TABLE\r?\n0,1)/.test(st)) b = viaSJ();
      else if (/<(html|table|tr|td)\b/i.test(st)) { const wb = XLSX.read(tx, { type: 'string', raw: true }); b = Book.fromRows(wb.SheetNames.map(n => [n, XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '' })])); }
      else if (/\0/.test(st)) throw Error('This file is not a spreadsheet this app can read.');
      else b = Book.fromRows([[(name.replace(/\.\w+$/, '') || 'Sheet1'), csv(tx)]]);
    }
    b.notes = notes; return b;
  }
  static fromRows(list) {
    const b = Book.blank(); list.forEach(([n, rows], i) => {
      const s = i ? b.addSheet(n, true) : b.sheets[0]; if (!i) { s.name = '\u0001'; s.name = b.freeName(n); } const w = [];
      rows.forEach((row, r) => row.forEach((x, c) => { x = String(x ?? ''); if (x === '') return; const p = parseInput(x); if (r < 200) w[c] = Math.max(w[c] || 0, x.length); s.cells.set(key(r, c), { v: p.v, t: p.t, s: p.nf ? b.st.derive(0, { nf: p.nf }) : 0, ...(p.f ? { f: prefix(p.f) } : {}) }); }));
      w.forEach((n, c) => { if (n > 8) s.cols.set(c, { w: Math.min(34, n + 2) }); }); s.dirty = true; s._u = null;
    }); b.undoS = []; return b;
  }
  static fromZip(z) {
    const b = new Book(); b.z = z; const T = p => z[p] ? strFromU8(z[p]) : null;
    const rr = dom(T('_rels/.rels')), wp = els(rr, 'Relationship').find(e => /officeDocument$/.test(e.getAttribute('Type'))); b.wp = resolve('', wp.getAttribute('Target'));
    const wd = dom(T(b.wp)), rel = {}; b.wrp = relsOf(b.wp); els(dom(T(b.wrp)), 'Relationship').forEach(e => rel[e.getAttribute('Id')] = { t: e.getAttribute('Type'), p: resolve(b.wp, e.getAttribute('Target')) });
    const byT = n => Object.values(rel).find(x => x.t.endsWith('/' + n))?.p; b.sstP = byT('sharedStrings'); b.stP = byT('styles');
    b.d1904 = truthy(els(wd, 'workbookPr')[0]?.getAttribute('date1904'));
    if (!z[b.stP]) throw Error('no styles'); const th = byT('theme'); b.st = new Styles(T(b.stP), T(th));
    b.sst = []; b.sx = new Map(); const ss = b.sstP && T(b.sstP);
    if (ss) for (const m of ss.matchAll(/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g)) { let o = ''; const q = (m[1] || '').replace(/<rPh\b[\s\S]*?<\/rPh>/g, ''); for (const t of q.matchAll(/<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g)) o += t[1] || ''; b.sst.push(xs(dec(o))); }
    b.sst0 = b.sst.length;
    els(wd, 'sheet').forEach(e => { const id = e.getAttributeNS(RNS, 'id') || e.getAttribute('r:id') || Array.from(e.attributes).find(a => a.localName === 'id')?.value, p = rel[id]; if (!p) return; const s = new Sheet(e.getAttribute('name')); s.id = +e.getAttribute('sheetId'); s.rid = id; s.path = p.p; s.hidden = /idden/.test(e.getAttribute('state') || ''); if (!p.t.endsWith('/worksheet')) { s.other = true; s.hidden = true; } else parseSheet(T(p.p), s, b.sst); b.sheets.push(s); });
    b.names = els(wd, 'definedName').map(e => ({ n: e.getAttribute('name'), f: e.textContent, l: e.getAttribute('localSheetId') }));
    b.ids0 = b.sheets.map(s => s.rid).join();
    if (!b.sheets.some(s => !s.other)) throw Error('No sheets were found in this file.'); return b;
  }
  constructor() { this.sheets = []; this.undoS = []; this.redoS = []; this.hf = null; this.frozen = new Set(); this.notes = []; this.group = null; this.onchange = () => { }; this.touched = null; }
  sheet(n) { const s = this.sheets.find(x => !x.other && x.name.toLowerCase() === String(n).toLowerCase()); if (!s) throw Error('No sheet called "' + n + '". Sheets: ' + this.sheets.map(x => x.name).join(', ')); return s; }
  xf(cell) { return this.st.xfs[cell?.s || 0] || this.st.xfs[0]; }
  text(s, r, c) { const x = s.get(r, c); return x ? fmt(x, this.xf(x), this.d1904) : ''; }
  edit(s, r, c) { const x = s.get(r, c); return editText(x, this.xf(x)); }
  sstIdx(v) { let i = this.sx.get(v); if (i === undefined) { i = this.sst.push(v) - 1; this.sx.set(v, i); } return i; }
  hasF() { return this.sheets.some(s => { for (const x of s.cells.values()) if (x.f !== undefined) return true; return false; }); }

  /* calculation */
  hv(x) { if (!x) return null; if (x.sp !== undefined) return null; if (x.f !== undefined) { const f = strip(x.f); return x.af && !/^\{/.test(f) ? '=ARRAYFORMULA(' + f + ')' : '=' + f; } if (x.v == null) return null; return x.t === 's' ? "'" + x.v : x.t === 'e' ? '=' + x.v : x.v; }
  engine() {
    if (this.hf) return this.hf; const data = {};
    for (const s of this.sheets) { if (s.other) continue; const A = []; for (const [k, x] of s.cells) { const v = this.hv(x); if (v === null) continue; const c = k % K, r = (k - c) / K; let row = A[r]; if (!row) row = A[r] = []; row[c] = v; } for (let i = 0; i < A.length; i++) { const w = A[i]; if (!w) A[i] = []; else for (let j = 0; j < w.length; j++) if (w[j] === undefined) w[j] = null; } data[s.name] = A; }
    const hf = this.hf = HyperFormula.buildFromSheets(data, { licenseKey: 'gpl-v3', maxRows: MAXR, maxColumns: K, nullDate: this.d1904 ? { year: 1904, month: 1, day: 1 } : { year: 1899, month: 12, day: 30 }, dateFormats: ['DD/MM/YYYY', 'YYYY-MM-DD'], useArrayArithmetic: true });
    let nm = 0; for (const d of this.names) if (d.l === null && /!/.test(d.f) && !/^_xlnm/.test(d.n)) try { hf.addNamedExpression(d.n, '=' + d.f); nm++; } catch { }
    this.frozen = new Set();
    for (const s of this.sheets) { if (s.other) continue; const id = hf.getSheetId(s.name); for (const [k, x] of s.cells) if (x.f !== undefined) { const r = kr(k), c = kc(k), v = hf.getCellValue({ sheet: id, row: r, col: c }); const bad = v && typeof v === 'object'; if (bad && x.v != null && x.t !== 'e') { this.frozen.add(s.name + '!' + k); continue; } if (x.v == null || /\b(TODAY|NOW|RAND|RANDBETWEEN)\(/i.test(x.f)) this.take(s, k, v); } this.spills(s, id); }
    return hf;
  }
  spills(s, id) { for (const [k, x] of Array.from(s.cells)) if (x.f !== undefined && !x.af && /\b(FILTER|UNIQUE|SORT|SORTBY|SEQUENCE|TRANSPOSE|VSTACK|HSTACK|TOCOL|TOROW|TAKE|DROP|CHOOSECOLS|CHOOSEROWS|TEXTSPLIT|RANDARRAY|EXPAND|WRAPROWS|WRAPCOLS)\(/i.test(x.f)) this.spill(s, id, k); }
  spill(s, id, k) { const r = kr(k), c = kc(k), hf = this.hf; if (!hf.isCellPartOfArray({ sheet: id, row: r, col: c })) return; for (let i = r; i < r + 20000; i++) { let any = 0; for (let j = c; j < c + 500; j++) { if (i === r && j === c) { any = 1; continue; } const a = { sheet: id, row: i, col: j }; if (!hf.isCellPartOfArray(a) || s.get(i, j)?.f !== undefined) break; any = 1; this.take(s, key(i, j), hf.getCellValue(a), k); } if (!any) break; } }
  take(s, k, v, sp) {
    const o = s.cells.get(k), n = { s: o?.s || 0, v: null, t: 'n' }; if (o?.f !== undefined) { n.f = o.f; if (o.af) n.af = o.af; } if (sp !== undefined) n.sp = sp; else if (o?.sp !== undefined) n.sp = o.sp;
    if (v && typeof v === 'object') { n.v = v.value || '#VALUE!'; n.t = 'e'; if (n.v === '#CYCLE!') n.why = 'This formula refers to its own cell, so it can\'t be worked out.'; else n.why = v.message; } else if (typeof v === 'string') { n.v = v; n.t = 's'; } else if (typeof v === 'boolean') { n.v = v; n.t = 'b'; } else n.v = v ?? (n.f !== undefined ? 0 : null);
    s.cells.set(k, n); s.dirty = true; s._u = null;
  }
  wake() { if (!this.hf && this.hasF()) this.engine(); }
  drop() { if (this.hf) { this.hf.destroy(); this.hf = null; } }
  sync(s, ks) {
    if (!this.hf) { if (!this.hasF()) return; const f = ks.some(k => s.cells.get(k)?.f !== undefined); this.engine(); if (!f && ks.length) this.recalcAll(); return; }
    const hf = this.hf, id = hf.getSheetId(s.name);
    const old = new Set(ks); for (const [k, x] of s.cells) if (x.sp !== undefined && old.has(x.sp)) s.cells.delete(k);
    const ch = hf.batch(() => { for (const k of ks) { const a = { sheet: id, row: kr(k), col: kc(k) }; try { hf.setCellContents(a, [[this.hv(s.cells.get(k))]]); } catch (e) { } } });
    const now = new Set(ks);
    for (const e of ch) { if (!e.address) continue; const sh = this.sheets.find(x => x.name === hf.getSheetName(e.address.sheet)); if (!sh) continue; const k = key(e.address.row, e.address.col), x = sh.cells.get(k); if (x?.f !== undefined) { this.frozen.delete(sh.name + '!' + k); this.take(sh, k, e.newValue); if (x.t === 'n' && this.xf(x).nf === 'General' && now.has(k)) { } } else if (hf.isCellPartOfArray(e.address)) { } else if (x?.sp !== undefined) sh.cells.delete(k); }
    for (const k of ks) { const x = s.cells.get(k); this.frozen.delete(s.name + '!' + k); if (x?.f !== undefined) { const a = { sheet: id, row: kr(k), col: kc(k) }; this.take(s, k, hf.getCellValue(a)); if (this.xf(x).nf === 'General') { const t = hf.getCellValueDetailedType(a), nf = t === 'NUMBER_DATE' ? 'dd/mm/yyyy' : t === 'NUMBER_DATETIME' ? 'dd/mm/yyyy hh:mm' : t === 'NUMBER_PERCENT' ? '0.00%' : this.inherit(s, s.cells.get(k)); if (nf) s.cells.get(k).s = this.st.derive(x.s, { nf }); } } }
    for (const sh of this.sheets) if (!sh.other) this.spills(sh, hf.getSheetId(sh.name));
  }
  inherit(s, x) { // like Excel, =A1+30 or =SUM(A1:A9) picks up the format it adds up
    if (x.t !== 'n') return null; const m = /^(?:(SUM|MAX|MIN|AVERAGE|MEDIAN)\()?\$?([A-Z]{1,3})\$?(\d+)(.*)$/i.exec(x.f); if (!m) return null; const o = s.get(+m[3] - 1, colIdx(m[2])); if (!o || o.t !== 'n') return null; const nf = this.xf(o).nf, rest = m[4].trim(); if (nf === 'General' || nf === '@') return null; const plain = !m[1] && !rest;
    if (isDateNf(nf)) return plain || /^(max|min)$/i.test(m[1] || '') || /^[+-]\s*\d+$/.test(rest) ? nf : null; if (/%/.test(nf)) return plain || m[1] ? nf : null; return plain || m[1] || /^[-+*]/.test(rest) ? nf : null;
  }
  recalcAll() { const hf = this.engine(); for (const s of this.sheets) { if (s.other) continue; const id = hf.getSheetId(s.name); for (const [k, x] of Array.from(s.cells)) if (x.f !== undefined && !this.frozen.has(s.name + '!' + k)) this.take(s, k, hf.getCellValue({ sheet: id, row: kr(k), col: kc(k) })); this.spills(s, id); } }
  calc(f, s) { const hf = this.engine(); const v = hf.calculateFormula('=' + f.replace(/^=/, ''), hf.getSheetId(s.name)); const g = x => x && typeof x === 'object' && !Array.isArray(x) ? x.value + (x.message ? ' (' + x.message + ')' : '') : x; return Array.isArray(v) ? v.map(r => r.map(g)) : g(v); }

  /* undo */
  begin(label) { if (!this.group) { this.group = { label, d: 0, n: 0, items: [] }; } this.group.d++; }
  end() { const g = this.group; if (--g.d) return null; this.group = null; if (g.items.length) { this.undoS.push(g); this.redoS = []; if (this.undoS.length > 100) this.undoS.shift(); let q = 0; for (let i = this.undoS.length - 1; i >= 0; i--) if (this.undoS[i].items.some(x => x.snap) && ++q > 15) { this.undoS.splice(0, i + 1); break; } this.onchange(); return g; } return null; }
  tx(label, fn) { this.begin(label); try { return fn(); } finally { this.end(); } }
  snap() { return { sheets: this.sheets.map(s => s.clone()), z: { ...this.z }, names: this.names.slice() }; }
  restore(o) { this.sheets = o.sheets.map(s => s.clone()); this.sheets.forEach(s => { s.dirty = true; s._u = null; }); this.z = { ...o.z }; this.names = o.names.slice(); this.drop(); if (this.hasF()) { this.engine(); } }
  play(from, to) {
    const g = from.pop(); if (!g) return null; const inv = { ...g, items: [] };
    for (const it of g.items.slice().reverse()) {
      if (it.snap) { inv.items.push({ snap: this.snap() }); this.restore(it.snap); }
      else { const s = this.sheets.find(x => x.name === it.sheet); if (!s) continue; const now = []; for (const [k] of it.cells) now.push([k, s.cells.get(k)]); inv.items.push({ sheet: it.sheet, cells: now }); for (const [k, x] of it.cells) x ? s.cells.set(k, x) : s.cells.delete(k); s.dirty = true; s._u = null; this.sync(s, it.cells.map(x => x[0])); }
    }
    to.push(inv); this.onchange(); return g;
  }
  undo() { return this.play(this.undoS, this.redoS); }
  redo() { return this.play(this.redoS, this.undoS); }
  structural(label, fn) { return this.tx(label, () => { const sn = this.snap(); try { const r = fn(); this.group.items.push({ snap: sn }); this.drop(); this.sheets.forEach(s => { s.dirty = true; s._u = null; }); if (this.hasF()) { this.engine(); this.recalcAll(); } return r; } catch (e) { this.sheets = sn.sheets; this.z = sn.z; this.names = sn.names; throw e; } }); }

  /* edits */
  put(s, list, label = 'Edit') { // list: [key, cell|null]
    return this.tx(label, () => {
      if (list.some(([k]) => s.cells.get(k)?.sp !== undefined)) list = list.filter(([k, x]) => x || s.cells.get(k)?.sp === undefined);
      const before = [], ks = []; let val = false;
      for (const [k, x] of list) { const o = s.cells.get(k); before.push([k, o]); if ((o?.v ?? null) !== (x?.v ?? null) || o?.f !== x?.f) { val = true; ks.push(k); } x ? s.cells.set(k, x) : s.cells.delete(k); }
      this.group.items.push({ sheet: s.name, cells: before }); this.group.n += list.length; s.dirty = true; if (val) { s._u = null; this.sync(s, ks); }
      if (this.touched) for (const [k] of list) this.touched.push([s, k]);
    });
  }
  make(s, r, c, raw) { // raw text or JS value -> cell, keeping format
    const o = s.get(r, c), st = o?.s ?? s.rows.get(r)?.s ?? s.cols.get(c)?.s ?? 0, nf = (this.st.xfs[st] || BASE).nf; let p;
    if (raw === null || raw === undefined || raw === '') return st ? { v: null, t: 'n', s: st } : null;
    if (typeof raw === 'number') p = { v: raw, t: 'n' }; else if (typeof raw === 'boolean') p = { v: raw, t: 'b' }; else p = parseInput(raw, nf);
    if (!p) return st ? { v: null, t: 'n', s: st } : null; const x = { v: p.v, t: p.t, s: p.nf && (nf === 'General' || (isDateNf(p.nf) && !isDateNf(nf))) ? this.st.derive(st, { nf: p.nf }) : st };
    if (this.d1904 && p.nf && isDateNf(p.nf) && x.v > 1462) x.v -= 1462;
    if (p.f !== undefined) x.f = prefix(p.f); return x;
  }
  setText(s, r, c, raw) { this.put(s, [[key(r, c), this.make(s, r, c, raw)]]); }
  setBlock(s, r, c, rows, label) { const l = []; rows.forEach((w, i) => w.forEach((x, j) => l.push([key(r + i, c + j), this.make(s, r + i, c + j, x)]))); this.put(s, l, label); return l.length; }
  each(g, fn) { for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) fn(r, c); }
  clear(s, g, all) { const l = []; for (const [k, x] of s.cells) { const r = kr(k), c = kc(k); if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) l.push([k, all || !x.s ? null : { v: null, t: 'n', s: x.s }]); } if (l.length) this.put(s, l, 'Clear'); return l.length; }
  style(s, g, patch) { if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > 300000) throw Error('That selection is too large to format at once.'); const l = []; this.each(g, (r, c) => { const o = s.get(r, c), p = typeof patch === 'function' ? patch(r, c, this.xf(o)) : patch, st = o?.s ?? s.rows.get(r)?.s ?? s.cols.get(c)?.s ?? 0; l.push([key(r, c), { ...(o || { v: null, t: 'n' }), s: this.st.derive(st, p) }]); }); this.put(s, l, 'Format'); }
  fill(s, src, g, label = 'Fill') { const l = [], h = src.r2 - src.r1 + 1, w = src.c2 - src.c1 + 1; this.each(g, (r, c) => { if (r >= src.r1 && r <= src.r2 && c >= src.c1 && c <= src.c2) return; const sr = src.r1 + (((r - src.r1) % h) + h) % h, sc = src.c1 + (((c - src.c1) % w) + w) % w; l.push([key(r, c), this.moved(s.get(sr, sc), r - sr, c - sc)]); }); this.put(s, l, label); return l.length; }
  moved(x, dr, dc) { if (!x) return null; const n = { ...x }; delete n.sp; delete n.af; if (n.f !== undefined) { n.f = shiftRel(n.f, dr, dc); } return n; }
  fillFormula(s, g, f) { const l = []; f = prefix(f.replace(/^=/, '')); this.each(g, (r, c) => { const x = this.make(s, r, c, '=1'); x.f = shiftRel(f, r - g.r1, c - g.c1); l.push([key(r, c), x]); }); this.put(s, l, 'Fill formula'); return l.length; }
  sort(s, g, by) { // by: [{c, desc}]
    if (s.merges.some(m => m.r1 <= g.r2 && m.r2 >= g.r1 && m.c1 <= g.c2 && m.c2 >= g.c1)) throw Error('Unmerge the merged cells in this range before sorting.');
    const idx = []; for (let r = g.r1; r <= g.r2; r++) idx.push(r); const rk = x => !x || x.v == null || x.v === '' ? 4 : x.t === 'n' ? 0 : x.t === 's' ? 1 : x.t === 'b' ? 2 : 3;
    idx.sort((a, b) => { for (const o of by) { const x = s.get(a, o.c), y = s.get(b, o.c), p = rk(x), q = rk(y); if (p === 4 || q === 4) { if (p !== q) return p - q; continue; } const d = p !== q ? p - q : p === 1 ? x.v.localeCompare(y.v, undefined, { sensitivity: 'base', numeric: true }) : p === 3 ? 0 : x.v - y.v; if (d) return o.desc ? -d : d; } return a - b; });
    const l = []; idx.forEach((from, i) => { const to = g.r1 + i; if (from !== to) for (let c = g.c1; c <= g.c2; c++) { const x = s.get(from, c), o = s.get(to, c); if (x || o) l.push([key(to, c), this.moved(x, to - from, 0)]); } }); if (l.length) this.put(s, l, 'Sort'); return idx.length;
  }
  merge(s, g) { this.structural('Merge', () => { const inter = m => m.r1 <= g.r2 && m.r2 >= g.r1 && m.c1 <= g.c2 && m.c2 >= g.c1, had = s.merges.filter(inter); s.merges = s.merges.filter(m => !inter(m)); if (had.length) return; let first = null; this.each(g, (r, c) => { const k = key(r, c), x = s.cells.get(k); if (!x) return; if (x.v != null) { if (!first) first = x; if (r !== g.r1 || c !== g.c1) s.cells.set(k, { v: null, t: 'n', s: x.s }); } }); if (first) s.cells.set(key(g.r1, g.c1), { ...first }); s.merges.push({ ...g }); }); }
  size(s, ax, list, o) { this.structural('Resize', () => { const m = ax === 'c' ? s.cols : s.rows; for (const i of list) { const cur = { ...(m.get(i) || {}), ...o }; m.set(i, cur); } }); }
  freeze(s, r, c) { this.structural('Freeze', () => { s.fr = r; s.fc = c; s.frzDirty = true; }); }

  /* rows, columns, sheets */
  parts(s) { const p = relsOf(s.path); if (!this.z[p]) return []; return Array.from(strFromU8(this.z[p]).matchAll(/<Relationship\b([^>]*)>/g)).map(m => ({ t: (at(m[1], 'Type') || '').split('/').pop(), p: at(m[1], 'TargetMode') === 'External' ? '' : resolve(s.path, at(m[1], 'Target') || '') })).filter(x => this.z[x.p]); }
  shift(s, ax, i, n) {
    this.structural(n > 0 ? 'Insert' : 'Delete', () => {
      const col = ax === 'c', lim = col ? K : MAXR, u = s.used(); if (n > 0 && (col ? u.c : u.r) + n >= lim) throw Error('That would push data off the sheet.');
      const ed = (p, f) => this.z[p] = strToU8(f(strFromU8(this.z[p])));
      for (const q of this.parts(s)) {
        if (q.t === 'table') { const x = strFromU8(this.z[q.p]), g = parseRange(at(/<table\b([^>]*)>/.exec(x)[1], 'ref')), lo = col ? g.c1 : g.r1, hi = col ? g.c2 : g.r2; const inside = n > 0 ? i > lo && i <= hi : i <= hi && i - n > lo; if (inside && (col || (n < 0 && i <= g.r1))) throw Error('Columns inside an Excel table can\'t be added or removed here. Convert it to a normal range in Excel first.'); if (n < 0 && i <= lo && i - n > lo) throw Error('This would delete the header of an Excel table, so it was not done.'); }
      }
      for (const q of this.parts(s)) {
        if (/^(table|comments|pivotTable|threadedComment)$/.test(q.t)) ed(q.p, x => x.replace(/(\sref=")([^"]+)"/g, (m, a, v) => { const w = adjRef(v, ax, i, n); return w ? a + w + '"' : m; }));
        if (q.t === 'drawing') ed(q.p, x => x.replace(col ? /(<(?:\w+:)?col>)(\d+)(<)/g : /(<(?:\w+:)?row>)(\d+)(<)/g, (m, a, v, b) => { let w = adjI(+v, i, n); return a + (w < 0 ? i : w) + b; }));
        if (q.t === 'vmlDrawing') ed(q.p, x => x.replace(col ? /(<x:Column>)(\d+)(<)/g : /(<x:Row>)(\d+)(<)/g, (m, a, v, b) => { let w = adjI(+v, i, n); return a + (w < 0 ? i : w) + b; }));
      }
      const nc = new Map(); for (const [k, x] of s.cells) { const r = kr(k), c = kc(k), j = adjI(col ? c : r, i, n); if (j >= 0) nc.set(col ? key(r, j) : key(j, c), x.sp !== undefined ? null : x); } for (const [k, x] of nc) if (!x) nc.delete(k); s.cells = nc;
      const mm = col ? s.cols : s.rows, nm = new Map(); for (const [k, x] of mm) { const j = adjI(k, i, n); if (j >= 0) nm.set(j, x); } if (n > 0 && i > 0 && mm.get(i - 1)) { const q = mm.get(i - 1); for (let j = 0; j < n; j++) nm.set(i + j, col ? { w: q.w, s: q.s } : { h: q.h, a: q.a, s: q.s }); } if (col) s.cols = nm; else s.rows = nm;
      if (n > 0 && i > 0) for (const [k, x] of Array.from(s.cells)) { const r = kr(k), c = kc(k); if ((col ? c : r) === i - 1 && x.s) for (let j = 0; j < n; j++) s.cells.set(col ? key(r, i + j) : key(i + j, c), { v: null, t: 'n', s: x.s }); }
      s.merges = s.merges.map(m => { const q = adjSpan(col ? m.c1 : m.r1, col ? m.c2 : m.r2, i, n); return q && (col ? { ...m, c1: q[0], c2: q[1] } : { ...m, r1: q[0], r2: q[1] }); }).filter(m => m && (m.r1 !== m.r2 || m.c1 !== m.c2));
      const fk = col ? 'fc' : 'fr'; if (s[fk]) { const o = s[fk]; s[fk] = n > 0 ? (i < o ? o + n : o) : o - Math.max(0, Math.min(o, i - n) - Math.min(o, i)); if (o !== s[fk]) s.frzDirty = true; }
      s.tail = s.tail.replace(/<conditionalFormatting\b[^>]*>[\s\S]*?<\/conditionalFormatting>|<dataValidation\b[^>]*?(?:\/>|>[\s\S]*?<\/dataValidation>)|<(autoFilter|hyperlink|sortState|sortCondition)\b[^>]*>/g, m => m.replace(/(\s(?:sq)?ref=")([^"]+)"/, (z, a, v) => { const w = adjRef(v, ax, i, n); return w ? a + w + '"' : z; }).replace(/<(formula\d?)>([\s\S]*?)<\//g, (z, t, f) => '<' + t + '>' + esc(adjustF(dec(f), s.name, s.name, ax, i, n)) + '</'));
      this.allF((f, home) => adjustF(f, home, s.name, ax, i, n));
    });
  }
  allF(fn) {
    for (const s of this.sheets) for (const [k, x] of s.cells) if (x.f !== undefined) { const f = fn(x.f, s.name); if (f !== x.f) s.cells.set(k, { ...x, f, si: undefined }); }
    this.names = this.names.map(d => ({ ...d, f: fn(d.f, '\u0001') })); this.namesDirty = true;
    for (const p in this.z) if (/charts\/chart[^/]*\.xml$/.test(p)) { const x = strFromU8(this.z[p]), y = x.replace(/<((?:\w+:)?f)>([^<]*)</g, (m, t, f) => '<' + t + '>' + esc(fn(dec(f), '\u0001')) + '<'); if (x !== y) this.z[p] = strToU8(y); }
  }
  freeName(n) { n = String(n || 'Sheet').replace(/[\\/?*[\]:]/g, ' ').replace(/^'+|'+$/g, '').trim().slice(0, 31) || 'Sheet'; let o = n, i = 2; while (this.sheets.some(s => s.name.toLowerCase() === o.toLowerCase())) o = n.slice(0, 27) + ' ' + i++; return o; }
  addSheet(name, quiet) { const go = () => { let i = 1; while (this.z[`xl/worksheets/sheet${i}.xml`] || this.sheets.some(s => s.path === `xl/worksheets/sheet${i}.xml`)) i++; const s = new Sheet(this.freeName(name || 'Sheet' + (this.sheets.length + 1))); parseSheet(BLANK_SHEET, s, []); s.path = `xl/worksheets/sheet${i}.xml`; s.id = Math.max(0, ...this.sheets.map(x => x.id)) + 1; s.isNew = true; s.dirty = true; this.sheets.push(s); return s; }; return quiet ? go() : this.structural('Add sheet', go); }
  renameSheet(s, n) { n = String(n).trim(); if (n === s.name) return; if (!n || n.length > 31 || /[\\/?*[\]:]/.test(n) || /^'|'$/.test(n)) throw Error('Sheet names can be up to 31 characters, without \\ / ? * [ ] :'); if (this.sheets.some(x => x !== s && x.name.toLowerCase() === n.toLowerCase())) throw Error('There is already a sheet with that name.'); this.structural('Rename sheet', () => { const o = s.name.toLowerCase(); s.name = n; this.allF(f => mapRefs(f, sh => sh && sh.toLowerCase() === o ? { name: n } : undefined)); }); }
  delSheet(s) { if (this.sheets.filter(x => !x.hidden).length < 2 && !s.hidden) throw Error('A file needs at least one sheet.'); this.structural('Delete sheet', () => { const i = this.sheets.indexOf(s), o = s.name.toLowerCase(); this.sheets.splice(i, 1); this.names = this.names.filter(d => +d.l !== i || d.l === null).map(d => d.l !== null && +d.l > i ? { ...d, l: String(d.l - 1) } : d); this.allF(f => mapRefs(f, sh => sh && sh.toLowerCase() === o ? '#REF!' : undefined)); }); }

  /* export */
  save(level = 6) {
    const z = { ...this.z }; for (const s of this.sheets) if (s.dirty || s.isNew) z[s.path] = strToU8(writeSheet(s, this)); // may add strings
    const ctP = '[Content_Types].xml', T = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'; let ct = strFromU8(z[ctP]), wr = strFromU8(z[this.wrp]), wb = strFromU8(z[this.wp]);
    const addCT = (p, t) => { if (!ct.includes('"/' + p + '"')) ct = ct.replace('</Types>', `<Override PartName="/${p}" ContentType="${t}"/></Types>`); };
    const addRel = (t, p) => { let i = 1; while (wr.includes('"rId' + i + '"')) i++; wr = wr.replace('</Relationships>', `<Relationship Id="rId${i}" Type="${RNS}/${t}" Target="/${p}"/></Relationships>`); return 'rId' + i; };
    if (this.sst.length > this.sst0) {
      const add = this.sst.slice(this.sst0).map(v => '<si><t xml:space="preserve">' + esc(v) + '</t></si>').join(''); let sp = this.sstP;
      if (!sp || !z[sp]) { sp = 'xl/sharedStrings.xml'; z[sp] = strToU8(HDR + `<sst xmlns="${NS}"></sst>`); addCT(sp, T + 'sharedStrings+xml'); addRel('sharedStrings', sp); }
      let x = strFromU8(z[sp]).replace(/(<sst\b[^>]*?)\s(?:unique)?[cC]ount="\d+"/g, '$1').replace(/(<sst\b[^>]*?)\s(?:unique)?[cC]ount="\d+"/g, '$1'); x = /<sst\b[^>]*\/>/.test(x) ? x.replace(/(<sst\b[^>]*)\/>/, (m, a) => a + '>' + add + '</sst>') : x.slice(0, x.lastIndexOf('</')) + add + x.slice(x.lastIndexOf('</')); z[sp] = strToU8(x);
    }
    z[this.stP] = strToU8(this.st.toXml());
    for (const s of this.sheets) if (s.isNew) { addCT(s.path, T + 'worksheet+xml'); if (!s.rid || !wr.includes('"' + s.rid + '"')) s.rid = addRel('worksheet', s.path); }
    const d = dom(wb), sh = els(d, 'sheets')[0], old = {}; Array.from(sh.children).forEach(e => { const id = Array.from(e.attributes).find(a => a.localName === 'id' && a.name !== 'id')?.value; old[id] = e; sh.removeChild(e); });
    for (const s of this.sheets) { let e = old[s.rid]; if (!e) { e = d.createElementNS(sh.namespaceURI, 'sheet'); e.setAttributeNS(RNS, 'r:id', s.rid); e.setAttribute('sheetId', s.id); } e.setAttribute('name', s.name); if (s.hidden && !s.other) e.setAttribute('state', 'hidden'); else if (!s.other) e.removeAttribute('state'); sh.appendChild(e); }
    const keep = new Set(this.sheets.map(s => s.rid)); for (const id in old) if (!keep.has(id)) { const m = new RegExp(`<Relationship\\b[^>]*Id="${id}"[^>]*?/>`).exec(wr); if (m) { const p = resolve(this.wp, at(m[0].slice(13), 'Target')); wr = wr.replace(m[0], ''); ct = ct.replace(new RegExp(`<Override\\b[^>]*PartName="/${p.replace(/[.]/g, '\\.')}"[^>]*?/>`), ''); delete z[p]; delete z[relsOf(p)]; } }
    els(d, 'workbookView').forEach(e => { e.setAttribute('activeTab', Math.max(0, this.active || 0)); e.setAttribute('firstSheet', 0); });
    if (this.namesDirty) { let dn = els(d, 'definedNames')[0]; if (dn) { const o = Array.from(dn.children); dn.textContent = ''; for (const n of this.names) { const e = (o.find(q => q.getAttribute('name') === n.n) || d.createElementNS(sh.namespaceURI, 'definedName')).cloneNode(false); e.textContent = n.f; n.l === null ? e.removeAttribute('localSheetId') : e.setAttribute('localSheetId', n.l); dn.appendChild(e); } if (!dn.children.length) dn.remove(); } }
    let cp = els(d, 'calcPr')[0]; if (!cp) { cp = d.createElementNS(sh.namespaceURI, 'calcPr'); let a = els(d, 'definedNames')[0] || els(d, 'externalReferences')[0] || sh; a.parentNode.insertBefore(cp, a.nextSibling); } cp.setAttribute('fullCalcOnLoad', 1);
    const cc = /<Relationship\b[^>]*calcChain"[^>]*?\/>/.exec(wr); if (cc) { wr = wr.replace(cc[0], ''); ct = ct.replace(/<Override\b[^>]*calcChain[^>]*?\/>/, ''); delete z[resolve(this.wp, at(cc[0].slice(13), 'Target'))]; }
    ct = ct.replace(/template\.main\+xml/, 'sheet.main+xml').replace(/template\.macroEnabled/, 'sheet.macroEnabled');
    z[ctP] = strToU8(ct); z[this.wrp] = strToU8(wr); z[this.wp] = strToU8(ser(d)); this.macro = /macroEnabled/.test(ct); return zipSync(z, { level });
  }
  exportAs(type, s) {
    if (type === 'csv') return strToU8('\ufeff' + this.grid(s).map(r => r.map(x => /[",\n\r]/.test(x) ? '"' + x.replace(/"/g, '""') + '"' : x).join(',')).join('\r\n'));
    const x = this.save(); if (type === 'xlsx' || type === 'xlsm') return x;
    return new Uint8Array(XLSX.write(XLSX.read(x, { type: 'array', cellNF: true, cellStyles: true }), { type: 'array', bookType: type === 'xls' ? 'biff8' : type }));
  }
  grid(s, g) { const u = s.used(); g ||= { r1: 0, c1: 0, r2: u.r, c2: u.c }; const o = []; for (let r = g.r1; r <= g.r2; r++) { const w = []; for (let c = g.c1; c <= g.c2; c++) w.push(this.text(s, r, c)); o.push(w); } return o; }
  static fnNames() { return HyperFormula.getRegisteredFunctionNames('enGB'); }
}
export function csv(t, sep) {
  t = t.replace(/^\ufeff/, ''); const sm = /^sep=(.)\r?\n/i.exec(t); if (sm) { sep = sm[1]; t = t.slice(sm[0].length); }
  if (!sep) { const l = t.slice(0, 20000).replace(/"[^"]*"/g, '').split(/\r?\n/).slice(0, 20); let best = 0; sep = ','; for (const d of [',', '\t', ';', '|']) { const n = l.filter(Boolean).map(x => x.split(d).length - 1), q = Math.min(...n) * 10 + n.reduce((a, b) => a + b, 0) / (n.length || 1); if (q > best) { best = q; sep = d; } } }
  const out = []; let row = [], i = 0, n = t.length;
  while (i < n) { let v; if (t[i] === '"') { let j = i + 1; v = ''; for (; ;) { const q = t.indexOf('"', j); if (q < 0) { v += t.slice(j); i = n; break; } v += t.slice(j, q); if (t[q + 1] === '"') { v += '"'; j = q + 2; } else { i = q + 1; break; } } while (i < n && t[i] !== sep && t[i] !== '\n' && t[i] !== '\r') v += t[i++]; } else { let j = i; while (j < n && t[j] !== sep && t[j] !== '\n' && t[j] !== '\r') j++; v = t.slice(i, j); i = j; } row.push(v); if (i >= n) break; if (t[i] === sep) { i++; if (i >= n) row.push(''); continue; } if (t[i] === '\r' && t[i + 1] === '\n') i++; i++; out.push(row); row = []; }
  if (row.length) out.push(row); return out;
}
