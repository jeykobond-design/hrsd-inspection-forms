/* Inspection forms calculation engine.
   A cell-by-cell port of INSPECTION_FORMS_DEMO.xlsm formulas.
   Addresses: E! = INSPECTION_ENTRY_FORM, U! = UST_FORM, C! = COUP_FORM_1, L! = Lists,
              M! = MAIN_TABLE, R! = Rev LOF Calcs, P! = REPORT.
   Inputs are plain values keyed by address; dates/times are Excel serial numbers. */
(function (G) {
'use strict';

/* ---------- Excel value semantics ---------- */
class XErr { constructor(c) { this.code = c; } toString() { return this.code; } }
const err = c => { throw new XErr(c); };
const isErr = v => v instanceof XErr;
const isNum = v => typeof v === 'number' && isFinite(v);
const blank = v => v === null || v === undefined;
const chk = v => { if (isErr(v)) throw v; return v; };

function timeVal(s) {
  const m = String(s).trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i);
  if (!m) return null;
  let h = +m[1]; const mi = +m[2], se = +(m[3] || 0);
  if (m[4]) { const pm = /pm/i.test(m[4]); if (h === 12) h = pm ? 12 : 0; else if (pm) h += 12; }
  if (h > 23 || mi > 59) return null;
  return (h * 3600 + mi * 60 + se) / 86400;
}
function num(v) {
  v = chk(v);
  if (blank(v)) return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const t = String(v).trim();
  if (t !== '' && !isNaN(+t)) return +t;
  const tv = timeVal(t); if (tv !== null) return tv;
  return err('#VALUE!');
}
function gen(n) {
  if (Number.isInteger(n)) return String(n);
  let s = String(parseFloat(n.toPrecision(15)));
  if (/e/i.test(s)) s = parseFloat(n.toPrecision(15)).toFixed(20).replace(/0+$/, '').replace(/\.$/, '');
  return s;
}
function txt(v) {
  v = chk(v);
  if (blank(v)) return '';
  if (typeof v === 'number') return gen(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v);
}
const N = v => { v = chk(v); return typeof v === 'number' ? v : (typeof v === 'boolean' ? (v ? 1 : 0) : 0); };
function eq(a, b) {
  a = chk(a); b = chk(b);
  if (blank(a)) a = typeof b === 'number' ? 0 : typeof b === 'boolean' ? false : '';
  if (blank(b)) b = typeof a === 'number' ? 0 : typeof a === 'boolean' ? false : '';
  if (typeof a === 'string' && typeof b === 'string') return a.toLowerCase() === b.toLowerCase();
  if (typeof a === 'number' && typeof b === 'number') return clean(a) === clean(b);
  return a === b;
}
const rank = v => typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2;
function cmp(a, b) { // -1,0,1 Excel ordering
  a = chk(a); b = chk(b);
  if (blank(a)) a = typeof b === 'string' ? '' : 0;
  if (blank(b)) b = typeof a === 'string' ? '' : 0;
  const ra = rank(a), rb = rank(b);
  if (ra !== rb) return ra < rb ? -1 : 1;
  if (typeof a === 'string') { a = a.toLowerCase(); b = b.toLowerCase(); }
  if (typeof a === 'number') { a = clean(a); b = clean(b); }
  return a < b ? -1 : a > b ? 1 : 0;
}
const lt = (a, b) => cmp(a, b) < 0, le = (a, b) => cmp(a, b) <= 0, gt = (a, b) => cmp(a, b) > 0, ge = (a, b) => cmp(a, b) >= 0;
const clean = x => parseFloat(x.toPrecision(15));
const TRIM = v => txt(v).replace(/^ +| +$/g, '').replace(/ {2,}/g, ' ');
const LOWER = v => txt(v).toLowerCase();
const ISNUMBER = v => isNum(v);
const ISTEXT = v => typeof v === 'string';
const IFERROR = (f, alt) => { try { const v = f(); if (isErr(v)) return alt; return v; } catch (e) { if (isErr(e)) return alt; throw e; } };
const isBlankish = v => eq(v, '');
function SWITCH(v, ...a) { // pairs of [match, thunk], optional default thunk last
  v = chk(v);
  let i = 0;
  for (; i + 1 < a.length; i += 2) if (eq(v, a[i])) return typeof a[i + 1] === 'function' ? a[i + 1]() : a[i + 1];
  if (i < a.length) return typeof a[i] === 'function' ? a[i]() : a[i];
  return err('#N/A');
}
function flat(args) { const o = []; for (const a of args) Array.isArray(a) ? o.push(...flat(a)) : o.push(a); return o; }
function TEXTJOIN(d, ign, ...args) { const parts = flat(args).map(txt); return (ign ? parts.filter(p => p !== '') : parts).join(d); }
function nums(arr) { const o = []; for (const v of arr) { if (isErr(v)) throw v; if (isNum(v)) o.push(v); } return o; }
const COUNT = (...a) => flat(a).filter(isNum).length;
const MIN = (...a) => { const n = nums(flat(a)); return n.length ? Math.min(...n) : 0; };
const MAX = (...a) => { const n = nums(flat(a)); return n.length ? Math.max(...n) : 0; };
const SUM = (...a) => nums(flat(a)).reduce((s, x) => s + x, 0);
const AVERAGE = (...a) => { const n = nums(flat(a)); return n.length ? n.reduce((s, x) => s + x, 0) / n.length : err('#DIV/0!'); };
function wild(p) { return new RegExp('^' + p.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/~\*/g, '\u0001').replace(/~\?/g, '\u0002').replace(/\*/g, '.*').replace(/\?/g, '.').replace(/\u0001/g, '\\*').replace(/\u0002/g, '\\?') + '$', 'is'); }
function COUNTIF(arr, crit) {
  crit = chk(crit);
  let op = '=', val = crit;
  if (typeof crit === 'string') { const m = crit.match(/^(<=|>=|<>|<|>|=)?([\s\S]*)$/); op = m[1] || '='; val = m[2]; }
  let n = null;
  if (typeof val === 'number') n = val;
  else { const t = String(val).trim(); if (/^-?(\d+\.?\d*|\.\d+)(e-?\d+)?%$/i.test(t)) n = parseFloat(t) / 100; else if (t !== '' && !isNaN(+t)) n = +t; }
  let c = 0;
  for (const v of arr) {
    if (isErr(v)) continue;
    if (n !== null) {
      if (!isNum(v)) { if (op === '<>') c++; continue; }
      const a = clean(v), b = clean(n);
      if ((op === '=' && a === b) || (op === '<>' && a !== b) || (op === '<' && a < b) || (op === '>' && a > b) || (op === '<=' && a <= b) || (op === '>=' && a >= b)) c++;
    } else {
      const s = blank(v) ? '' : (typeof v === 'string' ? v : null);
      if (op === '=') { if (s !== null && (val === '' ? s === '' : wild(String(val)).test(s))) c++; }
      else if (op === '<>') { if (s === null || !wild(String(val)).test(s)) c++; }
    }
  }
  return c;
}
function rnd(x, d) {
  const s = x < 0 ? -1 : 1; x = Math.abs(clean(x));
  const str = String(x);
  const r = /e/i.test(str) ? Math.round(x * Math.pow(10, d)) : Math.round(+(str + 'e' + d));
  return s * (+(r + 'e-' + d));
}
const ROUND = (x, d) => rnd(num(x), d);
function fixed(x, min, max) {
  const r = rnd(x, max); let s = Math.abs(r).toFixed(max);
  if (max > min) { s = s.replace(new RegExp('0{1,' + (max - min) + '}$'), ''); s = s.replace(/\.$/, ''); }
  return (r < 0 && +s !== 0 ? '-' : '') + s;
}
const EPOCH = Date.UTC(1899, 11, 30);
const toSerial = iso => { if (!iso) return null; const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})$/); if (!m) return null; return (Date.UTC(+m[1], +m[2] - 1, +m[3]) - EPOCH) / 864e5; };
const ymd = s => { const d = new Date(EPOCH + Math.floor(s + 1e-9) * 864e5); return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()]; };
const YEAR = v => { const n = num(v); if (n < 0) err('#NUM!'); return ymd(n)[0]; };
function DATEDIF_Y(a, b) { a = num(a); b = num(b); if (a > b) err('#NUM!'); const [y1, m1, d1] = ymd(a), [y2, m2, d2] = ymd(b); let y = y2 - y1; if (m2 < m1 || (m2 === m1 && d2 < d1)) y--; return y; }
const p2 = n => String(n).padStart(2, '0');
function TEXT(v, f) {
  v = chk(v);
  let x;
  if (blank(v)) x = 0;
  else if (typeof v === 'number') x = v;
  else if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  else { const t = String(v).trim(); if (t !== '' && !isNaN(+t)) x = +t; else { const tv = timeVal(t); if (tv === null) return String(v); x = tv; } }
  switch (f) {
    case '0.0##': return fixed(x, 1, 3);
    case '0.000': return fixed(x, 3, 3);
    case '0.000#': return fixed(x, 3, 4);
    case '0.0000': return fixed(x, 4, 4);
    case '0.00': return fixed(x, 2, 2);
    case '0.00#': return fixed(x, 2, 3);
    case '0.0': return fixed(x, 1, 1);
    case '0%': return fixed(x * 100, 0, 0) + '%';
    case '0.00%': return fixed(x * 100, 2, 2) + '%';
    case 'yyyy': return String(ymd(x)[0]);
    case 'yymmdd': { const [y, m, d] = ymd(x); return p2(y % 100) + p2(m) + p2(d); }
    case 'h:mm': case 'hhmm': {
      const tot = Math.round((x - Math.floor(x)) * 1440 + 1e-9) % 1440, h = Math.floor(tot / 60), m = tot % 60;
      return f === 'h:mm' ? h + ':' + p2(m) : p2(h) + p2(m);
    }
  }
  throw new Error('TEXT format ' + f);
}
function TIMEVALUE(s) { const t = timeVal(txt(s)); return t === null ? err('#VALUE!') : t; }
function LOOKUP(x, keys, res) { x = num(x); let k = -1; for (let i = 0; i < keys.length; i++) if (keys[i] <= x) k = i; return k < 0 ? err('#N/A') : res[k]; }
function MODE(vals) { const cnt = new Map(); let best = null, bc = 1; for (const v of vals) { const c = (cnt.get(v) || 0) + 1; cnt.set(v, c); if (c > bc) { bc = c; best = v; } }
  if (best === null) return err('#N/A');
  // Excel returns the value whose first occurrence comes first among those with the top count
  for (const v of vals) if (cnt.get(v) === bc) return v;
  return best; }

/* ---------- static data ---------- */
const CLOCKS = ['12:00(Top)', '1:30(Top)', '3:00 (Middle)', '4:30 (Bottom)', '6:00 (Bottom)', '7:30 (Bottom)', '9:00 (Middle)', '10:30 (Top)'];
const LISTS = {
  A: ['good', 'good to fair', 'fair', 'fair to poor', 'poor'],
  B: ['rubber-mastic', 'wax tape', 'rubber-mastic + polywrap'],
  C: ['prior to backfill', 'after inspection'],
  D: ['intact', 'cracked / webbed', 'minor corrosion / staining', 'backfill adhered'],
  E: ['effective', 'partially effective', 'ineffective'],
  F: ['none', 'sloping up', 'sloping down', 'other utilities', 'groundwater', 'clock positions not accessible', 'limited excavation', 'hardware good', 'hardware replaced'],
  G: ['planned (risk-based)', 'valve replacement', 'pipe repair', 'emergency repair', 'other construction'],
  H: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 25, 30, 40, 50],
  I: ['step block', 'pipe coupon', 'typical value'],
  J: ['critical force main', 'limited diversion'],
  K: ['no anomalies', 'hollow / delaminated', 'cracking', 'spalling / exposed aggregate'],
  L: ['no anomalies', 'mortar lining deteriorated', 'tuberculation', 'graphitic corrosion'],
  M: ['none', 'depression', 'bug holes / scars', 'spalling / aggregate'],
  O: ['coating intact', 'coating cracked / webbed', 'minor corrosion / staining', 'polywrap effective', 'polywrap partially effective', 'polywrap ineffective', 'no coating'],
  P: ['none', 'up to 0.125”', '0.125” - 0.25”', '0.25” - 0.50”', 'over 0.50”'],
  Q: ['localized', 'below spring line', 'throughout'],
  R: ['none', 'sloping up', 'sloping down', 'other utilities', 'groundwater', 'limited excavation', 'hardware good', 'hardware replaced'],
  S: ['good (diaper intact)', 'fair (straps / band exposed)', 'degraded, voids filled', 'degraded, voids open', 'no joint exposed'],
  T: ['bypass', 'line stop'],
  U: ['concrete + Denso', 'Denso only', 'concrete reaction block'],
  V: ['Class 52 DIP', 'Class 350 DIP', 'valve and fittings', 'PCCP', 'RCPP', 'HDPE', 'PVC'],
  Y: ['no anomalies', 'bug holes / scars', 'spalling / exposed aggregate', 'cracking'],
  Z: ['no anomalies', 'exposed aggregate', 'softened concrete / wall loss', 'reinforcement exposed']
};
const inList = (k, v) => !blank(v) && LISTS[k].some(x => eq(x, v));
const EXT6 = [[3, 0.033], [4, 0.04], [6, 0.0575], [8, 0.07541666666666667], [10, 0.0925], [12, 0.11], [14, 0.1275], [16, 0.1426229508196721], [18, 0.15853658536585366], [20, 0.175609756097561], [24, 0.2031496062992126], [30, 0.25196850393700787], [36, 0.3015748031496063], [42, 0.35039370078740156], [48, 0.39], [54, 0.44]];
const PI_PSI = 2 * (50 + 100), S_PSI = 42000; // Rev LOF Calcs AH20..AH23
const INTP = [4, 6, 8, 10, 12, 14, 16, 18, 20, 24, 30, 36, 42, 48, 54].map(d => [d, (PI_PSI * d) / (2 * S_PSI)]);
const LOF_BANDS = { S: [5, 4, 3, 2, 1], T: [0, 1, 5, 15, 50], U: [1, 5, 15, 50, 100] }; // rows 12..16
let PIPE = [], NOMINAL = null; // set via setData
function setData(pipe, nominal) { PIPE = pipe.map(r => ({ id: r[0], key: String(r[1]).toLowerCase(), nom: r[2], crit: r[3], cls: String(r[4]).toLowerCase() })); NOMINAL = nominal; }
function XLOOK(x, table) { const v = num(x); for (const [k, r] of table) if (clean(k) === clean(v)) return r; return err('#N/A'); }

/* ---------- the workbook ---------- */
const COLS = n => { let s = ''; n++; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
const CI = s => s.split('').reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0) - 1;

function compute(input) {
  const I = {};
  for (const k in input) { const v = input[k]; I[k] = (v === '' || v === undefined) ? null : v; }
  const F = {}, memo = new Map();
  const raw = a => {
    if (memo.has(a)) return memo.get(a);
    let v;
    if (F[a]) { memo.set(a, new XErr('#CIRC!')); try { v = F[a](); } catch (e) { if (isErr(e)) v = e; else throw e; } if (v === undefined) v = null; }
    else v = blank(I[a]) ? null : I[a];
    memo.set(a, v); return v;
  };
  const g = a => chk(raw(a));
  const rng = r => { const [sh, ref] = r.split('!'); const [a, b] = ref.split(':'); const p = x => { const m = x.match(/^([A-Z]+)(\d+)$/); return [CI(m[1]), +m[2]]; };
    const [c1, r1] = p(a), [c2, r2] = p(b); const o = []; for (let rr = r1; rr <= r2; rr++) for (let cc = c1; cc <= c2; cc++) o.push(raw(sh + '!' + COLS(cc) + rr)); return o; };
  const def = (a, f) => { F[a] = f; };
  const pass = a => () => (isBlankish(raw(a)) ? '' : g(a)); // =IF(x="","",x)

  /* ===== INSPECTION_ENTRY_FORM ===== */
  def('E!B9', () => (isBlankish(raw('E!B5')) || isBlankish(raw('E!B8')) || isBlankish(raw('E!D9'))) ? '' : TEXT(g('E!B5'), 'yyyy') + '_' + txt(g('E!B8')) + '_' + txt(g('E!D9')));
  def('E!E27', () => IFERROR(() => (isBlankish(raw('E!B5')) || isBlankish(raw('E!B8')) || isBlankish(raw('E!D9'))) ? '' :
    YEAR(g('E!B5')) + '_' + TRIM(g('E!B8')).split('_').join('-').split(' ').join('-') + '_Site-' + (() => { const t = TRIM(g('E!D9')); const i = (t + ' ').indexOf(' '); return TRIM(t.slice(0, i)); })(), ''));
  def('E!E28', () => isBlankish(raw('E!B5')) ? 'Fill in DATE' : isBlankish(raw('E!B8')) ? 'Fill in LINE NUMBER' : isBlankish(raw('E!D9')) ? 'Fill in SITE #' :
    (!/ust/i.test(txt(g('E!D12'))) && !/coupon/i.test(txt(g('E!D12')))) ? 'CA TEST TYPE must be UST or COUPON' : 'Ready');
  const thick = crit => () => {
    const B11 = TRIM(txt(g('E!B11'))), D11 = TRIM(txt(g('E!D11')));
    if (B11 === '' || D11 === '') return '';
    const mykey = (B11 + D11 + '-inch').toLowerCase(), fid = TRIM(txt(g('E!D7'))).toLowerCase(), cls = TRIM(txt(g('E!B12')).split('Class ').join('')).toLowerCase();
    const val = r => crit ? r.crit : r.nom;
    const size = PIPE.map(r => isNum(val(r)) && r.key === mykey);
    const clsr = PIPE.map((r, i) => size[i] && cls !== '' && (r.cls === cls || r.cls === 'class ' + cls));
    const fac = PIPE.map((r, i) => size[i] && fid !== '' && TRIM(r.id).toLowerCase() === fid);
    const any = a => a.some(Boolean);
    const both = fac.map((f, i) => f && clsr[i]);
    const best = any(both) ? both : any(fac) ? fac : any(clsr) ? clsr : null;
    let chart = 0;
    if (!crit && B11.toLowerCase() === 'dip' && cls !== '') chart = IFERROR(() => {
      const d = num(g('E!D11')), c = num(cls);
      const ri = NOMINAL.dias.findIndex(x => clean(x) === clean(d)), ci = NOMINAL.classes.findIndex(x => clean(x) === clean(c));
      if (ri < 0 || ci < 0) err('#N/A'); const v = NOMINAL.vals[ri][ci]; return blank(v) ? 0 : v; }, 0);
    const use = best ? best : (!crit && N(chart) > 0 ? null : size);
    if (use && any(use)) { const vals = PIPE.filter((r, i) => use[i]).map(val); return IFERROR(() => MODE(vals), vals[0]); }
    return !crit && N(chart) > 0 ? chart : 'Not found';
  };
  def('E!B13', thick(false));
  def('E!D13', thick(true));

  /* ===== Lists ===== */
  def('L!W2', () => { const m = TRIM(g('E!B11')).toUpperCase(); return ['DIP', 'CAS', 'AC', 'PVC', 'HDPE'].includes(m) ? 'IRON' : (m === 'RCP' || m === 'RCPP') ? 'RCP' : m === 'PCCP' ? 'PCCP' : 'OTHER'; });

  /* ===== UST_FORM ===== */
  // Max pit depth (K25) = highest max pit depth entered for the clock positions (N27:N34)
  def('U!K25', () => { const n = rng('U!N27:N34').filter(isNum); return n.length ? Math.max(...n) : null; });
  def('U!B4', pass('E!B9')); def('U!F4', pass('E!D13')); def('U!B8', pass('E!B11')); def('U!B10', pass('E!D11'));
  def('U!B14', pass('E!B12')); def('U!B15', pass('E!B13'));
  for (let r = 27; r <= 34; r++) def('U!M' + r, () => {
    const n = raw('U!N' + r); chk(n);
    if (!ISNUMBER(n) || N(g('U!B15')) <= 0) return '';
    if (n === 0) return 'None';
    const q = n / g('U!B15'); if (q > 1) return '--';
    return LOOKUP(ROUND(q, 4), [0, 0.05, 0.15, 0.25], ['Shallow', 'Moderate', 'Medium', 'Deep']);
  });
  def('U!E25', () => { const m = rng('U!M27:M34'); if (COUNTIF(m, '?*') === 0) return ''; const t = ['Deep', 'Medium', 'Moderate', 'Shallow']; const n = t.map(x => COUNTIF(m, x)); const mx = Math.max(...n); return mx === 0 ? 'None' : t[n.indexOf(mx)]; });
  const ustN = () => COUNT(rng('U!B27:L34'));
  const matWord = () => { const b = g('E!B11'); return eq(b, 'DIP') ? 'ductile iron' : eq(b, 'CAS') ? 'cast iron' : g('E!B11'); };
  def('U!B39', () => ustN() === 0 ? '' : isBlankish(raw('U!G38')) ? 'Exterior condition was not recorded.' :
    TEXTJOIN(' ', true, 'Pipe exterior was observed to be in', g('U!G38'), 'condition with',
      N(g('U!K25')) > 0 ? ((TRIM(g('U!E25')) === '' || eq(TRIM(g('U!E25')), 'None')) ? '' : LOWER(TRIM(g('U!E25'))) + ' ') + 'pitting' + (ISNUMBER(g('U!H25')) ? ' over approximately ' + TEXT(g('U!H25'), '0%') + ' of the exposed pipe' : '') + ' (max depth = ' + TEXT(g('U!K25'), '0.0##') + '”)' : 'no evidence of exterior corrosion') + '.');
  def('U!B41', () => ustN() === 0 ? '' : isBlankish(raw('U!G40')) ? 'Coating repair after UST was not recorded.' :
    TEXTJOIN(' ', true, 'All UST locations', N(g('U!K25')) > 0 ? 'and pits' : 'and scrapes', 'were coated with',
      SWITCH(g('U!G40'), 'rubber-mastic', 'rubber-mastic coating system', 'rubber-mastic + polywrap', 'rubber-mastic coating system and polywrapped', 'wax tape', 'wax tape coating system', ''), g('U!J40')) + '.');
  def('U!B42', () => eq(g('U!B13'), 'YES') ? 'How well was the polywrap protecting the pipe?' : 'How did the exterior coating look?');
  def('U!B43', () => ustN() === 0 ? '' : eq(g('U!B13'), 'YES') ?
    (isBlankish(raw('U!G42')) ? 'Polywrap condition was not recorded.' : 'The polyethylene encasement appears to be ' + txt(SWITCH(g('U!G42'), 'effective', 'an effective barrier', 'partially effective', 'a partially effective barrier', 'ineffective', 'an ineffective barrier (torn, brittle or loose)', '')) + ' based on the pipe exterior condition; it was reestablished prior to backfill.') :
    (isBlankish(raw('U!G42')) ? 'Exterior coating condition was not recorded.' : TEXTJOIN(' ', true, 'Pipe exterior', (isBlankish(raw('U!B12')) || eq(g('U!B12'), '--')) ? '' : LOWER(g('U!B12')), 'coating',
      SWITCH(g('U!G42'), 'intact', 'appeared to be intact', 'cracked / webbed', 'appeared to be cracked or webbed', 'minor corrosion / staining', 'was observed to have minor surface corrosion/staining', 'backfill adhered', 'had heavily adhered backfill material', '')) + '.'));
  const SITE_COND = v => SWITCH(v, 'none', 'No other site conditions were noted', 'sloping up', 'Pipe was observed to be sloping upward', 'sloping down', 'Pipe was observed to be sloping downward', 'other utilities', 'Excavation contained other utilities', 'groundwater', 'Groundwater was present in the excavation', 'clock positions not accessible', 'Various clock positions were not accessible for ultrasonic testing due to limited space', 'limited excavation', 'Excavation was limited', 'hardware good', 'Exposed hardware was observed to be in good condition', 'hardware replaced', 'Corroded hardware was replaced prior to backfill', '');
  const SITE_COND_C = v => SWITCH(v, 'none', 'No other site conditions were noted', 'sloping up', 'Pipe was observed to be sloping upward', 'sloping down', 'Pipe was observed to be sloping downward', 'other utilities', 'Excavation contained other utilities', 'groundwater', 'Groundwater was present in the excavation', 'limited excavation', 'Excavation was limited', 'hardware good', 'Exposed hardware was observed to be in good condition', 'hardware replaced', 'Corroded hardware was replaced prior to backfill', '');
  def('U!B45', () => ustN() === 0 ? '' : isBlankish(raw('U!G44')) ? 'Site conditions were not recorded.' : TEXTJOIN(' ', true, SITE_COND(g('U!G44')), g('U!J44')) + '.');
  def('U!B48', () => ustN() === 0 ? '' : isBlankish(raw('U!G47')) ? 'Reason for assessment was not recorded.' :
    txt(SWITCH(g('U!G47'), 'planned (risk-based)', 'Condition assessment site selection was based on segmental risk, soil corrosivity, previous condition data, records review, hydraulic profile and accessibility', 'valve replacement', 'Condition assessment data was opportunistically obtained during a valve replacement', 'pipe repair', 'Condition assessment data was opportunistically obtained during a pipe repair', 'emergency repair', 'Condition assessment data was opportunistically obtained during an emergency repair', 'other construction', 'Condition assessment data was opportunistically obtained during other construction work', '')) + (isBlankish(raw('U!J47')) ? '' : ' (' + txt(g('U!J47')) + ')') + '.');
  def('U!B50', () => ustN() === 0 ? '' : isBlankish(raw('U!G49')) ? 'Length of pipe exposed was not recorded.' :
    TEXTJOIN(' ', true, ustN(), 'USTs were performed', TRIM(g('E!D18')) === '' ? '' : 'by ' + TRIM(g('E!D18')) + ' personnel', 'on', g('U!G49'), 'ft. of exposed', txt(g('E!D11')) + '-inch', matWord(), 'pipe') + '.');
  def('U!B52', () => ustN() === 0 ? '' : isBlankish(raw('U!G51')) ? 'Gauge calibration was not recorded.' :
    TEXTJOIN(' ', true, 'Ultrasonic thickness gauge was calibrated with a sound speed of', TEXT(g('U!B25'), '0.000#') + ' in/µs', SWITCH(g('U!G51'), 'step block', '(checked with a step block)', 'pipe coupon', '(set from a pipe coupon of known thickness)', 'typical value', '(typical value for the pipe material)', '')) + '.');
  const cofWord = x => ge(x, 4.2) ? 'Severe' : ge(x, 3.4) ? 'Major' : ge(x, 2.6) ? 'Significant' : ge(x, 1.8) ? 'Moderate' : 'Low';
  const lofWords = x => ge(x, 5) ? 'within a year' : gt(x, 4) ? 'at least once every 1-5 years' : gt(x, 3) ? 'at least once every 6-15 years' : gt(x, 2) ? 'at least once every 16-50 years' : 'at least once every 51-100+ years';
  def('U!B56', () => ustN() === 0 ? '' : TEXTJOIN(' ', true, 'The CoF score definition', '(' + cofWord(g('M!AX2')) + ')', 'is appropriate for the location within the interceptor system', SWITCH(g('U!G55'), 'critical force main', '(critical force main)', 'limited diversion', 'with respect to diversion capabilities in the event of pipeline failure', '')) + '.');
  def('U!G57', () => ustN() === 0 ? '' : lofWords(g('M!AW2')));
  def('U!B58', () => ustN() === 0 ? '' : TEXTJOIN(' ', true, 'LoF was adjusted for remaining wall thickness data (Event will likely occur', lofWords(g('M!AW2')) + ')') + '.');
  const riskDir = () => lt(g('M!AY2'), g('M!AV2')) ? 'decreased' : gt(g('M!AY2'), g('M!AV2')) ? 'increased' : 'did not change';
  def('U!G59', () => ustN() === 0 ? '' : riskDir() + ' from ' + TEXT(g('M!AV2'), '0.00') + ' to ' + TEXT(g('M!AY2'), '0.00'));
  def('U!B60', () => ustN() === 0 ? '' : TEXTJOIN(' ', true, 'The risk score', riskDir(), 'from', TEXT(g('M!AV2'), '0.00'), 'to', TEXT(g('M!AY2'), '0.00'), 'after the assessment, as the LoF changed from', TEXT(g('M!AT2'), '0.00'), 'to', TEXT(g('M!AW2'), '0.00'), 'based on the measured wall thickness') + '.');
  def('U!B63', () => {
    if (ustN() === 0) return '';
    if (isBlankish(raw('U!G62'))) return 'Condition rating was not recorded.';
    const nom = g('E!B13'), mn = MIN(rng('U!B27:L34')), d5 = g('E!D5');
    const yrs = num(YEAR(g('E!B5'))) - (lt(d5, 3000) ? num(d5) : YEAR(d5));
    const loss = num(nom) - mn, sev = ge(mn, nom) ? 'negligible' : (loss / num(nom) < 0.1 ? 'minor' : loss / num(nom) < 0.25 ? 'moderate' : 'moderate to severe');
    return TEXTJOIN(' ', true, 'The inspected pipe segment is in', g('U!G62'), 'condition based on visual observations and ultrasonic thickness testing.', 'The internal wall loss experienced over the', yrs, 'years of service is', sev,
      '(' + TEXT(Math.max(0, loss), '0.000') + '”)', 'accounting for', TEXT(Math.max(0, loss) / num(nom), '0.00%'), 'wall loss when compared to the nominal pipe wall thickness of', TEXT(nom, '0.00#') + '”') + '.' +
      (N(g('U!K25')) > 0 ? ' ' + TEXTJOIN(' ', true, 'The pipe exterior was observed to have', eq(TRIM(g('U!E25')), 'None') ? '' : LOWER(TRIM(g('U!E25'))), 'pitting with a maximum observed pit depth of', TEXT(g('U!K25'), '0.0##') + '”', 'providing for', TEXT(N(g('U!K25')) / num(nom), '0.00%'), 'wall loss') + '.' : '');
  });
  const rulTxt = () => { const r = g('R!R4'); return ge(r, 50) ? '50+' : ge(r, 5) ? (Math.floor(num(r) / 5) * 5) + '+' : TEXT(r, '0.0'); };
  def('U!G64', () => ustN() === 0 ? '' : rulTxt() + ' years');
  def('U!B65', () => ustN() === 0 ? '' : TEXTJOIN(' ', true, 'Based on the annual wall loss rate from internal and external corrosion', '(' + TEXT(g('R!P4'), '0.0000') + ' in./yr.),', 'the pipe segment is anticipated to have', rulTxt(), 'years of remaining useful life (RUL).', lt(g('R!R4'), 10) ? 'Replacement planning (CIP development within the next 5-10 years) should be considered at this time.' : ''));
  const follow = () => ge(g('R!R4'), 5) ? 'not required at this time' : 'recommended within ' + TEXT(g('R!R4'), '0.0') + ' years';
  def('U!G66', () => ustN() === 0 ? '' : follow());
  def('U!B67', () => ustN() === 0 ? '' : TEXTJOIN(' ', true, 'Follow-up condition assessment is', follow()) + '.');

  /* ===== COUP_FORM_1 ===== */
  def('C!A4', pass('E!B5')); def('C!C4', pass('E!D7')); def('C!E4', pass('E!B8')); def('C!A6', pass('E!D11'));
  def('C!C6', pass('E!B11')); def('C!A8', pass('E!B12')); def('C!C8', pass('E!B13'));
  def('C!A18', () => (isBlankish(raw('C!A4')) || isBlankish(raw('C!C4'))) ? '' : TEXT(g('C!A4'), 'yymmdd') + '_' + txt(g('C!C4')) + '_' + (eq(TRIM(g('C!A14')), 'FULL CYLINDER') ? 'FULL' : (isBlankish(raw('C!A44')) ? '' : TEXT(g('C!A44'), 'hhmm'))));
  const cN = () => COUNT(rng('C!C59:C115'));
  const W2 = () => g('L!W2');
  const QMSG = 'Coupon questions are set up for DIP, CAS, AC, PVC, HDPE, RCP, RCPP and PCCP only.';
  const clockTxt = a => { const v = g(a); return ISNUMBER(v) ? TEXT(v, 'h:mm') : TRIM(v); };
  const matName = () => { const b = TRIM(g('E!B11')); return (eq(b, 'PCCP') || eq(b, 'RCPP') || eq(b, 'RCP')) ? b : (eq(g('E!B11'), 'DIP') ? 'ductile iron' : eq(g('E!B11'), 'CAS') ? 'cast iron' : txt(g('E!B11'))) + ' pipe'; };
  def('C!B123', () => SWITCH(W2(), 'IRON', 'What was the overall condition of the pipe exterior?', 'RCP', 'What did the exterior concrete surface look like?', 'PCCP', 'What did sounding the exterior mortar with a peen hammer show?', QMSG));
  def('C!B124', () => cN() === 0 ? '' : SWITCH(W2(),
    'IRON', () => !inList('A', raw('C!D123')) ? 'Exterior condition was not recorded.' : TEXTJOIN(' ', true, 'Pipe exterior was observed to be in', g('C!D123'), 'condition with',
      N(g('M!AA2')) > 0 ? ((r => r >= 0.25 ? 'deep' : r >= 0.15 ? 'medium' : r >= 0.05 ? 'moderate' : 'shallow')(num(g('M!AA2')) / num(g('E!B13')))) + ' pitting (max depth = ' + TEXT(g('M!AA2'), '0.0##') + '”)' : 'no evidence of exterior corrosion') + '.',
    'RCP', () => !inList('Y', raw('C!D123')) ? 'Exterior surface condition was not recorded.' : (eq(g('C!D123'), 'no anomalies') ? 'Pipe exterior concrete surface was observed to be in good condition with no significant anomalies' :
      'Pipe exterior was observed to have ' + txt(SWITCH(g('C!D123'), 'bug holes / scars', 'bug holes and scars on the concrete surface', 'spalling / exposed aggregate', 'areas of spalling and exposed aggregate', 'cracking', 'cracking on the concrete surface', ''))) +
      (N(g('C!C77')) > 0 ? '; the worst external reading was' + (isBlankish(raw('C!C74')) ? '' : ' at the ' + clockTxt('C!C74') + ' position') + ' (remaining wall = ' + TEXT(g('C!C77'), '0.000') + '”)' : '') + '.',
    'PCCP', () => !inList('K', raw('C!D123')) ? 'Sounding results were not recorded.' : (eq(g('C!D123'), 'no anomalies') ? 'Visual inspection of the pipe section did not indicate any significant anomalies with the exterior cement mortar when sounded with a peen hammer.' :
      'Sounding the exterior cement mortar with a peen hammer indicated ' + txt(SWITCH(g('C!D123'), 'hollow / delaminated', 'hollow (delaminated) areas', 'cracking', 'cracking', 'spalling / exposed aggregate', 'spalling and exposed aggregate', '')) + '.'), ''));
  def('C!B125', () => SWITCH(W2(), 'IRON', 'What did the coupon interior look like?', 'RCP', 'What did the coupon interior look like?', 'PCCP', 'Were there any depressions or scars in the exterior mortar?', QMSG));
  def('C!B126', () => cN() === 0 ? '' : SWITCH(W2(),
    'IRON', () => !inList('L', raw('C!D125')) ? 'Coupon interior condition was not recorded.' : 'The coupon interior showed ' + txt(SWITCH(g('C!D125'), 'no anomalies', 'no significant anomalies', 'mortar lining deteriorated', 'deteriorated cement mortar lining', 'tuberculation', 'internal tuberculation', 'graphitic corrosion', 'graphitic corrosion', '')) +
      (N(g('C!C62')) > 0 ? '; the worst internal reading was' + (isBlankish(raw('C!C61')) ? '' : ' at the ' + clockTxt('C!C61') + ' position') + ' (remaining wall = ' + TEXT(g('C!C62'), '0.000') + '”)' : '') + '.',
    'RCP', () => !inList('Z', raw('C!D125')) ? 'Coupon interior condition was not recorded.' : 'The coupon interior showed ' + txt(SWITCH(g('C!D125'), 'no anomalies', 'no signs of internal corrosion', 'exposed aggregate', 'internal corrosion (exposed aggregate)', 'softened concrete / wall loss', 'internal corrosion (softened concrete and wall loss)', 'reinforcement exposed', 'internal corrosion with exposed reinforcement', '')) +
      (N(g('C!C81')) > 0 ? '; the worst internal reading was' + (isBlankish(raw('C!C78')) ? '' : ' at the ' + clockTxt('C!C78') + ' position') + ' (remaining wall = ' + TEXT(g('C!C81'), '0.000') + '”)' : '') + '.',
    'PCCP', () => !inList('M', raw('C!D125')) ? 'Exterior mortar defects were not recorded.' : (eq(g('C!D125'), 'none') ? 'No depressions or scars were observed in the exterior mortar coating.' :
      txt(SWITCH(g('C!D125'), 'depression', 'A depression in the exterior mortar coating was observed', 'bug holes / scars', 'Scars in the exterior mortar coating were observed', 'spalling / aggregate', 'Spalling with exposed aggregate in the exterior mortar coating was observed', '')) + (isBlankish(raw('C!C100')) ? '' : ' at the ' + clockTxt('C!C100') + ' position') + '.'), ''));
  def('C!B127', () => SWITCH(W2(), 'IRON', 'What condition was the exterior coating or polywrap in?', 'RCP', 'What condition was the pipe joint (diaper) in?', 'PCCP', 'Was the exterior mortar soft? How deep, and where?', QMSG));
  const JOINT = (v, mat) => 'The ' + mat + ' joint (diaper) appeared to be ' + txt(SWITCH(v, 'good (diaper intact)', 'in good condition (diaper intact)', 'fair (straps / band exposed)', 'in fair condition (straps / band exposed)', 'degraded, voids filled', 'degraded (voids); the voids were filled with mortar prior to backfill', 'degraded, voids open', 'degraded (voids)', '')) + '.';
  def('C!B128', () => cN() === 0 ? '' : SWITCH(W2(),
    'IRON', () => !inList('O', raw('C!D127')) ? 'Exterior coating condition was not recorded.' : SWITCH(g('C!D127'), 'coating intact', 'Pipe exterior coating appeared to be intact.', 'coating cracked / webbed', 'Pipe exterior coating appeared to be cracked or webbed.', 'minor corrosion / staining', 'Pipe exterior was observed to have minor surface corrosion/staining.', 'polywrap effective', 'The polyethylene encasement appears to be an effective barrier based on the pipe exterior condition.', 'polywrap partially effective', 'The polyethylene encasement appears to be a partially effective barrier based on the pipe exterior condition.', 'polywrap ineffective', 'The polyethylene encasement appears to be an ineffective barrier (torn, brittle or loose) based on the pipe exterior condition.', 'no coating', 'Pipe exterior had no coating.', ''),
    'RCP', () => !inList('S', raw('C!D127')) ? 'Joint condition was not recorded.' : eq(g('C!D127'), 'no joint exposed') ? 'No pipe joint was exposed in the excavation.' : JOINT(g('C!D127'), TRIM(g('E!B11'))),
    'PCCP', () => !inList('P', raw('C!D127')) ? 'Exterior mortar softening was not recorded.' : eq(g('C!D127'), 'none') ? 'The exterior cement mortar showed no signs of softening.' :
      TEXTJOIN(' ', true, 'Exterior cement mortar softening (' + txt(g('C!D127')) + ') was observed', SWITCH(g('C!F127'), 'localized', 'in a localized area', 'below spring line', 'around and below the spring line (3:00 – 9:00)', 'throughout', 'throughout the exposed section', '')) + '.', ''));
  def('C!B129', () => SWITCH(W2(), 'IRON', 'Were there any notable site conditions or hardware? (detail is optional)', 'RCP', 'Were there any notable site conditions or hardware? (detail is optional)', 'PCCP', 'What condition was the pipe joint (diaper) in?', QMSG));
  def('C!B130', () => cN() === 0 ? '' : SWITCH(W2(),
    'IRON', () => !inList('R', raw('C!D129')) ? 'Site conditions were not recorded.' : TEXTJOIN(' ', true, SITE_COND_C(g('C!D129')), g('C!F129')) + '.',
    'RCP', () => !inList('R', raw('C!D129')) ? 'Site conditions were not recorded.' : TEXTJOIN(' ', true, SITE_COND_C(g('C!D129')), g('C!F129')) + '.',
    'PCCP', () => !inList('S', raw('C!D129')) ? 'Joint condition was not recorded.' : eq(g('C!D129'), 'no joint exposed') ? 'No pipe joint was exposed in the excavation.' : JOINT(g('C!D129'), 'PCCP'), ''));
  def('C!D132', () => TRIM(g('C!A10')) === '' ? 'pick Inspection Reason (A10)' : g('C!A10'));
  def('C!B133', () => cN() === 0 ? '' : TRIM(g('C!A10')) === '' ? 'Reason for coupon collection was not recorded.' :
    TEXTJOIN(' ', true, 'Condition assessment data was opportunistically obtained during', SWITCH(TRIM(g('C!A10')), 'Pipe Rehab', 'pipe rehabilitation work', 'Emergency Repair', 'an emergency repair', 'Abandonment', 'pipe abandonment work', 'Temporarily Out-of-Service', 'a temporary out-of-service period', () => LOWER(g('C!A10'))), isBlankish(raw('C!F132')) ? '' : '(' + txt(g('C!F132')) + ')') + '.');
  const full = () => eq(TRIM(g('C!A14')), 'FULL CYLINDER');
  def('C!B134', () => full() ? 'How much pipe was removed, and what replaced it?' : 'How was the coupon tapped, and how was the saddle protected?');
  const minAC = () => MIN(rng('M!AC2:AC5'));
  const posMin = () => { const arr = rng('M!AC2:AC5'), m = minAC(); const i = arr.findIndex(v => !isErr(v) && eq(v, m)); return i < 0 ? err('#N/A') : i; };
  const tapPos = () => isBlankish(raw('M!AB5')) ? IFERROR(() => g('M!AB' + (2 + posMin())), '') : g('M!AB5');
  def('C!B135', () => {
    if (cN() === 0) return '';
    const D11 = txt(g('E!D11'));
    if (full()) {
      if (isBlankish(raw('C!D134'))) return 'Pipe removal was not recorded.';
      const d = TRIM(g('C!D134'));
      return TEXTJOIN(' ', true, (d === '8' || d === '11' || d === '18') ? 'An' : 'A', g('C!D134'), 'ft. section of', D11 + '-inch', matName(), 'was removed (full circumferential sample)',
        isBlankish(raw('C!F134')) ? '' : 'and replaced with ' + txt(SWITCH(g('C!F134'), 'Class 52 DIP', 'Class 52 ductile iron pipe', 'Class 350 DIP', 'Class 350 ductile iron pipe', 'valve and fittings', 'a new valve and fittings', 'HDPE', 'HDPE pipe', 'PVC', 'PVC pipe', () => g('C!F134')))) + '.';
    }
    if (!inList('T', raw('C!D134'))) return 'Tap type was not recorded.';
    const p = tapPos();
    return 'A coupon was obtained from the ' + D11 + '-inch' + ' ' + matName() + (isBlankish(p) ? '' : ' at the ' + (ISNUMBER(p) ? TEXT(p, 'h:mm') : TRIM(p)) + ' position') + ' by ' + txt(g('C!D134')) + ' tap' +
      (inList('U', raw('C!F134')) ? ', and the tapping saddle was ' + txt(SWITCH(g('C!F134'), 'concrete + Denso', 'encased in concrete and hardware Denso wrapped', 'Denso only', 'hardware Denso wrapped', 'concrete reaction block', 'encased in concrete (line stop concrete reaction block)', '')) + ' prior to backfill' : '') + '.';
  });
  def('C!B136', () => full() ? 'What condition was the pipe sample in?' : 'What condition was the coupon in?');
  def('C!B137', () => {
    if (cN() === 0) return '';
    const a = !inList('A', raw('C!D136')) ? 'Coupon condition was not recorded.' : 'The ' + (full() ? 'pipe sample' : 'pipe coupon') + ' was observed to be in ' + txt(g('C!D136')) + ' condition' + (eq(g('C!D136'), 'good') ? ' with no significant anomalies' : '') + '.';
    let b;
    if (COUNT(rng('M!AC2:AC5')) === 0) b = 'Coupon wall measurements were not recorded.';
    else {
      const m = minAC(), i = posMin(), pos = g('M!AB' + (2 + i));
      const pick = (...c) => raw(c[i]);
      let extra = '';
      if (eq(W2(), 'RCP')) { const ic = pick('C!C75', 'C!C79', 'C!C83', 'C!C87'), ec = pick('C!C76', 'C!C80', 'C!C84', 'C!C88');
        extra = (ISNUMBER(ic) && ISNUMBER(ec)) ? '; concrete cover over the reinforcement was ' + TEXT(ic, '0.0##') + '” interior and ' + TEXT(ec, '0.0##') + '” exterior' : ''; }
      else if (eq(W2(), 'PCCP')) { const ic = pick('C!C101', 'C!C105', 'C!C109', 'C!C113'), core = pick('C!C103', 'C!C107', 'C!C111', 'C!C115'), mort = pick('C!C102', 'C!C106', 'C!C110', 'C!C114');
        extra = ISNUMBER(ic) ? ': ' + TEXT(ic, '0.0##') + '” interior core (with steel cylinder)' + (ISNUMBER(core) ? ', ' + TEXT(core, '0.0##') + '” exterior core' : '') + (ISNUMBER(mort) ? ' and ' + TEXT(mort, '0.0##') + '” exterior mortar' : '') : ''; }
      b = 'The thinnest wall measured was ' + TEXT(m, '0.000') + '”' + (isBlankish(pos) ? '' : ' at the ' + (ISNUMBER(pos) ? TEXT(pos, 'h:mm') : TRIM(pos)) + ' position') +
        IFERROR(() => ' (' + TEXT(Math.max(0, num(g('E!B13')) - m) / num(g('E!B13')), '0.00%') + ' wall loss)', '') + extra + '.';
    }
    return TEXTJOIN(' ', true, a, b);
  });

  /* ===== MAIN_TABLE (rows 2..9) ===== */
  const isC = () => eq(TRIM(g('E!D12')), 'COUPON');
  const mat = () => TRIM(g('E!B11'));
  const isRCP = () => eq(mat(), 'RCPP') || eq(mat(), 'RCP'), isPCCP = () => eq(mat(), 'PCCP');
  const notes = () => isPCCP() ? 'C!A117' : isRCP() ? 'C!A91' : 'C!A68';
  for (let r = 2; r <= 9; r++) {
    const R = c => 'M!' + c + r, k = r - 2, urow = 27 + k;
    def(R('A'), () => isBlankish(raw('E!B9')) ? '' : txt(g('E!B9')) + '_' + TEXT(g(R('AB')), 'hhmm'));
    def(R('B'), pass('E!D9')); def(R('C'), pass('E!B9')); def(R('D'), pass('E!B5'));
    def(R('E'), () => isC() ? TEXTJOIN(' - ', true, txt(g('E!B6')), eq(TRIM(txt(g('C!A41'))), 'NA') ? '' : txt(g('C!A41'))) : (isBlankish(raw('E!B6')) ? '' : g('E!B6')));
    def(R('F'), pass('E!B7')); def(R('G'), pass('E!D5')); def(R('H'), pass('E!D8')); def(R('I'), pass('E!B8')); def(R('J'), pass('E!D7'));
    def(R('K'), pass('E!B11')); def(R('L'), pass('E!D11')); def(R('M'), pass('E!B12'));
    def(R('N'), () => TRIM(g('E!D12')) === '' ? '' : TRIM(g('E!D12')));
    def(R('O'), () => IFERROR(() => ISNUMBER(g('E!B13')) ? g('E!B13') : '', ''));
    def(R('P'), () => isC() ? TEXTJOIN(' - ', true, txt(g('E!A15')), eq(TRIM(txt(g(notes()))), 'NA') ? '' : txt(g(notes()))) : (isBlankish(raw('E!A15')) ? '' : g('E!A15')));
    def(R('Q'), pass('E!B18')); def(R('R'), pass('E!D18'));
    def(R('S'), () => { const v = g('E!D13'); return blank(v) ? 0 : v; });
    const ustOnly = (a, dash) => () => isC() ? '' : (dash ? ((isBlankish(raw(a)) || eq(g(a), '--')) ? '' : g(a)) : (isBlankish(raw(a)) ? '' : g(a)));
    def(R('T'), ustOnly('U!F6', true)); def(R('U'), ustOnly('U!G6', true)); def(R('V'), ustOnly('U!B12')); def(R('W'), ustOnly('U!F12'));
    def(R('X'), ustOnly('U!B25')); def(R('Y'), ustOnly('U!E25')); def(R('Z'), ustOnly('U!H25'));
    def(R('AA'), () => {
      if (!isC()) return isBlankish(raw('U!K25')) ? '' : g('U!K25');
      if (r !== 2) return '';
      const nom = g('E!B13'); if (!ISNUMBER(nom)) return '';
      if (ISNUMBER(g('M!AC2'))) {
        if (isRCP()) return (ISNUMBER(g('C!C75')) && ISNUMBER(g('C!C76'))) ? Math.max(0, (nom - g('M!AC2') + g('C!C75') - g('C!C76')) / 2) : '';
        if (isPCCP()) {
          if (COUNT(raw('C!C101'), raw('C!C105'), raw('C!C109')) === 0) return '';
          const mx = MAX(raw('C!C101'), raw('C!C105'), raw('C!C109'));
          if (eq(raw('C!C109'), mx)) return ISNUMBER(g('C!C110')) ? Math.max(0, nom - num(g('C!C109')) - g('C!C110') - N(g('C!C111'))) : '';
          if (eq(raw('C!C105'), mx)) return ISNUMBER(g('C!C106')) ? Math.max(0, nom - num(g('C!C105')) - g('C!C106') - N(g('C!C107'))) : '';
          return ISNUMBER(g('C!C102')) ? Math.max(0, nom - num(g('C!C101')) - g('C!C102') - N(g('C!C103'))) : '';
        }
        return Math.max(0, nom - g('M!AC2'));
      }
      if (ISNUMBER(g('M!AC5'))) {
        if (isRCP()) return (ISNUMBER(g('C!C87')) && ISNUMBER(g('C!C88'))) ? Math.max(0, (nom - g('M!AC5') + g('C!C87') - g('C!C88')) / 2) : '';
        if (isPCCP()) return (ISNUMBER(g('C!C113')) && ISNUMBER(g('C!C114'))) ? Math.max(0, nom - g('C!C113') - g('C!C114') - N(g('C!C115'))) : '';
        return Math.max(0, nom - g('M!AC5'));
      }
      return '';
    });
    def(R('AB'), () => {
      if (!isC()) return IFERROR(() => TIMEVALUE(TRIM(CLOCKS[k].slice(0, (CLOCKS[k] + '(').indexOf('(')))), '');
      if (r >= 6) return '';
      return IFERROR(() => { const a = isPCCP() ? ['C!C100', 'C!C104', 'C!C108', 'C!C112'][k] : isRCP() ? ['C!C74', 'C!C78', 'C!C82', 'C!C86'][k] : ['C!C59', 'C!C61', 'C!C63', 'C!C65'][k]; return isBlankish(raw(a)) ? '' : g(a); }, '');
    });
    def(R('AC'), () => {
      if (!isC()) return isBlankish(raw('U!B' + urow)) ? '' : g('U!B' + urow);
      if (r >= 6) return '';
      return IFERROR(() => {
        if (isPCCP()) { const s = 101 + 4 * k, a = rng(`C!C${s}:C${s + 2}`); return COUNT(a) === 0 ? '' : SUM(a); }
        const a = isRCP() ? ['C!C77', 'C!C81', 'C!C85', 'C!C89'][k] : ['C!C60', 'C!C62', 'C!C64', 'C!C66'][k];
        return isBlankish(raw(a)) ? '' : g(a);
      }, '');
    });
    'BCDEFGHIJKL'.split('').forEach((uc, j) => { if (j === 0) return; const mc = COLS(CI('AC') + j); def(R(mc), () => isC() ? '' : (isBlankish(raw('U!' + uc + urow)) ? '' : g('U!' + uc + urow))); });
    const ur = rng(`U!B${urow}:L${urow}`);
    def(R('AN'), () => isC() ? '' : COUNT(ur) > 0 ? MAX(ur) : '');
    def(R('AO'), () => isC() ? '' : COUNT(ur) > 0 ? AVERAGE(ur) : '');
    def(R('AP'), () => isC() ? '' : COUNT(ur) > 0 ? MIN(ur) : '');
    def(R('AQ'), () => isC() ? '' : (TRIM(txt(g('U!M' + urow))) === '' ? '' : TRIM(txt(g('U!M' + urow)))));
    def(R('AR'), () => isC() ? '' : (ISNUMBER(g('U!N' + urow)) ? g('U!N' + urow) : ''));
    def(R('AS'), () => IFERROR(() => isBlankish(raw('E!B5')) ? '' : YEAR(g('E!B5')), ''));
    [['AT', 'X4'], ['AU', 'Y4'], ['AV', 'Z4'], ['AW', 'AA4'], ['AX', 'AB4'], ['AY', 'AC4']].forEach(([c, s]) => def(R(c), () => { const v = g('R!' + s); return blank(v) ? 0 : v; }));
    def(R('AZ'), () => { const v = g('E!D6'); return blank(v) ? 0 : v; });
    def(R('BA'), () => isC() ? ((isBlankish(raw('C!C10')) || eq(g('C!C10'), '--')) ? '' : g('C!C10')) : ((isBlankish(raw('U!B16')) || eq(g('U!B16'), '--')) ? '' : g('U!B16')));
    const lab = (arr) => arr[k] === undefined ? null : arr[k];
    const BC = lab(['Observation No. 1 – ', 'Observation No. 2 – ', 'Observation No. 3 – ', 'Observation No. 4 – ']);
    const BF = lab(['UST Data Points collected', 'UST Data Points Not Collected', 'UST Exceeds Nominal', '< 10% wall reduction', '> 10% < 20% Wall Reduction', '> 20% < 30% Wall Reduction', '> 30% Wall Reduction ']);
    const BI = lab(['Note 1.', 'Note 2.', 'Note 3.']), BO = lab(['Condition Summary: ', ' Replacement Planning:', 'Follow-up Assessment: ']);
    def(R('BB'), () => txt(g(R('B'))) + '_' + (BC || ''));
    def(R('BE'), () => txt(g(R('B'))) + '_' + (BF || ''));
    def(R('BH'), () => txt(g(R('B'))) + '_' + (BI || ''));
    def(R('BK'), () => txt(g(R('B'))) + '_' + (BI || ''));
    def(R('BN'), () => txt(g(R('B'))) + '_' + (BO || ''));
    const pick = (cc, uc) => () => { if (cc === null) return null; const a = isC() ? cc : uc; return isBlankish(raw(a)) ? '' : g(a); };
    if (BC) def(R('BD'), pick(['C!B124', 'C!B126', 'C!B128', 'C!B130'][k], ['U!B39', 'U!B41', 'U!B43', 'U!B45'][k]));
    if (BF) def(R('BG'), () => g('R!AJ' + (50 + k)));
    if (BI) { def(R('BJ'), pick(['C!B133', 'C!B135', 'C!B137'][k], ['U!B48', 'U!B50', 'U!B52'][k])); def(R('BM'), pick(['C!B141', 'C!B143', 'C!B145'][k], ['U!B56', 'U!B58', 'U!B60'][k])); }
    if (BO) def(R('BP'), pick(['C!B147', 'C!B148', 'C!B149'][k], ['U!B63', 'U!B65', 'U!B67'][k]));
  }

  /* ===== Rev LOF Calcs ===== */
  def('R!F4', () => g('M!C2'));
  def('R!C4', () => g('M!B2')); def('R!D4', () => g('M!D2')); def('R!E4', () => g('M!AZ2')); def('R!G4', () => g('M!G2')); def('R!H4', () => g('M!O2'));
  def('R!I4', () => { const o = I['R!I4o']; return (typeof o === 'number' && o > 0) ? o : XLOOK(g('M!L4'), EXT6); }); // optional per-test override (e.g. 2.5 ft depth table)
  const CAP = () => Number(I['R!RCAP']) === 50 ? 50 : 75; // M_RUL cap: 75 (current workbook) or 50 (older reports)
  def('R!J4', () => XLOOK(g('M!L4'), INTP));
  def('R!L6', () => N(g('M!AA2')) > 0 ? num(g('R!H4')) - num(g('M!AA2')) : '--');
  def('R!J6', () => { const a = rng('M!AP2:AP9'), l6 = raw('R!L6'); return COUNT(a, l6) > 0 ? MIN(a, isErr(l6) ? l6 : (ISNUMBER(l6) ? l6 : null)) : '--'; });
  def('R!K4', () => { let v; try { v = 1 - num(g('R!J6')) / num(g('R!H4')); if (!isFinite(v)) throw new XErr('#DIV/0!'); } catch (e) { if (isErr(e)) return '--'; throw e; } return v; });
  def('R!M4', () => g('R!J6'));
  def('R!L4', () => num(g('R!H4')) - num(g('R!M4')));
  def('R!N4', () => (num(g('R!D4')) - num(g('R!G4'))) / 365);
  def('R!O4', () => { const n = num(g('R!N4')); return n === 0 ? err('#DIV/0!') : num(g('R!L4')) / n; });
  def('R!P4', () => num(g('R!O4')) <= 0 ? 0.0001 : g('R!O4'));
  def('R!Q4', () => (num(g('R!M4')) - num(g('R!I4'))) / num(g('R!P4')));
  def('R!R4', () => { const q = num(g('R!Q4')), c = CAP(); return q >= c ? c : q <= 0 ? 0 : q; });
  def('R!S4', () => { const q = num(g('R!Q4')), d = num(g('R!D4')); return q < 75 ? d + q * 365 : d + 75 * 365; });
  def('R!T4', () => {
    const Q = num(g('R!Q4')), Rr = num(g('R!R4')), { S, T, U } = LOF_BANDS;
    if (Q <= T[0]) return 5;
    if (Rr > T[0] && Rr <= U[0]) return 5;
    if (Rr > T[1] && Rr <= U[1]) return S[0] - ((Rr - T[1]) / (U[2] - T[1]));   // as in Excel: (U14-T13)
    if (Rr > T[2] && Rr <= U[2]) return S[1] - ((Rr - T[2]) / (U[2] - T[2]));
    if (Rr > T[3] && Rr <= U[3]) return S[2] - ((Rr - T[3]) / (U[3] - T[3]));
    if (Rr > T[4] && Rr <= U[4]) return S[3] - ((Rr - T[4]) / (U[4] - T[4]));
    if (Rr >= U[4]) return S[4];
    return err('#N/A');
  });
  def('R!Z4', () => num(g('R!X4')) * num(g('R!Y4')));
  def('R!AA4', () => g('R!T4'));
  def('R!AB4', () => { const v = g('R!Y4'); return blank(v) ? 0 : v; });
  def('R!AC4', () => num(g('R!AA4')) * num(g('R!AB4')));
  def('R!X4', () => blank(I['R!X4']) ? null : I['R!X4']);
  def('R!Y4', () => blank(I['R!Y4']) ? null : I['R!Y4']);
  def('R!Z46', () => { const v = g('M!O2'); return blank(v) ? 0 : v; });
  def('R!Y59', () => g('R!L6'));
  def('R!Z59', () => ISNUMBER(g('R!Y59')) ? g('R!Y59') / num(g('R!Z46')) : '--');
  def('R!AA59', () => ISNUMBER(g('R!Z59')) ? (g('R!Z59') > 1 ? '--' : (num(g('R!Z46')) - g('R!Y59')) / num(g('R!Z46'))) : '--');
  // UST location tables: 9 blocks (Loc 1..9), clock rows 0..7
  const blocks = [['Y', 62, 'AC'], ['AE', 62, 'AD'], ['AK', 62, 'AE'], ['Y', 74, 'AF'], ['AE', 74, 'AG'], ['AK', 74, 'AH'], ['Y', 86, 'AI'], ['AE', 86, 'AJ'], ['AK', 86, 'AK']];
  const ge100 = { 'AK62': [65, 66, 67, 68, 69] };
  blocks.forEach(([tc, top, mc]) => {
    const pc = COLS(CI(tc) + 1), lc = COLS(CI(tc) + 2);
    for (let i = 0; i < 8; i++) {
      const rr = top + i;
      def('R!' + tc + rr, () => { const v = g('M!' + mc + (2 + i)); return blank(v) ? 0 : v; });
      if (top === 86 && tc === 'AK') {
        def('R!' + pc + rr, () => ISNUMBER(g('R!' + tc + rr)) ? g('R!' + tc + rr) / num(g('R!Z46')) : '--');
        def('R!' + lc + rr, () => ISNUMBER(g('R!' + pc + rr)) ? (g('R!' + pc + rr) > 1 ? '--' : (num(g('R!Z46')) - g('R!' + tc + rr)) / num(g('R!Z46'))) : '--');
      } else {
        const useGe = (ge100[tc + top] || []).includes(rr);
        def('R!' + pc + rr, () => { const z = num(g('R!Z46')); if (z === 0) err('#DIV/0!'); return num(g('R!' + tc + rr)) / z; });
        def('R!' + lc + rr, () => { const p = num(g('R!' + pc + rr)); return (useGe ? p >= 1 : p > 1) ? '--' : (num(g('R!Z46')) - num(g('R!' + tc + rr))) / num(g('R!Z46')); });
      }
    }
  });
  const bcols = ['AA', 'AB', 'AC', 'AD', 'AE', 'AF', 'AG', 'AH', 'AI'];
  blocks.forEach(([tc, top], b) => {
    const t = rng(`R!${tc}${top}:${tc}${top + 7}`), lcol = COLS(CI(tc) + 2), l = () => rng(`R!${lcol}${top}:${lcol}${top + 7}`), oc = bcols[b];
    def(`R!${oc}50`, () => COUNT(t));
    def(`R!${oc}51`, () => COUNTIF(t, '--'));
    def(`R!${oc}52`, () => COUNTIF(t, '>' + txt(g('R!Z46'))));
    def(`R!${oc}53`, () => COUNTIF(l(), '<10%'));
    def(`R!${oc}54`, () => COUNTIF(l(), '<20%') - g(`R!${oc}53`));
    def(`R!${oc}55`, () => COUNTIF(l(), '<30%') - g(`R!${oc}54`) - g(`R!${oc}53`));
    def(`R!${oc}56`, () => COUNTIF(l(), '>=30%'));
  });
  for (let r = 50; r <= 56; r++) def('R!AJ' + r, () => SUM(rng(`R!AA${r}:AI${r}`)));
  const allT = () => [...blocks.flatMap(([tc, top]) => rng(`R!${tc}${top}:${tc}${top + 7}`)), (v => ISNUMBER(v) ? v : null)(raw('R!Y59'))];
  def('R!AC46', () => MIN(allT())); def('R!AC47', () => AVERAGE(allT())); def('R!AC48', () => MAX(allT()));

  /* ===== REPORT ===== */
  const MT = c => g('M!' + c + '2');
  def('P!L6', () => g('M!C2'));
  def('P!E3', () => txt(g('P!G6')) + '  CONDITION ASSESSMENT         SUMMARY TECH MEMO');
  [['B6', 'D'], ['G6', 'I'], ['B7', 'F'], ['G7', 'B'], ['L7', 'R'], ['B8', 'E'], ['G8', 'AZ'], ['L8', 'Q'], ['C9', 'K'], ['H9', 'O'], ['L9', 'S'], ['B10', 'G'], ['D11', 'N'], ['C12', 'AS'], ['F12', 'AA'], ['B13', 'P'], ['F66', 'AV'], ['I66', 'AU'], ['L66', 'AT'], ['F68', 'AY'], ['I68', 'AX'], ['L68', 'AW']]
    .forEach(([a, c]) => def('P!' + a, () => MT(c)));
  def('P!B9', () => txt(MT('L')) + '-Inch');
  def('P!D9', () => txt(MT('M')) === '' ? '' : txt(MT('M')) + '-Specs.');
  def('P!C10', () => IFERROR(() => '(' + DATEDIF_Y(MT('G'), MT('D')) + ' years old)', ''));
  const coup = () => eq(TRIM(MT('N')), 'COUPON');
  def('P!H10', () => (coup() || txt(MT('W')) === '') ? 'Not specified' : MT('W'));
  def('P!L10', () => (coup() || txt(MT('V')) === '') ? 'Not specified' : MT('V'));
  def('P!H12', () => coup() ? 'NA' : MT('Y'));
  def('P!J12', () => coup() ? 'NA' : MT('Z'));
  const dipcas = () => eq(TRIM(g('P!C9')), 'DIP') || eq(TRIM(g('P!C9')), 'CAS');
  def('P!L12', () => (dipcas() && eq(TRIM(g('P!D11')), 'UST')) ? MT('X') : 'NA');
  def('P!H13', () => eq(MT('BA'), 'YES') ? 'Soil analysis was performed prior to condition assessment.' : eq(MT('BA'), 'NO') ? 'Soil analysis was not performed prior to condition assessment.' : 'NA');
  ['C19', 'C20', 'C21', 'C22'].forEach((a, i) => def('P!' + a, () => IFERROR(() => txt(g('M!BD' + (2 + i))), '')));
  def('P!D23', () => dipcas() ? 'Sound Speed: ' + txt(g('P!L12')) + ' (typical sound speed for ' + txt(g('P!C9')) + ' – coupon not available prior to USTs)' : 'Sound Speed: NA (USTs only apply to ductile iron and cast iron pipe)');
  const ustRep = () => dipcas() && eq(TRIM(g('P!D11')), 'UST');
  def('P!B24', () => ustRep() ? g('M!BG2') : 'NA');
  def('P!B25', () => (ustRep() && ISNUMBER(g('M!O2'))) ? COUNTIF(rng('M!AC2:AK9'), '=' + txt(g('M!O2'))) : 'NA');
  [['B26', 4], ['B27', 5], ['B28', 6], ['B29', 7], ['B30', 8]].forEach(([a, r]) => def('P!' + a, () => ustRep() ? g('M!BG' + r) : 'NA'));
  def('P!C24', () => 'USTs were performed on the exposed section of ' + txt(MT('L')) + '-Inch ' + txt(MT('K')) + (txt(MT('M')) === '' ? '.' : ' ' + txt(MT('M')) + '-Specs.'));
  def('P!C25', () => "USTs were found to meet nominal wall thickness (meeting " + txt(g('P!H9')) + "'').");
  def('P!C26', () => "USTs were found to exceed nominal wall thickness (exceeding " + txt(g('P!H9')) + "'').");
  def('P!C36', () => txt(MT('T')) === '' ? 'UST Direction: NA' : 'UST Direction: ' + txt(MT('T')) + ' to ' + txt(MT('U')));
  def('P!D34', () => ({ N: '⬆', NE: '⬈', E: '➡', SE: '⬊', S: '⬇', SW: '⬋', W: '⬅', NW: '⬉' })[String(txt(MT('U'))).toUpperCase()] || '');
  const RCLK = [0.5, 1.5 / 24, 3 / 24, 4.5 / 24, 6 / 24, 7.5 / 24, 9 / 24, 10.5 / 24];
  for (let i = 0; i < 8; i++) for (let j = 0; j < 11; j++) {
    const a = 'P!' + COLS(1 + j) + (53 + i);
    def(a, () => {
      const id = txt(g('P!L6')) + '_' + TEXT(RCLK[i], 'hhmm');
      if (eq(TRIM(g('M!N2')), 'COUPON')) return IFERROR(() => { const hits = []; for (let r = 2; r <= 9; r++) { const v = raw('M!AC' + r); if (eq(raw('M!A' + r), id) && ISNUMBER(v)) hits.push(v); } return j < hits.length ? hits[j] : err('#NUM!'); }, '');
      return IFERROR(() => { let row = -1; for (let r = 2; r <= 9; r++) if (eq(raw('M!A' + r), id)) { row = r; break; } if (row < 0) err('#N/A'); const v = g('M!' + COLS(CI('AC') + j) + row); return ISNUMBER(v) ? v : ''; }, '');
    });
  }
  ['B62', 'B63', 'B64'].forEach((a, i) => def('P!' + a, () => IFERROR(() => txt(g('M!BJ' + (2 + i))), '')));
  ['B78', 'B79', 'B80'].forEach((a, i) => def('P!' + a, () => IFERROR(() => txt(g('M!BM' + (2 + i))), '')));
  ['C83', 'C85', 'C87'].forEach((a, i) => def('P!' + a, () => IFERROR(() => txt(g('M!BP' + (2 + i))), '')));
  const arrow = (a, b) => IFERROR(() => ROUND(g(a), 2) < ROUND(g(b), 2) ? '(↓)' : ROUND(g(a), 2) > ROUND(g(b), 2) ? '(↑)' : '(–)', '');
  def('P!G68', () => arrow('M!AY2', 'M!AV2'));
  def('P!M68', () => arrow('M!AW2', 'M!AT2'));

  return { get: a => raw(a), text: a => { const v = raw(a); return isErr(v) ? v.code : txt(v); }, isErr: a => isErr(raw(a)) };
}

const api = { compute, setData, LISTS, CLOCKS, toSerial, ymd, TEXT, isErr, XErr, txt: v => isErr(v) ? v.code : txt(v), EXT6 };
if (typeof module !== 'undefined' && module.exports) module.exports = api; else G.InspCalc = api;
})(typeof window !== 'undefined' ? window : globalThis);
