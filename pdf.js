/* PDFs and Excel export for the inspection forms page. Layouts follow the
   REPORT, UST_HANDWRITTEN and COUP_HANDWRITTEN sheets of INSPECTION_FORMS_DEMO.xlsm. */
(function (G) {
'use strict';
const NAVY = [43, 49, 146], BAR = [31, 78, 121], INK = [20, 22, 40], GREY = [120, 124, 140], LINE = [90, 90, 90], LIGHT = [234, 238, 250];

function kit(doc, PW, PH, M) {
  const k = {
    y: M, M, PW, PH, W: PW - 2 * M, BOT: PH - M - 14,
    font(s, b, c) { doc.setFont('helvetica', b === 'i' ? 'italic' : b === 'bi' ? 'bolditalic' : b ? 'bold' : 'normal'); doc.setFontSize(s); doc.setTextColor(...(c || INK)); },
    page() { doc.addPage(); k.y = M; },
    need(h) { if (k.y + h > k.BOT) k.page(); },
    lines(t, w, s) { k.font(s); return doc.splitTextToSize(String(t ?? ''), w); },
    box(x, y, w, h, fill) { doc.setDrawColor(...LINE); doc.setLineWidth(.6); if (fill) { doc.setFillColor(...fill); doc.rect(x, y, w, h, 'FD'); } else doc.rect(x, y, w, h); },
    bar(t, h = 16) { k.need(h + 10); doc.setFillColor(...BAR); doc.rect(M, k.y, k.W, h, 'F'); k.font(10.5, true, [255, 255, 255]); doc.text(t, M + 6, k.y + h / 2 + 3.6); k.y += h + 5; },
    fit(t, w) { t = String(t ?? ''); if (doc.getTextWidth(t) <= w) return t; while (t && doc.getTextWidth(t + '…') > w) t = t.slice(0, -1); return t + '…'; }
  };
  return k;
}
function footer(doc, k, label) {
  const n = doc.getNumberOfPages();
  for (let p = 1; p <= n; p++) { doc.setPage(p); k.font(7.5, false, GREY); doc.text(label, k.M, k.PH - k.M + 4); doc.text('Page ' + p + ' of ' + n, k.PW - k.M, k.PH - k.M + 4, { align: 'right' }); }
}
const txt = (W, C, a) => { const v = W.get(a); return C.isErr(v) ? v.code : C.txt(v); };
const numf = (W, C, a, f) => { const v = W.get(a); if (C.isErr(v)) return v.code; if (typeof v !== 'number') return C.txt(v); if (f === 'pct') return (+(v * 100).toFixed(2)) + '%'; if (f === 'n2') return v.toFixed(2); if (f === 'date') { const [y, m, d] = C.ymd(v); return m + '/' + d + '/' + y; } return String(+v.toFixed(4)); };
function arrow(doc, x, y, dir) { // small up/down triangle
  doc.setFillColor(...(dir === '(↓)' ? [18, 122, 66] : dir === '(↑)' ? [179, 38, 30] : GREY));
  if (dir === '(↓)') doc.triangle(x, y - 6, x + 7, y - 6, x + 3.5, y, 'F');
  else if (dir === '(↑)') doc.triangle(x, y, x + 7, y, x + 3.5, y - 6, 'F');
  else doc.rect(x, y - 4, 7, 1.6, 'F');
}

/* ===================== TECH MEMO (REPORT sheet) ===================== */
function memo(jsPDF, W, C, imgs, photos) {
  const doc = new jsPDF({ unit: 'pt', format: 'letter' });
  const k = kit(doc, 612, 792, 36), M = k.M, T = a => txt(W, C, a), Nf = (a, f) => numf(W, C, a, f);
  const coupon = /coupon/i.test(T('M!N2'));
  // logo + title
  const lh = 42; doc.addImage(imgs.logo, 'PNG', k.PW / 2 - lh * 354 / 91 / 2, k.y, lh * 354 / 91, lh); k.y += lh + 10;
  k.box(M, k.y, 150, 40); k.font(7.5, true); doc.text('GPS Data:  (GCS_WGS_1984)', M + 4, k.y + 10);
  k.font(8); doc.text('N:  ' + (coupon ? T('C!B38') : ''), M + 4, k.y + 22); doc.text('E:  ' + (coupon ? T('C!B37') : ''), M + 4, k.y + 34);
  k.font(13, true, NAVY); doc.text(T('P!G6') + '  CONDITION ASSESSMENT', M + 150 + (k.W - 150) / 2, k.y + 16, { align: 'center' });
  doc.text('SUMMARY TECH MEMO', M + 150 + (k.W - 150) / 2, k.y + 32, { align: 'center' }); k.y += 48;
  // info grid
  const cw = k.W / 3, rh = 17;
  const grid = [
    [['Date:', Nf('P!B6', 'date')], ['Line:', T('P!G6')], ['CA Site ID:', T('P!L6')]],
    [['City/County:', T('P!B7')], ['Test Site:', T('P!G7')], ['Engineer:', T('P!L7')]],
    [['Location:', T('P!B8')], ['STA:', T('P!G8')], ['On-site:', T('P!L8')]],
    [['Material:', [T('P!B9'), T('P!C9'), T('P!D9')].filter(Boolean).join('  ')], ['Nominal Thickness:', Nf('P!H9')], ['Critical Thickness:', Nf('P!L9')]],
    [['Install Year:', Nf('P!B10', 'date') + '  ' + T('P!C10')], ['Interior Coating:', T('P!H10')], ['Exterior Coating:', T('P!L10')]]];
  grid.forEach(row => { row.forEach(([l, v], i) => { const x = M + i * cw; k.box(x, k.y, cw, rh); k.font(8, true); doc.text(l, x + 4, k.y + 11.5); const lw = doc.getTextWidth(l) + 8; k.font(8); doc.text(k.fit(v, cw - lw - 6), x + lw, k.y + 11.5); }); k.y += rh; });
  // assessment strip
  const sw = [k.W * .32, k.W * .17, k.W * .17, k.W * .17, k.W * .17];
  const heads = ['Condition Assessment Performed:', 'Max Pit Depth:', 'Avg. Pitting Type:', '% of Pipe with Pitting:', 'Sound Speed:'];
  const vals = [T('P!D11'), Nf('P!F12'), T('P!H12'), typeof W.get('P!J12') === 'number' ? Nf('P!J12', 'pct') : T('P!J12'), Nf('P!L12')];
  let x = M; heads.forEach((h, i) => { k.box(x, k.y, sw[i], 30); k.font(8, true); doc.text(h, i ? x + sw[i] / 2 : x + 4, k.y + 11, i ? { align: 'center' } : {}); k.font(8.5); doc.text(i ? vals[i] : '', x + sw[i] / 2, k.y + 24, { align: 'center' }); x += sw[i]; });
  k.font(8.5); doc.text(vals[0], M + 4 + doc.getTextWidth('Condition Assessment Performed:  ') + 2, k.y + 11); k.font(8, true); doc.text('CA Inspection Year:', M + 4, k.y + 24); k.font(8.5); doc.text(T('P!C12'), M + 92, k.y + 24);
  k.y += 30;
  const rem = k.lines(T('P!B13'), k.W * .45 - 50, 8), soil = k.lines(T('P!H13'), k.W * .55 - 80, 8), rrh = Math.max(rem.length, soil.length) * 10 + 10;
  k.box(M, k.y, k.W * .45, rrh); k.box(M + k.W * .45, k.y, k.W * .55, rrh);
  k.font(8, true); doc.text('Remarks:', M + 4, k.y + 12); doc.text('Soil Corrosivity:', M + k.W * .45 + 4, k.y + 12);
  k.font(8); doc.text(rem, M + 50, k.y + 12); doc.text(soil, M + k.W * .45 + 80, k.y + 12); k.y += rrh;
  // images
  const ih = 230; k.box(M, k.y, k.W, ih);
  if (photos.length) {
    const n = photos.length, G2 = 6, aw = k.W - 12, ah = ih - 12;
    const props = photos.map(p => doc.getImageProperties(p.src)), cap = photos.some(p => p.caption) ? 10 : 0;
    // try every column count; keep the grid where the photos come out largest
    let best = null;
    for (let cols = 1; cols <= n; cols++) {
      const rows = Math.ceil(n / cols), gw = (aw - (cols - 1) * G2) / cols, gh = (ah - (rows - 1) * G2) / rows - cap;
      if (gh < 20) continue;
      const area = props.reduce((t, pr) => { const s = Math.min(gw / pr.width, gh / pr.height); return t + pr.width * s * pr.height * s; }, 0);
      if (!best || area > best.area) best = { cols, rows, gw, gh, area };
    }
    const { cols, rows, gw, gh } = best;
    photos.forEach((p, i) => {
      const r = Math.floor(i / cols), inRow = r === rows - 1 ? n - r * cols : cols, c = i % cols;
      const cx = M + 6 + (cols - inRow) * (gw + G2) / 2 + c * (gw + G2), cy = k.y + 6 + r * (gh + cap + G2);
      const pr = props[i], s = Math.min(gw / pr.width, gh / pr.height), w = pr.width * s, h = pr.height * s;
      doc.addImage(p.src, 'JPEG', cx + (gw - w) / 2, cy + (gh - h) / 2, w, h, undefined, 'FAST');
      if (p.caption) { k.font(n > 4 ? 6.5 : 7.5, false, GREY); doc.text(k.fit(p.caption, gw), cx + gw / 2, cy + gh + 7.5, { align: 'center' }); }
    });
  } else { k.font(9, false, GREY); doc.text('No photos added (add them on the Results tab).', M + k.W / 2, k.y + ih / 2, { align: 'center' }); }
  k.y += ih + 6;
  const para = (label, body, indent = 92, s = 8.5) => { const ls = k.lines(body, k.W - indent - 4, s); k.need(ls.length * 10.5 + 4); k.font(s, true); doc.text(label, M + 4, k.y + 9); k.font(s); doc.text(ls, M + indent, k.y + 9); k.y += Math.max(1, ls.length) * 10.3 + 2; };
  k.font(8.5, true); doc.text('SUE/Coupons Samples:', M + 4, k.y + 9); k.font(8.5); doc.text('NA', M + 110, k.y + 9); k.y += 18;
  k.font(9.5, true, NAVY); doc.text('Visual Observations / Sounding:', M + 4, k.y + 9); k.y += 14;
  ['C19', 'C20', 'C21', 'C22'].forEach((a, i) => para('Observation No. ' + (i + 1) + ' –', T('P!' + a)));
  k.y += 4; k.need(30); k.font(9.5, true, NAVY); doc.text('Ultrasonic Thickness Testing:', M + 4, k.y + 9); k.font(8.5, 'i'); doc.text(k.fit(T('P!D23'), k.W - 160), M + 160, k.y + 9); k.y += 15;
  [['B24', 'C24'], ['B25', 'C25'], ['B26', 'C26'], ['B27', 'C27'], ['B28', 'C28'], ['B29', 'C29'], ['B30', 'C30']].forEach(([b, c]) => {
    const body = c === 'C27' ? 'USTs were found to have a wall thickness reduction between 0% and 10% of nominal thickness.' : c === 'C28' ? 'USTs were found to have a wall thickness reduction between 10% and 20% of nominal thickness.' : c === 'C29' ? 'USTs were found to have a wall thickness reduction between 20% and 30% of nominal thickness.' : c === 'C30' ? 'USTs were found to have a wall thickness reduction exceeding 30% of nominal thickness.' : T('P!' + c);
    k.need(12); k.font(8.5); doc.text('•', M + 14, k.y + 9); doc.text(T('P!' + b), M + 36, k.y + 9, { align: 'center' }); doc.text(k.fit(body, k.W - 60), M + 54, k.y + 9); k.y += 11.5;
  });
  // ---- page 2: test measurements
  k.page();
  k.bar('Test Measurements');
  // compass
  const cx0 = M + 60, cy0 = k.y + 40;
  doc.setDrawColor(...LINE); doc.circle(cx0, cy0, 26); k.font(9, true); doc.text('N', cx0, cy0 - 30, { align: 'center' }); doc.text('S', cx0, cy0 + 38, { align: 'center' }); doc.text('W', cx0 - 36, cy0 + 3, { align: 'center' }); doc.text('E', cx0 + 36, cy0 + 3, { align: 'center' });
  const to = String(T('M!U2')).toUpperCase(), ang = { N: 0, NE: 45, E: 90, SE: 135, S: 180, SW: 225, W: 270, NW: 315 }[to];
  if (ang !== undefined) { const r = ang * Math.PI / 180, dx = Math.sin(r), dy = -Math.cos(r); doc.setDrawColor(...NAVY); doc.setLineWidth(2.2); doc.line(cx0 - dx * 18, cy0 - dy * 18, cx0 + dx * 16, cy0 + dy * 16); doc.setFillColor(...NAVY); const hx = cx0 + dx * 22, hy = cy0 + dy * 22, px = -dy, py = dx; doc.triangle(hx, hy, hx - dx * 9 + px * 5, hy - dy * 9 + py * 5, hx - dx * 9 - px * 5, hy - dy * 9 - py * 5, 'F'); doc.setLineWidth(.6); }
  k.font(9, 'bi'); doc.text(T('P!C36'), cx0, cy0 + 52, { align: 'center' });
  // three circles
  const clocks = ['12:00', '1:30', '3:00', '4:30', '6:00', '7:30', '9:00', '10:30'];
  [['Maximum', 'AN', 'MAX'], ['Average', 'AO', 'AVG'], ['Minimum', 'AP', 'MIN']].forEach(([lab, col, mid], i) => {
    const ccx = M + 190 + i * 125, ccy = k.y + 58, R = 34;
    k.font(9, true, NAVY); doc.text(lab, ccx, k.y + 6, { align: 'center' });
    doc.setDrawColor(...LINE); doc.circle(ccx, ccy, R); k.font(8, true, GREY); doc.text(mid, ccx, ccy + 3, { align: 'center' });
    clocks.forEach((cl, j) => {
      const a = j * 45 * Math.PI / 180, sx = Math.sin(a), sy = -Math.cos(a);
      k.font(5.5, false, GREY); doc.text(cl, ccx + sx * (R - 8), ccy + sy * (R - 8) + 2, { align: 'center' });
      const v = W.get('M!' + col + (2 + j)), s = typeof v === 'number' ? v.toFixed(3) : '';
      const bx = ccx + sx * (R + 16), by = ccy + sy * (R + 11);
      doc.setFillColor(255, 255, 255); doc.setDrawColor(...LINE); doc.rect(bx - 14, by - 6, 28, 11, 'FD'); k.font(7, true); doc.text(s, bx, by + 2, { align: 'center' });
    });
  });
  k.y += 124;
  // data table
  k.font(9, true, NAVY); doc.text('Data (Raw)', M + k.W / 2, k.y, { align: 'center' }); k.y += 6;
  const tw = k.W, c0 = 44, cwl = (tw - c0) / 11, th = 11.5;
  k.box(M, k.y, c0, th, LIGHT); k.font(7, true); doc.text('Position', M + c0 / 2, k.y + 9, { align: 'center' });
  for (let j = 0; j < 11; j++) { k.box(M + c0 + j * cwl, k.y, cwl, th, LIGHT); doc.text('Loc ' + (j + 1), M + c0 + j * cwl + cwl / 2, k.y + 9, { align: 'center' }); }
  k.y += th;
  for (let i = 0; i < 8; i++) {
    k.box(M, k.y, c0, th); k.font(7.5, true); doc.text(clocks[i], M + c0 / 2, k.y + 9.5, { align: 'center' });
    for (let j = 0; j < 11; j++) { const a = 'P!' + String.fromCharCode(66 + j) + (53 + i), v = W.get(a); k.box(M + c0 + j * cwl, k.y, cwl, th); k.font(7.5); doc.text(typeof v === 'number' ? String(+v.toFixed(4)) : C.isErr(v) ? v.code : C.txt(v), M + c0 + j * cwl + cwl / 2, k.y + 9.5, { align: 'center' }); }
    k.y += th;
  }
  k.y += 10;
  k.bar('Condition Assessment Notes');
  ['B62', 'B63', 'B64'].forEach((a, i) => para('Note ' + (i + 1) + '.', T('P!' + a), 44));
  k.y += 4;
  k.bar('Failure Risk');
  k.need(150);
  const top0 = k.y;
  const rowRisk = (lab, dot, items) => {
    k.font(9, true, NAVY); doc.text(lab, M + 4, k.y + 9); doc.setFillColor(...dot); doc.setDrawColor(...LINE); doc.circle(M + 8 + doc.getTextWidth(lab) + 6, k.y + 6, 4, 'FD'); k.y += 15;
    items.forEach(([l, v, dir]) => { k.font(8.5, true); doc.text(l, M + 14, k.y + 9); k.font(8.5); doc.text(v, M + 80, k.y + 9); if (dir) arrow(doc, M + 80 + doc.getTextWidth(v) + 6, k.y + 9, dir); k.y += 12.5; });
    k.y += 6;
  };
  rowRisk('Pre-Condition Assessment', [191, 191, 191], [['Risk Score:', Nf('P!F66', 'n2')], ['CoF:', Nf('P!I66', 'n2')], ['LoF:', Nf('P!L66', 'n2')]]);
  rowRisk('Post-Condition Assessment', [28, 177, 227], [['Risk Score:', Nf('P!F68', 'n2'), T('P!G68')], ['CoF:', Nf('P!I68', 'n2')], ['M_LoF:', Nf('P!L68', 'n2'), T('P!M68')]]);
  const leftEnd = k.y;
  // risk matrix (right side)
  const gx = M + 230, gy = top0 + 22, gw2 = 260, gh2 = 112, ticks = [1, 1.8, 2.6, 3.4, 4.2, 5], C5 = { L: [146, 208, 80], M: [255, 255, 0], H: [255, 192, 0], E: [255, 0, 0] }, grid5 = ['MMHEE', 'MMHEE', 'LMMHH', 'LLMMM', 'LLLLL'];
  k.font(9.5, true, NAVY); doc.text('Opportunistic CA Risk Matrix', gx + gw2 / 2, top0 + 8, { align: 'center' });
  const X = v => gx + (Math.min(5, Math.max(1, v)) - 1) / 4 * gw2, Y = v => gy + gh2 - (Math.min(5, Math.max(1, v)) - 1) / 4 * gh2;
  for (let r = 0; r < 5; r++) for (let c = 0; c < 5; c++) { doc.setFillColor(...C5[grid5[r][c]]); doc.setDrawColor(80, 80, 80); doc.rect(X(ticks[c]), Y(ticks[5 - r]), X(ticks[c + 1]) - X(ticks[c]), Y(ticks[4 - r]) - Y(ticks[5 - r]), 'FD'); }
  k.font(6.5, false, INK); ticks.forEach(t => { doc.text(t.toFixed(2), X(t), gy + gh2 + 9, { align: 'center' }); doc.text(t.toFixed(2), gx - 3, Y(t) + 2.3, { align: 'right' }); });
  ['Very Low', 'Low', 'Moderate', 'High', 'Very High'].forEach((l, i) => { k.font(5.5, false, GREY); doc.text(l, (X(ticks[i]) + X(ticks[i + 1])) / 2, gy + gh2 + 16, { align: 'center' }); });
  ['Low', 'Moderate', 'Significant', 'Major', 'Severe'].forEach((l, i) => { k.font(5.5, false, GREY); doc.text(l, gx + gw2 + 3, (Y(ticks[i]) + Y(ticks[i + 1])) / 2 + 2); });
  k.font(7.5, true); doc.text('Likelihood of Failure (LoF)', gx + gw2 / 2, gy + gh2 + 26, { align: 'center' }); doc.text('Consequence (CoF)', gx - 24, gy + gh2 / 2 + doc.getTextWidth('Consequence (CoF)') / 2, { angle: 90 });
  const pt = (lx, cy, fill) => { const a = W.get(lx), b = W.get(cy); if (typeof a !== 'number' || typeof b !== 'number') return; doc.setFillColor(...fill); doc.setDrawColor(20, 20, 20); doc.circle(X(a), Y(b), 4.5, 'FD'); };
  pt('P!L66', 'P!I66', [191, 191, 191]); pt('P!L68', 'P!I68', [28, 177, 227]);
  k.y = Math.max(leftEnd, gy + gh2 + 32);
  k.bar('Risk Score Notes');
  ['B78', 'B79', 'B80'].forEach((a, i) => para('Note ' + (i + 1) + '.', T('P!' + a), 44));
  k.y += 4;
  k.bar('Condition Assessment Summary');
  para('Condition Summary:', T('P!C83'), 110); para('Replacement Planning:', T('P!C85'), 110); para('Follow-up Assessment:', T('P!C87'), 110);
  footer(doc, k, T('P!L6') + ' · Condition Assessment Summary Tech Memo');
  return doc;
}

/* ===================== UST HANDWRITTEN ===================== */
function ust(jsPDF, W, C, imgs) {
  const doc = new jsPDF({ unit: 'pt', format: 'letter', orientation: 'landscape' });
  const k = kit(doc, 792, 612, 28), M = k.M, T = a => txt(W, C, a), Nf = a => numf(W, C, a);
  doc.addImage(imgs.logo, 'PNG', M, k.y, 30 * 354 / 91, 30);
  k.font(15, true, NAVY); doc.text('UST Data Collection Form', 250, k.y + 20); doc.setDrawColor(...NAVY); doc.setLineWidth(1); doc.line(250, k.y + 23, 250 + doc.getTextWidth('UST Data Collection Form'), k.y + 23); doc.setLineWidth(.6);
  k.y += 40;
  const x0 = M, lw = 112, vw = 98, rh = 21;
  k.box(x0, k.y, (lw + vw) * 2, 16, LIGHT); k.font(9, true, NAVY); doc.text('CA Site Information', x0 + lw + vw, k.y + 11.5, { align: 'center' }); k.y += 16;
  const left = [['Site ID', T('E!B9')], ['GPS Performed (Yes/No)', ''], ['GPS Location Top of Pipe & Ground level', ''], ['Measured Depth to top of Pipe', ''], ['Critical Thickness', W.get('E!D13') === '' ? '' : Nf('E!D13')], ['Soil Corrosivity (Yes/No)', ''], ['Pitting Location (Top / Middle / Bottom)', '']];
  const right = [['Measured Circumference', ''], ['Exterior Coating', ''], ['Interior Coating', ''], ['Was Pipe Polywrapped', ''], ['Actual Material', '']];
  left.forEach(([l, v], i) => {
    const yy = k.y + i * rh; k.box(x0, yy, lw, rh, LIGHT); k.font(7, true); doc.text(doc.splitTextToSize(l, lw - 6), x0 + lw / 2, yy + (doc.splitTextToSize(l, lw - 6).length > 1 ? 8 : 12.5), { align: 'center' }); k.box(x0 + lw, yy, vw, rh); k.font(8.5); doc.text(k.fit(v, vw - 6), x0 + lw + 4, yy + 13.5);
    if (right[i]) { const [rl, rv] = right[i]; k.box(x0 + lw + vw, yy, lw, rh, LIGHT); k.font(7, true); doc.text(rl, x0 + lw + vw + lw / 2, yy + 12.5, { align: 'center' }); k.box(x0 + 2 * lw + vw, yy, vw, rh); k.font(8.5); doc.text(rv, x0 + 2 * lw + vw + 4, yy + 13.5); }
  });
  // pipe clock image + compass
  const px = x0 + 2 * (lw + vw) + 20, pw = 118, phh = pw * 547 / 500; doc.addImage(imgs.pipe, 'JPEG', px, k.y - 20, pw, phh);
  const ccx = px + pw + 78, ccy = k.y + 56; doc.setDrawColor(...LINE); doc.circle(ccx, ccy, 42); k.font(11, true); doc.text('N', ccx, ccy - 48, { align: 'center' }); doc.text('S', ccx, ccy + 58, { align: 'center' }); doc.text('W', ccx - 52, ccy + 4, { align: 'center' }); doc.text('E', ccx + 52, ccy + 4, { align: 'center' });
  k.font(8, 'i', [200, 30, 30]); doc.text(['*Draw arrow inside compass', 'to indicate UST test direction*'], ccx, ccy + 72, { align: 'center' });
  k.y += left.length * rh + 8;
  // pitting type table
  k.box(x0, k.y, 210, 15, LIGHT); k.font(8.5, true); doc.text('Pitting Type', x0 + 105, k.y + 10.5, { align: 'center' }); k.y += 15;
  [['Deep', 'Over 25% of Nominal Thickness'], ['Medium', '15%-24.9% of Nominal Thickness'], ['Moderate', '5%-14.9% of Nominal Thickness'], ['Shallow', 'Under 5% of Nominal Thickness']].forEach(([a, b]) => { k.box(x0, k.y, 60, 16, LIGHT); k.box(x0 + 60, k.y, 150, 16, LIGHT); k.font(8, true); doc.text(a, x0 + 30, k.y + 11, { align: 'center' }); doc.text(b, x0 + 135, k.y + 11, { align: 'center' }); k.y += 16; });
  k.y += 12;
  // readings grid
  const c0 = 66, cl = 46, cpt = 62, cmx = 62, gw = c0 + 11 * cl + cpt + cmx, scale = k.W / gw, Wc = v => v * scale;
  let xx = x0;
  const tops = [['Sound Velocity =', 2], ['', 1], ['Average Pitting type', 2], ['', 1], ['Percent of pipe with pitting', 2], ['', 1], ['Max Pit Depth:', 2], ['', 1]];
  const widths = [Wc(c0), Wc(cl), Wc(cl * 2), Wc(cl), Wc(cl * 2), Wc(cl), Wc(cl * 2), Wc(cl)];
  widths.forEach((w, i) => { const lab = tops[i][0]; k.box(xx, k.y, w, 18, lab ? LIGHT : null); if (lab) { k.font(7, true); doc.text(lab, xx + w / 2, k.y + 12, { align: 'center' }); } xx += w; });
  k.y += 18; xx = x0;
  const head = ['Position', ...Array.from({ length: 11 }, (_, i) => 'Loc ' + (i + 1)), 'Pitting Type', 'Max Pit Depth (in.)'], hw = [c0, ...Array(11).fill(cl), cpt, cmx].map(Wc);
  head.forEach((h, i) => { k.box(xx, k.y, hw[i], 18, LIGHT); k.font(7, true); doc.text(h, xx + hw[i] / 2, k.y + 12, { align: 'center' }); xx += hw[i]; });
  k.y += 18;
  C.CLOCKS.forEach(c => { xx = x0; hw.forEach((w, i) => { k.box(xx, k.y, w, 19, i === 0 ? LIGHT : null); if (i === 0) { k.font(7.5, true); doc.text(c, xx + w / 2, k.y + 12.5, { align: 'center' }); } xx += w; }); k.y += 19; });
  xx = x0;
  [['Pipe Nominal Thickness', W.get('E!B13') === '' ? '' : Nf('E!B13')], ['Pipe Class', T('E!B12')], ['GIS Diameter', T('E!D11')], ['GIS Material', T('E!B11')]].forEach(([l, v]) => { const q = k.W / 4, lw2 = q * .5; k.box(xx, k.y, lw2, 16, LIGHT); k.font(6.5, true); doc.text(l, xx + lw2 / 2, k.y + 10.5, { align: 'center' }); xx += lw2; k.box(xx, k.y, q - lw2, 16); k.font(8); doc.text(v, xx + 4, k.y + 11); xx += q - lw2; });
  footer(doc, k, 'UST Data Collection Form' + (T('E!B9') ? ' · ' + T('E!B9') : ''));
  return doc;
}

/* ===================== COUPON HANDWRITTEN ===================== */
function coupon(jsPDF, W, C, imgs) {
  const doc = new jsPDF({ unit: 'pt', format: 'letter' });
  const k = kit(doc, 612, 792, 40), M = k.M, T = a => txt(W, C, a), Nf = a => numf(W, C, a);
  const fieldBox = (x, y, w, lab, v, h = 22) => { k.font(9); doc.text(lab, x, y); k.box(x, y + 4, w, h); if (v) { k.font(9.5); doc.text(k.fit(v, w - 8), x + 4, y + 4 + h / 2 + 3.5); } };
  const chk = (x, y, lab) => { k.box(x, y - 8, 10, 10); k.font(9); doc.text(lab, x + 15, y); };
  const sec = t => { k.need(36); doc.setDrawColor(...LINE); doc.setLineWidth(1.2); doc.rect(M, k.y, k.W, 22); doc.setLineWidth(.6); k.font(10.5, true); doc.text(t, M + k.W / 2, k.y + 15, { align: 'center' }); k.y += 34; };
  doc.addImage(imgs.logo, 'PNG', M, k.y, 34 * 354 / 91, 34);
  k.font(13, true, NAVY); doc.text('Coupon Data Collection Form (All pipe materials)', M + 150, k.y + 22); k.y += 48;
  sec('Section 1: General Site Data');
  const w3 = (k.W - 40) / 3;
  fieldBox(M, k.y, w3, '1. Date', typeof W.get('C!A4') === 'number' ? numf(W, C, 'C!A4', 'date') : '');
  fieldBox(M + w3 + 20, k.y, w3, '2a. Facility ID / Asset ID', T('C!C4')); fieldBox(M + 2 * (w3 + 20), k.y, w3, '2b. Line Number', T('C!E4')); k.y += 40;
  fieldBox(M, k.y, w3, '3a. Pipe Diameter', T('C!A6')); fieldBox(M + w3 + 20, k.y, w3, '3b. Pipe Material', T('C!C6')); fieldBox(M + 2 * (w3 + 20), k.y, w3, '3c. Other:', ''); k.y += 40;
  fieldBox(M, k.y, w3, '4a. Pipe Classification', T('C!A8')); fieldBox(M + w3 + 20, k.y, w3, '4b. Nominal Thickness (in)', typeof W.get('C!C8') === 'number' ? Nf('C!C8') : ''); k.y += 44;
  k.font(9.5, true); doc.text('5a. Inspection Reason (check one)', M, k.y); k.y += 16;
  chk(M + 6, k.y, 'Abandonment'); chk(M + 150, k.y, 'Pipe Rehab'); chk(M + 280, k.y, 'Temporarily Out-of-Service'); chk(M + 6, k.y + 18, 'Emergency Repair'); k.y += 40;
  [['5b. Soil Corrosivity Performed?', 'Yes', 'No'], ['6a. Coupon properly marked? (see Section 3)', 'Yes', 'No'], ['6b. Tap / Full Cylinder (check one)', 'Tap', 'Full Cylinder'], ['7a. Coupon to be collected? (If Yes, complete 7b)', 'Yes', 'No']].forEach(([q, a, b]) => { k.font(9.5, true); doc.text(q, M, k.y); chk(M + 300, k.y, a); chk(M + 400, k.y, b); k.y += 22; });
  k.y += 4; fieldBox(M, k.y, 300, '7b. Coupon Tag (YYMMDD_AssetID_Clock position)', ''); k.y += 44;
  sec('Section 2: Coupon Collection');
  k.font(9.5); ['If coupon is to be collected:', '1. Ensure coupon is properly marked.', '2. Wrap sample in plastic.', '3. Place waterproof tag with tag name (see item 7).', '4. Place in safe, easily accessible place and notify Project Manager for collection.'].forEach(l => { doc.text(l, M + 4, k.y); k.y += 15; });
  // page 2
  k.page();
  sec('Section 3: Coupon Marking');
  const clock = (cx, cy, r, abcd) => { doc.setDrawColor(...INK); doc.setLineWidth(1.2); doc.circle(cx, cy, r); doc.setLineWidth(.6); k.font(11, true); const L = abcd ? ['A', 'B', 'C', 'D'] : ['12', '3', '6', '9']; doc.text(L[0], cx, cy - r - 6, { align: 'center' }); doc.text(L[1], cx + r + 10, cy + 4, { align: 'center' }); doc.text(L[2], cx, cy + r + 15, { align: 'center' }); doc.text(L[3], cx - r - 10, cy + 4, { align: 'center' });
    doc.setFillColor(...INK); doc.rect(cx - 2.5, cy - r * .45, 5, r * 1.15, 'F'); doc.triangle(cx - 9, cy - r * .45, cx + 9, cy - r * .45, cx, cy - r * .75, 'F'); k.font(r < 38 ? 6.5 : 8); doc.text('Flow', cx + 6, cy - 2); doc.text('Direction', cx + 6, cy + 7); };
  k.font(9.5); doc.text('Prior to taking photos and measurements:', M + 4, k.y); doc.text('1. Note flow direction', M + 4, k.y + 18); doc.text('2. Note clock position (see number 10)', M + 4, k.y + 34);
  clock(M + 380, k.y + 20, 36, true); k.y += 80;
  sec('Section 4: Coupon Data');
  k.font(9.5, true); doc.text('8. GPS Coordinates of coupon location:', M, k.y); k.y += 10;
  [['Easting (X):', ''], ['Northing (Y):', ''], ['Elevation (Z):', '']].forEach(([l]) => { k.font(9.5); doc.text(l, M + 70, k.y + 14, { align: 'right' }); k.box(M + 76, k.y, 200, 20); k.y += 20; });
  k.y += 14; k.font(9.5, true); doc.text('9. Brief description of coupon location (nearest intersection, stationing from record drawings, etc.)', M, k.y); k.box(M, k.y + 6, k.W, 46); k.y += 66;
  k.font(9.5, true); doc.text('10. Coupon clock position', M, k.y); clock(M + 250, k.y + 50, 40, false); k.y += 128;
  k.font(9.5, true); doc.text('11. Coupon Photos (required)', M + k.W / 2, k.y, { align: 'center' }); k.y += 16; k.font(9.5); doc.text('With proper markings:', M, k.y); k.y += 10;
  const pw3 = (k.W - 24) / 3; ['Exterior coupon', 'Interior coupon', 'Close-Up edges of coupon'].forEach((l, i) => { k.box(M + i * (pw3 + 12), k.y, pw3, 70); k.font(9); doc.text(l, M + i * (pw3 + 12) + pw3 / 2, k.y + 82, { align: 'center' }); });
  k.y += 96; k.font(9, false, [21, 101, 192]); doc.text('NOTE:  Attach all photos to this data collection form.', M, k.y);
  // page 3+: thickness
  const meas = (title, cols) => { k.need(40); k.font(9.5, true); doc.text(doc.splitTextToSize(title, 140), M, k.y); k.font(8.5); doc.text('Clock Position:', M + 150, k.y); k.box(M + 222, k.y - 11, 60, 16); k.y += 18;
    const cw = (k.W - 20) / cols.length; cols.forEach((c, i) => { k.font(8.5); doc.text(c, M + 20 + i * cw, k.y); k.box(M + 20 + i * cw, k.y + 4, Math.min(cw - 26, 200), 18); }); k.y += 34; };
  const textBlock = t => { const ls = k.lines(t, k.W - 8, 9); k.box(M, k.y, k.W, ls.length * 11 + 10); k.font(9); doc.text(ls, M + 4, k.y + 12); k.y += ls.length * 11 + 18; };
  const notes = () => { k.need(60); k.font(9.5, true); doc.text('Additional Notes', M, k.y); k.box(M, k.y + 6, k.W, 50); k.y += 70; };
  const photoTip = () => { k.font(7.5, false, GREY); doc.text(doc.splitTextToSize('Position the scale: hold a caliper/tape measure flat against the pipe. Align the shot: hold the camera straight and directly in front of the pipe. Capture the photo: make sure the pipe width and the measurement numbers are clearly visible and in focus. (Photo required for each measurement.)', k.W), M, k.y); k.y += 30; };
  k.page(); sec('Section 5: Coupon Thickness');
  textBlock('Ductile Iron / Cast Iron / AC / PVC / HDPE: Pipe coupon thickness documentation should include the thickness of the material in multiple locations on the coupon making sure to note the maximum and minimum thickness observed.');
  let ih = k.W * 297 / 1000; doc.addImage(imgs.iron, 'JPEG', M, k.y, k.W, ih); k.y += ih + 12; photoTip();
  ['Worst Exterior Corrosion', 'Worst Interior Corrosion', 'Highest Thickness', 'Coupon'].forEach(t => meas(t, ['Wall Thickness (in)'])); notes();
  k.page();
  textBlock('Reinforced Concrete Pressure Pipe (RCPP): Pipe coupon thickness dimensions should include the overall thickness, the concrete cover over the steel reinforcement from the interior (Int. cover) and the exterior (Ext. Cover) on each of the identified points of the coupon.');
  ih = k.W * 360 / 1000; doc.addImage(imgs.rcp, 'JPEG', M, k.y, k.W, ih); k.y += ih + 12; photoTip();
  ['Worst External Corrosion', 'Worst Internal Corrosion', 'Highest Thickness', 'Coupon'].forEach(t => meas(t, ['Int. Cover (in)', 'Ext. Cover (in)', 'Wall Thickness (in)'])); notes();
  k.page();
  textBlock('Prestressed Concrete Cylinder Pipe (PCCP): Pipe coupon thickness documentation should include the thickness of each layer of composite pipe consisting of the interior concrete core (w/ steel cylinder), the exterior concrete core (ECP Only), and exterior mortar layer. Where there is no cementitious layer between the cylinder and wire, record as "N/A" for Exterior Core.');
  ih = k.W * 453 / 1100; doc.addImage(imgs.pccp, 'JPEG', M, k.y, k.W, ih); k.y += ih + 12; photoTip();
  ['Worst External Corrosion', 'Worst Internal Corrosion', 'Highest Thickness', 'Coupon'].forEach(t => meas(t, ['Int. Cover (in)', 'Ext. Cover (in)', 'Ext. Core (in)'])); notes();
  k.need(30); k.font(9, false, [21, 101, 192]); doc.text(doc.splitTextToSize('NOTE:  The exterior concrete and mortar materials are not retained in the pipe coupon. Direct measurements of exterior materials are to be captured during preparation of PCCP prior to tapping the pipe.', k.W), M, k.y);
  footer(doc, k, 'Coupon Data Collection Form' + (T('E!B9') ? ' · ' + T('E!B9') : ''));
  return doc;
}

/* ===================== EXCEL EXPORT (one or many tests) ===================== */
function rowsFor(W, C, EXP) {
  const raw = a => W.get(a), isE = v => C.isErr(v), tr = s => String(s).replace(/^ +| +$/g, '').replace(/ {2,}/g, ' ');
  const typ = C.txt(isE(raw('M!N2')) ? '' : raw('M!N2')).trim().toUpperCase(), isUST = typ === 'UST', isCoup = typ === 'COUPON';
  const clean = v => isE(v) ? v.code : (v === null || v === undefined) ? '' : v;
  const val = {
    mtT: a => { const v = raw(a); if (isE(v)) return v.code; if (v === null || v === '') return ''; return typeof v === 'string' ? tr(v) : v; },
    mtN: a => { const v = raw(a); return typeof v === 'number' ? v : ''; },
    ustN: a => { if (!isUST) return ''; const v = raw(a); return typeof v === 'number' ? v : ''; },
    ustT: a => isUST ? tr(C.txt(isE(raw(a)) ? '' : raw(a))) : '',
    ustSub: a => isUST ? tr(C.txt(isE(raw(a)) ? '' : raw(a))).split('--').join('') : '',
    pass: a => clean(raw(a)),
    station: a => { const t = tr(C.txt(isE(raw(a)) ? '' : raw(a))); return (t === '' || t === '0') ? '' : t; }
  };
  const out = { db: EXP.DATABASE.map(([h, kind, a]) => [h, val[kind](a)]), main: [], ust: [], coup: [], rev: [] };
  for (let r = 2; r <= 9; r++) out.main.push(EXP.MAIN_TABLE.map(([h, col]) => [h, clean(raw('M!' + col + r))]));
  if (isUST) for (let k = 0; k < 8; k++) {
    const ur = 27 + k, siteId = C.txt(isE(raw('U!B4')) ? '' : raw('U!B4')), clk = raw('M!AB' + (2 + k));
    const nums = 'BCDEFGHIJKL'.split('').map(c => raw('U!' + c + ur)).filter(v => typeof v === 'number');
    out.ust.push(EXP.UST_DATABASE_.map(([h, kind, col, row, fixed]) => {
      let v;
      if (kind === 'uid') v = siteId === '' ? '' : siteId + '_' + (typeof clk === 'number' ? C.TEXT(clk, 'hhmm') : '');
      else if (kind === 'pass') v = clean(raw(col));
      else if (kind === 'clock') v = clean(clk);
      else if (kind === 'uRef') { const x = raw('U!' + col + (fixed ? row : row + k)); v = (x === null || x === '') ? '' : clean(x); }
      else if (kind === 'soil') { const x = raw('U!B16'); v = (x === null || x === '' || x === '--') ? '' : clean(x); }
      else if (kind === 'max') v = nums.length ? Math.max(...nums) : '';
      else if (kind === 'min') v = nums.length ? Math.min(...nums) : '';
      else if (kind === 'avg') v = nums.length ? nums.reduce((s, x) => s + x, 0) / nums.length : '';
      else if (kind === 'pitremain') { const X = raw('U!B15'), A = raw('U!K25'); v = (typeof X === 'number' && typeof A === 'number' && A > 0) ? Math.max(0, X - A) : '--'; }
      return [h, v];
    }));
  }
  if (isCoup) {
    const mat = C.txt(raw('C!C6') ?? '').toUpperCase();
    const pick = (P, R, I) => { const a = mat === 'PCCP' ? P : (mat === 'RCPP' || mat === 'RCP') ? R : I; if (!a) return ''; const x = raw(a); return (x === null || x === '') ? '' : clean(x); };
    out.coup.push(EXP.COUP_DATABASE.map(([h, kind, a, b, c]) => {
      let v;
      if (kind === 'formname') v = 'COUP_Form_1';
      else if (kind === 'cRef') { const x = raw(a); v = (x === null || x === '' || (b && x === '--')) ? '' : clean(x); }
      else if (kind === 'cMat') v = pick(a, b, c);
      else if (kind === 'cNotes') { const n = mat === 'PCCP' ? 'C!A117' : (mat === 'RCPP' || mat === 'RCP') ? 'C!A91' : 'C!A68'; v = C.txt(raw(n) ?? ''); }
      return [h, v];
    }));
  }
  out.rev.push(REV.map(([h, a]) => [h, clean(raw(a))]));
  return out;
}
const REV = [['Site #', 'R!C4'], ['Inspection Date', 'R!D4'], ['Station', 'R!E4'], ['Segment #', 'R!F4'], ['Install_Date', 'R!G4'], ['Nominal', 'R!H4'], ['Ext Min (SF=2.0)', 'R!I4'], ['Int Min (SF=2.0)', 'R!J4'], ['loss %', 'R!K4'], ['Wall Loss', 'R!L4'], ['Remain', 'R!M4'], ['Pipe age', 'R!N4'], ['Wall_Loss_Calc', 'R!O4'], ['Annual Wall_Loss', 'R!P4'], ['RUL_Calc', 'R!Q4'], ['M_RUL', 'R!R4'], ['Replace_ Date', 'R!S4'], ['MLoF', 'R!T4'], ['LoF', 'R!X4'], ['CoF', 'R!Y4'], ['Risk', 'R!Z4'], ['M_LoF', 'R!AA4'], ['CoF (post)', 'R!AB4'], ['Risk (post)', 'R!AC4']];
function workbook(XLSX, Ws, C, EXP) {
  if (!Array.isArray(Ws)) Ws = [Ws];
  const cellOf = (h, v) => {
    if (typeof v === 'number') { if (/DATE/i.test(h)) return { t: 'n', v, z: 'm/d/yyyy' }; if (/CLOCK/i.test(h)) return { t: 'n', v, z: 'h:mm' }; return { t: 'n', v }; }
    return { t: 's', v: String(v ?? '') };
  };
  const sheet = (hdr, rows) => { const all = [hdr.map(h => ({ t: 's', v: h })), ...rows.map(r => r.map(([h, v]) => cellOf(h, v)))]; const ws = {}; all.forEach((r, ri) => r.forEach((c, ci) => { ws[XLSX.utils.encode_cell({ r: ri, c: ci })] = c; })); ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(0, all.length - 1), c: hdr.length - 1 } }); return ws; };
  const R = Ws.map(W => rowsFor(W, C, EXP));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, sheet(EXP.DATABASE.map(c => c[0]), R.map(r => r.db)), 'DATABASE');
  XLSX.utils.book_append_sheet(wb, sheet(EXP.MAIN_TABLE.map(c => c[0]), R.flatMap(r => r.main)), 'MAIN_TABLE');
  const ust = R.flatMap(r => r.ust), coup = R.flatMap(r => r.coup);
  if (ust.length) XLSX.utils.book_append_sheet(wb, sheet(EXP.UST_DATABASE_.map(c => c[0]), ust), 'UST_DATABASE_');
  if (coup.length) XLSX.utils.book_append_sheet(wb, sheet(EXP.COUP_DATABASE.map(c => c[0]), coup), 'COUP_DATABASE');
  XLSX.utils.book_append_sheet(wb, sheet(REV.map(c => c[0]), R.flatMap(r => r.rev).map(r => r.map(([h, v]) => [/Date/i.test(h) ? 'DATE' : h, v]))), 'Rev LOF Calcs');
  return wb;
}

G.InspPDF = { memo, ust, coupon, workbook };
})(window);
