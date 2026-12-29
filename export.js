// التصدير: إكسل بالمعادلات، و PDF جاهز للطباعة
const className = c => c.grade ? `${GRADES[c.grade]}${c.section ? ` (${c.section})` : ''}` : 'غير محدد';
const titleOf = c => `كشف درجات الصف ${className(c)} - الفصل الدراسي ${c.term === 2 ? 'الثاني' : 'الأول'}`;
const signLines = (c, teacher) => [['معلم المادة', c.sign.teacher || teacher], ['المعلم الأول', c.sign.senior], ['المشرف', c.sign.supervisor], ['مدير المدرسة', c.sign.principal]];

// وصف أعمدة الكشف، مشترك بين إكسل و PDF
function layout(c, notes) {
  const s = c.scheme, L = [{ k: 'n', top: 'م' }, { k: 'name', top: 'اسم الطالب' }];
  for (const g of s.groups) {
    g.items.forEach((it, i) => L.push({ k: 'it', id: it.id, max: it.max, g, top: g.name, sub: g.items.length > 1 ? String(i + 1) : '' }));
    if (g.items.length > 1) L.push({ k: 'gs', g, max: r2(g.items.reduce((a, x) => a + x.max, 0)), top: g.name, sub: 'المجموع' });
  }
  const cm = contMax(s);
  if (s.exam) L.push({ k: 'cont', top: 'مجموع التقويم المستمر', max: cm }, { k: 'it', id: 'exam', max: s.exam, top: 'امتحان نهاية الفصل' });
  L.push({ k: 'total', top: 'المجموع الكلي', max: r2(cm + (s.exam || 0)) }, { k: 'sym', top: 'الرمز' });
  if (notes) L.push({ k: 'note', top: 'ملاحظات' });
  return L;
}
const cellOf = (col, st, i, r) => ({ n: i + 1, name: st.name, it: st.g[col.id] ?? '', gs: col.g ? r.sums[col.g.id] : '', cont: r.cont, total: r.total ?? '', sym: r.sym, note: st.note })[col.k];

async function makeXlsx(classes, teacher) {
  const wb = new ExcelJS.Workbook(), used = new Set();
  const logo = wb.addImage({ base64: LOGO, extension: 'png' });
  for (const c of classes) {
    let base = `${c.grade ? 'الصف ' + GRADES[c.grade] : 'صف'} ${c.section}`.trim().replace(/[\\/*?:[\]]/g, '-').slice(0, 26), nm = base, k = 2;
    while (used.has(nm)) nm = `${base} - ${k++}`; used.add(nm);
    const L = layout(c, true), n = L.length, ws = wb.addWorksheet(nm, { views: [{ rightToLeft: true, state: 'frozen', xSplit: 2, ySplit: 5 }], pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '3:5' } });
    const A = i => ws.getColumn(i + 1).letter, thin = { style: 'thin', color: { argb: 'FF8A949C' } }, border = { top: thin, bottom: thin, left: thin, right: thin };
    const put = (r, i, v, o = {}) => { const x = ws.getCell(r, i + 1); x.value = v; x.font = { name: 'Arial', size: o.size || 11, bold: !!o.bold, color: o.color && { argb: o.color } }; x.alignment = { horizontal: o.h || 'center', vertical: 'middle', wrapText: true, readingOrder: 'rtl' }; if (o.fill) x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: o.fill } }; if (!o.nb) x.border = border; return x; };
    put(1, 0, SCHOOL + (c.subject ? '\nالمادة: ' + c.subject : ''), { size: 14, bold: true, nb: true }); ws.mergeCells(1, 1, 1, n); ws.getRow(1).height = 62;
    put(2, 0, titleOf(c), { size: 14, bold: true, nb: true }); ws.mergeCells(2, 1, 2, n); ws.getRow(2).height = 26;
    ws.addImage(logo, { tl: { col: 0.15, row: 0.05 }, ext: { width: 76, height: 76 } });
    const H = { bold: true, fill: 'FFD9E1F2' };
    L.forEach((col, i) => { put(3, i, col.top, H); put(4, i, col.sub || col.top, H); put(5, i, col.k === 'name' ? 'الدرجة العظمى' : null, H); });
    for (let i = 0; i < n;) {
      if (!L[i].sub) { ws.mergeCells(3, i + 1, 4, i + 1); i++; continue; }
      let j = i; while (j + 1 < n && L[j + 1].g === L[i].g && L[j + 1].sub) j++;
      ws.mergeCells(3, i + 1, 3, j + 1); i = j + 1;
    }
    ws.getRow(3).height = 34;
    const idx = f => L.findIndex(f);
    const formula = (col, r) => {
      if (col.k === 'gs') { const a = idx(x => x.g === col.g), b = a + col.g.items.length - 1; return `SUM(${A(a)}${r}:${A(b)}${r})`; }
      const parts = c.scheme.groups.map(g => A(g.items.length > 1 ? idx(x => x.k === 'gs' && x.g === g) : idx(x => x.g === g)) + r).join('+');
      if (col.k === 'cont') return parts;
      if (col.k === 'total') { if (!c.scheme.exam) return parts; const e = A(idx(x => x.id === 'exam')) + r; return `IF(${e}="","",${A(idx(x => x.k === 'cont'))}${r}+${e})`; }
      const t = A(idx(x => x.k === 'total')) + r, f = L.find(x => x.k === 'total').max / 100;
      return `IF(${t}="","",IF(${t}>=${r2(90 * f)},"أ",IF(${t}>=${r2(80 * f)},"ب",IF(${t}>=${r2(65 * f)},"ج",IF(${t}>=${r2(50 * f)},"د","هـ")))))`;
    };
    L.forEach((col, i) => { if (col.max) put(5, i, col.k === 'it' ? col.max : { formula: formula(col, 5), result: col.max }, H); });
    c.students.forEach((st, i) => {
      const r = 6 + i, res = calc(c, st);
      L.forEach((col, j) => {
        let v = cellOf(col, st, i, res);
        if (['gs', 'cont', 'total', 'sym'].includes(col.k)) v = { formula: formula(col, r), result: v };
        else if (v === '') v = null;
        put(r, j, v, { h: col.k === 'name' || col.k === 'note' ? 'right' : 'center', bold: col.k === 'total' || col.k === 'sym', fill: col.k === 'gs' || col.k === 'cont' ? 'FFEDEDED' : undefined, color: col.k === 'sym' && v.result === 'هـ' ? 'FFB3232B' : undefined });
      });
    });
    const W = { n: 5, name: 36, it: 9, gs: 9, cont: 12, total: 11, sym: 8, note: 20 };
    L.forEach((col, i) => { ws.getColumn(i + 1).width = col.id === 'exam' ? 12 : W[col.k]; });
    let r = 7 + c.students.length;
    put(r++, 1, 'سلم التقديرات', { bold: true, h: 'right', nb: true });
    SCALE.forEach((x, i) => put(r++, 1, `${x[0]}: ${x[1]} - ${i ? SCALE[i - 1][1] - 1 : 100} ${x[2]}`, { h: 'right', nb: true }));
    r++;
    signLines(c, teacher).forEach(x => put(r++, 1, `${x[0]}: ${x[1] || ''}`, { h: 'right', nb: true }));
  }
  return new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

const loadImg = src => new Promise((ok, no) => { const i = new Image(); i.onload = () => ok(i); i.onerror = no; i.src = src; });

async function makePdf(classes, teacher) {
  try { await Promise.all([document.fonts.load('500 20px "IBM Plex Sans Arabic"', 'سجل'), document.fonts.load('700 20px "IBM Plex Sans Arabic"', 'سجل')]); } catch { }
  const logo = await loadImg(LOGO), P = 8; let doc = null;
  for (const c of classes) {
    const notes = c.students.some(s => s.note), L = layout(c, notes), M = 9;
    const W = { n: 7, name: 46, it: 8.2, gs: 9.5, cont: 14, total: 12, sym: 9, note: 34 };
    let w = L.map(x => x.id === 'exam' ? 13 : x.k === 'it' && !x.sub ? 13 : x.k === 'gs' ? 11.5 : W[x.k]);
    const need = w.reduce((a, b) => a + b, 0), land = need > 206, PW = land ? 297 : 210, PH = land ? 210 : 297, f = (PW - 2 * M) / need;
    if (f < 1) w = w.map(x => x * f); else w[1] += (PW - 2 * M) - need;
    const HH = 12, MH = 6, TOP = 36, FOOT = 26, room = PH - TOP - HH - MH - FOOT - 8;
    const RH = Math.max(5.1, Math.min(7.5, room / c.students.length)), per = Math.floor(room / RH + 1e-6), pages = Math.max(1, Math.ceil(c.students.length / per));
    for (let p = 0; p < pages; p++) {
      const cv = document.createElement('canvas'); cv.width = PW * P; cv.height = PH * P;
      const x = cv.getContext('2d'); x.scale(P, P); x.fillStyle = '#fff'; x.fillRect(0, 0, PW, PH); x.direction = 'rtl'; x.textBaseline = 'middle';
      const font = (s, b) => x.font = `${b ? 700 : 500} ${s}px "IBM Plex Sans Arabic",Tahoma,Arial,sans-serif`;
      const text = (t, X, Y, s, b, al = 'center', col = '#1f2b35', mw) => { font(s, b); x.fillStyle = col; x.textAlign = al; x.fillText(String(t), X, Y, mw); };
      const wrap = (t, X, Y, s, mw) => {
        font(s, true); const lines = []; let l = '';
        for (const q of String(t).split(' ')) { const z = l ? l + ' ' + q : q; if (l && x.measureText(z).width > mw) { lines.push(l); l = q; } else l = z; } lines.push(l);
        lines.forEach((q, i) => text(q, X, Y + (i - (lines.length - 1) / 2) * s * 1.2, s, true, 'center', '#1f2b35', mw));
      };
      const box = (X, Y, a, b, fill) => { if (fill) { x.fillStyle = fill; x.fillRect(X, Y, a, b); } x.strokeStyle = '#8a949c'; x.lineWidth = .2; x.strokeRect(X, Y, a, b); };
      x.drawImage(logo, PW - M - 25, 6, 25, 25);
      text(SCHOOL, PW / 2, 11, 5.2, true); text(titleOf(c), PW / 2, 19, 4.6, true);
      text([c.subject && 'المادة: ' + c.subject, 'المعلم: ' + (c.sign.teacher || teacher)].filter(Boolean).join('     '), PW / 2, 26.5, 3.8);
      const xs = []; let cx = PW - M; w.forEach(q => { cx -= q; xs.push(cx); });
      let y = TOP;
      for (let i = 0; i < L.length;) {
        if (!L[i].sub) { box(xs[i], y, w[i], HH, '#d9e1f2'); wrap(L[i].top, xs[i] + w[i] / 2, y + HH / 2, 2.7, w[i] - 1); i++; continue; }
        let j = i, ww = w[i]; while (L[j + 1]?.sub && L[j + 1].g === L[i].g) ww += w[++j];
        box(xs[j], y, ww, HH / 2, '#d9e1f2'); wrap(L[i].top, xs[j] + ww / 2, y + HH / 4, 2.9, ww - 1);
        for (let q = i; q <= j; q++) { box(xs[q], y + HH / 2, w[q], HH / 2, '#d9e1f2'); wrap(L[q].sub, xs[q] + w[q] / 2, y + HH * .75, 2.7, w[q] - 1); }
        i = j + 1;
      }
      y += HH;
      L.forEach((col, i) => { box(xs[i], y, w[i], MH, '#eef1f8'); const v = col.k === 'name' ? 'الدرجة العظمى' : col.max; if (v) text(v, xs[i] + w[i] / 2, y + MH / 2, 3, true); });
      y += MH;
      c.students.slice(p * per, (p + 1) * per).forEach((st, q) => {
        const res = calc(c, st), i = p * per + q;
        L.forEach((col, j) => {
          box(xs[j], y, w[j], RH, col.k === 'gs' || col.k === 'cont' ? '#ededed' : null);
          const v = cellOf(col, st, i, res), long = col.k === 'name' || col.k === 'note';
          if (v !== '') text(v, long ? xs[j] + w[j] - 1.2 : xs[j] + w[j] / 2, y + RH / 2 + .1, 3.2, ['total', 'sym'].includes(col.k), long ? 'right' : 'center', res.sym === 'هـ' && ['total', 'sym'].includes(col.k) ? '#b3232b' : '#1f2b35', w[j] - 1.6);
        });
        y += RH;
      });
      y += 5;
      if (p === pages - 1) {
        text(SCALE.map((q, i) => `${q[0]}: ${q[1]}-${i ? SCALE[i - 1][1] - 1 : 100} ${q[2]}`).join('   |   '), PW / 2, y, 2.9);
        const sg = signLines(c, teacher), sw = (PW - 2 * M) / 4;
        sg.forEach((q, i) => { const X = PW - M - sw * (i + .5); text(q[0], X, y + 7, 3.2, true); text(q[1] || '................', X, y + 12.5, 3.2, false, 'center', '#1f2b35', sw - 2); });
      }
      if (pages > 1) text(`صفحة ${p + 1} من ${pages}`, PW / 2, PH - 5, 2.8, false, 'center', '#5a6873');
      const o = land ? 'l' : 'p';
      if (!doc) doc = new jspdf.jsPDF({ orientation: o, unit: 'mm', format: 'a4', compress: true }); else doc.addPage('a4', o);
      doc.addImage(cv.toDataURL('image/jpeg', .9), 'JPEG', 0, 0, PW, PH);
    }
  }
  return doc.output('blob');
}
