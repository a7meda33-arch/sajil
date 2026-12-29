// قراءة القوائم: يحول ملف إكسل إلى صفوف وشعب وطلاب وخانات درجات
const SCHOOL = 'مدرسة سعيد بن المسيب للبنين (5-9)';
const GRADES = ['', 'الأول', 'الثاني', 'الثالث', 'الرابع', 'الخامس', 'السادس', 'السابع', 'الثامن', 'التاسع', 'العاشر', 'الحادي عشر', 'الثاني عشر'];
const SUBJECTS = ['التربية الإسلامية', 'اللغة العربية', 'اللغة الإنجليزية', 'الرياضيات', 'العلوم', 'الدراسات الاجتماعية', 'تقنية المعلومات', 'الرياضة المدرسية', 'الفنون التشكيلية', 'المهارات الموسيقية', 'المهارات الحياتية', 'التوجيه المهني'];
const ALIASES = { 'اسلاميه': 0, 'لغه عربيه': 1, 'عربي': 1, 'انجليزي': 2, 'رياضيات': 3, 'علوم': 4, 'اجتماعيات': 5, 'دراسات اجتماعيه': 5, 'تقنيه': 6, 'حاسوب': 6, 'رياضه': 7, 'فنون': 8, 'موسيق': 9, 'مهارات حياتيه': 10, 'توجيه مهني': 11 };

const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const latin = s => String(s ?? '').replace(/[٠-٩]/g, d => d.charCodeAt(0) - 1632).replace(/[۰-۹]/g, d => d.charCodeAt(0) - 1776);
const norm = s => latin(s).replace(/[\u064B-\u065F\u0670\u0640\u200e\u200f]/g, '').replace(/[أإآ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه').replace(/[_\s\u00a0]+/g, ' ').trim();
const nameKey = s => norm(s).replace(/عبد ال/g, 'عبدال').replace(/ (بن|ولد) /g, ' ');
// قيمة الدرجة: رقم، أو null إذا فاضية، أو NaN إذا غير صالحة
const toNum = v => {
  if (typeof v === 'number') return v;
  const t = latin(v).trim().replace(/[٫,]/g, '.');
  if (t === '') return null;
  return /^\d+(\.\d+)?$|^\.\d+$/.test(t) ? +t : NaN;
};

const defaultScheme = () => ({
  groups: [
    { id: uid(), name: 'حوار شفوي', items: [{ id: uid(), max: 5 }, { id: uid(), max: 5 }] },
    { id: uid(), name: 'واجبات منزلية', items: [{ id: uid(), max: 5 }, { id: uid(), max: 5 }] },
    { id: uid(), name: 'النشاط العملي', items: [{ id: uid(), max: 10 }] },
    { id: uid(), name: 'اختبارات قصيرة', items: [{ id: uid(), max: 15 }, { id: uid(), max: 15 }] }
  ], exam: 40
});

const GR = GRADES.map(norm);
const GR_ALT = GR.map((g, i) => [g, i]).slice(1).sort((a, b) => b[0].length - a[0].length);
const SEP = '[\\s\\-/\\\\().:،]*';
function detectClass(text) {
  const t = norm(text).replace(/الفصل( الدراسي)? (الاول|الثاني)/g, ' ').replace(/(المعلم|المعلمه) الاول/g, ' ').replace(/\(?\s*5\s*-\s*9\s*\)?/g, ' ');
  let only = 0;
  const re = new RegExp('(' + GR_ALT.map(g => g[0]).join('|') + ')(?:' + SEP + '(?:الشعبه|شعبه|فصل)?' + SEP + '(?:(\\d{1,2})(?!\\d)|([ابجدهو])(?=[\\s)\\-.]|$)))?', 'g');
  for (const m of t.matchAll(re)) {
    const g = GR.indexOf(m[1]);
    if (m[2] || m[3]) return { grade: g, section: m[2] ? String(+m[2]) : m[3] === 'ا' ? 'أ' : m[3] };
    only = only || g;
  }
  const n = t.match(/(?:^|[^\d/\-.])(\d{1,2})\s*[/\-\\]\s*(\d{1,2})(?![\d/\-.])/);
  if (n) {
    let a = +n[1], b = +n[2];
    if (!(a >= 5 && a <= 9) && b >= 5 && b <= 9) [a, b] = [b, a];
    if (a >= 1 && a <= 12) return { grade: a, section: String(b) };
  }
  const g1 = t.match(/(?:الصف|صف)\s*\(?(\d{1,2})(?!\d)/);
  if (!only && g1 && +g1[1] >= 1 && +g1[1] <= 12) only = +g1[1];
  return { grade: only, section: '' };
}
function detectSubject(text) {
  const t = norm(text);
  for (const s of SUBJECTS) if (t.includes(norm(s))) return s;
  for (const k in ALIASES) if (new RegExp('(^|[^\\u0621-\\u064a])(ال)?' + k).test(t)) return SUBJECTS[ALIASES[k]];
  return '';
}
const detectTerm = t => { const m = norm(t).match(/الفصل( الدراسي)? (الاول|الثاني)/); return m ? (m[2] === 'الاول' ? 1 : 2) : 0; };

function readBook(buf, fileName) {
  const wb = XLSX.read(buf, { type: 'array' }), out = [];
  wb.SheetNames.forEach((sn, i) => {
    if (wb.Workbook?.Sheets?.[i]?.Hidden) return;
    out.push(...readSheet(wb.Sheets[sn], sn, fileName));
  });
  return out;
}

function readSheet(ws, sheetName, fileName) {
  if (!ws || !ws['!ref']) return [];
  const rg = XLSX.utils.decode_range(ws['!ref']);
  const range = { s: { r: 0, c: 0 }, e: { r: Math.min(rg.e.r, 3000), c: Math.min(rg.e.c, 90) } };
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true, range });
  const filled = rows.map(r => r.slice());
  for (const m of ws['!merges'] || [])
    for (let r = m.s.r; r <= Math.min(m.e.r, rows.length - 1); r++)
      for (let c = m.s.c; c <= Math.min(m.e.c, 90); c++) filled[r][c] = rows[m.s.r]?.[m.s.c] ?? null;

  // سطر العناوين وعمود الاسم
  let h = -1, nc = -1;
  for (let r = 0; r < Math.min(rows.length, 40) && h < 0; r++)
    for (let c = 0; c < rows[r].length; c++) {
      const t = norm(rows[r][c]);
      if (t.length < 30 && (/^(ال)?(اسم|اسماء)( |$)/.test(t) || t === 'الطالب' || /^(student )?name$/i.test(t)) && !/معلم|مدرسه|ماده|ولي|مدير/.test(t)) { h = r; nc = c; break; }
    }
  const looksName = v => {
    const t = norm(v);
    return typeof v === 'string' && !/[\d:؛/]/.test(t) && t.split(' ').length >= 2 && t.length < 70 && /[\u0621-\u064aA-Za-z]{2}/.test(t) &&
      !/(^| )(سلم|معلم|المعلم|المشرف|مشرف|مدير|المجموع|مجموع|المتوسط|متوسط|التوقيع|الصف|كشف|قائمه|مدرسه|وزاره|سلطنه|المديريه|الماده|الدرجه|عدد)( |$)/.test(t);
  };
  let first;
  if (h < 0) {
    const cnt = {};
    rows.forEach(r => r.forEach((v, c) => { if (looksName(v) && norm(v).split(' ').length >= 3) cnt[c] = (cnt[c] || 0) + 1; }));
    const best = Object.entries(cnt).sort((a, b) => b[1] - a[1])[0];
    if (!best || best[1] < 3) return [];
    nc = +best[0]; first = rows.findIndex(r => looksName(r[nc]));
  } else {
    first = h + 1;
    while (first < rows.length && first < h + 3 && (filled[first][nc] === null || filled[first][nc] === filled[h][nc]) && filled[first].some(v => v !== null)) first++;
  }

  // الأعمدة
  const meta = { serial: -1, note: -1, grade: -1, section: -1 }, cols = [];
  let maxRow = null;
  if (h >= 0) {
    if (first < rows.length && /عظمي|العظم|النهايه|^الدرجه/.test(norm(rows[first][nc]))) maxRow = rows[first++];
    const data = rows.slice(first);
    for (let c = 0; c < range.e.c + 1; c++) {
      if (c === nc) continue;
      const top = String(filled[h][c] ?? '').trim(), sub = first - (maxRow ? 1 : 0) > h + 1 ? String(filled[first - (maxRow ? 2 : 1)][c] ?? '').trim() : '';
      const t = norm(top + (sub !== top ? ' ' + sub : ''));
      if (!t) continue;
      if (/^(م|ت|#|مسلسل|الرقم|الرقم التسلسلي|التسلسل|رقم)$/.test(t)) { if (meta.serial < 0) meta.serial = c; continue; }
      if (/ملاحظ/.test(t)) { meta.note = c; continue; }
      if (/^(الصف|صف|الصف والشعبه|الصف الدراسي|الصف \/ الشعبه)$/.test(t)) { meta.grade = c; continue; }
      if (/^(الشعبه|شعبه|الفصل|رقم الشعبه)$/.test(t)) { meta.section = c; continue; }
      if (/مجموع|الرمز|التقدير|المستوي|النسبه|المعدل|الكلي|رقم|هاتف|جنسيه|ميلاد|مدني|الجنس|ولي|الحاله|تاريخ|العمر/.test(t)) continue;
      let max = maxRow ? toNum(maxRow[c]) : null, guess = false;
      const inHead = t.match(/\((?:من )?(\d+)\)|من (\d+)/);
      if (!(max > 0) && inHead) max = +(inHead[1] || inHead[2]);
      const vals = data.filter(r => looksName(r[nc])).map(r => toNum(r[c])).filter(v => v !== null);
      if (!(max > 0)) {
        if (!vals.length || vals.some(Number.isNaN)) continue;
        const top1 = Math.max(...vals); max = [5, 10, 15, 20, 30, 40, 50, 60, 100].find(x => x >= top1) || Math.ceil(top1); guess = true;
      }
      cols.push({ c, top: top.replace(/\((?:من )?[\d٠-٩]+\)/, '').trim() || sub, max, guess, exam: /نهايه|نهائي/.test(t) || (/امتحان/.test(t) && !/قصير/.test(t)) });
    }
  }
  const exam = cols.filter(c => c.exam).pop(), scheme = { groups: [], exam: exam ? exam.max : 0 }, at = {};
  for (const c of cols) {
    if (c === exam) continue;
    let g = scheme.groups[scheme.groups.length - 1];
    if (!g || g.name !== c.top) scheme.groups.push(g = { id: uid(), name: c.top, items: [] });
    const it = { id: uid(), max: c.max }; g.items.push(it); at[it.id] = c.c;
  }
  if (exam) at.exam = exam.c;

  // المعلومات العامة
  const headText = rows.slice(0, Math.max(h, 0)).concat(h < 0 ? rows.slice(0, first) : []).flat().filter(v => typeof v === 'string').join(' | ');
  const pick = f => { for (const t of [headText, sheetName, fileName]) { const v = f(t); if (v) return v; } return ''; };
  let cls = null;
  for (const t of [headText, sheetName, fileName]) { const d = detectClass(t); if (d.grade && d.section) { cls = d; break; } if (d.grade && !cls) cls = d; }
  cls = cls || { grade: 0, section: '' };
  if (cls.grade && !cls.section) { const m = norm(sheetName).match(/^\D*(\d{1,2})$/); if (m && !/sheet|ورقه/i.test(sheetName)) cls.section = String(+m[1]); }
  const sign = {};
  for (const r of rows) for (const v of r) if (typeof v === 'string') {
    const m = v.match(/^\s*(معلم المادة|المعلم الأول|المعلم الاول|المشرف|مدير المدرسة)\s*[:：]\s*(\S.*)$/);
    if (m) sign[{ 'معلم المادة': 'teacher', 'المعلم الأول': 'senior', 'المعلم الاول': 'senior', 'المشرف': 'supervisor', 'مدير المدرسة': 'principal' }[m[1]]] = m[2].trim();
  }

  // الطلاب
  const body = rows.slice(first).filter(r => looksName(r[nc]));
  const serialOk = meta.serial >= 0 && body.some(r => toNum(r[meta.serial]) > 0);
  const buckets = new Map(); let over = 0;
  for (const r of body) {
    if (serialOk && !(toNum(r[meta.serial]) > 0)) continue;
    let k = cls;
    if (meta.grade >= 0 || meta.section >= 0) {
      const a = meta.grade >= 0 ? latin(r[meta.grade] ?? '') : '', b = meta.section >= 0 ? latin(r[meta.section] ?? '').trim() : '';
      let d = detectClass(a); if (!d.grade && +a >= 1 && +a <= 12) d = { grade: +a, section: '' };
      const e = detectClass(b);
      k = { grade: d.grade || e.grade || cls.grade, section: d.section || e.section || b || cls.section };
    }
    const key = k.grade + '/' + k.section;
    if (!buckets.has(key)) buckets.set(key, { ...k, students: [] });
    const g = {};
    for (const id in at) {
      const v = toNum(r[at[id]]); if (v === null || Number.isNaN(v)) continue;
      g[id] = v; if (v > (id === 'exam' ? scheme.exam : scheme.groups.flatMap(x => x.items).find(x => x.id === id).max)) over++;
    }
    buckets.get(key).students.push({ id: uid(), name: String(r[nc]).replace(/\s+/g, ' ').trim(), g, note: meta.note >= 0 ? String(r[meta.note] ?? '').trim() : '' });
  }
  return [...buckets.values()].filter(b => b.students.length).map(b => ({
    id: uid(), grade: b.grade, section: b.section, subject: pick(detectSubject), term: pick(detectTerm) || 1, sign,
    scheme: scheme.groups.length ? JSON.parse(JSON.stringify(scheme)) : null, guessed: cols.some(c => c.guess), over, students: b.students, file: fileName, sheet: sheetName
  }));
}

// الحساب: نفس معادلات السجل الأصلي
const SCALE = [['أ', 90, 'ممتاز'], ['ب', 80, 'جيد جدا'], ['ج', 65, 'جيد'], ['د', 50, 'مقبول'], ['هـ', 0, 'يحتاج إلى مساعدة']];
const r2 = n => Math.round(n * 100) / 100;
const contMax = s => r2(s.groups.reduce((a, g) => a + g.items.reduce((x, i) => x + i.max, 0), 0));
function calc(cls, st) {
  const s = cls.scheme, sums = {}; let cont = 0, filled = 0, count = s.exam ? 1 : 0;
  for (const g of s.groups) { let x = 0; for (const i of g.items) { count++; const v = st.g[i.id]; if (v != null) { x += v; filled++; } } sums[g.id] = r2(x); cont += x; }
  cont = r2(cont);
  if (s.exam && st.g.exam != null) filled++;
  const total = s.exam ? (st.g.exam != null ? r2(cont + st.g.exam) : null) : (filled ? cont : null);
  const full = contMax(s) + (s.exam || 0), pct = total === null ? null : total / full * 100;
  return { sums, cont, total, sym: pct === null ? '' : SCALE.find(x => r2(pct) >= x[1])[0], missing: count - filled, filled, count };
}
