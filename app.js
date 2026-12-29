// واجهة السجل. كل البيانات في تخزين المتصفح على جهاز المعلم فقط
{
const KEY = 'sajil-v1', $ = s => document.querySelector(s), app = $('#app'), dlg = $('#dlg');
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
let db = { teacher: '', classes: [], backupAt: 0 }, draft = null, view = 'students', qcol = '', query = '';
const dl = window.claude?.use ? claude.use('downloads').catch(() => null) : null;

const auto = Autosave({ get: () => db, sorted: () => sorted(), persist: () => persist(), share: () => shareAll(), toast: m => toast(m) });
function save() { db.editAt = Date.now(); persist(); auto.changed(); }
function persist() { try { localStorage.setItem(KEY, JSON.stringify(db)); $('#nostore').hidden = true; } catch { $('#nostore').hidden = false; } }
function load() { try { const t = localStorage.getItem(KEY); if (t) { db = { ...db, ...JSON.parse(t) }; return true; } localStorage.setItem(KEY + '-t', '1'); localStorage.removeItem(KEY + '-t'); } catch { $('#nostore').hidden = false; } return false; }
let tt; const toast = m => { const e = $('#toast'); e.textContent = m; e.hidden = false; clearTimeout(tt); tt = setTimeout(() => e.hidden = true, 3200); };
const go = h => { if (location.hash.slice(1) === h) render(); else location.hash = h; };
const cls = id => db.classes.find(c => c.id === id);
const findStu = id => { for (const c of db.classes) { const i = c.students.findIndex(s => s.id === id); if (i >= 0) return { c, i, s: c.students[i] }; } };
const num = v => v == null ? '' : String(v);
const sortCls = a => [...a].sort((x, y) => x.grade - y.grade || String(x.section).localeCompare(String(y.section), 'ar', { numeric: true }));
const sorted = () => sortCls(db.classes);
const short = c => c.grade ? `${c.grade}/${c.section || '؟'}` : '؟';
const items = c => [...c.scheme.groups.flatMap(g => g.items.map((it, i) => ({ id: it.id, max: it.max, label: g.items.length > 1 ? `${g.name} ${i + 1}` : g.name }))), ...(c.scheme.exam ? [{ id: 'exam', max: c.scheme.exam, label: 'امتحان نهاية الفصل' }] : [])];

const top = (title, sub, back, extra = '') => `<header class="top"><div class="wrap">${back !== undefined ? `<button data-go="${back}">رجوع</button>` : `<img src="${LOGO}" alt="شعار المدرسة">`}<div class="grow"><h1>${esc(title)}</h1><p>${esc(sub)}</p></div>${extra}</div></header>`;
const gradeSel = (v, a) => `<select ${a}><option value="0">اختر الصف</option>${GRADES.slice(1).map((g, i) => `<option value="${i + 1}" ${v === i + 1 ? 'selected' : ''}>${g}</option>`).join('')}</select>`;
const subjSel = (v, a) => { const l = v && !SUBJECTS.includes(v) ? [v, ...SUBJECTS] : SUBJECTS; return `<select ${a}><option value="">اختر المادة</option>${l.map(s => `<option ${s === v ? 'selected' : ''}>${esc(s)}</option>`).join('')}</select>`; };
const termSel = (v, a) => `<select ${a}><option value="1" ${v !== 2 ? 'selected' : ''}>الفصل الأول</option><option value="2" ${v === 2 ? 'selected' : ''}>الفصل الثاني</option></select>`;

const pages = {
  hello: () => `<section class="hello"><img src="${LOGO}" alt="شعار مدرسة سعيد بن المسيب"><h1>سجل الدرجات الذكي</h1><p>${SCHOOL}</p></section>
  <form class="wrap form" id="fhello"><label for="tname">اسم المعلم<input id="tname" autocomplete="name" required maxlength="60" placeholder="اكتب اسمك مثل ما يظهر في الكشف"></label><button class="main">ابدأ</button><p class="dim">درجاتك تنحفظ في تلفونك فقط، وما ترسل لأي مكان إلا إذا شاركتها بنفسك.</p><button type="button" data-a="restore">عندي نسخة احتياطية</button></form>`,

  home: () => {
    const L = sorted(), by = {}; L.forEach(c => (by[c.grade] = by[c.grade] || []).push(c));
    const drop = `<label class="drop"><strong>إرفاق القوائم</strong><span class="dim">ملفات إكسل (xlsx أو xls أو csv)، وتقدر تختار أكثر من ملف</span><input type="file" id="files" multiple accept=".xlsx,.xls,.xlsm,.csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv"></label>`;
    return top('سجل الدرجات', 'المعلم: ' + db.teacher, undefined, '<button data-a="menu">المزيد</button>') + `<div class="wrap">${L.length ? '' : drop + '<p class="dim">السجل يقرأ القائمة ويحدد الصف والشعبة والطلاب وخانات الدرجات، وأنت تراجعها قبل الحفظ.</p>'}
    ${Object.keys(by).map(g => `<h2 class="grade">${+g ? 'الصف ' + GRADES[g] : 'صف غير محدد'}</h2><div class="tiles">${by[g].map(c => { let f = 0, n = 0; c.students.forEach(s => { const r = calc(c, s); f += r.filled; n += r.count; }); const p = n ? Math.floor(f / n * 100) : 0; return `<button class="tile" data-go="c-${c.id}"><b dir="ltr">${esc(short(c))}</b><span>${esc(c.subject || 'بدون مادة')}${c.term === 2 ? '، الفصل الثاني' : ''}</span><span class="dim">${c.students.length} طالب، مرصود ${p}%</span><div class="bar"><i style="width:${p}%"></i></div></button>`; }).join('')}</div>`).join('')}
    ${L.length ? drop + `<div class="nav"><button class="main" data-a="exportall">مشاركة كل الصفوف</button><button data-a="paste">لصق أسماء</button></div><p class="dim">${db.backupAt ? 'آخر نسخة احتياطية: ' + new Date(db.backupAt).toLocaleDateString('ar-OM', { day: 'numeric', month: 'long', year: 'numeric' }) : 'ما عندك نسخة احتياطية بعد. احفظ وحدة من «المزيد»، لأن مسح بيانات المتصفح يمسح الدرجات.'}</p>` : '<div class="nav"><button data-a="paste">لصق أسماء بدون ملف</button><button data-a="restore">استرجاع نسخة</button></div>'}</div>`;
  },

  review: () => !draft ? pages.home() : top('مراجعة القوائم', draft.length === 1 ? 'انقرأ صف واحد. تأكد منه ثم احفظ' : `عدد الصفوف المقروءة ${draft.length}. تأكد منها ثم احفظ`, '') + `<div class="wrap">${draft.map((c, i) => {
    const ex = twin(c);
    return `<section class="card"><div class="row"><h2 class="grow">${c.students.length} طالب</h2><button class="bad" data-a="dropdraft" data-i="${i}">استبعاد</button></div><p class="dim">${esc(c.file)}</p>
    <div class="two"><label>الصف${gradeSel(c.grade, `data-d="grade" data-i="${i}"`)}</label><label>الشعبة<input data-d="section" data-i="${i}" value="${esc(c.section)}" maxlength="6"></label><label>المادة${subjSel(c.subject, `data-d="subject" data-i="${i}"`)}</label><label>الفصل الدراسي${termSel(c.term, `data-d="term" data-i="${i}"`)}</label></div>
    <p>${c.own ? 'خانات الدرجات من الملف: ' : 'الملف فيه أسماء فقط، فوضعنا التوزيع المعتاد: '}${items(c).map(x => `${esc(x.label)} (${x.max})`).join('، ')}</p>
    ${c.guessed ? '<p class="err">الملف ما فيه الدرجة العظمى، فقدّرناها من الدرجات. راجعها من إعدادات الصف بعد الحفظ.</p>' : ''}${c.over ? `<p class="err">${c.over} درجة أعلى من الدرجة العظمى. بتظهر لك بالأحمر داخل السجل.</p>` : ''}
    <p class="dim">أول الأسماء: ${c.students.slice(0, 3).map(s => esc(s.name)).join('، ')}</p>
    ${ex ? `<label>هذا الصف موجود عندك<select data-d="mode" data-i="${i}"><option value="merge">إضافة الجديد وتعبئة الفاضي فقط، بدون تغيير درجاتك</option><option value="new" ${c.mode === 'new' ? 'selected' : ''}>حفظه كسجل منفصل</option></select></label>` : ''}</section>`;
  }).join('')}<button class="main" style="width:100%" data-a="savedraft">حفظ في السجل</button></div>`,

  c: id => {
    const c = cls(id); if (!c) return pages.home();
    const R = c.students.map(s => calc(c, s)), done = R.filter(r => r.total !== null), its = items(c); if (!its.some(x => x.id === qcol)) qcol = its[0]?.id || '';
    const q = norm(query), L = c.students.map((s, i) => ({ s, i })).filter(x => !q || norm(x.s.name).includes(q));
    const col = its.find(x => x.id === qcol);
    return top('الصف ' + className(c), [c.subject, c.students.length + ' طالب'].filter(Boolean).join('، '), '', `<button data-a="export" data-id="${id}">مشاركة</button>`) + `<div class="wrap">
    <div class="dist">${SCALE.map(x => `<div><b>${R.filter(r => r.sym === x[0]).length}</b><span>${x[0]} ${x[2].split(' ')[0] === 'يحتاج' ? 'مساعدة' : x[2]}</span></div>`).join('')}</div>
    <p class="dim">${done.length ? `متوسط المجموع ${r2(done.reduce((a, r) => a + r.total, 0) / done.length)} من ${r2(contMax(c.scheme) + c.scheme.exam)}، لـ ${done.length} طالب مكتمل المجموع` : 'المجموع الكلي يظهر بعد رصد امتحان نهاية الفصل'}</p>
    <div class="seg"><button data-v="students" aria-pressed="${view === 'students'}">طالب طالب</button><button data-v="column" aria-pressed="${view === 'column'}">خانة لكل الصف</button></div>
    ${view === 'column' ? `<label>الخانة<select id="qcol">${its.map(x => `<option value="${x.id}" ${x.id === qcol ? 'selected' : ''}>${esc(x.label)} (من ${x.max})</option>`).join('')}</select></label><div class="row" style="margin-top:10px"><button data-a="fillcol" data-id="${id}">الفاضي = ${col?.max}</button><span class="dim">زر الإدخال في لوحة المفاتيح ينقلك للطالب التالي</span></div>
      <ul class="list">${c.students.map((s, i) => `<li class="q"><label for="q${s.id}">${i + 1}. ${esc(s.name)}</label><input id="q${s.id}" data-s="${s.id}" data-m="${qcol}" inputmode="decimal" enterkeyhint="next" autocomplete="off" value="${num(s.g[qcol])}" class="${s.g[qcol] > col?.max ? 'over' : ''}"></li>`).join('')}</ul>`
      : `<input id="find" type="search" placeholder="ابحث باسم الطالب" aria-label="ابحث باسم الطالب" value="${esc(query)}"><ul class="list">${L.map(({ s, i }) => { const r = R[i]; return `<li><button class="stu" data-go="s-${s.id}"><span class="n">${i + 1}</span><span class="nm">${esc(s.name)}${r.missing ? `<span class="miss">${r.filled ? `ناقص ${r.missing} ${r.missing > 2 && r.missing < 11 ? 'خانات' : 'خانة'}` : 'ما انرصد'}</span>` : ''}</span><span class="t">${r.total ?? ''}</span>${r.sym ? `<span class="sy ${r.sym === 'هـ' ? 'low' : ''}">${r.sym}</span>` : ''}</button></li>`; }).join('') || '<li class="dim" style="padding:14px 0">ما حصلنا طالب بهذا الاسم.</li>'}</ul>`}
    <div class="nav"><button data-a="addstu" data-id="${id}">إضافة طالب</button><button data-go="e-${id}">إعدادات الصف</button></div></div>`;
  },

  s: id => {
    const f = findStu(id); if (!f) return pages.home();
    const { c, i, s } = f, fld = (it, lab) => `<div class="f"><input id="m${it.id}" aria-label="${esc(lab)} من ${it.max}" data-s="${id}" data-m="${it.id}" inputmode="decimal" enterkeyhint="next" autocomplete="off" value="${num(s.g[it.id])}" class="${s.g[it.id] > it.max ? 'over' : ''}"><button type="button" data-full="${it.id}" aria-label="الدرجة كاملة ${it.max}">من ${it.max}</button></div>`;
    return `<div class="sum"><div class="wrap"><div class="row"><button data-go="c-${c.id}" style="background:none;color:#fff;border-color:#6d7f8c">رجوع</button><div class="grow"><h2>${esc(s.name)}</h2><span style="font-size:14px;color:#d5dde2">${esc(className(c))}، ${i + 1} من ${c.students.length}</span></div></div><div class="nums" id="nums"></div></div></div>
    <div class="wrap">${c.scheme.groups.map(g => `<fieldset><legend>${esc(g.name)}${g.items.length > 1 ? `<span class="dim" data-sum="${g.id}"></span>` : ''}</legend><div class="fs">${g.items.map((it, k) => fld(it, g.name + ' ' + (k + 1))).join('')}</div></fieldset>`).join('')}
    ${c.scheme.exam ? `<fieldset><legend>امتحان نهاية الفصل</legend><div class="fs">${fld({ id: 'exam', max: c.scheme.exam }, 'امتحان نهاية الفصل')}</div></fieldset>` : ''}
    <p class="dim">اضغط «من» لوضع الدرجة كاملة.</p><label for="note">ملاحظات<textarea id="note" data-note="${id}" rows="2" maxlength="200">${esc(s.note)}</textarea></label>
    <div class="nav"><button data-go="s-${c.students[i - 1]?.id}" ${i ? '' : 'disabled'}>السابق</button><button class="main" data-go="s-${c.students[i + 1]?.id}" ${c.students[i + 1] ? '' : 'disabled'}>التالي</button></div>
    <div class="row"><button data-a="rename" data-id="${id}">تعديل الاسم</button><button class="bad" data-a="delstu" data-id="${id}">حذف الطالب</button></div></div>`;
  },

  e: id => {
    const c = cls(id); if (!c) return pages.home();
    return top('إعدادات الصف', className(c), 'c-' + id) + `<div class="wrap" id="edit" data-id="${id}"><div class="two"><label>الصف${gradeSel(c.grade, 'id="egrade"')}</label><label>الشعبة<input id="esection" value="${esc(c.section)}" maxlength="6"></label><label>المادة${subjSel(c.subject, 'id="esubject"')}</label><label>الفصل الدراسي${termSel(c.term, 'id="eterm"')}</label></div>
    <h2 class="grade">توزيع الدرجات</h2><div id="groups">${c.scheme.groups.map(groupRow).join('')}</div><button data-a="addgroup">إضافة خانة</button>
    <label style="margin-top:14px">امتحان نهاية الفصل من<input id="eexam" inputmode="decimal" value="${c.scheme.exam || 0}"></label><p class="dim">اكتب 0 إذا المادة ما فيها امتحان. <b id="esum"></b></p>
    <label class="row"><input type="checkbox" id="eall" style="width:22px;min-height:22px"><span class="grow">طبّق التوزيع على باقي صفوفي في نفس المادة (الصفوف اللي ما فيها درجات)</span></label>
    <h2 class="grade">التواقيع في الكشف</h2><div class="two"><label>معلم المادة<input id="steacher" value="${esc(c.sign.teacher || db.teacher)}"></label><label>المعلم الأول<input id="ssenior" value="${esc(c.sign.senior)}"></label><label>المشرف<input id="ssupervisor" value="${esc(c.sign.supervisor)}"></label><label>مدير المدرسة<input id="sprincipal" value="${esc(c.sign.principal)}"></label></div>
    <div class="nav"><button class="main" data-a="saveclass" data-id="${id}">حفظ</button><button class="bad" data-a="delclass" data-id="${id}">حذف الصف</button></div></div>`;
  }
};
const groupRow = g => `<div class="gr" data-g="${g.id}"><label>الاسم<input data-f="name" value="${esc(g.name)}" maxlength="40"></label><label>العدد<input data-f="n" inputmode="numeric" value="${g.items.length}"></label><label>من<input data-f="max" inputmode="decimal" value="${g.items.every(i => i.max === g.items[0].max) ? g.items[0].max : g.items.map(i => i.max).join('+')}"></label><button class="bad" data-a="delgroup" aria-label="حذف ${esc(g.name)}">×</button></div>`;

const twin = c => db.classes.find(x => x.grade === c.grade && x.grade && String(x.section) === String(c.section) && x.subject === c.subject && x.term === c.term);

function render(keep) {
  const [p, ...r] = location.hash.slice(1).split('-'), id = r.join('-');
  app.innerHTML = !db.teacher ? pages.hello() : (pages[p] && p !== 'hello' ? pages[p](id) : pages.home());
  if (!keep) scrollTo(0, 0);
  if (p === 's') sums(id); if (p === 'e') schemeSum();
}
function sums(id) {
  const f = findStu(id); if (!f || !$('#nums')) return; const r = calc(f.c, f.s), s = f.c.scheme, full = r2(contMax(s) + s.exam);
  $('#nums').innerHTML = `${s.exam ? `<span>المستمر <b>${r.cont}</b> من ${contMax(s)}</span>` : ''}<span>المجموع <b>${r.total ?? '—'}</b> من ${full}</span><span>الرمز <b>${r.sym || '—'}</b></span>`;
  s.groups.forEach(g => { const e = app.querySelector(`[data-sum="${g.id}"]`); if (e) e.textContent = `${r.sums[g.id]} من ${r2(g.items.reduce((a, x) => a + x.max, 0))}`; });
}
function setMark(inp) {
  const f = findStu(inp.dataset.s), it = items(f.c).find(x => x.id === inp.dataset.m), v = toNum(inp.value);
  if (Number.isNaN(v) || v > it.max) { inp.classList.add('over'); return false; }
  inp.classList.remove('over'); if (v === null) delete f.s.g[it.id]; else f.s.g[it.id] = v; save(); sums(f.s.id); return true;
}
function parseScheme() {
  const c = cls($('#edit').dataset.id), out = { groups: [], exam: toNum($('#eexam').value) || 0 };
  for (const el of document.querySelectorAll('.gr')) {
    const v = k => el.querySelector(`[data-f=${k}]`).value.trim(), old = c.scheme.groups.find(g => g.id === el.dataset.g), n = Math.floor(toNum(v('n')) || 0), mx = latin(v('max')).split('+').map(x => toNum(x));
    if (!v('name') || n < 1 || n > 12 || mx.some(x => !(x > 0)) || (mx.length > 1 && mx.length !== n)) return null;
    out.groups.push({ id: old?.id || el.dataset.g, name: v('name'), items: Array.from({ length: n }, (_, i) => ({ id: old?.items[i]?.id || uid(), max: mx.length > 1 ? mx[i] : mx[0] })) });
  }
  return out.groups.length ? out : null;
}
function schemeSum() { const s = parseScheme(), e = $('#esum'); if (e) e.textContent = s ? `المجموع الكلي الآن ${r2(contMax(s) + s.exam)}.` : 'كمّل الاسم والعدد والدرجة لكل خانة.'; }

function ask(title, body, buttons) {
  dlg.innerHTML = `<h2>${esc(title)}</h2>${body}<div class="stack">${buttons.map((b, i) => `<button class="${b[2] || ''}" data-b="${i}">${esc(b[0])}</button>`).join('')}</div>`;
  dlg.onclick = e => { const b = e.target.closest('[data-b]'); if (e.target === dlg) return dlg.close(); if (b && buttons[b.dataset.b][1]?.(b) !== false) dlg.close(); };
  if (!dlg.open) dlg.showModal();
}
async function deliver(blob, name) {
  const downloads = dl && await dl;
  if (downloads) { try { await downloads.save({ filename: name, data: blob }); return true; } catch (e) { toast(e?.code === 'host_unavailable' ? 'هذا التطبيق ما يقدر يحفظ ملفات. افتح السجل في المتصفح.' : 'ما انحفظ الملف. جرّب مرة ثانية.'); return false; } }
  if (window.claude?.use) { toast('التصدير غير متاح في هذا العرض. افتح السجل من حسابك.'); return false; }
  const file = new File([blob], name, { type: blob.type });
  if (navigator.canShare?.({ files: [file] })) { try { await navigator.share({ files: [file], title: name }); return true; } catch (e) { if (e.name === 'AbortError') return false; } }
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 6e4); return true;
}
function shareAll() { const at = db.editAt || Date.now(); exportDialog(sorted(), true, () => { db.fileAt = at; persist(); auto.show(); }); }
function exportDialog(list, onlyXlsx, ok) {
  const name = (list.length === 1 ? `سجل ${list[0].subject} ${GRADES[list[0].grade]} ${list[0].section}` : `سجل الدرجات - ${db.teacher}`).replace(/[^\p{L}\p{N} ._-]/gu, '').replace(/\s+/g, ' ').trim();
  const bad = list.flatMap(c => c.students.filter(s => items(c).some(x => s.g[x.id] > x.max))).length;
  const run = (fn, ext, label) => () => {
    ask('نجهز الملف', '<p class="dim">ثواني…</p>', []);
    setTimeout(async () => {
      try { const blob = await fn(list, db.teacher); ask('الملف جاهز', `<p class="dim">${esc(name)}.${ext}</p>`, [[`مشاركة ${label}`, () => { deliver(blob, `${name}.${ext}`).then(d => d && ok?.()); }, 'main'], ['إغلاق']]); }
      catch (e) { console.error(e); ask('ما قدرنا نجهز الملف', '<p>تأكد أن الإنترنت شغال أول مرة تفتح السجل، ثم جرّب مرة ثانية.</p>', [['إغلاق']]); }
    }, 60);
  };
  if (onlyXlsx) return run(makeXlsx, 'xlsx', 'الملف وحفظه')();
  ask(list.length === 1 ? 'مشاركة الصف ' + className(list[0]) : `مشاركة ${list.length} صفوف في ملف واحد`, bad ? `<p class="err">${bad} طالب عنده درجة أعلى من العظمى. الأفضل تصلحها أول.</p>` : '', [['إكسل، بالمعادلات', run(makeXlsx, 'xlsx', 'إكسل'), 'main'], ['PDF، جاهز للطباعة', run(makePdf, 'pdf', 'PDF'), 'main'], ['إلغاء']].map(b => b[0] === 'إلغاء' ? b : [b[0], () => { b[1](); return false; }, b[2]]));
}
async function importFiles(files) {
  toast('نقرأ القوائم…'); const out = [], bad = [];
  for (const f of files) { try { const r = readBook(await f.arrayBuffer(), f.name.replace(/\.[^.]+$/, '')); r.length ? out.push(...r) : bad.push(f.name); } catch (e) { console.error(e); bad.push(f.name); } }
  if (out.length) { startDraft(out); $('#toast').hidden = true; }
  if (bad.length) ask('ملفات ما انقرت', `<p>${bad.map(esc).join('<br>')}</p><p class="dim">تأكد أن الملف إكسل، وأن فيه عمود عنوانه «اسم الطالب».</p>`, [['تمام']]);
}
function startDraft(out) {
  draft = sortCls(out.map(c => { const same = db.classes.find(x => x.subject === c.subject); return { ...c, own: !!c.scheme, scheme: c.scheme || freshScheme(same?.scheme || defaultScheme()), subject: c.subject || db.classes[0]?.subject || '', mode: 'merge' }; }));
  go('review');
}
const freshScheme = s => ({ exam: s.exam, groups: s.groups.map(g => ({ id: uid(), name: g.name, items: g.items.map(i => ({ id: uid(), max: i.max })) })) });
function saveDraft() {
  if (draft.some(c => !c.grade || !String(c.section).trim())) return toast('حدد الصف والشعبة لكل قائمة.');
  let mism = 0;
  for (const d of draft) {
    const ex = twin(d);
    if (ex && d.mode !== 'new') {
      const map = {}, a = d.scheme.groups, b = ex.scheme.groups, same = a.length === b.length && a.every((g, i) => g.items.length === b[i].items.length && g.items.every((x, k) => x.max === b[i].items[k].max));
      if (same) a.forEach((g, i) => g.items.forEach((x, k) => map[x.id] = b[i].items[k].id)); else if (d.own) mism++;
      if (d.scheme.exam === ex.scheme.exam) map.exam = 'exam';
      for (const s of d.students) {
        let t = ex.students.find(x => nameKey(x.name) === nameKey(s.name));
        if (!t) ex.students.push(t = { id: s.id, name: s.name, g: {}, note: s.note });
        for (const k in s.g) if (map[k] && t.g[map[k]] == null) t.g[map[k]] = s.g[k];
        t.note = t.note || s.note;
      }
    } else { const { id, grade, section, subject, term, sign, scheme, students } = d; db.classes.push({ id, grade, section: String(section).trim(), subject, term, sign, scheme, students }); }
  }
  draft = null; save(); try { navigator.storage?.persist?.(); } catch { }
  go(''); toast(mism ? 'انحفظ. توزيع الدرجات في الملف مختلف عن سجلك، فأضفنا الأسماء فقط.' : 'انحفظ في تلفونك.');
}
const textAsk = (title, val, ok, area) => { ask(title, area ? `<textarea id="ta" rows="8" placeholder="اسم في كل سطر"></textarea>` : `<input id="ta" value="${esc(val)}" maxlength="80">`, [['حفظ', () => { const v = $('#ta').value.trim(); if (!v) return false; return ok(v); }, 'main'], ['إلغاء']]); $('#ta').focus(); };
function pickBackup() {
  const i = document.createElement('input'); i.type = 'file'; i.accept = '.json,application/json';
  i.onchange = async () => {
    try {
      const d = JSON.parse(await i.files[0].text()); if (d.app !== KEY || !Array.isArray(d.db.classes) || !d.db.classes.every(c => c.scheme?.groups && Array.isArray(c.students))) throw 0;
      const n = d.db.classes.reduce((a, c) => a + c.students.length, 0), put = () => { db = { teacher: String(d.db.teacher || db.teacher), classes: d.db.classes, backupAt: d.db.backupAt || 0 }; save(); go(''); toast('رجعت النسخة.'); };
      if (!db.classes.length) put(); else ask('استبدال السجل الحالي؟', `<p>النسخة فيها ${d.db.classes.length} صفوف و${n} طالب. بتحل محل كل الموجود في التلفون الآن.</p>`, [['استبدال', put, 'bad'], ['إلغاء']]);
    } catch { toast('هذا الملف ليس نسخة احتياطية من السجل.'); }
  };
  i.click();
}

const actions = {
  menu: () => ask('المزيد', '', [...auto.menu(), ['حفظ نسخة احتياطية', () => { const at = Date.now(); deliver(new Blob([JSON.stringify({ app: KEY, db: { ...db, backupAt: at } })], { type: 'application/json' }), `نسخة سجل ${db.teacher} ${new Date(at).toLocaleDateString('en-CA')}.json`.replace(/[^\p{L}\p{N} ._-]/gu, '')).then(ok => { if (ok) { db.backupAt = at; save(); if (!location.hash.slice(1)) render(true); } }); }, 'main'], ['استرجاع نسخة احتياطية', pickBackup], ['تعديل اسم المعلم', () => { setTimeout(() => textAsk('اسم المعلم', db.teacher, v => { db.teacher = v; save(); render(); })); }], ['إغلاق']]),
  restore: pickBackup,
  paste: () => textAsk('الصق أسماء الصف', '', v => { startDraft([{ id: uid(), grade: 0, section: '', subject: '', term: 1, sign: {}, scheme: null, file: 'أسماء ملصوقة', students: v.split(/\n+/).map(x => x.replace(/^[\s\d٠-٩.\-)]+/, '').trim()).filter(Boolean).map(name => ({ id: uid(), name, g: {}, note: '' })) }]); }, true),
  exportall: () => exportDialog(sorted()),
  export: id => exportDialog([cls(id)]),
  savedraft: saveDraft,
  dropdraft: (_, b) => { draft.splice(+b.dataset.i, 1); draft.length ? render(true) : (draft = null, go('')); },
  fillcol: id => { const c = cls(id), it = items(c).find(x => x.id === qcol), L = c.students.filter(s => s.g[qcol] == null); if (!L.length) return toast('ما فيه خانات فاضية.'); ask(`وضع ${it.max} للفاضي؟`, `<p>${esc(it.label)}: ${L.length} طالب خانتهم فاضية بياخذوا الدرجة كاملة.</p>`, [['تأكيد', () => { L.forEach(s => s.g[qcol] = it.max); save(); render(true); }, 'main'], ['إلغاء']]); },
  addstu: id => textAsk('اسم الطالب الجديد', '', v => { cls(id).students.push({ id: uid(), name: v, g: {}, note: '' }); save(); render(true); }),
  rename: id => textAsk('تعديل الاسم', findStu(id).s.name, v => { findStu(id).s.name = v; save(); render(true); }),
  delstu: id => { const f = findStu(id); ask('حذف الطالب؟', `<p>${esc(f.s.name)} ودرجاته بينحذفوا من السجل نهائيا.</p>`, [['حذف', () => { f.c.students.splice(f.i, 1); save(); go('c-' + f.c.id); }, 'bad'], ['إلغاء']]); },
  delclass: id => ask('حذف الصف؟', `<p>الصف ${esc(className(cls(id)))} ودرجات ${cls(id).students.length} طالب بتنحذف نهائيا.</p>`, [['حذف', () => { db.classes = db.classes.filter(c => c.id !== id); save(); go(''); }, 'bad'], ['إلغاء']]),
  addgroup: () => { $('#groups').insertAdjacentHTML('beforeend', groupRow({ id: uid(), name: '', items: [{ max: 10 }] })); $('#groups').lastElementChild.querySelector('input').focus(); schemeSum(); },
  delgroup: (_, b) => { b.closest('.gr').remove(); schemeSum(); },
  saveclass: id => {
    const c = cls(id), s = parseScheme(); if (!s) return toast('كمّل الاسم والعدد والدرجة لكل خانة.');
    const keep = new Set([...s.groups.flatMap(g => g.items.map(i => i.id)), ...(s.exam ? ['exam'] : [])]), lost = c.students.reduce((a, st) => a + Object.keys(st.g).filter(k => !keep.has(k)).length, 0);
    const done = () => {
      c.grade = +$('#egrade').value; c.section = $('#esection').value.trim(); c.subject = $('#esubject').value; c.term = +$('#eterm').value; c.scheme = s;
      c.sign = { teacher: $('#steacher').value.trim(), senior: $('#ssenior').value.trim(), supervisor: $('#ssupervisor').value.trim(), principal: $('#sprincipal').value.trim() };
      c.students.forEach(st => { for (const k in st.g) if (!keep.has(k)) delete st.g[k]; });
      if ($('#eall').checked) db.classes.forEach(o => { if (o !== c && o.subject === c.subject && !o.students.some(x => Object.keys(x.g).length)) o.scheme = freshScheme(s); });
      save(); go('c-' + id); toast('انحفظت الإعدادات.');
    };
    lost ? ask('بتنحذف درجات', `<p>التوزيع الجديد يلغي خانات فيها ${lost} درجة مرصودة.</p>`, [['متابعة وحذفها', done, 'bad'], ['إلغاء']]) : done();
  }
};

document.addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b || dlg.contains(b)) return;
  if (b.dataset.go !== undefined) return go(b.dataset.go);
  if (b.dataset.v) { view = b.dataset.v; return render(true); }
  if (b.dataset.full) { const i = $('#m' + b.dataset.full); i.value = items(findStu(i.dataset.s).c).find(x => x.id === b.dataset.full).max; return setMark(i); }
  if (b.dataset.a) actions[b.dataset.a](b.dataset.id, b);
});
document.addEventListener('submit', e => { if (e.target.id === 'fhello') { e.preventDefault(); db.teacher = $('#tname').value.trim(); if (db.teacher) { save(); go(''); } } });
document.addEventListener('input', e => {
  const t = e.target, d = t.dataset;
  if (d.m) setMark(t);
  else if (d.note) { findStu(d.note).s.note = t.value; save(); }
  else if (d.d === 'section') draft[d.i].section = latin(t.value).trim();
  else if (t.id === 'find') { query = t.value; render(true); const f = $('#find'); f.focus(); f.setSelectionRange(query.length, query.length); }
  else if (t.closest('#edit')) schemeSum();
});
document.addEventListener('change', e => {
  const t = e.target, d = t.dataset;
  if (t.id === 'files') importFiles([...t.files]);
  else if (t.id === 'qcol') { qcol = t.value; render(true); }
  else if (d.m && t.classList.contains('over')) { const f = findStu(d.s), it = items(f.c).find(x => x.id === d.m); toast(`الدرجة لازم تكون رقم من 0 إلى ${it.max}. ما انحفظت.`); }
  else if (d.d) { const c = draft[d.i]; if (d.d !== 'section') c[d.d] = d.d === 'grade' || d.d === 'term' ? +t.value : t.value; render(true); }
});
document.addEventListener('keydown', e => {
  if (e.key !== 'Enter' || !e.target.dataset?.m) return; e.preventDefault();
  const L = [...document.querySelectorAll('input[data-m]')], n = L[L.indexOf(e.target) + 1]; if (n) { n.focus(); n.select(); } else e.target.blur();
});
addEventListener('hashchange', () => { query = ''; if (dlg.open) dlg.close(); render(); });

const hot = window.claude?.hot;
const start = d => { if (!load() && d?.db) db = d.db; if (d?.draft) draft = d.draft; if (d?.view) { view = d.view; qcol = d.qcol; } render(); auto.boot(); };
hot?.snapshot?.(() => ({ db, draft, view, qcol }));
hot?.ready ? hot.ready(start) : start(hot?.data ?? {});
}
