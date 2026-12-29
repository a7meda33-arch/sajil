// الحفظ التلقائي في ملف إكسل على التلفون.
// أندرويد (كروم 132 وأحدث): المعلم يختار الملف مرة، وكل تعديل ينكتب فيه.
// الآيفون لا يسمح للمتصفح بالكتابة في ملف، فيظهر زر حفظ بعد كل تعديل.
function Autosave({ get, sorted, persist, share, toast }) {
  const el = document.getElementById('live');
  const can = typeof window.showSaveFilePicker === 'function' && window.self === window.top;
  let handle = null, state = '', timer, busy = false, again = false;

  const idb = fn => new Promise((ok, no) => {
    const o = indexedDB.open('sajil-file', 1);
    o.onupgradeneeded = () => o.result.createObjectStore('h');
    o.onerror = () => no(o.error);
    o.onsuccess = () => { const t = o.result.transaction('h', 'readwrite'), r = fn(t.objectStore('h')); t.oncomplete = () => { ok(r.result); o.result.close(); }; t.onerror = () => no(t.error); };
  });
  const dirty = () => get().classes.length > 0 && (get().editAt || 1) > (get().fileAt || 0);

  function show() {
    const d = get(); el.className = ''; el.replaceChildren();
    const line = (t, btn, fn) => { const s = document.createElement('span'); s.textContent = t; el.append(s); if (btn) { const b = document.createElement('button'); b.className = 'main'; b.textContent = btn; b.onclick = fn; el.append(b); } el.hidden = false; };
    if (!d.teacher || !d.classes.length) { el.hidden = true; return; }
    if (handle) {
      if (state === 'ask') return line('الحفظ في الملف متوقف', 'كمّل الحفظ', resume);
      if (state === 'error') return line('ما قدرنا نكتب في الملف. الدرجات محفوظة داخل السجل.', 'اختر الملف', link);
      el.className = 'ok';
      return line(dirty() ? 'يحفظ في الملف…' : `محفوظ في ${handle.name}، ${new Date(d.fileAt).toLocaleTimeString('ar-OM', { hour: 'numeric', minute: '2-digit' })}`);
    }
    if (can) return line('خلّ كل تعديل ينحفظ في ملف بالتلفون', 'اختر مكان الملف', link);
    if (dirty()) return line('فيه تعديلات ما انحفظت في ملف', 'حفظ الملف', share);
    el.hidden = true;
  }
  async function link() {
    try {
      handle = await showSaveFilePicker({ suggestedName: `سجل ${get().teacher}.xlsx`.replace(/[^\p{L}\p{N} ._-]/gu, ''), types: [{ description: 'Excel', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] } }] });
    } catch (e) { if (e.name !== 'AbortError') toast('المتصفح ما سمح باختيار ملف. جرّب كروم محدّث.'); return; }
    try { await idb(s => s.put(handle, 'file')); } catch { }
    state = ''; get().fileAt = 0; write();
  }
  async function resume() {
    try { state = await handle.requestPermission({ mode: 'readwrite' }) === 'granted' ? '' : 'ask'; } catch { state = 'error'; }
    state ? show() : write();
  }
  async function write() {
    clearTimeout(timer);
    if (!handle || state === 'ask' || !dirty()) return show();
    if (busy) { again = true; return; }
    busy = true; show();
    try {
      const at = get().editAt || Date.now(), blob = await makeXlsx(sorted(), get().teacher);
      const w = await handle.createWritable(); await w.write(blob); await w.close();
      get().fileAt = at === 1 ? Date.now() : at; state = ''; persist();
    } catch (e) { console.error(e); state = e.name === 'NotAllowedError' ? 'ask' : 'error'; }
    busy = false; show();
    if (again) { again = false; write(); }
  }
  // عند الخروج من السجل نكتب فورا بدون انتظار
  document.addEventListener('visibilitychange', () => { if (document.hidden && handle && !state) write(); });

  return {
    show,
    changed() { if (handle && !state) { clearTimeout(timer); timer = setTimeout(write, 1500); } show(); },
    menu: () => can ? [[handle ? 'تغيير ملف الحفظ' : 'اختيار ملف الحفظ التلقائي', () => { link(); }]] : [],
    async boot() {
      if (can) try {
        handle = await idb(s => s.get('file')) || null;
        if (handle) state = await handle.queryPermission({ mode: 'readwrite' }) === 'granted' ? '' : 'ask';
      } catch { handle = null; }
      if (handle && !state && dirty()) write(); else show();
    }
  };
}
