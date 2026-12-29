// تثبيت السجل على الشاشة الرئيسية وتشغيله بدون إنترنت
{
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(e => console.error(e));
  const bar = document.getElementById('inst');
  const installed = matchMedia('(display-mode: standalone)').matches || navigator.standalone;
  const ios = /iPhone|iPad|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  if (!installed && ios) { bar.textContent = 'ثبّت السجل قبل ما ترصد: زر المشاركة في سفاري، ثم «إضافة إلى الشاشة الرئيسية». وبعدها افتحه من الأيقونة.'; bar.hidden = false; }
  addEventListener('beforeinstallprompt', e => {
    e.preventDefault();
    const b = document.createElement('button'); b.textContent = 'تثبيت';
    b.onclick = async () => { e.prompt(); await e.userChoice; bar.hidden = true; };
    bar.replaceChildren('حط السجل على الشاشة الرئيسية', b); bar.hidden = false;
  });
  addEventListener('appinstalled', () => { bar.hidden = true; });
}
