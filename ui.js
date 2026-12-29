'use strict';

/* =====================================================================
   BullConvert — оформление и живые элементы страницы.
   На конвертацию не влияет: если этот файл не загрузится, всё работает как обычно.
   ===================================================================== */

/* ---- тема: как в системе, пока человек не выбрал сам кнопкой (до отрисовки, чтобы страница не мигала) ---- */
var uiTheme = (() => {
  const root = document.documentElement;
  const sys = matchMedia('(prefers-color-scheme: dark)');
  const saved = () => {
    let t = null;
    try { t = localStorage.getItem('bcTheme'); } catch { /* приватный режим */ }
    return t === 'dark' || t === 'light' ? t : sys.matches ? 'dark' : 'light';
  };
  const apply = (t) => {
    root.classList.add('theme-swap');
    root.dataset.theme = t;
    setTimeout(() => root.classList.remove('theme-swap'), 60);
    themeColorMeta();
  };
  apply(saved());
  sys.addEventListener('change', () => apply(saved()));
  // тему сменили в другой вкладке
  window.addEventListener('storage', (e) => { if (e.key === 'bcTheme') apply(saved()); });
  return { toggle() { const t = root.dataset.theme === 'dark' ? 'light' : 'dark'; try { localStorage.setItem('bcTheme', t); } catch { /* приватный режим */ } apply(t); } };
})();

/* ---- палитра: зелёная (обычная), розовая с красным, синяя с голубым; запоминается, как тема ---- */
var uiPalette = (() => {
  const root = document.documentElement;
  const LIST = ['green', 'rose', 'blue'];
  const NAMES = { green: 'зелёная', rose: 'розовая', blue: 'синяя' };
  const saved = () => {
    let p = null;
    try { p = localStorage.getItem('bcPalette'); } catch { /* приватный режим */ }
    return LIST.includes(p) ? p : 'green';
  };
  const apply = (p) => {
    root.classList.add('theme-swap');
    if (p === 'green') delete root.dataset.palette; else root.dataset.palette = p;
    setTimeout(() => root.classList.remove('theme-swap'), 60);
    themeColorMeta();
    // логотип и значок вкладки — в цвет палитры
    const logo = p === 'green' ? 'bullconvert.svg?v=47' : `bullconvert-${p}.svg?v=1`;
    const setLogo = () => {
      for (const img of document.querySelectorAll('.brand img, .foot-logo img')) img.src = logo;
      const ic = document.querySelector('link[rel="icon"][type="image/svg+xml"]');
      if (ic) ic.href = logo;
    };
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', setLogo, { once: true }); else setLogo();
    const b = document.getElementById('paletteBtn');
    if (b) b.dataset.next = NAMES[LIST[(LIST.indexOf(p) + 1) % LIST.length]];
  };
  apply(saved());
  window.addEventListener('storage', (e) => { if (e.key === 'bcPalette') apply(saved()); });
  return {
    current: saved,
    next() { const p = LIST[(LIST.indexOf(saved()) + 1) % LIST.length]; try { localStorage.setItem('bcPalette', p); } catch { /* приватный режим */ } apply(p); return p; },
    refresh() { apply(saved()); },
  };
})();

/** Цвет строки браузера на телефоне — как фон страницы при текущих теме и палитре */
function themeColorMeta() {
  const m = document.querySelector('meta[name="theme-color"]');
  if (!m) return;
  const bg = getComputedStyle(document.documentElement).getPropertyValue('--bg').trim();
  if (bg) m.content = bg;
}

/** Низ сайта: одинаковый на главной и на страницах документов */
function buildFooter() {
  const foot = document.getElementById('foot');
  if (!foot) return;
  const home = !!document.getElementById('drop'), to = home ? '' : './';
  const col = (title, links, cls = '') => `<nav class="${cls}" aria-label="${title}"><h2>${title}</h2><ul>${links.map((l) => `<li>${l}</li>`).join('')}</ul></nav>`;
  // ссылки #pdf-docx открывают на главной выбор файла (формат уже выбран)
  const quick = [['pdf-docx', 'PDF в Word'], ['docx-pdf', 'Word в PDF'], ['xlsx-pdf', 'Excel в PDF'], ['pdf-jpg', 'PDF в JPG'], ['jpg-pdf', 'JPG в PDF'], ['tools', 'Все инструменты']];
  const mail = canReport() ? SITE_CONFIG.feedbackEmail : '';
  foot.innerHTML = `<div class="foot-in">
    <div class="foot-about"><a class="foot-logo notranslate" href="./"><img src="bullconvert.svg?v=47" alt="" width="44" height="44"><span>Bull<span>Convert</span></span></a>
      <p>Бесплатный конвертер файлов. Работает прямо на вашем устройстве.</p></div>
    ${col('Быстрые ссылки', quick.map(([k, t]) => `<a href="${to}#${k}">${t}</a>`))}
    ${col('О сайте', ['<a href="about.html">О нас</a>', '<a href="privacy.html">Политика конфиденциальности</a>', '<a href="consent.html">Согласие на обработку персональных данных</a>', '<a href="licenses.html">Лицензии</a>'])}
    ${mail ? col('Контакты', [`<a href="${to}#report">Сообщить об ошибке</a>`, `<button type="button" id="footMail" class="notranslate" title="Скопировать адрес">${mail}</button>`], 'foot-mail') : ''}
  </div>
  <div class="foot-end notranslate">© ${new Date().getFullYear()} BullConvert</div>`;
  const copy = document.getElementById('footMail');
  if (copy) copy.onclick = async () => {
    try { await navigator.clipboard.writeText(mail); } catch { getSelection().selectAllChildren(copy); return; } // без доступа к буферу — выделяем адрес
    copy.textContent = document.documentElement.lang === 'en' ? 'Address copied' : 'Адрес скопирован';
    setTimeout(() => { copy.textContent = mail; }, 1500);
  };
  uiPalette.refresh();
}

document.addEventListener('DOMContentLoaded', () => {
  buildFooter();
  const el = (id) => document.getElementById(id);
  if (el('themeBtn')) el('themeBtn').onclick = () => uiTheme.toggle();
  if (el('paletteBtn')) { uiPalette.refresh(); el('paletteBtn').onclick = () => uiPalette.next(); }
  /* ---- меню шапки на телефоне: установка, язык, тема, цвет ---- */
  const more = el('moreBtn'), menu = el('navMore');
  if (more) {
    const show = (on) => { menu.classList.toggle('open', on); more.setAttribute('aria-expanded', String(on)); };
    more.onclick = () => show(!menu.classList.contains('open'));
    document.addEventListener('click', (e) => { if (!menu.contains(e.target) && !more.contains(e.target)) show(false); });
    document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && menu.classList.contains('open')) { show(false); more.focus(); } });
    // тему и цвет перебирают подряд — меню остаётся открытым
    menu.addEventListener('click', (e) => { if (!e.target.closest('#themeBtn, #paletteBtn')) show(false); });
  }
  const zone = el('drop'), list = el('list'), input = el('picker');
  if (!zone || !list || !input || typeof targetsFor !== 'function') return; // не главная страница
  const calm = matchMedia('(prefers-reduced-motion: reduce)');
  const go = (node, block = 'start') => node.scrollIntoView({ behavior: calm.matches ? 'auto' : 'smooth', block });

  /* ---- шаги: файл → формат → результат ---- */
  const steps = [...document.querySelectorAll('#steps li')];
  const refresh = () => {
    const rows = [...list.children];
    const done = rows.length > 0 && rows.every((r) => r.dataset.status === 'done');
    const now = !rows.length ? 0 : done ? 2 : 1;
    steps.forEach((s, i) => {
      s.dataset.s = i < now || done ? 'done' : i === now ? 'now' : 'next';
      if (i === now) s.setAttribute('aria-current', 'step'); else s.removeAttribute('aria-current');
    });
    document.body.classList.toggle('has-files', rows.length > 0);
  };
  new MutationObserver(refresh).observe(list, { childList: true, subtree: true, attributes: true, attributeFilter: ['data-status'] });
  refresh();

  /* ---- область загрузки: файл можно бросить в любое место окна ---- */
  const hasFiles = (e) => e.dataTransfer && [...e.dataTransfer.types].includes('Files');
  const free = () => !document.querySelector('dialog[open]'); // в открытых окнах — своё перетаскивание
  let depth = 0;
  const over = (on) => document.body.classList.toggle('dragging', on);
  window.addEventListener('dragenter', (e) => { if (hasFiles(e) && free()) { depth++; over(true); } });
  window.addEventListener('dragleave', (e) => { if (hasFiles(e) && --depth <= 0) { depth = 0; over(false); } });
  window.addEventListener('drop', (e) => {
    depth = 0; over(false);
    if (!hasFiles(e) || !free() || zone.contains(e.target)) return;
    zone.dispatchEvent(new DragEvent('drop', { dataTransfer: e.dataTransfer, cancelable: true }));
  });

  /* ---- выбор «из чего — во что» ---- */
  const TABS = [['doc', 'Документы и книги'], ['image', 'Фото'], ['data', 'Таблицы и данные'], ['media', 'Аудио и видео'], ['font', 'Шрифты'], ['cad', 'Чертежи']];
  const FIRST = ['pdf', 'docx', 'doc', 'pptx', 'epub', 'fb2', 'djvu', 'jpg', 'png', 'heic', 'webp', 'xlsx', 'csv', 'mp4', 'mp3'];
  const rank = (x) => { const i = FIRST.indexOf(x); return i < 0 ? 99 : i; };
  // Главные конвертации по спросу (/find, 22.12.2026): без поиска показываются только они, остальное — через поиск
  const MAIN = {
    doc: { pdf: ['docx', 'jpg', 'xlsx', 'pptx', 'spdf', 'gost'], docx: ['pdf', 'jpg', 'gost', 'odt', 'txt', 'fb2'], doc: ['docx', 'pdf', 'odt', 'rtf', 'txt'],
      djvu: ['pdf', 'docx', 'txt', 'jpg', 'fb2', 'epub'], pptx: ['pdf', 'jpg', 'png', 'docx', 'txt'], fb2: ['epub', 'pdf', 'docx', 'txt', 'rtf'],
      epub: ['pdf', 'fb2', 'docx', 'txt'], mobi: ['epub', 'pdf', 'fb2', 'docx'] },
    image: { jpg: ['pdf', 'png', 'webp', 'docx', 'ico'], png: ['jpg', 'pdf', 'ico', 'webp'], heic: ['jpg', 'png', 'pdf'],
      webp: ['jpg', 'png', 'gif', 'pdf'], svg: ['png', 'jpg', 'pdf', 'ico'], avif: ['jpg', 'png', 'webp'], psd: ['png', 'jpg', 'pdf'], tiff: ['pdf', 'jpg', 'png'] },
    data: { xlsx: ['pdf', 'csv', 'docx', 'xls', 'json', 'ods'], csv: ['xlsx', 'json', 'vcf', 'pdf', 'sql', 'xml'], xls: ['xlsx', 'pdf', 'csv', 'ods'],
      json: ['csv', 'xlsx', 'yaml', 'xml'], xml: ['xlsx', 'json', 'csv', 'pdf'], ods: ['xlsx', 'pdf', 'csv', 'xls'], vcf: ['csv', 'xlsx', 'pdf'], yaml: ['json', 'xml', 'csv'] },
    media: { mp4: ['mp3', 'gif', 'webm', 'mov', 'wav', 'frames'], mov: ['mp4', 'mp3', 'gif', 'webm'], mkv: ['mp4', 'mp3', 'webm', 'mov'],
      webm: ['mp4', 'mp3', 'gif', 'wav'], m4a: ['mp3', 'wav', 'ogg'], wav: ['mp3', 'm4a', 'ogg'], ogg: ['mp3', 'wav', 'm4a'], opus: ['mp3', 'wav', 'm4a'] },
    font: { ttf: ['woff', 'png', 'pdf'], otf: ['woff', 'png', 'pdf'], woff: ['ttf', 'png', 'pdf'] },
    cad: { dxf: ['pdf', 'png', 'svg', 'jpg'], dwg: ['pdf', 'dxf', 'jpg', 'png', 'cdw'], cdw: ['pdf', 'dwg', 'dxf', 'jpg', 'png', 'docx'],
      m3d: ['stl', 'step', 'pdf', 'png', 'igs'], frw: ['pdf', 'dwg', 'dxf', 'jpg'], spw: ['pdf', 'xlsx', 'docx'] },
  };
  // главные цели — в своём порядке, только те, что этот браузер умеет
  const mainTargets = (cat, from) => { const all = openTargets(cat, from), m = !guestLimit() && MAIN[cat] && MAIN[cat][from]; return m ? m.filter((t) => all.includes(t)) : all; };
  const moreChip = (n, q) => {
    const b = chip(`ещё ${n}`, 'map-chip more', () => { const f = el('mapSearch'); if (q) { f.value = q; f.dispatchEvent(new Event('input')); } f.focus(); });
    b.title = 'Остальные форматы — через поиск';
    return b;
  };
  const S = { cat: 'doc', from: 'pdf', q: '' };
  const sources = (cat) => {
    if (!CATEGORIES[cat]) return [];
    // КОМПАС и AutoCAD — только на компьютере владельца, остальным виден лишь DXF
    const pc = document.body.classList.contains('pc');
    return [...new Set(CATEGORIES[cat].in.map(canon))].filter((x) => (cat !== 'cad' || pc || x === 'dxf') && openTargets(cat, x).length)
      .sort((a, b) => rank(a) - rank(b));
  };
  const main = (c) => guestLimit() ? sources(c) : sources(c).filter((x) => !MAIN[c] || x in MAIN[c]).sort((a, b) => Object.keys(MAIN[c] || {}).indexOf(a) - Object.keys(MAIN[c] || {}).indexOf(b));
  const chip = (text, cls, on) => {
    const b = document.createElement('button');
    b.type = 'button'; b.className = cls; b.textContent = text; b.onclick = on;
    return b;
  };
  const drawTo = () => {
    const box = el('mapTo');
    box.replaceChildren();
    el('mapFromName').textContent = S.from ? S.from.toUpperCase() : '—';
    if (!S.from) return;
    const all = openTargets(S.cat, S.from), shown = S.q ? all : mainTargets(S.cat, S.from);
    shown.forEach((t, i) => {
      const full = targetLabel(t), b = chip(full.replace(/ \(.*\)$/, ''), 'map-chip to', () => pick(S.from, t));
      if (b.textContent !== full) b.title = full;
      b.style.setProperty('--i', i);
      box.append(b);
    });
    if (shown.length < all.length) box.append(moreChip(all.length - shown.length, S.from));
  };
  const draw = () => {
    const tabs = TABS.filter(([c]) => sources(c).length);
    el('mapTabs').replaceChildren(...tabs.map(([c, name]) => {
      const b = chip(name, 'map-tab', () => { S.cat = c; S.q = el('mapSearch').value = ''; S.from = main(c)[0]; draw(); });
      b.setAttribute('aria-pressed', String(!S.q && c === S.cat));
      return b;
    }));
    // поиск идёт по всем видам файлов сразу
    const found = S.q ? tabs.flatMap(([c]) => CATEGORIES[c].in.filter((x) => x.includes(S.q)).map((x) => [c, canon(x)])).filter(([c, x]) => sources(c).includes(x)) : main(S.cat).map((x) => [S.cat, x]);
    // такого исходного файла нет, но в этот формат можно перевести — показываем, из чего
    if (S.q && !found.length) for (const [c] of tabs) for (const x of sources(c)) if (openTargets(c, x).some((t) => t === S.q)) found.push([c, x]);
    const seen = new Set(), items = found.filter(([, x]) => !seen.has(x) && seen.add(x));
    if (S.q) items.sort((a, b) => (b[1] === S.q) - (a[1] === S.q) || rank(a[1]) - rank(b[1]));
    if (!items.some(([, x]) => x === S.from) || S.q) [S.cat, S.from] = items[0] || [S.cat, ''];
    el('mapFrom').replaceChildren(...items.map(([c, x]) => {
      const b = chip(x.toUpperCase(), 'map-chip', () => {
        S.cat = c; S.from = x;
        for (const o of el('mapFrom').children) o.setAttribute('aria-pressed', String(o === b));
        drawTo();
      });
      b.setAttribute('aria-pressed', String(x === S.from));
      return b;
    }));
    const rest = S.q ? 0 : sources(S.cat).length - items.length;
    if (rest > 0) el('mapFrom').append(moreChip(rest, ''));
    const zip = !items.length && ['zip', 'tar', 'gz', 'tgz'].includes(S.q);
    el('mapEmpty').hidden = items.length > 0 || zip;
    // посетителю: формат есть, но пока закрыт
    el('mapEmpty').textContent = guestLimit() && Object.values(CATEGORIES).some((c) => c.in.includes(S.q) || c.in.some((x) => targetsFor(catOf(x) || '', x).includes(S.q)))
      ? 'Этот формат появится чуть позже, после проверок.' : 'Такого формата нет. Попробуйте другое название.';
    el('mapZip').hidden = !zip;
    drawTo();
  };
  // формат запоминается так же, как при выборе в списке; дальше — обычное окно выбора файла
  let picking = false; // выбор файла начат из этого блока
  const pick = (from, to) => {
    rememberTarget(from, to);
    if (!IS_IOS) input.accept = CATEGORIES[S.cat].in.filter((x) => canon(x) === from).map((x) => '.' + x).join(',');
    picking = true;
    input.click();
  };
  const freeAccept = () => { picking = false; input.removeAttribute('accept'); };
  input.addEventListener('change', () => { if (picking) { freeAccept(); go(el('workCard')); } });
  input.addEventListener('cancel', freeAccept);
  zone.addEventListener('click', (e) => { if (e.target !== input) freeAccept(); }); // поле файла лежит внутри области
  zone.addEventListener('keydown', freeAccept, true);
  el('mapSearch').addEventListener('input', (e) => { S.q = e.target.value.trim().toLowerCase().replace(/^\./, ''); draw(); });
  draw();
  // компьютер владельца определяется чуть позже — тогда добавляются чертежи КОМПАС
  const access = () => ['pc', 'limited'].filter((k) => document.body.classList.contains(k)).join();
  let pc = access();
  new MutationObserver(() => { const now = access(); if (now !== pc) { pc = now; draw(); } }).observe(document.body, { attributes: true, attributeFilter: ['class'] });

  /* ---- карточки под рабочей областью ---- */
  el('goOffline').onclick = () => { const s = document.querySelector('details.settings'); s.open = true; go(el('offlineBtn'), 'center'); el('offlineBtn').focus({ preventScroll: true }); };
  el('goTools').onclick = () => el('toolsBtn').click();

  /* ---- «Сообщить об ошибке»: письмо пишет и отправляет сам человек, сайт ничего не передаёт ---- */
  /* ---- ссылки внизу сайта: #pdf-docx, #tools, #report ---- */
  const follow = (hash, click) => {
    if (hash === '#tools') { el('toolsBtn').click(); return true; }
    if (hash === '#report') { if (canReport()) openReport(); return true; }
    const [, from, t] = /^#([a-z0-9]+)-([a-z0-9]+)$/.exec(hash) || [];
    const cat = from && Object.keys(CATEGORIES).find((c) => sources(c).includes(from) && openTargets(c, from).includes(t));
    if (!cat) return false;
    S.q = el('mapSearch').value = ''; S.cat = cat; S.from = from; draw();
    // окно выбора файла браузер открывает только по нажатию; со страниц документов приходим к области загрузки
    if (click) pick(from, t); else { rememberTarget(from, t); go(el('workCard')); }
    return true;
  };
  el('foot').addEventListener('click', (e) => { const a = e.target.closest('a[href^="#"]'); if (a && follow(a.hash, true)) e.preventDefault(); });
  if (location.hash && follow(location.hash, false)) history.replaceState(null, '', location.pathname + location.search);
});

const canReport = () => typeof SITE_CONFIG !== 'undefined' && /^[^\s@<>?&]+@[^\s@<>?&]+$/.test(SITE_CONFIG.feedbackEmail || '');
/** Окно письма; для строки с ошибкой подставляются форматы, размер и текст ошибки — без имени файла */
async function openReport(item) {
  const el = (id) => document.getElementById(id), to = SITE_CONFIG.feedbackEmail;
  let ver = '';
  try { ver = ((await caches.keys()).find((k) => /^bc-v\d+-shell$/.test(k)) || '').replace('-shell', ''); } catch { /* нет кэша — без версии */ }
  const what = item ? [`Конвертация: ${(item.ext || '?').toUpperCase()} → ${(item.target || '?').toUpperCase()}, ${formatSize(item.file.size)}`, `Ошибка: ${String(item.error || '').split(item.file.name).join('(файл)')}`] : ['Конвертация: '];
  el('reportText').value = ['Что случилось: ', '', ...what, '', `Версия: ${ver || '—'}`, `Устройство: ${navigator.userAgent}`].join('\n');
  el('reportMail').textContent = to;
  el('reportCopy').textContent = 'Скопировать адрес и текст';
  // почта в браузере: у многих на компьютере программа для писем не настроена, и mailto открывает пустой Outlook
  const WEB = { gmail: ['https://mail.google.com/mail/?view=cm&fs=1', 'to', 'su'], yandex: ['https://mail.yandex.ru/compose?x=1', 'to', 'subject'], mailru: ['https://e.mail.ru/compose/?x=1', 'to', 'subject'] };
  for (const b of document.querySelectorAll('#reportWays [data-mail]')) b.onclick = () => {
    const enc = encodeURIComponent, subject = enc('BullConvert: ошибка'), text = el('reportText').value, web = WEB[b.dataset.mail];
    if (web) window.open(`${web[0]}&${web[1]}=${enc(to)}&${web[2]}=${subject}&body=${enc(text)}`, '_blank', 'noopener,noreferrer');
    else location.href = `mailto:${to}?subject=${subject}&body=${enc(text.replace(/\n/g, '\r\n'))}`;
  };
  el('reportCopy').onclick = async () => {
    try { await navigator.clipboard.writeText(`${to}\n\n${el('reportText').value}`); el('reportCopy').textContent = 'Скопировано'; }
    catch { el('reportText').select(); document.execCommand('copy'); el('reportCopy').textContent = 'Текст скопирован'; }
  };
  el('reportDlg').showModal();
  el('reportText').focus(); el('reportText').setSelectionRange(15, 15);
}
