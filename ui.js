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
      for (const img of document.querySelectorAll('.brand img')) img.src = logo;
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

document.addEventListener('DOMContentLoaded', () => {
  const el = (id) => document.getElementById(id);
  if (el('themeBtn')) el('themeBtn').onclick = () => uiTheme.toggle();
  if (el('paletteBtn')) { uiPalette.refresh(); el('paletteBtn').onclick = () => uiPalette.next(); }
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

  /* ---- область загрузки: мягкий свет за указателем, файл можно бросить в любое место окна ---- */
  zone.addEventListener('pointermove', (e) => {
    const r = zone.getBoundingClientRect();
    zone.style.setProperty('--mx', `${e.clientX - r.left}px`);
    zone.style.setProperty('--my', `${e.clientY - r.top}px`);
  });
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
  const S = { cat: 'doc', from: 'pdf', q: '' };
  const sources = (cat) => {
    if (!CATEGORIES[cat]) return [];
    // КОМПАС и AutoCAD — только на компьютере владельца, остальным виден лишь DXF
    const pc = document.body.classList.contains('pc');
    return [...new Set(CATEGORIES[cat].in.map(canon))].filter((x) => (cat !== 'cad' || pc || x === 'dxf') && openTargets(cat, x).length)
      .sort((a, b) => rank(a) - rank(b));
  };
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
    openTargets(S.cat, S.from).forEach((t, i) => {
      const full = targetLabel(t), b = chip(full.replace(/ \(.*\)$/, ''), 'map-chip to', () => pick(S.from, t));
      if (b.textContent !== full) b.title = full;
      b.style.setProperty('--i', i);
      box.append(b);
    });
  };
  const draw = () => {
    const tabs = TABS.filter(([c]) => sources(c).length);
    el('mapTabs').replaceChildren(...tabs.map(([c, name]) => {
      const b = chip(name, 'map-tab', () => { S.cat = c; S.q = el('mapSearch').value = ''; S.from = sources(c)[0]; draw(); });
      b.setAttribute('aria-pressed', String(!S.q && c === S.cat));
      return b;
    }));
    // поиск идёт по всем видам файлов сразу
    const found = S.q ? tabs.flatMap(([c]) => CATEGORIES[c].in.filter((x) => x.includes(S.q)).map((x) => [c, canon(x)])).filter(([c, x]) => sources(c).includes(x)) : sources(S.cat).map((x) => [S.cat, x]);
    // такого исходного файла нет, но в этот формат можно перевести — показываем, из чего
    if (S.q && !found.length) for (const [c] of tabs) for (const x of sources(c)) if (openTargets(c, x).some((t) => t === S.q)) found.push([c, x]);
    const seen = new Set(), items = found.filter(([, x]) => !seen.has(x) && seen.add(x)).sort((a, b) => (b[1] === S.q) - (a[1] === S.q) || rank(a[1]) - rank(b[1]));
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
  el('goPrivacy').onclick = () => go(el('privacy'));
  el('goOffline').onclick = () => { const s = document.querySelector('details.settings'); s.open = true; go(el('offlineBtn'), 'center'); el('offlineBtn').focus({ preventScroll: true }); };
  el('goTools').onclick = () => el('toolsBtn').click();
});
