'use strict';
/* Политика и Согласие: содержание, номера пунктов, подписи в таблицах. Сам текст не меняется; без скрипта страница читается как обычно. */
(() => {
  const doc = document.getElementById('doc');
  // номер в начале заголовка или пункта — отдельным элементом
  const splitNum = (el, re) => {
    const t = el.firstChild, m = t && t.nodeType === 3 && re.exec(t.data);
    if (!m) return '';
    const s = document.createElement('span');
    s.className = 'num'; s.textContent = m[1];
    t.data = t.data.slice(m[1].length);
    el.prepend(s);
    return m[1];
  };
  for (const p of doc.querySelectorAll(':scope > p')) if (splitNum(p, /^(\d+\.\d+\.)\s/)) p.classList.add('clause');
  for (const table of doc.querySelectorAll('table')) {
    const names = [...table.querySelectorAll('th')].map((x) => x.textContent);
    for (const tr of table.rows) [...tr.cells].forEach((c, i) => { if (c.tagName === 'TD') c.dataset.label = names[i] || ''; });
  }

  const toc = document.createElement('details'), nav = document.createElement('nav'), title = document.createElement('summary');
  toc.className = 'toc'; title.textContent = 'Содержание'; nav.setAttribute('aria-label', 'Содержание');
  const links = new Map();
  for (const h of doc.querySelectorAll(':scope > h2')) {
    const text = h.textContent.trim(), num = splitNum(h, /^(\d+\.)\s/);
    if (!h.id) h.id = 's' + parseInt(num, 10);
    const a = document.createElement('a'), n = document.createElement('span');
    a.href = '#' + h.id; n.textContent = num;
    a.append(n, text.slice(num.length).trim());
    nav.append(a); links.set(h, a);
  }
  toc.append(title, nav);
  doc.before(toc);
  doc.parentElement.classList.add('has-toc');

  // на широком экране содержание всегда раскрыто, на телефоне — по нажатию
  const narrow = matchMedia('(max-width: 860px)');
  const fit = () => { toc.open = !narrow.matches; };
  narrow.addEventListener('change', fit); fit();
  title.addEventListener('click', (e) => { if (!narrow.matches) e.preventDefault(); });
  nav.addEventListener('click', (e) => { if (narrow.matches && e.target.closest('a')) toc.open = false; });

  // отметка раздела, который сейчас читают
  const heads = [...links.keys()];
  let wait = 0;
  const mark = () => {
    wait = 0;
    const end = innerHeight + scrollY >= doc.getBoundingClientRect().bottom + scrollY;
    const now = end ? heads[heads.length - 1] : heads.filter((h) => h.getBoundingClientRect().top < innerHeight * 0.3).pop();
    for (const [h, a] of links) if (h === now) a.setAttribute('aria-current', 'true'); else a.removeAttribute('aria-current');
  };
  addEventListener('scroll', () => { wait = wait || requestAnimationFrame(mark); }, { passive: true });
  mark();
  const target = location.hash && document.getElementById(location.hash.slice(1));
  if (target) target.scrollIntoView();
})();
