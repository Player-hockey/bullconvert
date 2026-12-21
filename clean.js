'use strict';

/* =====================================================================
   BullConvert — очистка чужих документов.
   HTML, Markdown, книги и письма могут нести свой код (onerror, javascript: …).
   Всё, что получено из файла, проходит здесь ДО первой вставки в страницу.
   Правило: пропускаем только известное безопасное, остальное убираем.
   ===================================================================== */

const CLEAN_TAGS = new Set(('a abbr address article aside b bdi bdo big blockquote br caption center cite code col colgroup dd del details dfn dir div dl dt em ' +
  'figcaption figure font footer h1 h2 h3 h4 h5 h6 header hgroup hr i img input ins kbd li main mark menu nav ol p picture pre q rp rt ruby s samp section small span ' +
  'strike strong sub summary sup table tbody td tfoot th thead time tr tt u ul var wbr').split(' '));
// убираются вместе с содержимым; прочие незнакомые теги снимаются, а текст внутри остаётся
const CLEAN_DROP = new Set(('script style link meta base title head template noscript iframe frame frameset noframes object embed applet param audio video source track canvas ' +
  'textarea select option optgroup datalist xmp plaintext noembed listing dialog portal fencedframe').split(' '));
const CLEAN_ATTRS = new Set(('abbr align alt bgcolor border cellpadding cellspacing cite class color colspan datetime dir face headers height hspace id lang nowrap open ' +
  'reversed rowspan rules scope size span start style title valign value vspace width').split(' '));
const CLEAN_MATH = new Set(('math mi mn mo ms mtext mspace mrow mfrac msqrt mroot mstyle merror mpadded mphantom mfenced menclose msub msup msubsup munder mover munderover ' +
  'mmultiscripts mprescripts none mtable mtr mtd mlabeledtr semantics annotation').split(' '));
const CLEAN_MATH_ATTRS = new Set(('accent accentunder align bevelled close columnalign columnspacing columnspan depth dir display displaystyle fence form frame height ' +
  'largeop linebreak linethickness lspace mathbackground mathcolor mathsize mathvariant maxsize minsize movablelimits notation numalign open rowalign rowspacing rowspan rspace ' +
  'scriptlevel separator separators stretchy symmetric voffset width').split(' '));
const HTML_NS = 'http://www.w3.org/1999/xhtml', MATH_NS = 'http://www.w3.org/1998/Math/MathML', SVG_NS = 'http://www.w3.org/2000/svg';

/** Адрес без скрытых знаков: «java\tscript:» браузер читает как «javascript:» */
const cleanUrl = (u) => String(u || '').replace(/[\u0000-\u0020\u007f-\u00a0\u200b-\u200f\u2028\u2029\ufeff]/g, '');
const cleanScheme = (u) => (/^([a-z][a-z0-9+.-]*):/i.exec(cleanUrl(u)) || ['', ''])[1].toLowerCase();
const linkOk = (u) => ['', 'http', 'https', 'mailto', 'tel'].includes(cleanScheme(u));
const imageOk = (u) => ['', 'http', 'https', 'blob'].includes(cleanScheme(u)) || /^data:image\/[\w.+-]+[;,]/i.test(cleanUrl(u));

/** Оформление: без загрузки чужих адресов и без перекрытия страницы */
function cleanStyle(css) {
  if (/\\|\/\*/.test(css)) return ''; // обходные записи («u\72l(») целиком
  return css.split(';').filter((d) => !/url\s*\(|image-set|expression|@import|behavior|-moz-binding|position\s*:|z-index\s*:/i.test(d)).join(';');
}

/** Векторный рисунок внутри текста → обычная картинка: в картинке код не выполняется. Мелкие значки пропускаем. */
function svgAsImage(svg, doc) {
  const num = (v) => (/^\s*[\d.]+(px)?\s*$/.test(v || '') ? parseFloat(v) : 0);
  const box = (svg.getAttribute('viewBox') || '').trim().split(/[\s,]+/).map(Number);
  const w = num(svg.getAttribute('width')) || box[2] || 0, h = num(svg.getAttribute('height')) || box[3] || 0;
  if (!(w >= 64 && h >= 32)) return null;
  svg.setAttribute('width', w); svg.setAttribute('height', h);
  const img = doc.createElement('img');
  img.setAttribute('src', 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(new XMLSerializer().serializeToString(svg)));
  img.setAttribute('width', Math.round(w)); img.setAttribute('height', Math.round(h));
  return img;
}

/** Чужой HTML → безопасный HTML. Разбор идёт в отдельном «спящем» документе: в нём ничего не загружается и не выполняется. */
function cleanHtml(html) {
  const doc = new DOMParser().parseFromString('<!doctype html><body>' + html, 'text/html');
  const walk = (parent) => {
    for (let n = parent.firstChild; n;) {
      let next = n.nextSibling;
      if (n.nodeType === 1) {
        const tag = n.localName, ns = n.namespaceURI, inMath = parent.namespaceURI === MATH_NS;
        if (ns === SVG_NS && tag === 'svg' && !inMath) {
          const img = svgAsImage(n, doc);
          if (img) n.replaceWith(img); else n.remove();
        } else if (ns === MATH_NS && CLEAN_MATH.has(tag) && (tag === 'math' || inMath)) {
          for (const a of [...n.attributes]) if (!CLEAN_MATH_ATTRS.has(a.name.toLowerCase())) n.removeAttributeNode(a);
          walk(n);
        } else if (ns === HTML_NS && tag === 'meta' && !inMath && /^[\d.,-]{1,200}$/.test(n.getAttribute('data-bc-page') || '')) {
          for (const a of [...n.attributes]) if (a.name !== 'data-bc-page') n.removeAttribute(a.name); // наша метка: размер листа и поля из PDF
        } else if (ns !== HTML_NS || inMath || CLEAN_DROP.has(tag)) {
          n.remove(); // чужие пространства имён и HTML внутри формул — известный способ обойти очистку
        } else if (!CLEAN_TAGS.has(tag) || (tag === 'input' && n.getAttribute('type') !== 'checkbox')) {
          const first = n.firstChild; // незнакомый тег снимаем, содержимое проверяем на его месте
          while (n.firstChild) parent.insertBefore(n.firstChild, n);
          n.remove();
          if (first) next = first;
        } else {
          for (const a of [...n.attributes]) {
            const k = a.name.toLowerCase();
            let ok = CLEAN_ATTRS.has(k);
            if (k === 'href') ok = tag === 'a' && linkOk(a.value);
            else if (k === 'name') ok = tag === 'a';
            else if (k === 'src') ok = tag === 'img' && imageOk(a.value);
            else if (k === 'type') ok = tag === 'input' || tag === 'ol' || tag === 'ul' || tag === 'li';
            else if (k === 'checked' || k === 'disabled') ok = tag === 'input';
            // id, занятый самой страницей, подменил бы её кнопку в редакторе
            else if (k === 'id') ok = !document.getElementById(a.value);
            else if (k === 'style') { const s = cleanStyle(a.value); ok = !!s.trim(); if (ok && s !== a.value) n.setAttribute('style', s); }
            if (!ok) n.removeAttribute(a.name);
          }
          walk(n);
        }
      } else if (n.nodeType !== 3) n.remove(); // комментарии и прочее
      n = next;
    }
  };
  walk(doc.body);
  return doc.body.innerHTML;
}
