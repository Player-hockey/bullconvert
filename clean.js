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
            else if (k === 'data-bcimg') ok = tag === 'img' && /^p\d{1,6}$/.test(a.value); // наша метка: фото страницы PDF лежит отдельно (stashImage)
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

/* ---------------------------------------------------------------------
   Архивы-«бомбы»: крошечный файл, который распаковывается в десятки гигабайт.
   Считаем то, что распаковалось на самом деле, и останавливаемся на пределе.
   --------------------------------------------------------------------- */

const MB = 1024 * 1024;
const SMALL_DEVICE = /Android|iPhone|iPad|iPod/i.test(navigator.userAgent) || (navigator.maxTouchPoints > 1 && /Macintosh/.test(navigator.userAgent));
// архив: 2 ГБ и 10 000 файлов (телефон — 500 МБ); документ: 1 ГБ (телефон — 300 МБ).
// Большой честный архив проходит: можно втрое больше размера самого файла.
const ZIP_LIMITS = { archive: (SMALL_DEVICE ? 500 : 2048) * MB, doc: (SMALL_DEVICE ? 300 : 1024) * MB, files: 10000 };

class TooBigError extends Error {}
const tooBig = (budget) => new TooBigError(budget.files === Infinity
  ? 'Файл внутри слишком большой: после распаковки он займёт всю память. Возможно, это файл-ловушка.'
  : 'Архив слишком большой: распакуйте его на компьютере и добавьте нужные файлы. Если сам архив маленький, это может быть ловушка.');

/** Запас на распаковку. Для вложенных архивов передаётся один и тот же */
const zipBudget = (size, archive) => ({ left: Math.max(archive ? ZIP_LIMITS.archive : ZIP_LIMITS.doc, size * 3), files: archive ? ZIP_LIMITS.files : Infinity });
function takeBytes(budget, n) { budget.left -= n; if (budget.left < 0) throw tooBig(budget); }
function takeFile(budget) { if (--budget.files < 0) throw tooBig(budget); }

/** JSZip: каждое чтение из загруженного ZIP идёт под счётчиком (options.budget — общий запас) */
function guardJSZip(JSZip) {
  const load = JSZip.prototype.loadAsync;
  JSZip.prototype.loadAsync = async function (data, options) {
    const zip = await load.call(this, data, options);
    const budget = (options && options.budget) || zipBudget(data.size ?? data.byteLength ?? data.length ?? 0, false);
    for (const entry of Object.values(zip.files)) {
      if (entry.dir) continue;
      let counted = 0; // повторное чтение той же записи второй раз не считаем
      entry.async = (type, onUpdate) => new Promise((resolve, reject) => {
        const stream = entry.internalStream(type);
        let seen = 0;
        stream.on('data', (chunk) => {
          seen += chunk.length;
          if (seen <= counted) return;
          const add = seen - counted; counted = seen;
          try { takeBytes(budget, add); } catch (e) { stream.pause(); reject(e); }
        });
        stream.accumulate(onUpdate).then(resolve, reject);
      });
    }
    return zip;
  };
}

/** Размер содержимого ZIP по его оглавлению. Не ZIP — 0; оглавление необычное (Zip64, сдвиг) — null */
async function zipDeclaredSize(file) {
  if (file.size < 22) return 0;
  const sig = new Uint8Array(await file.slice(0, 4).arrayBuffer());
  const zip = sig[0] === 0x50 && sig[1] === 0x4b;
  const tail = new DataView(await file.slice(Math.max(0, file.size - 65557)).arrayBuffer());
  let e = tail.byteLength - 22;
  while (e >= 0 && tail.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) return zip ? null : 0;
  const size = tail.getUint32(e + 12, true), start = tail.getUint32(e + 16, true);
  if (!zip || size === 0xFFFFFFFF || start === 0xFFFFFFFF || start + size !== file.size - tail.byteLength + e) return null;
  const dir = new DataView(await file.slice(start, start + size).arrayBuffer());
  let total = 0, o = 0;
  while (o + 46 <= dir.byteLength && dir.getUint32(o, true) === 0x02014b50) {
    const n = dir.getUint32(o + 24, true);
    if (n === 0xFFFFFFFF) return null;
    total += n;
    o += 46 + dir.getUint16(o + 28, true) + dir.getUint16(o + 30, true) + dir.getUint16(o + 32, true);
  }
  return o === dir.byteLength ? total : null;
}

const ZIP_DOCS = new Set(['docx', 'docm', 'dotx', 'xlsx', 'xlsm', 'pptx', 'pptm', 'ppsx', 'odt', 'ods', 'odp', 'epub', 'doc', 'xls', 'ppt']);
/** Документ перед чтением: оглавлению верим, только если оно обычное, иначе распаковываем под счётчиком */
async function guardZipFile(file) {
  const declared = await zipDeclaredSize(file);
  if (declared !== null) { takeBytes(zipBudget(file.size, false), declared); return; }
  if (!ZIP_DOCS.has(extOf(file.name || ''))) return;
  await loadLib('jszip');
  let zip;
  try { zip = await JSZip.loadAsync(file); } catch { return; } // не читается и дальше — ошибку покажет сама конвертация
  for (const entry of Object.values(zip.files)) if (!entry.dir) await entry.async('uint8array');
}
