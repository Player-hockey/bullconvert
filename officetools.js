'use strict';

/* =====================================================================
   BullConvert — правка файлов Word, Excel и PowerPoint в «Инструментах».
   Меняется сам файл (его внутренний XML), а не его копия, собранная заново:
   оформление, колонтитулы, рисунки и формулы остаются как были.
   Здесь: общая часть, Word, «Найти и заменить». Excel и PowerPoint — officetools2.js.
   ===================================================================== */

const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';

/** Файл Office как набор частей: xml(путь) — разобранная часть, touch(путь) — «изменена», blob() — готовый файл */
async function openOffice(file) {
  await loadLib('jszip');
  let zip;
  try { zip = await JSZip.loadAsync(file); }
  catch { throw new Error(`«${file.name}» не открывается: файл повреждён, защищён паролем или это другой формат.`); }
  const cache = new Map(), dirty = new Set();
  const pkg = {
    zip, dirty,
    async xml(path) {
      if (cache.has(path)) return cache.get(path);
      const f = zip.file(path);
      let doc = null;
      if (f) {
        doc = new DOMParser().parseFromString(await f.async('string'), 'application/xml');
        if (doc.getElementsByTagName('parsererror').length) throw new Error(`«${file.name}»: повреждена внутренняя часть ${path}.`);
      }
      cache.set(path, doc);
      return doc;
    },
    touch(path) { dirty.add(path); },
    remove(path) { zip.remove(path); cache.delete(path); dirty.delete(path); },
    /** связи части: Id → { target, type, el } */
    async rels(path) {
      const dir = dirOf(path), p = `${dir ? dir + '/' : ''}_rels/${path.split('/').pop()}.rels`;
      const doc = await pkg.xml(p), out = {};
      if (doc) for (const r of doc.getElementsByTagNameNS('*', 'Relationship')) {
        out[r.getAttribute('Id')] = { el: r, type: r.getAttribute('Type') || '', target: r.getAttribute('TargetMode') === 'External' ? null : resolvePath(dir, r.getAttribute('Target') || '') };
      }
      return out;
    },
    async blob() {
      for (const p of dirty) {
        const s = new XMLSerializer().serializeToString(cache.get(p)).replace(/^<\?xml[^>]*\?>\s*/, '');
        zip.file(p, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + s);
      }
      return zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: file.type || 'application/octet-stream' });
    },
  };
  return pkg;
}

const kids = (el, name) => (el ? [...el.children].filter((c) => c.localName === name) : []);
const kid = (el, name) => (el ? [...el.children].find((c) => c.localName === name) || null : null);
const ownPara = (el, stop) => { let p = el.parentNode; while (p && p.localName !== stop) p = p.parentNode; return p; };

/* ---------- замена текста, разорванного на куски с разным оформлением ---------- */

/** Текст абзаца кусками: [{ node, text }]; перенос строки и табуляция — куски без узла текста */
function textPieces(p) {
  const out = [];
  const walk = (el) => {
    for (const c of el.children) {
      const n = c.localName;
      if (n === 'p' || n === 'del' || n === 'instrText' || n === 'rPh' || n === 'pPr' || n === 'rPr') continue;
      if (n === 't') out.push({ node: c, text: c.textContent });
      else if (n === 'br' || n === 'tab' || n === 'cr') out.push({ brk: c, text: n === 'tab' ? '\t' : '↵' });
      else walk(c);
    }
  };
  walk(p);
  return out;
}

function setT(node, text) {
  node.textContent = text;
  // пробелы по краям Word и Excel сохраняют только с этой отметкой (в PowerPoint она не нужна)
  if (node.namespaceURI !== NS_A && /^\s|\s$/.test(text)) node.setAttributeNS(XML_NS, 'xml:space', 'preserve');
}

/** Заменить символы [from, to) на text; новое получает оформление того места, где начиналась замена */
function spliceText(pieces, from, to, text) {
  let pos = 0, placed = false;
  const put = (x, i) => { placed = true; x.text = x.text.slice(0, i) + text + x.text.slice(i); setT(x.node, x.text); };
  for (const x of pieces) {
    const a = pos, b = pos + x.text.length;
    pos = b;
    const s = Math.max(from, a), e = Math.min(to, b);
    if (x.brk) { if (e > s) { x.brk.remove(); x.text = ''; } continue; }
    if (e > s) {
      x.text = x.text.slice(0, s - a) + (placed ? '' : text) + x.text.slice(e - a);
      placed = true;
      setT(x.node, x.text);
    }
  }
  if (placed || !text) return placed || !text;
  // чистая вставка: предпочитаем кусок, который заканчивается в этой точке
  pos = 0;
  let next = null;
  for (const x of pieces) {
    const a = pos, b = pos + x.text.length;
    pos = b;
    if (x.brk) continue;
    if (from > a && from <= b) { put(x, from - a); return true; }
    if (from === a && !next) next = x;
  }
  if (next) put(next, 0);
  return placed;
}

const escRe = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/** Правила замены: [{ find, to }] → готовые регулярные выражения */
function buildRules(pairs, { matchCase, whole }) {
  return pairs.filter((p) => p.find).map((p) => {
    // пробел в запросе находит и неразрывный пробел
    const src = escRe(p.find).replace(/ /g, '[ \\u00a0]');
    return { to: p.to, re: new RegExp(whole ? `(?<![\\p{L}\\p{N}_])${src}(?![\\p{L}\\p{N}_])` : src, matchCase ? 'gu' : 'giu') };
  });
}

function replaceInPara(p, rules) {
  let n = 0;
  for (const r of rules) {
    const pieces = textPieces(p);
    const found = [...pieces.map((x) => x.text).join('').matchAll(r.re)];
    for (const m of found.reverse()) { spliceText(pieces, m.index, m.index + m[0].length, r.to); n++; }
  }
  return n;
}

/** «Найти и заменить» в одном файле. Возвращает { blob, count, skipped } */
async function replaceInOffice(file, rules) {
  const ext = extOf(file.name);
  const pkg = await openOffice(file);
  const paths = Object.keys(pkg.zip.files);
  let count = 0, skipped = 0;
  if (ext === 'docx' || ext === 'docm' || ext === 'pptx') {
    const word = ext !== 'pptx';
    const re = word ? /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/ : /^ppt\/(slides|notesSlides)\/[^/]+\.xml$/;
    for (const path of paths.filter((p) => re.test(p))) {
      const doc = await pkg.xml(path);
      let here = 0;
      for (const p of doc.getElementsByTagNameNS(word ? NS_W : NS_A, 'p')) {
        const n = replaceInPara(p, rules);
        // надписи Word хранит дважды (для новых и старых версий) — считаем один раз
        let dup = p.parentNode;
        while (dup && dup.localName !== 'Fallback') dup = dup.parentNode;
        if (n) { here = 1; if (!dup) count += n; }
      }
      if (here) pkg.touch(path);
    }
  } else if (ext === 'xlsx' || ext === 'xlsm') {
    ({ count, skipped } = await replaceInXlsx(pkg, rules));
  } else throw new Error('Поддерживаются DOCX, XLSX и PPTX. Старые DOC, XLS и PPT сначала переведите в новый формат конвертером.');
  return { blob: count ? await pkg.blob() : null, count, skipped };
}

/* ============================ Общий вид вкладок ============================ */

const OFFICE_TABS = {}; // tab → { render, load }

function officePicker(id, accept, label, hint, multiple = false) {
  return `<p class="muted">${hint}</p><div class="tool-drop" id="${id}Drop">${filePickerHtml(id, accept, multiple, label)}</div><div class="tool-msg" id="toolMsg"></div>`;
}
function bindOfficePicker(id, onFiles) {
  $(id).onchange = (e) => { if (e.target.files.length) onFiles([...e.target.files]); };
  bindDrop($(id + 'Drop'), onFiles);
}
function officeActions(st) {
  return `<div class="tool-actions"><button class="btn primary" id="ofSave">Сохранить файл</button>
    <button class="btn" id="ofToList" title="Добавить исправленный файл в список, чтобы перевести его, например, в PDF">В список для конвертации</button>
    <button class="btn ghost" id="ofReset">Отменить все правки</button>
    <button class="btn ghost" id="ofClose">Другой файл</button></div>
    <div class="tool-msg" id="toolMsg"></div>${st.note ? `<p class="muted">${escapeHtml(st.note)}</p>` : ''}`;
}
/** Кнопки под редактором: build() возвращает готовый файл */
function bindOfficeActions(tab, st, build) {
  const make = async () => {
    toolMsg('Сохраняю…');
    const blob = await build();
    return new File([blob], `${st.base} (правка).${st.ext}`, { type: MIME[st.ext] || blob.type });
  };
  const run = (id, fn) => { $(id).onclick = async () => { $(id).disabled = true; try { await fn(); } catch (e) { console.error(e); toolMsg(e.message, 'err'); } finally { if ($(id)) $(id).disabled = false; } }; };
  run('ofSave', async () => { const f = await make(); st.changed = false; download({ blob: f, name: f.name }); toolMsg(`Готово: «${f.name}», ${formatSize(f.size)}. Исходный файл не изменён.`, 'ok'); });
  run('ofToList', async () => { const f = await make(); st.changed = false; statsTool(tab); $('toolsDlg').close(); await addFiles([f]); });
  run('ofReset', async () => { if (st.changed && !confirm('Отменить все правки и вернуть файл как был?')) return; await OFFICE_TABS[tab].load(st.file); });
  run('ofClose', async () => { if (st.changed && !confirm('Есть несохранённые правки. Закрыть файл без сохранения?')) return; T[tab] = null; switchTab(tab); });
}

/** Старые и чужие форматы сначала переводятся в формат Office (оформление при этом может упроститься) */
async function toOfficeFormat(file, native, target) {
  const ext = extOf(file.name);
  if (native.includes(ext)) return { file, ext, note: '' };
  toolMsg(`Перевожу ${ext.toUpperCase()} в ${target.toUpperCase()}…`);
  const blob = await convertFileTo(file, target, (s) => toolMsg(s));
  return { file: new File([blob], `${baseOf(file.name)}.${target}`, { type: MIME[target] }), ext: target,
    note: `Файл ${ext.toUpperCase()} переведён в ${target.toUpperCase()}: сложное оформление могло упроститься. Сохранится как ${target.toUpperCase()}.` };
}

/** Открытие файла во вкладке-редакторе: ошибки — в строку сообщений */
async function officeLoad(tab, file, fn) {
  if (T[tab] && T[tab].changed && T[tab].file !== file && !confirm('Есть несохранённые правки в открытом файле. Открыть другой?')) return;
  T[tab] = null;
  switchTab(tab);
  toolMsg('Открываю файл…');
  try { T[tab] = await fn(); if (T.tab === tab) switchTab(tab); }
  catch (e) { console.error(e); if (T.tab === tab) toolMsg(e.message, 'err'); }
}

/* ============================ Word: правка текста ============================ */

const WORD_RPR = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden',
  'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'];
const WORD_PPR = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
  'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
  'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'];
const wVal = (el) => (el ? el.getAttributeNS(NS_W, 'val') : null);
const wOn = (el) => (el ? !['0', 'false', 'off'].includes(wVal(el) || '') : undefined);

/** Свойство внутри rPr/pPr на своём месте: порядок элементов в Word строгий */
function wSetProp(pr, order, name, val) {
  let el = kid(pr, name);
  if (!el) {
    el = pr.ownerDocument.createElementNS(NS_W, 'w:' + name);
    const at = order.indexOf(name);
    pr.insertBefore(el, [...pr.children].find((c) => { const i = order.indexOf(c.localName); return i < 0 || i > at; }) || null);
  }
  for (const a of [...el.attributes]) if (a.namespaceURI === NS_W) el.removeAttributeNode(a);
  el.setAttributeNS(NS_W, 'w:val', val);
}

/** Как выглядит текст: свойства из стилей и самого куска */
function wRunLook(rPr, base) {
  const o = { ...base };
  if (!rPr) return o;
  for (const [k, n] of [['b', 'b'], ['i', 'i'], ['s', 'strike']]) { const v = wOn(kid(rPr, n)); if (v !== undefined) o[k] = v; }
  const u = wVal(kid(rPr, 'u')), c = wVal(kid(rPr, 'color')), z = wVal(kid(rPr, 'sz')), h = wVal(kid(rPr, 'highlight')), va = wVal(kid(rPr, 'vertAlign'));
  if (u) o.u = u !== 'none';
  if (c) o.color = c === 'auto' ? '' : '#' + c;
  if (z) o.sz = z / 2;
  if (h) o.hl = h === 'none' ? '' : h;
  if (va) o.va = va;
  return o;
}
function applyLook(el, o) {
  el.style.fontWeight = o.b ? '700' : '400';
  el.style.fontStyle = o.i ? 'italic' : 'normal';
  el.style.textDecoration = [o.u && 'underline', o.s && 'line-through'].filter(Boolean).join(' ') || 'none';
  el.style.color = o.color || '';
  el.style.background = { green: '#00ff00', darkYellow: '#808000', lightGray: '#c0c0c0' }[o.hl] || o.hl || '';
  el.style.fontSize = o.sz ? `${Math.min(36, Math.max(8, o.sz)) * 1.333}px` : '';
  el.style.verticalAlign = o.va === 'superscript' ? 'super' : o.va === 'subscript' ? 'sub' : '';
}

async function loadWordEdit(src) {
  await officeLoad('wedit', src, async () => {
    const { file, ext, note } = await toOfficeFormat(src, ['docx', 'docm'], 'docx');
    const pkg = await openOffice(file);
    const main = Object.values(await pkg.rels('')).find((r) => /\/officeDocument$/.test(r.type));
    const path = (main && main.target) || 'word/document.xml';
    const doc = await pkg.xml(path);
    const body = doc && doc.getElementsByTagNameNS(NS_W, 'body')[0];
    if (!body) throw new Error('Это не документ Word.');
    const st = { file: src, base: baseOf(src.name), ext, note, pkg, path, doc, changed: false, dirty: new Set(), removed: [], atoms: [] };
    st.view = await wordView(st, body);
    return st;
  });
}

async function wordView(st, body) {
  const rels = await st.pkg.rels(st.path);
  // стили: накопленные свойства по цепочке basedOn
  const stylesPath = (Object.values(rels).find((r) => /\/styles$/.test(r.type)) || {}).target;
  const styles = stylesPath && await st.pkg.xml(stylesPath), byId = {};
  let defPara = null;
  if (styles) for (const s of styles.getElementsByTagNameNS(NS_W, 'style')) {
    byId[s.getAttributeNS(NS_W, 'styleId')] = s;
    if (s.getAttributeNS(NS_W, 'type') === 'paragraph' && s.getAttributeNS(NS_W, 'default') === '1') defPara = s.getAttributeNS(NS_W, 'styleId');
  }
  const rDef = styles && styles.getElementsByTagNameNS(NS_W, 'rPrDefault')[0];
  const defLook = wRunLook(rDef && kid(rDef, 'rPr'), { sz: 10 });
  const look = (id, base, deep = 0) => {
    const s = byId[id];
    if (!s || deep > 12) return { run: base, jc: '', num: false };
    const up = look(wVal(kid(s, 'basedOn')), base, deep + 1), pPr = kid(s, 'pPr');
    return { run: wRunLook(kid(s, 'rPr'), up.run), jc: wVal(kid(pPr, 'jc')) || up.jc, num: !!kid(pPr, 'numPr') || up.num };
  };
  st.runLook = (rPr, base) => { const id = wVal(kid(rPr, 'rStyle')); return wRunLook(rPr, id ? look(id, base).run : base); };

  // картинки: показываем, но не правим
  const pics = {};
  for (const [id, r] of Object.entries(rels)) {
    const m = r.target && /\/image$/.test(r.type) && /\.(png|jpe?g|gif|bmp|webp)$/i.test(r.target) && st.pkg.zip.file(r.target);
    if (m) pics[id] = URL.createObjectURL(await m.async('blob'));
  }

  let depth = 0; // вложенность полей (оглавление, ссылки): поле, идущее через несколько абзацев, не правим
  const paraView = (p) => {
    const pPr = kid(p, 'pPr'), sty = look(wVal(kid(pPr, 'pStyle')) || defPara, defLook);
    const div = document.createElement('div');
    div.className = 'we-p';
    div._p = p; div._look = sty.run;
    const jc = wVal(kid(pPr, 'jc')) || sty.jc;
    div.style.textAlign = { center: 'center', right: 'right', end: 'right', both: 'justify' }[jc] || '';
    div.style.fontSize = `${Math.min(36, Math.max(8, sty.run.sz || 11)) * 1.333}px`;
    const num = kid(pPr, 'numPr');
    if (num ? wVal(kid(num, 'numId')) !== '0' : sty.num) div.classList.add('we-li');
    const startDepth = depth;
    let field = null;
    const chip = (nodes) => {
      const s = document.createElement('span');
      s.className = 'we-chip'; s.contentEditable = 'false';
      s.dataset.k = st.atoms.push({ nodes }) - 1;
      const imgs = nodes.flatMap((n) => [...n.getElementsByTagName('*')].filter((e) => e.localName === 'blip' || e.localName === 'imagedata'));
      for (const im of imgs) {
        const u = pics[im.getAttributeNS(NS_R, 'embed') || im.getAttributeNS(NS_R, 'id')];
        if (u && !s.querySelector(`img[src="${u}"]`)) { const el = document.createElement('img'); el.src = u; el.alt = 'рисунок'; s.append(el); }
      }
      if (!s.firstChild) {
        const t = nodes.map((n) => (n.localName === 't' ? n.textContent : [...n.getElementsByTagName('*')].filter((e) => e.localName === 't').map((e) => e.textContent).join(''))).join('');
        const brk = nodes.some((n) => [...n.getElementsByTagNameNS(NS_W, 'br')].some((b) => b.getAttributeNS(NS_W, 'type') === 'page'));
        if (t) { s.textContent = t; s.title = 'Ссылка, поле или формула — здесь не правится'; }
        else if (brk) { s.textContent = '— разрыв страницы —'; s.classList.add('we-break'); }
        else if (nodes.some((n) => n.getElementsByTagNameNS(NS_W, 'drawing').length || n.getElementsByTagNameNS(NS_W, 'object').length || n.getElementsByTagNameNS(NS_W, 'pict').length)) s.textContent = '[объект]';
        else { s.classList.add('we-hidden'); st.atoms[s.dataset.k].must = true; }
      }
      div.append(s);
    };
    for (const c of p.children) {
      if (c === pPr) continue;
      const fld = [...c.getElementsByTagNameNS(NS_W, 'fldChar')].map((f) => f.getAttributeNS(NS_W, 'fldCharType'));
      const before = depth;
      for (const f of fld) depth += f === 'begin' ? 1 : f === 'end' ? -1 : 0;
      if (before > 0 || fld.length) {
        (field = field || []).push(c);
        if (depth <= 0) { chip(field); field = null; depth = 0; }
        continue;
      }
      const plain = c.localName === 'r' && c.namespaceURI === NS_W
        && [...c.children].every((x) => ['rPr', 't', 'tab', 'lastRenderedPageBreak'].includes(x.localName) || (x.localName === 'br' && !x.getAttributeNS(NS_W, 'type')));
      if (!plain) { chip([c]); continue; }
      const text = [...c.children].map((x) => (x.localName === 't' ? x.textContent : x.localName === 'tab' ? '\t' : x.localName === 'br' ? '\n' : '')).join('');
      const s = document.createElement('span');
      const rPr = kid(c, 'rPr');
      s.dataset.r = st.atoms.push({ nodes: [c], rPr, text: true }) - 1;
      s._look = st.runLook(rPr, sty.run);
      applyLook(s, s._look);
      s.textContent = text;
      div.append(s);
    }
    if (field) chip(field);
    if (startDepth > 0 || depth > 0) { div.classList.add('we-ro'); div.title = 'Поле Word (например, оглавление): обновляется в самом Word'; }
    else div.contentEditable = 'true';
    return div;
  };
  const blocks = (src, out) => {
    for (const c of src.children) {
      if (c.namespaceURI !== NS_W) continue;
      if (c.localName === 'p') out.append(paraView(c));
      else if (c.localName === 'sdt') blocks(kid(c, 'sdtContent') || c, out);
      else if (c.localName === 'tbl') {
        const t = document.createElement('table');
        t.className = 'we-tbl';
        // ширина столбцов — как в документе
        const ws = kids(kid(c, 'tblGrid'), 'gridCol').map((g) => +g.getAttributeNS(NS_W, 'w') || 0), sum = ws.reduce((a, b) => a + b, 0);
        if (sum && ws.every(Boolean)) {
          t.style.tableLayout = 'fixed';
          const cg = document.createElement('colgroup');
          for (const w of ws) { const col = document.createElement('col'); col.style.width = `${w / sum * 100}%`; cg.append(col); }
          t.append(cg);
        }
        for (const tr of kids(c, 'tr')) {
          const r = t.insertRow();
          for (const tc of kids(tr, 'tc')) {
            const td = r.insertCell(), pr = kid(tc, 'tcPr');
            td.colSpan = Math.max(1, +(wVal(kid(pr, 'gridSpan')) || 1));
            const vm = kid(pr, 'vMerge');
            if (vm && wVal(vm) !== 'restart') td.className = 'we-vm';
            blocks(tc, td);
          }
        }
        out.append(t);
      }
    }
  };
  const view = document.createElement('div');
  view.className = 'we-page notranslate';
  view.spellcheck = true;
  blocks(body, view);
  bindWordView(st, view);
  return view;
}

const weDirty = (st, div) => { st.changed = true; st.dirty.add(div); };

function bindWordView(st, view) {
  const caret = () => { const s = getSelection(); return s.rangeCount ? s.getRangeAt(0) : null; };
  const setCaret = (div, node, end) => { const r = document.createRange(); r.selectNodeContents(node || div); r.collapse(!end); div.focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(r); };
  const atStart = (div) => { const r = caret(); if (!r || !r.collapsed) return false; const q = document.createRange(); q.setStart(div, 0); q.setEnd(r.startContainer, r.startOffset); return !q.toString() && !q.cloneContents().querySelector('.we-chip:not(.we-hidden), br'); };
  const split = (div) => {
    const r = caret();
    r.deleteContents();
    const rest = document.createRange();
    rest.setStart(r.startContainer, r.startOffset);
    rest.setEnd(div, div.childNodes.length);
    const looks = [...div.querySelectorAll('span[data-r]')].map((s) => [s.dataset.r, s._look, s._fmt]);
    const nd = div.cloneNode(false);
    nd.append(rest.extractContents());
    // при переносе узла браузер клонирует крайний кусок — возвращаем ему сведения об оформлении
    for (const s of nd.querySelectorAll('span[data-r]')) if (!s._look) { const f = looks.find((x) => x[0] === s.dataset.r); if (f) { s._look = f[1]; s._fmt = f[2]; } }
    const p = div._p.cloneNode(false), pPr = kid(div._p, 'pPr');
    for (const a of [...p.attributes]) if (/paraId|textId/.test(a.localName)) p.removeAttributeNode(a);
    if (pPr) { const c = pPr.cloneNode(true); const sec = kid(c, 'sectPr'); if (sec) sec.remove(); p.append(c); }
    // настройки раздела (sectPr) должны остаться у последнего абзаца раздела
    const sec = pPr && kid(pPr, 'sectPr');
    if (sec) { kid(p, 'pPr').append(sec); }
    div._p.after(p);
    nd._p = p; nd._look = div._look;
    div.after(nd);
    weDirty(st, div); weDirty(st, nd);
    setCaret(nd);
  };
  const joinPrev = (div) => {
    const prev = div.previousElementSibling, pPr = kid(div._p, 'pPr');
    if (!prev || !prev.classList.contains('we-p') || prev.classList.contains('we-ro') || prev._p.parentNode !== div._p.parentNode || (pPr && kid(pPr, 'sectPr')) || kid(kid(prev._p, 'pPr'), 'sectPr')) return;
    if (!prev.textContent && !prev.querySelector('.we-chip')) prev.textContent = '';
    for (const b of prev.querySelectorAll('br')) if (!b.nextSibling) b.remove();
    const mark = document.createElement('span');
    prev.append(mark);
    while (div.firstChild) prev.append(div.firstChild);
    div.remove();
    st.dirty.delete(div);
    st.removed.push({ p: div._p, to: prev._p });
    weDirty(st, prev);
    const r = document.createRange(); r.setStartAfter(mark); r.collapse(true);
    prev.focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
    mark.remove();
  };
  view.addEventListener('input', (e) => { const d = e.target.closest('.we-p'); if (d) weDirty(st, d); });
  view.addEventListener('keydown', (e) => {
    const div = e.target.closest('.we-p');
    if (!div || e.isComposing) return;
    const k = { KeyB: 'b', KeyI: 'i', KeyU: 'u' }[e.code];
    if ((e.ctrlKey || e.metaKey) && k) { e.preventDefault(); weFormat(st, { [k]: 'toggle' }); }
    else if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); split(div); }
    else if (e.key === 'Backspace' && atStart(div)) { e.preventDefault(); joinPrev(div); }
    else if (e.key === 'Tab') { e.preventDefault(); document.execCommand('insertText', false, '\t'); }
  });
  view.addEventListener('paste', (e) => {
    const div = e.target.closest && e.target.closest('.we-p');
    if (!div) return;
    e.preventDefault();
    const lines = e.clipboardData.getData('text/plain').replace(/\r/g, '').replace(/\n$/, '').split('\n');
    lines.forEach((l, i) => { if (i) split(getSelection().anchorNode.parentElement.closest('.we-p') || getSelection().anchorNode); if (l) document.execCommand('insertText', false, l); });
  });
  view.addEventListener('focusin', (e) => { const d = e.target.closest('.we-p'); if (d) st.cur = d; });
}

/** Оформление выделенного текста (или всего абзаца, если ничего не выделено) */
function weFormat(st, fmt) {
  const at = getSelection().anchorNode, inSel = at && st.view.contains(at) && (at.nodeType === 1 ? at : at.parentElement).closest('.we-p');
  const div = inSel || st.cur;
  if (!div || !div.isConnected || div.classList.contains('we-ro')) { toolMsg('Сначала поставьте курсор в абзац или выделите текст.', 'err'); return; }
  if (fmt.jc) {
    let pPr = kid(div._p, 'pPr');
    if (!pPr) { pPr = st.doc.createElementNS(NS_W, 'w:pPr'); div._p.prepend(pPr); }
    wSetProp(pPr, WORD_PPR, 'jc', fmt.jc);
    div.style.textAlign = { left: 'left', center: 'center', right: 'right', both: 'justify' }[fmt.jc];
    st.changed = true;
    return;
  }
  const sel = getSelection();
  let range = sel.rangeCount && div.contains(sel.anchorNode) && div.contains(sel.focusNode) ? sel.getRangeAt(0) : null;
  const all = !range || range.collapsed;
  if (all) { range = document.createRange(); range.selectNodeContents(div); }
  const nodes = [];
  const w = document.createTreeWalker(div, NodeFilter.SHOW_TEXT);
  for (let n = w.nextNode(); n; n = w.nextNode()) if (n.data && range.intersectsNode(n) && !n.parentElement.closest('.we-chip')) nodes.push(n);
  const { startContainer: sc, startOffset: so, endContainer: ec, endOffset: eo } = range;
  const spans = [];
  for (const n of nodes) {
    const a = n === sc ? so : 0, b = n === ec ? eo : n.data.length;
    if (b <= a) continue;
    let sp = n.parentElement.closest('span[data-r]');
    if (!sp) { sp = document.createElement('span'); sp.dataset.r = '-1'; sp._look = div._look; applyLook(sp, sp._look); n.replaceWith(sp); sp.append(n); }
    const text = n.data, whole = sp.childNodes.length === 1;
    if (!whole) { const c = sp.cloneNode(false); c._look = sp._look; c._fmt = sp._fmt; sp.after(c); while (n.nextSibling) c.append(n.nextSibling); if (!c.firstChild) c.remove(); }
    const part = (s, e) => { const c = sp.cloneNode(false); c._look = sp._look; c._fmt = sp._fmt; c.textContent = text.slice(s, e); return c; };
    const mid = part(a, b);
    const out = [a > 0 && part(0, a), mid, b < text.length && part(b)].filter(Boolean);
    if (whole) sp.replaceWith(...out); else { n.remove(); sp.after(...out); if (!sp.firstChild) sp.remove(); }
    spans.push(mid);
  }
  if (!spans.length) return;
  const set = { ...fmt };
  for (const k of ['b', 'i', 'u']) if (set[k] === 'toggle') set[k] = !spans.every((s) => s._look && s._look[k]);
  for (const s of spans) { s._fmt = { ...(s._fmt || {}), ...set }; s._look = { ...(s._look || {}), ...set }; applyLook(s, s._look); }
  const r = document.createRange();
  if (all) { r.selectNodeContents(div); r.collapse(false); } else { r.setStartBefore(spans[0]); r.setEndAfter(spans[spans.length - 1]); }
  div.focus(); sel.removeAllRanges(); sel.addRange(r);
  weDirty(st, div);
}

/** Изменённые абзацы → обратно в document.xml */
function wordApply(st) {
  const el = (n) => st.doc.createElementNS(NS_W, 'w:' + n);
  // «обязательные» невидимые части (закладки, примечания) абзацев, которые сейчас перестроим
  const must = [];
  for (const d of st.dirty) for (const c of [...d._p.children]) if (c.localName !== 'pPr') must.push({ node: c, p: d._p });
  for (const r of st.removed) for (const c of [...r.p.children]) if (c.localName !== 'pPr') must.push({ node: c, p: r.to });
  const mustNodes = new Set(st.atoms.filter((a) => a.must).flatMap((a) => a.nodes));
  for (const r of st.removed) r.p.remove();
  for (const div of st.dirty) {
    for (const c of [...div._p.children]) if (c.localName !== 'pPr') c.remove();
  }
  for (const div of st.dirty) {
    const p = div._p;
    let cur = null, lastR = null; // { r, fmt, text }
    const flush = () => {
      if (!cur || !cur.text) { cur = null; return; }
      const run = el('r'), src = st.atoms[cur.r];
      let rPr = src && src.rPr ? src.rPr.cloneNode(true) : null;
      if (!src) { const mark = kid(kid(p, 'pPr'), 'rPr'); if (mark) { rPr = el('rPr'); for (const c of mark.children) if (WORD_RPR.includes(c.localName)) rPr.append(c.cloneNode(true)); } }
      if (cur.fmt) {
        rPr = rPr || el('rPr');
        const f = cur.fmt;
        for (const k of ['b', 'i']) if (k in f) wSetProp(rPr, WORD_RPR, k, f[k] ? '1' : '0');
        if ('u' in f) wSetProp(rPr, WORD_RPR, 'u', f.u ? 'single' : 'none');
        if ('color' in f) wSetProp(rPr, WORD_RPR, 'color', f.color ? f.color.replace('#', '').toUpperCase() : 'auto');
        if ('hl' in f) wSetProp(rPr, WORD_RPR, 'highlight', f.hl || 'none');
        if ('sz' in f) { wSetProp(rPr, WORD_RPR, 'sz', String(f.sz * 2)); wSetProp(rPr, WORD_RPR, 'szCs', String(f.sz * 2)); }
      }
      if (rPr && rPr.children.length) run.append(rPr);
      // управляющие символы в XML запрещены
      for (const part of cur.text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f​]/g, '').split(/(\t|\n)/)) {
        if (part === '\t') run.append(el('tab'));
        else if (part === '\n') run.append(el('br'));
        else if (part) { const t = el('t'); setT(t, part); run.append(t); }
      }
      p.append(run);
      cur = null;
    };
    const add = (text, sp) => {
      const r = sp ? sp.dataset.r : lastR ? lastR.r : firstR, fmt = sp ? sp._fmt : lastR ? lastR.fmt : null;
      if (!cur || cur.r !== r || cur.fmt !== fmt) { flush(); cur = { r, fmt, text: '' }; }
      cur.text += text;
      lastR = { r, fmt };
    };
    const first = div.querySelector('span[data-r]');
    const firstR = first ? first.dataset.r : '-1';
    const last = (n) => { for (; n && n !== div; n = n.parentNode) if (n.nextSibling) return false; return true; };
    const walk = (n) => {
      if (n.nodeType === 3) { if (n.data) add(n.data, n.parentElement.closest('span[data-r]')); return; }
      if (n.nodeType !== 1) return;
      if (n.dataset.k !== undefined) { flush(); p.append(...st.atoms[n.dataset.k].nodes); return; }
      if (n.localName === 'br') { if (!last(n)) add('\n', n.parentElement.closest('span[data-r]')); return; }
      [...n.childNodes].forEach(walk);
    };
    [...div.childNodes].forEach(walk);
    flush();
  }
  for (const m of must) if (mustNodes.has(m.node) && !st.doc.documentElement.contains(m.node)) m.p.append(m.node);
  st.dirty.clear(); st.removed = [];
  st.pkg.touch(st.path);
}

function renderWordEdit() {
  const st = T.wedit, body = $('toolBody');
  if (!st) {
    body.innerHTML = officePicker('wePick', '.docx,.docm,.doc,.rtf,.odt', 'Выбрать документ Word', 'Правка текста прямо в документе: исправить, дописать, удалить, выделить. Стили, таблицы, рисунки, колонтитулы и нумерация сохраняются. DOC, RTF и ODT сначала переводятся в DOCX.');
    bindOfficePicker('wePick', (f) => loadWordEdit(f[0]));
    return;
  }
  body.innerHTML = `<div class="of-bar notranslate"><b class="of-name">${escapeHtml(st.file.name)}</b>
      <button class="btn sm" data-f="b" title="Жирный (Ctrl+B)"><b>Ж</b></button><button class="btn sm" data-f="i" title="Курсив (Ctrl+I)"><i>К</i></button><button class="btn sm" data-f="u" title="Подчёркнутый (Ctrl+U)"><u>Ч</u></button>
      <select id="weSize" title="Размер шрифта"><option value="">Размер</option>${[8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36].map((n) => `<option>${n}</option>`).join('')}</select>
      <label class="btn sm" title="Цвет текста">Цвет <input type="color" id="weColor" value="#c92a2a"></label>
      <select id="weHl" title="Выделение маркером"><option value="-">Маркер</option><option value="yellow">Жёлтый</option><option value="green">Зелёный</option><option value="cyan">Голубой</option><option value="">Убрать</option></select>
      <select id="weJc" title="Выравнивание абзаца"><option value="">Выравнивание</option><option value="left">По левому краю</option><option value="center">По центру</option><option value="right">По правому краю</option><option value="both">По ширине</option></select></div>
    <div class="we-scroll" id="weHost"></div>
    <p class="muted small">Enter — новый абзац, Shift+Enter — новая строка. Колонтитулы правит вкладка «Найти и заменить».</p>${officeActions(st)}`;
  $('weHost').append(st.view);
  body.querySelectorAll('.of-bar [data-f]').forEach((b) => { b.onmousedown = (e) => e.preventDefault(); b.onclick = () => weFormat(st, { [b.dataset.f]: 'toggle' }); });
  // список и палитра забирают фокус — запоминаем выделение и возвращаем его перед оформлением
  let saved = null;
  body.querySelector('.of-bar').addEventListener('pointerdown', () => { const s = getSelection(); if (s.rangeCount && st.view.contains(s.anchorNode)) saved = s.getRangeAt(0).cloneRange(); }, true);
  const withSel = (fmt) => { if (saved && st.view.contains(saved.startContainer)) { const s = getSelection(); s.removeAllRanges(); s.addRange(saved); } weFormat(st, fmt); };
  $('weSize').onchange = (e) => { if (e.target.value) withSel({ sz: +e.target.value }); e.target.value = ''; };
  $('weColor').onchange = (e) => withSel({ color: e.target.value });
  $('weHl').onchange = (e) => { withSel({ hl: e.target.value }); e.target.value = '-'; };
  $('weJc').onchange = (e) => { if (e.target.value) withSel({ jc: e.target.value }); e.target.value = ''; };
  bindOfficeActions('wedit', st, async () => {
    wordApply(st);
    const blob = await st.pkg.blob();
    // дальше правим уже сохранённый вариант: вид строится заново из нового XML
    st.atoms = []; st.view = await wordView(st, st.doc.getElementsByTagNameNS(NS_W, 'body')[0]); st.cur = null;
    if ($('weHost')) { const y = $('weHost').scrollTop; $('weHost').replaceChildren(st.view); $('weHost').scrollTop = y; }
    return blob;
  });
}
OFFICE_TABS.wedit = { render: renderWordEdit, load: loadWordEdit };

/* ============================ Найти и заменить (Word, Excel, PowerPoint) ============================ */

T.replace = { files: [], pairs: [{ find: '', to: '' }] };

function renderReplace() {
  const st = T.replace, body = $('toolBody');
  body.innerHTML = `<p class="muted">Замена текста сразу во многих файлах: Word (с колонтитулами и сносками), Excel (тексты в ячейках), PowerPoint (с заметками). Например, новый номер договора, фамилия или дата. Оформление сохраняется.</p>
    <div class="tool-drop" id="rpPickDrop">${filePickerHtml('rpPick', '.docx,.docm,.xlsx,.xlsm,.pptx', true, '+ Добавить файлы')}</div>
    <ol class="m-list">${st.files.map((f, i) => `<li class="m-row"><span class="badge ${{ xlsx: 'data', xlsm: 'data' }[extOf(f.name)] || 'doc'}">${escapeHtml(extOf(f.name))}</span><span class="m-name notranslate">${escapeHtml(f.name)}</span><span class="muted">${formatSize(f.size)}</span><span class="m-btns"><button class="btn sm ghost" data-del="${i}">✕</button></span></li>`).join('')}</ol>
    <div class="rp-pairs">${st.pairs.map((p, i) => `<div class="rp-pair"><input data-p="${i}" data-k="find" placeholder="Найти" value="${escapeHtml(p.find)}"><span>→</span><input data-p="${i}" data-k="to" placeholder="Заменить на (пусто — удалить)" value="${escapeHtml(p.to)}">${st.pairs.length > 1 ? `<button class="btn sm ghost" data-pdel="${i}">✕</button>` : ''}</div>`).join('')}</div>
    <button class="btn sm" id="rpAdd">+ Ещё замена</button>
    <label class="chk"><input type="checkbox" id="rpCase" ${st.matchCase ? 'checked' : ''}> Учитывать большие и маленькие буквы</label>
    <label class="chk"><input type="checkbox" id="rpWhole" ${st.whole ? 'checked' : ''}> Только слово целиком</label>
    <div class="tool-actions"><button class="btn primary" id="rpGo" ${st.files.length ? '' : 'disabled'}>Заменить и скачать</button><button class="btn ghost" id="rpClear" ${st.files.length ? '' : 'disabled'}>Очистить список</button></div>
    <div class="tool-msg" id="toolMsg"></div><div id="rpOut" class="notranslate"></div>`;
  bindOfficePicker('rpPick', (f) => { st.files.push(...f); renderReplace(); });
  body.querySelectorAll('[data-del]').forEach((b) => b.onclick = () => { st.files.splice(+b.dataset.del, 1); renderReplace(); });
  body.querySelectorAll('[data-pdel]').forEach((b) => b.onclick = () => { st.pairs.splice(+b.dataset.pdel, 1); renderReplace(); });
  body.querySelectorAll('[data-p]').forEach((b) => b.oninput = () => { st.pairs[+b.dataset.p][b.dataset.k] = b.value; });
  $('rpAdd').onclick = () => { st.pairs.push({ find: '', to: '' }); renderReplace(); };
  $('rpClear').onclick = () => { st.files = []; renderReplace(); };
  $('rpCase').onchange = (e) => { st.matchCase = e.target.checked; };
  $('rpWhole').onchange = (e) => { st.whole = e.target.checked; };
  $('rpGo').onclick = async () => {
    const rules = buildRules(st.pairs, st);
    if (!rules.length) { toolMsg('Напишите, что найти.', 'err'); return; }
    $('rpGo').disabled = true;
    const done = [], rows = [];
    for (let i = 0; i < st.files.length; i++) {
      const f = st.files[i];
      toolMsg(`Файл ${i + 1} из ${st.files.length}: ${f.name}`);
      try {
        const r = await replaceInOffice(f, rules);
        rows.push(`${f.name}: ${r.count ? `замен — ${r.count}` : 'не найдено'}${r.skipped ? ` (не тронуты заголовки «умных» таблиц: ${r.skipped})` : ''}`);
        if (r.count) { let name = f.name, n = 1; while (done.some((d) => d.name === name)) name = `${baseOf(f.name)} (${++n}).${extOf(f.name)}`; done.push({ blob: r.blob, name }); }
      } catch (e) { console.error(e); rows.push(`${f.name}: ошибка — ${e.message}`); }
    }
    if (done.length === 1) download({ blob: done[0].blob, name: `${baseOf(done[0].name)} (замена).${extOf(done[0].name)}` });
    else if (done.length) download({ blob: await zipBlobs(done), name: 'замена.zip' });
    if (!$('rpOut')) return;
    toolMsg(done.length ? `Готово, изменено файлов: ${done.length}. Исходные файлы не тронуты.` : 'Ничего не заменено.', done.length ? 'ok' : 'err');
    $('rpOut').innerHTML = `<ul>${rows.map((r) => `<li>${escapeHtml(r)}</li>`).join('')}</ul>`;
    $('rpGo').disabled = false;
  };
}
OFFICE_TABS.replace = { render: renderReplace, load: (f) => { T.replace.files.push(f); renderReplace(); } };
