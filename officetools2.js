'use strict';

/* =====================================================================
   BullConvert — правка Excel (ячейки), сбор таблиц и правка PowerPoint.
   Общая часть — officetools.js.
   ===================================================================== */

/* ============================ Excel: устройство книги ============================ */

async function xlsxSheets(pkg) {
  const main = Object.values(await pkg.rels('')).find((r) => /\/officeDocument$/.test(r.type));
  const path = (main && main.target) || 'xl/workbook.xml';
  const wb = await pkg.xml(path);
  if (!wb) throw new Error('Это не книга Excel.');
  const rels = await pkg.rels(path);
  const sheets = [...wb.getElementsByTagNameNS('*', 'sheet')].map((s) => {
    const r = rels[s.getAttributeNS(NS_R, 'id')];
    return { name: s.getAttribute('name'), path: r && r.target, ws: !!r && /\/worksheet$/.test(r.type), hidden: !!s.getAttribute('state') && s.getAttribute('state') !== 'visible' };
  });
  return { path, wb, rels, sheets };
}

const colNum = (s) => { let n = 0; for (const c of s) n = n * 26 + c.charCodeAt(0) - 64; return n - 1; };
const colName = (n) => { let s = ''; for (n++; n; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };

/** Ячейки-заголовки «умных» таблиц: их текст записан ещё и в самой таблице, поэтому их не меняем (Excel счёл бы файл повреждённым) */
async function tableHeaderCells(pkg, sheetPath) {
  const out = new Set();
  for (const r of Object.values(await pkg.rels(sheetPath))) {
    if (!/\/table$/.test(r.type) || !r.target) continue;
    const t = await pkg.xml(r.target), el = t && t.documentElement;
    if (!el || el.getAttribute('headerRowCount') === '0') continue;
    const m = (el.getAttribute('ref') || '').match(/^([A-Z]+)(\d+):([A-Z]+)/);
    if (m) for (let c = colNum(m[1]); c <= colNum(m[3]); c++) out.add(colName(c) + m[2]);
  }
  return out;
}

async function replaceInXlsx(pkg, rules) {
  const { rels, sheets } = await xlsxSheets(pkg);
  const ssPath = (Object.values(rels).find((r) => /\/sharedStrings$/.test(r.type)) || {}).target;
  const ss = ssPath && await pkg.xml(ssPath);
  const uses = new Map(), head = new Set();
  let count = 0, skipped = 0;
  for (const s of sheets) {
    if (!s.ws) continue;
    const doc = await pkg.xml(s.path), hdr = await tableHeaderCells(pkg, s.path);
    let here = 0;
    for (const c of doc.getElementsByTagNameNS('*', 'c')) {
      const t = c.getAttribute('t'), isHead = hdr.has(c.getAttribute('r'));
      if (t === 's') { const i = +((kid(c, 'v') || {}).textContent || -1); if (isHead) head.add(i); else { if (!uses.has(i)) uses.set(i, []); uses.get(i).push({ c, path: s.path }); } }
      else if (t === 'inlineStr' && !isHead && kid(c, 'is')) here += replaceInPara(kid(c, 'is'), rules);
    }
    if (here) { count += here; pkg.touch(s.path); }
  }
  if (ss) {
    let here = 0;
    kids(ss.documentElement, 'si').forEach((si, i) => {
      const cells = uses.get(i) || [];
      if (!head.has(i)) { if (cells.length) here += replaceInPara(si, rules) * cells.length; return; }
      if (!rules.some((r) => textPieces(si).map((x) => x.text).join('').match(r.re))) return;
      skipped++;
      // тот же текст в обычных ячейках: даём им свою, уже заменённую копию, а заголовок не трогаем
      for (const { c, path } of cells) {
        const is = c.ownerDocument.createElementNS(c.namespaceURI, (c.prefix ? c.prefix + ':' : '') + 'is');
        for (const x of si.children) if (x.localName === 't' || x.localName === 'r') is.append(x.cloneNode(true));
        count += replaceInPara(is, rules);
        kid(c, 'v').replaceWith(is);
        c.setAttribute('t', 'inlineStr');
        pkg.touch(path);
      }
    });
    if (here) { count += here; pkg.touch(ssPath); }
  }
  return { count, skipped };
}

/* ============================ Excel: правка ячеек ============================ */

// русские названия функций: в самом файле Excel хранит английские
const RU_FUNCS = { СУММ: 'SUM', СРЗНАЧ: 'AVERAGE', ЕСЛИ: 'IF', СЧЁТ: 'COUNT', СЧЕТ: 'COUNT', СЧЁТЗ: 'COUNTA', СЧЕТЗ: 'COUNTA', МАКС: 'MAX', МИН: 'MIN', ОКРУГЛ: 'ROUND', ВПР: 'VLOOKUP', СУММЕСЛИ: 'SUMIF',
  СУММЕСЛИМН: 'SUMIFS', СЧЁТЕСЛИ: 'COUNTIF', СЧЕТЕСЛИ: 'COUNTIF', СЧЁТЕСЛИМН: 'COUNTIFS', СЧЕТЕСЛИМН: 'COUNTIFS', И: 'AND', ИЛИ: 'OR', НЕ: 'NOT', СЕГОДНЯ: 'TODAY', ЕСЛИОШИБКА: 'IFERROR', ПРОИЗВЕД: 'PRODUCT',
  СТЕПЕНЬ: 'POWER', КОРЕНЬ: 'SQRT', ЦЕЛОЕ: 'INT', ОСТАТ: 'MOD', ИНДЕКС: 'INDEX', ПОИСКПОЗ: 'MATCH', ГОД: 'YEAR', МЕСЯЦ: 'MONTH', ДЕНЬ: 'DAY', СЦЕПИТЬ: 'CONCATENATE' };

function ruFormula(src) {
  // строки в кавычках не трогаем
  const parts = src.split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/);
  const semi = parts.some((p, i) => i % 2 === 0 && p.includes(';'));
  return parts.map((p, i) => {
    if (i % 2) return p;
    p = p.replace(/([А-ЯЁа-яё][А-ЯЁа-яё.]*)(?=\s*\()/g, (f) => {
      const en = RU_FUNCS[f.toUpperCase()];
      if (!en) throw new Error(`Не знаю функцию «${f}». Напишите её английское название, например =SUM(A1:A5).`);
      return en;
    });
    // «;» — русская запись: запятая в ней — дробная часть
    return semi || !/\(/.test(src) ? p.replace(/(\d),(\d)/g, '$1.$2').replace(/;/g, ',') : p;
  }).join('');
}

const isDateFmt = (z) => !!z && !!window.XLSX && XLSX.SSF.is_date(z);

/** Введённый текст → что записать в ячейку: { kind: 'empty' | 'f' | 'n' | 'b' | 's', v } */
function parseCellInput(text, z, date1904) {
  const t = text.trim();
  if (!t) return { kind: 'empty' };
  if (z === '@') return { kind: 's', v: text };
  if (t[0] === '=' && t.length > 1) {
    const v = ruFormula(t.slice(1));
    let d = 0;
    for (const c of v.replace(/"(?:[^"]|"")*"/g, '')) { d += c === '(' ? 1 : c === ')' ? -1 : 0; if (d < 0) break; }
    if (d) throw new Error(`В формуле ${t} не сходятся скобки.`);
    return { kind: 'f', v };
  }
  const dm = t.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
  if (dm && isDateFmt(z)) {
    const ms = Date.UTC(+dm[3], dm[2] - 1, +dm[1]), d = new Date(ms);
    if (d.getUTCDate() === +dm[1] && d.getUTCMonth() === dm[2] - 1) return { kind: 'n', v: ms / 864e5 + 25569 - (date1904 ? 1462 : 0) };
  }
  const n = t.replace(/(\d)[  ](?=\d{3}(?!\d))/g, '$1');
  // 007 и номера длиннее 15 цифр — это текст, а не число
  if (/^[+-]?(0|[1-9]\d{0,14})([.,]\d+)?%?$/.test(n)) {
    const pct = n.endsWith('%');
    if (!pct || /%/.test(z || '')) { const v = parseFloat(n.replace(',', '.')); return { kind: 'n', v: pct ? +(v / 100).toPrecision(15) : v }; }
  }
  if (/^(истина|true)$/i.test(t)) return { kind: 'b', v: 1 };
  if (/^(ложь|false)$/i.test(t)) return { kind: 'b', v: 0 };
  return { kind: 's', v: text };
}

async function loadExcelEdit(src) {
  await officeLoad('xedit', src, async () => {
    const { file, ext, note } = await toOfficeFormat(src, ['xlsx', 'xlsm'], 'xlsx');
    await loadLib('xlsx');
    const pkg = await openOffice(file);
    const book = await xlsxSheets(pkg);
    const data = XLSX.read(new Uint8Array(await file.arrayBuffer()), { type: 'array', cellNF: true, cellFormula: true, cellDates: false });
    const sheets = book.sheets.filter((s) => s.ws && !s.hidden && data.Sheets[s.name]);
    if (!sheets.length) throw new Error('В книге нет листов с таблицами.');
    const pr = book.wb.getElementsByTagNameNS('*', 'workbookPr')[0];
    return { file: src, base: baseOf(src.name), ext, note, pkg, book, data, sheets, cur: 0, rows: 200, edits: new Map(), changed: false, date1904: !!pr && ['1', 'true'].includes(pr.getAttribute('date1904')) };
  });
}

/** Какие ячейки листа править нельзя: ref → причина */
async function lockedCells(st, sh) {
  if (sh.locked) return sh.locked;
  const L = new Map();
  for (const r of await tableHeaderCells(st.pkg, sh.path)) L.set(r, 'Заголовок «умной» таблицы меняется в самом Excel.');
  const doc = await st.pkg.xml(sh.path);
  for (const f of doc.getElementsByTagNameNS('*', 'f')) {
    const t = f.getAttribute('t');
    if (t === 'array' || t === 'dataTable' || (t === 'shared' && f.getAttribute('ref'))) L.set(f.parentNode.getAttribute('r'), 'От этой формулы зависят соседние ячейки — её меняют в самом Excel.');
  }
  return (sh.locked = L);
}

const serialDate = (v, d1904) => new Date((v - 25569 + (d1904 ? 1462 : 0)) * 864e5).toISOString().slice(0, 10).split('-').reverse().join('.');
const fmtNum = (v) => String(v).replace('.', ',');
/** Что показать в поле правки */
function cellSource(st, sh, ref) {
  const e = st.edits.get(sh.path + '!' + ref);
  if (e !== undefined) return e.text;
  const c = st.data.Sheets[sh.name][ref];
  if (!c) return '';
  if (c.f) return '=' + c.f;
  if (c.t === 'n' && isDateFmt(c.z)) return Number.isInteger(c.v) ? serialDate(c.v, st.date1904) : c.w || '';
  if (c.t === 'n' && /%/.test(c.z || '')) return fmtNum(+(c.v * 100).toPrecision(12)) + '%';
  if (c.t === 'n') return fmtNum(c.v);
  if (c.t === 'b') return c.v ? 'ИСТИНА' : 'ЛОЖЬ';
  return c.v === undefined ? '' : String(c.v);
}
function cellShown(st, sh, ref) {
  const e = st.edits.get(sh.path + '!' + ref), c = st.data.Sheets[sh.name][ref];
  if (e) {
    if (e.val.kind === 'f') return '=' + e.val.v;
    if (e.val.kind === 'n' && c && isDateFmt(c.z)) return e.text;
    if (e.val.kind === 'n' && c && c.z && c.z !== 'General') { try { return XLSX.SSF.format(c.z, e.val.v, { date1904: st.date1904 }); } catch { /* покажем как введено */ } }
    return e.text;
  }
  if (!c) return '';
  if (c.t === 'n' && isDateFmt(c.z) && Number.isInteger(c.v) && c.v > 59 && !/h/i.test(c.z)) return serialDate(c.v, st.date1904);
  if (c.t === 'n' && (!c.z || c.z === 'General')) return fmtNum(c.w ?? c.v);
  return c.w !== undefined ? c.w : c.v === undefined ? (c.f ? '=' + c.f : '') : String(c.v);
}

async function renderExcelEdit() {
  const st = T.xedit, body = $('toolBody');
  if (!st) {
    body.innerHTML = officePicker('xePick', '.xlsx,.xlsm,.xls,.ods,.csv', 'Выбрать таблицу', 'Правка ячеек прямо в книге Excel: числа, тексты, даты и формулы. Цвета, рамки, ширина столбцов, диаграммы и остальные листы сохраняются. XLS, ODS и CSV сначала переводятся в XLSX.');
    bindOfficePicker('xePick', (f) => loadExcelEdit(f[0]));
    return;
  }
  const sh = st.sheets[st.cur], ws = st.data.Sheets[sh.name];
  const rg = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : { e: { r: 0, c: 0 } };
  for (const k of st.edits.keys()) if (k.startsWith(sh.path + '!')) { const a = XLSX.utils.decode_cell(k.slice(sh.path.length + 1)); rg.e.r = Math.max(rg.e.r, a.r); rg.e.c = Math.max(rg.e.c, a.c); }
  const lastRow = rg.e.r + 20, R = Math.min(st.rows, lastRow + 1), C = Math.min(80, Math.max(8, rg.e.c + 3));
  const span = new Map(), hid = new Set();
  for (const m of ws['!merges'] || []) {
    if (m.s.r >= R || m.s.c >= C) continue;
    span.set(m.s.r + ',' + m.s.c, [Math.min(m.e.r, R - 1) - m.s.r + 1, Math.min(m.e.c, C - 1) - m.s.c + 1]);
    for (let r = m.s.r; r <= Math.min(m.e.r, R - 1); r++) for (let c = m.s.c; c <= Math.min(m.e.c, C - 1); c++) if (r !== m.s.r || c !== m.s.c) hid.add(r + ',' + c);
  }
  let html = '<thead><tr><th></th>';
  for (let c = 0; c < C; c++) html += `<th>${colName(c)}</th>`;
  html += '</tr></thead><tbody>';
  for (let r = 0; r < R; r++) {
    html += `<tr><th>${r + 1}</th>`;
    for (let c = 0; c < C; c++) {
      if (hid.has(r + ',' + c)) continue;
      const ref = colName(c) + (r + 1), cell = ws[ref], s = span.get(r + ',' + c), ed = st.edits.has(sh.path + '!' + ref);
      html += `<td data-r="${ref}"${s ? ` rowspan="${s[0]}" colspan="${s[1]}"` : ''} class="${cell && cell.t === 'n' ? 'n' : ''}${ed ? ' ed' : ''}${cell && cell.f ? ' f' : ''}">${escapeHtml(cellShown(st, sh, ref))}</td>`;
    }
    html += '</tr>';
  }
  body.innerHTML = `<div class="of-bar notranslate"><b class="of-name">${escapeHtml(st.file.name)}</b><select id="xeSheet" title="Лист">${st.sheets.map((s, i) => `<option value="${i}" ${i === st.cur ? 'selected' : ''}>${escapeHtml(s.name)}</option>`).join('')}</select>
      <code id="xeRef">—</code><span id="xeSrc" class="xe-src"></span></div>
    <div class="xe-scroll notranslate" id="xeHost"><table class="xe-grid" id="xeGrid">${html}</tbody></table></div>
    ${R <= lastRow ? `<button class="btn sm" id="xeMore">Показать ещё строки (всего ${rg.e.r + 1})</button>` : ''}
    <p class="muted small">Щёлкните ячейку и пишите. Enter — вниз, Tab — вправо, Esc — отменить. Формулы можно по-русски: =СУММ(A1:A5). Итоги по формулам пересчитает Excel при открытии файла.${rg.e.c + 3 > 80 ? ' Показаны первые 80 столбцов.' : ''}</p>${officeActions(st)}`;
  $('xeSheet').onchange = (e) => { st.cur = +e.target.value; st.rows = 200; renderExcelEdit(); };
  if ($('xeMore')) $('xeMore').onclick = () => { const y = $('xeHost').scrollTop; st.rows += 500; renderExcelEdit(); $('xeHost').scrollTop = y; };
  bindOfficeActions('xedit', st, () => excelApply(st));
  const locked = await lockedCells(st, sh);
  const grid = $('xeGrid');
  if (!grid || T.xedit !== st || st.sheets[st.cur] !== sh) return;
  const open = (td) => {
    if (!td || td.querySelector('input')) return;
    const ref = td.dataset.r, why = locked.get(ref), src = cellSource(st, sh, ref);
    $('xeRef').textContent = ref; $('xeSrc').textContent = src;
    if (why) { toolMsg(`${ref}: ${why}`, 'err'); return; }
    const inp = document.createElement('input');
    inp.value = src;
    const shown = td.textContent;
    td.textContent = ''; td.append(inp);
    inp.focus(); inp.select();
    let closed = false;
    const close = (keep) => {
      if (closed) return true;
      if (keep && inp.value !== src) {
        const c = st.data.Sheets[sh.name][ref];
        let val;
        try { val = parseCellInput(inp.value, c && c.z, st.date1904); }
        catch (e) { toolMsg(e.message, 'err'); return false; }
        closed = true;
        st.edits.set(sh.path + '!' + ref, { text: inp.value, val, sheet: sh, ref });
        st.changed = true;
        td.classList.add('ed'); td.classList.toggle('f', val.kind === 'f');
        td.textContent = cellShown(st, sh, ref);
        toolMsg(`Изменено ячеек: ${st.edits.size}`);
      } else { closed = true; td.textContent = shown; }
      return true;
    };
    inp.onblur = () => { if (!close(true)) { closed = true; td.textContent = shown; } };
    inp.onkeydown = (e) => {
      if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); close(false); return; }
      const go = e.key === 'Enter' ? [e.shiftKey ? -1 : 1, 0] : e.key === 'Tab' ? [0, e.shiftKey ? -1 : 1] : e.key === 'ArrowDown' ? [1, 0] : e.key === 'ArrowUp' ? [-1, 0] : null;
      if (!go) return;
      e.preventDefault();
      const m = ref.match(/^([A-Z]+)(\d+)$/), sp = span.get((m[2] - 1) + ',' + colNum(m[1])) || [1, 1];
      if (close(true)) open(grid.querySelector(`td[data-r="${colName(Math.max(0, colNum(m[1]) + (go[1] > 0 ? sp[1] : go[1])))}${+m[2] + (go[0] > 0 ? sp[0] : go[0])}"]`));
    };
  };
  grid.onclick = (e) => open(e.target.closest('td'));
}

/** Правки → XML листов. Формулы пересчитает Excel при открытии */
async function excelApply(st) {
  const bySheet = new Map();
  for (const e of st.edits.values()) { if (!bySheet.has(e.sheet)) bySheet.set(e.sheet, []); bySheet.get(e.sheet).push(e); }
  for (const [sh, list] of bySheet) {
    const doc = await st.pkg.xml(sh.path), data = doc.getElementsByTagNameNS(NS_S, 'sheetData')[0];
    if (!data) throw new Error('Неизвестная разновидность XLSX (строгий формат). Пересохраните файл в Excel как обычную книгу.');
    const pfx = data.prefix ? data.prefix + ':' : '', el = (n) => doc.createElementNS(NS_S, pfx + n);
    // в редких файлах адреса строк и ячеек не записаны — проставляем
    let rn = 0;
    const rows = new Map();
    for (const r of kids(data, 'row')) { rn = +(r.getAttribute('r') || rn + 1); r.setAttribute('r', rn); rows.set(rn, r); }
    const cellsOf = (row, n) => { if (!row._c) { let c = -1; row._c = new Map(); for (const x of kids(row, 'c')) { const a = x.getAttribute('r'); c = a ? colNum(a.replace(/\d/g, '')) : c + 1; x.setAttribute('r', colName(c) + n); row._c.set(c, x); } } return row._c; };
    const order = [...rows.keys()];
    list.sort((a, b) => +a.ref.replace(/\D/g, '') - +b.ref.replace(/\D/g, ''));
    for (const e of list) {
      const n = +e.ref.replace(/\D/g, ''), c = colNum(e.ref.replace(/\d/g, ''));
      let row = rows.get(n);
      if (!row) {
        if (e.val.kind === 'empty') continue;
        row = el('row'); row.setAttribute('r', n);
        const i = order.findIndex((x) => x > n);
        data.insertBefore(row, i < 0 ? null : rows.get(order[i]));
        order.splice(i < 0 ? order.length : i, 0, n);
        rows.set(n, row);
      }
      const cells = cellsOf(row, n);
      let cell = cells.get(c);
      if (!cell) {
        if (e.val.kind === 'empty') continue;
        cell = el('c'); cell.setAttribute('r', e.ref);
        // новая ячейка под таблицей выглядит как ячейка над ней
        const up = rows.get(n - 1) && cellsOf(rows.get(n - 1), n - 1).get(c);
        if (up && up.getAttribute('s')) cell.setAttribute('s', up.getAttribute('s'));
        const next = [...cells.keys()].filter((k) => k > c).sort((a, b) => a - b)[0];
        row.insertBefore(cell, next === undefined ? kid(row, 'extLst') : cells.get(next));
        cells.set(c, cell);
      }
      row.removeAttribute('spans');
      for (const x of [...cell.children]) if (['f', 'v', 'is'].includes(x.localName)) x.remove();
      for (const a of ['t', 'cm', 'vm']) cell.removeAttribute(a);
      const { kind, v } = e.val, put = (x) => cell.insertBefore(x, cell.firstChild);
      if (kind === 'f') { const f = el('f'); f.textContent = v; put(f); }
      else if (kind === 'n' || kind === 'b') { const x = el('v'); x.textContent = String(v); put(x); if (kind === 'b') cell.setAttribute('t', 'b'); }
      else if (kind === 's') { const is = el('is'), t = el('t'); setT(t, v.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '')); is.append(t); cell.setAttribute('t', 'inlineStr'); put(is); }
    }
    const dim = doc.getElementsByTagNameNS(NS_S, 'dimension')[0];
    if (dim) dim.remove();
    st.pkg.touch(sh.path);
  }
  if (bySheet.size) {
    const { wb, path, rels } = st.book;
    // порядок пересчёта мог измениться: Excel составит его заново
    const chain = Object.values(rels).find((r) => /\/calcChain$/.test(r.type) && r.el.parentNode);
    if (chain) {
      chain.el.remove();
      st.pkg.touch(`${dirOf(path)}/_rels/${path.split('/').pop()}.rels`);
      st.pkg.remove(chain.target);
      const ct = await st.pkg.xml('[Content_Types].xml');
      for (const o of [...ct.getElementsByTagNameNS('*', 'Override')]) if (o.getAttribute('PartName') === '/' + chain.target) o.remove();
      st.pkg.touch('[Content_Types].xml');
    }
    let cp = wb.getElementsByTagNameNS(NS_S, 'calcPr')[0];
    if (!cp) {
      const root = wb.documentElement;
      cp = wb.createElementNS(NS_S, (root.prefix ? root.prefix + ':' : '') + 'calcPr');
      root.insertBefore(cp, [...root.children].find((x) => ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'].includes(x.localName)) || null);
    }
    cp.setAttribute('fullCalcOnLoad', '1');
    st.pkg.touch(path);
  }
  return st.pkg.blob();
}
OFFICE_TABS.xedit = { render: renderExcelEdit, load: loadExcelEdit };

/* ============================ Excel: собрать таблицы ============================ */

T.xmerge = { files: [], mode: 'rows' };

function renderExcelMerge() {
  const st = T.xmerge, body = $('toolBody');
  body.innerHTML = `<p class="muted">Несколько таблиц (XLSX, XLS, ODS, CSV) — в один файл Excel. Переносятся данные: значения, даты и числа; цвета, рамки и формулы — нет.</p>
    <div class="tool-drop" id="xmPickDrop">${filePickerHtml('xmPick', '.xlsx,.xlsm,.xls,.ods,.csv', true, '+ Добавить таблицы')}</div>
    <ol class="m-list">${st.files.map((f, i) => `<li class="m-row"><span class="badge data">${escapeHtml(extOf(f.name))}</span><span class="m-name notranslate">${escapeHtml(f.name)}</span><span class="muted">${formatSize(f.size)}</span><span class="m-btns"><button class="btn sm ghost" data-del="${i}">✕</button></span></li>`).join('')}</ol>
    <label class="chk"><input type="radio" name="xmMode" value="rows" ${st.mode === 'rows' ? 'checked' : ''}> Одна общая таблица: строки друг под другом, столбцы — по названиям в первой строке</label>
    <label class="chk"><input type="radio" name="xmMode" value="sheets" ${st.mode === 'sheets' ? 'checked' : ''}> Каждый лист отдельно в одной книге</label>
    <div class="tool-actions"><button class="btn primary" id="xmGo" ${st.files.length > 1 ? '' : 'disabled'}>Собрать и скачать</button><button class="btn ghost" id="xmClear" ${st.files.length ? '' : 'disabled'}>Очистить</button></div><div class="tool-msg" id="toolMsg"></div>`;
  bindOfficePicker('xmPick', (f) => { st.files.push(...f); renderExcelMerge(); });
  body.querySelectorAll('[data-del]').forEach((b) => b.onclick = () => { st.files.splice(+b.dataset.del, 1); renderExcelMerge(); });
  body.querySelectorAll('[name=xmMode]').forEach((r) => r.onchange = () => { st.mode = r.value; });
  $('xmClear').onclick = () => { st.files = []; renderExcelMerge(); };
  $('xmGo').onclick = async () => {
    $('xmGo').disabled = true;
    try {
      toolMsg('Собираю таблицы…');
      const r = await mergeTables(st.files, st.mode);
      download({ blob: r.blob, name: 'общая таблица.xlsx' });
      toolMsg(`Готово: ${r.info}.`, 'ok');
    } catch (e) { console.error(e); toolMsg(e.message, 'err'); } finally { if ($('xmGo')) $('xmGo').disabled = false; }
  };
}

async function mergeTables(files, mode) {
  await loadLib('xlsx');
  const out = XLSX.utils.book_new(), cols = [], rows = [];
  let sheets = 0;
  for (const f of files) {
    const src = extOf(f.name) === 'csv' ? await convertFileTo(f, 'xlsx', () => {}) : f;
    let wb;
    try { wb = XLSX.read(new Uint8Array(await src.arrayBuffer()), { type: 'array', cellNF: true, cellDates: false }); }
    catch { throw new Error(`«${f.name}» не открывается: повреждён или защищён паролем.`); }
    for (const [si, name] of wb.SheetNames.entries()) {
      const ws = wb.Sheets[name];
      if (!ws['!ref'] || ((wb.Workbook || {}).Sheets || [])[si]?.Hidden) continue;
      const copy = (c) => (c && c.v !== undefined ? { t: c.t === 'e' ? 's' : c.t, v: c.t === 'e' ? c.w || '#Н/Д' : c.v, ...(c.z && c.z !== 'General' ? { z: c.z } : {}) } : null);
      const g = XLSX.utils.decode_range(ws['!ref']);
      if (mode === 'sheets') {
        const n = { '!ref': ws['!ref'], '!merges': ws['!merges'], '!cols': ws['!cols'] };
        for (const k of Object.keys(ws)) if (k[0] !== '!') { const c = copy(ws[k]); if (c) n[k] = c; }
        const b = (wb.SheetNames.length > 1 ? `${baseOf(f.name)} ${name}` : baseOf(f.name)).replace(/[\\/?*[\]:']/g, ' ').trim() || 'Лист';
        let title = b.slice(0, 31);
        for (let i = 2; out.SheetNames.some((x) => x.toLowerCase() === title.toLowerCase()); i++) title = `${b.slice(0, 27)} ${i}`;
        XLSX.utils.book_append_sheet(out, n, title);
        sheets++;
        continue;
      }
      const at = (r, c) => ws[XLSX.utils.encode_cell({ r, c })];
      let top = g.s.r;
      const filled = (r) => { for (let c = g.s.c; c <= g.e.c; c++) { const x = at(r, c); if (x && x.v !== undefined && x.v !== '') return true; } return false; };
      while (top <= g.e.r && !filled(top)) top++;
      if (top > g.e.r) continue;
      const map = {}, seen = {};
      for (let c = g.s.c; c <= g.e.c; c++) {
        const h = at(top, c);
        let t = String(h && (h.w ?? h.v) || '').replace(/\s+/g, ' ').trim() || `Столбец ${colName(c)}`;
        // два столбца с одним названием не должны слиться в один
        const k = t.toLowerCase(); seen[k] = (seen[k] || 0) + 1; if (seen[k] > 1) t += ` (${seen[k]})`;
        let i = cols.findIndex((x) => x.toLowerCase() === t.toLowerCase());
        if (i < 0) i = cols.push(t) - 1;
        map[c] = i;
      }
      for (let r = top + 1; r <= g.e.r; r++) if (filled(r)) { const row = []; for (let c = g.s.c; c <= g.e.c; c++) row[map[c]] = copy(at(r, c)); rows.push({ row, from: f.name }); }
      sheets++;
    }
  }
  if (!sheets) throw new Error('В файлах нет данных.');
  if (mode !== 'sheets') {
    if (rows.length > 1048575) throw new Error('Строк больше, чем помещается на лист Excel (1 048 576).');
    // пустые столбцы без названия не нужны
    const keep = cols.map((_, i) => i).filter((i) => !/^Столбец [A-Z]+$/.test(cols[i]) || rows.some((x) => x.row[i]));
    const ws = {};
    [...keep.map((i) => cols[i]), 'Файл'].forEach((t, c) => { ws[XLSX.utils.encode_cell({ r: 0, c })] = { t: 's', v: t }; });
    rows.forEach((x, r) => { keep.forEach((i, c) => { if (x.row[i]) ws[XLSX.utils.encode_cell({ r: r + 1, c })] = x.row[i]; }); ws[XLSX.utils.encode_cell({ r: r + 1, c: keep.length })] = { t: 's', v: x.from }; });
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: rows.length, c: keep.length } });
    ws['!cols'] = [...keep.map((i) => ({ wch: Math.min(40, Math.max(12, cols[i].length + 2)) })), { wch: 28 }];
    XLSX.utils.book_append_sheet(out, ws, 'Общая таблица');
  }
  return { blob: new Blob([XLSX.write(out, { type: 'array', bookType: 'xlsx', compression: true })], { type: MIME.xlsx }), info: mode === 'sheets' ? `листов — ${sheets}` : `строк — ${rows.length}, файлов — ${files.length}` };
}
OFFICE_TABS.xmerge = { render: renderExcelMerge, load: (f) => { T.xmerge.files.push(f); renderExcelMerge(); } };

/* ============================ PowerPoint: тексты и слайды ============================ */

const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';

async function loadSlidesEdit(src) {
  await officeLoad('pedit', src, async () => {
    const { file, ext, note } = await toOfficeFormat(src, ['pptx'], 'pptx');
    const pkg = await openOffice(file);
    const main = Object.values(await pkg.rels('')).find((r) => /\/officeDocument$/.test(r.type));
    const path = (main && main.target) || 'ppt/presentation.xml';
    const pres = await pkg.xml(path);
    if (!pres) throw new Error('Это не презентация PowerPoint.');
    const rels = await pkg.rels(path), slides = [];
    for (const el of pres.getElementsByTagNameNS(NS_P, 'sldId')) {
      const r = rels[el.getAttributeNS(NS_R, 'id')], doc = r && r.target && await pkg.xml(r.target);
      if (!doc) continue;
      const bodies = [];
      for (const b of doc.getElementsByTagNameNS('*', 'txBody')) {
        const ph = b.parentNode.getElementsByTagNameNS(NS_P, 'ph')[0];
        if (ph && ['sldNum', 'dt', 'ftr'].includes(ph.getAttribute('type'))) continue;
        const text = kids(b, 'p').map(paraText).join('\n');
        if (text.trim() || ph) bodies.push({ el: b, text, title: !!ph && /title/i.test(ph.getAttribute('type') || ''), cell: b.parentNode.localName === 'tc' });
      }
      slides.push({ el, rel: r, path: r.target, bodies, hidden: doc.documentElement.getAttribute('show') === '0' });
    }
    if (!slides.length) throw new Error('В презентации нет слайдов.');
    const st = { file: src, base: baseOf(src.name), ext, note, pkg, path, pres, slides, gone: [], moved: false, changed: false };
    await drawThumbs(st, file);
    return st;
  });
}

const paraText = (p) => textPieces(p).map((x) => x.text).join('');

async function drawThumbs(st, file) {
  const vis = st.slides.filter((s) => !s.hidden);
  try {
    await renderPptx(file, 420, (canvas, i) => { if (vis[i]) vis[i].img = canvas.toDataURL('image/jpeg', 0.8); }, (s) => toolMsg(s));
  } catch (e) { console.warn('Картинки слайдов:', e); }
}

/** Новый текст абзаца: меняется только отличающийся кусок, оформление остальных слов остаётся */
function setParaText(p, text) {
  let pieces = textPieces(p);
  const old = pieces.map((x) => x.text).join('');
  if (old === text) return;
  if (!pieces.some((x) => x.node)) {
    const doc = p.ownerDocument, r = doc.createElementNS(NS_A, 'a:r'), t = doc.createElementNS(NS_A, 'a:t'), end = kid(p, 'endParaRPr');
    if (end) { const pr = doc.createElementNS(NS_A, 'a:rPr'); for (const a of end.attributes) pr.setAttribute(a.name, a.value); for (const c of end.children) pr.append(c.cloneNode(true)); r.append(pr); }
    r.append(t);
    p.insertBefore(r, end);
    pieces = textPieces(p);
  }
  let a = 0, b = 0;
  while (a < old.length && a < text.length && old[a] === text[a]) a++;
  while (b < old.length - a && b < text.length - a && old[old.length - 1 - b] === text[text.length - 1 - b]) b++;
  spliceText(pieces, a, old.length - b, text.slice(a, text.length - b).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, ''));
}

function setBodyText(b, text) {
  const ps = kids(b.el, 'p'), lines = text.replace(/\r/g, '').split('\n'), old = ps.map(paraText);
  let a = 0, z = 0;
  while (a < old.length && a < lines.length && old[a] === lines[a]) a++;
  while (z < old.length - a && z < lines.length - a && old[old.length - 1 - z] === lines[lines.length - 1 - z]) z++;
  const midOld = ps.slice(a, ps.length - z), midNew = lines.slice(a, lines.length - z);
  let after = midOld[midOld.length - 1] || ps[a - 1] || null;
  midNew.forEach((l, i) => {
    if (midOld[i]) { setParaText(midOld[i], l); return; }
    const src = after || ps[0], np = src.cloneNode(true);
    if (after) after.after(np); else ps[0].before(np);
    setParaText(np, l);
    after = np;
  });
  midOld.slice(midNew.length).forEach((p) => p.remove());
  b.text = text;
}

async function slidesApply(st) {
  for (const s of st.slides) for (const b of s.bodies) if (b.next !== undefined && b.next !== b.text) { setBodyText(b, b.next); st.pkg.touch(s.path); }
  if (st.moved || st.gone.length) {
    const list = st.pres.getElementsByTagNameNS(NS_P, 'sldIdLst')[0];
    for (const s of st.slides) list.append(s.el);
    const relsPath = `${dirOf(st.path)}/_rels/${st.path.split('/').pop()}.rels`;
    for (const g of st.gone) {
      const rid = g.el.getAttributeNS(NS_R, 'id');
      g.el.remove();
      // произвольные показы ссылаются на слайды
      for (const c of [...st.pres.getElementsByTagNameNS(NS_P, 'sld')]) if (c.getAttributeNS(NS_R, 'id') === rid) c.remove();
      if (g.rel.el.parentNode) g.rel.el.remove();
      const notes = Object.values(await st.pkg.rels(g.path)).find((r) => /\/notesSlide$/.test(r.type));
      // на удаляемый слайд может вести ссылка с другого слайда — тогда сам файл слайда оставляем
      let linked = false;
      for (const s of st.slides) if (Object.values(await st.pkg.rels(s.path)).some((r) => r.target === g.path)) linked = true;
      if (linked) continue;
      const ct = await st.pkg.xml('[Content_Types].xml');
      for (const part of [g.path, notes && notes.target].filter(Boolean)) {
        st.pkg.remove(part);
        st.pkg.remove(`${dirOf(part)}/_rels/${part.split('/').pop()}.rels`);
        for (const o of [...ct.getElementsByTagNameNS('*', 'Override')]) if (o.getAttribute('PartName') === '/' + part) o.remove();
      }
      st.pkg.touch('[Content_Types].xml');
    }
    if (st.gone.length) st.pkg.touch(relsPath);
    // разделы презентации перечисляют слайды по порядку — после перестановки список неверен, PowerPoint обойдётся без него
    for (const x of [...st.pres.getElementsByTagNameNS('*', 'sectionLst')]) { const ext = x.parentNode, l = ext.parentNode; ext.remove(); if (!l.children.length) l.remove(); }
    st.gone = []; st.moved = false;
    st.pkg.touch(st.path);
  }
  return st.pkg.blob();
}

function renderSlidesEdit() {
  const st = T.pedit, body = $('toolBody');
  if (!st) {
    body.innerHTML = officePicker('pePick', '.pptx' + (pcFeatures && officeAvailable ? ',.ppt' : ''), 'Выбрать презентацию', 'Правка текста на слайдах, удаление и перестановка слайдов. Рисунки, анимация, переходы и шаблон сохраняются. Каждая строка — отдельный абзац.');
    bindOfficePicker('pePick', (f) => loadSlidesEdit(f[0]));
    return;
  }
  const area = (b, s, i) => `<textarea data-s="${s}" data-b="${i}" class="${b.title ? 'pe-title' : b.cell ? 'pe-cell' : ''}" rows="${Math.min(12, (b.next ?? b.text).split('\n').length)}" placeholder="${b.title ? 'Заголовок' : 'Текст'}">${escapeHtml(b.next ?? b.text)}</textarea>`;
  body.innerHTML = `<div class="of-bar notranslate"><b class="of-name">${escapeHtml(st.file.name)}</b><span class="muted">слайдов: ${st.slides.length}</span><button class="btn sm" id="peDraw">Обновить картинки</button></div>
    <div class="pe-list notranslate" id="peList">${st.slides.map((s, i) => `<section class="pe-slide"><div class="pe-side"><b>${i + 1}</b>${s.img ? `<img src="${s.img}" alt="Слайд ${i + 1}">` : `<div class="pe-noimg">${s.hidden ? 'скрытый слайд' : 'нет картинки'}</div>`}
      <div><button class="btn sm" data-mv="-1" data-s="${i}" title="Выше" ${i ? '' : 'disabled'}>↑</button> <button class="btn sm" data-mv="1" data-s="${i}" title="Ниже" ${i < st.slides.length - 1 ? '' : 'disabled'}>↓</button> <button class="btn sm ghost" data-del="${i}" ${st.slides.length > 1 ? '' : 'disabled'}>Удалить</button></div></div>
      <div class="pe-texts">${s.bodies.map((b, j) => area(b, i, j)).join('') || '<p class="muted">На слайде нет текста, который можно править.</p>'}</div></section>`).join('')}</div>${officeActions(st)}`;
  const redraw = () => { const y = $('peList').scrollTop; renderSlidesEdit(); $('peList').scrollTop = y; };
  body.querySelectorAll('textarea').forEach((t) => t.oninput = () => { st.slides[+t.dataset.s].bodies[+t.dataset.b].next = t.value; st.changed = true; });
  body.querySelectorAll('[data-mv]').forEach((b) => b.onclick = () => { const i = +b.dataset.s, j = i + +b.dataset.mv; [st.slides[i], st.slides[j]] = [st.slides[j], st.slides[i]]; st.moved = st.changed = true; redraw(); });
  body.querySelectorAll('[data-del]').forEach((b) => b.onclick = () => { st.gone.push(...st.slides.splice(+b.dataset.del, 1)); st.changed = true; redraw(); });
  $('peDraw').onclick = async () => {
    $('peDraw').disabled = true;
    try { toolMsg('Рисую слайды…'); await drawThumbs(st, await slidesApply(st)); if (T.tab === 'pedit' && T.pedit === st) redraw(); } catch (e) { toolMsg(e.message, 'err'); if ($('peDraw')) $('peDraw').disabled = false; }
  };
  bindOfficeActions('pedit', st, () => slidesApply(st));
}
OFFICE_TABS.pedit = { render: renderSlidesEdit, load: loadSlidesEdit };
