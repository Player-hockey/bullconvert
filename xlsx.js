'use strict';

/* BullConvert — Excel (XLSX) → PDF «как в Excel»: ширины столбцов, высоты строк, объединения,
   границы, заливка, шрифты, выравнивание, формат чисел, скрытые строки/столбцы, область печати,
   ориентация и масштаб страницы, повтор шапки. */

// стандартная палитра Excel (индексированные цвета 0–63)
const XL_INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];

/** Число или дата так, как их показывает русский Excel: 09.12.2025, 9 декабря 2025, 1 234,50. На английском сайте — вид из файла.
    Точки в формате даты экранируем сами: SheetJS принимает «dd.mm.yyyy» за ошибку и показывает 46000 вместо даты. */
function excelText(cell, s) {
  if (cell.t !== 'n' || cell.v == null) return s;
  const ru = typeof LANG === 'undefined' || LANG !== 'en', z = String(cell.z || '');
  if (!XLSX.SSF.is_date(z)) return ru ? s.replace(/(\d),(?=\d{3}(?!\d))/g, '$1\u00a0').replace(/(\d)\.(?=\d)/g, '$1,') : s;
  let fmt = ru && /^m\/d\/yy( h:mm)?$/.test(z) ? z.replace('m/d/yy', 'dd.mm.yyyy') : z;
  const ruMonths = ru && !/\[\$-(?!0*(419|FC19)\b)/i.test(fmt);
  fmt = fmt.replace(/\[[^\]]*\]|"[^"]*"|\\.|\.(?!0)/g, (m) => (m === '.' ? '\\.' : m));
  try { s = XLSX.SSF.format(fmt, cell.v); } catch { return s; }
  if (!ruMonths || !/mmm/i.test(fmt)) return s;
  const EN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const RU = ['январь', 'февраль', 'март', 'апрель', 'май', 'июнь', 'июль', 'август', 'сентябрь', 'октябрь', 'ноябрь', 'декабрь'];
  const full = /mmmm/i.test(fmt), withDay = /(^|[^d])d{1,2}([^d]|$)/i.test(fmt);
  return s.replace(/[A-Z][a-z]{2,}/g, (w) => {
    const k = EN.findIndex((m) => (full ? m : m.slice(0, 3)) === w);
    if (k < 0) return w;
    if (!full) return RU[k].slice(0, 3);
    return withDay ? RU[k].replace(/[ьй]$/, 'я').replace(/т$/, 'та') : RU[k][0].toUpperCase() + RU[k].slice(1);
  });
}

async function xlsxToPdf(file, onStatus) {
  await loadLib('jszip');
  await loadLib('xlsx');
  const buf = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(buf);
  const parse = (s) => new DOMParser().parseFromString(s, 'application/xml');
  const read = async (p) => { const f = zip.file(p); return f ? parse(await f.async('string')) : null; };
  const K = (el, n) => { if (!el) return null; for (const c of el.children) if (c.localName === n) return c; return null; };
  const KS = (el, n) => (el ? [...el.children].filter((c) => c.localName === n) : []);
  const A = (el, n) => { if (!el) return null; for (const a of el.attributes) if (a.localName === n) return a.value; return null; };
  const AN = (el, n, d = null) => { const v = A(el, n); if (v == null || v === '') return d; const x = parseFloat(v); return Number.isFinite(x) ? x : d; };
  const on = (el) => !!el && !/^(0|false)$/i.test(A(el, 'val') || '1');

  const wbx = await read('xl/workbook.xml');
  if (!wbx) throw new Error('Повреждённый XLSX.');
  // значения и их вид (формат чисел, даты) — по правилам Excel, через SheetJS
  const wb = XLSX.read(buf, { type: 'array', cellNF: true, cellText: true, cellDates: false });
  // ширина строки в пунктах: шрифты PDF совпадают по ширине с Calibri, Arial, Times New Roman, Courier New
  const pen = document.createElement('canvas').getContext('2d');
  const FAMILY = { Carlito: 'Calibri, Carlito', Arimo: 'Arial, Arimo', Tinos: '"Times New Roman", Tinos', Cousine: '"Courier New", Cousine' };
  const textWidth = (s, fam, f, size) => { pen.font = `${f.i ? 'italic ' : ''}${f.b ? 'bold ' : ''}100px ${FAMILY[fam] || fam}`; return pen.measureText(s).width * size / 100; };

  /* ---- тема и цвета ---- */
  const themeColors = [];
  {
    const th = await read('xl/theme/theme1.xml');
    const cs = th && th.getElementsByTagNameNS('*', 'clrScheme')[0];
    if (cs) {
      const get = (n) => { const e = K(cs, n); const v = e && e.firstElementChild; return v ? (A(v, 'val') && v.localName === 'srgbClr' ? A(v, 'val') : A(v, 'lastClr') || (/window$/i.test(A(v, 'val') || '') ? 'FFFFFF' : '000000')) : '000000'; };
      // порядок тем Excel: lt1, dk1, lt2, dk2, accent1–6, hlink, folHlink
      themeColors.push(get('lt1'), get('dk1'), get('lt2'), get('dk2'), get('accent1'), get('accent2'), get('accent3'), get('accent4'), get('accent5'), get('accent6'), get('hlink'), get('folHlink'));
    }
  }
  const tint = (hex, t) => {
    if (!t) return hex;
    // как Excel: меняется яркость (HSL), а тон и насыщенность остаются — иначе тёмные оттенки выходят серее
    const n = parseInt(hex, 16), [r, g, b] = [n >> 16 & 255, n >> 8 & 255, n & 255].map((c) => c / 255);
    const mx = Math.max(r, g, b), mn = Math.min(r, g, b), d = mx - mn, l = (mx + mn) / 2;
    const s = d ? d / (1 - Math.abs(2 * l - 1)) : 0;
    const h = !d ? 0 : mx === r ? ((g - b) / d + 6) % 6 : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
    const l2 = t < 0 ? l * (1 + t) : l + (1 - l) * t, a = s * Math.min(l2, 1 - l2);
    // канал цвета по формуле HSL → RGB, q — сдвиг канала
    return [0, 8, 4].map((q) => { const k = (q + h * 2) % 12; return Math.round(255 * (l2 - a * Math.max(-1, Math.min(k - 3, 9 - k, 1)))).toString(16).padStart(2, '0'); }).join('');
  };
  const colorOf = (el) => {
    if (!el) return null;
    let hex = null;
    const rgb = A(el, 'rgb'), th = A(el, 'theme'), ix = A(el, 'indexed');
    if (rgb) hex = rgb.length === 8 ? rgb.slice(2) : rgb;
    else if (th != null) hex = themeColors[+th] || null;
    else if (ix != null) hex = +ix === 64 ? null : XL_INDEXED[+ix] || null;
    if (!hex) return null;
    return '#' + tint(hex, AN(el, 'tint', 0));
  };

  /* ---- стили ---- */
  const st = await read('xl/styles.xml');
  const sroot = st && st.documentElement;
  const fonts = KS(K(sroot, 'fonts'), 'font').map((f) => ({
    name: A(K(f, 'name'), 'val') || 'Calibri', sz: AN(K(f, 'sz'), 'val', 11),
    b: on(K(f, 'b')), i: on(K(f, 'i')), u: !!K(f, 'u') && A(K(f, 'u'), 'val') !== 'none', s: on(K(f, 'strike')),
    color: colorOf(K(f, 'color')),
  }));
  const fills = KS(K(sroot, 'fills'), 'fill').map((f) => {
    const p = K(f, 'patternFill');
    if (!p || !A(p, 'patternType') || A(p, 'patternType') === 'none') return null;
    return colorOf(K(p, 'fgColor')) || colorOf(K(p, 'bgColor'));
  });
  const BW = { hair: 0.25, thin: 0.5, dotted: 0.5, dashed: 0.5, dashDot: 0.5, dashDotDot: 0.5, medium: 1.2, mediumDashed: 1.2, mediumDashDot: 1.2, mediumDashDotDot: 1.2, slantDashDot: 1.2, thick: 2, double: 1.5 };
  const borders = KS(K(sroot, 'borders'), 'border').map((b) => {
    const side = (n) => { const e = K(b, n) || K(b, n === 'left' ? 'start' : n === 'right' ? 'end' : n); const s = A(e, 'style'); return s && s !== 'none' ? { w: BW[s] || 0.5, color: colorOf(K(e, 'color')) || '#000000' } : null; };
    return { left: side('left'), right: side('right'), top: side('top'), bottom: side('bottom') };
  });
  const xfs = KS(K(sroot, 'cellXfs'), 'xf').map((x) => {
    const al = K(x, 'alignment');
    return { font: fonts[AN(x, 'fontId', 0)] || fonts[0], fill: fills[AN(x, 'fillId', 0)] || null, border: borders[AN(x, 'borderId', 0)] || {},
      h: A(al, 'horizontal'), v: A(al, 'vertical'), wrap: /^(1|true)$/.test(A(al, 'wrapText') || ''), indent: AN(al, 'indent', 0), rot: AN(al, 'textRotation', 0) };
  });
  const defFont = fonts[0] || { name: 'Calibri', sz: 11 };

  /* ---- «умные таблицы» ---- */
  // Встроенные стили в файл не пишутся, только их имя. Цвета и линии сняты с самого Excel (DisplayFormat, все 60 стилей).
  const tableStyle = (name) => {
    const m = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(name || '');
    if (!m) return null;
    const n = +m[2] - 1, g = Math.floor(n / 7), white = '#ffffff', dark = '#' + (themeColors[1] || '000000');
    if (n < 0 || n >= { Light: 21, Medium: 28, Dark: 11 }[m[1]]) return null;
    const acc = (i) => themeColors[3 + i] || ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'][i - 1];
    // оттенок цвета стиля; у чёрных стилей вместо светлых оттенков — серые от фона
    const shades = (i) => (i ? (v) => '#' + tint(acc(i), v) : (v) => (v >= 0.6 ? '#' + tint(themeColors[0] || 'ffffff', v >= 0.8 ? -0.15 : -0.35) : dark));
    const c = shades(n % 7), main = c(0), ln = (w, color) => ({ w, color }), dbl = (color) => ln(BW.double, color);
    if (m[1] === 'Light') {
      const l = ln(BW.thin, main);
      if (g === 0) { const font = n % 7 ? c(-0.25) : dark; return { font, headFont: font, totalFont: font, stripe: c(0.8), top: l, bottom: l, headBottom: l, totalTop: l }; }
      if (g === 1) return { font: dark, headFill: main, headFont: white, top: l, bottom: l, left: l, right: l, headBottom: l, stripeLine: l, totalTop: dbl(main) };
      return { font: dark, headFont: dark, stripe: c(0.8), top: l, bottom: l, left: l, right: l, h: l, v: l, headBottom: ln(BW.medium, main), totalTop: dbl(main) };
    }
    if (m[1] === 'Medium') {
      if (g === 0) { const l = ln(BW.thin, c(0.4)); return { font: dark, headFill: main, headFont: white, stripe: c(0.8), top: l, bottom: l, left: l, right: l, h: l, headBottom: l, totalTop: dbl(main) }; }
      if (g === 1) { const l = ln(BW.thin, white), b = ln(BW.thick, white); return { font: dark, fill: c(0.8), stripe: c(0.6), headFill: main, headFont: white, totalFill: main, totalFont: white, colFill: main, colFont: white, h: l, v: l, headBottom: b, totalTop: b }; }
      if (g === 2) {
        const l = n % 7 ? null : ln(BW.thin, dark), b = ln(BW.medium, dark);
        return { font: dark, stripe: shades(0)(0.8), headFill: main, headFont: white, colFill: main, colFont: white, plainTotal: true, top: b, bottom: b, left: l, right: l, h: l, v: l, headBottom: b, totalTop: dbl(dark) };
      }
      const l = ln(BW.thin, c(0.4));
      return { font: dark, fill: c(0.8), stripe: c(0.6), top: l, bottom: l, left: l, right: l, h: l, v: l, headBottom: l, totalTop: ln(BW.medium, main) };
    }
    if (g === 0) {
      const b = ln(BW.medium, white), s = n ? (v) => c(v) : (v) => '#' + tint(dark.slice(1), { 0: 0.45, '-0.25': 0.25, '-0.5': 0.15 }[v]);
      return { font: white, fill: s(0), stripe: s(-0.25), headFill: dark, headFont: white, totalFill: s(-0.5), totalFont: white, colFill: s(-0.25), colFont: white, headBottom: b, totalTop: b, colLine: b };
    }
    // Dark8–11: заливка — от нечётного цвета, шапка — от следующего за ним
    const base = n - 7, body = shades(base ? base * 2 - 1 : 0);
    return { font: dark, fill: body(0.8), stripe: body(0.6), headFill: base ? '#' + acc(base * 2) : dark, headFont: white, plainHead: true, totalTop: dbl(dark) };
  };
  const readTables = async (path) => {
    const dir = path.slice(0, path.lastIndexOf('/')), r = await read(`${dir}/_rels/${path.split('/').pop()}.rels`), out = [];
    if (r) for (const x of r.getElementsByTagNameNS('*', 'Relationship')) {
      if (!/\/table$/.test(x.getAttribute('Type') || '')) continue;
      const d = await read(resolvePath(dir, x.getAttribute('Target'))), t = d && d.documentElement, si = K(t, 'tableStyleInfo'), look = tableStyle(A(si, 'name'));
      if (!look || !A(t, 'ref')) continue;
      const flag = (n) => /^(1|true)$/.test(A(si, n) || '');
      out.push({ ...XLSX.utils.decode_range(A(t, 'ref')), look, head: AN(t, 'headerRowCount', 1), total: AN(t, 'totalsRowCount', 0),
        rows: flag('showRowStripes'), cols: flag('showColumnStripes'), first: flag('showFirstColumn'), last: flag('showLastColumn') });
    }
    return out;
  };
  // вид ячейки таблицы: свои заливка, рамка и цвет букв главнее стиля таблицы (как в Excel); odd — чётность строки среди видимых
  const inTable = (x, t, r, c, odd) => {
    const l = t.look, head = r < t.s.r + t.head, total = r > t.e.r - t.total, body = !head && !total;
    const edge = (t.first && c === t.s.c) || (t.last && c === t.e.c), band = body && ((t.rows && odd) || (t.cols && (c - t.s.c) % 2 === 0));
    const f = x.font || defFont, own = f.color && f.color !== defFont.color;
    const fill = head ? l.headFill || l.fill : total ? l.totalFill || l.fill : (edge && l.colFill) || (band && l.stripe) || l.fill;
    const color = head ? l.headFont || l.font : total ? l.totalFont || (edge && l.colFont) || l.font : (edge && l.colFont) || l.font;
    const colLine = body && l.colLine, b = x.border || {};
    const stripeLine = band && t.rows && l.stripeLine;
    return { ...x, fill: x.fill || (total && edge && l.colFill && !l.totalFill ? l.colFill : fill) || null,
      font: { ...f, color: own ? f.color : color, b: f.b || (head && !l.plainHead) || (total && !l.plainTotal) || edge },
      border: {
        top: b.top || (r === t.s.r ? l.top : total ? l.totalTop : r === t.s.r + t.head ? l.headBottom : stripeLine || l.h) || null,
        bottom: b.bottom || (r === t.e.r ? l.bottom : head ? l.headBottom : stripeLine || l.h) || null,
        left: b.left || (c === t.s.c ? l.left : (t.last && c === t.e.c && colLine) || l.v) || null,
        right: b.right || (c === t.e.c ? l.right : (t.first && c === t.s.c && colLine) || l.v) || null,
      } };
  };

  /* ---- листы ---- */
  const rels = {};
  {
    const r = await read('xl/_rels/workbook.xml.rels');
    if (r) for (const x of r.getElementsByTagNameNS('*', 'Relationship')) rels[x.getAttribute('Id')] = resolvePath('xl', x.getAttribute('Target'));
  }
  const defined = KS(K(wbx.documentElement, 'definedNames'), 'definedName');
  const sheets = KS(K(wbx.documentElement, 'sheets'), 'sheet').map((s, i) => {
    let rid = ''; for (const a of s.attributes) if (a.localName === 'id' && /relationships/.test(a.namespaceURI || '')) rid = a.value;
    const area = defined.find((d) => A(d, 'name') === '_xlnm.Print_Area' && +A(d, 'localSheetId') === i);
    const titles = defined.find((d) => A(d, 'name') === '_xlnm.Print_Titles' && +A(d, 'localSheetId') === i);
    return { name: A(s, 'name'), hidden: A(s, 'state') && A(s, 'state') !== 'visible', path: rels[rid], area: area && area.textContent, titles: titles && titles.textContent };
  }).filter((s) => !s.hidden && s.path);

  const usedFonts = new Map();
  const useFont = (fam, b, i) => { const k = b && i ? 'bolditalics' : b ? 'bold' : i ? 'italics' : 'normal'; if (!usedFonts.has(fam)) usedFonts.set(fam, new Set()); usedFonts.get(fam).add(k); };
  const parts = []; // листы: таблица + её разбивка на страницы (для вёрстки кусками в нескольких потоках)
  let skipped = 0, anchorsLeft = 300;

  for (let si = 0; si < sheets.length; si++) {
    const sh = sheets[si];
    onStatus && onStatus(`Лист «${sh.name}»…`);
    // данные листа (тысячи строк) читаем простым разбором текста: через DOM это в разы дольше; остальное — DOM
    const sf = zip.file(sh.path);
    if (!sf) continue;
    const sxml = await sf.async('string');
    const sdA = sxml.search(/<(?:\w+:)?sheetData\b/), sdB = sxml.search(/<\/(?:\w+:)?sheetData>/);
    const sdEnd = sdB >= 0 ? sdB + sxml.slice(sdB).indexOf('>') + 1 : -1;
    const sheetData = sdA >= 0 && sdEnd > sdA ? sxml.slice(sdA, sdEnd) : '';
    const sx = parse(sheetData ? sxml.slice(0, sdA) + sxml.slice(sdEnd) : sxml);
    const root = sx.documentElement;
    if (!root || sx.getElementsByTagName('parsererror').length) continue;
    const ws = wb.Sheets[sh.name];
    if (!ws || !ws['!ref']) continue;
    const drawingEl = K(root, 'drawing');
    // область печати или используемый диапазон
    let range = XLSX.utils.decode_range(ws['!ref']);
    if (sh.area) { try { range = XLSX.utils.decode_range(sh.area.split(',')[0].replace(/^.*!/, '').replace(/\$/g, '')); } catch { /* весь лист */ } }
    // область целыми столбцами ($A:$H) или строками ($1:$40): недостающее — из используемого диапазона
    { const used = XLSX.utils.decode_range(ws['!ref'] || 'A1'); if (range.s.r < 0 || range.e.r < 0) { range.s.r = used.s.r; range.e.r = used.e.r; } if (range.s.c < 0 || range.e.c < 0) { range.s.c = used.s.c; range.e.c = used.e.c; } }

    // стиль каждой ячейки (индекс s) из XML листа
    const styleAt = {};
    const rowInfo = {};
    {
      const at = (s, n) => { const m = new RegExp('(?:^|\\s)' + n + '="([^"]*)"').exec(s); return m ? m[1] : null; };
      const num = (v, d) => { const x = parseFloat(v); return Number.isFinite(x) ? x : d; };
      // открывающий тег строки — выражением, конец строки — indexOf один раз: без поиска «до конца текста» на каждой строке
      // (строки без </row> в подделанном файле иначе разбирались бы часами)
      const rowRe = /<((?:\w+:)?)row\b([^>]*?)(\/?)>/g, cellRe = /<(?:\w+:)?c\b([^>]*?)\/?>/g;
      let m, prevR = -1;
      while ((m = rowRe.exec(sheetData))) {
        const ra = m[2], rv = at(ra, 'r'), r = rv ? num(rv, 0) - 1 : prevR + 1;
        prevR = r;
        rowInfo[r] = { ht: num(at(ra, 'ht'), null), hidden: /^(1|true)$/.test(at(ra, 'hidden') || ''), s: /^(1|true)$/.test(at(ra, 'customFormat') || '') ? num(at(ra, 's'), 0) : null };
        if (m[3]) continue; // <row/>
        const end = sheetData.indexOf('</' + m[1] + 'row>', rowRe.lastIndex);
        if (end < 0) break; // нет закрытия — файл повреждён, дальше не ищем
        const inner = sheetData.slice(rowRe.lastIndex, end);
        rowRe.lastIndex = end;
        let c, prevC = -1;
        cellRe.lastIndex = 0;
        while ((c = cellRe.exec(inner))) {
          const ca = c[1], ref = at(ca, 'r');
          const col = ref ? XLSX.utils.decode_cell(ref).c : prevC + 1;
          prevC = col;
          const s = num(at(ca, 's'), 0);
          if (s) styleAt[ref || XLSX.utils.encode_cell({ r, c: col })] = s;
        }
      }
    }
    const colInfo = {};
    const fmtPr = K(root, 'sheetFormatPr');
    const defW = AN(fmtPr, 'defaultColWidth', null) ?? (AN(fmtPr, 'baseColWidth', 8) + 0.71);
    const defH = AN(fmtPr, 'defaultRowHeight', 15);
    for (const col of KS(K(root, 'cols'), 'col')) for (let c = AN(col, 'min', 1) - 1; c <= AN(col, 'max', 1) - 1 && c < 16384; c++) colInfo[c] = { w: AN(col, 'width', defW), hidden: A(col, 'hidden') === '1', s: AN(col, 'style', 0) };

    const tables = await readTables(sh.path);
    const tableAt = (r, c) => tables.find((t) => r >= t.s.r && r <= t.e.r && c >= t.s.c && c <= t.e.c);

    // обрезаем пустые хвосты (без значений, рамок и заливки)
    const has = (r, c) => {
      if (tables.length && tableAt(r, c)) return true;
      const a = XLSX.utils.encode_cell({ r, c });
      const cell = ws[a];
      if (cell && cell.v != null && cell.v !== '') return true;
      const x = xfs[styleAt[a] || 0];
      return !!(x && (x.fill || x.border.left || x.border.right || x.border.top || x.border.bottom));
    };
    // диапазон «на весь лист» (A1:XFD1048576) — сужаем до ячеек, которые реально есть в файле, иначе перебор миллиардов ячеек
    { let mr = range.s.r, mc = range.s.c;
      for (const a of [...Object.keys(ws), ...Object.keys(styleAt)]) { if (a[0] === '!') continue; const d = XLSX.utils.decode_cell(a); if (d.r > mr) mr = d.r; if (d.c > mc) mc = d.c; }
      range.e.r = Math.min(range.e.r, mr); range.e.c = Math.min(range.e.c, mc); }
    let r1 = range.e.r, c1 = range.e.c;
    while (r1 > range.s.r && ![...Array(c1 - range.s.c + 1)].some((_, k) => has(r1, range.s.c + k))) r1--;
    while (c1 > range.s.c && ![...Array(r1 - range.s.r + 1)].some((_, k) => has(range.s.r + k, c1))) c1--;
    const rows = [], cols = [];
    for (let r = range.s.r; r <= r1; r++) if (!(rowInfo[r] && rowInfo[r].hidden)) rows.push(r);
    for (let c = range.s.c; c <= c1; c++) if (!(colInfo[c] && colInfo[c].hidden)) cols.push(c);
    if (!rows.length || !cols.length) continue;

    // ширины: символы Excel → pt (как в Excel при шрифте Calibri 11)
    const colW = cols.map((c) => Math.max(2, ((colInfo[c] ? colInfo[c].w : defW) * 7 + 5) * 0.75));
    const rowH = rows.map((r) => (rowInfo[r] && rowInfo[r].ht != null ? rowInfo[r].ht : defH));

    // страница: размер, ориентация, поля, масштаб
    const ps = K(root, 'pageSetup'), pm = K(root, 'pageMargins');
    const fitToPage = A(K(K(root, 'sheetPr'), 'pageSetUpPr'), 'fitToPage') === '1';
    let landscape = A(ps, 'orientation') === 'landscape';
    const paper = AN(ps, 'paperSize', 9) === 8 ? [842, 1191] : [595.28, 841.89];
    const margins = [AN(pm, 'left', 0.7) * 72, AN(pm, 'top', 0.75) * 72, AN(pm, 'right', 0.7) * 72, AN(pm, 'bottom', 0.75) * 72];
    const totalW = colW.reduce((a, b) => a + b, 0);
    const availW = (o) => (o ? paper[1] : paper[0]) - margins[0] - margins[2];
    // широкая таблица на книжном листе, если явно не задано — переворачиваем
    if (!A(ps, 'orientation') && totalW > availW(false) && totalW <= availW(true) * 1.6) landscape = true;
    let k = AN(ps, 'scale', 100) / 100;
    if (fitToPage && AN(ps, 'fitToWidth', 1) >= 1) k = Math.min(1, availW(landscape) / totalW);
    if (totalW * k > availW(landscape)) k = availW(landscape) / totalW; // в PDF всё должно влезать по ширине
    k = Math.max(0.3, k);

    // объединённые ячейки
    const merges = (ws['!merges'] || []).map((m) => ({ ...m }));
    const mergeAt = {};
    for (const m of merges) mergeAt[XLSX.utils.encode_cell(m.s)] = m;
    const covered = new Set();
    for (const m of merges) for (let r = m.s.r; r <= Math.min(m.e.r, r1); r++) for (let c = m.s.c; c <= Math.min(m.e.c, c1); c++) if (r !== m.s.r || c !== m.s.c) covered.add(r + ':' + c);

    const R = rows.length, C = cols.length;
    const ri = new Map(rows.map((r, i) => [r, i])), ci = new Map(cols.map((c, i) => [c, i]));
    // границы: у края ячейки — своя рамка или рамка соседа; видна, если её задал хоть один
    // «три ячейки по углам листа» дали бы миллиарды клеток — такую таблицу не верстаем (будет простая таблица)
    if (R * C > (typeof IS_PHONE !== 'undefined' && IS_PHONE ? 1e6 : 3e6)) throw new Error('Таблица слишком большая для вёрстки PDF.');
    const H = Array.from({ length: R + 1 }, () => Array(C).fill(null));
    const V = Array.from({ length: R }, () => Array(C + 1).fill(null));
    const heavier = (a, b) => (!a ? b : !b ? a : b.w > a.w ? b : a);
    const gridLines = A(K(root, 'printOptions'), 'gridLines') === '1';
    const thin = { w: 0.25, color: '#c8c8c8' };
    const plainXf = (r, c) => xfs[styleAt[XLSX.utils.encode_cell({ r, c })] ?? (rowInfo[r] && rowInfo[r].s) ?? (colInfo[c] && colInfo[c].s) ?? 0] || xfs[0] || { font: defFont, border: {} };
    // полосы таблицы считаются по видимым строкам, как в Excel
    const oddRow = tables.map((t) => { const s = new Set(); let q = 0; for (const r of rows) if (r >= t.s.r + t.head && r <= t.e.r - t.total && q++ % 2 === 0) s.add(r); return s; });
    const styled = new Map();
    const xfAt = (r, c) => {
      const t = tables.length ? tableAt(r, c) : null;
      if (!t) return plainXf(r, c);
      const key = r * 16384 + c;
      if (!styled.has(key)) styled.set(key, inTable(plainXf(r, c), t, r, c, oddRow[tables.indexOf(t)].has(r)));
      return styled.get(key);
    };
    // последний номер в списке (по возрастанию), не больший lim — без разворота огромного массива в аргументы
    const lastUpTo = (arr, from, lim) => { let q = from; while (q + 1 < arr.length && arr[q + 1] <= lim) q++; return q; };
    for (let i = 0; i < R; i++) for (let j = 0; j < C; j++) {
      const r = rows[i], c = cols[j];
      if (covered.has(r + ':' + c)) continue;
      const m = mergeAt[XLSX.utils.encode_cell({ r, c })];
      // объединение: правая/нижняя граница берётся у последней ячейки
      const i2 = m ? lastUpTo(rows, i, m.e.r) + 1 : i + 1;
      const j2 = m ? lastUpTo(cols, j, m.e.c) + 1 : j + 1;
      const b = xfAt(r, c).border;
      const bEnd = m ? xfAt(m.e.r, m.e.c).border : b;
      for (let jj = j; jj < j2; jj++) { H[i][jj] = heavier(H[i][jj], b.top || (gridLines && thin)); H[i2][jj] = heavier(H[i2][jj], bEnd.bottom || b.bottom || (gridLines && thin)); }
      for (let ii = i; ii < i2; ii++) { V[ii][j] = heavier(V[ii][j], b.left || (gridLines && thin)); V[ii][j2] = heavier(V[ii][j2], bEnd.right || b.right || (gridLines && thin)); }
    }

    // текст без «переноса по словам» в Excel заходит на пустые соседние ячейки справа — повторяем это
    const overflow = {}, overCovered = new Set();
    for (let i = 0; i < R; i++) for (let j = 0; j < C; j++) {
      const r = rows[i], c = cols[j];
      const a = XLSX.utils.encode_cell({ r, c });
      const cell = ws[a];
      if (!cell || cell.t !== 's' || covered.has(r + ':' + c) || mergeAt[a]) continue;
      const x = xfAt(r, c);
      if (x.wrap || (x.h && !['left', 'general'].includes(x.h))) continue;
      const text = cell.w != null ? cell.w : String(cell.v);
      const need = text.length * (x.font || defFont).sz * k * 0.5 + 4;
      let span = 1, have = colW[j] * k;
      while (have < need && j + span < C) {
        const r2 = rows[i], c2 = cols[j + span], a2 = XLSX.utils.encode_cell({ r: r2, c: c2 });
        const nb = ws[a2];
        if ((nb && nb.v != null && nb.v !== '') || covered.has(r2 + ':' + c2) || mergeAt[a2] || V[i][j + span] || xfAt(r2, c2).fill) break;
        have += colW[j + span] * k;
        span++;
      }
      if (span > 1) { overflow[i + ':' + j] = span; for (let s2 = 1; s2 < span; s2++) overCovered.add(i + ':' + (j + s2)); }
    }

    // высота линий над строками (наибольшая в строке)
    const hW = H.map((line) => { let mx = -1; for (const b of line) if (b) mx = Math.max(mx, b.w); return mx < 0 ? 0.5 : mx; });
    const body = [];
    for (let i = 0; i < R; i++) {
      const out = [];
      for (let j = 0; j < C; j++) {
        const r = rows[i], c = cols[j];
        if (covered.has(r + ':' + c) || overCovered.has(i + ':' + j)) { out.push({}); continue; }
        const a = XLSX.utils.encode_cell({ r, c });
        const cell = ws[a];
        const x = xfAt(r, c);
        const f = x.font || defFont;
        const m = mergeAt[a];
        const cs = m ? cols.filter((cc) => cc >= m.s.c && cc <= m.e.c).length : (overflow[i + ':' + j] || 1);
        const rs = m ? rows.filter((rr) => rr >= m.s.r && rr <= m.e.r).length : 1;
        let text = cell ? (cell.w != null ? cell.w : cell.v != null ? String(cell.v) : '') : '';
        if (cell && cell.t === 'e') text = cell.w || '#ERR';
        else if (cell) text = excelText(cell, text);
        const fam = docxPdfFont(f.name);
        useFont(fam, f.b, f.i);
        const isNum = cell && (cell.t === 'n' || cell.t === 'd');
        const h = x.h && x.h !== 'general' ? x.h : isNum ? 'right' : cell && cell.t === 'b' ? 'center' : 'left';
        const node = {
          text: text === '' ? ' ' : text, font: fam, fontSize: Math.max(3, f.sz * k), bold: f.b || undefined, italics: f.i || undefined,
          color: f.color || undefined, decoration: [f.u && 'underline', f.s && 'lineThrough'].filter(Boolean),
          alignment: { center: 'center', centerContinuous: 'center', right: 'right', justify: 'justify', distributed: 'justify' }[h] || 'left',
          border: [!!V[i][j], !!H[i][j], !!V[i][j + cs], !!H[Math.min(R, i + rs)][j]],
          borderColor: [(V[i][j] || {}).color || '#000', (H[i][j] || {}).color || '#000', (V[i][j + cs] || {}).color || '#000', (H[Math.min(R, i + rs)][j] || {}).color || '#000'],
          margin: [2 * k + (x.indent || 0) * 7 * k, 1 * k, 2 * k, 1 * k],
        };
        // без «переноса по словам» Excel пишет в одну строку: если текст входит в ячейку, не переносим и мы
        if (!x.wrap && text && !text.includes('\n')) {
          let cellW = 0;
          for (let q = j; q < Math.min(C, j + cs); q++) cellW += colW[q] * k;
          if (text.length * node.fontSize > cellW) {
            const w = textWidth(text, fam, f, node.fontSize);
            if (w <= cellW + 0.5) {
              node.noWrap = true;
              const side = Math.max(0, (cellW - w) / 2);
              if (!x.indent && side < 2 * k) node.margin[0] = node.margin[2] = side;
            }
          }
        }
        if (!node.decoration.length) delete node.decoration;
        if (x.fill) node.fillColor = x.fill;
        if (cs > 1) node.colSpan = cs;
        if (rs > 1) node.rowSpan = rs;
        // вертикальное выравнивание: у Excel по умолчанию — по нижнему краю
        const lines = Math.max(1, String(text).split('\n').length);
        // высота строки в Excel — вместе с линией; если с отступами текст не входит, уменьшаем отступы, а не увеличиваем строку
        const room = rowH[i] * k - hW[i] - f.sz * k * (fam === 'Carlito' ? 1.23 : 1.16) * lines, free = room - 2 * k;
        if (rs === 1 && free < 0) node.margin[1] = node.margin[3] = Math.max(0, room / 2);
        if (rs === 1 && free > 1 && x.v !== 'top') node.margin[1] += x.v === 'center' ? free / 2 : free;
        out.push(node);
      }
      body.push(out);
    }
    const widths = colW.map((w) => w * k);
    // повтор шапки (сквозные строки)
    let headerRows = 0;
    if (sh.titles) { const mt = /\$?(\d+):\$?(\d+)/.exec(sh.titles); if (mt) headerRows = rows.filter((r) => r >= +mt[1] - 1 && r <= +mt[2] - 1).length; }
    // толщина линий: одна на строку/столбец (так её спрашивает pdfmake) — считаем заранее, массивом (уходит в поток вёрстки)
    const vW = Array.from({ length: C + 1 }, (_, jj) => { let mx = -1; for (const r of V) if (r[jj]) mx = Math.max(mx, r[jj].w); return mx < 0 ? 0.5 : mx; });
    const heights = rowH.map((hh, i) => Math.max(1, hh * k - hW[i]));
    // где начинаются страницы (оценка: высоты строк заданы, строки не разрываются) и где резать нельзя (объединение по строкам)
    const noCut = new Uint8Array(R + 1);
    for (const m of merges) { const a = ri.get(m.s.r); if (a == null) continue; const b = lastUpTo(rows, a, m.e.r); for (let q = a + 1; q <= b; q++) noCut[q] = 1; }
    if (headerRows >= R) headerRows = 0;
    const pageH = (landscape ? paper[0] : paper[1]) - margins[1] - margins[3];
    const headH = heights.slice(0, headerRows).reduce((a, b) => a + b, 0);
    const pageStarts = [headerRows];
    for (let i = headerRows, y = headH + (sheets.length > 1 ? 14 : 0); i < R; i++) {
      if (y + heights[i] > pageH && y > headH) { pageStarts.push(i); y = headH; }
      y += heights[i];
    }
    const title = sheets.length > 1 ? (useFont('Arimo', true, false), { text: sh.name, font: 'Arimo', bold: true, fontSize: 9, color: '#666', margin: [0, 0, 0, 4] }) : null;
    const part = { landscape, paper, margins, title, widths, heights, body, headerRows, hW, vW, noCut, pageStarts, extras: [] };
    parts.push(part);
    // диаграммы и картинки листа — под таблицей (charts.js рисует диаграмму по числам из файла)
    if (drawingEl) {
      let drawn = 0, total = 0;
      const urlCache = new Map(); // одна и та же картинка/диаграмма в сотнях мест — готовим один раз
      try {
        const relsOf = async (p) => {
          const dir = p.slice(0, p.lastIndexOf('/')), d = await read(`${dir}/_rels/${p.split('/').pop()}.rels`), m = {};
          if (d) for (const x of d.getElementsByTagNameNS('*', 'Relationship')) if (x.getAttribute('TargetMode') !== 'External') m[x.getAttribute('Id')] = resolvePath(dir, x.getAttribute('Target') || '');
          return m;
        };
        const rid = (el) => { for (const a of el.attributes) if (a.localName === 'id' || a.localName === 'embed') if (/relationships/.test(a.namespaceURI || '')) return a.value; return ''; };
        const dPath = (await relsOf(sh.path))[rid(drawingEl)];
        const dx = dPath && await read(dPath);
        const dRels = dPath ? await relsOf(dPath) : {};
        for (const an of dx ? [...dx.documentElement.children] : []) {
          if (!/Anchor$/.test(an.localName)) continue;
          total++;
          if (anchorsLeft-- <= 0) continue; // больше 300 рисунков на книгу — остальные не переносим (будет сказано)
          // размер: из рамки фигуры, иначе по ячейкам якоря (≈48 пт столбец, 15 пт строка)
          const ext = an.getElementsByTagNameNS('*', 'ext')[0];
          let w = ext ? AN(ext, 'cx', 0) / 12700 : 0, h = ext ? AN(ext, 'cy', 0) / 12700 : 0;
          const fr = K(an, 'from'), to = K(an, 'to');
          if ((!w || !h) && fr && to) {
            const n = (el, t) => +(K(el, t) || {}).textContent || 0;
            w = (n(to, 'col') - n(fr, 'col')) * 48 || 360; h = (n(to, 'row') - n(fr, 'row')) * 15 || 216;
          }
          w = w || 360; h = h || 216;
          let url = null;
          const chartEl = an.getElementsByTagNameNS('*', 'chart')[0];
          const blip = an.getElementsByTagNameNS('*', 'blip')[0];
          const key = chartEl ? 'c:' + dRels[rid(chartEl)] + ':' + Math.round(w) + 'x' + Math.round(h) : blip ? 'i:' + dRels[rid(blip)] : '';
          if (urlCache.has(key)) url = urlCache.get(key);
          else if (chartEl && dRels[rid(chartEl)]) { await loadLib('charts'); url = ooxmlChartPng(await read(dRels[rid(chartEl)]), w, h); }
          else if (blip && dRels[rid(blip)]) {
            const p = dRels[rid(blip)], f = zip.file(p), e = p.split('.').pop().toLowerCase();
            if (f && (e === 'png' || e === 'jpg' || e === 'jpeg')) {
              // формат — по первым байтам, не по имени: битая «картинка» уронила бы вёрстку всей таблицы
              const u8 = await f.async('uint8array');
              const isPng = u8[0] === 0x89 && u8[1] === 0x50 && u8[2] === 0x4e && u8[3] === 0x47, isJpg = u8[0] === 0xff && u8[1] === 0xd8;
              // огромная картинка (30000×30000 весит мегабайты, а в памяти — гигабайты) — не рисуем
              const big = isPng ? (u8[16] << 24 | u8[17] << 16 | u8[18] << 8 | u8[19]) * (u8[20] << 24 | u8[21] << 16 | u8[22] << 8 | u8[23]) : ((jpegInfo(u8) || {}).w || 0) * ((jpegInfo(u8) || {}).h || 0);
              if ((isPng || isJpg) && !(big > (typeof IS_PHONE !== 'undefined' && IS_PHONE ? 16e6 : 25e6) || big < 0)) url = `data:image/${isPng ? 'png' : 'jpeg'};base64,${bytesToBase64(u8)}`;
            }
          }
          if (key) urlCache.set(key, url);
          if (!url) continue;
          part.extras.push({ image: url, fit: [Math.min(w, 520), Math.min(h, 700)], margin: [0, 8, 0, 0] });
          drawn++;
        }
      } catch (e) { console.warn('Рисунки листа:', e); }
      if (drawn < total || !total) skipped++;
    }
  }
  if (!parts.length) throw new Error('В книге нет данных для печати.');
  await loadLib('pdfmake');
  await loadLib('pdfmakeFonts');
  await docxLoadFonts(usedFonts, onStatus);

  // куски по ~страницам: большая книга верстается в нескольких потоках одновременно, затем склеивается
  const totalPages = parts.reduce((n, p) => n + p.pageStarts.length, 0);
  const threads = xlsxThreads();
  const perChunk = Math.max(25, Math.min(150, Math.ceil(totalPages / (threads * 2))));
  const defaultStyle = { font: docxPdfFont(defFont.name), fontSize: defFont.sz };
  const jobs = [];
  for (const p of parts) {
    const R = p.body.length, hr = p.headerRows;
    // границы кусков: начало каждой perChunk-й страницы, не посреди объединённых по строкам ячеек
    const cuts = [];
    for (let q = perChunk; q < p.pageStarts.length; q += perChunk) {
      let a = p.pageStarts[q];
      while (a < R && p.noCut[a]) a++;
      if (a < R && a > (cuts.at(-1) || hr)) cuts.push(a);
    }
    const bounds = [hr, ...cuts, R];
    for (let c = 0; c + 1 < bounds.length; c++) {
      const a = bounds[c], b = bounds[c + 1];
      if (a >= b && !(c === 0 && hr)) continue;
      const idx = [...Array(hr).keys(), ...Array.from({ length: b - a }, (_, q) => a + q)];
      const h = idx.map((i, q) => (q === hr && hr && a !== hr ? Math.max(p.hW[hr], p.hW[a]) : p.hW[i]));
      h.push(p.hW[b]);
      const content = [];
      if (c === 0 && p.title) content.push(p.title);
      content.push({
        table: { widths: p.widths, heights: idx.map((i) => p.heights[i]), body: idx.map((i) => p.body[i]), headerRows: hr || undefined, dontBreakRows: true },
        layout: { _h: h, _v: p.vW },
      });
      if (c + 2 === bounds.length) content.push(...p.extras);
      jobs.push({
        pageSize: { width: p.paper[0], height: p.paper[1] }, pageOrientation: p.landscape ? 'landscape' : 'portrait',
        pageMargins: p.margins, content, defaultStyle, info: { title: baseOf(file.name) },
      });
    }
  }
  onStatus && onStatus('Создание PDF…');
  const timeout = Math.max(90000, layoutTimeout(file.size * 4));
  const bufs = await xlsxLayoutJobs(jobs, Math.min(threads, jobs.length), timeout, (done) => onStatus && jobs.length > 1 && onStatus(`Создание PDF: готово ${done} из ${jobs.length} частей…`));
  if (bufs.length === 1) return { blob: new Blob([bufs[0]], { type: 'application/pdf' }), skipped };
  onStatus && onStatus('Сборка PDF…');
  if (typeof Worker !== 'undefined') {
    let w = null, loadFail = false;
    try {
      w = new Worker('pdfmake-worker.js');
      const lib = new URL(CDN.pdflib, location.href).href, list = bufs.map((b) => (b.byteOffset || b.byteLength !== b.buffer.byteLength ? b.slice() : b));
      const merged = await new Promise((resolve, reject) => {
        const t = setTimeout(() => reject(new Error('timeout')), timeout);
        w.onmessage = (e) => { clearTimeout(t); e.data.err ? reject(new Error(e.data.err)) : resolve(e.data.buf); };
        w.onerror = (e) => { clearTimeout(t); e.preventDefault(); loadFail = true; reject(new Error(e.message || 'поток склейки не загрузился')); };
        w.postMessage({ id: 0, merge: { lib, bufs: list, title: baseOf(file.name) } }); // без передачи владения: при сбое куски нужны здесь
      });
      return { blob: new Blob([merged], { type: 'application/pdf' }), skipped };
    } catch (e) {
      // склейку на странице делаем, только если поток не запустился: ошибка памяти там повторилась бы
      if (w && !loadFail) throw e;
      console.warn('Склейка PDF в потоке:', e.message);
    } finally { if (w) w.terminate(); }
  }
  await loadLib('pdflib');
  const out = await PDFLib.PDFDocument.create();
  for (const b of bufs) {
    const src = await PDFLib.PDFDocument.load(b);
    for (const pg of await out.copyPages(src, src.getPageIndices())) out.addPage(pg);
  }
  out.setTitle(baseOf(file.name));
  return { blob: new Blob([await out.save()], { type: 'application/pdf' }), skipped };
}

/** Сколько потоков вёрстки: пределы и замеры — в perf-config.js */
function xlsxThreads() {
  if (typeof Worker === 'undefined') return 1;
  if (typeof window !== 'undefined' && window.BC_THREADS > 0) return window.BC_THREADS; // только для замеров
  const p = typeof PERF_CONFIG !== 'undefined' && PERF_CONFIG.xlsxPdfThreads;
  if (!p) return 2;
  const phone = IS_IOS || IS_PHONE;
  const max = !phone ? p.maxDesktop : (navigator.deviceMemory || 4) >= p.bigMemoryGB ? p.maxPhoneBigMemory : p.maxPhone;
  return Math.max(p.min, Math.min(max, (navigator.hardwareConcurrency || 2) - p.reserveCores));
}

/** Свёрстать куски PDF (pdfmake) в потоках pdfmake-worker.js; если потоков нет или поток упал — на этой странице */
async function xlsxLayoutJobs(jobs, threads, timeout, onDone) {
  const libs = [new URL(CDN.pdfmake, location.href).href, new URL(CDN.pdfmakeFonts, location.href).href];
  const vfs = {}; // свои шрифты (Arimo, Carlito…); Roboto поток берёт из vfs_fonts сам
  for (const f of Object.values(pdfMake.fonts || {})) for (const key of Object.values(f)) if (pdfMake.vfs[key] && !/^Roboto/.test(key)) vfs[key] = pdfMake.vfs[key];
  const fonts = pdfMake.fonts;
  const deadline = Date.now() + timeout;
  // на странице — строго по одному куску: слушатель unhandledrejection общий для window
  let pageChain = Promise.resolve();
  const onPage = (dd) => { const p = pageChain.then(() => onPage1(dd)); pageChain = p.catch(() => {}); return p; };
  const onPage1 = (dd) => new Promise((resolve, reject) => {
    for (const c of dd.content) if (c.layout && c.layout._h) { const h = c.layout._h, v = c.layout._v; c.layout = { hLineWidth: (i) => h[i] ?? 0.5, vLineWidth: (j) => v[j] ?? 0.5, paddingLeft: () => 0, paddingRight: () => 0, paddingTop: () => 0, paddingBottom: () => 0 }; }
    // ошибка pdfmake приходит необработанным отказом промиса — ловим её и ставим предел по времени
    const onRej = (ev) => { ev.preventDefault(); done(new Error(String(ev.reason && ev.reason.message || ev.reason))); };
    const t = setTimeout(() => done(new Error('Вёрстка PDF заняла слишком много времени.')), Math.max(1000, deadline - Date.now()));
    const done = (err, b) => { clearTimeout(t); window.removeEventListener('unhandledrejection', onRej); err ? reject(err) : resolve(b); };
    window.addEventListener('unhandledrejection', onRej);
    try { pdfMake.createPdf(dd).getBuffer((b) => done(null, b)); } catch (e) { done(e); }
  });
  const res = new Array(jobs.length);
  let next = 0, done = 0, stop = false, useWorkers = typeof Worker !== 'undefined';
  const lane = async () => {
    let w = null;
    try {
      while (!stop && next < jobs.length) {
        if (Date.now() > deadline) throw new Error('Вёрстка PDF заняла слишком много времени.');
        const i = next++;
        if (useWorkers) {
          // на страницу переходим, только если поток не создался или не загрузился;
          // ошибка самой вёрстки (в т. ч. нехватка памяти) на странице повторилась бы с ещё меньшим запасом памяти
          let loadFail = false;
          try {
            if (!w) w = new Worker('pdfmake-worker.js');
            res[i] = await new Promise((resolve, reject) => {
              const t = setTimeout(() => reject(new Error('Вёрстка PDF заняла слишком много времени.')), Math.max(1000, deadline - Date.now()));
              w.onmessage = (e) => { clearTimeout(t); e.data.err ? reject(new Error(e.data.err)) : resolve(new Uint8Array(e.data.buf)); };
              w.onerror = (e) => { clearTimeout(t); e.preventDefault(); loadFail = !w.hasResult; reject(new Error(e.message || 'поток вёрстки не загрузился')); };
              w.postMessage({ id: i, libs, vfs: w.hasFonts ? null : vfs, fonts, dd: jobs[i] }); // шрифты — только в первом сообщении потоку
              w.hasFonts = true;
            });
            w.hasResult = true;
          } catch (e) {
            if (w) { w.terminate(); w = null; }
            if (!loadFail && !(e instanceof TypeError || /Worker|SecurityError/.test(e.name || ''))) throw e;
            console.warn('Поток вёрстки PDF:', e.message, '— верстаю на странице');
            useWorkers = false;
            res[i] = await onPage(jobs[i]);
          }
        } else res[i] = await onPage(jobs[i]);
        onDone && onDone(++done);
      }
    } catch (e) { stop = true; throw e; } // остальные дорожки больше не берут куски
    finally { if (w) w.terminate(); }
  };
  await Promise.all(Array.from({ length: Math.max(1, threads) }, lane));
  return res;
}
