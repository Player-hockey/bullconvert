/* RTF и ODT → DOCX со всем оформлением: шрифты, списки, таблицы, сноски, колонтитулы, картинки, формулы.
 * Дальше документ идёт тем же путём, что и любой DOCX. Меры: абзацы — твипы (1/20 пт), кегль — половины пункта. */
'use strict';

const RICH_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
// без управляющих знаков и половинок «двойных» знаков: с ними Word не открывает файл
const richEsc = (s) => escapeXml(String(s).replace(/[\ud800-\udbff][\udc00-\udfff]|[\ud800-\udfff\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, (c) => (c.length > 1 ? c : '')));
const richInt = (v, lo, hi) => Math.max(lo, Math.min(hi, Math.round(v) || 0));

/**
 * Сборщик DOCX. Абзац — { p, runs, sect }, таблица — { rows, ind, jc, side }.
 * run: { t, c } текст, { img, w, h } картинка (пт), { math } формула, { note } сноска, { fld } номер страницы, { br } разрыв.
 */
function richDocx() {
  const media = [], links = [], notes = [], parts = [], nums = [];
  let usedHeading = 0;
  const styleNames = []; // стили документа: нужны только их различия (интервал между абзацами одного стиля)

  const border = (b, tag) => {
    if (!b) return '';
    if (!b.style || b.style === 'none') return `<w:${tag} w:val="nil"/>`;
    return `<w:${tag} w:val="${b.style}" w:sz="${richInt((b.w || 10) * 0.4, 2, 96)}" w:space="${richInt((b.sp || 0) / 20, 0, 31)}" w:color="${b.color || 'auto'}"/>`;
  };
  const rPr = (c) => {
    const o = [];
    if (c.font) { const f = richEsc(c.font); o.push(`<w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}"/>`); }
    if (c.b) o.push('<w:b/>');
    if (c.i) o.push('<w:i/>');
    if (c.caps) o.push('<w:caps/>');
    if (c.scaps) o.push('<w:smallCaps/>');
    if (c.s) o.push('<w:strike/>');
    if (c.ds) o.push('<w:dstrike/>');
    if (c.color) o.push(`<w:color w:val="${c.color}"/>`);
    if (c.sp) o.push(`<w:spacing w:val="${richInt(c.sp, -1000, 1000)}"/>`);
    if (c.pos) o.push(`<w:position w:val="${richInt(c.pos, -1000, 1000)}"/>`);
    o.push(`<w:sz w:val="${richInt(c.sz || 24, 2, 3276)}"/>`);
    if (c.mark) o.push(`<w:highlight w:val="${c.mark}"/>`);
    if (c.u) o.push(`<w:u w:val="${c.u}"/>`);
    if (c.bg) o.push(`<w:shd w:val="clear" w:color="auto" w:fill="${c.bg}"/>`);
    if (c.va) o.push(`<w:vertAlign w:val="${c.va}"/>`);
    return `<w:rPr>${o.join('')}</w:rPr>`;
  };
  const pPr = (p, sect) => {
    const o = [];
    if (p.head) { usedHeading |= 1 << p.head; o.push(`<w:pStyle w:val="Heading${p.head}"/>`); }
    else if (p.style) { if (!styleNames.includes(p.style)) styleNames.push(p.style); o.push(`<w:pStyle w:val="S${styleNames.indexOf(p.style)}"/>`); }
    if (p.keepn) o.push('<w:keepNext/>');
    if (p.keep) o.push('<w:keepLines/>');
    if (p.pagebb) o.push('<w:pageBreakBefore/>');
    if (p.num) o.push(`<w:numPr><w:ilvl w:val="${richInt(p.lvl, 0, 8)}"/><w:numId w:val="${p.num}"/></w:numPr>`);
    const b = [['t', 'top'], ['l', 'left'], ['b', 'bottom'], ['r', 'right']].map(([k, tag]) => p.bdr && border(p.bdr[k], tag)).filter(Boolean).join('');
    if (b) o.push(`<w:pBdr>${b}</w:pBdr>`);
    if (p.bg) o.push(`<w:shd w:val="clear" w:color="auto" w:fill="${p.bg}"/>`);
    if (p.tabs && p.tabs.length) o.push(`<w:tabs>${p.tabs.map((t) => `<w:tab w:val="${t.val || 'left'}"${t.leader ? ` w:leader="${t.leader}"` : ''} w:pos="${richInt(t.pos, -31000, 31000)}"/>`).join('')}</w:tabs>`);
    o.push(`<w:spacing w:before="${richInt(p.sb, 0, 31000)}" w:after="${richInt(p.sa, 0, 31000)}"${p.line ? ` w:line="${richInt(p.line, 1, 31000)}" w:lineRule="${p.rule || 'auto'}"` : ''}/>`);
    const fi = richInt(p.fi, -31000, 31000);
    o.push(`<w:ind w:left="${richInt(p.li, -31000, 31000)}" w:right="${richInt(p.ri, -31000, 31000)}" ${fi < 0 ? `w:hanging="${-fi}"` : `w:firstLine="${fi}"`}/>`);
    if (p.ctx) o.push('<w:contextualSpacing/>');
    if (p.jc) o.push(`<w:jc w:val="${p.jc}"/>`);
    return `<w:pPr>${o.join('')}${p.mark ? rPr(p.mark) : ''}${sect || ''}</w:pPr>`;
  };
  const textXml = (t) => t.split(/([\t\n])/).map((x) => (x === '\t' ? '<w:tab/>' : x === '\n' ? '<w:br/>' : x ? `<w:t xml:space="preserve">${richEsc(x)}</w:t>` : '')).join('');
  const image = (r) => {
    let i = media.indexOf(r.img);
    if (i < 0) i = media.push(r.img) - 1;
    const cx = richInt((r.w || 100) * 12700, 12700, 2e7), cy = richInt((r.h || 100) * 12700, 12700, 2e7), id = i + 1;
    return `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="Рисунок ${id}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="image${id}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="img${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;
  };
  const runXml = (r) => {
    if (r.math) return r.math;
    const pr = rPr(r.c || {});
    if (r.fld) return `<w:fldSimple w:instr=" ${r.fld} "><w:r>${pr}<w:t>1</w:t></w:r></w:fldSimple>`;
    if (r.noteRef) return `<w:r>${pr}<w:footnoteRef/></w:r>`;
    if (r.note) return `<w:r>${pr}<w:footnoteReference w:id="${r.note}"/></w:r>`;
    if (r.br) return `<w:r><w:br w:type="${r.br}"/></w:r>`;
    if (r.img) return `<w:r>${image(r)}</w:r>`;
    return `<w:r>${pr}${textXml(r.t)}</w:r>`;
  };
  const paraXml = (x) => {
    let out = '';
    for (let i = 0; i < x.runs.length;) {
      const link = x.runs[i].link;
      let k = i, s = '';
      while (k < x.runs.length && x.runs[k].link === link) s += runXml(x.runs[k++]);
      out += link ? `<w:hyperlink r:id="link${link}">${s}</w:hyperlink>` : s;
      i = k;
    }
    return `<w:p>${pPr(x.p, x.sect ? sectXml(x.sect) : '')}${out}</w:p>`;
  };
  /** Таблица: у строк могут быть разные границы столбцов — сетка общая, ячейки занимают несколько её делений */
  const tableXml = (t) => {
    const near = (a, b) => Math.abs(a - b) < 12;
    const xs = [];
    for (const r of t.rows) for (const c of r.cells) xs.push(c.x0, c.x1);
    const grid = xs.sort((a, b) => a - b).filter((x, i) => !i || !near(x, xs[i - 1]));
    // испорченный файл не должен забрать всю память: сетка «строки × столбцы» ограничена
    if (grid.length * t.rows.length > 3e6 || grid.length > 5000) throw new Error('Слишком большая таблица.');
    const at = (x) => { let a = 0, b = grid.length - 1; while (b - a > 1) { const m = (a + b) >> 1; if (grid[m] <= x) a = m; else b = m; } return Math.abs(grid[b] - x) < Math.abs(grid[a] - x) ? b : a; };
    const last = grid.length - 1;
    const body = t.rows.map((r) => {
      let end = at(r.cells[0].x0);
      const start = end;
      const cells = r.cells.map((c) => {
        const from = end;
        end = Math.max(at(c.x1), end + 1);
        const B = ['top', 'left', 'bottom', 'right'].map((tag) => c.b && border(c.b[tag[0]], tag)).filter(Boolean).join('');
        const M = c.pad ? `<w:tcMar>${['top', 'left', 'bottom', 'right'].map((k) => `<w:${k} w:w="${richInt(c.pad[k[0]], 0, 31000)}" w:type="dxa"/>`).join('')}</w:tcMar>` : '';
        let inner = blocksXml(c.blocks);
        if (!inner.endsWith('</w:p>')) inner += '<w:p/>'; // ячейка обязана кончаться абзацем
        return `<w:tc><w:tcPr><w:tcW w:w="${richInt(c.x1 - c.x0, 1, 31000)}" w:type="dxa"/>${end - from > 1 ? `<w:gridSpan w:val="${end - from}"/>` : ''}${c.vm ? `<w:vMerge${c.vm === 'first' ? ' w:val="restart"' : ''}/>` : ''}${B ? `<w:tcBorders>${B}</w:tcBorders>` : ''}${c.bg ? `<w:shd w:val="clear" w:color="auto" w:fill="${c.bg}"/>` : ''}${M}${c.va ? `<w:vAlign w:val="${c.va}"/>` : ''}</w:tcPr>${inner}</w:tc>`;
      }).join('');
      const tr = `${start ? `<w:gridBefore w:val="${start}"/>` : ''}${end < last ? `<w:gridAfter w:val="${last - end}"/>` : ''}${r.keep ? '<w:cantSplit/>' : ''}${r.h ? `<w:trHeight w:val="${richInt(Math.abs(r.h), 0, 31000)}" w:hRule="${r.h < 0 ? 'exact' : 'atLeast'}"/>` : ''}${r.head ? '<w:tblHeader/>' : ''}`;
      return `<w:tr>${tr ? `<w:trPr>${tr}</w:trPr>` : ''}${cells}</w:tr>`;
    }).join('');
    const side = t.side || 0;
    return `<w:tbl><w:tblPr><w:tblW w:w="${richInt(grid[last] - grid[0], 1, 31000)}" w:type="dxa"/>${t.jc ? `<w:jc w:val="${t.jc}"/>` : `<w:tblInd w:w="${richInt(grid[0] + side, -31000, 31000)}" w:type="dxa"/>`}<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="${side}" w:type="dxa"/><w:right w:w="${side}" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${grid.slice(1).map((g, i) => `<w:gridCol w:w="${Math.round(g - grid[i])}"/>`).join('')}</w:tblGrid>${body}</w:tbl>`;
  };
  const blocksXml = (list) => list.map((x) => (x.rows ? tableXml(x) : paraXml(x))).join('').replace(/<\/w:tbl><w:tbl>/g, '</w:tbl><w:p/><w:tbl>');
  /** Раздел: { w, h, land, mt, mr, mb, ml, hd, ft, cols, gap, type, title, start, heads: [{ kind, type, blocks }] } */
  const sectXml = (s) => {
    const refs = (s.heads || []).map((h) => {
      if (!h.name) { h.name = `${h.kind}${parts.length + 1}`; parts.push({ name: h.name, kind: h.kind, type: h.type, xml: blocksXml(h.blocks) || '<w:p/>' }); }
      return `<w:${h.kind}Reference w:type="${h.type}" r:id="${h.name}"/>`;
    }).join('');
    const n = (v, d) => richInt(v ?? d, -31000, 31000);
    return `<w:sectPr>${refs}<w:type w:val="${s.type || 'nextPage'}"/><w:pgSz w:w="${richInt(s.w || 11906, 200, 31000)}" w:h="${richInt(s.h || 16838, 200, 31000)}"${s.land ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${n(s.mt, 1134)}" w:right="${n(s.mr, 850)}" w:bottom="${n(s.mb, 1134)}" w:left="${n(s.ml, 1701)}" w:header="${n(s.hd, 720)}" w:footer="${n(s.ft, 720)}" w:gutter="0"/>${s.start != null ? `<w:pgNumType w:start="${richInt(s.start, 0, 32767)}"/>` : ''}${s.cols > 1 ? `<w:cols w:num="${richInt(s.cols, 1, 45)}" w:space="${n(s.gap, 720)}"/>` : ''}${s.title ? '<w:titlePg/>' : ''}</w:sectPr>`;
  };

  return {
    /** Ссылка → номер для run.link; небезопасные адреса отбрасываются */
    link(url) { const u = safeHref(url); return u ? links.push(u) : 0; },
    note(blocks) { return notes.push(blocks); },
    /** Список: 9 уровней { fmt, text, start, jc, suff, c } и начала уровней, отличные от общих */
    num(levels, start = {}) { return nums.push({ levels, start }); },
    async build(blocks, lastSect, base, onStatus) {
      const body = blocksXml(blocks) + sectXml(lastSect);
      if (!/<w:t[ >]|<w:drawing>|<m:t[ >]/.test(body)) throw new Error('В документе не найден текст.');
      const foot = notes.map((n, i) => `<w:footnote w:id="${i + 1}">${blocksXml(n) || '<w:p/>'}</w:footnote>`).join('');
      // одинаковые уровни — общее описание: иначе у продолжения списка была бы своя нумерация
      const abstracts = [...new Set(nums.map((n) => n.levels))];
      const numbering = abstracts.map((levels, k) => `<w:abstractNum w:abstractNumId="${k}">${levels.slice(0, 9).map((l, i) => `<w:lvl w:ilvl="${i}"><w:start w:val="${richInt(l.start ?? 1, 0, 32767)}"/><w:numFmt w:val="${l.fmt || 'decimal'}"/><w:suff w:val="${l.suff || 'tab'}"/><w:lvlText w:val="${richEsc(l.text)}"/><w:lvlJc w:val="${l.jc || 'left'}"/><w:pPr><w:ind w:left="${richInt(l.li, -31000, 31000)}" w:firstLine="0"/></w:pPr>${l.c && l.c.font ? `<w:rPr><w:rFonts w:ascii="${richEsc(l.c.font)}" w:hAnsi="${richEsc(l.c.font)}" w:hint="default"/></w:rPr>` : ''}</w:lvl>`).join('')}</w:abstractNum>`).join('')
        + nums.map((n, i) => `<w:num w:numId="${i + 1}"><w:abstractNumId w:val="${abstracts.indexOf(n.levels)}"/>${Object.entries(n.start).map(([l, v]) => `<w:lvlOverride w:ilvl="${l}"><w:startOverride w:val="${richInt(v, 0, 32767)}"/></w:lvlOverride>`).join('')}</w:num>`).join('');
      let styles = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
      for (let i = 1; i <= 9; i++) if (usedHeading & (1 << i)) styles += `<w:style w:type="paragraph" w:styleId="Heading${i}"><w:name w:val="heading ${i}"/><w:pPr><w:outlineLvl w:val="${i - 1}"/></w:pPr></w:style>`;

      styleNames.forEach((n, i) => { styles += `<w:style w:type="paragraph" w:styleId="S${i}"><w:name w:val="${richEsc(n)}"/></w:style>`; });

      await loadLib('jszip');
      const zip = new JSZip(), HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
      const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', PKG = 'http://schemas.openxmlformats.org/package/2006';
      const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
      const ext = (u) => (/^data:image\/(png|gif|jpeg)/.exec(u) || [0, 'jpeg'])[1];
      const over = (name, type) => `<Override PartName="/word/${name}.xml" ContentType="${CT}${type}+xml"/>`;
      const common = media.map((u, i) => `<Relationship Id="img${i + 1}" Type="${REL}/image" Target="media/image${i + 1}.${ext(u)}"/>`).join('')
        + links.map((u, i) => `<Relationship Id="link${i + 1}" Type="${REL}/hyperlink" Target="${richEsc(u)}" TargetMode="External"/>`).join('');
      const rels = (x) => `${HEAD}<Relationships xmlns="${PKG}/relationships">${x}</Relationships>`;
      const rel = (id, type, target) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}.xml"/>`;
      const even = parts.some((p) => p.type === 'even');
      zip.file('[Content_Types].xml', `${HEAD}<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/>${over('document', 'document.main')}${over('styles', 'styles')}${nums.length ? over('numbering', 'numbering') : ''}${foot ? over('footnotes', 'footnotes') : ''}${even ? over('settings', 'settings') : ''}${parts.map((p) => over(p.name, p.kind)).join('')}</Types>`);
      zip.file('_rels/.rels', rels(`<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/>`));
      zip.file('word/document.xml', `${HEAD}<w:document ${RICH_NS}><w:body>${body}</w:body></w:document>`);
      zip.file('word/styles.xml', `${HEAD}<w:styles ${RICH_NS}><w:docDefaults><w:rPrDefault>${rPr(base)}</w:rPrDefault><w:pPrDefault/></w:docDefaults>${styles}</w:styles>`);
      if (even) zip.file('word/settings.xml', `${HEAD}<w:settings ${RICH_NS}><w:evenAndOddHeaders/></w:settings>`);
      if (nums.length) zip.file('word/numbering.xml', `${HEAD}<w:numbering ${RICH_NS}>${numbering}</w:numbering>`);
      if (foot) {
        zip.file('word/footnotes.xml', `${HEAD}<w:footnotes ${RICH_NS}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>${foot}</w:footnotes>`);
        zip.file('word/_rels/footnotes.xml.rels', rels(common));
      }
      for (const p of parts) {
        const tag = p.kind === 'header' ? 'w:hdr' : 'w:ftr';
        zip.file(`word/${p.name}.xml`, `${HEAD}<${tag} ${RICH_NS}>${p.xml}</${tag}>`);
        zip.file(`word/_rels/${p.name}.xml.rels`, rels(common));
      }
      zip.file('word/_rels/document.xml.rels', rels(rel('rIdS', 'styles', 'styles') + (even ? rel('rIdE', 'settings', 'settings') : '') + (nums.length ? rel('rIdN', 'numbering', 'numbering') : '') + (foot ? rel('rIdF', 'footnotes', 'footnotes') : '') + parts.map((p) => rel(p.name, p.kind, p.name)).join('') + common));
      media.forEach((u, i) => zip.file(`word/media/image${i + 1}.${ext(u)}`, u.slice(u.indexOf(',') + 1), { base64: true }));
      onStatus && onStatus('Сохранение DOCX…');
      return zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
    },
  };
}

/* ============================ RTF ============================ */

/** RTF → дерево: группа — массив из групп, текста (строка), команд { w, a } и байтов числом */
function rtfTree(s) {
  const root = [], stack = [];
  let g = root;
  const re = /([a-zA-Z]{1,40})(-?\d{1,10})? ?/y;
  for (let i = 0; i < s.length;) {
    const c = s[i];
    if (c === '{') {
      // слишком глубокую вложенность (бывает у испорченных файлов) складываем в ту же группу
      if (stack.length < 400) { const n = []; g.push(n); stack.push(g); g = n; } else stack.push(g);
      i++; continue;
    }
    if (c === '}') { g = stack.pop() || root; i++; continue; }
    if (c === '\r' || c === '\n' || c === '\0') { i++; continue; }
    if (c !== '\\') {
      let k = i + 1;
      while (k < s.length && !/[{}\\\r\n\0]/.test(s[k])) k++;
      g.push(s.slice(i, k)); i = k; continue;
    }
    const n = s[i + 1];
    if (n === "'") { const b = parseInt(s.substr(i + 2, 2), 16); if (b >= 0) g.push(b); i += 4; continue; }
    re.lastIndex = i + 1;
    const m = re.exec(s);
    if (!m) { g.push(n === '\r' || n === '\n' ? { w: 'par', a: null } : { w: n, a: null }); i += 2; continue; }
    const a = m[2] === undefined ? null : +m[2];
    i += 1 + m[0].length;
    if (m[1] === 'bin') { const len = Math.max(0, a || 0); g.push({ w: 'bin', data: s.slice(i, i + len) }); i += len; continue; }
    g.push({ w: m[1], a });
  }
  return root;
}

async function rtfToDocx(file, onStatus) {
  const src = new TextDecoder('latin1').decode(new Uint8Array(await file.arrayBuffer()));
  // latin1 в браузере — это windows-1252: возвращаем знакам 0x80–0x9F их коды
  const raw = src.replace(/[^\x00-\xff]/g, (c) => String.fromCharCode(richCp1252().get(c) ?? 63));
  const tree = rtfTree(raw), doc = tree.find((x) => Array.isArray(x)) || tree, X = richDocx();
  const nameOf = (g) => { for (const x of g) { if (Array.isArray(x) || typeof x !== 'object') return ''; if (x.w !== '*') return x.w; } return ''; };
  const groups = (g, name) => g.filter((x) => Array.isArray(x) && (!name || nameOf(x) === name));
  const find = (name) => groups(doc, name)[0] || [];
  const cmd0 = (g, w) => { const x = g.find((y) => y && y.w === w); return x ? x.a : null; };
  const cmd = (g, w) => { const x = g.find((y) => y && y.w === w); return x ? x.a ?? 1 : null; };

  /* ---------- кодировки, шрифты, цвета, стили, списки ---------- */
  const CHARSET = { 77: 'macintosh', 128: 'shift_jis', 129: 'euc-kr', 134: 'gbk', 136: 'big5', 161: 'windows-1253', 162: 'windows-1254', 163: 'windows-1258', 177: 'windows-1255', 178: 'windows-1256', 186: 'windows-1257', 204: 'windows-1251', 222: 'windows-874', 238: 'windows-1250' };
  const CODEPAGE = { 866: 'ibm866', 874: 'windows-874', 932: 'shift_jis', 936: 'gbk', 949: 'euc-kr', 950: 'big5', 10000: 'macintosh', 10007: 'x-mac-cyrillic', 20866: 'koi8-r', 65001: 'utf-8' };
  const acp = cmd(doc, 'ansicpg') || 1252, docCp = CODEPAGE[acp] || 'windows-' + acp;
  const decoders = {};
  const decode = (bytes, cp) => {
    // набор «ANSI» — это windows-1252, но многие программы пишут в нём и русские буквы
    if (cp === 'ansi') cp = bytes.some((b) => b >= 0xC0) ? docCp : 'windows-1252';
    if (cp === 'symbol') return bytes.map((b) => String.fromCharCode(b < 32 ? b : 0xF000 + b)).join('');
    if (!decoders[cp]) { try { decoders[cp] = new TextDecoder(cp); } catch { decoders[cp] = new TextDecoder('windows-1252'); } }
    return decoders[cp].decode(new Uint8Array(bytes));
  };
  /** Простой текст группы без оформления (названия шрифтов, адреса ссылок) */
  const plain = (g, cp = docCp) => {
    let out = '', bytes = [], skip = 0;
    const flush = () => { if (bytes.length) out += decode(bytes, cp); bytes = []; };
    for (const x of g) {
      if (typeof x === 'number') { if (skip) skip--; else bytes.push(x); continue; }
      if (typeof x === 'string') { for (const c of x) { if (skip) { skip--; continue; } if (c.charCodeAt(0) > 127) bytes.push(c.charCodeAt(0)); else { flush(); out += c; } } continue; }
      flush();
      if (Array.isArray(x)) { if (!['falt', 'panose', 'fontemb'].includes(nameOf(x))) out += plain(x, cp); continue; }
      if (x.w === 'u') { out += String.fromCharCode(x.a & 0xFFFF); skip = 1; } else if (/^[\\{}]$/.test(x.w)) out += x.w;
    }
    flush();
    return out;
  };
  const fonts = {}, fontTbl = find('fonttbl');
  // без внутренних скобок шрифты идут подряд: новый начинается с каждой команды \f
  const flat = [];
  if (!groups(fontTbl).length) for (const x of fontTbl) { if (x && x.w === 'f') flat.push([]); if (flat.length) flat[flat.length - 1].push(x); }
  for (const g of flat.length ? flat : groups(fontTbl)) {
    const id = cmd(g, 'f'), set = cmd(g, 'fcharset'), cpg = g.find((x) => x && x.w === 'cpg');
    if (id === null) continue;
    const cp = set === 2 ? 'symbol' : set === 0 && g.some((x) => x && x.w === 'fcharset') ? 'ansi' : CHARSET[set] || (cpg && CODEPAGE[cpg.a]) || docCp;
    fonts[id] = { name: plain(g, cp === 'symbol' ? docCp : cp).split(';')[0].replace(/ (CYR|Cyr|CE|Greek|Tur|Baltic)$/, '').trim(), cp };
  }
  const colors = [];
  { let c = {};
    for (const x of find('colortbl')) {
      if (x && ['red', 'green', 'blue'].includes(x.w)) c[x.w] = x.a & 255;
      else if (typeof x === 'string') for (const ch of x) if (ch === ';') { colors.push('red' in c ? [c.red, c.green, c.blue].map((v) => (v || 0).toString(16).padStart(2, '0')).join('') : ''); c = {}; }
    } }
  const heads = {}, styleName = {}; // стили-заголовки: номер стиля → уровень; названия остальных
  for (const g of groups(find('stylesheet'))) {
    if (g.some((x) => x && (x.w === 'cs' || x.w === 'ts' || x.w === 'ds'))) continue;
    const m = /(?:heading|заголовок)\s*([1-9])/i.exec(plain(g));
    const id = cmd0(g, 's') || 0;
    if (m) heads[id] = +m[1]; else if (id) styleName[id] = plain(g.filter((x) => !Array.isArray(x))).split(';')[0].trim();
  }
  const NFC = { 0: 'decimal', 1: 'upperRoman', 2: 'lowerRoman', 3: 'upperLetter', 4: 'lowerLetter', 5: 'ordinal', 22: 'decimalZero', 23: 'bullet', 58: 'russianLower', 59: 'russianUpper', 255: 'none' };
  const listDefs = {}, numIds = {};
  for (const l of groups(find('listtable'), 'list')) {
    listDefs[cmd(l, 'listid')] = groups(l, 'listlevel').map((g) => {
      const f = fonts[cmd(g, 'f')], lt = groups(g, 'leveltext')[0] || [];
      // первый байт — длина строки; байты 0–8 — место номера уровня
      let text = '', first = true, skip = 0;
      for (const x of lt) {
        if (typeof x === 'number') { if (first) first = false; else if (skip) skip--; else text += x < 9 ? `%${x + 1}` : decode([x], f ? f.cp : docCp); }
        else if (typeof x === 'string') { const s = x.slice(skip); skip = 0; text += s.replace(/;$/, ''); }
        else if (x.w === 'u') { text += String.fromCharCode(x.a & 0xFFFF); skip = 1; }
      }
      const fmt = NFC[cmd(g, 'levelnfcn') ?? cmd(g, 'levelnfc') ?? 0] || 'decimal';
      return { fmt, text, start: cmd(g, 'levelstartat') ?? 1, jc: ['left', 'center', 'right'][cmd(g, 'leveljcn') ?? cmd(g, 'leveljc') ?? 0], suff: ['tab', 'space', 'nothing'][cmd(g, 'levelfollow') ?? 0], li: cmd(g, 'li') || 0, c: fmt === 'bullet' && f ? { font: f.name } : null };
    });
  }
  const lfos = {};
  for (const o of groups(find('listoverridetable'), 'listoverride')) {
    const start = {};
    groups(o, 'lfolevel').forEach((l, i) => { if (cmd(l, 'listoverridestartat') !== null && cmd0(l, 'levelstartat') !== null) start[i] = cmd0(l, 'levelstartat'); });
    lfos[cmd0(o, 'ls')] = { id: cmd(o, 'listid'), start };
  }
  const numOf = (ls) => {
    const l = lfos[ls], def = l && listDefs[l.id];
    if (!def || !def.length) return 0;
    return numIds[ls] || (numIds[ls] = X.num(def, l.start));
  };

  /* ---------- состояние ---------- */
  const deff = cmd0(doc, 'deff') || 0, fontOf = (n) => fonts[n] || { name: '', cp: docCp };
  const plainChr = () => ({ font: fontOf(deff).name, f: deff, sz: 24 });
  const LINE = { brdrs: 'single', brdrth: 'thick', brdrsh: 'single', brdrdb: 'double', brdrdot: 'dotted', brdrdash: 'dashed', brdrdashsm: 'dashed', brdrdashd: 'dotDash', brdrdashdd: 'dotDotDash', brdrhair: 'single', brdrtriple: 'triple', brdrwavy: 'wave', brdrwavydb: 'doubleWave', brdrinset: 'inset', brdroutset: 'outset', brdrtnthsg: 'thinThickSmallGap', brdrthtnsg: 'thickThinSmallGap', brdrnone: 'none', brdrnil: 'none', brdrtbl: 'none' };
  const UNDER = { ul: 'single', uldb: 'double', uld: 'dotted', ulw: 'words', ulth: 'thick', uldash: 'dash', uldashd: 'dotDash', uldashdd: 'dotDotDash', ulwave: 'wave', ulhwave: 'wavyHeavy', ulldash: 'dashLong' };
  const MARK = ['', 'black', 'blue', 'cyan', 'green', 'magenta', 'red', 'yellow', 'white', 'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray'];
  const CHARS = { emdash: '—', endash: '–', emspace: '\u2003', enspace: '\u2002', qmspace: '\u2005', bullet: '•', lquote: '‘', rquote: '’', ldblquote: '“', rdblquote: '”', tab: '\t', line: '\n', lbr: '\n', '~': '\u00a0', _: '\u2011', '-': '\u00ad', '\\': '\\', '{': '{', '}': '}' };
  const page = { w: cmd(doc, 'paperw') || 12240, h: cmd(doc, 'paperh') || 15840, ml: cmd0(doc, 'margl') ?? 1800, mr: cmd0(doc, 'margr') ?? 1800, mt: cmd0(doc, 'margt') ?? 1440, mb: cmd0(doc, 'margb') ?? 1440, land: cmd(doc, 'landscape') !== null, hd: 720, ft: 720, cols: 1 };
  let sect = { ...page, heads: [] };

  /** Поток: абзацы собираются в блоки, таблицы — по глубине вложенности */
  const flow = () => ({ out: [], runs: [], lv: [], bytes: [], cp: '', skip: 0, after: [] });
  const level = (F, d) => (F.lv[d] || (F.lv[d] = { cur: [], cells: [], rows: [] }));
  const target = (F, d) => (d > 0 ? level(F, d).cur : F.out);
  const closeTables = (F, keep) => {
    for (let d = F.lv.length - 1; d > keep; d--) {
      const L = F.lv[d];
      if (!L) continue;
      const to = target(F, d - 1);
      const t = rtfTable(L.rows);
      if (t) to.push(t);
      to.push(...L.cells.flatMap((c) => c), ...L.cur); // строка без описания — хотя бы текст
      F.lv[d] = null;
    }
    F.lv.length = Math.min(F.lv.length, keep + 1);
  };
  const flush = (F, st) => {
    if (!F.bytes.length) return;
    const t = decode(F.bytes, F.cp);
    F.bytes = [];
    push(F, st, t);
  };
  const push = (F, st, t) => {
    if (!t || st.c.hide) return;
    const last = F.runs[F.runs.length - 1];
    if (last && last.t !== undefined && last.c === st.c && last.link === st.link && last.pn === st.pn) last.t += t; else F.runs.push({ t, c: st.c, link: st.link, pn: st.pn });
  };
  const add = (F, st, run) => { flush(F, st); if (!st.c.hide) F.runs.push({ c: st.c, link: st.link, ...run }); };
  const endPara = (F, st, depth, extra) => {
    flush(F, st);
    closeTables(F, depth);
    const p = st.p, num = p.ls ? numOf(p.ls) : 0;
    if (num) F.runs = F.runs.filter((r) => !r.pn);
    target(F, depth).push({ p: { ...p, head: heads[p.style] || (p.outline >= 0 && p.outline < 9 ? p.outline + 1 : 0), num, lvl: p.ilvl, style: styleName[p.style], mark: st.c }, runs: F.runs, ...extra }, ...F.after);
    F.runs = []; F.after = [];
  };
  const depthOf = (st) => (st.p.itap > 0 ? Math.min(st.p.itap, 9) : st.p.intbl ? 1 : 0);
  const endCell = (F, st, depth) => {
    const L = level(F, depth);
    endPara(F, st, depth);
    L.cells.push(L.cur); L.cur = [];
  };
  const endRow = (F, st, depth, row) => {
    flush(F, st);
    if (F.runs.length) endCell(F, st, depth);
    closeTables(F, depth);
    const L = level(F, depth);
    if (L.cells.length) L.rows.push({ row, cells: L.cells });
    L.cells = []; L.cur = [];
  };
  const rtfTable = (rows) => {
    if (!rows.length) return null;
    const f = rows[0].row, side = richInt(f.padl ?? f.gap ?? 0, 0, 2000);
    const out = rows.map(({ row, cells }, ri) => {
      const list = [];
      let x = row.left || 0;
      cells.forEach((blocks, k) => {
        const d = row.cells[k] || {}, x1 = d.x > x ? d.x : x + (row.cells.length ? 600 : 2000);
        const prev = list[list.length - 1];
        if (d.hm === 'cont' && prev) { prev.x1 = x1; prev.k1 = k; if (blocks.some((b) => b.rows || b.runs.length)) prev.blocks = prev.blocks.concat(blocks); }
        else list.push({ x0: x, x1, k0: k, k1: k, d, blocks });
        x = x1;
      });
      const T = row.b || {}, n = cells.length - 1;
      for (const c of list) {
        const D = c.d, R = (row.cells[c.k1] || {}).b || {}, own = D.b || {};
        c.b = { t: own.t || (ri ? T.h : T.t), l: own.l || (c.k0 ? T.v : T.l), b: own.b || (ri < rows.length - 1 ? T.h : T.b), r: R.r || (c.k1 < n ? T.v : T.r) };
        c.vm = D.vm; c.bg = D.bg; c.va = D.va;
      }
      return { cells: list, h: row.h, head: row.head, keep: row.keep };
    });
    return { rows: out, side, jc: f.jc };
  };

  /* ---------- картинки и формулы ---------- */
  const pictOf = async (g, size) => {
    const type = ['pngblip', 'jpegblip', 'emfblip', 'wmetafile'].find((w) => g.some((x) => x && x.w === w));
    if (!type) return null;
    const bin = g.find((x) => x && x.w === 'bin');
    let u8;
    if (bin) u8 = Uint8Array.from(bin.data, (c) => c.charCodeAt(0));
    else {
      const hex = g.filter((x) => typeof x === 'string').join('').replace(/[^0-9a-fA-F]/g, '');
      u8 = new Uint8Array(hex.length >> 1);
      for (let k = 0; k < u8.length; k++) u8[k] = parseInt(hex.substr(k * 2, 2), 16);
    }
    if (u8.length < 20) return null;
    let img = type === 'pngblip' || type === 'jpegblip' ? `data:image/${type === 'pngblip' ? 'png' : 'jpeg'};base64,${bytesToBase64(u8)}` : null;
    if (!img) { try { img = await metafileToPng(u8.buffer, type === 'emfblip' ? 'emf' : 'wmf'); } catch { img = null; } }
    if (!img) return null;
    const v = (w, d) => cmd0(g, w) ?? d, sx = v('picscalex', 100) || 100, sy = v('picscaley', 100) || 100;
    const w = ((v('picwgoal', 0) || 1500) - v('piccropl', 0) - v('piccropr', 0)) / 20 * sx / 100, h = ((v('pichgoal', 0) || 1500) - v('piccropt', 0) - v('piccropb', 0)) / 20 * sy / 100;
    // обрезанный рисунок показываем целиком в отведённом месте
    return { img, w: size ? size.w : Math.max(1, w), h: size ? size.h : Math.max(1, h) };
  };
  /** Формула RTF устроена как в DOCX: имена команд — те же элементы с буквой m впереди */
  const mathXml = (g, st, inPr = false) => {
    const name = nameOf(g), tag = /^m[a-zA-Z]+$/.test(name) ? name.slice(1) : '';
    let c = st.c;
    if (tag === 'ctrlPr') return '';
    const cp = () => fontOf(c.f).cp;
    if (tag === 'r') {
      const t = plain(g.filter((x) => !Array.isArray(x)), cp());
      return t ? `<m:r>${g.some((x) => x && x.w === 'mnor') ? '<m:rPr><m:nor/></m:rPr>' : ''}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="${richInt(c.sz || 24, 2, 3276)}"/></w:rPr><m:t xml:space="preserve">${richEsc(t)}</m:t></m:r>` : '';
    }
    const box = /Pr$|^mcs?$/.test(tag);
    if (tag && inPr && !box) return `<m:${tag} m:val="${richEsc(plain(g, cp()))}"/>`;
    let out = '';
    for (const x of g) {
      if (Array.isArray(x)) out += mathXml(x, { ...st, c }, tag ? box : inPr);
      else if (x && (x.w === 'f' || x.w === 'fs')) { c = { ...c }; chr(x, c); }
    }
    return tag ? `<m:${tag}>${out}</m:${tag}>` : out;
  };

  /* ---------- обход ---------- */
  const SKIP = new Set(['fonttbl', 'colortbl', 'stylesheet', 'info', 'listtable', 'listoverridetable', 'nonshppict', 'nonesttables', 'objdata', 'mmathPict', 'annotation', 'atnid', 'atnauthor', 'bkmkstart', 'bkmkend', 'ftnsep', 'ftnsepc', 'ftncn', 'aftnsep', 'aftnsepc', 'aftncn', 'themedata', 'xe', 'tc', 'rxe', 'filetbl', 'revtbl', 'rsidtbl', 'generator', 'fldinst', 'shprslt', 'do', 'template', 'nextfile', 'private']);
  const STAR = new Set(['shppict', 'moMath', 'moMathPara', 'nesttableprops', 'shpinst', 'footnote', 'field', 'sv']);
  const HEADS = { header: ['header', 'default'], headerr: ['header', 'default'], headerl: ['header', 'even'], headerf: ['header', 'first'], footer: ['footer', 'default'], footerr: ['footer', 'default'], footerl: ['footer', 'even'], footerf: ['footer', 'first'] };
  let rowDef = { cells: [] }, nestDef = { cells: [] };
  const newState = () => ({ c: plainChr(), p: {}, uc: 1, link: 0, nest: false });
  let steps = 0;

  const finish = (F, st) => { flush(F, st); if (F.runs.length) endPara(F, st, depthOf(st)); closeTables(F, 0); return F.out; };

  async function group(g, st, F) {
    const name = nameOf(g), star = g[0] && g[0].w === '*';
    if (SKIP.has(name)) return;
    if (star && !STAR.has(name)) return;
    // готовый номер списка нужен, только если сам список не описан: решается в конце абзаца
    if (name === 'listtext' || name === 'pntext') return walk(g, { ...st, pn: true }, F);
    if (HEADS[name]) {
      const [kind, type] = HEADS[name], T = newState(), H = flow();
      await walk(g, T, H);
      sect.heads = sect.heads.filter((h) => h.kind !== kind || h.type !== type);
      sect.heads.push({ kind, type, blocks: finish(H, T) });
      return;
    }
    if (name === 'footnote') {
      const T = newState(), N = flow();
      N.note = true;
      await walk(g, T, N);
      add(F, { ...st, c: { ...st.c, va: 'superscript' } }, { note: X.note(finish(N, T)) });
      return;
    }
    if (name === 'pict') { const r = await pictOf(g); if (r) add(F, st, r); return; }
    if (name === 'field') return field(g, st, F);
    if (name === 'mmath' || name === 'moMath' || name === 'moMathPara') {
      const inner = name === 'mmath' ? groups(g).filter((x) => /^moMath/.test(nameOf(x))) : [g];
      const xml = inner.map((x) => mathXml(x, st)).join('');
      if (/<m:t[ >]/.test(xml)) add(F, st, { math: xml });
      return;
    }
    if (name === 'shpinst') return shape(g, st, F);
    await walk(g, { ...st }, F);
  }

  async function field(g, st, F) {
    const inst = plain(groups(g, 'fldinst').flat()).trim(), res = groups(g, 'fldrslt')[0];
    const kind = (/^[A-Z]+/i.exec(inst) || [''])[0].toUpperCase();
    if (kind === 'PAGE' || kind === 'NUMPAGES') {
      const deep = (x) => x.flatMap((y) => (Array.isArray(y) ? deep(y) : [y]));
      const c = { ...st.c };
      if (res) for (const y of deep(res)) if (y && y.w) chr(y, c);
      return add(F, { ...st, c }, { fld: kind });
    }
    if (kind === 'SYMBOL') {
      const m = /SYMBOL\s+(\d+)(?:.*\\f\s*"([^"]+)")?/i.exec(inst);
      if (m) { flush(F, st); return push(F, { ...st, c: { ...st.c, font: m[2] || st.c.font } }, String.fromCharCode(m[2] ? 0xF000 + (+m[1] & 255) : +m[1])); }
    }
    const url = kind === 'HYPERLINK' && /^HYPERLINK\s+(?:"([^"]*)"|(\S+))/i.exec(inst);
    const link = url && !/^\\/.test(url[2] || '') ? X.link(url[1] || url[2]) : 0;
    flush(F, st);
    if (res) await walk(res, { ...st, link: link || st.link }, F);
  }

  /** Фигура: картинка из неё — в строку, надпись — абзацами следом */
  async function shape(g, st, F) {
    const v = (w) => cmd0(g, w) || 0, w = (v('shpright') - v('shpleft')) / 20, h = (v('shpbottom') - v('shptop')) / 20;
    for (const sp of groups(g, 'sp')) {
      if (plain(groups(sp, 'sn')[0] || []) !== 'pib') continue;
      const pict = groups(groups(sp, 'sv')[0] || [], 'pict')[0], r = pict && await pictOf(pict, w > 1 && h > 1 ? { w, h } : null);
      if (r) add(F, st, r);
    }
    for (const n of g) if (Array.isArray(n) && ['shp', 'shpgrp'].includes(nameOf(n))) await group(n, st, F); // сгруппированные фигуры
    for (const t of groups(g, 'shptxt')) { const T = newState(), N = flow(); await walk(t, T, N); F.after.push(...finish(N, T)); }
  }

  /** Свойства знаков; c — копия, которую можно менять */
  function chr({ w, a }, c) {
    const on = a !== 0;
    switch (w) {
      case 'plain': for (const k in c) delete c[k]; Object.assign(c, plainChr()); return true;
      case 'b': c.b = on; return true;
      case 'i': c.i = on; return true;
      case 'ulnone': c.u = ''; return true;
      case 'strike': c.s = on; return true;
      case 'striked': c.ds = on; return true;
      case 'caps': c.caps = on; return true;
      case 'scaps': c.scaps = on; return true;
      case 'v': case 'deleted': c.hide = on; return true;
      case 'super': c.va = on ? 'superscript' : ''; return true;
      case 'sub': c.va = on ? 'subscript' : ''; return true;
      case 'nosupersub': c.va = ''; return true;
      case 'up': c.pos = a ?? 6; return true;
      case 'dn': c.pos = -(a ?? 6); return true;
      case 'expndtw': c.sp = a || 0; return true;
      case 'fs': c.sz = a > 0 ? a : 24; return true;
      case 'f': c.f = a || 0; c.font = fontOf(c.f).name; return true;
      case 'cf': c.color = colors[a] || ''; return true;
      case 'highlight': c.mark = MARK[a] || ''; return true;
      case 'chcbpat': case 'cb': c.bg = colors[a] || ''; return true;
    }
    if (UNDER[w]) { c.u = on ? UNDER[w] : ''; return true; }
    return false;
  }

  /** Свойства абзаца; возвращает новое значение или null */
  function par({ w, a }, p) {
    const set = (o) => ({ ...p, ...o });
    switch (w) {
      case 'pard': return {};
      case 'intbl': return set({ intbl: true });
      case 'itap': return set({ itap: a || 0 });
      case 's': return set({ style: a || 0 });
      case 'outlinelevel': return set({ outline: a ?? -1 });
      case 'ql': return set({ jc: '' });
      case 'qc': return set({ jc: 'center' });
      case 'qr': return set({ jc: 'right' });
      case 'qj': return set({ jc: 'both' });
      case 'qd': return set({ jc: 'distribute' });
      case 'li': case 'lin': return set({ li: a || 0 });
      case 'ri': case 'rin': return set({ ri: a || 0 });
      case 'fi': return set({ fi: a || 0 });
      case 'sb': return set({ sb: a || 0 });
      case 'sa': return set({ sa: a || 0 });
      case 'sl': return set(a ? { line: Math.abs(a), rule: p.mult ? 'auto' : a < 0 ? 'exact' : 'atLeast' } : { line: 0 });
      case 'slmult': return set({ mult: a === 1, rule: a === 1 ? 'auto' : p.rule });
      case 'keep': return set({ keep: a !== 0 });
      case 'keepn': return set({ keepn: a !== 0 });
      case 'pagebb': return set({ pagebb: a !== 0 });
      case 'contextualspace': return set({ ctx: true });
      case 'ls': return set({ ls: a || 0, ilvl: p.ilvl || 0 });
      case 'ilvl': return set({ ilvl: a || 0 });
      case 'cbpat': return set({ bg: colors[a] || '' });
      case 'tqr': case 'tqc': case 'tqdec': return set({ tq: { tqr: 'right', tqc: 'center', tqdec: 'decimal' }[w] });
      case 'tldot': case 'tlmdot': return set({ tl: 'dot' });
      case 'tlhyph': return set({ tl: 'hyphen' });
      case 'tlul': case 'tlth': return set({ tl: 'underscore' });
      case 'tx': return set({ tabs: [...(p.tabs || []), { pos: a || 0, val: p.tq, leader: p.tl }], tq: '', tl: '' });
    }
    return null;
  }

  function secProp({ w, a }) {
    const map = { pgwsxn: 'w', pghsxn: 'h', marglsxn: 'ml', margrsxn: 'mr', margtsxn: 'mt', margbsxn: 'mb', headery: 'hd', footery: 'ft', cols: 'cols', colsx: 'gap' };
    if (map[w]) { sect[map[w]] = a || 0; return true; }
    const type = { sbknone: 'continuous', sbkcol: 'nextColumn', sbkpage: 'nextPage', sbkeven: 'evenPage', sbkodd: 'oddPage' }[w];
    if (type) { sect.type = type; return true; }
    if (w === 'lndscpsxn') { sect.land = true; return true; }
    if (w === 'titlepg') { sect.title = true; return true; }
    if (w === 'pgnstarts') { sect.pgn = a || 1; if (sect.start != null) sect.start = sect.pgn; return true; }
    if (w === 'pgnrestart') { sect.start = sect.pgn || 1; return true; }
    return false;
  }

  function rowProp({ w, a }, st) {
    const R = st.nest ? nestDef : rowDef, B = (o, k) => { st.bdr = {}; o.b = { ...(o.b || {}), [k]: st.bdr }; };
    if (w === 'trowd') { const n = { cells: [], def: {} }; if (st.nest) nestDef = n; else rowDef = n; return true; }
    const D = R.def || (R.def = {});
    if (/^trbrdr[tlbrhv]$/.test(w)) { B(R, w[6]); return true; }
    if (/^clbrdr[tlbr]$/.test(w)) { B(D, w[6]); return true; }
    switch (w) {
      case 'cellx': D.x = a || 0; R.cells.push(D); R.def = {}; return true;
      case 'trgaph': R.gap = a || 0; return true;
      case 'trleft': R.left = a || 0; return true;
      case 'trpaddl': R.padl = a || 0; return true;
      case 'trqc': R.jc = 'center'; return true;
      case 'trqr': R.jc = 'right'; return true;
      case 'trhdr': R.head = true; return true;
      case 'trkeep': R.keep = true; return true;
      case 'trrh': R.h = a || 0; return true;
      case 'clmgf': D.hm = 'first'; return true;
      case 'clmrg': D.hm = 'cont'; return true;
      case 'clvmgf': D.vm = 'first'; return true;
      case 'clvmrg': D.vm = 'cont'; return true;
      case 'clvertalc': D.va = 'center'; return true;
      case 'clvertalb': D.va = 'bottom'; return true;
      case 'clcbpat': D.bg = colors[a] || ''; return true;
    }
    return false;
  }

  function textBytes(F, st, x) {
    if (typeof x === 'number') { if (F.skip) { F.skip--; return; } x = [x]; } else {
      if (F.skip) { const n = Math.min(F.skip, x.length); F.skip -= n; x = x.slice(n); }
      if (!x) return;
      const cp = fontOf(st.c.f).cp;
      if (!F.bytes.length && !/[\x80-\xff]/.test(x)) { push(F, st, x); return; }
      if (cp !== F.cp) flush(F, st);
      x = Array.from(x, (c) => c.charCodeAt(0));
    }
    const cp = fontOf(st.c.f).cp;
    if (F.bytes.length && cp !== F.cp) flush(F, st);
    F.cp = cp;
    for (const b of x) F.bytes.push(b);
  }

  async function walk(g, st, F) {
    if (nameOf(g) === 'nesttableprops') st.nest = true;
    for (let i = 0; i < g.length; i++) {
      const x = g[i];
      if (++steps % 20000 === 0) await new Promise((r) => setTimeout(r)); // страница остаётся живой
      if (typeof x === 'string' || typeof x === 'number') { textBytes(F, st, x); continue; }
      if (Array.isArray(x)) {
        flush(F, st); F.skip = 0;
        await group(x, st, F);
        continue;
      }
      const w = x.w;
      if (w === 'u') { flush(F, st); push(F, st, String.fromCharCode(x.a & 0xFFFF)); F.skip = st.uc; continue; }
      if (w === 'uc') { st.uc = Math.max(0, x.a ?? 1); continue; }
      if (w === 'ulc' || w === '*') continue;
      F.skip = 0;
      const c = { ...st.c };
      if (chr(x, c)) { flush(F, st); st.c = c; continue; }
      if (CHARS[w] !== undefined) { flush(F, st); push(F, st, CHARS[w]); continue; }
      const p = par(x, st.p);
      if (p) { st.p = p; continue; }
      if (rowProp(x, st)) continue;
      if (/^brdr[tlbr]$/.test(w)) { st.bdr = {}; st.p = { ...st.p, bdr: { ...(st.p.bdr || {}), [w[4]]: st.bdr } }; continue; }
      if (w === 'box') { st.bdr = {}; st.p = { ...st.p, bdr: { t: st.bdr, l: st.bdr, b: st.bdr, r: st.bdr } }; continue; }
      if (st.bdr) {
        if (LINE[w]) { st.bdr.style = LINE[w]; continue; }
        if (w === 'brdrw') { st.bdr.w = x.a; continue; }
        if (w === 'brdrcf') { st.bdr.color = colors[x.a] || ''; continue; }
        if (w === 'brsp') { st.bdr.sp = x.a; continue; }
      }
      switch (w) {
        case 'par': endPara(F, st, depthOf(st)); break;
        case 'cell': endCell(F, st, 1); break;
        case 'nestcell': endCell(F, st, Math.max(2, depthOf(st))); break;
        case 'row': endRow(F, st, 1, rowDef); break;
        case 'nestrow': endRow(F, st, Math.max(2, depthOf(st)), nestDef); break;
        case 'page': add(F, st, { br: 'page' }); break;
        case 'column': add(F, st, { br: 'column' }); break;
        case 'chpgn': add(F, st, { fld: 'PAGE' }); break;
        case 'chftn': if (F.note) add(F, st, { noteRef: true }); break;
        case 'sectd': if (F.main) { sect = Object.assign(sect, page, { type: undefined, title: false, start: undefined, gap: undefined }); } break;
        case 'sect': if (F.main) { endPara(F, st, 0, { sect }); sect = { ...sect, heads: [] }; } break;
        default: secProp(x);
      }
    }
    flush(F, st); F.skip = 0;
  }

  onStatus && onStatus('Чтение RTF…');
  const st = newState(), F = flow();
  F.main = true;
  await walk(doc, st, F);
  if (F.runs.length || F.bytes.length) endPara(F, st, depthOf(st));
  closeTables(F, 0);
  return X.build(F.out, sect, plainChr(), onStatus);
}
let richCpMap = null;
/** Знаки windows-1252 вне Latin-1 → их байты */
function richCp1252() {
  if (!richCpMap) { richCpMap = new Map(); const d = new TextDecoder('windows-1252'); for (let b = 0x80; b < 0xA0; b++) richCpMap.set(d.decode(new Uint8Array([b])), b); }
  return richCpMap;
}

/* ============================ ODT ============================ */

/** Длина ODF («0.5in», «12pt», «1cm») → твипы */
function odfTwips(v) {
  const m = /^(-?[\d.]+)(in|cm|mm|pt|pc|px)?$/.exec(String(v || '').trim());
  return m ? +m[1] * { in: 1440, cm: 1440 / 2.54, mm: 144 / 2.54, pt: 20, pc: 240, px: 15 }[m[2] || 'pt'] : null;
}

/** MathML → формула DOCX (OMML) */
function mathmlToOmml(el, size) {
  const kids = (e) => [...e.children].filter((c) => !/^annotation/.test(c.localName));
  const run = (t, nor) => (t ? `<m:r>${nor ? '<m:rPr><m:nor/></m:rPr>' : ''}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="${size}"/></w:rPr><m:t xml:space="preserve">${richEsc(t)}</m:t></m:r>` : '');
  const box = (tag, e) => `<m:${tag}>${e ? conv(e) : ''}</m:${tag}>`;
  const isBig = (e) => e && e.localName === 'mo' && /^[∑∏∐∫∬∭∮⋃⋂]$/.test(e.textContent.trim());
  const base = (e) => (e && e.localName === 'mrow' && kids(e).length === 1 ? base(kids(e)[0]) : e);
  /** Ряд: у суммы и интеграла дальше стоит то, что под знаком */
  const row = (list) => {
    let out = '';
    for (let i = 0; i < list.length; i++) {
      const e = base(list[i]), k = e ? kids(e) : [], op = base(k[0]);
      if (/^m(under|over|underover|sub|sup|subsup)$/.test(e.localName) && isBig(op)) {
        const sup = /over$|sup$/.test(e.localName) ? k[k.length - 1] : null, sub = /^m(under|sub)/.test(e.localName) ? k[1] : null;
        out += `<m:nary><m:naryPr><m:chr m:val="${op.textContent.trim()}"/><m:limLoc m:val="${/under|over/.test(e.localName) ? 'undOvr' : 'subSup'}"/>${sub ? '' : '<m:subHide m:val="1"/>'}${sup ? '' : '<m:supHide m:val="1"/>'}</m:naryPr>${box('sub', sub)}${box('sup', sup)}<m:e>${list[i + 1] ? row([list[++i]]) : ''}</m:e></m:nary>`;
      } else out += conv(e);
    }
    return out;
  };
  function conv(e) {
    const k = kids(e), t = e.textContent.replace(/\s+/g, ' ').trim();
    switch (e.localName) {
      case 'mi': case 'mn': case 'mo': return run(t);
      case 'mtext': case 'ms': return run(e.textContent, true);
      case 'mspace': return run(' ');
      case 'mfrac': return `<m:f>${box('num', k[0])}${box('den', k[1])}</m:f>`;
      case 'msqrt': return `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${row(k)}</m:e></m:rad>`;
      case 'mroot': return `<m:rad>${box('deg', k[1])}${box('e', k[0])}</m:rad>`;
      case 'msup': return `<m:sSup>${box('e', k[0])}${box('sup', k[1])}</m:sSup>`;
      case 'msub': return `<m:sSub>${box('e', k[0])}${box('sub', k[1])}</m:sSub>`;
      case 'msubsup': return `<m:sSubSup>${box('e', k[0])}${box('sub', k[1])}${box('sup', k[2])}</m:sSubSup>`;
      case 'munder': return `<m:limLow>${box('e', k[0])}${box('lim', k[1])}</m:limLow>`;
      case 'mover': return `<m:limUpp>${box('e', k[0])}${box('lim', k[1])}</m:limUpp>`;
      case 'munderover': return `<m:limUpp><m:e><m:limLow>${box('e', k[0])}${box('lim', k[1])}</m:limLow></m:e>${box('lim', k[2])}</m:limUpp>`;
      case 'mfenced': return `<m:d><m:dPr><m:begChr m:val="${richEsc(e.getAttribute('open') ?? '(')}"/><m:endChr m:val="${richEsc(e.getAttribute('close') ?? ')')}"/></m:dPr>${k.map((x) => box('e', x)).join('')}</m:d>`;
      case 'mtable': {
        const rows = k.map((r) => kids(r)), n = Math.max(1, ...rows.map((r) => r.length));
        return `<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="${n}"/><m:mcJc m:val="center"/></m:mcPr></m:mc></m:mcs></m:mPr>${rows.map((r) => `<m:mr>${Array.from({ length: n }, (_, i) => `<m:e>${r[i] ? row(kids(r[i])) : ''}</m:e>`).join('')}</m:mr>`).join('')}</m:m>`;
      }
      default: { // ряд; если он целиком в скобках — скобки растут вместе с содержимым
        const a = k[0], z = k[k.length - 1];
        if (k.length > 2 && a.localName === 'mo' && z.localName === 'mo' && /^[([{|]$/.test(a.textContent.trim()) && /^[)\]}|]$/.test(z.textContent.trim()) && !k.slice(1, -1).some((x) => x.localName === 'mo' && /^[()]$/.test(x.textContent.trim()))) {
          return `<m:d><m:dPr><m:begChr m:val="${richEsc(a.textContent.trim())}"/><m:endChr m:val="${richEsc(z.textContent.trim())}"/></m:dPr><m:e>${row(k.slice(1, -1))}</m:e></m:d>`;
        }
        return k.length ? row(k) : run(t);
      }
    }
  }
  return conv(el);
}

async function odtToDocx(file, onStatus) {
  onStatus && onStatus('Чтение ODT…');
  await loadLib('jszip');
  const zip = await JSZip.loadAsync(file), X = richDocx();
  const xml = async (p) => { const f = zip.file(p); return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; };
  const content = await xml('content.xml'), styleDoc = await xml('styles.xml'), settings = await xml('settings.xml');
  if (!content) throw new Error('Повреждённый ODT: нет content.xml.');
  const A = (el, name) => { if (el) for (const a of el.attributes) if (a.localName === name) return a.value; return null; };
  const K = (el, name) => (el ? [...el.children].filter((c) => !name || c.localName === name) : []);
  const all = (d, name) => (d ? [...d.getElementsByTagNameNS('*', name)] : []);
  const tw = (el, name) => odfTwips(A(el, name));

  /* ---------- стили ---------- */
  // свои стили колонтитулов (styles.xml) и текста (content.xml) могут называться одинаково
  const readStyles = (docs) => {
    const map = {}, lists = {}, faces = {};
    for (const d of docs) {
      for (const f of all(d, 'font-face')) faces[A(f, 'name')] = (A(f, 'font-family') || A(f, 'name') || '').replace(/^['"]|['"]$/g, '');
      for (const s of all(d, 'default-style')) map[A(s, 'family') + '|'] = s;
      for (const s of all(d, 'style')) map[A(s, 'family') + '|' + A(s, 'name')] = s;
      for (const s of all(d, 'list-style')) lists[A(s, 'name')] = s;
    }
    return { map, lists, faces, cache: {} };
  };
  const inBody = readStyles([styleDoc, content]), inHead = readStyles([styleDoc]);
  const outline = all(styleDoc, 'outline-style')[0]; // нумерация глав: номер у заголовка, стоящего вне списка
  if (outline) inBody.lists['\0'] = outline;
  let S = inBody;
  /** Свойства стиля вместе с унаследованными: { имя: значение }, табуляция — t.tabs, граница страницы — t.master */
  const props = (family, name) => {
    const key = family + '|' + (name || '');
    if (S.cache[key]) return S.cache[key];
    const s = S.map[key], out = {};
    S.cache[key] = out;
    if (name) Object.assign(out, props(family, s ? A(s, 'parent-style-name') || '' : ''));
    delete out.master; // раздел начинает только сам стиль, а не его родитель
    if (!s) return out;
    if (A(s, 'default-outline-level')) out.outline = +A(s, 'default-outline-level');
    if (A(s, 'master-page-name')) out.master = A(s, 'master-page-name');
    if (A(s, 'list-style-name') !== null) out.list = A(s, 'list-style-name');
    for (const g of K(s)) {
      if (!/-properties$/.test(g.localName)) continue;
      for (const a of g.attributes) {
        let v = a.value;
        // кегль и отступы в процентах — от родительских
        if (a.localName === 'font-size' && /%$/.test(v)) v = `${(odfTwips(out['font-size']) || 240) / 20 * parseFloat(v) / 100}pt`;
        if (a.localName === 'margin') for (const side of ['left', 'right', 'top', 'bottom']) out['margin-' + side] = v;
        if (a.localName === 'border') for (const side of ['left', 'right', 'top', 'bottom']) delete out['border-' + side];
        if (a.localName === 'font-family') delete out['font-name'];
        out[a.localName === 'background-color' && g.localName === 'text-properties' && family === 'paragraph' ? 'text-background' : a.localName] = v;
      }
      const tabs = K(g, 'tab-stops')[0];
      if (tabs) out.tabs = K(tabs, 'tab-stop').map((t) => ({ pos: tw(t, 'position') || 0, val: { right: 'right', center: 'center', char: 'decimal' }[A(t, 'type')] || 'left', leader: A(t, 'leader-style') && A(t, 'leader-style') !== 'none' ? ({ '.': 'dot', '-': 'hyphen', _: 'underscore' }[A(t, 'leader-text')] || (A(t, 'leader-style') === 'dotted' ? 'dot' : 'underscore')) : '' }));
    }
    return out;
  };
  const hex = (v) => (/^#[0-9a-f]{6}$/i.test(v || '') ? v.slice(1) : '');
  const border = (v) => {
    if (!v) return null;
    if (/^none|^hidden/.test(v)) return { style: 'none' };
    const p = v.split(/\s+/), w = p.map(odfTwips).find((x) => x !== null);
    return { style: { double: 'double', dotted: 'dotted', dashed: 'dashed' }[p.find((x) => /^[a-z-]+$/.test(x))] || 'single', w: w || 10, color: hex(p.find((x) => x[0] === '#')) };
  };
  const borders = (o) => ({ t: border(o['border-top'] ?? o.border), l: border(o['border-left'] ?? o.border), b: border(o['border-bottom'] ?? o.border), r: border(o['border-right'] ?? o.border) });
  const UNDER = { solid: 'single', dotted: 'dotted', dash: 'dash', 'long-dash': 'dashLong', 'dot-dash': 'dotDash', 'dot-dot-dash': 'dotDotDash', wave: 'wave' };
  const chr = (o) => {
    const c = { sz: Math.round((odfTwips(o['font-size']) || 240) / 10) };
    c.font = o['font-name'] ? S.faces[o['font-name']] || o['font-name'] : (o['font-family'] || '').split(',')[0].replace(/['"]/g, '');
    if (o['font-weight'] === 'bold' || +o['font-weight'] >= 600) c.b = true;
    if (/italic|oblique/.test(o['font-style'] || '')) c.i = true;
    if (o['text-underline-style'] && o['text-underline-style'] !== 'none') c.u = o['text-underline-type'] === 'double' ? 'double' : UNDER[o['text-underline-style']] || 'single';
    if ((o['text-line-through-style'] && o['text-line-through-style'] !== 'none') || /single|double/.test(o['text-line-through-type'] || '')) c[o['text-line-through-type'] === 'double' ? 'ds' : 's'] = true;
    if (o['text-transform'] === 'uppercase') c.caps = true;
    if (o['font-variant'] === 'small-caps') c.scaps = true;
    c.color = hex(o.color);
    c.bg = hex(o['text-background']);
    const pos = /^(super|sub|-?[\d.]+%)/.exec(o['text-position'] || '');
    if (pos && pos[1] !== '0%') c.va = pos[1] === 'sub' || pos[1][0] === '-' ? 'subscript' : 'superscript';
    if (o['letter-spacing']) c.sp = odfTwips(o['letter-spacing']) || 0;
    if (o.display === 'none') c.hide = true;
    return c;
  };
  const relTabs = !all(settings, 'config-item').some((c) => A(c, 'name') === 'TabsRelativeToIndent' && c.textContent === 'false');
  const par = (o) => {
    const p = { li: odfTwips(o['margin-left']), ri: odfTwips(o['margin-right']), fi: odfTwips(o['text-indent']), sb: odfTwips(o['margin-top']) || 0, sa: odfTwips(o['margin-bottom']) || 0 };
    p.jc = { center: 'center', end: 'right', right: 'right', justify: 'both' }[o['text-align']] || '';
    const lh = o['line-height'], least = odfTwips(o['line-height-at-least']);
    if (/%$/.test(lh || '')) { if (lh !== '100%') { p.line = parseFloat(lh) * 2.4; p.rule = 'auto'; } } else if (odfTwips(lh)) { p.line = odfTwips(lh); p.rule = 'exact'; } else if (least) { p.line = least; p.rule = 'atLeast'; }
    p.keepn = o['keep-with-next'] === 'always';
    p.keep = o['keep-together'] === 'always';
    p.ctx = o['contextual-spacing'] === 'true';
    p.bg = hex(o['background-color']);
    p.bdr = borders(o);
    if (o.tabs) p.tabs = o.tabs.map((t) => ({ ...t, pos: t.pos + (relTabs ? p.li || 0 : 0) }));
    return p;
  };

  /* ---------- списки ---------- */
  const FMT = { 1: 'decimal', a: 'lowerLetter', A: 'upperLetter', i: 'lowerRoman', I: 'upperRoman', '\u0430': 'russianLower', '\u0410': 'russianUpper', '': 'none' };
  const levelsOf = new Map(), lastNum = {}, byId = {};
  const levels = (name) => {
    const el = S.lists[name];
    if (!el) return null;
    if (levelsOf.has(el)) return levelsOf.get(el);
    const out = Array.from({ length: 9 }, () => ({ fmt: 'none', text: '', li: 0, fi: 0 }));
    for (const l of K(el)) {
      const n = +A(l, 'level') - 1;
      if (!out[n]) continue;
      const lp = K(l, 'list-level-properties')[0], al = K(lp, 'list-level-label-alignment')[0], bullet = l.localName === 'list-level-style-bullet';
      const fmt = bullet ? 'bullet' : l.localName === 'list-level-style-image' ? 'bullet' : (A(l, 'num-format') || '').startsWith('а') ? 'russianLower' : (A(l, 'num-format') || '').startsWith('А') ? 'russianUpper' : FMT[A(l, 'num-format') || ''] || 'decimal';
      const show = Math.min(n + 1, +A(l, 'display-levels') || 1), tp = K(l, 'text-properties')[0];
      const num = fmt === 'none' ? '' : Array.from({ length: show }, (_, i) => `%${n + 2 - show + i}`).join('.');
      const ch = A(l, 'bullet-char') || '•', font = tp && (A(tp, 'font-name') ? S.faces[A(tp, 'font-name')] : A(tp, 'font-family'));
      const space = tw(lp, 'space-before') || 0, width = tw(lp, 'min-label-width') || 0;
      out[n] = {
        fmt, start: +(A(l, 'start-value') ?? 1), jc: { center: 'center', end: 'right', right: 'right' }[A(lp, 'text-align')] || 'left',
        text: fmt === 'bullet' ? ch : (A(l, 'num-prefix') || '') + num + (A(l, 'num-suffix') || ''),
        suff: al ? { space: 'space', nothing: 'nothing' }[A(al, 'label-followed-by')] || 'tab' : 'tab',
        li: al ? tw(al, 'margin-left') || 0 : space + width, fi: al ? tw(al, 'text-indent') || 0 : -width,
        c: fmt === 'bullet' && font && /symbol|wingdings/i.test(font) ? { font } : null,
      };
    }
    levelsOf.set(el, out);
    return out;
  };

  /* ---------- текст ---------- */
  const images = {};
  const imageUrl = async (href) => {
    if (!href || /^https?:/.test(href)) return null;
    href = href.replace(/^\.\//, '');
    if (!(href in images)) {
      const f = zip.file(href);
      let url = null;
      if (f) {
        const u8 = await f.async('uint8array'), mime = imageMimeOf(u8);
        if (mime && mime !== 'image/bmp') url = `data:${mime};base64,${bytesToBase64(u8)}`;
        else if (/\.(emf|wmf)$/i.test(href)) { try { url = await metafileToPng(u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength), /emf$/i.test(href) ? 'emf' : 'wmf'); } catch { url = null; } }
        else if (/\.(svg|webp|bmp)$/i.test(href) || mime) { try { url = await richToPng(u8, mime || (/svg$/i.test(href) ? 'image/svg+xml' : 'image/webp')); } catch { url = null; } }
      }
      images[href] = url;
    }
    return images[href];
  };
  const inline = async (node, ctx, o) => {
    const c = chr(o), put = (r) => { if (!c.hide) ctx.runs.push({ c, link: ctx.link, ...r }); };
    const text = (t) => { const l = ctx.runs[ctx.runs.length - 1]; if (l && l.t !== undefined && l.c === c && l.link === ctx.link) l.t += t; else put({ t }); };
    for (const n of node.childNodes) {
      if (n.nodeType === 3) {
        // пробелы и переводы строк в разметке — один пробел, в начале абзаца — ничего
        let t = n.data.replace(/[ \t\r\n]+/g, ' ');
        const l = ctx.runs[ctx.runs.length - 1];
        if (t[0] === ' ' && (!l || (l.t !== undefined && ctx.soft))) t = t.slice(1);
        if (t) { text(t); ctx.soft = t.endsWith(' '); }
        continue;
      }
      if (n.nodeType !== 1) continue;
      switch (n.localName) {
        case 's': text(' '.repeat(richInt(A(n, 'c') ?? 1, 1, 1000))); ctx.soft = false; break;
        case 'tab': text('\t'); ctx.soft = false; break;
        case 'line-break': text('\n'); break;
        case 'span': await inline(n, ctx, { ...o, ...ownProps('text', A(n, 'style-name')) }); break;
        case 'a': { const was = ctx.link; ctx.link = X.link(A(n, 'href') || '') || was; await inline(n, ctx, { ...o, ...ownProps('text', A(n, 'style-name')) }); ctx.link = was; break; }
        case 'page-number': put({ fld: 'PAGE' }); break;
        case 'page-count': put({ fld: 'NUMPAGES' }); break;
        case 'note': {
          const inner = await blocks(K(n, 'note-body')[0], {});
          const first = inner.find((x) => x.runs);
          if (first) first.runs.unshift({ c: { ...(first.runs[0] || {}).c, sz: ((first.runs[0] || {}).c || c).sz, va: 'superscript' }, noteRef: true }, { c: (first.runs[0] || {}).c || c, t: ' ' });
          ctx.runs.push({ c: { ...c, va: 'superscript' }, note: X.note(inner) });
          break;
        }
        case 'frame': await frame(n, ctx, put, c); break;
        case 'custom-shape': case 'rect': case 'g': { const t = await blocks(n, {}); if (t.some((x) => x.rows || x.runs.length)) ctx.after.push(...t); break; }
        case 'annotation': case 'annotation-end': case 'bookmark': case 'bookmark-start': case 'bookmark-end': case 'soft-page-break': case 'tracked-changes': break;
        default: await inline(n, ctx, o);
      }
    }
  };
  /** Свойства только самого стиля (без значений по умолчанию): накладываются на окружающий текст */
  const ownProps = (family, name, depth = 0) => {
    if (!name) return {};
    const s = S.map[family + '|' + name];
    if (!s) return {};
    const out = depth < 20 ? { ...ownProps(family, A(s, 'parent-style-name'), depth + 1) } : {};
    for (const g of K(s, 'text-properties')) for (const a of g.attributes) out[a.localName === 'background-color' ? 'text-background' : a.localName] = a.value;
    return out;
  };
  const frame = async (n, ctx, put, c) => {
    const w = (tw(n, 'width') || 0) / 20, h = (tw(n, 'height') || 0) / 20;
    for (const o of K(n)) {
      if (o.localName === 'object') {
        const path = (A(o, 'href') || '').replace(/^\.\//, '').replace(/\/$/, ''), d = path && await xml(`${path}/content.xml`);
        const math = (d && all(d, 'math')[0]) || all(o, 'math')[0];
        if (math) { put({ math: `<m:oMath>${mathmlToOmml(math, c.sz || 24)}</m:oMath>` }); return; }
      }
      if (o.localName === 'image') {
        const url = await imageUrl(A(o, 'href')) || (K(o, 'binary-data')[0] ? `data:image/png;base64,${K(o, 'binary-data')[0].textContent.replace(/\s/g, '')}` : null);
        if (url) { put({ img: url, w: w || 200, h: h || 150 }); return; }
      }
      if (o.localName === 'text-box') { ctx.after.push(...await blocks(o, {})); return; }
    }
  };

  /* ---------- абзацы, списки, таблицы ---------- */
  const sections = [];
  const paragraph = async (n, env, list) => {
    const style = A(n, 'style-name'), o = props('paragraph', style), p = par(o), ctx = { runs: [], after: [], link: 0, soft: true };
    const s = S.map['paragraph|' + style];
    if (n.localName === 'h' || (s && o.outline)) p.head = richInt(A(n, 'outline-level') || o.outline || 1, 1, 9);
    if (list) {
      const l = list.levels[list.lvl], own = ownIndent(style);
      if (!own) { p.li = l.li; p.fi = list.num ? l.fi : 0; }
      if (list.num) { p.num = list.num; p.lvl = list.lvl; }
    }
    if (n.localName === 'h' && !list && env.main && o.list !== '' && A(n, 'is-list-header') !== 'true') {
      const lv = levels('\0'), l = lv && lv[p.head - 1];
      if (l && l.fmt !== 'none') {
        p.num = lastNum['\0'] = lastNum['\0'] || X.num(lv);
        p.lvl = p.head - 1;
        if (!ownIndent(style)) { p.li = l.li; p.fi = l.fi; }
      }
    }
    if (env.main && o.master) sections.push({ master: o.master });
    else if (o['break-before'] === 'page') p.pagebb = true;
    else if (o['break-before'] === 'column') ctx.runs.push({ br: 'column' });
    p.mark = chr(o);
    await inline(n, ctx, o);
    if (ctx.runs.length === 1 && ctx.runs[0].math) ctx.runs[0].math = `<m:oMathPara>${ctx.runs[0].math}</m:oMathPara>`; // формула одна в строке — крупная
    if (o['break-after'] === 'page') ctx.runs.push({ br: 'page' });
    return [{ p, runs: ctx.runs }, ...ctx.after];
  };
  /** Свой ли отступ у абзаца списка: иначе берётся отступ уровня */
  const ownIndent = (name) => {
    for (let s = S.map['paragraph|' + name], k = 0; s && k < 20; s = S.map['paragraph|' + A(s, 'parent-style-name')], k++) {
      const pp = K(s, 'paragraph-properties')[0];
      if (pp && A(pp, 'margin-left') !== null) return true;
      if (A(s, 'list-style-name')) return false;
    }
    return false;
  };
  const listBlocks = async (n, env, outer) => {
    const name = A(n, 'style-name') || (outer && outer.name) || '', lv = levels(name), lvl = outer ? Math.min(outer.lvl + 1, 8) : 0, out = [];
    let num = 0;
    if (lv) {
      const prev = byId[A(n, 'continue-list')] || (A(n, 'continue-numbering') === 'true' && lastNum[name]);
      num = outer && outer.name === name ? outer.num || X.num(lv) : prev || X.num(lv, lastNum[name] ? { 0: lv[0].start ?? 1 } : {});
      lastNum[name] = num;
      if (A(n, 'id')) byId[A(n, 'id')] = num;
    }
    for (const it of K(n)) {
      if (!/^list-(item|header)$/.test(it.localName)) continue;
      let first = it.localName === 'list-item';
      if (lv && first && A(it, 'start-value')) num = lastNum[name] = X.num(lv, { [lvl]: +A(it, 'start-value') });
      for (const c of K(it)) {
        if (c.localName === 'list') { out.push(...await listBlocks(c, env, { name, lvl, num })); continue; }
        if (c.localName === 'p' || c.localName === 'h') { out.push(...await paragraph(c, env, lv ? { levels: lv, lvl, num: first ? num : 0 } : null)); first = false; } else out.push(...await one(c, env));
      }
    }
    return out;
  };
  let cellCount = 0;
  const oneMoreCell = (k = 1) => { if ((cellCount += k) > 200000) throw new Error('Слишком большая таблица.'); };
  const table = async (n, env) => {
    const o = props('table', A(n, 'style-name')), cols = [], rows = [];
    if (env.main && o.master) sections.push({ master: o.master });
    const walkCols = (e) => { for (const c of K(e)) { if (c.localName === 'table-column') { const w = odfTwips(props('table-column', A(c, 'style-name'))['column-width']); for (let i = richInt(A(c, 'number-columns-repeated') || 1, 1, 200); i--;) { oneMoreCell(); cols.push(w); } } else if (/^table-(columns|header-columns|column-group)$/.test(c.localName)) walkCols(c); } };
    walkCols(n);
    const total = odfTwips(o.width) || 9000, known = cols.reduce((a, w) => a + (w || 0), 0), blank = cols.filter((w) => !w).length;
    const xs = [o.align === 'margins' || o.align === 'left' || !o.align ? odfTwips(o['margin-left']) || 0 : 0];
    for (const w of cols) xs.push(xs[xs.length - 1] + (w || Math.max(300, (total - known) / blank)));
    const open = []; // ячейки, которые тянутся вниз: { left, cell }
    const walkRows = async (e, head) => {
      for (const r of K(e)) {
        if (/^table-(header-rows|rows|row-group)$/.test(r.localName)) { await walkRows(r, head || r.localName === 'table-header-rows'); continue; }
        if (r.localName !== 'table-row') continue;
        const ro = props('table-row', A(r, 'style-name')), cells = [];
        let k = 0;
        for (const c of K(r)) {
          if (!/^(covered-)?table-cell$/.test(c.localName)) continue;
          for (let rep = richInt(A(c, 'number-columns-repeated') || 1, 1, 200); rep--;) {
            oneMoreCell();
            while (xs.length < k + 2) xs.push(xs[xs.length - 1] + 1500);
            if (c.localName !== 'table-cell') {
              // закрытая ячейка: продолжение верхней (одно на всю её ширину) либо часть соседней слева
              const up = open[k];
              if (up && up.left > 0) { up.left--; cells.push({ ...up.cell, blocks: [], vm: 'cont' }); }
              k++;
              continue;
            }
            const co = props('table-cell', A(c, 'style-name')), span = richInt(A(c, 'number-columns-spanned') || 1, 1, 200), down = richInt(A(c, 'number-rows-spanned') || 1, 1, 10000);
            while (xs.length < k + span + 1) xs.push(xs[xs.length - 1] + 1500);
            const pad = (s) => odfTwips(co['padding-' + s] ?? co.padding) || 0;
            const cell = { x0: xs[k], x1: xs[k + span], b: borders(co), bg: hex(co['background-color']), va: { middle: 'center', bottom: 'bottom' }[co['vertical-align']], pad: { t: pad('top'), l: pad('left'), b: pad('bottom'), r: pad('right') }, blocks: await blocks(c, {}) };
            if (down > 1) { cell.vm = 'first'; open[k] = { left: down - 1, span, cell }; }
            cells.push(cell);
            k++; // занятые им места дальше идут закрытыми ячейками
          }
        }
        const again = Math.max(1, richInt(A(r, 'number-rows-repeated') || 1, 1, 200000));
        oneMoreCell((again - 1) * cells.length);
        if (cells.length) for (let q = again; q--;) rows.push({ cells, head, keep: ro['keep-together'] === 'always', h: odfTwips(ro['row-height']) ? -odfTwips(ro['row-height']) : odfTwips(ro['min-row-height']) || 0 });
      }
    };
    await walkRows(n, false);
    // разрыв страницы перед таблицей — на пустом абзаце высотой в волос
    const gap = o['break-before'] === 'page' && !(env.main && o.master) ? [{ p: { pagebb: true, sb: 0, sa: 0, line: 20, rule: 'exact' }, runs: [] }] : [];
    return rows.length ? [...gap, { rows, side: 0, jc: { center: 'center', right: 'right' }[o.align] }] : [];
  };
  const one = async (n, env) => {
    switch (n.localName) {
      case 'p': case 'h': return paragraph(n, env);
      case 'list': return listBlocks(n, env, null);
      case 'table': return table(n, env);
      case 'tracked-changes': case 'sequence-decls': case 'variable-decls': case 'user-field-decls': case 'forms': case 'table-of-content-source': case 'soft-page-break': return [];
      case 'frame': { const ctx = { runs: [], after: [] }; await frame(n, ctx, (r) => ctx.runs.push(r), { sz: 24 }); return [...(ctx.runs.length ? [{ p: {}, runs: ctx.runs }] : []), ...ctx.after]; }
      default: return blocks(n, env);
    }
  };
  let steps = 0;
  const blocks = async (node, env) => {
    const out = [];
    for (const n of K(node)) {
      if (++steps % 500 === 0) await new Promise((r) => setTimeout(r)); // страница остаётся живой
      const from = sections.length, got = await one(n, { ...env, base: (env.base || 0) + out.length });
      for (let k = from; k < sections.length && env.main; k++) if (sections[k].index === undefined) sections[k].index = (env.base || 0) + out.length;
      out.push(...got);
    }
    return out;
  };

  const body = all(content, 'body')[0], text = K(body, 'text')[0];
  if (!text) throw new Error('В ODT не найден текст.');
  const list = await blocks(text, { main: true });

  /* ---------- страницы ---------- */
  S = inHead;
  const layouts = Object.fromEntries(all(styleDoc, 'page-layout').map((l) => [A(l, 'name'), l]));
  const masters = Object.fromEntries(all(styleDoc, 'master-page').map((m) => [A(m, 'name'), m]));
  const sectOf = async (name, follow = true) => {
    const m = masters[name] || masters.Standard || Object.values(masters)[0], next = follow && m && masters[A(m, 'next-style-name')];
    if (next && next !== m) {
      // у первой страницы свой стиль, дальше идёт следующий: в DOCX это раздел с особой первой страницей
      const a = await sectOf(name, false), b = await sectOf(A(next, 'name'), false);
      if (a.w === b.w && a.h === b.h) return { ...b, title: true, heads: [...b.heads.filter((x) => x.type !== 'first'), ...a.heads.filter((x) => x.type === 'default').map((x) => ({ ...x, type: 'first' }))] };
    }
    const l = m && layouts[A(m, 'page-layout-name')], pp = K(l, 'page-layout-properties')[0];
    const v = (n) => tw(pp, n) ?? tw(pp, 'margin');
    const s = { w: tw(pp, 'page-width') || 11906, h: tw(pp, 'page-height') || 16838, land: A(pp, 'print-orientation') === 'landscape', mt: v('margin-top') ?? 1134, mb: v('margin-bottom') ?? 1134, ml: v('margin-left') ?? 1134, mr: v('margin-right') ?? 1134, heads: [] };
    s.hd = s.mt; s.ft = s.mb;
    for (const [kind, key] of [['header', 'mt'], ['footer', 'mb']]) {
      if (!K(m, kind).length) continue;
      const hp = K(K(l, `${kind}-style`)[0], 'header-footer-properties')[0], high = tw(hp, 'min-height') ?? tw(hp, 'height') ?? 0, gap = tw(hp, kind === 'header' ? 'margin-bottom' : 'margin-top') || 0;
      s[key] += Math.max(high, gap);
      for (const [tag, type] of [['', 'default'], ['-left', 'even'], ['-first', 'first']]) {
        const el = K(m, kind + tag)[0];
        if (!el || A(el, 'display') === 'false') continue;
        s.heads.push({ kind, type, blocks: await blocks(el, {}) });
        if (type === 'first') s.title = true;
      }
    }
    const col = K(pp, 'columns')[0];
    if (col && +A(col, 'column-count') > 1) { s.cols = +A(col, 'column-count'); s.gap = tw(col, 'column-gap') || 720; }
    return s;
  };
  let current = 'Standard';
  const out = [];
  let from = 0;
  for (const s of sections) {
    if (s.index > from) { out.push(...list.slice(from, s.index), { p: {}, runs: [], sect: await sectOf(current) }); from = s.index; }
    current = s.master;
  }
  out.push(...list.slice(from));
  const last = await sectOf(current);
  S = inBody;
  return X.build(out, last, chr(props('paragraph', '')), onStatus);
}

/** Картинка, которой Word не понимает (SVG, WebP, BMP) → PNG */
async function richToPng(u8, mime) {
  const url = URL.createObjectURL(new Blob([u8], { type: mime }));
  try {
    const img = await imageFromUrl(url), c = document.createElement('canvas'), w = img.naturalWidth || 300, h = img.naturalHeight || 150;
    const k = canvasFit(w, h, Math.min(mime === 'image/svg+xml' ? 2 : 1, 6000 / w, 6000 / h));
    c.width = Math.max(1, Math.round(w * k)); c.height = Math.max(1, Math.round(h * k));
    c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
    const out = c.toDataURL('image/png');
    c.width = c.height = 0;
    return out;
  } finally { URL.revokeObjectURL(url); }
}
