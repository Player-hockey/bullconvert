// Диаграммы из файлов Office (chartN.xml, DrawingML Charts): столбцы, линии, области, круговые, кольцевые, точечные.
// В файле уже лежат готовые числа (c:numCache) — рисуем по ним на холсте. Общий код для DOCX, XLSX и PPTX → PDF.
'use strict';

const CHART_PALETTE = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#264478', '#9E480E', '#636363', '#997300'];

/** chartN.xml → описание диаграммы { title, kind, dir, stack, series: [{ name, color, cats, vals, xs }], legend } или null */
function parseOoxmlChart(doc) {
  const ch = (el, n) => { if (!el) return null; for (const c of el.children) if (c.localName === n) return c; return null; };
  const chs = (el, n) => (el ? [...el.children].filter((c) => c.localName === n) : []);
  const val = (el) => (el ? el.getAttribute('val') : null);
  const all = (el, n) => (el ? [...el.getElementsByTagNameNS('*', n)] : []);
  const cache = (ref) => {
    // числа или подписи из кэша: <c:pt idx="0"><c:v>12</c:v></c:pt>
    if (!ref) return [];
    const c = all(ref, 'numCache')[0] || all(ref, 'strCache')[0] || all(ref, 'multiLvlStrCache')[0];
    if (!c) { const lit = all(ref, 'numLit')[0] || all(ref, 'strLit')[0]; if (!lit) return []; return ptsOf(lit); }
    return ptsOf(c);
  };
  const ptsOf = (c) => {
    // не больше 100 000 точек: «ptCount=50000000» не съедает память
    const pc = Math.floor(+val(ch(c, 'ptCount')) || 0), cnt = Math.max(0, Math.min(100000, pc)), out = new Array(cnt).fill(null);
    // многоуровневые подписи: берём нижний (первый) уровень
    const lvl = ch(c, 'lvl') || c;
    for (const p of chs(lvl, 'pt')) { const i = +p.getAttribute('idx'); const v = ch(p, 'v'); if (Number.isInteger(i) && i >= 0 && i < cnt) out[i] = v ? v.textContent : null; }
    return out;
  };
  const colorOf = (sp, i) => {
    const f = sp && (all(sp, 'solidFill')[0]);
    const c = f && f.firstElementChild;
    if (c && c.localName === 'srgbClr') return '#' + val(c);
    if (c && c.localName === 'schemeClr') { const m = /accent(\d)/.exec(val(c) || ''); if (m) return CHART_PALETTE[(+m[1] - 1) % 6]; }
    return CHART_PALETTE[i % CHART_PALETTE.length];
  };
  const textOf = (t) => all(t, 't').map((x) => x.textContent).join('') || (all(t, 'v')[0] || {}).textContent || '';
  const root = doc && doc.documentElement;
  const chart = root && (ch(root, 'chart') || all(root, 'chart')[0]);
  const plot = chart && ch(chart, 'plotArea');
  if (!plot) return null;
  const types = { barChart: 'bar', bar3DChart: 'bar', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area', pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter', radarChart: 'line', bubbleChart: 'scatter' };
  const groups = [...plot.children].filter((e) => types[e.localName]);
  if (!groups.length) return null;
  const g0 = groups[0], kind = types[g0.localName];
  const res = { kind, dir: val(ch(g0, 'barDir')) || 'col', stack: val(ch(g0, 'grouping')) || 'clustered', series: [], title: '' };
  if (res.stack === 'standard') res.stack = kind === 'area' ? 'stacked' : 'clustered';
  let i = 0;
  for (const g of groups) {
    const k = types[g.localName];
    for (const s of chs(g, 'ser').slice(0, 255)) {
      const name = textOf(ch(s, 'tx'));
      const sp = ch(s, 'spPr');
      const cats = cache(ch(s, 'cat') || ch(s, 'xVal'));
      const vals = cache(ch(s, 'val') || ch(s, 'yVal')).map((v) => (v == null || v === '' ? null : +v));
      const pointColors = new Map(chs(s, 'dPt').slice(0, 10000).map((d) => [+val(ch(d, 'idx')), colorOf(ch(d, 'spPr'), +val(ch(d, 'idx')))]));
      res.series.push({ name, color: colorOf(sp, i), cats, vals, kind: k === 'pie' || k === 'doughnut' ? kind : k, pointColors });
      i++;
    }
  }
  if (!res.series.length) return null;
  const tt = ch(chart, 'title');
  if (tt && val(ch(chart, 'autoTitleDeleted')) !== '1') res.title = textOf(tt) || (res.series.length === 1 ? res.series[0].name : '');
  res.legend = !!ch(chart, 'legend');
  res.legendPos = val(ch(ch(chart, 'legend'), 'legendPos')) || 'r';
  return res;
}

/** «Круглые» деления оси: 0, 5, 10… */
function chartTicks(lo, hi, n = 5) {
  if (!(hi > lo)) { hi = lo + 1; }
  const raw = (hi - lo) / n, p = Math.pow(10, Math.floor(Math.log10(raw)));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * p).find((s) => s >= raw) || raw;
  const a = Math.floor(lo / step) * step, b = Math.ceil(hi / step) * step;
  const out = [];
  for (let v = a; v <= b + step / 2 && out.length < 30; v += step) out.push(+v.toFixed(10));
  return out;
}
const chartNum = (v) => (Math.abs(v) >= 1e6 ? (v / 1e6).toLocaleString('ru-RU', { maximumFractionDigits: 1 }) + ' млн' : v.toLocaleString('ru-RU', { maximumFractionDigits: 2 }));

/** Рисует диаграмму в прямоугольнике (x, y, w, h) контекста холста; k — точек холста на пункт (для размеров шрифта) */
function drawOoxmlChart(g, c, x, y, w, h, k = 1) {
  g.save();
  try { drawChartBody(g, c, x, y, w, h, k); } finally { g.restore(); }
}
function drawChartBody(g, c, x, y, w, h, k) {
  g.beginPath(); g.rect(x, y, w, h); g.clip();
  g.fillStyle = '#fff'; g.fillRect(x, y, w, h);
  const fs = Math.max(6, Math.min(11, h / 22)) * k, pad = 6 * k;
  g.font = `${fs}px Arimo, Arial, sans-serif`; g.textBaseline = 'middle';
  let top = y + pad, bottom = y + h - pad, left = x + pad, right = x + w - pad;
  if (c.title) {
    g.font = `bold ${fs * 1.3}px Arimo, Arial, sans-serif`; g.fillStyle = '#333'; g.textAlign = 'center';
    g.fillText(c.title, x + w / 2, top + fs * 0.8, w - 2 * pad);
    top += fs * 2; g.font = `${fs}px Arimo, Arial, sans-serif`;
  }
  const round = c.kind === 'pie' || c.kind === 'doughnut';
  // подписи легенды: для круговой — категории, иначе — ряды
  const s0 = c.series[0];
  const items = round
    ? s0.vals.map((_, i) => ({ t: String(s0.cats[i] ?? i + 1), col: s0.pointColors.get(i) || CHART_PALETTE[i % CHART_PALETTE.length] }))
    : c.series.map((s) => ({ t: s.name || '', col: s.color }));
  if (c.legend && items.some((it) => it.t)) {
    const side = c.legendPos === 'r' || c.legendPos === 'l';
    if (side) {
      const lw = Math.min(w * 0.35, Math.max(...items.map((it) => g.measureText(it.t).width)) + fs * 2);
      const lx = c.legendPos === 'r' ? right - lw : left;
      let ly = (top + bottom) / 2 - items.length * fs * 0.75;
      for (const it of items) { g.fillStyle = it.col; g.fillRect(lx, ly - fs * 0.35, fs * 0.7, fs * 0.7); g.fillStyle = '#333'; g.textAlign = 'left'; g.fillText(it.t, lx + fs, ly, lw - fs); ly += fs * 1.5; }
      if (c.legendPos === 'r') right -= lw + pad; else left += lw + pad;
    } else {
      const ly = c.legendPos === 't' ? top + fs * 0.6 : bottom - fs * 0.6;
      const total = items.reduce((a, it) => a + g.measureText(it.t).width + fs * 2.2, 0);
      let lx = Math.max(left, x + w / 2 - total / 2);
      for (const it of items) { g.fillStyle = it.col; g.fillRect(lx, ly - fs * 0.35, fs * 0.7, fs * 0.7); g.fillStyle = '#333'; g.textAlign = 'left'; g.fillText(it.t, lx + fs, ly); lx += g.measureText(it.t).width + fs * 2.2; }
      if (c.legendPos === 't') top += fs * 1.8; else bottom -= fs * 1.8;
    }
  }
  if (round) {
    const vals = s0.vals.map((v) => Math.max(0, v || 0)), sum = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = (left + right) / 2, cy = (top + bottom) / 2, r = Math.max(4, Math.min(right - left, bottom - top) / 2 - fs);
    let a = -Math.PI / 2;
    vals.forEach((v, i) => {
      const da = v / sum * Math.PI * 2;
      g.beginPath(); g.moveTo(cx, cy); g.arc(cx, cy, r, a, a + da); g.closePath();
      g.fillStyle = items[i].col; g.fill(); g.strokeStyle = '#fff'; g.lineWidth = k; g.stroke();
      if (v / sum > 0.04) { const m = a + da / 2; g.fillStyle = '#fff'; g.textAlign = 'center'; g.fillText(Math.round(v / sum * 100) + '%', cx + Math.cos(m) * r * 0.65, cy + Math.sin(m) * r * 0.65); }
      a += da;
    });
    if (c.kind === 'doughnut') { g.beginPath(); g.arc(cx, cy, r * 0.5, 0, Math.PI * 2); g.fillStyle = '#fff'; g.fill(); }

    return;
  }
  const horiz = c.kind === 'bar' && c.dir === 'bar';
  const n = Math.max(...c.series.map((s) => s.vals.length));
  const cats = (c.series.find((s) => s.cats.some((v) => v != null)) || s0).cats;
  const stacked = c.stack === 'stacked' || c.stack === 'percentStacked', pct = c.stack === 'percentStacked';
  // пределы значений
  let lo = 0, hi = 0;
  if (stacked) {
    for (let i = 0; i < n; i++) {
      let p = 0, m = 0, tot = 0;
      for (const s of c.series) { const v = s.vals[i] || 0; tot += Math.abs(v); if (v >= 0) p += v; else m += v; }
      if (pct) { p = tot ? p / tot * 100 : 0; m = tot ? m / tot * 100 : 0; }
      hi = Math.max(hi, p); lo = Math.min(lo, m);
    }
  } else for (const s of c.series) for (const v of s.vals) if (v != null) { hi = Math.max(hi, v); lo = Math.min(lo, v); }
  const scatter = c.kind === 'scatter';
  let xlo = 0, xhi = n - 1;
  if (scatter) { const xs = c.series.flatMap((s) => s.cats.map(Number)).filter(Number.isFinite); if (xs.length) { xlo = Math.min(...xs); xhi = Math.max(...xs); } }
  const ticks = chartTicks(lo, hi);
  const t0 = ticks[0], t1 = ticks[ticks.length - 1];
  const tickW = Math.max(...ticks.map((t) => g.measureText(chartNum(t) + (pct ? '%' : '')).width));
  // место под подписи осей
  const catLabel = (i) => String(cats[i] ?? i + 1);
  if (horiz) { let mw = 0; for (let i = 0; i < Math.min(n, 200); i++) mw = Math.max(mw, g.measureText(catLabel(i)).width); left += Math.min((right - left) * 0.3, mw) + fs * 0.6; }
  else left += tickW + fs * 0.6;
  bottom -= fs * 1.6;
  const pw = right - left, ph = bottom - top;
  if (pw < 10 || ph < 10) return;
  const vPos = (v) => (horiz ? left + (v - t0) / (t1 - t0) * pw : bottom - (v - t0) / (t1 - t0) * ph);
  // сетка и деления значений
  g.strokeStyle = '#d9d9d9'; g.lineWidth = Math.max(0.5, 0.5 * k); g.fillStyle = '#595959';
  for (const t of ticks) {
    const p = vPos(t);
    g.beginPath();
    if (horiz) { g.moveTo(p, top); g.lineTo(p, bottom); g.textAlign = 'center'; g.fillText(chartNum(t) + (pct ? '%' : ''), p, bottom + fs * 0.8); }
    else { g.moveTo(left, p); g.lineTo(right, p); g.textAlign = 'right'; g.fillText(chartNum(t) + (pct ? '%' : ''), left - fs * 0.3, p); }
    g.stroke();
  }
  // подписи категорий: не чаще, чем помещаются
  const slot = (horiz ? ph : pw) / Math.max(1, n);
  const every = Math.max(1, Math.ceil((horiz ? fs * 1.2 : fs * 4) / slot));
  g.fillStyle = '#595959';
  if (!scatter) for (let i = 0; i < n; i += every) {
    const mid = (horiz ? top : left) + slot * (i + 0.5);
    if (horiz) { g.textAlign = 'right'; g.fillText(catLabel(i), left - fs * 0.3, mid, x + w); }
    else { g.textAlign = 'center'; g.fillText(catLabel(i), mid, bottom + fs * 0.8, slot * every); }
  }
  const zero = vPos(Math.max(t0, Math.min(t1, 0)));
  const bars = c.series.filter((s) => s.kind === 'bar');
  const share = (i, v) => { if (!pct) return v; let tot = 0; for (const s of c.series) tot += Math.abs(s.vals[i] || 0); return tot ? v / tot * 100 : 0; };
  // столбцы
  if (bars.length) {
    const groupW = slot * 0.7, bw = stacked ? groupW : groupW / bars.length;
    const posAcc = new Array(n).fill(0), negAcc = new Array(n).fill(0);
    bars.forEach((s, si) => {
      for (let i = 0; i < n; i++) {
        const raw = s.vals[i]; if (raw == null) continue;
        const v = share(i, raw);
        let a0 = 0, a1 = v;
        if (stacked) { if (v >= 0) { a0 = posAcc[i]; a1 = posAcc[i] += v; } else { a0 = negAcc[i]; a1 = negAcc[i] += v; } }
        const p0 = vPos(a0), p1 = vPos(a1), off = (horiz ? top : left) + slot * i + (slot - groupW) / 2 + (stacked ? 0 : bw * si);
        g.fillStyle = s.pointColors.get(i) || s.color;
        if (horiz) g.fillRect(Math.min(p0, p1), off, Math.abs(p1 - p0), bw * 0.92);
        else g.fillRect(off, Math.min(p0, p1), bw * 0.92, Math.abs(p1 - p0));
      }
    });
  }
  // линии, области, точки
  const acc = new Array(n).fill(0);
  for (const s of c.series) {
    if (s.kind === 'bar') continue;
    const pts = [];
    for (let i = 0; i < s.vals.length; i++) {
      const raw = s.vals[i]; if (raw == null) continue;
      let v = share(i, raw);
      if (stacked) v = acc[i] += v;
      const px = scatter ? left + ((+s.cats[i] || i) - xlo) / ((xhi - xlo) || 1) * pw : left + slot * (i + 0.5);
      pts.push([px, vPos(v)]);
    }
    if (!pts.length) continue;
    g.strokeStyle = g.fillStyle = s.color; g.lineWidth = 2 * k;
    if (s.kind === 'area') {
      g.globalAlpha = 0.75; g.beginPath(); g.moveTo(pts[0][0], zero);
      for (const p of pts) g.lineTo(p[0], p[1]);
      g.lineTo(pts[pts.length - 1][0], zero); g.closePath(); g.fill(); g.globalAlpha = 1;
    } else if (s.kind === 'scatter') {
      for (const p of pts) { g.beginPath(); g.arc(p[0], p[1], 2.5 * k, 0, Math.PI * 2); g.fill(); }
    } else {
      g.beginPath(); pts.forEach((p, i) => (i ? g.lineTo(p[0], p[1]) : g.moveTo(p[0], p[1]))); g.stroke();
    }
  }
  // оси
  g.strokeStyle = '#8c8c8c'; g.lineWidth = Math.max(0.75, 0.75 * k); g.beginPath();
  if (horiz) { g.moveTo(zero, top); g.lineTo(zero, bottom); } else { g.moveTo(left, zero); g.lineTo(right, zero); }
  g.stroke();

}

/** Диаграмма → PNG (data URL) размером wPt × hPt пунктов, в 2 раза плотнее для чёткости в PDF; null — не получилось */
function ooxmlChartPng(doc, wPt, hPt) {
  try {
    const c = parseOoxmlChart(doc);
    if (!c) return null;
    const k = 2, cv = document.createElement('canvas');
    let cw = Math.max(20, Math.min(4000, Math.round(wPt * k))), chh = Math.max(20, Math.min(4000, Math.round(hPt * k)));
    const lim = Math.sqrt(4e6 / (cw * chh)); // не больше 4 Мп
    if (lim < 1) { cw = Math.max(20, Math.round(cw * lim)); chh = Math.max(20, Math.round(chh * lim)); }
    cv.width = cw; cv.height = chh;
    drawOoxmlChart(cv.getContext('2d'), c, 0, 0, cw, chh, k * Math.min(1, lim));
    const url = cv.toDataURL('image/png');
    cv.width = cv.height = 0;
    return url;
  } catch (e) {
    console.warn('Диаграмма:', e);
    return null;
  }
}
