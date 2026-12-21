'use strict';

/* =====================================================================
   BullConvert — бегущий бык в окне конвертации.
   Рисуется в отдельном потоке (OffscreenCanvas), поэтому не дёргается,
   пока страница занята файлом. Где это не поддерживается — рисуется на странице.
   На конвертацию не влияет: без этого файла окно работает как обычно.
   ===================================================================== */

/** Сцена целиком. Функция самостоятельная: её текст уходит в поток. */
function bullScene(canvas, raf) {
  const main = canvas.getContext('2d');
  let g = main; // куда рисуем сейчас: сцена или слой с быком
  // бык рисуется на своём слое, чтобы обвести его целиком ровным контуром
  const layer = () => { const c = typeof OffscreenCanvas !== 'undefined' ? new OffscreenCanvas(1, 1) : document.createElement('canvas'); return { c, x: c.getContext('2d') }; };
  const body2 = layer(), line = layer();
  const TAU = Math.PI * 2;
  const mix = (a, b, t) => a + (b - a) * t;
  const clamp = (v, a, b) => Math.min(b, Math.max(a, v));
  const smooth = (t) => t * t * (3 - 2 * t);
  const PAL = {
    light: { sky0: '#e3ecdf', sky1: '#f6f8f2', sun: 'rgba(255,255,255,.75)', far: '#cfddcb', near: '#b7ccb5', ground: '#8fae97', edge: '#7a9c84', grass: '#6f927a', dust: '255,255,255', shadow: 'rgba(37,56,48,.20)', pebble: 'rgba(255,255,255,.35)' },
    dark: { sky0: '#1b2822', sky1: '#26362d', sun: 'rgba(190,215,196,.10)', far: '#2b3d33', near: '#33493c', ground: '#41604e', edge: '#55775f', grass: '#5d8169', dust: '205,222,209', shadow: 'rgba(0,0,0,.34)', pebble: 'rgba(255,255,255,.12)' },
  };
  const C = { hide: '#fffef9', mid: '#eef1e6', shade: '#c5d2c2', farLeg: '#b3c3b3', farLeg2: '#9db19f', hoof: '#33463c', hoofFar: '#4a6054', horn: '#f6e6bd', hornTip: '#a98f58', nose: '#f0b896', nose2: '#d98f6c', ring: '#f2b632', ink: '#22332b', line: '#6f8b7a' };

  const S = { w: 0, h: 0, dpr: 1, theme: 'light', state: 'work', p: null, calm: false, on: false };
  let last = 0, clock = 0, phase = 0, speed = 0, pos = 0.5, road = 0, since = 0, dust = [], pending = false;

  /* ---- походка: галоп, копыто в опоре движется ровно со скоростью земли ---- */
  const DUTY = 0.30, STRIDE = 74, PERIOD = 0.56;             // доля опоры, длина опоры, секунд на цикл
  const GROUND = STRIDE / (DUTY * PERIOD);                   // единиц в секунду — чтобы ноги не скользили
  const LEGS = [
    { hind: true, far: true, off: 0.00 }, { hind: false, far: true, off: 0.42 },
    { hind: true, far: false, off: 0.13 }, { hind: false, far: false, off: 0.55 },
  ];
  function foot(leg, ph) {
    const t = (((ph + leg.off) % 1) + 1) % 1;
    const front = leg.hind ? 0.60 * STRIDE : 0.56 * STRIDE, back = front - STRIDE;
    if (t < DUTY) return { x: mix(front, back, t / DUTY), y: 0, tilt: mix(-0.10, 0.45, t / DUTY), t };
    const s = (t - DUTY) / (1 - DUTY);
    // перенос: копыто ещё немного уходит назад, складывается под корпусом и выносится вперёд
    const e = smooth(clamp((s - 0.06) / 0.88, 0, 1));
    const x = mix(back, front, e) - Math.sin(clamp(s / 0.3, 0, 1) * Math.PI) * 7 + Math.sin(clamp((s - 0.7) / 0.3, 0, 1) * Math.PI) * 6;
    const y = Math.pow(Math.sin(Math.PI * Math.pow(s, 0.85)), 1.15) * (leg.hind ? 30 : 34);
    return { x, y, tilt: mix(0.45, -0.10, s) + Math.sin(Math.PI * s) * 1.05, t };
  }
  /** сустав между двумя звеньями; side — в какую сторону он сгибается */
  function joint(ax, ay, bx, by, l1, l2, side) {
    const dx = bx - ax, dy = by - ay, d = clamp(Math.hypot(dx, dy), Math.abs(l1 - l2) + 0.5, l1 + l2 - 0.4);
    const a = Math.atan2(dy, dx), k = Math.acos(clamp((l1 * l1 + d * d - l2 * l2) / (2 * l1 * d), -1, 1)) * side;
    const jx = ax + Math.cos(a + k) * l1, jy = ay + Math.sin(a + k) * l1;
    const b = Math.atan2(by - jy, bx - jx);
    return { jx, jy, ex: jx + Math.cos(b) * l2, ey: jy + Math.sin(b) * l2 };
  }
  /** звено ноги: плавно сужается от r1 к r2 */
  function bone(x1, y1, r1, x2, y2, r2) {
    const a = Math.atan2(y2 - y1, x2 - x1), d = Math.max(0.01, Math.hypot(x2 - x1, y2 - y1));
    const k = Math.acos(clamp((r1 - r2) / d, -1, 1));
    g.beginPath();
    g.arc(x1, y1, r1, a + k, a - k);
    g.arc(x2, y2, r2, a - k, a + k);
    g.closePath(); g.fill();
  }

  function drawLeg(leg, w, body) {
    const f = foot(leg, phase);
    const rest = leg.hind ? (leg.far ? 6 : -9) : (leg.far ? 9 : -3);
    const hx = leg.hind ? -47 : 37, hy = leg.hind ? -66 : -60;
    // тазобедренный и плечевой суставы движутся вместе с корпусом
    const cs = Math.cos(body.rot), sn = Math.sin(body.rot);
    const ax = hx * cs - hy * sn, ay = hx * sn + hy * cs + body.y;
    const fx = hx + mix(rest, f.x, w), fy = -mix(0, f.y, w) - 9 - body.jump, tilt = mix(0, f.tilt, w);
    let skin = C.farLeg;
    if (!leg.far) { // верх ноги сливается с корпусом, книзу — чуть темнее
      skin = g.createLinearGradient(0, ay - 8, 0, ay + 34);
      skin.addColorStop(0, C.hide); skin.addColorStop(1, C.mid);
    }
    const k = mix(0.875, 1, w); // стоя нога почти прямая
    const L = leg.hind ? joint(ax, ay, fx, fy, 35 * k, 33 * k, 1) : joint(ax, ay, fx, fy, 30 * k, 30 * k, -1);
    g.fillStyle = skin;
    if (leg.hind) {
      bone(ax, ay, 19, L.jx, L.jy, 6.6);
      bone(L.jx, L.jy, 6.6, L.ex, L.ey, 4.5);
    } else {
      bone(ax, ay, 15, L.jx, L.jy, 6.8);
      bone(L.jx, L.jy, 6.8, L.ex, L.ey, 4.5);
    }
    // копыто
    g.save();
    g.translate(L.ex, L.ey); g.rotate(tilt);
    g.fillStyle = leg.far ? C.farLeg : C.mid; bone(0, -1, 4.5, 1.6, 3, 5);
    g.fillStyle = leg.far ? C.hoofFar : C.hoof;
    g.beginPath(); g.moveTo(-3.8, 2.2); g.lineTo(6.2, 1.6); g.quadraticCurveTo(8.2, 5, 9.6, 9); g.lineTo(-5, 9); g.quadraticCurveTo(-5, 5, -3.8, 2.2); g.closePath(); g.fill();
    g.restore();
    return f;
  }

  function torso() {
    g.beginPath();
    g.moveTo(-68, -84);
    g.bezierCurveTo(-62, -98, -42, -100, -20, -95);
    g.bezierCurveTo(-4, -92, 6, -101, 22, -110);
    g.bezierCurveTo(38, -118, 58, -110, 68, -96);
    g.bezierCurveTo(78, -82, 74, -64, 62, -52);
    g.bezierCurveTo(54, -42, 40, -38, 24, -42);
    g.bezierCurveTo(0, -40, -18, -44, -34, -50);
    g.bezierCurveTo(-50, -46, -66, -52, -71, -64);
    g.bezierCurveTo(-75, -73, -73, -79, -68, -84);
    g.closePath();
  }

  function horn(dx, dy, dim) {
    const gr = g.createLinearGradient(0, -14, 30, -44);
    gr.addColorStop(0, dim ? '#d9cba6' : C.horn); gr.addColorStop(0.62, dim ? '#c7b68c' : C.horn); gr.addColorStop(1, C.hornTip);
    g.save(); g.translate(dx, dy); g.fillStyle = gr;
    g.beginPath(); g.moveTo(-3, -13); g.bezierCurveTo(-6, -31, 8, -43, 28, -45); g.bezierCurveTo(16, -36, 11, -27, 11, -14); g.quadraticCurveTo(4, -9, -3, -13); g.closePath(); g.fill();
    g.restore();
  }

  function head(a, ear, blink) {
    g.save();
    g.translate(66, -90); g.rotate(a);
    horn(10, 1, true);
    // дальнее ухо
    g.fillStyle = C.farLeg; g.beginPath(); g.ellipse(-2, -9, 11, 4.6, 0.35 + ear, 0, TAU); g.fill();
    const gr = g.createLinearGradient(6, -18, 8, 34);
    gr.addColorStop(0, C.hide); gr.addColorStop(0.55, C.hide); gr.addColorStop(1, C.shade);
    g.fillStyle = gr;
    g.beginPath(); g.moveTo(-12, -14);
    g.bezierCurveTo(-2, -24, 14, -22, 22, -12);
    g.bezierCurveTo(30, -2, 37, 9, 42, 18);
    g.bezierCurveTo(46, 27, 41, 35, 32, 34);
    g.bezierCurveTo(21, 33, 13, 29, 5, 23);
    g.bezierCurveTo(-8, 19, -18, 8, -18, -3);
    g.closePath(); g.fill();
    // морда и кольцо, как на логотипе
    g.save(); g.clip();
    g.fillStyle = C.nose; g.beginPath(); g.ellipse(38, 27, 13.5, 12, 0.5, 0, TAU); g.fill();
    g.restore();
    g.fillStyle = C.ink; g.beginPath(); g.ellipse(39.5, 21, 2.1, 2.9, -0.5, 0, TAU); g.fill();
    g.strokeStyle = C.nose2; g.lineWidth = 1.7; g.lineCap = 'round';
    g.beginPath(); g.moveTo(27, 30); g.quadraticCurveTo(32, 31.5, 36, 29.5); g.stroke();
    g.strokeStyle = C.ring; g.lineWidth = 2.6; g.beginPath(); g.arc(43.5, 30, 5, -1.9, 2.5); g.stroke();
    // глаз и сердитая бровь
    g.fillStyle = C.ink; g.beginPath(); g.ellipse(17, -0.5, 3, Math.max(0.5, 3.6 * blink), 0.2, 0, TAU); g.fill();
    if (blink > 0.5) { g.fillStyle = '#fff'; g.beginPath(); g.arc(18.2, -1.9, 1, 0, TAU); g.fill(); }
    g.strokeStyle = C.ink; g.lineWidth = 3; g.beginPath(); const calmBrow = S.state === 'done' ? clamp(since * 1.6, 0, 1) : 0; g.moveTo(8, mix(-10, -8, calmBrow)); g.lineTo(22, mix(-5.5, -9, calmBrow)); g.stroke();
    horn(-1, 1, false);
    // ближнее ухо
    g.save(); g.translate(-8, -8); g.rotate(ear);
    g.fillStyle = C.mid; g.beginPath(); g.moveTo(4, -4); g.bezierCurveTo(-6, -11, -19, -9, -25, -2); g.bezierCurveTo(-17, 6, -5, 7, 4, 3); g.closePath(); g.fill();
    g.fillStyle = C.nose; g.globalAlpha = 0.75; g.beginPath(); g.moveTo(-3, -2); g.bezierCurveTo(-9, -6, -16, -5, -20, -2); g.bezierCurveTo(-14, 2, -8, 3, -3, 1); g.closePath(); g.fill();
    g.restore();
    g.restore();
  }

  function tail(w, t) {
    const lift = mix(0, 1, w), s = Math.sin(phase * TAU + 1), idle = Math.sin(t * 1.7) * (1 - w);
    const x1 = mix(-80, -94, lift), y1 = mix(-74, -104, lift) + s * 3 * w, x2 = mix(-80 + idle * 7, -116, lift), y2 = mix(-42, -92, lift) + s * 9 * w;
    g.strokeStyle = C.mid; g.lineWidth = 5; g.lineCap = 'round';
    g.beginPath(); g.moveTo(-67, -84); g.quadraticCurveTo(x1, y1, x2, y2); g.stroke();
    const a = Math.atan2(y2 - y1, x2 - x1);
    g.save(); g.translate(x2, y2); g.rotate(a + s * 0.25 * w); g.fillStyle = '#6d8a77';
    g.beginPath(); g.moveTo(-3, -2.6); g.bezierCurveTo(6, -8, 15, -5, 21, 1); g.bezierCurveTo(13, 7, 5, 6, -3, 2.6); g.closePath(); g.fill();
    g.restore();
  }

  function bull(t) {
    const w = smooth(clamp(speed, 0, 1)), ph = phase * TAU;
    const jump = S.state === 'done' && since > 0.55 && since < 1.05 ? Math.sin((since - 0.55) / 0.5 * Math.PI) * 13 : 0;
    const breath = Math.sin(t * 2.4) * (1 - w);
    const body = { y: Math.sin(ph + 0.9) * 4.5 * w + 2 * w - breath * 0.5 - jump, rot: Math.sin(ph + 2.5) * 0.065 * w, jump };
    const puffs = [];
    for (const l of LEGS) if (l.far) { const f = drawLeg(l, w, body); puffs.push([l, f]); }
    g.save();
    g.translate(0, body.y); g.rotate(body.rot);
    tail(w, t);
    const st = 1 + Math.sin(ph + 1.6) * 0.022 * w; g.scale(st, 1 / st);
    torso();
    const gr = g.createLinearGradient(0, -116, 0, -38);
    gr.addColorStop(0, C.hide); gr.addColorStop(0.5, C.hide); gr.addColorStop(0.78, C.mid); gr.addColorStop(1, C.shade);
    g.fillStyle = gr; g.fill();
    g.restore();
    for (const l of LEGS) if (!l.far) { const f = drawLeg(l, w, body); puffs.push([l, f]); }
    g.save();
    g.translate(0, body.y); g.rotate(body.rot);
    // мягкие складки плеча и бедра
    g.strokeStyle = 'rgba(120,145,126,.38)'; g.lineWidth = 2; g.lineCap = 'round';
    g.beginPath(); g.moveTo(20, -84); g.quadraticCurveTo(13, -68, 21, -53); g.stroke();
    g.beginPath(); g.moveTo(-31, -82); g.quadraticCurveTo(-24, -69, -30, -56); g.stroke();
    let ha = mix(-0.10 + breath * 0.02, 0.20 + Math.sin(ph + 0.2) * 0.075, w);
    if (S.state === 'done') ha -= 0.16 * (1 - w);
    if (S.state === 'error') ha += (0.42 + Math.sin(since * 11) * 0.10 * Math.exp(-since * 1.3)) * (1 - w);
    const blink = (t % 3.4) > 3.27 ? 0.1 : 1;
    head(ha, mix(Math.sin(t * 1.3) * 0.06, 0.28 + Math.sin(ph + 1.4) * 0.16, w), blink);
    g.restore();
    return puffs;
  }

  /** холмы: сумма волн с целым числом периодов, поэтому полоса бесшовная */
  function hills(color, base, amp, shift, len) {
    g.fillStyle = color; g.beginPath(); g.moveTo(0, S.h);
    for (let x = 0; x <= S.w + 6; x += 6) {
      const u = (x + shift) / len * TAU;
      g.lineTo(x, base - amp * (0.55 + 0.32 * Math.sin(u) + 0.2 * Math.sin(u * 2 + 1.3)));
    }
    g.lineTo(S.w, S.h); g.closePath(); g.fill();
  }

  const wasDown = LEGS.map(() => false);
  function frame(dt) {
    const P = PAL[S.theme] || PAL.light, W = S.w, H = S.h;
    if (!W || !H) return;
    const scale = clamp(W / 590, 0.45, 0.8), gy = H - 30;
    clock += dt; since += dt;
    const run = S.state === 'work' && !S.calm;
    speed += ((run ? 1 : 0) - speed) * (1 - Math.exp(-dt * (run ? 5 : 3.6)));
    if (!run && speed < 0.004) speed = 0;
    phase = (phase + dt / PERIOD * speed) % 1;
    const step = GROUND * scale * speed * dt;
    road += step;
    // место на дорожке: по проценту, а если он неизвестен — плавно около середины
    const goal = S.state === 'done' ? 1 : S.state === 'error' ? pos : S.p != null ? S.p : 0.5 + Math.sin(clock * 0.8) * 0.3;
    pos += (goal - pos) * (1 - Math.exp(-dt * 2.6));
    const bx = mix(W * 0.385, W * 0.585, clamp(pos, 0, 1));

    g.setTransform(S.dpr, 0, 0, S.dpr, 0, 0);
    const sky = g.createLinearGradient(0, 0, 0, gy); sky.addColorStop(0, P.sky0); sky.addColorStop(1, P.sky1);
    g.fillStyle = sky; g.fillRect(0, 0, W, H);
    g.fillStyle = P.sun; g.beginPath(); g.arc(W * 0.5, gy - 66, 46, 0, TAU); g.fill();
    hills(P.far, gy + 2, 52, road * 0.10, 420);
    hills(P.near, gy + 3, 27, road * 0.26 + 120, 300);
    g.fillStyle = P.ground; g.fillRect(0, gy, W, H - gy);
    g.fillStyle = P.edge; g.fillRect(0, gy, W, 2);
    // трава и камешки идут вместе с землёй
    const gap = 58, first = Math.floor(road / gap);
    for (let i = first - 1; i * gap - road < W + gap; i++) {
      const r = Math.abs(Math.sin(i * 12.9898) * 43758.5453) % 1, x = i * gap - road + r * 30;
      if (r > 0.42) {
        g.strokeStyle = P.grass; g.lineWidth = 1.8; g.lineCap = 'round';
        g.beginPath();
        for (const [a, h] of [[-4, 5], [0, 8], [4, 5.5]]) { g.moveTo(x + a * 0.4, gy + 1); g.quadraticCurveTo(x + a * 0.5, gy - h * 0.6, x + a, gy - h); }
        g.stroke();
      }
      g.fillStyle = P.pebble; g.beginPath(); g.ellipse(x + 24, gy + 9 + r * 12, 3 + r * 5, 1.4, 0, 0, TAU); g.fill();
    }
    // тень
    const lift = Math.sin(phase * TAU + 0.9) * speed;
    g.fillStyle = P.shadow; g.beginPath(); g.ellipse(bx, gy + 7, (74 + lift * 7) * scale, 5.4 * scale, 0, 0, TAU); g.fill();
    // пыль за копытами
    dust = dust.filter((d) => (d.t += dt) < d.life);
    for (const d of dust) {
      d.x += (d.vx * speed) * dt - step * 0.55; d.y -= d.vy * dt;
      const k = d.t / d.life;
      g.fillStyle = `rgba(${P.dust},${(0.62 * (1 - k) * (1 - k)).toFixed(3)})`;
      g.beginPath(); g.arc(d.x, d.y, d.r * (0.55 + k * 1.5), 0, TAU); g.fill();
    }
    const bw = Math.ceil(290 * scale * S.dpr), bh = Math.ceil(172 * scale * S.dpr), ox = 150 * scale, oy = 160 * scale;
    for (const l of [body2, line]) {
      if (l.c.width !== bw || l.c.height !== bh) { l.c.width = bw; l.c.height = bh; }
      l.x.setTransform(1, 0, 0, 1, 0, 0); l.x.globalCompositeOperation = 'source-over'; l.x.clearRect(0, 0, bw, bh);
    }
    g = body2.x;
    g.setTransform(S.dpr * scale, 0, 0, S.dpr * scale, ox * S.dpr, oy * S.dpr);
    const feet = bull(clock);
    g = main;
    // контур: силуэт быка, раздвинутый на волос во все стороны
    const o = clamp(1.5 * scale, 0.8, 1.2) * S.dpr;
    for (let i = 0; i < 12; i++) line.x.drawImage(body2.c, Math.cos(i / 12 * TAU) * o, Math.sin(i / 12 * TAU) * o);
    line.x.globalCompositeOperation = 'source-in'; line.x.fillStyle = C.line; line.x.fillRect(0, 0, bw, bh);
    g.save();
    g.setTransform(1, 0, 0, 1, Math.round((bx - ox) * S.dpr), Math.round((gy + 5 - oy) * S.dpr));
    g.drawImage(line.c, 0, 0); g.drawImage(body2.c, 0, 0);
    g.restore();
    feet.forEach(([l, f], i) => {
      const down = f.t < DUTY;
      if (wasDown[i] && !down && speed > 0.45 && dust.length < 40) {
        for (let n = 0; n < 3; n++) dust.push({ x: bx + ((l.hind ? -47 : 37) + f.x - 4) * scale, y: gy + 3 - Math.random() * 3, vx: -14 - Math.random() * 26, vy: 5 + Math.random() * 13, r: 2.4 + Math.random() * 3, t: 0, life: 0.42 + Math.random() * 0.35 });
      }
      wasDown[i] = down;
    });
  }

  function tick(now) {
    pending = false;
    if (!S.on) return;
    const dt = clamp((now - last) / 1000, 0, 0.05); last = now;
    frame(dt);
    if (!S.calm) { pending = true; raf(tick); }
  }
  /** новые данные: размер, тема, состояние, доля готовности, включить/выключить */
  return function update(m) {
    if (m.reset) { speed = 0.55; pos = 0; since = 0; dust = []; }
    if (m.state && m.state !== S.state) since = 0;
    Object.assign(S, m);
    if (m.w && m.h) { canvas.width = Math.round(m.w * S.dpr); canvas.height = Math.round(m.h * S.dpr); }
    if (S.calm) { speed = 0; pos = S.state === 'done' ? 1 : 0.5; if (S.on) frame(0); return; }
    if (S.on && !pending) { pending = true; raf((t) => { last = t - 16; tick(t); }); }
  };
}

/** управление сценой со страницы */
var bullRun = (() => {
  const stage = document.getElementById('convStage');
  let canvas = document.getElementById('bullCanvas');
  if (!stage || !canvas) return null;
  const calm = matchMedia('(prefers-reduced-motion: reduce)');
  let send = null, state = {};

  const onPage = () => {
    const update = bullScene(canvas, (f) => requestAnimationFrame(f));
    return update;
  };
  function boot() {
    if (send) return;
    if (canvas.transferControlToOffscreen && window.Worker) {
      try {
        const code = `const scene = ${bullScene.toString()};\nlet up = null;\nconst raf = self.requestAnimationFrame ? (f) => self.requestAnimationFrame(f) : (f) => setTimeout(() => f(performance.now()), 16);\nonmessage = (e) => { if (e.data.canvas) up = scene(e.data.canvas, raf); else up(e.data); };`;
        const url = URL.createObjectURL(new Blob([code], { type: 'text/javascript' }));
        const w = new Worker(url);
        const off = canvas.transferControlToOffscreen();
        w.postMessage({ canvas: off }, [off]);
        send = (m) => w.postMessage(m);
        // поток не запустился — рисуем на странице на новом холсте
        w.onerror = (e) => {
          e.preventDefault(); w.terminate();
          const c = canvas.cloneNode(); canvas.replaceWith(c); canvas = c;
          send = onPage(); send({ ...state, ...size() });
        };
        return;
      } catch { /* ниже — обычный способ */ }
    }
    send = onPage();
  }
  const size = () => ({ w: stage.clientWidth, h: stage.clientHeight, dpr: Math.min(2.5, window.devicePixelRatio || 1) });
  const put = (m) => { Object.assign(state, m); delete state.reset; if (send) send(m); };
  const look = () => ({ theme: document.documentElement.dataset.theme || 'light', calm: calm.matches });

  new ResizeObserver(() => { if (state.on && stage.clientWidth) put(size()); }).observe(stage);
  return {
    start() { boot(); put({ ...size(), ...look(), state: 'work', p: null, on: true, reset: true }); },
    set(st, p) { if (state.on && (state.state !== st || state.p !== p)) put({ state: st, p }); },
    stop() { if (state.on) put({ on: false }); },
  };
})();
