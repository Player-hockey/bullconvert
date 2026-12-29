// Плотное сжатие фото в отдельном потоке (страница не подвисает): MozJPEG, OxiPNG, libwebp из jSquash (Apache-2.0).
// Запрос: { id, kind: 'jpeg' | 'webp' | 'png', img: ImageData, quality: 0…1 } → ответ { id, buf } или { id, error }.
const V = './vendor/npm/@jsquash/';
const JPEG = { quality: 75, baseline: false, arithmetic: false, progressive: true, optimize_coding: true, smoothing: 0,
  color_space: 3, quant_table: 3, trellis_multipass: false, trellis_opt_zero: false, trellis_opt_table: false, trellis_loops: 1,
  auto_subsample: true, chroma_subsample: 2, separate_chroma_quality: false, chroma_quality: 75 };
const WEBP = { quality: 75, target_size: 0, target_PSNR: 0, method: 4, sns_strength: 50, filter_strength: 60, filter_sharpness: 0,
  filter_type: 1, partitions: 0, segments: 4, pass: 1, show_compressed: 0, preprocessing: 0, autofilter: 0, partition_limit: 0,
  alpha_compression: 1, alpha_filtering: 1, alpha_quality: 100, lossless: 0, exact: 0, image_hint: 0, emulate_jpeg_size: 0,
  thread_level: 0, low_memory: 0, near_lossless: 100, use_delta_palette: 0, use_sharp_yuv: 0 };
// проверка SIMD: крошечный модуль с инструкцией v128
const SIMD = (() => { try { return WebAssembly.validate(new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0, 1, 5, 1, 96, 0, 1, 123, 3, 2, 1, 0, 10, 10, 1, 8, 0, 65, 0, 253, 15, 253, 98, 11])); } catch { return false; } })();
const mods = {};
const load = (kind) => mods[kind] || (mods[kind] = (async () => {
  if (kind === 'png') {
    const m = await import(V + 'oxipng@2.3.0/codec/pkg/squoosh_oxipng.js');
    await m.default();
    return m;
  }
  const path = kind === 'jpeg' ? 'jpeg@1.6.0/codec/enc/mozjpeg_enc.js' : `webp@1.5.0/codec/enc/webp_enc${SIMD ? '_simd' : ''}.js`;
  return (await import(V + path)).default({ noInitialRun: true });
})().catch((e) => { delete mods[kind]; throw e; }));

const CRC = Uint32Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xEDB88320 ^ (n >>> 1) : n >>> 1; return n; });
function pngChunk(name, data) {
  const u8 = new Uint8Array(data.length + 12), v = new DataView(u8.buffer);
  v.setUint32(0, data.length);
  for (let i = 0; i < 4; i++) u8[4 + i] = name.charCodeAt(i);
  u8.set(data, 8);
  let c = ~0;
  for (let i = 4; i < data.length + 8; i++) c = CRC[(c ^ u8[i]) & 255] ^ (c >>> 8);
  v.setUint32(data.length + 8, ~c);
  return u8;
}
/** Страница с текстом — это до 256 цветов: PNG с палитрой, сжатый самим браузером. Без потерь, размер как у OxiPNG, а быстрее в разы. Цветов больше — null */
async function palettePng({ data, width: w, height: h }) {
  if (typeof CompressionStream === 'undefined') return null;
  const px = new Uint32Array(data.buffer, data.byteOffset, w * h), idx = new Uint8Array(w * h), index = new Map();
  let last = -1, v = 0;
  for (let i = 0; i < px.length; i++) {
    if (px[i] !== last) {
      last = px[i];
      v = index.get(last);
      if (v === undefined) { if (index.size === 256) return null; index.set(last, v = index.size); }
    }
    idx[i] = v;
  }
  const n = index.size, bits = n > 16 ? 8 : n > 4 ? 4 : n > 2 ? 2 : 1, per = 8 / bits, line = Math.ceil(w / per) + 1;
  const raw = new Uint8Array(line * h); // первый байт строки — способ записи (0 — как есть)
  for (let y = 0; y < h; y++) {
    if (per === 1) { raw.set(idx.subarray(y * w, (y + 1) * w), y * line + 1); continue; }
    for (let x = 0; x < w; x++) raw[y * line + 1 + ((x / per) | 0)] |= idx[y * w + x] << (8 - bits - (x % per) * bits);
  }
  const colors = new Uint8Array(new Uint32Array(index.keys()).buffer), plte = new Uint8Array(n * 3), trns = new Uint8Array(n);
  for (let i = 0; i < n; i++) { plte.set(colors.subarray(i * 4, i * 4 + 3), i * 3); trns[i] = colors[i * 4 + 3]; }
  const head = new Uint8Array(13), hv = new DataView(head.buffer);
  hv.setUint32(0, w); hv.setUint32(4, h); head[8] = bits; head[9] = 3; // 3 — цвета из палитры
  const z = new Uint8Array(await new Response(new Blob([raw]).stream().pipeThrough(new CompressionStream('deflate'))).arrayBuffer());
  const parts = [new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]), pngChunk('IHDR', head), pngChunk('PLTE', plte)];
  if (trns.some((a) => a < 255)) parts.push(pngChunk('tRNS', trns));
  parts.push(pngChunk('IDAT', z), pngChunk('IEND', new Uint8Array(0)));
  return new Uint8Array(await new Blob(parts).arrayBuffer());
}

self.onmessage = async ({ data: { id, kind, img, quality, gray, fast } }) => {
  try {
    const big = img.width * img.height > 5e5;
    const quick = kind === 'png' && big ? await palettePng(img) : null;
    if (quick) { self.postMessage({ id, buf: quick.buffer }, [quick.buffer]); return; }
    const m = await load(kind);
    const q = Math.round(Math.max(0.05, Math.min(1, quality || 0.9)) * 100);
    let out;
    // уровень 0 на странице или фото в 2–10 раз быстрее уровня 2, а файл больше лишь на ~10 %; мелкие значки — плотнее
    if (kind === 'png') out = m.optimise_raw(img.data, img.width, img.height, big ? 0 : 2, false, false);
    else if (kind === 'jpeg') out = m.encode(img.data, img.width, img.height, { ...JPEG, quality: q, chroma_quality: q, ...(fast ? { baseline: true, progressive: false } : {}), ...(gray ? { color_space: 1, auto_subsample: false } : {}) }); // color_space 1 — серая
    // 100 % — без потерь: сжатие с потерями на «максимуме» раздувает файл в десятки раз и всё равно чуть меняет цвета
    else out = m.encode(img.data, img.width, img.height, q >= 100 ? { ...WEBP, quality: 75, lossless: 1, method: 4 } : { ...WEBP, quality: q });
    if (!out) throw new Error('кодировщик не вернул данные');
    const buf = out.slice().buffer; // копия из памяти WebAssembly
    self.postMessage({ id, buf }, [buf]);
  } catch (e) {
    self.postMessage({ id, error: String((e && e.message) || e) });
  }
};
