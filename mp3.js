// Кодирование MP3 в отдельном потоке (lamejs, LGPL): страница не подвисает, звук приходит кусками.
// { init: { ch, sr, kbps, lib } } → готов; { pcm: [Int16Array L, Int16Array R?] } → { mp3 }; { flush: true } → { mp3, done: true }
let enc = null;
self.onmessage = ({ data }) => {
  try {
    if (data.init) {
      importScripts(data.init.lib);
      enc = new lamejs.Mp3Encoder(data.init.ch, data.init.sr, data.init.kbps);
      self.postMessage({ ready: true });
    } else if (data.pcm) {
      const [L, R] = data.pcm, parts = [];
      for (let i = 0; i < L.length; i += 1152 * 8) {
        const out = R ? enc.encodeBuffer(L.subarray(i, i + 1152 * 8), R.subarray(i, i + 1152 * 8)) : enc.encodeBuffer(L.subarray(i, i + 1152 * 8));
        if (out.length) parts.push(new Uint8Array(out));
      }
      const mp3 = concat(parts);
      self.postMessage({ mp3 }, [mp3.buffer]);
    } else if (data.flush) {
      const mp3 = new Uint8Array(enc.flush());
      self.postMessage({ mp3, done: true }, [mp3.buffer]);
    }
  } catch (e) {
    self.postMessage({ error: String((e && e.message) || e) });
  }
};
function concat(parts) {
  const out = new Uint8Array(parts.reduce((a, p) => a + p.length, 0));
  let o = 0;
  for (const p of parts) { out.set(p, o); o += p.length; }
  return out;
}
