'use strict';
/* BullConvert — вёрстка PDF (pdfmake) в отдельном потоке: страница не замирает, несколько потоков верстают куски одновременно.
   Сообщение: { id, libs: [pdfmake, vfs_fonts], vfs, fonts, dd }. В таблицах вместо функций layout — массивы толщин линий _h/_v. */
let ready = false, pdfLibReady = false, cur = null;
// pdfmake сообщает об ошибке вёрстки необработанным отказом промиса — отправляем её странице, иначе она ждала бы до тайм-аута
self.onunhandledrejection = (ev) => { ev.preventDefault(); postMessage({ id: cur, err: String(ev.reason && ev.reason.message || ev.reason) }); };
onmessage = async (e) => {
  const { id, libs, vfs, fonts, dd, merge } = e.data;
  cur = id;
  // склейка готовых кусков в один PDF (pdf-lib) — тоже здесь, чтобы страница не замирала
  if (merge) {
    try {
      if (!pdfLibReady) { importScripts(merge.lib); pdfLibReady = true; }
      const out = await PDFLib.PDFDocument.create();
      for (const b of merge.bufs) {
        const src = await PDFLib.PDFDocument.load(b);
        for (const pg of await out.copyPages(src, src.getPageIndices())) out.addPage(pg);
      }
      if (merge.title) out.setTitle(merge.title);
      const bytes = await out.save();
      const buf = bytes.buffer.byteLength === bytes.byteLength ? bytes.buffer : bytes.slice().buffer;
      postMessage({ id, buf }, [buf]);
    } catch (err) { postMessage({ id, err: String(err && err.message || err) }); }
    return;
  }
  try {
    if (!ready) { importScripts(...libs); ready = true; }
    Object.assign(pdfMake.vfs, vfs || {});
    pdfMake.fonts = Object.assign(pdfMake.fonts || {}, fonts || {});
    for (const c of dd.content) if (c && c.table && c.layout && c.layout._h) c.layout = pdfmakeGridLayout(c.layout._h, c.layout._v);
    pdfMake.createPdf(dd).getBuffer((b) => {
      const buf = b.buffer.byteLength === b.byteLength ? b.buffer : b.slice().buffer;
      postMessage({ id, buf }, [buf]);
    });
  } catch (err) {
    postMessage({ id, err: String(err && err.message || err) });
  }
};

function pdfmakeGridLayout(h, v) {
  return {
    hLineWidth: (i) => (h[i] == null ? 0.5 : h[i]),
    vLineWidth: (j) => (v[j] == null ? 0.5 : v[j]),
    paddingLeft: () => 0, paddingRight: () => 0, paddingTop: () => 0, paddingBottom: () => 0,
  };
}
