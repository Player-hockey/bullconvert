'use strict';
(() => {
  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  let c = null;
  try { c = JSON.parse(localStorage.getItem('bcConsent') || 'null'); } catch { /* хранилище недоступно */ }
  const rec = $('rec');
  if (!c || !c.at) {
    rec.classList.add('none');
    $('recText').innerHTML = 'В этом браузере согласие не дано или было отозвано. Оно будет запрошено при следующем открытии '
      + '<a href="./">BullConvert</a>.';
    return;
  }
  const when = new Date(c.at);
  const fmt = isNaN(when) ? c.at : when.toLocaleString('ru-RU', { dateStyle: 'long', timeStyle: 'medium' });
  rec.classList.add('given');
  $('recText').textContent = 'Согласие дано. Эта отметка хранится только в вашем браузере и подтверждает, когда и на каких условиях оно было получено.';
  const rows = [
    ['Документ', 'Согласие на обработку персональных данных, ' + (c.doc || 'редакция 4')],
    ['Дата и время', fmt],
    ['Номер отметки', c.id || '—'],
    ['Подтверждено словами', c.text || '«Я ознакомлен(а) с Политикой конфиденциальности и даю согласие на обработку персональных данных»'],
    ['Способ', 'отметка флажка и нажатие кнопки «Принять»'],
  ];
  $('recData').innerHTML = rows.map(([k, v]) => `<dt>${esc(k)}</dt><dd>${esc(v)}</dd>`).join('');
  $('recData').hidden = false; $('recActions').hidden = false;
  /* Настоящий PDF-файл. Печать браузера (print) в установленном приложении на телефоне не открывается. */
  const load = (src) => new Promise((ok, bad) => {
    const s = document.createElement('script');
    s.src = src; s.onload = ok; s.onerror = () => { s.remove(); bad(new Error('Не удалось загрузить модуль PDF. Проверьте интернет и повторите.')); };
    document.head.appendChild(s);
  });
  async function consentPdf() {
    if (!window.pdfMake) await load('vendor/npm/pdfmake@0.2.10/build/pdfmake.bc11.min.js');
    if (!window.pdfMake.vfs) await load('vendor/npm/pdfmake@0.2.10/build/vfs_fonts.js');
    const text = (el) => el.textContent.replace(/→/g, '—').replace(/\s+/g, ' ').trim(); // стрелки нет в шрифте PDF
    const body = [...document.querySelectorAll('#doc > *')].map((el) => (el.tagName === 'UL'
      ? { ul: [...el.children].map(text), margin: [0, 0, 0, 6] }
      : el.tagName === 'H1' ? { text: text(el), fontSize: 16, bold: true, margin: [0, 14, 0, 2] }
        : el.tagName === 'H2' ? { text: text(el), fontSize: 12, bold: true, margin: [0, 8, 0, 3], headlineLevel: 1 }
          : { text: text(el), margin: [0, 0, 0, 5], color: el.classList.contains('muted') ? '#5d6d64' : undefined }));
    const mark = { table: { widths: [130, '*'], body: rows.map(([k, v]) => [{ text: k, color: '#5d6d64' }, String(v)]) }, layout: 'lightHorizontalLines' };
    return new Promise((ok, bad) => {
      const timer = setTimeout(() => bad(new Error('PDF не создался за минуту. Повторите ещё раз.')), 60000);
      window.pdfMake.createPdf({
        info: { title: 'Согласие на обработку персональных данных — BullConvert' },
        pageSize: 'A4', pageMargins: [50, 45, 45, 50],
        defaultStyle: { font: 'Roboto', fontSize: 10, lineHeight: 1.2 },
        // заголовок раздела не остаётся один внизу листа
        pageBreakBefore: (n, after) => n.headlineLevel === 1 && after.length === 0,
        footer: (p, n) => ({ text: `${p} / ${n}`, alignment: 'center', fontSize: 8, color: '#5d6d64', margin: [0, 16, 0, 0] }),
        content: [{ text: 'Отметка о согласии', fontSize: 12, bold: true, margin: [0, 0, 0, 6] }, mark, ...body],
      }).getBlob((b) => { clearTimeout(timer); ok(b); });
    });
  }
  let pdfUrl = '';
  $('savePdf').onclick = async () => {
    const btn = $('savePdf'), msg = $('pdfMsg'), name = 'Согласие BullConvert.pdf';
    btn.disabled = true; msg.hidden = false; msg.textContent = 'Создаю PDF…';
    try {
      const file = new File([await consentPdf()], name, { type: 'application/pdf' });
      if (pdfUrl) URL.revokeObjectURL(pdfUrl);
      pdfUrl = URL.createObjectURL(file);
      const link = document.createElement('a');
      link.href = pdfUrl; link.download = name; link.textContent = 'Скачать ещё раз';
      msg.replaceChildren('PDF готов. Если загрузка не началась: ', link);
      // запасной путь для телефона: меню «Поделиться» → «Сохранить в Файлы», почта, мессенджер
      let share = false;
      try { share = !!navigator.canShare && navigator.canShare({ files: [file] }); } catch { /* не поддерживается */ }
      if (share) {
        const b = document.createElement('button');
        b.type = 'button'; b.textContent = 'Поделиться или сохранить';
        b.onclick = () => navigator.share({ files: [file], title: name }).catch(() => {});
        msg.append(' ', b);
      }
      link.click();
    } catch (e) {
      msg.textContent = e.message || 'Не удалось создать PDF.';
    }
    btn.disabled = false;
  };
  $('revoke').onclick = () => {
    if (!confirm('Отозвать согласие на обработку персональных данных? Подсчёт посещений прекратится, а при следующем открытии BullConvert согласие будет запрошено снова.')) return;
    try { localStorage.removeItem('bcConsent'); } catch { /* хранилище недоступно */ }
    rec.classList.remove('given'); rec.classList.add('none');
    $('recData').hidden = true; $('recActions').hidden = true; $('pdfMsg').hidden = true;
    $('recText').innerHTML = 'Согласие отозвано ' + esc(new Date().toLocaleString('ru-RU')) + '. Подсчёт посещений с этого устройства прекращён. '
      + 'Чтобы снова пользоваться BullConvert, откройте <a href="./">приложение</a> и дайте согласие.';
  };
})();
