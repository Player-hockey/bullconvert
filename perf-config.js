'use strict';

/* Нагрузка на процессор: пределы, которые читает приложение, и замеры, по которым они выбраны.
   Меняются пределы — здесь, а не в коде. Нет этого файла — код берёт осторожные 2 потока. */
const PERF_CONFIG = {
  // потоки вёрстки Excel → PDF: ядра минус reserveCores, но не меньше min и не больше max своего устройства
  xlsxPdfThreads: { min: 2, reserveCores: 1, maxDesktop: 4, maxPhone: 2, maxPhoneBigMemory: 3, bigMemoryGB: 6 },
  // потоки разбора PDF → Word и другие тексты; bigFileMB — с этого размера файл читается с диска кусками, а не целиком
  pdfReadThreads: { reserveCores: 1, maxDesktop: 4, maxPhone: 4, maxPhoneBigFile: 2, bigFileMB: 50 },

  measurements: {
    // PDF → DOCX (bc-v75): страница = текст + своё фото 2400×1600; ноутбук от батареи, по одному прогону. cpu — пик в % от 8 ядер
    pdfToWord: {
      date: '2026-12-25', device: 'Intel Core Ultra 7 258V, 8 ядер, 32 ГБ',
      threads100MB: [ // без сохранения фото: только выбор числа потоков
        { threads: 1, sec: 64.5, cpu: 19, tabGB: 0.44 },
        { threads: 2, sec: 24.9, cpu: 29, tabGB: 0.58 },
        { threads: 4, sec: 16.5, cpu: 52, tabGB: 0.88, best: true },
        { threads: 6, sec: 13.8, cpu: 79, tabGB: 1.36, note: 'быстрее, но память и нагрузка в полтора раза выше' },
      ],
      sizes: [
        { mb: 100, pages: 51, sec: 16.0, tabGB: 0.94 },
        { mb: 500, pages: 254, sec: 77.2, tabGB: 2.78 },
        { mb: 1000, pages: 507, sec: 152.3, tabGB: 4.77 },
      ],
      before100MB: { version: 'bc-v74', sec: [65.7, 51.6, 43.0, 64.5], note: 'фото уменьшались до 960×640' },
    },
    // PDF → PNG: рисование страницы 4 мс, сжатие 340 мс, поэтому сжимается несколько страниц сразу (пределы pdfReadThreads); картинки те же байт в байт
    pdfToPng: { date: '2026-12-27', device: 'Intel Core Ultra 7 258V, 8 ядер, 32 ГБ', file: 'PDF 60 страниц, 1700×2406', rows: [{ threads: 1, sec: 20.0 }, { threads: 4, sec: 6.0, best: true }] },
    // bc-v110: страницы до 256 цветов сжимает сам браузер (300 → 45 мс на страницу), точки на сканах читаются один раз вместо трёх
    pdfScans: { date: '2026-12-29', device: 'Intel Core Ultra 7 258V, 8 ядер, 32 ГБ', rows: [
      { job: 'PDF 41 стр. → PNG', before: 3.8, sec: 1.5 }, { job: 'скан 3 стр. → DOCX', before: 1.0, sec: 0.8 }, { job: 'скан 3 стр. → XLSX', before: 1.6, sec: 1.3 },
      { job: 'книга-скан 215 стр. → DOCX', before: 50.6, sec: 20.4, note: 'маска букв 35 млн точек уменьшается при чтении' },
    ] },
    // Edge привязан к N ядрам этого ПК, медиана 3 повторов; cpu — пик в % от этих N ядер, freeze — самое долгое замирание страницы
    threads: {
      date: '2026-12-23', device: 'Intel Core Ultra 7 258V, 8 ядер, 32 ГБ', file: 'tests/samples/hard/big.xlsx → PDF, 1180 страниц',
      rows: [
        { cores: 2, threads: 1, sec: 13.0, cpu: 72, freezeMs: 467, memMB: 838 },
        { cores: 2, threads: 2, sec: 9.7, cpu: 93, freezeMs: 445, memMB: 866, best: true },
        { cores: 2, threads: 3, sec: 9.9, cpu: 97, freezeMs: 433, memMB: 910 },
        { cores: 4, threads: 1, sec: 8.3, cpu: 32, freezeMs: 365, memMB: 805 },
        { cores: 4, threads: 2, sec: 11.0, cpu: 52, freezeMs: 366, memMB: 861, note: 'выброс: медленнее одного потока, не перепроверялся' },
        { cores: 4, threads: 3, sec: 4.6, cpu: 78, freezeMs: 336, memMB: 1019, best: true },
        { cores: 4, threads: 4, sec: 4.7, cpu: 93, freezeMs: 343, memMB: 933 },
        { cores: 4, threads: 5, sec: 4.5, cpu: 75, freezeMs: 406, memMB: 1042 },
        { cores: 8, threads: 1, sec: 8.7, cpu: 23, freezeMs: 538, memMB: 825 },
        { cores: 8, threads: 2, sec: 5.7, cpu: 36, freezeMs: 396, memMB: 877 },
        { cores: 8, threads: 3, sec: 4.4, cpu: 48, freezeMs: 342, memMB: 946 },
        { cores: 8, threads: 4, sec: 4.4, cpu: 60, freezeMs: 494, memMB: 913, best: true },
        { cores: 8, threads: 5, sec: 4.1, cpu: 76, freezeMs: 479, memMB: 1011 },
        { cores: 8, threads: 6, sec: 4.3, cpu: 87, freezeMs: 530, memMB: 1115 },
      ],
    },
    // Один прогон до ускорения (bc-v70). Слабые устройства — имитация: замедляется только поток страницы, фоновые потоки — нет.
    // cpu — пик в % от всех 8 ядер этого ПК; порядок значений: этот ПК, средний слабый ПК (×4), слабый телефон (×6)
    formats: {
      date: '2026-12-22',
      rows: [
        { job: 'PDF (сканы) → XLSX', sec: [5.6, 23.6, 21.1], cpu: [57, 47, 74] },
        { job: 'XLSX (1180 стр.) → PDF', sec: [9.4, 138.9, 107.5], cpu: [18, 19, 21] },
        { job: 'DOCX → PDF', sec: [1.6, 15.8, 14.1], cpu: [22, 18, 16] },
        { job: 'PPTX → PDF', sec: [6.2, 16.5, 25.6], cpu: [19, 27, 28] },
        { job: 'PNG 9000×7000 → WEBP', sec: [5.3, 8.7, 10.2], cpu: [20, 32, 33] },
      ],
      afterSpeedup: { job: 'XLSX (1180 стр.) → PDF', sec: [6.3, 37.6, 19.2], cpu: [57, 53, 38] },
    },
  },
};
