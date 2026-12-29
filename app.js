'use strict';

/* =====================================================================
   BullConvert — конвертер файлов.
   Почти всё работает прямо в браузере; часть форматов
   обрабатывает локальный сервер (serve.ps1).
   Библиотеки лежат в папке vendor/ (свои копии, без чужих серверов)
   и подгружаются только когда нужны.
   ===================================================================== */

// Все библиотеки — свои копии в vendor/ (скачивает tools/vendor.py)
const CDN = {
  xlsx:        'vendor/npm/xlsx@0.20.3/dist/xlsx.full.min.js',
  yaml:        'vendor/npm/js-yaml@4.1.0/dist/js-yaml.min.js',
  marked:      'vendor/npm/marked@12.0.2/marked.min.js',
  turndown:    'vendor/npm/turndown@7.1.3/dist/turndown.js',
  mammoth:     'vendor/npm/mammoth@1.8.0/mammoth.browser.min.js',
  pdfjs:       'vendor/npm/pdfjs-dist@6.5.438/legacy/build/pdf.min.mjs',
  pdfjsWorker: 'vendor/npm/pdfjs-dist@6.5.438/legacy/build/pdf.worker.min.mjs',
  // для старых браузеров, которые новую версию не понимают
  pdfjsOld:       'vendor/npm/pdfjs-dist@3.11.174/build/pdf.min.js',
  pdfjsOldWorker: 'vendor/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js',
  html2pdf:    'vendor/npm/html2pdf.js@0.10.1/dist/html2pdf.bundle.min.js',
  pdfmake:     'vendor/npm/pdfmake@0.2.10/build/pdfmake.bc11.min.js',
  pdfmakeFonts:'vendor/npm/pdfmake@0.2.10/build/vfs_fonts.js',
  htmlToPdfmake:'vendor/npm/html-to-pdfmake@2.5.13/browser.js',
  jspdf:       'vendor/npm/jspdf@2.5.1/dist/jspdf.umd.min.js',
  jszip:       'vendor/npm/jszip@3.10.1/dist/jszip.min.js',
  lame:        'vendor/npm/lamejs@1.2.1/lame.min.js',
  tesseract:   'vendor/npm/tesseract.js@7.0.0/dist/tesseract.min.js',
  heic2any:    'vendor/npm/heic2any@0.0.4/dist/heic2any.min.js',
  djvu:        'vendor/djvu/djvu.js',
  qrcode:      'vendor/npm/qrcode-generator@1.4.4/qrcode.js',
  // @cantoo/pdf-lib — совместимая версия pdf-lib с поддержкой паролей (AES-256)
  pdflib:      'vendor/npm/@cantoo/pdf-lib@2.9.2/dist/pdf-lib.min.js',
  fontkit:     'vendor/npm/@pdf-lib/fontkit@1.1.1/dist/fontkit.umd.min.js',
  pako:        'vendor/npm/pako@1.0.11/dist/pako.min.js',
  utif:        'vendor/npm/utif@3.1.0/UTIF.js',
  omggif:      'vendor/npm/omggif@1.0.10/omggif.js',
  // векторные картинки Windows (WMF/EMF): формулы и схемы в документах Word
  wmf:         'vendor/npm/rtf.js@3.0.9/dist/WMFJS.bundle.min.js',
  emf:         'vendor/npm/rtf.js@3.0.9/dist/EMFJS.bundle.min.js',
  charts:      'charts.js', // диаграммы из DOCX/XLSX/PPTX
};

/** Полный адрес файла из vendor/ (нужен для воркеров и модулей) */
const vendorUrl = (p) => new URL('vendor/' + p, location.href).href;
// карты кодировок и стандартные шрифты для pdf.js: китайские/японские PDF и PDF без встроенных шрифтов
const PDFJS_OPTS = () => ({ cMapUrl: vendorUrl('npm/pdfjs-dist@6.5.438/cmaps/'), cMapPacked: true,
  isEvalSupported: false, // шрифт из чужого PDF не должен выполняться как код (CVE-2024-4367)
  maxImageSize: IS_IOS ? 40e6 : 150e6, // картинка «на миллиарды точек» внутри PDF не распаковывается (вкладка упала бы)
  // предел холста известен (все картинки до maxImageSize помещаются) — иначе pdf.js проверяет его заново на каждом скане, ~0,1 с на страницу
  ...(IS_IOS ? {} : { canvasMaxAreaInBytes: 150e6 * 4 }),
  wasmUrl: vendorUrl('npm/pdfjs-dist@6.5.438/wasm/'), // быстрая расшифровка сканов (JPEG 2000, JBIG2)
  fontExtraProperties: true, // имя шрифта: по нему определяются гарнитура и «жирный»
  iccUrl: vendorUrl('npm/pdfjs-dist@6.5.438/iccs/'),
  standardFontDataUrl: vendorUrl('npm/pdfjs-dist@6.5.438/standard_fonts/') });
const PDFJS_WASM = ['openjpeg', 'jbig2', 'qcms_bg'].map((f) => `vendor/npm/pdfjs-dist@6.5.438/wasm/${f}.wasm`);

const libPromises = {};
// библиотеки, которые дополняют другую и должны загружаться строго после неё
const LIB_DEPS = { pdfmakeFonts: ['pdfmake'], htmlToPdfmake: ['pdfmake'], fontkit: ['pdflib'], emf: ['wmf'] };
function loadLib(name) {
  if (!libPromises[name]) {
    const deps = LIB_DEPS[name] || [];
    libPromises[name] = (deps.length ? Promise.all(deps.map(loadLib)) : Promise.resolve()).then(() => new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = CDN[name];
      s.onload = () => { if (name === 'jszip') guardJSZip(window.JSZip); resolve(); };
      s.onerror = () => {
        delete libPromises[name];
        s.remove();
        reject(new Error(`Не удалось загрузить библиотеку «${name}». Обновите страницу.`));
      };
      document.head.appendChild(s);
    }));
    libPromises[name].catch(() => { delete libPromises[name]; });
  }
  return libPromises[name];
}

/* ---------------------------- Форматы ---------------------------- */

const CAD_2D = ['cdw', 'frw'];
const CAD_SPEC = ['spw', 'kdw'];
const CAD_ACAD = ['dwg', 'dxf'];
const CAD_3D = ['m3d', 'a3d', 't3d'];
const VIDEO_EXT = ['mp4', 'webm', 'mov', 'mkv', 'm4v', 'ts', 'mts', 'm2ts', '3gp', '3g2', 'f4v'];
// фото с фотоаппаратов: внутри почти всегда есть полноразмерный JPEG, сделанный самой камерой
const RAW_EXT = ['cr2', 'nef', 'nrw', 'arw', 'srf', 'sr2', 'dng', 'orf', 'pef', 'erf', '3fr', 'mef', 'mos', 'kdc', 'dcr'];
// фото, которые читает ImageMagick (модуль ≈16 МБ скачивается при первом таком файле)
const MAGICK_IN = ['jp2', 'j2k', 'jpc', 'jpm', 'jxl', 'dds', 'exr', 'hdr', 'pcx', 'dcx', 'sgi', 'ras', 'sun', 'xbm', 'xpm', 'xcf', 'pict', 'pct',
  'cur', 'mng', 'jng', 'wbmp', 'fits', 'fts', 'dpx', 'cin', 'miff', 'pam', 'pfm', 'qoi', 'viff', 'otb', 'pcd', 'psb', 'ptif', 'mpo', 'dcm',
  'cut', 'rla', 'sfw', 'tim', 'wpg', 'pes',
  // RAW, которые разбирает только ImageMagick (LibRaw)
  'cr3', 'crw', 'raf', 'rw2', 'mrw', 'x3f', 'srw', 'iiq', 'rwl', 'k25'];
// во что сохраняет ImageMagick
const MAGICK_OUT = ['avif', 'jxl', 'jp2', 'psd', 'eps', 'tga', 'dds', 'exr', 'hdr', 'pcx', 'sgi', 'ras', 'xbm', 'xpm', 'cur', 'qoi', 'wbmp', 'fits', 'dpx', 'pict', 'pam', 'ppm'];
// старый звук без сжатия (Apple AIFF, Sun AU) — браузеры его не читают, разбираем сами
const PCM_EXT = ['aiff', 'aif', 'aifc', 'au', 'snd', 'amr', 'awb']; // звук, который разбираем сами (AMR — через opencore-amr)
// текстовые файлы (код, журналы, настройки) — как обычный текст
const CODE_TEXT = ['log', 'ini', 'cfg', 'conf', 'nfo', 'css', 'js', 'mjs', 'py', 'java', 'c', 'h', 'cpp', 'hpp', 'cs', 'php', 'go', 'rs', 'kt', 'swift', 'rb', 'lua', 'pl', 'sh', 'bat', 'cmd', 'ps1', 'tex', 'vb', 'asm'];
const ARCHIVES = ['zip', 'rar', '7z', 'tar', 'gz', 'tgz', 'bz2', 'xz', 'tbz2', 'tbz', 'txz', 'iso', 'cab', 'cpio', 'lzh', 'lha', 'xar', 'lzma', 'ar'];
// их распаковывает libarchive в браузере (у владельца при ошибке — ещё и сервер)
// перепаковка: цель → [формат libarchive, сжатие, расширение файла]
// (ZIP, TAR, TAR.GZ собираем сами: запись без внешнего сжатия в libarchive.js 2.0.2 даёт пустой файл, поэтому 7Z не пишем)
const REPACK = { zip: [null, null, 'zip'], tar: [null, null, 'tar'], tgz: [null, 'gzip', 'tar.gz'], tbz2: ['raw', 'bzip2', 'tar.bz2'], txz: ['raw', 'xz', 'tar.xz'] };
const LIBARCHIVE_EXT = ARCHIVES.filter((e) => !['zip', 'tar', 'gz', 'tgz'].includes(e));

const CATEGORIES = {
  image:   { label: 'Фото',    in: ['png', 'jpg', 'jpeg', 'webp', 'bmp', 'gif', 'ico', 'svg', 'avif', 'heic', 'heif', 'tif', 'tiff', 'psd', 'tga', 'jfif', 'jpe', 'jfi', 'pjpeg', 'emf', 'wmf', 'ppm', 'pgm', 'pbm', 'pnm', ...RAW_EXT, ...MAGICK_IN] },
  data:    { label: 'Данные',  in: ['csv', 'tsv', 'json', 'xlsx', 'xls', 'ods', 'xlsm', 'xlsb', 'numbers', 'fods', 'dbf', 'et', 'xltx', 'xltm', 'slk', 'sylk', 'dif', 'wk1', 'wk3', 'wks', 'qpw', 'xml', 'yaml', 'yml', 'vcf', 'ics', 'ndjson', 'jsonl'] },
  doc:     { label: 'Док',     in: ['txt', 'md', 'markdown', 'html', 'htm', 'docx', 'docm', 'dotx', 'dotm', 'doc', 'dot', 'rtf', 'odt', 'pptx', 'pptm', 'ppsx', 'ppsm', 'potx', 'potm', 'ppt', 'pps', 'pot', 'pdf', 'djvu', 'djv', 'epub', 'fb2', 'mobi', 'azw', 'azw3', 'prc', 'odp', 'srt', 'vtt', 'ass', 'ssa', 'eml', 'cbz', 'ai', 'xps', 'oxps', ...CODE_TEXT] },
  media:   { label: 'Медиа',   in: ['mp3', 'wav', 'ogg', 'oga', 'opus', 'm4a', 'aac', 'flac', ...PCM_EXT, ...VIDEO_EXT] },
  cad:     { label: 'CAD',     in: [...CAD_2D, ...CAD_SPEC, ...CAD_ACAD, ...CAD_3D] },
  archive: { label: 'Архив',   in: ARCHIVES },
  font:    { label: 'Шрифт',   in: ['ttf', 'otf', 'woff', 'woff2', 'eot'] },
};

const SAME = { jpeg: 'jpg', yml: 'yaml', htm: 'html', markdown: 'md', oga: 'ogg', djv: 'djvu', heif: 'heic', azw: 'mobi', azw3: 'mobi', prc: 'mobi', tif: 'tiff', dot: 'doc', pps: 'ppt', ppsx: 'pptx', jsonl: 'ndjson', ssa: 'ass', vcard: 'vcf',
  jfif: 'jpg', jpe: 'jpg', jfi: 'jpg', pjpeg: 'jpg', pnm: 'ppm', pgm: 'ppm', pbm: 'ppm', pct: 'pict', fts: 'fits', sun: 'ras', aif: 'aiff', aifc: 'aiff', snd: 'au', sylk: 'slk',
  docm: 'docx', dotx: 'docx', dotm: 'docx', pptm: 'pptx', ppsm: 'pptx', potx: 'pptx', potm: 'pptx', pot: 'ppt', ai: 'pdf', oxps: 'xps',
  ...Object.fromEntries(CODE_TEXT.map((e) => [e, 'txt'])) };
const canon = (e) => SAME[e] || e;

// Запись MP4 умеют Chrome/Edge (новые версии) и Safari; иначе предлагаем WEBM
const MP4_TYPES = ['video/mp4;codecs=avc1.42E01E,mp4a.40.2', 'video/mp4;codecs=avc1', 'video/mp4'];
const WEBM_TYPES = ['video/webm;codecs=vp9,opus', 'video/webm;codecs=vp8,opus', 'video/webm'];
const recordable = (types) => (window.MediaRecorder && types.find((m) => MediaRecorder.isTypeSupported(m))) || null;
// Быстрая перекодировка (Mediabunny на WebCodecs): видео — в разы быстрее записи в реальном времени
const FAST_MEDIA = typeof VideoDecoder !== 'undefined' && typeof AudioEncoder !== 'undefined';
// запись видео с проигрывателя (запасной путь без WebCodecs); в Safari её нет
const CAN_CAPTURE = typeof HTMLMediaElement !== 'undefined' && ('captureStream' in HTMLMediaElement.prototype || 'mozCaptureStream' in HTMLMediaElement.prototype);
// умеет ли браузер сохранять WEBP (старый Safari — нет)
const CAN_WEBP = (() => { try { const c = document.createElement('canvas'); c.width = c.height = 1; return c.toDataURL('image/webp').startsWith('data:image/webp'); } catch { return false; } })();
// какие форматы звука умеет записывать этот браузер (проверка без загрузки библиотеки)
const AUDIO_ENC = new Set();
if (FAST_MEDIA) {
  for (const [t, codec] of [['m4a', 'mp4a.40.2'], ['ogg', 'opus'], ['flac', 'flac']]) {
    AudioEncoder.isConfigSupported({ codec, sampleRate: 48000, numberOfChannels: 2, ...(t === 'flac' ? {} : { bitrate: 128000 }) })
      .then((r) => { if (r.supported) AUDIO_ENC.add(t); }).catch(() => {});
  }
}
// AAC и рингтон iPhone (M4R) — тем же кодировщиком, что M4A; OPUS — тем же, что OGG
const audioTargets = () => AUDIO_OUT.filter((t) => AUDIO_ENC.has({ aac: 'm4a', m4r: 'm4a', opus: 'ogg' }[t] || t));
const AUDIO_OUT = ['m4a', 'aac', 'm4r', 'ogg', 'opus', 'flac'];

function targetsFor(cat, ext) {
  const not = (list) => list.filter((t) => t !== canon(ext));
  switch (cat) {
    // txt/docx у фото — распознавание текста со снимка
    // анимированный GIF — ещё и в видео
    case 'image': return not(['png', 'jpg', ...(CAN_WEBP || typeof Worker !== 'undefined' ? ['webp'] : []), 'pdf', 'spdf', 'gif', ...(ext === 'gif' && FAST_MEDIA ? ['mp4', 'webm'] : []), 'tiff', 'bmp', 'ico', ...(ext === 'svg' ? [] : ['svg']), 'pptx', 'txt', 'docx', 'xlsx', ...MAGICK_OUT]);
    case 'data':
      // контакты и календарь — в таблицы и документы, а таблицы — обратно в контакты/календарь
      if (canon(ext) === 'vcf' || ext === 'ics') return ['csv', 'xlsx', 'pdf', 'docx', 'json', 'html', 'md', 'ods'];
      return not(['pdf', 'xlsx', 'ods', 'xls', 'xlsb', 'fods', 'dbf', 'slk', 'dif', 'docx', 'png', 'jpg', 'csv', 'tsv', 'json', 'ndjson', 'yaml', 'xml', 'html', 'md', 'sql', 'vcf', 'ics']);
    case 'font': return not(['ttf', 'woff', 'woff2', 'eot', 'svg', 'pdf', 'png']);
    // архив распаковывается сразу; строка остаётся — его можно перепаковать в другой формат
    case 'archive': return Object.keys(REPACK).filter((t) => t !== ({ tgz: 'tgz', tbz: 'tbz2', tbz2: 'tbz2', txz: 'txz' }[ext] || ext));
    case 'doc':
      if (canon(ext) === 'xps') return ['pdf', 'png', 'jpg', 'tiff'];
      if (ext === 'ai') return ['pdf', 'png', 'jpg', 'spdf', 'docx', 'pptx', 'tiff', 'txt', 'html'];
      if (canon(ext) === 'pdf') return ['docx', 'gost', 'spdf', 'xlsx', 'pptx', 'odt', 'rtf', 'txt', 'md', 'html', 'epub', 'fb2', 'png', 'jpg', 'tiff', 'cbz'];
      // субтитры: друг в друга и в документ (расшифровка с временем)
      if (ext === 'srt' || ext === 'vtt') return [ext === 'srt' ? 'vtt' : 'srt', 'ass', 'sbv', 'lrc', 'txt', 'docx', 'pdf', 'html', 'odt'];
      if (canon(ext) === 'ass') return ['srt', 'vtt', 'sbv', 'lrc', 'txt', 'docx', 'pdf', 'html', 'odt'];
      if (ext === 'eml') return ['pdf', 'docx', 'html', 'txt', 'md', 'odt', 'rtf', 'attach'];
      // комикс: ZIP с картинками страниц
      if (ext === 'cbz') return ['pdf'];
      if (ext === 'odp') return ['pdf', 'pptx', 'png', 'jpg', 'docx', 'txt', 'md', 'html', 'odt'];
      if (canon(ext) === 'djvu') return ['pdf', 'spdf', 'pptx', 'png', 'jpg', 'tiff', 'cbz', 'docx', 'txt', 'md', 'html', 'epub', 'fb2'];
      // слайды рисуются в браузере; на компьютере владельца с Office — ещё и точно через PowerPoint/Word
      if (canon(ext) === 'pptx') return ['pdf', 'jpg', 'png', 'docx', 'txt', 'md', 'html'];
      if (canon(ext) === 'ppt') return ['pdf', ...(pcFeatures && officeAvailable ? ['pptx', 'jpg'] : []), 'docx', 'txt', 'md', 'html'];
      if (canon(ext) === 'doc') return ['pdf', 'docx', 'gost', 'rtf', 'odt', 'txt', 'html', 'md', 'epub', 'fb2', 'xlsx'];
      // «DOCX по ГОСТ» — для документов, которые сдают как отчёт (не для книг)
      // таблицы из документа — в Excel
      return not(['pdf', 'docx', ...(['epub', 'fb2', 'mobi'].includes(canon(ext)) ? [] : ['gost']), 'odt', 'rtf', 'png', 'jpg', 'epub', 'fb2', 'html', 'md', 'txt', ...(['docx', 'odt', 'rtf', 'html', 'md'].includes(canon(ext)) ? ['xlsx'] : [])]);
    case 'media':
      if (VIDEO_EXT.includes(ext)) return not([...(FAST_MEDIA || (CAN_CAPTURE && recordable(MP4_TYPES)) ? ['mp4'] : []), ...(FAST_MEDIA || CAN_CAPTURE ? ['webm'] : []), ...(FAST_MEDIA ? ['mkv', 'mov'] : []), 'gif', 'mp3', 'wav', ...audioTargets(), 'frames', 'framespng']);
      if (PCM_EXT.includes(ext)) return not(['mp3', 'wav', 'aiff']);
      return not(['mp3', 'wav', 'aiff', ...audioTargets(), ...(FAST_MEDIA && AUDIO_ENC.has('m4a') ? ['mp4'] : [])]); // MP4 — звук с картинкой (для YouTube)
    case 'cad':
      // КОМПАС сохраняет PDF, а Word и остальное BullConvert делает из него в браузере
      if (CAD_2D.includes(ext)) return ['pdf', 'docx', 'dwg', 'dxf', 'png', 'jpg', 'odt', 'rtf', 'html'];
      if (CAD_SPEC.includes(ext)) return ['pdf', 'docx', ...(ext === 'spw' ? ['xlsx'] : []), 'rtf', 'odt', 'txt', 'html', 'md', 'png', 'jpg'];
      if (ext === 'dwg') return ['pdf', 'dxf', 'cdw', 'png', 'jpg'];
      if (ext === 'dxf') return pcFeatures ? ['pdf', 'dwg', 'cdw', 'png', 'jpg', 'svg'] : ['pdf', 'svg', 'png', 'jpg'];
      if (CAD_3D.includes(ext)) return ['step', 'stl', 'igs', 'png', 'jpg', 'pdf'];
      return [];
    default: return [];
  }
}

// Понятные названия особых вариантов в списке форматов
const TARGET_LABELS = {
  frames: 'Кадры JPG (ZIP)',
  framespng: 'Кадры PNG без потерь (ZIP)',
  tgz: 'TAR.GZ', tbz2: 'TAR.BZ2', txz: 'TAR.XZ',
  spdf: 'PDF с поиском (распознать текст)',
  gost: 'DOCX по ГОСТ (поля, шрифт 14, интервал 1,5)',
  attach: 'Вложения письма (ZIP)',
};
const targetLabel = (t) => TARGET_LABELS[t] || t.toUpperCase();

const MIME = {
  png: 'image/png', jpg: 'image/jpeg', webp: 'image/webp', bmp: 'image/bmp', ico: 'image/x-icon',
  gif: 'image/gif', tiff: 'image/tiff', mp4: 'video/mp4', cbz: 'application/vnd.comicbook+zip', aiff: 'audio/aiff',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  slk: 'application/vnd.ms-excel', dif: 'text/plain', svg: 'image/svg+xml',
  woff2: 'font/woff2', eot: 'application/vnd.ms-fontobject', ttf: 'font/ttf', otf: 'font/otf',
  avif: 'image/avif', jxl: 'image/jxl', jp2: 'image/jp2', psd: 'image/vnd.adobe.photoshop', eps: 'application/postscript', tga: 'image/x-tga', dds: 'image/vnd-ms.dds', exr: 'image/x-exr', ppm: 'image/x-portable-pixmap', cur: 'image/x-icon',
  xlsb: 'application/vnd.ms-excel.sheet.binary.macroEnabled.12', fods: 'application/vnd.oasis.opendocument.spreadsheet', dbf: 'application/dbase',
  csv: 'text/csv;charset=utf-8', tsv: 'text/tab-separated-values;charset=utf-8',
  json: 'application/json;charset=utf-8', yaml: 'text/yaml;charset=utf-8', xml: 'application/xml;charset=utf-8',
  html: 'text/html;charset=utf-8', md: 'text/markdown;charset=utf-8', txt: 'text/plain;charset=utf-8',
  pdf: 'application/pdf', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  epub: 'application/epub+zip', fb2: 'application/x-fictionbook+xml', zip: 'application/zip',
  mp3: 'audio/mpeg', wav: 'audio/wav', webm: 'video/webm',
  mkv: 'video/x-matroska', mov: 'video/quicktime', m4a: 'audio/mp4', m4r: 'audio/mp4', aac: 'audio/aac', ogg: 'audio/ogg', opus: 'audio/ogg', flac: 'audio/flac',
  dwg: 'image/vnd.dwg', dxf: 'image/vnd.dxf', cdw: 'application/octet-stream',
  step: 'model/step', stl: 'model/stl', igs: 'model/iges',
  odt: 'application/vnd.oasis.opendocument.text', rtf: 'application/rtf',
  ods: 'application/vnd.oasis.opendocument.spreadsheet', xls: 'application/vnd.ms-excel',
  srt: 'application/x-subrip;charset=utf-8', vtt: 'text/vtt;charset=utf-8',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  sql: 'application/sql;charset=utf-8', ndjson: 'application/x-ndjson;charset=utf-8',
  vcf: 'text/vcard;charset=utf-8', ics: 'text/calendar;charset=utf-8',
  woff: 'font/woff',
};

const extOf = (name) => (name.includes('.') ? name.split('.').pop().toLowerCase() : '');
const baseOf = (name) => (name.includes('.') ? name.slice(0, name.lastIndexOf('.')) : name);
// Чертежи КОМПАС/DWG и архивы RAR/7Z обрабатывает только сервер на компьютере владельца.
// Пока BullConvert открыт не на нём (публичный сайт, телефон, другой компьютер),
// эти форматы считаются неподдерживаемыми и нигде не упоминаются.
let pcFeatures = false;
// ?guest=1 — владелец смотрит сайт глазами посетителя
const GUEST_VIEW = new URLSearchParams(location.search).has('guest');
/** Открытые конвертации (site-config.js) для чужого устройства; null — открыто всё */
const guestLimit = () => ((pcFeatures || TEST_MODE) && !GUEST_VIEW ? null : (typeof SITE_CONFIG !== 'undefined' && SITE_CONFIG.guestConversions) || null);
/** Что предлагать человеку: в списке файлов и в «Из чего — во что». Инструменты берут targetsFor — они работают полностью */
function openTargets(cat, ext) {
  const all = targetsFor(cat, ext), open = guestLimit();
  return open ? (open[canon(ext)] || []).filter((t) => all.includes(t)) : all;
}
const zipLike = (ext) => ['zip', 'tar', 'gz', 'tgz'].includes(ext);
/** Архив посетителя: распаковка обычных ZIP/TAR открыта, остальные — после проверки */
const archiveOpen = (ext) => !guestLimit() || zipLike(ext);
function limitItem(item) {
  if (!item.cat) return;
  item.targets = openTargets(item.cat, item.ext);
  const last = rememberedTarget(item.ext);
  item.target = [item.target, last].find((t) => t && item.targets.includes(t)) || item.targets[0] || null;
}
let officeAvailable = false; // на компьютере владельца установлен Microsoft Office
// Режим автоматических проверок (tests/tests.html): только на этом компьютере; Office и статистика отключены,
// чтобы проверялось то же, что работает у посетителей публичного сайта
const TEST_MODE = ['localhost', '127.0.0.1', 'bullconvert.localhost'].includes(location.hostname) && new URLSearchParams(location.search).has('test');
const catOf = (ext) => {
  const c = Object.keys(CATEGORIES).find((k) => CATEGORIES[k].in.includes(ext)) || null;
  // DXF рисуется прямо в браузере — доступен везде; остальные чертежи — только с КОМПАС на компьютере владельца
  if (!pcFeatures && c === 'cad' && ext !== 'dxf') return null;
  return c;
};

function formatSize(n) {
  if (n < 1024) return n + ' Б';
  if (n < 1024 ** 2) return (n / 1024).toFixed(1) + ' КБ';
  if (n < 1024 ** 3) return (n / 1024 ** 2).toFixed(1) + ' МБ';
  return (n / 1024 ** 3).toFixed(2) + ' ГБ';
}

const escapeHtml = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const escapeXml = (s) => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const tick = () => new Promise((r) => setTimeout(r, 0));
/** Время на вёрстку PDF: растёт с объёмом (минута + 20 с на каждый МБ, до 30 минут),
 *  чтобы большие документы успевали собраться, а зависание всё равно ловилось. */
const layoutTimeout = (bytes) => Math.round(Math.min(30 * 60e3, 60e3 + (bytes / 1048576) * 20e3));
// Предел размера холста: Safari/iPhone — 16,7 млн точек, остальные браузеры — больше
const IS_IOS = /iPhone|iPad|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
// Android и другие телефоны: памяти мало — холст 120 Мп (~480 МБ) уронил бы вкладку
const IS_PHONE = !IS_IOS && /Android|Mobile/i.test(navigator.userAgent);
const MAX_CANVAS_AREA = IS_IOS ? 16_000_000 : IS_PHONE ? ((navigator.deviceMemory || 4) <= 4 ? 16_000_000 : 32_000_000) : 120_000_000, MAX_CANVAS_SIDE = IS_IOS ? 4096 * 4 : 32_000;
/** Масштаб, при котором холст w×h (при scale=1) помещается в пределы браузера */
const canvasFit = (w, h, scale) => Math.min(scale, Math.sqrt(MAX_CANVAS_AREA / (w * h)), MAX_CANVAS_SIDE / w, MAX_CANVAS_SIDE / h);

function bytesToBase64(u8) {
  let s = '';
  for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000));
  return btoa(s);
}

/**
 * Русский текст не в UTF-8: Windows-1251, DOS (866) или KOI8-R. В верной кодировке частые буквы — частые в русском языке,
 * нет значков внутри слов и заглавных после строчных. Другую кодировку берём, только если она явно лучше Windows-1251.
 */
function guessCyrillic(u8) {
  const FREQ = 'оеаинтсрвлкмдпуяыьгзбчйхжшюцщэфъё', part = u8.subarray(0, 65536); // буквы по убыванию частоты
  let high = 0;
  const score = (enc) => {
    let sum = 0, prev = '', same = 0;
    high = 0;
    for (const c of new TextDecoder(enc).decode(part)) {
      same = c === prev ? same + 1 : 0;
      const box = c >= '\u2500' && c <= '\u259f';
      if (c > '\x7f' && !(box && same > 2)) { // длинные линии в таблицах DOS не считаем
        high++;
        const i = FREQ.indexOf(c.toLowerCase());
        sum -= i >= 0 ? 1 + i * 0.12 : box ? 4 : /[іїєґ№«»—–„“”…§°²³\u00a0]/i.test(c) ? 3 : 6;
        if (i >= 0 && c !== c.toLowerCase() && /[а-яё]/.test(prev)) sum -= 4;
      }
      prev = c;
    }
    return sum;
  };
  let best = 'windows-1251', top = score(best), lead = Math.max(5, high * 0.2);
  for (const enc of ['ibm866', 'koi8-r']) { const s = score(enc); if (high && s > top + lead) { best = enc; top = s; lead = 0; } }
  return best;
}

/** Текст в любой кодировке: BOM, объявленная кодировка, UTF-8, иначе старые русские кодировки. */
function decodeText(input) {
  const u8 = input instanceof Uint8Array ? input : new Uint8Array(input);
  if (u8[0] === 0xEF && u8[1] === 0xBB && u8[2] === 0xBF) return new TextDecoder('utf-8').decode(u8.subarray(3));
  if (u8[0] === 0xFF && u8[1] === 0xFE) return new TextDecoder('utf-16le').decode(u8.subarray(2));
  if (u8[0] === 0xFE && u8[1] === 0xFF) return new TextDecoder('utf-16be').decode(u8.subarray(2));
  const head = new TextDecoder('windows-1252').decode(u8.subarray(0, 1024));
  const m = head.match(/encoding=["']([\w-]+)["']|<meta[^>]+charset=["']?([\w-]+)/i);
  if (m) {
    const enc = (m[1] || m[2]).toLowerCase();
    if (enc !== 'utf-8' && enc !== 'utf8') { try { return new TextDecoder(enc).decode(u8); } catch { /* неизвестная кодировка */ } }
  }
  try { return new TextDecoder('utf-8', { fatal: true }).decode(u8); }
  catch {
    // UTF-8 с редкими битыми знаками (обрезанный файл) остаётся UTF-8
    const t = new TextDecoder('utf-8').decode(u8), bad = (t.match(/\ufffd/g) || []).length;
    if (bad * 50 < (t.match(/[а-яё]/gi) || []).length) return t;
    return new TextDecoder(guessCyrillic(u8)).decode(u8);
  }
}
const readText = async (file) => decodeText(new Uint8Array(await file.arrayBuffer()));

// разделитель в CSV: запоминается в браузере
(() => {
  const sel = document.getElementById('csvSep');
  if (!sel) return;
  try { if (localStorage.getItem('bcCsvSep') === ';') sel.value = ';'; } catch { /* приватный режим */ }
  sel.onchange = () => { try { localStorage.setItem('bcCsvSep', sel.value); } catch { /* приватный режим */ } };
})();

// «Точно как в Word» (только на компьютере владельца): запоминается в браузере
(() => {
  const box = document.getElementById('exactOffice');
  if (!box) return;
  try { box.checked = localStorage.getItem('bcExactOffice') === '1'; } catch { /* приватный режим */ }
  box.onchange = () => {
    try { localStorage.setItem('bcExactOffice', box.checked ? '1' : '0'); } catch { /* приватный режим */ }
    if (typeof items !== 'undefined') items.forEach((i) => { if (i.status === 'idle') prefetchFor(i); });
  };
})();

function getOptions() {
  const mw = parseInt(document.getElementById('maxWidth').value, 10);
  const kb = parseInt(document.getElementById('maxKB').value, 10);
  return {
    quality: parseInt(document.getElementById('quality').value, 10) / 100,
    maxWidth: mw > 0 ? mw : null,
    maxKB: kb > 0 ? kb : null,
    bitrate: parseInt(document.getElementById('bitrate').value, 10),
    csvSep: document.getElementById('csvSep') ? document.getElementById('csvSep').value : ',',
  };
}

/**
 * Сохранить холст не больше maxKB: подбор качества JPEG/WEBP двоичным поиском,
 * а если не хватает — постепенное уменьшение размеров (для PNG — только уменьшение).
 */
async function canvasToBlobMax(canvas, type, quality, maxKB) {
  if (!maxKB) return canvasToBlob(canvas, type, quality);
  const max = maxKB * 1024;
  let c = canvas;
  for (let step = 0; step < 12; step++) {
    // во сколько раз уменьшить снимок, если не влезает: сразу по отношению размеров, а не по 0,8 за шаг
    let k = 0.8;
    if (type === 'image/png') {
      const b = await canvasToBlob(c, type);
      if (b.size <= max) return b;
      k = Math.min(0.9, Math.sqrt(max / b.size) * 0.95);
    } else {
      let lo = 0.3, hi = Math.min(1, quality || 0.92), best = null;
      const top = await canvasToBlob(c, type, hi);
      if (top.size <= max) return top;
      const low = await canvasToBlob(c, type, lo);
      if (low.size <= max) {
        best = low;
        for (let i = 0; i < 5; i++) {
          const q = (lo + hi) / 2;
          const b = await canvasToBlob(c, type, q);
          if (b.size <= max) { best = b; lo = q; } else hi = q;
        }
        return best;
      }
      k = Math.min(0.9, Math.sqrt(max / low.size) * 0.95);
    }
    if (c.width < 64 || c.height < 64) break;
    const s = document.createElement('canvas');
    s.width = Math.max(1, Math.round(c.width * k)); s.height = Math.max(1, Math.round(c.height * k));
    const ctx = s.getContext('2d');
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(c, 0, 0, s.width, s.height);
    c = s;
  }
  return canvasToBlob(c, type, 0.3);
}

/* ================== Определение формата по содержимому ================== */

async function sniffZip(file) {
  await loadLib('jszip');
  let zip;
  try { zip = await JSZip.loadAsync(file); } catch { return null; }
  const has = (n) => zip.file(n) !== null;
  if (has('FileInfo') && has('Contents')) {
    // файл КОМПАС-3D (v17+): внутри записан тип документа
    const t = new TextDecoder('utf-16be').decode(await zip.file('FileInfo').async('uint8array'));
    // FileType — код типа документа КОМПАС; FileTypeName бывает служебным (например, Kompas.tdem_slave)
    const byCode = { 1: 'cdw', 2: 'frw', 3: 'spw', 4: 'm3d', 5: 'a3d', 6: 'kdw', 7: 't3d' };
    const code = t.match(/^FileType=(\d+)/m);
    if (code && byCode[code[1]]) return byCode[code[1]];
    const m = t.match(/FileTypeName=Kompas\.(\w+)/i);
    return m && catOf(m[1].toLowerCase()) === 'cad' ? m[1].toLowerCase() : 'cdw';
  }
  if (has('word/document.xml')) return 'docx';
  if (has('xl/workbook.xml')) return 'xlsx';
  if (has('ppt/presentation.xml')) return 'pptx';
  if (has('mimetype')) {
    const mt = (await zip.file('mimetype').async('string')).trim();
    if (mt === 'application/epub+zip') return 'epub';
    if (mt === 'application/vnd.oasis.opendocument.spreadsheet') return 'ods';
    if (mt === 'application/vnd.oasis.opendocument.text') return 'odt';
  }
  return 'zip';
}

async function sniff(file) {
  const h = new Uint8Array(await file.slice(0, 4096).arrayBuffer());
  const s = (o, n) => String.fromCharCode(...h.subarray(o, o + n));
  if (h[0] === 0x89 && s(1, 3) === 'PNG') return 'png';
  if (h[0] === 0xFF && h[1] === 0xD8 && h[2] === 0xFF) return 'jpg';
  if (s(0, 4) === 'GIF8') return 'gif';
  if (s(0, 4) === 'RIFF' && s(8, 4) === 'WEBP') return 'webp';
  if (s(0, 4) === 'RIFF' && s(8, 4) === 'WAVE') return 'wav';
  if (s(0, 4) === '%PDF') return 'pdf';
  if (s(0, 8) === 'AT&TFORM') return 'djvu';
  if (s(0, 4) === 'Rar!') return 'rar';
  if (h[0] === 0x37 && h[1] === 0x7A && h[2] === 0xBC && h[3] === 0xAF) return '7z';
  if (h[0] === 0x1F && h[1] === 0x8B) return 'gz';
  if (s(0, 9) === '#!AMR-WB\n') return 'awb';
  if (s(0, 6) === '#!AMR\n') return 'amr';
  if (s(0, 3) === 'BZh') return 'bz2';
  if (h[0] === 0xFD && s(1, 5) === '7zXZ\u0000') return 'xz';
  if (s(0, 4) === 'MSCF') return 'cab';
  if (s(257, 5) === 'ustar') return 'tar';
  if (s(0, 4) === 'AC10') return 'dwg';           // AutoCAD (в т.ч. его резервные копии .bak)
  if (s(60, 8) === 'BOOKMOBI') return 'mobi';
  if (s(0, 4) === 'OggS') return 'ogg';
  if (s(0, 4) === 'fLaC') return 'flac';
  if (s(0, 3) === 'ID3') return 'mp3';
  if (s(4, 4) === 'ftyp') {
    const brand = s(8, 4);
    if (/heic|heix|hevc|mif1|msf1/.test(brand)) return 'heic';
    if (/M4A/.test(brand)) return 'm4a';
    if (/qt/.test(brand)) return 'mov';
    return 'mp4';
  }
  if (h[0] === 0x1A && h[1] === 0x45 && h[2] === 0xDF && h[3] === 0xA3) return 'webm';
  if (s(0, 4) === 'II*\u0000' || s(0, 4) === 'MM\u0000*') return 'tiff';
  if (s(0, 5) === '{\\rtf') return 'rtf';
  if (s(0, 2) === 'BM') return 'bmp';
  if (s(0, 2) === 'PK') return sniffZip(file);
  const text = decodeText(h);
  if (/<FictionBook/i.test(text)) return 'fb2';
  if (/<svg[\s>]/i.test(text) && !/<html/i.test(text)) return 'svg';
  if (/<!doctype html|<html[\s>]/i.test(text)) return 'html';
  if (/^\s*<\?xml/.test(text)) return 'xml';
  if (/^\s*[[{]/.test(text)) { try { JSON.parse(await readText(file)); return 'json'; } catch { /* не JSON */ } }
  if (h[0] === 0xFF && (h[1] & 0xE0) === 0xE0) return 'mp3';
  if (!/[\u0000-\u0008\u000E-\u001A]/.test(text)) return 'txt';
  return null;
}

/* ========================== ИЗОБРАЖЕНИЯ ========================== */

/* ---------- ImageMagick (WebAssembly): редкие форматы фото ---------- */
let magickPromise = null;
const magick = () => (magickPromise ||= (async () => {
  const M = await import(vendorUrl('npm/@imagemagick/magick-wasm@0.0.47/dist/index.js'));
  const wasm = await fetch(vendorUrl('npm/@imagemagick/magick-wasm@0.0.47/dist/x86/magick.wasm'));
  if (!wasm.ok) throw new Error('wasm');
  await M.initializeImageMagick(new Uint8Array(await wasm.arrayBuffer()));
  // пределы, чтобы вредный заголовок (60000×60000) не исчерпал память модуля
  M.ResourceLimits.width = 30000n; M.ResourceLimits.height = 30000n; M.ResourceLimits.area = 200000000n;
  return M;
})().catch((e) => { magickPromise = null; throw new Error('Не удалось загрузить модуль для этого формата фото. Обновите страницу.', { cause: e }); }));
const MAGICK_NAME = { pct: 'PICT', fts: 'FITS', sun: 'SUN', jpm: 'JPM', cr3: 'CR3' };

/** Файл редкого формата → PNG (первый кадр или страница) */
async function magickToPng(file, ext) {
  const M = await magick();
  const bytes = new Uint8Array(await file.arrayBuffer());
  let out = null;
  try {
    M.ImageMagick.read(bytes, MAGICK_NAME[ext] || ext.toUpperCase(), (img) => { img.write(M.MagickFormat.Png, (d) => { out = d.slice(); }); });
  } catch (e) { throw new Error(`Не удалось прочитать файл ${ext.toUpperCase()} (повреждён или это вариант формата, который не поддерживается).`, { cause: e }); }
  return new Blob([out], { type: 'image/png' });
}

/** Готовая картинка (холст) → редкий формат через ImageMagick */
async function magickWrite(canvas, target, opts) {
  const M = await magick();
  if (target === 'cur' && Math.max(canvas.width, canvas.height) > 256) { // курсор Windows — не больше 256 точек
    const k = 256 / Math.max(canvas.width, canvas.height), c = document.createElement('canvas');
    c.width = Math.max(1, Math.round(canvas.width * k)); c.height = Math.max(1, Math.round(canvas.height * k));
    const g = c.getContext('2d'); g.imageSmoothingQuality = 'high'; g.drawImage(canvas, 0, 0, c.width, c.height);
    canvas = c;
  }
  const png = new Uint8Array(await (await canvasToBlob(canvas, 'image/png')).arrayBuffer());
  let out = null;
  try {
    M.ImageMagick.read(png, M.MagickFormat.Png, (img) => {
      if (['avif', 'jxl', 'jp2'].includes(target)) img.quality = Math.round(Math.min(1, opts.quality || 0.9) * 100);
      img.write(target.toUpperCase(), (d) => { out = d.slice(); });
    });
  } catch (e) { throw new Error(`Не удалось сохранить в ${target.toUpperCase()} (картинка слишком большая или формат не принимает её).`, { cause: e }); }
  return new Blob([out], { type: MIME[target] || 'application/octet-stream' });
}

/** RAW с фотоаппарата: самый большой JPEG внутри (его делает сама камера), с учётом поворота снимка */
async function rawPreview(file) {
  await loadLib('utif');
  const buf = await file.arrayBuffer(), u8 = new Uint8Array(buf);
  let ifds;
  try { ifds = UTIF.decode(buf, { parseMN: false, debug: false }); } catch { throw new Error('Не удалось прочитать RAW-файл.'); }
  const all = [], walk = (list) => { for (const d of list || []) { all.push(d); walk(d.subIFD); if (d.exifIFD) walk([d.exifIFD]); } };
  walk(ifds);
  let best = null;
  // только обычный JPEG (SOF0–SOF2): сами данные матрицы в CR2/DNG тоже начинаются с FF D8, но это «JPEG без потерь» (SOF3) — браузер его не покажет
  const tryJpeg = (off, len) => {
    off = +off; len = +len;
    if (!(off > 0 && len > 100 && off + len <= u8.length) || u8[off] !== 0xFF || u8[off + 1] !== 0xD8) return;
    for (let p = off + 2; p + 9 < off + len;) {
      if (u8[p] !== 0xFF) return;
      const m = u8[p + 1];
      if (m === 0xFF) { p++; continue; }
      if (m >= 0xC0 && m <= 0xCF && m !== 0xC4 && m !== 0xC8 && m !== 0xCC) {
        if (m > 0xC2) return;
        const h = (u8[p + 5] << 8) | u8[p + 6], w = (u8[p + 7] << 8) | u8[p + 8];
        if (!best || w * h > best.w * best.h) best = { off, len, w, h };
        return;
      }
      p += 2 + ((u8[p + 2] << 8) | u8[p + 3]);
    }
  };
  for (const d of all) {
    if (d.t513 && d.t514) tryJpeg(d.t513[0], d.t514[0]);
    if (d.t273 && d.t279 && d.t273.length === 1) tryJpeg(d.t273[0], d.t279[0]);
  }
  // у некоторых камер (Olympus, Pentax) большой снимок спрятан в служебных данных производителя — маленькую миниатюру не выдаём за фото
  if (!best || Math.max(best.w, best.h) < 1000) throw new Error('В этом RAW-файле нет готового снимка в полном размере, а «проявлять» RAW браузер не умеет.');
  const jpg = new Blob([u8.subarray(best.off, best.off + best.len)], { type: 'image/jpeg' });
  const orient = ifds[0] && ifds[0].t274 ? ifds[0].t274[0] : 1;
  if (![3, 6, 8].includes(orient)) return jpg;
  const { img, url } = await loadImage(jpg);
  const c = document.createElement('canvas'), side = orient !== 3;
  c.width = side ? img.naturalHeight : img.naturalWidth; c.height = side ? img.naturalWidth : img.naturalHeight;
  const g = c.getContext('2d');
  g.translate(c.width / 2, c.height / 2); g.rotate({ 3: Math.PI, 6: Math.PI / 2, 8: -Math.PI / 2 }[orient]);
  g.drawImage(img, -img.naturalWidth / 2, -img.naturalHeight / 2);
  URL.revokeObjectURL(url);
  return canvasToBlob(c, 'image/jpeg', 0.95);
}

/** Netpbm (PBM, PGM, PPM — текстовые P1–P3 и двоичные P4–P6) → холст */
function pnmToCanvas(u8) {
  let o = 0;
  const tok = () => { // байты сравниваем напрямую: текстовые P2/P3 бывают на десятки миллионов чисел
    for (;;) {
      while (o < u8.length && u8[o] <= 32) o++;
      if (u8[o] === 35) { while (o < u8.length && u8[o] !== 10) o++; continue; } // комментарий
      break;
    }
    let s = '';
    while (o < u8.length && u8[o] > 32) s += String.fromCharCode(u8[o++]);
    return s;
  };
  const num = () => {
    while (o < u8.length && (u8[o] <= 32 || u8[o] === 35)) { if (u8[o] === 35) while (o < u8.length && u8[o] !== 10) o++; else o++; }
    let n = 0, any = false;
    while (o < u8.length && u8[o] >= 48 && u8[o] <= 57) { n = n * 10 + u8[o++] - 48; any = true; }
    if (!any && o < u8.length) o++;
    return any ? n : -1;
  };
  const magic = tok(), t = +magic.slice(1);
  if (magic[0] !== 'P' || !(t >= 1 && t <= 6)) throw new Error('Это не картинка PBM/PGM/PPM.');
  const w = +tok(), h = +tok(), max = t === 1 || t === 4 ? 1 : +tok();
  if (!(w > 0 && h > 0 && w * h <= 1e8 && max > 0)) throw new Error('Неверный размер картинки PNM.');
  o++; // один пробел после заголовка
  const n = w * h, px = new Uint8ClampedArray(n * 4), ch = t === 3 || t === 6 ? 3 : 1;
  const two = max > 255, k = 255 / max;
  let i = 0;
  const put = (v) => { const p = Math.floor(i / ch) * 4, c = i % ch; if (ch === 1) { px[p] = px[p + 1] = px[p + 2] = v; } else px[p + c] = v; px[Math.floor(i / ch) * 4 + 3] = 255; i++; };
  if (t === 1) { while (i < n) { while (o < u8.length && (u8[o] < 48 || u8[o] > 49)) o++; if (o >= u8.length) break; put(u8[o++] === 49 ? 0 : 255); } }
  else if (t === 4) { const rb = Math.ceil(w / 8); for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) put((u8[o + y * rb + (x >> 3)] >> (7 - (x & 7))) & 1 ? 0 : 255); }
  else if (t <= 3) { while (i < n * ch && o < u8.length) { const x = num(); if (x >= 0) put(x * k); } }
  else { const bpp = two ? 2 : 1; for (let j = 0; j < n * ch && o + bpp <= u8.length; j++, o += bpp) put((two ? (u8[o] << 8) | u8[o + 1] : u8[o]) * k); }
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  c.getContext('2d').putImageData(new ImageData(px, w, h), 0, 0);
  return c;
}

/** TIFF с JPEG внутри, где цвет записан сразу как RGB: UTIF принимает его за YCbCr и портит цвета.
    Дописываем пометку «без перевода цвета» и отдаём полосы (плитки) браузеру. null — обычный случай, справится UTIF. */
async function tiffRgbJpeg(buf, ifd, w, h) {
  const off = ifd.t273 || ifd.t324, len = ifd.t279 || ifd.t325;
  if (!ifd.t259 || ifd.t259[0] !== 7 || !ifd.t262 || ifd.t262[0] !== 2 || !off || !len || (ifd.t284 && ifd.t284[0] === 2)) return null;
  const src = new Uint8Array(buf), tables = ifd.t347 ? Uint8Array.from(ifd.t347) : null;
  const tile = !ifd.t273, tw = tile ? ifd.t322[0] : w, th = tile ? ifd.t323[0] : (ifd.t278 ? ifd.t278[0] : h), cols = Math.ceil(w / tw);
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  const g = c.getContext('2d');
  const adobe = [0xFF, 0xEE, 0, 14, 0x41, 0x64, 0x6F, 0x62, 0x65, 0, 100, 0, 0, 0, 0, 0];
  for (let i = 0; i < off.length; i++) {
    const part = src.subarray(off[i], off[i] + len[i]);
    if (part[0] !== 0xFF || part[1] !== 0xD8 || (part[2] === 0xFF && (part[3] === 0xE0 || part[3] === 0xEE))) return null; // цвет описан в самом JPEG
    const jpg = new Blob([new Uint8Array([0xFF, 0xD8, ...adobe]), tables ? tables.subarray(2, tables.length - 2) : new Uint8Array(0), part.subarray(2)], { type: 'image/jpeg' });
    let bmp;
    try { bmp = await createImageBitmap(jpg); } catch { return null; }
    g.drawImage(bmp, (i % cols) * tw, Math.floor(i / cols) * th);
    bmp.close();
  }
  return c;
}

/** Страницы TIFF (сканы часто многостраничные) → холсты. Браузеры TIFF сами не открывают. */
async function tiffCanvases(file, maxPages = 5000) {
  await loadLib('pako'); // нужен UTIF для сжатия Deflate
  await loadLib('utif');
  const buf = await file.arrayBuffer();
  let ifds;
  try { ifds = UTIF.decode(buf); } catch { throw new Error('Не удалось прочитать TIFF (файл повреждён?).'); }
  const pages = ifds.filter((f) => f.t256 || f.width).slice(0, maxPages);
  const out = [];
  for (const ifd of pages) {
    // размер из заголовка проверяем до распаковки: «50000×50000» в маленьком файле — это гигабайты памяти
    const tw = ifd.width || (ifd.t256 && ifd.t256[0]) || 0, th = ifd.height || (ifd.t257 && ifd.t257[0]) || 0;
    if (tw * th > MAX_CANVAS_AREA) throw new Error('Страница TIFF слишком большая для браузера.');
    const direct = await tiffRgbJpeg(buf, ifd, tw, th);
    if (direct) { out.push(direct); continue; }
    UTIF.decodeImage(buf, ifd);
    const rgba = UTIF.toRGBA8(ifd);
    const c = document.createElement('canvas');
    c.width = ifd.width; c.height = ifd.height;
    c.getContext('2d').putImageData(new ImageData(new Uint8ClampedArray(rgba.buffer, rgba.byteOffset, rgba.length), ifd.width, ifd.height), 0, 0);
    out.push(c);
  }
  if (!out.length) throw new Error('В TIFF нет изображений.');
  return out;
}

async function imageSource(file, ext) {
  if (RAW_EXT.includes(ext)) {
    // снимок камеры внутри файла; если его нет или он маленький — «проявляем» RAW через ImageMagick
    try { return await rawPreview(file); } catch (e) { try { return await magickToPng(file, ext); } catch { throw e; } }
  }
  if (MAGICK_IN.includes(ext)) return magickToPng(file, ext);
  if (ext === 'ppm') return canvasToBlob(pnmToCanvas(new Uint8Array(await file.arrayBuffer())), 'image/png');
  if (ext === 'emf' || ext === 'wmf') {
    const url = await metafileToPng(await file.arrayBuffer(), ext);
    if (!url) throw new Error(`Не удалось нарисовать картинку ${ext.toUpperCase()}.`);
    return (await fetch(url)).blob();
  }
  if (ext === 'psd') return canvasToBlob(await psdToCanvas(file), 'image/png');
  if (ext === 'tga') return canvasToBlob(await tgaToCanvas(file), 'image/png');
  if (ext === 'tiff' || ext === 'tif') {
    const [c] = await tiffCanvases(file, 1);
    return canvasToBlob(c, 'image/png');
  }
  if (ext === 'heic' || ext === 'heif') {
    // Safari открывает HEIC сам — тогда тяжёлая библиотека не нужна
    const own = new Blob([file], { type: 'image/heic' });
    try { (await createImageBitmap(own)).close(); return own; } catch { /* браузер не умеет — ниже heic2any */ }
    await loadLib('heic2any');
    let out;
    try { out = await heic2any({ blob: file, toType: 'image/png' }); }
    catch { throw new Error('Не удалось прочитать HEIC-фото.'); }
    return Array.isArray(out) ? out[0] : out;
  }
  // без правильного типа браузер не откроет SVG (файлы из архивов, «без расширения», с телефона)
  const types = { svg: 'image/svg+xml', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp', ico: 'image/x-icon', avif: 'image/avif' };
  if (types[ext] && file.type !== types[ext]) return new Blob([file], { type: types[ext] });
  return file;
}

// onload, а не img.decode(): decode() зависает, пока вкладка в фоне
function imageFromUrl(src) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Браузер не смог открыть это изображение.'));
    img.src = src;
  });
}

async function loadImage(blob) {
  const url = URL.createObjectURL(blob);
  try { return { img: await imageFromUrl(url), url }; }
  catch (e) { URL.revokeObjectURL(url); throw e; }
}

async function convertImage(file, ext, target, opts, onProgress = () => {}, onStatus = () => {}) {
  if (ext === 'gif' && (target === 'mp4' || target === 'webm')) return gifToVideo(file, target, onProgress);
  if (target === 'mp4' || target === 'webm') throw new Error('В видео переводится только анимированный GIF.');
  if (ext === 'gif' && target === 'webp' && !opts.maxKB) { const a = await gifToAnimatedWebp(file, opts, onProgress); if (a) return a; }
  if (target === 'pptx') {
    // каждая страница (у TIFF их может быть много) — отдельный слайд
    const canv = ext === 'tiff' ? await tiffCanvases(file) : [await (async () => { const { img, url } = await loadImage(await imageSource(file, ext));
      const c = document.createElement('canvas'); c.width = img.naturalWidth || 1024; c.height = img.naturalHeight || 768;
      const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0); URL.revokeObjectURL(url); return c; })()];
    const slides = [];
    for (const c of canv) slides.push({ blob: await canvasToBlob(c, 'image/jpeg', Math.max(0.8, opts.quality || 0.9)), w: c.width, h: c.height });
    return { blob: await imagesToPptx(slides), ext: 'pptx' };
  }
  // многостраничный TIFF → PDF: все страницы
  if (ext === 'tiff' && target === 'pdf') {
    onStatus('Чтение страниц TIFF…');
    const pages = await tiffCanvases(file);
    const pdf = await createImagePdf();
    pages.forEach((c, i) => { pdf.add(c, opts.quality); onProgress((i + 1) / pages.length); });
    return { blob: pdf.blob(), ext: 'pdf', note: pages.length > 1 ? `${pages.length} стр.` : '' };
  }
  const { img, url } = await loadImage(await imageSource(file, ext));
  try {
    let w = img.naturalWidth || 1024;
    let h = img.naturalHeight || 1024;
    if (opts.maxWidth && w > opts.maxWidth) { h = Math.round(h * opts.maxWidth / w); w = opts.maxWidth; }
    const fit = canvasFit(w, h, 1); // предел холста браузера (Safari — 16,7 Мп): иначе снимок 48 Мп не нарисовать
    if (fit < 1) { w = Math.max(1, Math.floor(w * fit)); h = Math.max(1, Math.floor(h * fit)); }

    const canvas = document.createElement('canvas');
    const ctx = canvas.getContext('2d');

    if (target === 'ico') {
      const size = Math.min(256, Math.max(w, h));
      const k = size / Math.max(w, h);
      canvas.width = canvas.height = size;
      const dw = Math.round(w * k), dh = Math.round(h * k);
      ctx.drawImage(img, (size - dw) / 2, (size - dh) / 2, dw, dh);
      return encodeICO(await canvasToBlob(canvas, 'image/png'), size);
    }

    canvas.width = w; canvas.height = h;
    ctx.imageSmoothingQuality = 'high'; // уменьшение без «лесенки» и ряби
    // форматы без прозрачности — на белом (иначе прозрачное станет чёрным)
    if (['jpg', 'bmp', 'pdf', 'txt', 'docx', 'eps', 'pcx', 'wbmp', 'xbm', 'ppm', 'pict', 'ras', 'dpx', 'fits', 'hdr'].includes(target)) {
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, w, h);
    }
    ctx.drawImage(img, 0, 0, w, h);

    // фото → текст: распознавание (русский + английский)
    if (target === 'txt' || target === 'docx') {
      // мелкий текст распознаётся лучше на увеличенном снимке
      let src = canvas;
      if (Math.max(w, h) < 1600) {
        const k = 1600 / Math.max(w, h);
        src = document.createElement('canvas');
        src.width = Math.round(w * k); src.height = Math.round(h * k);
        const sctx = src.getContext('2d');
        sctx.imageSmoothingQuality = 'high';
        sctx.drawImage(canvas, 0, 0, src.width, src.height);
      }
      onStatus('Распознавание текста…');
      src = ocrSized(src);
      evenLight(src); // фото листа с тенью от руки или телефона: выравниваем освещение
      const text = (await ocrCanvas(src, onStatus, onProgress)).trim();
      if (!text) throw new Error('Текст на изображении не найден.');
      if (target === 'txt') return new Blob([text + '\n'], { type: MIME.txt });
      return htmlToDocx(ocrTextToHtml(text));
    }
    // качество 100 % (по умолчанию): результат по возможности не тяжелее исходного; при уменьшенной ширине доля веса — по площади
    const auto = opts.quality >= 1 && !opts.maxKB, lossy = LOSSY_IMG.includes(ext);
    const limit = file.size * 1.05 * Math.min(1, w * h / Math.max(1, (img.naturalWidth || img.width) * (img.naturalHeight || img.height)));
    if (target === 'gif') return encodeGIF([ctx.getImageData(0, 0, w, h)], w, h, 0);
    // SVG с картинкой внутри (не обводка контуров): открывается в любом редакторе векторной графики
    if (target === 'svg') {
      const png = ext !== 'jpg' && !RAW_EXT.includes(ext); // прозрачность сохраняется только в PNG
      const data = png ? canvas.toDataURL('image/png') : canvas.toDataURL('image/jpeg', opts.quality || 0.92);
      const svg = `<?xml version="1.0" encoding="UTF-8"?>\n<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><image width="${w}" height="${h}" href="${data}"/></svg>\n`;
      return { blob: new Blob([svg], { type: MIME.svg }), ext: 'svg', note: 'картинка внутри SVG, без обводки контуров' };
    }
    if (target === 'tiff') {
      await loadLib('pako'); await loadLib('utif');
      return new Blob([UTIF.encodeImage(ctx.getImageData(0, 0, w, h).data.buffer, w, h)], { type: MIME.tiff });
    }
    if (target === 'bmp') return encodeBMP(ctx, w, h);
    if (target === 'pdf') {
      const pdf = await createImagePdf();
      // фото → лист A4 (как у других конвертеров): снимок с телефона не превращается в страницу размером в метр
      const page = a4Fit(w, h);
      // JPG без поворота по EXIF вставляется как есть: без потери качества, быстрее и файл не раздувается
      if ((ext === 'jpg' || ext === 'jpeg') && !opts.maxWidth) {
        const u8 = new Uint8Array(await file.arrayBuffer()), info = jpegInfo(u8);
        if (info && info.orient <= 1 && (info.comps === 3 || info.comps === 1) && info.w === w && info.h === h) {
          pdf.addJpeg(u8, w, h, page);
          return pdf.blob();
        }
      }
      const fit = auto ? await fitQuality(canvas, MIME.jpg, limit) : null;
      // снимок экрана, схема: JPG 100 % тяжелее исходного, а при меньшем качестве мутнеют цветные буквы — кладём без потерь
      const png = fit && fit.q < 1 && !lossy ? await codecEncode(canvas, 'png') : null;
      if (png && png.size <= Math.max(limit, fit.blob.size)) pdf.addPng(new Uint8Array(await png.arrayBuffer()), page);
      else pdf.add(canvas, fit ? fit.q : opts.quality || 0.92, null, page);
      return pdf.blob();
    }
    if (MAGICK_OUT.includes(target)) return magickWrite(canvas, target, opts);
    // MozJPEG / OxiPNG / libwebp: тот же вид, файл меньше; без «макс. КБ» (там нужен быстрый подбор встроенным кодировщиком)
    if (auto && lossy && (target === 'jpg' || (target === 'webp' && CAN_WEBP))) return (await fitQuality(canvas, MIME[target], limit)).blob;
    if (!opts.maxKB) {
      const big = target === 'jpg' && w * h > 2e6; // на большом снимке плотный JPG — секунды
      const b = (big && opts.quality >= 1 && await fullColorJpeg(canvas)) || await codecEncode(canvas, target, opts.quality, { fast: big });
      // снимок экрана или рисунок без потерь: в JPG 100 % он бывает тяжелее исходного — берём 90 % с полным цветом
      const less = b && auto && target === 'jpg' && b.size > limit ? await codecEncode(canvas, target, 0.9, { fast: big }) : null;
      if (b) return less && less.size < b.size ? less : b;
    }
    else if (target === 'webp' && !CAN_WEBP) { // Safari: WEBP только через кодек — подбираем качество под «макс. КБ»
      let b = null;
      for (const q of [opts.quality || 0.9, 0.7, 0.5, 0.3]) { b = await codecEncode(canvas, target, q); if (!b || b.size <= opts.maxKB * 1024) break; }
      if (b) return b;
    }
    return canvasToBlobMax(canvas, MIME[target], opts.quality, opts.maxKB);
  } finally {
    URL.revokeObjectURL(url);
  }
}

/**
 * Качество 100 % — «как в исходном, но не тяжелее его»: самое высокое качество, при котором файл не больше limit байт.
 * Ниже 85 % не опускаемся (разница стала бы видна), поэтому результат бывает и больше limit.
 */
async function fitQuality(canvas, type, limit) {
  let best = null;
  // WEBP сжимается около секунды за проход — пробуем реже
  for (const q of type === 'image/webp' ? [0.85, 0.93] : [0.85, 0.9, 0.95, 1]) {
    const blob = await canvasToBlob(canvas, type, q);
    if (best && blob.size > limit) break;
    best = { blob, q };
    if (blob.size > limit) break;
  }
  return best;
}
const LOSSY_IMG = ['jpg', 'webp', 'heic', 'avif', 'jp2', 'jxl']; // сжаты с потерями: качество выше исходного в них взять неоткуда

/** JPG 100 % встроенным кодировщиком: в десятки раз быстрее MozJPEG при той же точности. Если браузер урезал цвет (4:2:0) — null */
async function fullColorJpeg(canvas) {
  const blob = await canvasToBlob(canvas, 'image/jpeg', 1);
  const u8 = new Uint8Array(await blob.arrayBuffer());
  for (let i = 2; i + 12 < u8.length && u8[i] === 0xFF; i += 2 + (u8[i + 2] << 8 | u8[i + 3])) {
    if (u8[i + 1] >= 0xC0 && u8[i + 1] <= 0xC2) return u8[i + 9] === 3 && u8[i + 11] === 0x11 ? blob : null; // запись о яркости: 1×1 — цвет полный
  }
  return null;
}

// потоки с плотными кодировщиками (codecs.js); при любой ошибке — null, и работает встроенный кодировщик браузера
const codecPool = []; // { worker, wait, chain, queued, idle }
let codecSeq = 0;
function codecClose(slot, msg) {
  for (const p of slot.wait.values()) p.reject(new Error(msg));
  slot.wait.clear();
  if (slot.worker) slot.worker.terminate();
  slot.worker = null;
}
/** extra.threads — сколько картинок можно сжимать одновременно (обычно одна); extra.fast — JPG вдвое быстрее, файл больше на несколько % */
async function codecEncode(canvas, target, quality, extra = {}) {
  const kind = { jpg: 'jpeg', webp: 'webp', png: 'png' }[target];
  const area = canvas.width * canvas.height;
  // OxiPNG на огромном снимке — десятки секунд; MozJPEG/WEBP — до 24 Мп
  if (!kind || area > (kind === 'png' ? 12e6 : 24e6) || typeof Worker === 'undefined') return null;
  const open = codecPool.slice(0, extra.threads || 1);
  let slot = open.reduce((m, s) => (m && m.queued <= s.queued ? m : s), null);
  if (!slot || (slot.queued && open.length < (extra.threads || 1))) {
    slot = { worker: null, wait: new Map(), chain: Promise.resolve(), queued: 0, idle: 0 };
    codecPool.push(slot);
  }
  slot.queued++;
  clearTimeout(slot.idle); // поток не закрывается, пока есть задачи
  try {
    if (!slot.worker) {
      slot.worker = new Worker('codecs.js', { type: 'module' });
      slot.worker.onmessage = ({ data }) => {
        const p = slot.wait.get(data.id);
        if (!p) return;
        slot.wait.delete(data.id);
        if (data.error) p.reject(new Error(data.error)); else p.resolve(data.buf);
      };
      slot.worker.onerror = () => codecClose(slot, 'кодировщик не загрузился');
    }
    // в одном потоке задачи — по одной: таймер считается с момента отправки, а не пока ждёт очередь
    const job = slot.chain.then(() => {
      if (!slot.worker) throw new Error('кодировщик закрыт');
      const img = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height);
      const id = ++codecSeq;
      return new Promise((resolve, reject) => {
        slot.wait.set(id, { resolve, reject });
        slot.worker.postMessage({ id, kind, img, quality: quality || 0.9, gray: !!extra.gray, fast: !!extra.fast }, [img.data.buffer]);
        setTimeout(() => { if (slot.wait.has(id)) codecClose(slot, 'кодировщик не ответил'); }, 60000);
      });
    });
    slot.chain = job.catch(() => {});
    return new Blob([await job], { type: MIME[target] });
  } catch (e) {
    console.warn('codecs.js:', e.message);
    return null;
  } finally {
    // через 30 с без задач поток закрывается: память WebAssembly (сотни МБ после большого снимка) возвращается
    if (!--slot.queued) { clearTimeout(slot.idle); slot.idle = setTimeout(() => { if (!slot.queued) codecClose(slot, 'кодировщик закрыт'); }, 30000); }
  }
}

function canvasToBlob(canvas, type, quality) {
  // WEBP 100 % браузер пишет «без потерь» своим быстрым кодировщиком — файл в сотни раз больше; 99 % на глаз то же
  if (type === 'image/webp' && quality >= 1) quality = 0.99;
  return new Promise((resolve, reject) => {
    canvas.toBlob((b) => {
      if (!b) return reject(new Error('Не удалось создать изображение.'));
      if (b.type !== type) return reject(new Error(`Этот браузер не умеет сохранять ${type}.`));
      resolve(b);
    }, type, quality);
  });
}

function encodeBMP(ctx, w, h) {
  const px = ctx.getImageData(0, 0, w, h).data;
  const rowSize = Math.ceil((w * 3) / 4) * 4;
  const size = 54 + rowSize * h;
  const buf = new ArrayBuffer(size);
  const v = new DataView(buf);
  v.setUint8(0, 0x42); v.setUint8(1, 0x4d);
  v.setUint32(2, size, true);
  v.setUint32(10, 54, true);
  v.setUint32(14, 40, true);
  v.setInt32(18, w, true);
  v.setInt32(22, h, true);
  v.setUint16(26, 1, true);
  v.setUint16(28, 24, true);
  v.setUint32(34, rowSize * h, true);
  v.setInt32(38, 2835, true); v.setInt32(42, 2835, true);
  const out = new Uint8Array(buf);
  for (let y = 0; y < h; y++) {
    let o = 54 + (h - 1 - y) * rowSize;
    for (let x = 0; x < w; x++) {
      const i = (y * w + x) * 4;
      out[o++] = px[i + 2]; out[o++] = px[i + 1]; out[o++] = px[i];
    }
  }
  return new Blob([buf], { type: MIME.bmp });
}

async function encodeICO(pngBlob, size) {
  const png = new Uint8Array(await pngBlob.arrayBuffer());
  const buf = new ArrayBuffer(22 + png.length);
  const v = new DataView(buf);
  v.setUint16(0, 0, true); v.setUint16(2, 1, true); v.setUint16(4, 1, true);
  v.setUint8(6, size >= 256 ? 0 : size);
  v.setUint8(7, size >= 256 ? 0 : size);
  v.setUint16(10, 1, true);
  v.setUint16(12, 32, true);
  v.setUint32(14, png.length, true);
  v.setUint32(18, 22, true);
  new Uint8Array(buf).set(png, 22);
  return new Blob([buf], { type: MIME.ico });
}

/**
 * GIF из одного или нескольких кадров (ImageData одного размера).
 * Палитра: точная, если цветов ≤ 255, иначе равномерная 6×7×6 (+ дизеринг для одиночной картинки).
 * delayCs — пауза между кадрами в сотых долях секунды.
 */
async function encodeGIF(frames, w, h, delayCs = 0) {
  await loadLib('omggif');
  let hasAlpha = false;
  const exact = new Map();
  let tooMany = false;
  outer: for (const f of frames) {
    const d = f.data;
    for (let i = 0; i < d.length; i += 4) {
      if (d[i + 3] < 128) { hasAlpha = true; continue; }
      const k = (d[i] << 16) | (d[i + 1] << 8) | d[i + 2];
      if (!exact.has(k)) { if (exact.size >= 255) { tooMany = true; break outer; } exact.set(k, exact.size); }
    }
  }
  let palette, transparent, index;
  if (!tooMany) {
    palette = [...exact.keys()];
    transparent = palette.length;
    index = (r, g, b) => exact.get((r << 16) | (g << 8) | b);
  } else {
    // общая палитра из 255 цветов по выборке точек всех кадров (gifenc, MIT): без «ядовитых» цветов и полос
    const G = await import(vendorUrl('npm/gifenc@1.0.3/dist/gifenc.esm.js'));
    const total = frames.length * w * h, step = Math.max(1, Math.ceil(total / 600000));
    const sample = new Uint8Array(Math.ceil(total / step) * 4);
    let n = 0, s = 0;
    for (const f of frames) {
      const d = f.data;
      for (let p = s; p < w * h; p += step) { const i = p * 4; if (d[i + 3] < 128) continue; sample[n++] = d[i]; sample[n++] = d[i + 1]; sample[n++] = d[i + 2]; sample[n++] = 255; }
      s = (s + step - (w * h) % step) % step;
    }
    // slice, не subarray: gifenc читает весь буфер, хвост из нулей стал бы лишним чёрным цветом
    const pal = n ? G.quantize(sample.slice(0, n), 255, { format: 'rgb565' }) : [[0, 0, 0]];
    palette = pal.map(([r, g, b]) => (r << 16) | (g << 8) | b);
    transparent = palette.length;
    // ближайший цвет палитры с запоминанием по 15-битному цвету: быстро и на больших кадрах
    const memo = new Int16Array(32768).fill(-1);
    index = (r, g, b) => {
      const key = ((r >> 3) << 10) | ((g >> 3) << 5) | (b >> 3);
      let k = memo[key];
      if (k < 0) k = memo[key] = G.nearestColorIndex(pal, [r, g, b]);
      return k;
    };
  }
  palette.push(0); // место под прозрачный цвет
  let size = 2;
  while (size < palette.length) size *= 2;
  while (palette.length < size) palette.push(0);

  const dither = tooMany && frames.length === 1;
  const buf = new Uint8Array(Math.ceil(w * h * frames.length * 1.6) + 65536);
  const gw = new GifWriter(buf, w, h, frames.length > 1 ? { loop: 0 } : {});
  for (const f of frames) {
    const d = f.data;
    const px = new Uint8Array(w * h);
    if (dither) {
      // Флойд–Стейнберг: ошибки цвета переносятся на соседей — меньше полос на градиентах
      const err = new Float32Array(w * h * 3);
      for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
        const p = y * w + x, i = p * 4;
        if (d[i + 3] < 128) { px[p] = transparent; continue; }
        const r = Math.min(255, Math.max(0, d[i] + err[p * 3]));
        const g = Math.min(255, Math.max(0, d[i + 1] + err[p * 3 + 1]));
        const b = Math.min(255, Math.max(0, d[i + 2] + err[p * 3 + 2]));
        const k = index(r, g, b);
        px[p] = k;
        const c = palette[k];
        const er = r - (c >> 16 & 255), eg = g - (c >> 8 & 255), eb = b - (c & 255);
        const spread = (q, f2) => { if (q < 0 || q >= w * h) return; err[q * 3] += er * f2; err[q * 3 + 1] += eg * f2; err[q * 3 + 2] += eb * f2; };
        if (x + 1 < w) spread(p + 1, 7 / 16);
        if (y + 1 < h) { if (x > 0) spread(p + w - 1, 3 / 16); spread(p + w, 5 / 16); if (x + 1 < w) spread(p + w + 1, 1 / 16); }
      }
    } else {
      for (let p = 0, i = 0; p < px.length; p++, i += 4) px[p] = d[i + 3] < 128 ? transparent : index(d[i], d[i + 1], d[i + 2]);
    }
    const o = { palette, delay: delayCs, disposal: 1 };
    if (hasAlpha) o.transparent = transparent;
    gw.addFrame(0, 0, w, h, px, o);
  }
  return new Blob([buf.slice(0, gw.end())], { type: MIME.gif });
}

/**
 * Размещение картинки на листе A4 (ориентация — по картинке). Скан листа (пропорции почти как у A4)
 * занимает весь лист, остальное — по центру с небольшими полями. → { pw, ph, x, y, w, h } в пунктах.
 */
function a4Fit(w, h) {
  const land = w > h, pw = land ? 842 : 595, ph = land ? 595 : 842;
  const scan = Math.abs(w / h - pw / ph) < 0.06;
  const m = scan ? 0 : 28;
  const k = Math.min((pw - 2 * m) / w, (ph - 2 * m) / h);
  // маленькая картинка не растягивается больше чем в 2 раза (иначе станет мутной)
  const kk = scan ? k : Math.min(k, 0.75 * 2);
  const iw = w * kk, ih = h * kk;
  return { pw, ph, x: (pw - iw) / 2, y: (ph - ih) / 2, w: iw, h: ih };
}

/** Размеры, число цветовых каналов и поворот (EXIF Orientation) JPEG; null — не JPEG */
function jpegInfo(u8) {
  if (u8[0] !== 0xff || u8[1] !== 0xd8) return null;
  let i = 2, orient = 1, out = null;
  while (i + 4 < u8.length) {
    if (u8[i] !== 0xff) { i++; continue; }
    const m = u8[i + 1], len = (u8[i + 2] << 8) | u8[i + 3];
    if (m === 0xd8 || m === 0x01 || (m >= 0xd0 && m <= 0xd7)) { i += 2; continue; }
    if (m === 0xe1 && String.fromCharCode(...u8.subarray(i + 4, i + 8)) === 'Exif') {
      const t = i + 10, le = u8[t] === 0x49;
      const g16 = (o) => (le ? u8[t + o] | (u8[t + o + 1] << 8) : (u8[t + o] << 8) | u8[t + o + 1]);
      const g32 = (o) => (le ? (g16(o) | (g16(o + 2) << 16)) : ((g16(o) << 16) | g16(o + 2))) >>> 0;
      try { const ifd = g32(4), n = g16(ifd); for (let k = 0; k < n; k++) { const e = ifd + 2 + k * 12; if (g16(e) === 0x0112) orient = g16(e + 8); } } catch { /* EXIF повреждён */ }
    }
    if ((m >= 0xc0 && m <= 0xcf) && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) {
      out = { h: (u8[i + 5] << 8) | u8[i + 6], w: (u8[i + 7] << 8) | u8[i + 8], comps: u8[i + 9], progressive: m === 0xc2 };
      break;
    }
    i += 2 + len;
  }
  return out && { ...out, orient };
}

/** PDF из картинок: каждая картинка — отдельная страница своего размера (или лист A4 — place из a4Fit). */
async function createImagePdf() {
  await loadLib('jspdf');
  const { jsPDF } = window.jspdf;
  let pdf = null;
  const newPage = (w, h) => {
    const orientation = w > h ? 'l' : 'p';
    if (!pdf) pdf = new jsPDF({ orientation, unit: 'pt', format: [w, h], compress: true });
    else pdf.addPage([w, h], orientation);
  };
  return {
    add(canvas, quality = 0.9, pageWidthPt = null, place = null) {
      if (place) { newPage(place.pw, place.ph); pdf.addImage(canvas.toDataURL('image/jpeg', quality), 'JPEG', place.x, place.y, place.w, place.h, undefined, 'FAST'); return; }
      const k = pageWidthPt ? pageWidthPt / canvas.width : 0.75; // по умолчанию px → pt (96 dpi)
      const w = canvas.width * k, h = canvas.height * k;
      newPage(w, h);
      pdf.addImage(canvas.toDataURL('image/jpeg', quality), 'JPEG', 0, 0, w, h, undefined, 'FAST');
    },
    /** готовый JPEG — без перекодирования */
    addJpeg(u8, w, h, place) {
      newPage(place.pw, place.ph);
      pdf.addImage(u8, 'JPEG', place.x, place.y, place.w, place.h, undefined, 'NONE');
    },
    addPng(u8, place) {
      newPage(place.pw, place.ph);
      pdf.addImage(u8, 'PNG', place.x, place.y, place.w, place.h, undefined, 'FAST');
    },
    blob() {
      if (!pdf) throw new Error('Нет страниц для PDF.');
      return pdf.output('blob');
    },
  };
}

/** Комикс CBZ (ZIP с картинками страниц) → PDF: страница на картинку, в порядке номеров, JPEG без перекодирования */
async function comicToPdf(file, onProgress) {
  await loadLib('jszip');
  const zip = await JSZip.loadAsync(file);
  const pages = Object.values(zip.files)
    .filter((e) => !e.dir && /\.(jpe?g|png|webp|gif|bmp|avif)$/i.test(e.name) && !/(^|\/)(__MACOSX\/|\.)/.test(e.name))
    .sort((a, b) => a.name.localeCompare(b.name, 'ru', { numeric: true, sensitivity: 'base' }));
  if (!pages.length) throw new Error('В комиксе нет картинок страниц.');
  const pdf = await createImagePdf();
  for (let i = 0; i < pages.length; i++) {
    const u8 = await pages[i].async('uint8array');
    const j = jpegInfo(u8);
    if (j && j.orient === 1 && j.comps === 3 && j.w && j.h) {
      pdf.addJpeg(u8, j.w, j.h, { pw: j.w * 0.75, ph: j.h * 0.75, x: 0, y: 0, w: j.w * 0.75, h: j.h * 0.75 });
    } else {
      const bmp = await createImageBitmap(new Blob([u8]), { imageOrientation: 'from-image' }).catch(() => null);
      if (!bmp) continue; // повреждённая или неподдерживаемая картинка — страница пропускается
      const c = document.createElement('canvas');
      c.width = bmp.width; c.height = bmp.height;
      const g = c.getContext('2d');
      g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); // прозрачный PNG — на белом
      g.drawImage(bmp, 0, 0); bmp.close();
      pdf.add(c, 0.9);
    }
    onProgress((i + 1) / pages.length);
  }
  return pdf.blob();
}

async function toPngDataUrl(src) {
  const img = await imageFromUrl(src);
  const c = document.createElement('canvas');
  c.width = img.naturalWidth || 600; c.height = img.naturalHeight || 400;
  c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
  return c.toDataURL('image/png');
}

/* ============================ ДАННЫЕ ============================ */

function detectDelimiter(text) {
  const line = text.split(/\r?\n/, 1)[0] || '';
  const counts = { ',': 0, ';': 0, '\t': 0, '|': 0 };
  let inQ = false;
  for (const ch of line) {
    if (ch === '"') inQ = !inQ;
    else if (!inQ && ch in counts) counts[ch]++;
  }
  const [best, n] = Object.entries(counts).sort((a, b) => b[1] - a[1])[0];
  return n > 0 ? best : ',';
}

function parseCSV(text, delim) {
  text = text.replace(/^﻿/, '');
  const rows = [];
  let row = [], field = '', inQ = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (inQ) {
      if (c === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; } else inQ = false;
      } else field += c;
    } else if (c === '"') inQ = true;
    else if (c === delim) { row.push(field); field = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      row.push(field); rows.push(row); row = []; field = '';
    } else field += c;
  }
  if (field !== '' || row.length) { row.push(field); rows.push(row); }
  const data = rows.filter((r) => r.some((x) => x !== ''));
  if (!data.length) return [];
  const seen = new Set(); // одинаковые названия столбцов («Сумма», «Сумма») — иначе второй затрёт первый
  const header = data[0].map((h, i) => { const b = h.trim() || `Колонка${i + 1}`; let n = b; for (let q = 2; seen.has(n); q++) n = `${b}_${q}`; seen.add(n); return n; });
  return data.slice(1).map((r) => Object.fromEntries(header.map((h, i) => [h, r[i] ?? ''])));
}

function flatten(obj) {
  const out = {};
  for (const [k, v] of Object.entries(obj)) out[k] = v !== null && typeof v === 'object' ? JSON.stringify(v) : v;
  return out;
}

function toRows(raw) {
  if (Array.isArray(raw)) {
    return raw.map((x) => (x !== null && typeof x === 'object' && !Array.isArray(x) ? flatten(x) : { value: Array.isArray(x) ? JSON.stringify(x) : x }));
  }
  if (raw !== null && typeof raw === 'object') {
    const keys = Object.keys(raw);
    if (keys.length === 1 && Array.isArray(raw[keys[0]])) return toRows(raw[keys[0]]);
    return [flatten(raw)];
  }
  return [{ value: raw }];
}

function parseXML(text) {
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  if (doc.querySelector('parsererror')) throw new Error('Некорректный XML.');
  const root = doc.documentElement;
  const kids = [...root.children];
  const rowFromEl = (el) => {
    const r = {};
    for (const a of el.attributes) r['@' + a.name] = a.value;
    for (const c of el.children) r[c.tagName] = c.textContent.trim();
    if (!el.children.length && !el.attributes.length) r.value = el.textContent.trim();
    return r;
  };
  if (kids.length && kids.every((k) => k.children.length || k.attributes.length)) return kids.map(rowFromEl);
  return [rowFromEl(root)];
}

/** Таблица(ы): { sheets: [{ name, rows }], raw } — у книг Excel листов может быть несколько. */
const NUM_CELLS = Symbol('числовые ячейки строки');
// книги, которые читает SheetJS (Numbers — Apple, ET — WPS, DBF — базы dBase/1С, FODS — плоский OpenDocument)
const SHEETS = ['xlsx', 'xls', 'ods', 'xlsm', 'xlsb', 'numbers', 'fods', 'dbf', 'et', 'xltx', 'xltm', 'slk', 'sylk', 'dif', 'wk1', 'wk3', 'wks', 'qpw'];
async function parseData(file, ext) {
  if (SHEETS.includes(ext)) {
    await loadLib('xlsx');
    const buf = await file.arrayBuffer();
    // XLSX и ODS — это ZIP-архивы: без подписи «PK» файл повреждён или переименован из другого формата
    const h = new Uint8Array(buf, 0, Math.min(4, buf.byteLength));
    if (['xlsx', 'ods', 'xlsm', 'xlsb', 'xltx', 'xltm'].includes(ext) && !(h[0] === 0x50 && h[1] === 0x4B)) throw new Error(`Файл повреждён или это не настоящая таблица ${ext.toUpperCase()}.`);
    const wb = await readSheetBook(file, ext, { cellDates: true, dateNF: 'dd\\.mm\\.yyyy' });
    const sheets = wb.SheetNames.map((name) => {
      // sheet_to_json обходит каждую клетку диапазона: сужаем его до настоящих ячеек, а «ячейки по углам листа»
      // (миллиарды пустых клеток) не разбираем — иначе страница зависает
      const ws = wb.Sheets[name];
      if (ws && ws['!ref']) {
        let r1 = -1, c1 = -1;
        for (const a in ws) { if (a[0] === '!') continue; const d = XLSX.utils.decode_cell(a); if (d.r > r1) r1 = d.r; if (d.c > c1) c1 = d.c; }
        const rg = XLSX.utils.decode_range(ws['!ref']);
        rg.e.r = Math.min(rg.e.r, Math.max(r1, rg.s.r)); rg.e.c = Math.min(rg.e.c, Math.max(c1, rg.s.c));
        ws['!ref'] = XLSX.utils.encode_range(rg);
        if ((rg.e.r - rg.s.r + 1) * (rg.e.c - rg.s.c + 1) > (IS_PHONE ? 4e6 : 2e7)) throw new Error(`Лист «${name}» слишком большой: в нём миллионы пустых клеток между данными.`);
      }
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { defval: '', raw: false, dateNF: 'dd\\.mm\\.yyyy' });
      // какие ячейки — числа (текст «1.10» в CSV с «;» менять нельзя, число — нужно)
      XLSX.utils.sheet_to_json(wb.Sheets[name], { defval: '', raw: true }).forEach((r, i) => {
        if (rows[i]) Object.defineProperty(rows[i], NUM_CELLS, { value: new Set(Object.keys(r).filter((k) => typeof r[k] === 'number')) });
      });
      return { name, rows };
    });
    const filled = sheets.filter((s) => s.rows.length);
    const raw = filled.length > 1 ? Object.fromEntries(filled.map((s) => [s.name, s.rows])) : (filled[0] || sheets[0]).rows;
    return { sheets, raw };
  }
  const one = await parseFlatData(file, ext);
  return { sheets: [{ name: 'Лист1', rows: one.rows }], raw: one.raw, delim: one.delim };
}

async function parseFlatData(file, ext) {
  const text = await readText(file);
  if (ext === 'csv' || ext === 'tsv') {
    const delim = ext === 'tsv' ? '\t' : detectDelimiter(text);
    const rows = parseCSV(text, delim);
    return { rows, raw: rows, delim };
  }
  if (ext === 'json') {
    let raw;
    try { raw = JSON.parse(text.replace(/^﻿/, '')); } catch (e) { throw new Error('Некорректный JSON: ' + e.message); }
    return { raw, rows: toRows(raw) };
  }
  if (ext === 'yaml' || ext === 'yml') {
    await loadLib('yaml');
    const raw = jsyaml.load(text);
    return { raw, rows: toRows(raw) };
  }
  if (ext === 'xml') {
    const rows = parseXML(text);
    return { rows, raw: rows };
  }
  if (ext === 'vcf' || ext === 'vcard') { const rows = parseVcf(text); return { rows, raw: rows }; }
  if (ext === 'ics') { const rows = parseIcs(text); return { rows, raw: rows }; }
  if (ext === 'ndjson' || ext === 'jsonl') { const rows = parseNdjson(text); return { rows, raw: rows }; }
  throw new Error('Неизвестный формат данных.');
}

/**
 * CSV → Excel: столбцы с числами становятся числовыми (формулы их считают). Столбец остаётся текстом, если в нём
 * есть коды: ведущий ноль (007), телефон, номер счёта (от 10 цифр подряд), число вперемешку с буквами.
 * Возвращает { rows, formats: { столбец: формат числа } }.
 */
function typedRows(rows, delim) {
  const formats = {}, conv = {};
  for (const col of columnsOf(rows)) {
    const vals = rows.map((r) => String(r[col] ?? '').trim()).filter(Boolean);
    const nums = new Map();
    let dec = 0, minDec = 99, tailZero = false, comma = false, dot = false, group = false, ok = true;
    for (const v of vals) {
      if (!/\d/.test(v)) continue; // «Итого», «н/д», прочерк
      const m = v.replace(/^[−–]/, '-').match(/^(-?)(\d+|\d{1,3}(?:[ \u00a0\u202f]\d{3})+)(?:([.,])(\d+))?$/);
      const int = m && m[2].replace(/\D/g, '');
      // «1,234» при разделителе-запятой — непонятно, тысячи это или дробь
      if (!m || /^0\d/.test(int) || (!m[3] && int === m[2] && int.length >= 10) || int.length + (m[4] || '').length > 15 || (m[3] === ',' && delim !== ';' && m[4].length === 3)) { ok = false; break; }
      if (m[3] === ',') comma = true;
      if (m[3] === '.') dot = true;
      if (int !== m[2]) group = true;
      dec = Math.max(dec, (m[4] || '').length);
      if (m[4]) { minDec = Math.min(minDec, m[4].length); if (m[4].endsWith('0')) tailZero = true; }
      nums.set(v, +(m[1] + int + (m[4] ? '.' + m[4] : '')));
    }
    // «1.1, 1.2 … 1.10» — номера пунктов, а не дроби
    if (!ok || !nums.size || (comma && dot) || (dot && tailZero && minDec < dec)) continue;
    conv[col] = nums;
    if (dec || group) formats[col] = (group ? '#,##0' : '0') + (dec ? '.' + '0'.repeat(dec) : '');
  }
  return { rows: rows.map((r) => { const o = { ...r }; for (const c in conv) { const n = conv[c].get(String(r[c] ?? '').trim()); if (n !== undefined) o[c] = n; } return o; }), formats };
}

/** Число для русского Excel: без разделителя тысяч, дробь через запятую («1,234.5» → «1234,5») */
const commaDecimal = (v) => (/\de[+-]?\d/i.test(String(v)) ? v : String(v).replace(/(\d),(?=\d)/g, '$1').replace(/(\d)\.(?=\d)/, '$1,'));

function columnsOf(rows) {
  const cols = [];
  const seen = new Set();
  for (const r of rows) for (const k of Object.keys(r)) if (!seen.has(k)) { seen.add(k); cols.push(k); }
  return cols;
}

function toDelimited(rows, d, fix) {
  const cols = columnsOf(rows);
  const cell = (v) => {
    const s = v === null || v === undefined ? '' : String(v);
    return /["\r\n]/.test(s) || s.includes(d) ? '"' + s.replace(/"/g, '""') + '"' : s;
  };
  return [cols.map(cell).join(d), ...rows.map((r) => cols.map((c) => cell(fix ? fix(r, c, r[c]) : r[c])).join(d))].join('\r\n');
}

function xmlTag(name) {
  let t = String(name).replace(/[^\p{L}\p{N}_.-]/gu, '_');
  if (!/^[\p{L}_]/u.test(t)) t = '_' + t;
  return t;
}

function xmlRows(rows, indent) {
  const cols = columnsOf(rows);
  return rows.map((r) =>
    `${indent}<row>\n` + cols.map((c) => `${indent}  <${xmlTag(c)}>${escapeXml(r[c] ?? '')}</${xmlTag(c)}>`).join('\n') + `\n${indent}</row>`
  ).join('\n');
}

function htmlTable(rows) {
  const cols = columnsOf(rows);
  return '<table>\n<thead><tr>' + cols.map((c) => `<th>${escapeHtml(c)}</th>`).join('') + '</tr></thead>\n<tbody>\n' +
    rows.map((r) => '<tr>' + cols.map((c) => `<td>${escapeHtml(r[c] ?? '')}</td>`).join('') + '</tr>').join('\n') +
    '\n</tbody>\n</table>';
}

function mdTable(rows) {
  const cols = columnsOf(rows);
  const esc = (v) => String(v ?? '').replace(/\|/g, '\\|').replace(/\r?\n/g, '<br>');
  return `| ${cols.map(esc).join(' | ')} |\n| ${cols.map(() => '---').join(' | ')} |\n` +
    rows.map((r) => `| ${cols.map((c) => esc(r[c])).join(' | ')} |`).join('\n') + '\n';
}

/** Таблица с одной записью и множеством полей удобнее «вертикально»: Поле | Значение */
function docTable(rows) {
  const cols = columnsOf(rows);
  if (rows.length === 1 && cols.length > 6) {
    return '<table><thead><tr><th>Поле</th><th>Значение</th></tr></thead><tbody>' +
      cols.map((c) => `<tr><td><b>${escapeHtml(c)}</b></td><td>${escapeHtml(rows[0][c] ?? '')}</td></tr>`).join('') + '</tbody></table>';
  }
  return htmlTable(rows);
}

/** XML, который не является списком однотипных записей, показываем деревом (как документ) */
function xmlIsTabular(doc) {
  const kids = [...doc.documentElement.children];
  if (kids.length < 2) return false;
  const tag = kids[0].tagName;
  return kids.every((k) => k.tagName === tag && [...k.children].every((c) => c.children.length === 0));
}

function xmlTreeHtml(el) {
  const attrs = [...el.attributes].map((a) => `<i>${escapeHtml(a.name)}</i>=«${escapeHtml(a.value)}»`).join(', ');
  const kids = [...el.children];
  const text = kids.length ? '' : el.textContent.trim();
  const head = `<b>${escapeHtml(el.tagName)}</b>${attrs ? ` (${attrs})` : ''}${text ? ': ' + escapeHtml(text) : ''}`;
  return `<li>${head}${kids.length ? '<ul>' + kids.map(xmlTreeHtml).join('') + '</ul>' : ''}</li>`;
}

async function convertData(file, ext, target, opts = {}) {
  const { sheets, raw, delim } = await parseData(file, ext);
  const filled = sheets.filter((s) => s.rows.length);
  const many = filled.length > 1;
  const list = filled.length ? filled : sheets.slice(0, 1);
  const title = baseOf(file.name);
  let text;

  // XLSX → PDF: вёрстка как в Excel (ширины, объединения, границы, заливка, шрифты)
  // (XLSM, XLTX, XLTM устроены так же; огромные листы — сразу простой таблицей ниже, вёрстка шла бы минутами)
  if (['xlsx', 'xlsm', 'xltx', 'xltm'].includes(ext) && target === 'pdf' && typeof xlsxToPdf === 'function' && list.reduce((n, sh) => n + sh.rows.length, 0) <= 20000) {
    try {
      const { blob, skipped } = await xlsxToPdf(file, () => {});
      return skipped ? { blob, ext: 'pdf', warn: '⚠ часть рисунков листа не перенесена (фигуры, картинки редких форматов)' } : blob;
    } catch (e) { console.warn('Вёрстка XLSX не удалась, делаю простую таблицу:', e); }
  }

  // таблица → картинка: сначала PDF, затем его страницы
  if (target === 'png' || target === 'jpg') {
    const pdf = await convertData(file, ext, 'pdf', opts);
    return pagesToImages(new File([pdf.blob || pdf], `${title}.pdf`), 'pdf', target, opts, () => {}, () => {});
  }

  // большие таблицы → PDF напрямую (тысячи строк универсальная вёрстка собирает минутами)
  if (target === 'pdf' && ext !== 'xml' && list.reduce((n, sh) => n + sh.rows.length, 0) > 1500) return tableToPdfFast(list, title);

  // Таблицы, JSON, XML → PDF / Word
  if (target === 'pdf' || target === 'docx') {
    let html, wide = 0;
    const xmlDoc = ext === 'xml' ? new DOMParser().parseFromString(await readText(file), 'application/xml') : null;
    if (xmlDoc && !xmlIsTabular(xmlDoc)) {
      html = `<h1>${escapeHtml(title)}</h1><ul>${xmlTreeHtml(xmlDoc.documentElement)}</ul>`;
    } else {
      html = list.map((s) => {
        wide = Math.max(wide, s.rows.length === 1 ? 2 : columnsOf(s.rows).length);
        return (many ? `<h2>${escapeHtml(s.name)}</h2>` : `<h1>${escapeHtml(title)}</h1>`) + docTable(s.rows);
      }).join('<hr>');
    }
    if (target === 'docx') return htmlToDocx(html);
    // широкие таблицы — альбомный лист и шрифт помельче
    return htmlToPdfText(html, title, { landscape: wide > 5, fontSize: wide > 9 ? 7 : wide > 6 ? 9 : 10 });
  }

  switch (target) {
    case 'json': text = JSON.stringify(raw, null, 2); break;
    case 'ndjson': text = list.flatMap((s) => s.rows).map((r) => JSON.stringify(r)).join('\n') + '\n'; break;
    case 'sql': text = rowsToSql(list, title); break;
    case 'vcf': text = rowsToVcf(list.flatMap((s) => s.rows)); break;
    case 'ics': text = rowsToIcs(list.flatMap((s) => s.rows)); break;
    case 'yaml': await loadLib('yaml'); text = jsyaml.dump(raw, { lineWidth: -1 }); break;
    case 'csv': case 'tsv': {
      const sep = opts.csvSep === ';' ? ';' : ',';
      const make = (rows) => (target === 'csv' ? '﻿' + toDelimited(rows, sep, sep === ';' && ((r, c, v) => (typeof v === 'number' || (r[NUM_CELLS] && r[NUM_CELLS].has(c)) ? commaDecimal(v) : v))) : toDelimited(rows, '\t'));
      if (!many) { text = make(list[0].rows); break; }
      // CSV не умеет листы — каждый лист отдельным файлом в ZIP
      await loadLib('jszip');
      const zip = new JSZip();
      for (const s of list) zip.file(`${s.name.replace(/[\\/:*?"<>|]/g, '_')}.${target}`, make(s.rows));
      return { blob: await zip.generateAsync({ type: 'blob' }), ext: 'zip', note: `${list.length} листа(ов) в ZIP` };
    }
    case 'xml':
      text = '<?xml version="1.0" encoding="UTF-8"?>\n' + (many
        ? '<workbook>\n' + list.map((s) => `  <sheet name="${escapeXml(s.name)}">\n${xmlRows(s.rows, '    ')}\n  </sheet>`).join('\n') + '\n</workbook>\n'
        : '<rows>\n' + xmlRows(list[0].rows, '  ') + '\n</rows>\n');
      break;
    case 'html':
      text = htmlPage(baseOf(file.name), list.map((s) => (many ? `<h2>${escapeHtml(s.name)}</h2>\n` : '') + htmlTable(s.rows)).join('\n'));
      break;
    case 'md':
      text = list.map((s) => (many ? `## ${s.name}\n\n` : '') + mdTable(s.rows)).join('\n');
      break;
    case 'xlsx': case 'ods': case 'xls': case 'xlsb': case 'fods': case 'dbf': case 'slk': case 'dif': {
      // Excel/OpenDocument → другая таблица: книга целиком (формулы, объединения, листы)
      if (SHEETS.includes(ext)) return spreadsheetToSpreadsheet(file, target);
      await loadLib('xlsx');
      const wb = XLSX.utils.book_new();
      for (const s of sheets) {
        const name = s.name.replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || 'Лист';
        const { rows, formats } = delim ? typedRows(s.rows, delim) : { rows: s.rows, formats: {} };
        const cols = columnsOf(s.rows);
        const ws = XLSX.utils.json_to_sheet(rows, { header: cols });
        cols.forEach((col, c) => {
          if (formats[col]) for (let r = 1; r <= rows.length; r++) { const x = ws[XLSX.utils.encode_cell({ r, c })]; if (x && x.t === 'n') x.z = formats[col]; }
        });
        XLSX.utils.book_append_sheet(wb, ws, name);
      }
      if (target === 'dbf') dbfHeaders(wb);
      return new Blob([writeSheetBook(wb, { xls: 'biff8', slk: 'sylk' }[target] || target, { codepage: 1251 })], { type: MIME[target] || 'application/octet-stream' });
    }
  }
  return new Blob([text], { type: MIME[target] });
}

/* ============================= OCR ============================= */

let ocrWorkerPromise = null;
let ocrLogger = null;
// нужен только текст: без hOCR, TSV и дерева букв распознаватель и страница работают заметно быстрее
const OCR_TEXT_ONLY = { text: true, blocks: true, hocr: false, tsv: false }; // blocks — места строк, по времени бесплатно
function createOcrWorker(log = true) {
  return (async () => {
    await loadLib('tesseract');
    const w = await Tesseract.createWorker(['rus', 'eng'], 1, {
      logger: log ? (m) => ocrLogger && ocrLogger(m) : () => {},
      workerPath: vendorUrl('npm/tesseract.js@7.0.0/dist/worker.min.js'),
      corePath: vendorUrl('npm/tesseract.js-core@7.0.0'),
      langPath: vendorUrl('tessdata'),
    });
    // разбор страницы «авто»: колонки скана читаются по очереди, а не строка левой + строка правой
    await w.setParameters({ tessedit_pageseg_mode: '3' });
    // учёт работы: распознаватели держат сотни МБ — после 2 минут простоя закрываем все
    const rec = w.recognize.bind(w);
    // картинка передаётся серой и несжатой: распознаватель всё равно работает с яркостью, а сжатие в PNG и обратно — лишнее время
    w.recognize = async (img, ...a) => { ocrBusy++; clearTimeout(ocrIdle); try { return await rec(img instanceof HTMLCanvasElement ? grayPgm(img) : img, ...a); } finally { ocrBusy--; ocrIdleLater(); } };
    ocrIdleLater();
    return w;
  })();
}
/** Холст → серая картинка PGM */
function grayPgm(canvas) {
  const { w, h, lum } = canvasLum(canvas);
  return new Blob([`P5\n${w} ${h}\n255\n`, lum]);
}
let ocrBusy = 0, ocrIdle = null;
function ocrIdleLater() {
  clearTimeout(ocrIdle);
  ocrIdle = setTimeout(async () => {
    if (ocrBusy) return;
    const all = [ocrWorkerPromise, ...ocrExtraWorkers];
    ocrWorkerPromise = null; ocrExtraWorkers.length = 0;
    for (const p of all) if (p) p.then((w) => w && w.terminate()).catch(() => {});
  }, 120000);
}
function getOcrWorker() {
  ocrIdleLater(); // взяли распознаватель — отсчёт простоя заново
  if (!ocrWorkerPromise) {
    ocrWorkerPromise = createOcrWorker().catch((e) => {
      ocrWorkerPromise = null;
      throw new Error('Не удалось запустить распознавание текста: ' + (e.message || e));
    });
  }
  return ocrWorkerPromise;
}

/* Многостраничные сканы: несколько распознавателей работают одновременно (по ядрам процессора) */
const OCR_POOL_SIZE = IS_IOS ? 1 : Math.max(1, Math.min(IS_PHONE ? 2 : 4, Math.floor((navigator.hardwareConcurrency || 2) / 2)));
const ocrExtraWorkers = [];
async function ocrRunner(pagesNeeded = 2) {
  const want = Math.min(OCR_POOL_SIZE, Math.max(1, pagesNeeded));
  const main = await getOcrWorker();
  while (ocrExtraWorkers.length < want - 1) ocrExtraWorkers.push(createOcrWorker(false).catch(() => null));
  const ws = [main, ...(await Promise.all(ocrExtraWorkers.slice(0, want - 1))).filter(Boolean)];
  const free = [...ws], waiting = [];
  const acquire = () => (free.length ? Promise.resolve(free.pop()) : new Promise((r) => waiting.push(r)));
  const release = (w) => (waiting.length ? waiting.shift()(w) : free.push(w));
  let growing = false;
  return {
    size: ws.length,
    async run(fn) { const w = await acquire(); try { return await fn(w); } finally { release(w); } },
    /** сканов оказалось много — в фоне добавляем распознаватели, работа не ждёт их загрузки */
    grow() {
      if (growing || ws.length >= OCR_POOL_SIZE) return;
      growing = true;
      while (ocrExtraWorkers.length < OCR_POOL_SIZE - 1) ocrExtraWorkers.push(createOcrWorker(false).catch(() => null));
      for (const p of ocrExtraWorkers.slice(ws.length - 1, OCR_POOL_SIZE - 1)) {
        p.then((w) => { if (w && !ws.includes(w)) { ws.push(w); release(w); } });
      }
    },
  };
}

/** Упорядоченная параллельная обработка: submit(i, promise) и flush по порядку; в работе не больше limit задач */
function orderedPipe(limit, onReady) {
  const pending = new Map(), settled = new Set();
  let next = 0, chain = Promise.resolve();
  // выдаёт по порядку только уже готовые результаты: submit не ждёт первую страницу,
  // поэтому распознаватели работают одновременно (раньше страницы шли строго по одной)
  const flush = () => {
    chain = chain.then(async () => {
      while (pending.has(next) && settled.has(next)) {
        const v = await pending.get(next);
        pending.delete(next); settled.delete(next);
        await onReady(next, v);
        next++;
      }
    });
    return chain;
  };
  const add = (i, promise) => {
    pending.set(i, promise);
    const mark = () => { settled.add(i); flush().catch(() => {}); }; // ошибку покажут submit/done
    promise.then(mark, mark);
  };
  const waitHead = async () => {
    if (!pending.has(next)) throw new Error('Внутренняя ошибка очереди страниц.'); // пропуск номера — иначе вечное ожидание
    await pending.get(next).catch(() => {}); await flush();
  };
  return {
    async submit(i, promise) {
      add(i, promise);
      while (pending.size > limit) await waitHead();
      await chain; // уже случившаяся ошибка — сразу
    },
    skip(i, value) { add(i, Promise.resolve(value)); },
    async done() { while (pending.size) await waitHead(); await chain; },
  };
}

async function ocrCanvas(canvas, onStatus, onFraction) {
  if (!ocrWorkerPromise) onStatus('Загрузка модуля распознавания текста (один раз, ~20 МБ)…');
  const worker = await getOcrWorker();
  ocrLogger = (m) => { if (m.status === 'recognizing text') onFraction(m.progress); };
  try {
    const { data } = await worker.recognize(canvas, {}, OCR_TEXT_ONLY);
    return ocrPageText(data);
  } finally {
    ocrLogger = null;
  }
}

/**
 * Страница-скан в PDF: картинка на всю страницу, поверх — невидимый распознанный текст на тех же местах.
 * worker = null — без распознавания. size — { width, height } в pt, иначе A4 по ширине.
 */
async function addScanPage(out, font, c, worker, size, onFrac = () => {}, preData = null) {
  let data = preData;
  if (worker && !data) {
    ocrLogger = (m) => { if (m.status === 'recognizing text') onFrac(m.progress); };
    try { ({ data } = await worker.recognize(c, {}, { text: true, blocks: true, hocr: false, tsv: false })); } finally { ocrLogger = null; }
  }
  const wPt = size ? size.width : 595.28, hPt = size ? size.height : wPt * c.height / c.width;
  const k = wPt / c.width;
  const jpg = await out.embedJpg(await (await canvasToBlob(c, 'image/jpeg', 0.85)).arrayBuffer());
  const page = out.addPage([wPt, hPt]);
  page.drawImage(jpg, { x: 0, y: 0, width: wPt, height: hPt });
  if (!data || !font) return page;
  const words = data.words || (data.blocks || []).flatMap((b) => b.paragraphs.flatMap((p) => p.lines.flatMap((l) => l.words)));
  for (const w of words) {
    const t = (w.text || '').trim();
    if (!t || w.confidence < 20) continue;
    const { x0, x1, y0, y1 } = w.bbox;
    const bw = (x1 - x0) * k, bh = (y1 - y0) * k;
    if (bw <= 0 || bh <= 0) continue;
    let sz = bh * 0.95;
    try { const w1 = font.widthOfTextAtSize(t, 1); if (w1 > 0) sz = Math.min(sz * 1.3, bw / w1); } catch { continue; }
    try { page.drawText(t, { x: x0 * k, y: hPt - y1 * k + bh * 0.15, size: Math.max(1, sz), font, opacity: 0 }); } catch { /* символ не из шрифта */ }
  }
  return page;
}

/**
 * «PDF с поиском»: сканы и фото → PDF, в котором текст можно искать, выделять и копировать.
 * Страница — картинка, поверх неё невидимый распознанный текст на тех же местах.
 * У PDF страницы, где текст уже есть, копируются без изменений.
 */
async function searchablePdf(file, ext, onProgress, onStatus) {
  const { PDFDocument } = await getPdfLib();
  const out = await PDFDocument.create();
  const font = await embedCyrFont(out);
  let srcDoc = null;
  if (ext === 'pdf') srcDoc = await loadPdfLibDoc(new Uint8Array(await file.arrayBuffer()));
  // источники страниц: { canvas(), wPt, hPt, keep }
  const pages = [];
  if (ext === 'pdf' || ext === 'djvu') {
    for await (const pg of pagesOf(file, ext, { keepOpen: true })) pages.push(pg);
  } else if (ext === 'tiff') {
    for (const c of await tiffCanvases(file)) pages.push({ canvas: () => c });
  } else {
    const src = await imageSource(file, ext);
    const { img, url } = await loadImage(src);
    const c = document.createElement('canvas');
    // мелкие снимки увеличиваем: распознавание точнее примерно от 1500 точек по ширине
    const k = Math.min(3, Math.max(1, 1600 / Math.max(img.naturalWidth, 1)));
    c.width = Math.round(img.naturalWidth * k); c.height = Math.round(img.naturalHeight * k);
    const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0, c.width, c.height);
    URL.revokeObjectURL(url);
    pages.push({ canvas: () => c });
  }
  let recognized = 0, doneCount = 0;
  try { // документ pdf.js открыт до конца (keepOpen) — закрываем и при ошибке
  const need = pages.filter((pg) => !(srcDoc && pg.text && pg.text.replace(/\s/g, '').length >= 10)).length;
  const runner = need ? await ocrRunner(need) : null;
  // страницы распознаются параллельно, а в PDF добавляются строго по порядку
  const pipe = orderedPipe(runner ? runner.size + 1 : 1, async (i, v) => {
    if (v.copy) { const [copy] = await out.copyPages(srcDoc, [i]); out.addPage(copy); }
    else { await addScanPage(out, font, v.c, null, v.size, () => {}, v.data); v.c.width = v.c.height = 0; recognized++; }
    onProgress(++doneCount / pages.length);
    onStatus(`Распознавание текста: готово ${doneCount} из ${pages.length}…`);
  });
  for (let i = 0; i < pages.length; i++) {
    const pg = pages[i];
    // страница PDF уже с текстом — переносим как есть
    if (srcDoc && pg.text && pg.text.replace(/\s/g, '').length >= 10) { pipe.skip(i, { copy: true }); continue; }
    const c = await pg.canvas();
    // размер страницы: как у исходного PDF, иначе A4 по ширине картинки
    // ширина листа с учётом поворота (/Rotate): картинку pdf.js рисует уже повёрнутой
    const size = srcDoc ? (pg.pageW ? { width: pg.pageW, height: pg.pageW * c.height / c.width } : srcDoc.getPage(i).getSize()) : null;
    await pipe.submit(i, runner.run((w) => w.recognize(c, {}, { text: true, blocks: true, hocr: false, tsv: false })).then(({ data }) => ({ c, size, data })));
  }
  await pipe.done();
  } finally {
    if (pages[0] && pages[0].closeDoc) pages[0].closeDoc();
  }
  out.setProducer('BullConvert');
  const bytes = await out.save();
  return { blob: new Blob([bytes], { type: 'application/pdf' }), ext: 'pdf', note: recognized ? `распознано стр.: ${recognized}` : 'текст уже был' };
}

/* ======================= Страницы PDF и DjVu ======================= */

let pdfJsReady = null;
function getPdfJs() {
  if (!pdfJsReady) {
    pdfJsReady = loadPdfJs();
    pdfJsReady.catch(() => { pdfJsReady = null; });
  }
  return pdfJsReady;
}

/**
 * Выполняется внутри потока pdf.js (передаётся туда текстом, поэтому не обращается ни к чему снаружи).
 * Скан из маленькой картинки и огромной маски букв (1 бит на точку) → out: RGBA w×h, каждая точка — среднее своего квадрата.
 * pdf.js перебирает маску по одной точке; она почти вся пустая, поэтому пустое пропускаем байтами. Результат тот же.
 * false — случай другой, считает pdf.js.
 */
async function pdfMaskedScan(pic, out, w, h) {
  const { mask, width: pw, height: ph, drawWidth: mw, drawHeight: mh, numComps, bpc } = pic;
  if (pic.smask || !mask || Array.isArray(mask) || mask.bpc !== 1 || mask.numComps !== 1 || mask.width !== mw || mask.height !== mh) return false;
  if (pw * ph > 4e6 || w * 2 > mw || h * 2 > mh || mw > w * 7) return false;
  const picLine = (pw * numComps * bpc + 7) >> 3, line = (mw + 7) >> 3;
  const bytes = await pic.getImageBytes(ph * picLine, { internal: true });
  const rows = Math.min(h, (bytes.length / picLine * h / ph) | 0);
  const comps = pic.getComponents(bytes);
  if (pic.needsDecode) pic.decodeBuffer(comps);
  const rgb = new Uint8ClampedArray(pw * ph * 3);
  pic.colorSpace.fillRgb(rgb, pw, ph, pw, ph, ph, bpc, comps, 0);
  const bits = await mask.getImageBytes(mh * line, { internal: true });
  const flip = mask.needsDecode ? 0 : 255; // после flip единица — точка видна
  const colX = new Uint32Array(mw), edge = new Uint32Array(w + 1);
  for (let x = 0; x < mw; x++) colX[x] = 3 * Math.floor(x * pw / mw);
  for (let x = 0; x <= w; x++) edge[x] = Math.floor(x * mw / w);
  const any = new Uint8Array(line); // есть ли видимые точки в этом байте хотя бы в одной строке квадрата
  for (let y = 0; y < rows; y++) {
    const y0 = Math.floor(y * mh / h), y1 = Math.floor((y + 1) * mh / h);
    any.fill(0);
    for (let q = y0; q < y1; q++) for (let b = 0, o = q * line; b < line; b++, o++) any[b] |= bits[o] ^ flip;
    for (let x = 0; x < w; x++) {
      const x0 = edge[x], x1 = edge[x + 1];
      if (!any[x0 >> 3] && !any[(x1 - 1) >> 3]) continue; // квадрат уже байта — двух концов достаточно
      let n = 0, r = 0, g = 0, b = 0;
      for (let q = y0; q < y1; q++) {
        const o = q * line, base = Math.floor(q * ph / mh) * pw * 3;
        for (let c = x0; c < x1; c++) {
          if (!((bits[o + (c >> 3)] ^ flip) & (128 >> (c & 7)))) continue;
          const t = base + colX[c];
          n++; r += rgb[t]; g += rgb[t + 1]; b += rgb[t + 2];
        }
      }
      if (!n) continue;
      const o = (y * w + x) * 4;
      out[o] = r / n; out[o + 1] = g / n; out[o + 2] = b / n; out[o + 3] = 255 * n / ((y1 - y0) * (x1 - x0));
    }
  }
  return true;
}

async function loadPdfJs() {
  let lib, worker = CDN.pdfjsWorker;
  try { lib = adaptPdfJs(await import(new URL(CDN.pdfjs, location.href).href)); }
  catch (e) {
    console.warn('pdf.js: старый браузер или нет связи, беру прежнюю версию', e);
    await loadLib('pdfjsOld');
    lib = window.pdfjsLib; worker = CDN.pdfjsOldWorker;
  }
  const res = await fetch(worker);
  if (!res.ok) throw new Error('Не удалось загрузить библиотеку «pdfjs». Обновите страницу.');
  // уменьшение скана с маской букв — нашим быстрым способом; в другой версии pdf.js этого места нет, и всё работает как в ней
  const slow = 'async _fillDownscaledRgba(e,t,n){', code = await res.text();
  const parts = code.includes(slow) ? [code.replace(slow, slow + 'if(await pdfMaskedScan(this,e,t,n).catch(()=>false))return;'), '\n', pdfMaskedScan.toString()] : [code];
  lib.GlobalWorkerOptions.workerSrc = URL.createObjectURL(new Blob(parts, { type: 'text/javascript' }));
  window.pdfjsLib = lib;
  return lib;
}

/**
 * Новая pdf.js отдаёт контуры и цвета страницы в другом виде. Чтобы разбор таблиц, линий и заливок
 * был один для обеих версий, список операций приводится к прежнему виду.
 */
function adaptPdfJs(lib) {
  const ready = new WeakMap(); // список операций pdf.js → приведённый
  const adaptPage = (page) => {
    const proto = Object.getPrototypeOf(page);
    if (proto.bcAdapted) return page;
    const original = proto.getOperatorList;
    proto.getOperatorList = async function (opt) {
      const ops = await original.call(this, opt);
      if (!ready.has(ops)) ready.set(ops, pdfOpsAsBefore(ops, lib.OPS));
      return ready.get(ops);
    };
    proto.bcAdapted = true;
    return page;
  };
  const adaptDoc = (doc, task) => {
    const getPage = doc.getPage.bind(doc);
    doc.getPage = (n) => getPage(n).then(adaptPage);
    doc.destroy = () => task.destroy();
    return doc;
  };
  const getDocument = (src) => {
    const task = lib.getDocument(src);
    return { promise: task.promise.then((doc) => adaptDoc(doc, task)), destroy: () => task.destroy() };
  };
  return { OPS: lib.OPS, Util: lib.Util, GlobalWorkerOptions: lib.GlobalWorkerOptions, PDFDataRangeTransport: lib.PDFDataRangeTransport, getDocument };
}

/** Контур новой pdf.js — числа подряд: 0 — начало, 1 — отрезок, 2 — кривая, 3 — квадратичная кривая, 4 — замкнуть */
function pdfOpsAsBefore(ops, OPS) {
  const fnArray = [], argsArray = [];
  const add = (f, a) => { fnArray.push(f); argsArray.push(a); };
  for (let i = 0; i < ops.fnArray.length; i++) {
    const f = ops.fnArray[i], a = ops.argsArray[i];
    if (f === OPS.setFillRGBColor && a && /^#[\da-f]{6}$/i.test(a[0])) {
      add(f, [1, 3, 5].map((k) => parseInt(a[0].slice(k, k + 2), 16)));
    } else if (f === OPS.constructPath) {
      const [paint, data] = a, d = data && data[0];
      if (d && typeof d.length === 'number') add(f, pdfPathAsBefore(d, OPS));
      add(paint, null);
    } else add(f, a);
  }
  return { fnArray, argsArray, lastChunk: ops.lastChunk };
}

function pdfPathAsBefore(d, OPS) {
  const sub = [], coords = [];
  for (let i = 0; i < d.length;) {
    // четыре угла со сторонами вдоль осей и замыкание — прямоугольник
    if (d[i] === 0 && d[i + 3] === 1 && d[i + 6] === 1 && d[i + 9] === 1 && d[i + 12] === 4) {
      const [x0, y0, x1, y1, x2, y2, x3, y3] = [1, 2, 4, 5, 7, 8, 10, 11].map((k) => d[i + k]);
      if ((y0 === y1 && x1 === x2 && y2 === y3 && x3 === x0) || (x0 === x1 && y1 === y2 && x2 === x3 && y3 === y0)) {
        sub.push(OPS.rectangle); coords.push(x0, y0, x2 - x0, y2 - y0);
        i += 13;
        continue;
      }
    }
    const op = d[i++];
    if (op === 4) { sub.push(OPS.closePath); continue; }
    const n = op === 2 ? 6 : op === 3 ? 4 : 2;
    sub.push(op === 0 ? OPS.moveTo : op === 1 ? OPS.lineTo : op === 2 ? OPS.curveTo : OPS.curveTo2);
    for (let k = 0; k < n; k++) coords.push(d[i++]);
  }
  return [sub, coords];
}

async function renderPdfPage(page, targetWidth) {
  const base = page.getViewport({ scale: 1 });
  // большие листы (чертежи А0 и т. п.) уменьшаются ровно настолько, чтобы браузер смог их нарисовать
  const viewport = page.getViewport({ scale: canvasFit(base.width, base.height, Math.min(4, targetWidth / base.width)) });
  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(viewport.width);
  canvas.height = Math.ceil(viewport.height);
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  // intent 'print' — без requestAnimationFrame, иначе в фоновой вкладке отрисовка замирает
  await page.render({ canvasContext: ctx, viewport, intent: 'print' }).promise;
  try { page.cleanup(); } catch { /* освобождаем память страницы */ }
  return canvas;
}

/** Часть страницы (m — рамка в pt от верхнего левого угла) в масштабе k: фото в родном размере, со всем, что нарисовано поверх */
async function renderPdfRegion(page, m, k) {
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(m.w * k)); canvas.height = Math.max(1, Math.round(m.h * k));
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvasContext: ctx, viewport: page.getViewport({ scale: k, offsetX: -m.x * k, offsetY: -m.y * k }), intent: 'print' }).promise;
  return canvas;
}

/** Картинки страниц для DOCX — отдельными файлами: сотни фото одной строкой HTML не помещаются в память браузера */
function stashImages(html, images) {
  if (!images) return html;
  return html.replace(/src="data:(image\/(?:png|jpeg));base64,([^"]*)"/g, (_, type, b64) => stashImage(new Blob([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], { type }), images));
}
/** Фото страницы PDF → атрибут для <img>. 0,95: на глаз как исходное; при 1,0 файл Word стал бы больше самого PDF */
async function pdfPhotoSrc(canvas, images) {
  const type = canvas.width * canvas.height > 400000 ? 'image/jpeg' : 'image/png';
  return images ? stashImage(await canvasToBlob(canvas, type, 0.95), images) : `src="${canvas.toDataURL(type, 0.9)}"`;
}
/** Фото документа вместе тяжелее исходного файла (из-за 95 %) — пересохраняем их чуть плотнее */
async function lightenImages(images, limit) {
  let sum = 0;
  for (const b of images.values()) sum += b.size;
  if (sum <= limit) return;
  for (const [id, b] of images) {
    if (b.type !== 'image/jpeg' || b.size < 30000) continue;
    try {
      const im = await createImageBitmap(b), c = document.createElement('canvas');
      c.width = im.width; c.height = im.height; c.getContext('2d').drawImage(im, 0, 0); im.close();
      const less = await canvasToBlob(c, 'image/jpeg', 0.88);
      c.width = c.height = 0;
      if (less.size < b.size) images.set(id, less);
    } catch { /* остаётся как было */ }
  }
}
function stashImage(blob, images) {
  const id = 'p' + (images.size + 1);
  images.set(id, blob);
  return `data-bcimg="${id}"`;
}

/** Ширина рисования страницы из одних картинок: не подробнее их самих, но и не мельче 1000 точек */
const nativeWidth = (page, native, width) => (native ? Math.min(width, Math.max(1000, Math.round(page.getViewport({ scale: 1 }).width * native))) : width);

/** Отрисовка страницы-скана на холст, из которого потом читаются пиксели (таблицы, рисунки) */
async function renderPdfPageOps(page, targetWidth) {
  const base = page.getViewport({ scale: 1 });
  const viewport = page.getViewport({ scale: canvasFit(base.width, base.height, Math.min(4, targetWidth / base.width)) });
  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(viewport.width);
  canvas.height = Math.ceil(viewport.height);
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvasContext: ctx, viewport, intent: 'print' }).promise;
  return { canvas };
}

const pageText = (content) => { let text = ''; for (const it of content.items) text += it.str + (it.hasEOL ? '\n' : ''); return text; };

/** Текст страницы PDF вместе с тем, что вписано в поля анкеты и в текстовые пометки: pdf.js отдаёт их отдельно */
async function pdfText(page) {
  const tc = await page.getTextContent();
  let notes = [];
  try { notes = await page.getAnnotations(); } catch { /* пометки не прочитались — остаётся сам текст */ }
  const items = [], font = 'bc-field';
  for (const a of notes) {
    if (a.hidden || a.password || (a.annotationFlags & 2)) continue;
    let v = '';
    if (a.subtype === 'Widget' && (a.fieldType === 'Tx' || a.fieldType === 'Ch')) v = [].concat(a.fieldValue ?? '').join(', ');
    else if (a.subtype === 'FreeText') v = (a.contentsObj && a.contentsObj.str) || '';
    const lines = String(v).split(/\r\n?|\n/).map((t) => t.trim());
    if (!lines.some(Boolean)) continue;
    const [x0, y0, x1, y1] = a.rect, turn = ((page.rotate % 360) + 360) % 360, side = turn % 180 !== 0;
    const w = side ? y1 - y0 : x1 - x0, h = side ? x1 - x0 : y1 - y0;
    const size = Math.max(4, (a.defaultAppearanceData && a.defaultAppearanceData.fontSize) || Math.min(12, h / lines.length * 0.7));
    lines.forEach((str, i) => {
      if (!str) return;
      const up = (lines.length > 1 ? h - size * (1.2 * i + 1) : (h - size) / 2) + size * 0.22; // от низа поля до строки
      const at = { 0: [size, 0, 0, size, x0 + 2, y0 + up], 90: [0, size, -size, 0, x1 - up, y0 + 2], 180: [-size, 0, 0, -size, x1 - 2, y1 - up], 270: [0, -size, size, 0, x0 + up, y1 - 2] }[turn];
      items.push({ str, dir: 'ltr', transform: at, width: Math.min(w, str.length * size * 0.5), height: size, fontName: font, hasEOL: true });
    });
  }
  if (!items.length) return tc;
  return { ...tc, items: [...tc.items, { str: '', dir: 'ltr', transform: items[0].transform, width: 0, height: 0, fontName: font, hasEOL: true }, ...items],
    styles: { ...tc.styles, [font]: { fontFamily: 'sans-serif', ascent: 0.9, descent: -0.2, vertical: false } } };
}

/**
 * Перебор страниц PDF: { index, total, canvas(), text, html() }.
 * parallel: разметка страниц (html) готовится заранее в нескольких потоках pdf.js —
 * каждый поток открывает свою копию документа, так тяжёлые сканы расшифровываются одновременно.
 */
async function* pdfPages(file, width = 1700, opt = {}) {
  const pdfjs = await getPdfJs();
  const lim = (typeof PERF_CONFIG !== 'undefined' && PERF_CONFIG.pdfReadThreads) || { reserveCores: 1, maxDesktop: 2, maxPhone: 2, maxPhoneBigFile: 1, bigFileMB: 50 };
  // большой файл каждый поток читает с диска сам и только нужными кусками; небольшой — своя копия в памяти
  const big = file.size > lim.bigFileMB * 1048576;
  const data = big ? null : new Uint8Array(await file.arrayBuffer());
  // файл перестал читаться (удалён, флешка вынута) — ошибка сразу, иначе pdf.js ждал бы кусок вечно
  let broken = null;
  const waiting = new Set();
  const fail = (e) => { broken = broken || Object.assign(e, { fileLost: true }); for (const rej of waiting) rej(broken); waiting.clear(); };
  const guard = (p) => (!big ? p : new Promise((res, rej) => {
    if (broken) { p.catch(() => {}); rej(broken); return; }
    waiting.add(rej);
    p.then(res, rej).finally(() => waiting.delete(rej));
  }));
  const open = async (extra) => {
    if (!big) return pdfjs.getDocument({ data: data.slice(), ...PDFJS_OPTS(), ...extra }).promise;
    const range = new pdfjs.PDFDataRangeTransport(file.size, null);
    range.requestDataRange = (a, b) => file.slice(a, b).arrayBuffer().then((buf) => range.onDataRange(a, new Uint8Array(buf)))
      .catch(() => fail(new Error('Файл перестал читаться: он перемещён, удалён или диск отключён. Добавьте его заново.')));
    const task = pdfjs.getDocument({ range, rangeChunkSize: 1 << 18, disableAutoFetch: true, disableStream: true, ...PDFJS_OPTS(), ...extra });
    try { return await guard(task.promise); }
    catch (e) { task.destroy().catch(() => {}); throw e; } // поток не остаётся висеть
  };
  const pdf = await open();
  const n = pdf.numPages;
  const most = IS_PHONE ? (big ? lim.maxPhoneBigFile : lim.maxPhone) : lim.maxDesktop;
  // opt.draw — нужны только картинки страниц: текст не разбираем; на телефоне рисуем не больше двух сразу (память)
  const K = (opt.parallel || opt.draw) && n > 3 && !IS_IOS ? Math.max(1, Math.min(opt.draw && IS_PHONE ? 2 : most, (navigator.hardwareConcurrency || 2) - lim.reserveCores)) : 1;
  const newState = () => ({ images: opt.images });
  const docs = [{ pdf, state: newState() }];
  const ahead = new Map();
  // доля страниц с текстовым слоем (по выборке): в таком документе страница без текста — обложка или рисунок, а не скан
  let textShare = 0;
  if (!opt.draw) try {
    const sample = [...new Set(Array.from({ length: Math.min(8, n) }, (_, i) => 1 + Math.round(i * (n - 1) / Math.max(1, Math.min(8, n) - 1))))];
    let withText = 0;
    for (const p of sample) { const pg = await guard(pdf.getPage(p)); if (pageText(await guard(pdfText(pg))).replace(/\s/g, '').length >= 50) withText++; }
    textShare = withText / sample.length;
  } catch { /* оценка не удалась — считаем документ сканом */ }
  try {
    for (let i = 1; i < K; i++) docs.push({ pdf: await open(), state: newState() });
    // В скане маска букв бывает в десятки раз подробнее листа, на котором её рисуют (35 млн точек, 140 МБ на страницу).
    // Когда уже ясно, что документ — скан, открываем его ещё раз с пределом на картинку: pdf.js уменьшает её при чтении.
    // Уменьшенная всё равно не мельче холста (он в масштабе 2, см. renderPdfPageOps), иначе — страница из полной копии.
    const LITE = 16e6;
    const litePage = async (d, p, page) => {
      const v = page.getViewport({ scale: 2 });
      if (v.width * v.height * 4 > LITE) return page;
      if (!d.lite) d.lite = open({ canvasMaxAreaInBytes: LITE * 4 }).catch(() => null);
      const lite = await d.lite;
      return lite ? lite.getPage(p) : page;
    };
    // страница p всегда обрабатывается в своём потоке: соседние страницы идут одновременно
    const htmlOf = (p) => {
      if (!ahead.has(p)) {
        const d = docs[p % K];
        ahead.set(p, guard((async () => {
          let page = await d.pdf.getPage(p);
          if (d.state.scan) page = await litePage(d, p, page);
          const content = await pdfText(page);
          // скан без текста распознаётся отдельно (OCR) — разметку не готовим
          if (pageText(content).replace(/\s/g, '').length < 10) return '';
          return pdfPageToHtml(page, content, d.state);
        })()));
        ahead.get(p).catch(() => {}); // ошибка дойдёт до того, кто ждёт эту страницу
      }
      return ahead.get(p);
    };
    // opt.dpi — для картинок: большие листы (чертежи А3…А0) рисуются не мельче dpi, а не всегда шириной width
    const widthOf = (pg) => (opt.dpi ? Math.max(width, pg.getViewport({ scale: 1 }).width * opt.dpi / 72) : width);
    const drawn = new Map();
    // картинки соседних страниц готовятся одновременно, каждая в своём потоке pdf.js; огромные листы — только по очереди
    const drawOf = (q) => {
      if (!drawn.has(q)) {
        drawn.set(q, guard((async () => {
          const pg = await docs[q % K].pdf.getPage(q), v = pg.getViewport({ scale: 1 }), w = nativeWidth(pg, (await pdfImageCover(pg)).native, widthOf(pg));
          return w * w * v.height / v.width > 12e6 ? null : renderPdfPage(pg, w);
        })()));
        drawn.get(q).catch(() => {}); // ошибка дойдёт до того, кто ждёт эту страницу
      }
      return drawn.get(q);
    };
    if (opt.draw) {
      for (let p = 1; p <= n; p++) {
        if (K > 1) for (let q = p; q <= Math.min(n, p + K - 1); q++) drawOf(q);
        const own = async () => { const page = await pdf.getPage(p); return renderPdfPage(page, nativeWidth(page, (await pdfImageCover(page)).native, widthOf(page))); };
        yield { index: p, total: n, canvas: async () => { const c = K > 1 ? await drawOf(p) : null; drawn.delete(p); return c || guard(own()); } };
      }
      return;
    }
    for (let p = 1; p <= n; p++) {
      const page = await guard(pdf.getPage(p));
      const content = await guard(pdfText(page));
      const text = pageText(content);
      if (K > 1) for (let q = p; q <= Math.min(n, p + K * 2 - 1); q++) htmlOf(q);
      yield {
        index: p, total: n, text, content, textShare, canvas: (native) => guard(renderPdfPage(page, nativeWidth(page, native, widthOf(page)))),
        pageW: page.getViewport({ scale: 1 }).width, imageCover: () => guard(pdfImageCover(page)), closeDoc: () => pdf.destroy().catch(() => {}),
        html: K > 1 ? () => htmlOf(p).finally(() => ahead.delete(p)) : () => guard(pdfPageToHtml(page, content, docs[0].state)),
      };
    }
  } finally {
    // поток pdf.js с документом закрываем всегда; keepOpen — страницы рисуются уже после цикла (PDF с поиском)
    for (const d of docs.slice(opt.keepOpen ? 1 : 0)) d.pdf.destroy().catch(() => {});
    for (const d of docs) if (d.lite) d.lite.then((q) => q && q.destroy()).catch(() => {});
  }
}

/**
 * Исправления текста, распознанного FineReader и другими OCR: буквы вразрядку
 * («А в т о р ы» → «Авторы», «Г О С Т» → «ГОСТ»), оторванная первая буква («П етербург» → «Петербург»).
 */
function fixOcrSpacing(s) {
  if (!/ /.test(s)) return s;
  const L = 'А-ЯЁа-яёA-Za-z';
  s = s.replace(new RegExp(`(?<![${L}])(?:[${L}] ){3,}[${L}](?![${L}])`, 'g'), (m) => m.replace(/ /g, ''));
  s = s.replace(/(?<![А-ЯЁа-яё])Г ?О ?С ?Т(?![А-ЯЁа-яё])/g, 'ГОСТ');
  // заглавная, которая сама словом не бывает, + остаток слова
  let hit = false;
  s = s.replace(/(?<![А-ЯЁа-яё])([БГДЖЗЙЛМНПРТФХЦЧШЩЭЮЕЁ]) ([а-яё]{2,})/g, (m, a, b) => { hit = true; return a + b; });
  // если в строке уже был такой разрыв — так же склеиваем и «С анкт», «И здательство»
  if (hit) s = s.replace(/(?<![А-ЯЁа-яё])([СВКОУИАЯ]) ([а-яё]{3,})/g, '$1$2');
  return s;
}

/**
 * Рисунки на странице-скане (текст распознан, а рисунок остался только на картинке страницы):
 * ищем крупные области «чернил» вне строк текста и таблиц. Возвращает рамки в pt.
 */
function scanFigures(px, k, els, tables, W, H) {
  const g = 3; // клетка сетки, pt
  const gw = Math.ceil(W / g), gh = Math.ceil(H / g);
  const { w: cw, h: ch, lum } = px, cnt = new Uint16Array(gw * gh), step = k * g;
  const col = Uint16Array.from({ length: cw }, (_, x) => Math.min(gw - 1, Math.floor(x / step)));
  for (let y = 0, p = 0; y < ch; y++) {
    const row = Math.min(gh - 1, Math.floor(y / step)) * gw;
    for (let x = 0; x < cw; x++, p++) if (lum[p] < 150) cnt[row + col[x]]++;
  }
  const ink = new Uint8Array(gw * gh);
  for (let i = 0; i < ink.length; i++) ink[i] = cnt[i] >= 2 ? 1 : 0;
  const clear = (x0, y0, x1, y1) => {
    for (let y = Math.max(0, Math.floor(y0 / g)); y <= Math.min(gh - 1, Math.floor(y1 / g)); y++)
      for (let x = Math.max(0, Math.floor(x0 / g)); x <= Math.min(gw - 1, Math.floor(x1 / g)); x++) ink[y * gw + x] = 0;
  };
  for (const e of els) if (e.str.trim() && e.w > 0) clear(e.x - 1, e.y - e.size * 0.9, e.x + e.w + 1, e.y + e.size * 0.3);
  for (const t of tables) clear(t.x0 - 2, t.y0 - 2, t.x1 + 2, t.y1 + 2);
  // связные области (с допуском в 2 клетки — подписи и штриховка не рвут рисунок)
  const seen = new Uint8Array(gw * gh), boxes = [];
  for (let s = 0; s < ink.length; s++) {
    if (!ink[s] || seen[s]) continue;
    const q = [s]; seen[s] = 1;
    let x0 = gw, y0 = gh, x1 = 0, y1 = 0, n = 0;
    while (q.length) {
      const c = q.pop(), cx = c % gw, cy = (c - cx) / gw;
      n++; if (cx < x0) x0 = cx; if (cx > x1) x1 = cx; if (cy < y0) y0 = cy; if (cy > y1) y1 = cy;
      for (let dy = -2; dy <= 2; dy++) for (let dx = -2; dx <= 2; dx++) {
        const nx = cx + dx, ny = cy + dy;
        if (nx < 0 || ny < 0 || nx >= gw || ny >= gh) continue;
        const j = ny * gw + nx;
        if (ink[j] && !seen[j]) { seen[j] = 1; q.push(j); }
      }
    }
    const bw = (x1 - x0 + 1) * g, bh = (y1 - y0 + 1) * g;
    // мелочь, линейки, рамка листа и тонкие полосы по краю скана — не рисунки
    if (bw < 30 || bh < 12 || n < 12 || bw * bh > W * H * 0.92 || (bw < 8 || bh < 8)) continue;
    if (bh < 15 && n < (bw / g) * 1.5) continue; // одна горизонтальная черта
    boxes.push({ x: Math.max(0, x0 * g - 3), y: Math.max(0, y0 * g - 3), w: Math.min(W, (x1 + 1) * g + 3) - Math.max(0, x0 * g - 3), h: Math.min(H, (y1 + 1) * g + 3) - Math.max(0, y0 * g - 3) });
  }
  // пересекающиеся рамки объединяем
  for (let changed = true; changed;) {
    changed = false;
    for (let i = 0; i < boxes.length && !changed; i++) for (let j = i + 1; j < boxes.length && !changed; j++) {
      const a = boxes[i], b = boxes[j];
      if (a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h) {
        const x = Math.min(a.x, b.x), y = Math.min(a.y, b.y);
        boxes[i] = { x, y, w: Math.max(a.x + a.w, b.x + b.w) - x, h: Math.max(a.y + a.h, b.y + b.h) - y };
        boxes.splice(j, 1); changed = true;
      }
    }
  }
  return boxes;
}

/**
 * Страница PDF с текстовым слоем → HTML с настоящей структурой: строки собираются в абзацы
 * (по межстрочным интервалам, отступам и концам строк), крупный текст — заголовки, жирный шрифт,
 * выравнивание по центру, списки, перенос слов, картинки на своих местах.
 */
/**
 * Таблицы с рамками на странице PDF: по линиям (тонкие прямоугольники и отрезки) строим сетку,
 * находим объединённые ячейки и раскладываем текст по ячейкам.
 * items — куски текста { str, x, y (сверху вниз, базовая линия), w, size, bold }.
 * Возвращает { tables: [{ x0, y0, x1, y1, rows: [[{ html, text, colspan, rowspan } | null]] }], rest: items вне таблиц }
 */
function pdfRuledTables(ops, H, items) {
  if (!ops) return { tables: [], rest: items };
  const { hs, vs } = pdfSegments(ops, H);
  return gridTables(hs, vs, items);
}

/** Линии страницы PDF (горизонтальные hs: {y,a,b}, вертикальные vs: {x,a,b}), координаты сверху вниз */
function pdfSegments(ops, H) {
  const OPS = pdfjsLib.OPS;
  const mul = (m, n) => [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3], m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]];
  const pt = (m, x, y) => [m[0] * x + m[2] * y + m[4], H - (m[1] * x + m[3] * y + m[5])];
  const hs = [], vs = [];
  const seg = (a, b) => {
    const [x0, y0] = a, [x1, y1] = b;
    if (Math.abs(y1 - y0) < 1.2 && Math.abs(x1 - x0) > 3) hs.push({ y: (y0 + y1) / 2, a: Math.min(x0, x1), b: Math.max(x0, x1) });
    else if (Math.abs(x1 - x0) < 1.2 && Math.abs(y1 - y0) > 3) vs.push({ x: (x0 + x1) / 2, a: Math.min(y0, y1), b: Math.max(y0, y1) });
  };
  let ctm = [1, 0, 0, 1, 0, 0];
  const stack = [];
  const STROKES = new Set([OPS.stroke, OPS.closeStroke, OPS.fillStroke, OPS.eoFillStroke, OPS.closeFillStroke, OPS.closeEOFillStroke]);
  const FILLS = new Set([OPS.fill, OPS.eoFill]);
  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i], args = ops.argsArray[i];
    if (fn === OPS.save) stack.push(ctm);
    else if (fn === OPS.restore) ctm = stack.pop() || ctm;
    else if (fn === OPS.transform) ctm = mul(ctm, args);
    else if (fn === OPS.paintFormXObjectBegin) { stack.push(ctm); if (args && args[0]) ctm = mul(ctm, args[0]); }
    else if (fn === OPS.paintFormXObjectEnd) ctm = stack.pop() || ctm;
    else if (fn === OPS.constructPath) {
      // команда рисования может идти не сразу: перед ней цвет, толщина, прозрачность
      let next = null;
      for (let j = i + 1; j < Math.min(ops.fnArray.length, i + 10); j++) {
        const f = ops.fnArray[j];
        if (STROKES.has(f) || FILLS.has(f) || f === OPS.endPath || f === OPS.constructPath) { next = f; break; }
      }
      const stroked = STROKES.has(next), filled = FILLS.has(next) || STROKES.has(next);
      if (!stroked && !filled) continue;
      const [sub, coords] = args;
      let k = 0, cur = null, start = null;
      for (const op of sub) {
        if (op === OPS.moveTo) { cur = start = pt(ctm, coords[k], coords[k + 1]); k += 2; }
        else if (op === OPS.lineTo) { const p = pt(ctm, coords[k], coords[k + 1]); k += 2; if (cur && stroked) seg(cur, p); cur = p; }
        else if (op === OPS.curveTo) { k += 6; cur = pt(ctm, coords[k - 2], coords[k - 1]); }
        else if (op === OPS.curveTo2 || op === OPS.curveTo3) { k += 4; cur = pt(ctm, coords[k - 2], coords[k - 1]); }
        else if (op === OPS.closePath) { if (cur && start && stroked) seg(cur, start); cur = start; }
        else if (op === OPS.rectangle) {
          const [x, y, w, h] = coords.slice(k, k + 4); k += 4;
          const p0 = pt(ctm, x, y), p1 = pt(ctm, x + w, y + h);
          const X0 = Math.min(p0[0], p1[0]), X1 = Math.max(p0[0], p1[0]), Y0 = Math.min(p0[1], p1[1]), Y1 = Math.max(p0[1], p1[1]);
          if (X1 - X0 <= 3 && Y1 - Y0 > 3) vs.push({ x: (X0 + X1) / 2, a: Y0, b: Y1 });       // тонкий прямоугольник — линия
          else if (Y1 - Y0 <= 3 && X1 - X0 > 3) hs.push({ y: (Y0 + Y1) / 2, a: X0, b: X1 });
          else if (stroked && X1 - X0 > 3 && Y1 - Y0 > 3) { hs.push({ y: Y0, a: X0, b: X1 }, { y: Y1, a: X0, b: X1 }); vs.push({ x: X0, a: Y0, b: Y1 }, { x: X1, a: Y0, b: Y1 }); }
        }
      }
    }
  }
  return { hs, vs };
}

/** Яркость точек холста: читается один раз для поиска таблиц и рисунков на скане */
function canvasLum(canvas) {
  const w = canvas.width, h = canvas.height, lum = new Uint8Array(w * h);
  const d = canvas.getContext('2d', { willReadFrequently: true }).getImageData(0, 0, w, h).data;
  for (let i = 0, j = 0; i < d.length; i += 4, j++) lum[j] = d[i] * 0.299 + d[i + 1] * 0.587 + d[i + 2] * 0.114;
  return { w, h, lum };
}

/** Линии таблицы на картинке (скан): длинные тёмные отрезки по строкам и столбцам пикселей. k — пикселей → pt */
function imageSegments({ w, h, lum }, k) {
  const DARK = 170; // бледные линии скана тоже считаются (порог 170, а не 140)
  // точка линии: тёмная сама или соседняя (линия на скане бывает чуть наклонной), либо линия попала между двумя рядами точек:
  // вместе они тёмные, а вокруг светло (сплошной серый фон сюда не подходит). near — соседний ряд, у края листа — тот же
  const split = (p, step) => { const s = lum[p] + lum[p + step]; return s < 410 && lum[p - step] + lum[p + 2 * step] > s + 60; };
  const isOn = (p, near, step) => lum[p] < DARK || lum[near] < DARK || split(p, step);
  const LIGHT = DARK - 1 + 255; // сумма двух соседних точек больше — обе светлые, дальше можно не проверять
  const hs = [], vs = [];
  const minH = Math.max(40, w * 0.06), minV = Math.max(30, h * 0.02);
  const GAP = 3; // разрыв линии до 3 точек — не конец линии
  // слово плотным шрифтом тоже даёт длинный отрезок, но в нём есть просветы между буквами, а рядом — другие части букв;
  // линия сплошная, и с обеих сторон от неё пусто (заливка — почти всё тёмное — словом не считается)
  const off = Math.max(4, Math.round(w / 200));
  const isWord = (p, step, side, n) => {
    let gaps = 0, was = true;
    for (let i = 0; i < n; i++) { const on = isOn(p + step * i, p + step * i + side, side); if (was && !on) gaps++; was = on; }
    if (gaps < n / 40) return false;
    return [-off, off + 1].some((k) => {
      const q = p + side * k;
      if (q < 0 || q + step * n >= lum.length) return false;
      let c = 0;
      for (let i = 0; i < n; i++) if (lum[q + step * i] < DARK) c++;
      return c > n * 0.25 && c < n * 0.9;
    });
  };
  for (let y = 0; y < h; y++) {
    let run = 0, miss = 0;
    const down = y + 1 < h ? w : 0;
    for (let x = 0, p = y * w; x <= w; x++, p++) {
      if (x < w && lum[p] + lum[p + down] <= LIGHT && isOn(p, p + down, w)) { run += 1 + miss; miss = 0; }
      else if (run > 0) {
        if (miss < GAP && x < w) { miss++; continue; }
        if (run >= minH && !isWord(p - miss - run, 1, w, run)) hs.push({ y: y * k, a: (x - miss - run) * k, b: (x - miss) * k });
        run = 0; miss = 0;
      }
    }
  }
  // столбцы проходим тоже по строкам — у каждого столбца свой счётчик: чтение памяти подряд в разы быстрее
  const runs = new Int32Array(w), misses = new Int32Array(w), found = [];
  for (let y = 0, p = 0; y <= h; y++) {
    for (let x = 0; x < w; x++, p++) {
      const right = x + 1 < w ? 1 : 0;
      if (y < h && lum[p] + lum[p + right] <= LIGHT && isOn(p, p + right, 1)) { runs[x] += 1 + misses[x]; misses[x] = 0; }
      else if (runs[x] > 0) {
        const run = runs[x], miss = misses[x];
        if (miss < GAP && y < h) { misses[x]++; continue; }
        if (run >= minV && !isWord((y - miss - run) * w + x, w, 1, run)) found.push({ col: x, x: x * k, a: (y - miss - run) * k, b: (y - miss) * k });
        runs[x] = misses[x] = 0;
      }
    }
  }
  found.sort((a, b) => a.col - b.col); // порядок — слева направо, в столбце сверху вниз
  for (const { x, a, b } of found) vs.push({ x, a, b });
  return { hs, vs };
}

/**
 * Рисунок внутри прямоугольника скана (pt): рамка тёмного, что не занято текстом; null — пусто или мелочь.
 * Отступ от краёв — чтобы не принять за рисунок линии самой таблицы.
 */
function scanInk({ w, h, lum }, k, els) {
  const g = 3, gw = Math.ceil(w / k / g), gh = Math.ceil(h / k / g), cnt = new Uint16Array(gw * gh);
  const col = Uint16Array.from({ length: w }, (_, x) => Math.floor(x / k / g));
  for (let y = 0, p = 0; y < h; y++) {
    const row = Math.floor(y / k / g) * gw;
    for (let x = 0; x < w; x++, p++) if (lum[p] < 150) cnt[row + col[x]]++;
  }
  for (const e of els) if (e.str.trim() && e.w > 0) {
    for (let y = Math.max(0, Math.floor((e.y - e.size) / g)); y <= Math.min(gh - 1, Math.floor((e.y + e.size * 0.35) / g)); y++)
      for (let x = Math.max(0, Math.floor((e.x - 2) / g)); x <= Math.min(gw - 1, Math.floor((e.x + e.w + 2) / g)); x++) cnt[y * gw + x] = 0;
  }
  return (x0, y0, x1, y1, any) => { // any — есть ли хоть что-то нарисованное
    let a = gw, b = gh, c = -1, e = -1, n = 0;
    for (let y = Math.ceil((y0 + 4) / g); (y + 1) * g <= y1 - 4 && y < gh; y++) for (let x = Math.ceil((x0 + 4) / g); (x + 1) * g <= x1 - 4 && x < gw; x++) {
      if (cnt[y * gw + x] < 2) continue;
      n++; if (x < a) a = x; if (x > c) c = x; if (y < b) b = y; if (y > e) e = y;
    }
    const fw = (c - a + 1) * g, fh = (e - b + 1) * g;
    if (any) return n >= 3;
    if (n < 12 || fw < 24 || fh < 15) return null;
    const X = Math.max(x0 + 2, a * g - 4), Y = Math.max(y0 + 2, b * g - 4);
    return { x: X, y: Y, w: Math.min(x1 - 2, (c + 1) * g + 4) - X, h: Math.min(y1 - 2, (e + 1) * g + 4) - Y };
  };
}

/**
 * Линии рисунка внутри ячейки делят её на лишние строки и колонки без единого слова. Такие строки и колонки
 * присоединяются к предыдущим. boxes — ячейки { r0, c0, r1, c1, items }, xs и ys — границы сетки; ink — см. scanInk.
 */
function mergeDrawnCells(boxes, xs, ys, ink) {
  let list = boxes;
  for (const [a, b, edges] of [['r0', 'r1', ys], ['c0', 'c1', xs]]) {
    for (let i = edges.length - 2; i > 0; i--) {
      const start = list.filter((q) => q[a] === i);
      if (start.some((q) => q.items.some((it) => it.str.trim()))) continue;
      // уже 12 pt настоящая строка не бывает: в неё не поместить и слова
      if (start.length && edges[i + 1] - edges[i] > 12 && !start.some((q) => ink(xs[q.c0], ys[q.r0], xs[q.c1 + 1], ys[q.r1 + 1], true))) continue;
      list = list.filter((q) => !(q[a] === i && q[b] === i));
      for (const q of list) { if (q[a] > i) q[a]--; if (q[b] >= i) q[b]--; }
      edges.splice(i, 1);
    }
  }
  return list;
}

/** Сетка таблиц из линий + раскладка текста по ячейкам (общая часть для PDF и сканов). ink — рисунки в ячейках скана */
function gridTables(hs, vs, items, ink = null) {
  const empty = { tables: [], rest: items };
  if (hs.length < 2 || vs.length < 2) return empty;
  // склеиваем отрезки, лежащие на одной линии
  const merge = (list, key) => {
    list.sort((p, q) => p[key] - q[key] || p.a - q.a);
    const out = [];
    for (const s of list) {
      const o = out.find((t) => Math.abs(t[key] - s[key]) < 1.5 && s.a <= t.b + 2 && s.b >= t.a - 2);
      if (o) { o.a = Math.min(o.a, s.a); o.b = Math.max(o.b, s.b); } else out.push({ ...s });
    }
    return out;
  };
  const H2 = merge(hs, 'y'), V2 = merge(vs, 'x');
  // связанные группы линий — отдельные таблицы
  const cross = (h, v) => v.x >= h.a - 2 && v.x <= h.b + 2 && h.y >= v.a - 2 && h.y <= v.b + 2;
  const seenH = new Set(), seenV = new Set();
  const groups = [];
  for (const h0 of H2) {
    if (seenH.has(h0)) continue;
    const g = { h: [], v: [] }, queue = [['h', h0]];
    seenH.add(h0);
    while (queue.length) {
      const [t, s] = queue.pop();
      g[t].push(s);
      if (t === 'h') for (const v of V2) { if (!seenV.has(v) && cross(s, v)) { seenV.add(v); queue.push(['v', v]); } }
      else for (const h of H2) { if (!seenH.has(h) && cross(h, s)) { seenH.add(h); queue.push(['h', h]); } }
    }
    if (g.h.length >= 2 && g.v.length >= 2) groups.push(g);
  }
  const cluster = (vals) => { const s = [...vals].sort((a, b) => a - b), out = []; for (const v of s) if (!out.length || v - out[out.length - 1] > 2.5) out.push(v); return out; };
  const tables = [];
  let rest = items;
  for (const g of groups) {
    const xs = cluster(g.v.map((v) => v.x)), ys = cluster(g.h.map((h) => h.y));
    let R = ys.length - 1, C = xs.length - 1;
    if (R < 1 || C < 1 || R * C < 2 || R > 200 || C > 60) continue; // одна рамка — не таблица
    const covers = (list, key, pos, a, b) => list.some((s) => Math.abs(s[key] - pos) < 2.5 && Math.min(s.b, b) - Math.max(s.a, a) >= (b - a) * 0.6);
    // объединение соседних клеток сетки, если между ними нет линии
    const id = Array.from({ length: R }, (_, r) => Array.from({ length: C }, (_, c) => r * C + c));
    const parent = id.flat();
    const find = (a) => (parent[a] === a ? a : (parent[a] = find(parent[a])));
    const unite = (a, b) => { parent[find(a)] = find(b); };
    for (let r = 0; r < R; r++) for (let c = 0; c < C; c++) {
      if (c < C - 1 && !covers(g.v, 'x', xs[c + 1], ys[r], ys[r + 1])) unite(id[r][c], id[r][c + 1]);
      if (r < R - 1 && !covers(g.h, 'y', ys[r + 1], xs[c], xs[c + 1])) unite(id[r][c], id[r + 1][c]);
    }
    const box = {};
    for (let r = 0; r < R; r++) for (let c = 0; c < C; c++) {
      const k = find(id[r][c]);
      const b = box[k] || (box[k] = { r0: r, c0: c, r1: r, c1: c, items: [] });
      b.r0 = Math.min(b.r0, r); b.c0 = Math.min(b.c0, c); b.r1 = Math.max(b.r1, r); b.c1 = Math.max(b.c1, c);
    }
    const x0 = xs[0], x1 = xs[C], y0 = ys[0], y1 = ys[R];
    const unitOf = (x, y) => {
      let c = 0, r = 0;
      while (c < C - 1 && x > xs[c + 1]) c++;
      while (r < R - 1 && y > ys[r + 1]) r++;
      return box[find(id[r][c])];
    };
    const left = [];
    for (const it of rest) {
      const cx = it.x + (it.w || 0) / 2, cy = it.y - it.size * 0.35;
      if (cx > x0 && cx < x1 && cy > y0 && cy < y1) unitOf(cx, cy).items.push(it); else left.push(it);
    }
    // одна строка и ни одного текста внутри — скорее рамка рисунка, а не таблица
    let boxes = Object.values(box);
    if (!boxes.some((b) => b.items.length)) continue;
    if (ink) { boxes = mergeDrawnCells(boxes, xs, ys, ink); R = ys.length - 1; C = xs.length - 1; }
    rest = left;
    const rows = Array.from({ length: R }, () => Array(C).fill(null));
    for (const b of boxes) {
      // текст ячейки: строки по высоте, внутри строки — по горизонтали
      const its = b.items.sort((p, q) => p.y - q.y || p.x - q.x);
      const lns = [];
      for (const it of its) {
        const ln = lns.find((l) => Math.abs(l.y - it.y) < it.size * 0.5);
        if (ln) ln.items.push(it); else lns.push({ y: it.y, items: [it] });
      }
      const lineText = (l) => {
        let s = '', end = null;
        for (const it of l.items.sort((p, q) => p.x - q.x)) { if (end != null && it.x - end > it.size * 0.2 && !/\s$/.test(s)) s += ' '; s += fixOcrSpacing(it.str); end = it.x + it.w; }
        return s.replace(/\s+/g, ' ').trim();
      };
      const texts = lns.map(lineText).filter(Boolean);
      // переносы слов внутри ячейки склеиваем, остальные строки — через пробел (это одна ячейка, а не абзацы)
      let text = '';
      // «буква | строчная буква» — возможно, перенос без дефиса (скан): решит словарь документа (resolveLineBreaks)
      for (const t of texts) text = !text ? t : /[a-zа-яё]-$/i.test(text) && /^[a-zа-яё]/.test(t) ? text.slice(0, -1) + t
        : /[a-zа-яё]$/i.test(text) && /^[a-zа-яё]/.test(t) ? text + '⁤' + t : text + ' ' + t;
      const bold = b.items.length && b.items.every((it) => it.bold);
      const cs = b.c1 - b.c0 + 1, rs = b.r1 - b.r0 + 1;
      // html для документа: абзацы ячейки (пункты, жирные подзаголовки, короткие строки с точкой) и оформление кусков
      const cx0 = xs[b.c0], cx1 = xs[b.c1 + 1];
      const listRe = /^([•●▪■◦○∙·–—*]|\d{1,3}(\.\d{1,3})*[.)]|[a-zа-яё]\))\s/i;
      const cellLines = lns.map((l) => { const its = l.items.sort((p, q) => p.x - q.x), last = its[its.length - 1]; return { l, its, text: lineText(l), x0: its[0].x, x1: last.x + last.w, size: Math.max(...its.map((i) => i.size)), bold: its.every((i) => i.bold || !i.str.trim()) }; }).filter((x) => x.text);
      let html = '';
      cellLines.forEach((ln, i) => {
        let part = '', end = null, cur = null;
        const flush = () => { if (!cur) return; let t = escapeHtml(cur.t); const css = [cur.fam && `font-family:'${cur.fam}'`, cur.sz && `font-size:${cur.sz}pt`, cur.bg && `background-color:${cur.bg}`].filter(Boolean).join(';'); if (css) t = `<span style="${css}">${t}</span>`; if (cur.i) t = `<i>${t}</i>`; if (cur.b && !bold) t = `<b>${t}</b>`; part += t; cur = null; };
        for (const it of ln.its) {
          let st = fixOcrSpacing(it.str);
          if (end != null && it.x - end > it.size * 0.2 && !/^\s/.test(st)) st = ' ' + st;
          end = it.x + it.w;
          const sz = Math.round(it.size * 2) / 2;
          if (cur && cur.b === !!it.bold && cur.i === !!it.it && cur.fam === it.fam && cur.sz === sz && cur.bg === it.bg) cur.t += st; else { flush(); cur = { t: st, b: !!it.bold, i: !!it.it, fam: it.fam, sz, bg: it.bg }; }
        }
        flush();
        part = part.replace(/\s+/g, ' ').trim();
        if (!i) { html = part; return; }
        const prev = cellLines[i - 1], prevText = prev.text;
        const newPara = listRe.test(ln.text) || prev.bold !== ln.bold || (/[.!?:]$/.test(prevText) && prev.x1 < cx1 - prev.size * 3);
        if (newPara) html += '<br>' + part;
        else if (/[a-zа-яё]-$/i.test(prevText) && /^[a-zа-яё]/.test(ln.text)) html = html.replace(/-((?:<\/[^>]+>)*)$/, '$1') + part;
        else html += (/[a-zа-яё]$/i.test(prevText) && /^[a-zа-яё]/.test(ln.text) ? '⁤' : ' ') + part;
      });
      // выравнивание ячейки: все строки по центру ячейки
      const pad = (x) => x.x0 - cx0, padR = (x) => cx1 - x.x1;
      const cAlign = cellLines.length && cellLines.every((x) => pad(x) > x.size * 1.2 && Math.abs(pad(x) - padR(x)) < x.size * 1.5) ? 'center' : '';
      // text — для таблиц Excel (стык строк — пробел), html — с пометкой стыка для документа
      rows[b.r0][b.c0] = { text: text.replace(/⁤/g, ' '), html: bold ? `<b>${html}</b>` : html, colspan: cs, rowspan: rs, w: cx1 - cx0, align: cAlign };
      const fig = ink && ink(cx0, ys[b.r0], cx1, ys[b.r1 + 1]);
      if (fig) {
        // немного текста вплотную к рисунку — его подписи: вырезаем вместе с ними
        const words = b.items.filter((it) => it.str.trim());
        if (words.reduce((n, it) => n + it.str.length, 0) < 80) for (let i = 0; i < words.length; i++) for (const it of words) {
          const X0 = it.x, Y0 = it.y - it.size, X1 = it.x + (it.w || 0), Y1 = it.y + it.size * 0.3;
          if (X0 > fig.x + fig.w + 12 || X1 < fig.x - 12 || Y0 > fig.y + fig.h + 12 || Y1 < fig.y - 12) continue;
          const r = Math.min(cx1 - 2, Math.max(fig.x + fig.w, X1)), q = Math.min(ys[b.r1 + 1] - 2, Math.max(fig.y + fig.h, Y1));
          fig.x = Math.max(cx0 + 2, Math.min(fig.x, X0)); fig.y = Math.max(ys[b.r0] + 2, Math.min(fig.y, Y0));
          fig.w = r - fig.x; fig.h = q - fig.y;
        }
        const within = (it) => { const x = it.x + (it.w || 0) / 2, y = it.y - it.size * 0.35; return x > fig.x && x < fig.x + fig.w && y > fig.y && y < fig.y + fig.h; };
        rows[b.r0][b.c0].fig = fig;
        rows[b.r0][b.c0].onlyFig = words.every(within); // все слова — подписи самого рисунка
      }
      for (let r = b.r0; r <= b.r1; r++) for (let c = b.c0; c <= b.c1; c++) if (r !== b.r0 || c !== b.c0) rows[r][c] = undefined; // занято объединением
    }
    tables.push({ x0, y0, x1, y1, rows, xs });
  }
  return { tables, rest };
}

function pdfTableHtml(t) {
  return '<table>' + t.rows.map((r) => '<tr>' + r.map((c) => (c === undefined ? '' : c === null ? '<td></td>'
    : `<td${c.colspan > 1 ? ` colspan="${c.colspan}"` : ''}${c.rowspan > 1 ? ` rowspan="${c.rowspan}"` : ''} style="width:${Math.round(c.w || 0)}pt${c.align ? ';text-align:' + c.align : ''}">${c.html}</td>`)).join('') + '</tr>').join('') + '</table>';
}

/**
 * Повёрнутая страница (/Rotate) или сдвинутое начало координат: матрица, приводящая лист к обычному виду
 * (начало — левый нижний угол, верх — вверху). null — лист уже обычный.
 */
function pdfUpright(vp) {
  const t = vp.transform, H = vp.height;
  const m = [t[0], -t[1], t[2], -t[3], t[4], H - t[5]];
  return [1, 0, 0, 1, 0, 0].every((v, i) => Math.abs(m[i] - v) < 0.01) ? null : m;
}
const uprightOps = (ops, m) => (m && ops ? { fnArray: [pdfjsLib.OPS.transform, ...ops.fnArray], argsArray: [m, ...ops.argsArray] } : ops);

/**
 * Две колонки текста: ищет вертикальный просвет посередине страницы и переносит правую колонку под левую
 * (меняет x, y элементов). Заголовки во всю ширину делят страницу на полосы; в каждой полосе — сначала левая
 * колонка, потом правая. Возвращает colY(y, x0, x1) — новое место для таблиц и картинок.
 */
function pdfColumns(els, W, H, rects = []) {
  const same = (y) => y;
  // колонтитулы (верхние и нижние 8 % листа) в разбор не берём: номер страницы — не «начало правой колонки»
  let top = H * 0.08, bottom = H * 0.92;
  const inBody = (e) => e.y > top && e.y < bottom;
  const txt = els.filter((e) => e.str.trim() && e.w > 0 && inBody(e));
  // огромный лист или десятки тысяч кусков текста — колонки не ищем (не подвешиваем страницу)
  if (txt.length < 20 || txt.length > 5000 || !(W > 0 && W < 20000)) return same;
  const cover = new Uint16Array(Math.ceil(W) + 1);
  for (const e of txt) for (let x = Math.max(0, Math.floor(e.x)); x <= Math.min(W, Math.ceil(e.x + e.w)); x++) cover[x]++;
  // самый широкий просвет в средней части, через который проходит не больше 3 % кусков (заголовки)
  const lim = Math.max(1, Math.round(txt.length * 0.03));
  let best = null;
  for (let x = Math.round(W * 0.3), run = 0; x <= Math.round(W * 0.7) + 1; x++) {
    if (x <= W * 0.7 && cover[x] <= lim) { run++; continue; }
    if (run >= 8 && (!best || run > best.len)) best = { len: run, g: x - run / 2 };
    run = 0;
  }
  if (!best) return same;
  const g = best.g;
  const cross = (x0, x1) => x0 < g && x1 > g;
  // строка, хоть один кусок которой проходит через просвет, — вся «во всю ширину» (заголовок, аннотация)
  const fullRows = [];
  for (const e of txt) if (cross(e.x, e.x + e.w)) fullRows.push(e);
  const isFull = (e) => fullRows.some((f) => Math.abs(f.y - e.y) < Math.max(f.size, e.size) * 0.5);
  const side = (e) => (e.x + Math.max(0, e.w || 0) / 2 < g ? 'L' : 'R');
  const L = [], R = [];
  for (const e of txt) if (!isFull(e)) (side(e) === 'L' ? L : R).push(e);
  // обе колонки — настоящий текст: много строк, и строки доходят почти до своего правого края (не «подпись: значение»)
  const rowsOf = (a) => { const m = new Map(); for (const e of a) { const k = Math.round(e.y / Math.max(2, e.size * 0.5)); const r = m.get(k); if (!r || e.x + e.w > r) m.set(k, e.x + e.w); } return [...m.values()]; };
  const lEnds = rowsOf(L), rEnds = rowsOf(R);
  if (lEnds.length < 6 || rEnds.length < 6) return same;
  let lx0 = Infinity, rx0 = Infinity; for (const e of L) lx0 = Math.min(lx0, e.x); for (const e of R) rx0 = Math.min(rx0, e.x);
  const lRight = Math.max(...lEnds), rRight = Math.max(...rEnds);
  const full = lEnds.filter((x1) => x1 > lRight - (lRight - lx0) * 0.3).length;
  const wl = lRight - lx0, wr = rRight - rx0; // колонки примерно одной ширины
  if (full < lEnds.length * 0.5 || wl < wr * 0.6 || wr < wl * 0.6) return same;
  // поля листа узкие, и колонки начинаются прямо в зоне колонтитула: текст в ней почти на всю
  // ширину колонки и без промежутка продолжается ниже (выше) — тогда это не колонтитул
  const rest = els.filter((e) => e.str.trim() && e.w > 0 && !inBody(e));
  const near = (from, step) => { // строки зоны, идущие вплотную к тексту
    const got = []; let y = from;
    for (const e of rest.filter((q) => (step < 0 ? q.y <= top : q.y >= bottom)).sort((p, q) => (q.y - p.y) * -step)) {
      if (Math.abs(e.y - y) > e.size * 2.2) break;
      got.push(e); y = e.y;
    }
    const wide = (s, w) => { const m = {}; for (const e of got) if (side(e) === s && !cross(e.x, e.x + e.w)) { const k = Math.round(e.y); m[k] = (m[k] || 0) + e.w; } return Object.values(m).some((v) => v > w * 0.6); };
    return got.some((e) => cross(e.x, e.x + e.w)) || !(wide('L', wl) || wide('R', wr)) ? [] : got;
  };
  let y0 = Infinity, y1 = -Infinity; for (const e of txt) { y0 = Math.min(y0, e.y); y1 = Math.max(y1, e.y); }
  for (const [zone, isTop] of [[near(y0, -1), true], [near(y1, 1), false]]) {
    if (!zone.length) continue;
    for (const e of zone) (side(e) === 'L' ? L : R).push(e);
    if (isTop) top = Math.min(...zone.map((e) => e.y)) - 0.1; else bottom = Math.max(...zone.map((e) => e.y)) + 0.1;
  }
  // таблица или рисунок в самом низу колонки, сразу под её текстом, — ещё колонка, а не колонтитул
  const inOne = rects.filter((r) => !cross(r.x0, r.x1) && r.y1 > r.y0);
  for (const r of inOne) if (r.y0 >= bottom && r.y0 - Math.max(0, ...((r.x0 + r.x1) / 2 < g ? L : R).map((e) => e.y)) < 40) bottom = r.y0 + 0.1;
  // границы полос: строки во всю ширину, а также таблицы и рисунки во всю ширину
  const cuts = [...new Set([...fullRows.map((e) => e.y), ...rects.filter((r) => cross(r.x0, r.x1)).map((r) => r.y0)])].sort((a, b) => a - b);
  const bandOf = (y) => { let b = 0; while (b < cuts.length && cuts[b] < y) b++; return b; };
  const bands = [];
  for (const e of L) { const b = bandOf(e.y); (bands[b] = bands[b] || { L: [], R: [] }).L.push(e); }
  for (const e of R) { const b = bandOf(e.y); (bands[b] = bands[b] || { L: [], R: [] }).R.push(e); }
  const shiftAfter = [], moveR = [], areas = [];
  let acc = 0;
  // начало нижнего колонтитула: раздел с колонками кончается до него
  const footY = Math.min(Infinity, ...els.filter((e) => e.str.trim() && e.y >= bottom).map((e) => e.y - e.size));
  for (let b = 0; b <= cuts.length; b++) {
    const bd = bands[b];
    moveR[b] = acc;
    if (bd && bd.L.length && bd.R.length) {
      let minL = Infinity, maxL = -Infinity, minR = Infinity, maxR = -Infinity, sz = 0;
      for (const e of bd.L) { minL = Math.min(minL, e.y - e.size); maxL = Math.max(maxL, e.y); }
      for (const e of bd.R) { minR = Math.min(minR, e.y); maxR = Math.max(maxR, e.y); sz = Math.max(sz, e.size); }
      // таблицы и рисунки колонок тоже занимают место: иначе правая колонка начиналась бы выше таблицы внизу левой
      for (const r of inOne) {
        if (r.y0 <= top || r.y0 >= bottom || bandOf(r.y0) !== b) continue;
        if ((r.x0 + r.x1) / 2 < g) { minL = Math.min(minL, r.y0); maxL = Math.max(maxL, r.y1); }
        else { minR = Math.min(minR, r.y0 + sz); maxR = Math.max(maxR, r.y1); }
      }
      const d = maxL - minR + sz * 1.3;
      moveR[b] = acc + d;
      // место полосы с колонками на «выросшем» листе — для разделов Word; long — левая колонка заметно длиннее правой
      const from = Math.min(minL - 0.1, b ? cuts[b - 1] + 0.1 : top) + acc;
      acc += Math.max(0, maxR + d - Math.max(maxL, maxR));
      const next = b < cuts.length ? Math.min(cuts[b], ...fullRows.filter((e) => Math.abs(e.y - cuts[b]) < 1).map((e) => e.y - e.size)) : footY;
      areas.push({ y0: from, y1: next === Infinity ? Infinity : next + acc - 0.1, long: b === cuts.length && maxL - minL > (maxR - minR + sz) * 1.15 });
    }
    shiftAfter[b] = acc;
  }
  const before = (b) => (b ? shiftAfter[b - 1] : 0);
  const dx = rx0 - lx0;
  // двигаем все куски (и пробелы, и пустые), а не только те, по которым искали колонки
  for (const e of els) {
    if (e.y <= top) continue;                       // верхний колонтитул остаётся наверху
    if (e.y >= bottom) { e.y += acc; continue; }       // нижний — после всего текста
    const b = bandOf(e.y);
    if (isFull(e) || cross(e.x, e.x + (e.w || 0))) e.y += shiftAfter[b];
    else if (side(e) === 'L') e.y += before(b);
    else { e.y += moveR[b]; e.x -= dx; }
  }
  const colY = (y, x0, x1) => {
    if (y <= top) return y;
    if (y >= bottom) return y + acc;
    const b = bandOf(y);
    if (cross(x0, x1)) return y + shiftAfter[b];
    return (x0 + x1) / 2 >= g ? y + moveR[b] : y + before(b);
  };
  colY.moved = acc;          // на сколько «вырос» лист — поля DOCX считаем по исходной странице
  colY.xMax = rRight;        // исходный правый край текста
  colY.right = Math.max(lRight, rRight - dx); // правый край колонки
  colY.areas = areas;
  colY.cols = [Math.max(6, (rx0 - lRight) * 0.9), wl, wr]; // промежуток и ширина колонок
  colY.dx = (x0, x1) => (!cross(x0, x1) && (x0 + x1) / 2 >= g ? dx : 0); // на сколько рисунок или таблица ушли бы влево
  return colY;
}

async function pdfPageToHtml(page, content, state = {}) {
  const vp = page.getViewport({ scale: 1 });
  const H = vp.height;
  // список операций: из него — положение картинок; заодно pdf.js загружает шрифты (нужны имена для «жирный»).
  // В документе-скане страница всё равно рисуется (рисунки, таблицы) — берём операции из отрисовки, а не расшифровываем скан второй раз.
  // Расшифровка скана (JPEG 2000, JBIG2) — самое долгое, поэтому в документе-скане страница только рисуется:
  // список операций не запрашивается (шрифты загружаются при отрисовке, рисунки ищутся по картинке).
  let ops = null, canvas = null;
  if (state.scan) {
    try { ({ canvas } = await renderPdfPageOps(page, vp.width * 2)); } catch { canvas = null; }
  }
  if (!canvas) { try { ops = await page.getOperatorList({ intent: 'print' }); } catch { /* без картинок */ } }
  const up = pdfUpright(vp);
  if (up) {
    ops = uprightOps(ops, up);
    content = { ...content, items: content.items.map((it) => (it.transform ? { ...it, transform: pdfjsLib.Util.transform(up, it.transform) } : it)) };
  }
  const fontInfo = {};
  // шрифт куска: жирный, курсив, гарнитура (по имени шрифта в PDF: «ABCDEF+TimesNewRomanPS-BoldMT»)
  const fontOf = (fn) => {
    if (fn in fontInfo) return fontInfo[fn];
    let o = { b: false, i: false, fam: pdfFontFamily('', content.styles && content.styles[fn]) };
    try {
      const f = page.commonObjs.get(fn), name = (f && (f.name || f.loadedName)) || '';
      o = { b: /bold|black|heavy|semibold|demi/i.test(name) || !!(f && f.bold), i: /italic|oblique|[-,]it\b|kursiv/i.test(name) || !!(f && f.italic), fam: pdfFontFamily(name, content.styles && content.styles[fn]) };
    } catch { /* шрифт не загружен */ }
    return (fontInfo[fn] = o);
  };
  const fills = pdfFills(ops, H, vp.width);

  // элементы текста → строки
  const els = content.items.filter((it) => it.str && it.str.trim() !== '' || (it.str === ' ')).map((it) => {
    const [a, b, c, d, e, f] = it.transform;
    const size = Math.hypot(c, d) || Math.hypot(a, b) || 10;
    const fo = fontOf(it.fontName);
    const el = { str: it.str, x: e, y: H - f, w: it.width, size, bold: fo.b, it: fo.i, fam: fo.fam, vertical: Math.abs(b) > Math.abs(a) };
    // цветная заливка под текстом — выделение маркером
    const cx = e + it.width / 2, cy = H - f - size * 0.3;
    const bg = fills.find((q) => cx > q.x0 && cx < q.x1 && cy > q.y0 && cy < q.y1 && q.y1 - q.y0 < size * 2.6);
    if (bg) el.bg = bg.color;
    return el;
  }).filter((e) => !e.vertical);
  // таблицы с рамками забирают свой текст; остальное — обычные абзацы
  let tables = [];
  const allEls = els.slice();
  try { const t = pdfRuledTables(ops, H, allEls); tables = t.tables; els.length = 0; els.push(...t.rest); } catch (e) { console.warn('Таблицы PDF:', e); }

  // скан с распознанным текстом: картинка во всю страницу под текстом
  const textCount = els.filter((e) => e.str.trim()).length;
  const imgs = [];
  let scanBg = !!canvas && textCount > 3;
  if (ops) {
    const OPS = pdfjsLib.OPS;
    const mul = (m, n) => [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3], m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]];
    let ctm = [1, 0, 0, 1, 0, 0];
    const stack = [];
    for (let i = 0; i < ops.fnArray.length; i++) {
      const fn = ops.fnArray[i], args = ops.argsArray[i];
      if (fn === OPS.save) stack.push(ctm);
      else if (fn === OPS.restore) ctm = stack.pop() || ctm;
      else if (fn === OPS.transform) ctm = mul(ctm, args);
      else if (fn === OPS.paintFormXObjectBegin) { stack.push(ctm); if (args && args[0]) ctm = mul(ctm, args[0]); }
      else if (fn === OPS.paintFormXObjectEnd) ctm = stack.pop() || ctm;
      else if (fn === OPS.paintImageXObject || fn === OPS.paintInlineImageXObject || fn === OPS.paintJpegXObject || fn === OPS.paintImageMaskXObject) {
        const pts = [[0, 0], [1, 0], [0, 1], [1, 1]].map(([u, v]) => [ctm[0] * u + ctm[2] * v + ctm[4], ctm[1] * u + ctm[3] * v + ctm[5]]);
        const xs = pts.map((q) => q[0]), ys = pts.map((q) => q[1]);
        const bx = Math.max(0, Math.min(...xs)), by = Math.max(0, H - Math.max(...ys));
        const bw = Math.min(vp.width, Math.max(...xs)) - bx, bh = Math.min(H, H - Math.min(...ys)) - by;
        if (bw < 24 || bh < 24) continue; // значки и линии
        if (bw * bh > vp.width * H * 0.8 && textCount > 3) { scanBg = true; continue; } // фон-скан под распознанным текстом
        if (fn === OPS.paintImageMaskXObject) continue; // маска — не самостоятельная картинка
        if (imgs.some((m) => Math.abs(m.x - bx) < 2 && Math.abs(m.y - by) < 2)) continue;
        // сколько точек картинки приходится на 1 pt листа — её родной масштаб
        const im = args && args[0], nw = +(im && im.width) || +(args && args[1]) || 0, nh = +(im && im.height) || +(args && args[2]) || 0;
        const area = Math.abs(ctm[0] * ctm[3] - ctm[1] * ctm[2]);
        imgs.push({ x: bx, y: by, w: bw, h: bh, k: nw && nh && area ? Math.sqrt(nw * nh / area) : 0 });
      }
    }
  }
  if (scanBg) state.scan = true; // следующие страницы этого документа сразу рисуем
  let figs = [];
  if (scanBg) {
    try {
      if (!canvas) canvas = (await renderPdfPageOps(page, vp.width * 2)).canvas;
      const k = canvas.width / vp.width, px = canvasLum(canvas);
      // таблицы с рамками, нарисованными на скане
      if (!tables.length) {
        const { hs, vs } = imageSegments(px, 1 / k);
        const t = gridTables(hs, vs, els.slice(), scanInk(px, k, els));
        const good = t.tables.filter((tb) => {
          const cells = tb.rows.flat().filter(Boolean);
          const filled = cells.filter((c) => c.text || c.fig).length;
          return tb.rows.length >= 2 && cells.filter((c) => c.text).length >= 3 && filled >= cells.length * 0.5;
        });
        if (good.length) {
          tables = good;
          const inside = (e) => good.some((tb) => { const cx = e.x + (e.w || 0) / 2, cy = e.y - e.size * 0.35; return cx > tb.x0 && cx < tb.x1 && cy > tb.y0 && cy < tb.y1; });
          const keep = els.filter((e) => !inside(e));
          els.length = 0; els.push(...keep);
        }
      }
      // рисунки, оставшиеся только на картинке страницы; подписи внутри рисунка — часть рисунка
      figs = scanFigures(px, k, els, tables, vp.width, H);
      if (figs.length) {
        const keep = els.filter((e) => { const cx = e.x + (e.w || 0) / 2, cy = e.y - e.size * 0.35; return !figs.some((f) => cx > f.x && cx < f.x + f.w && cy > f.y && cy < f.y + f.h); });
        els.length = 0; els.push(...keep);
      }
    } catch (e) { console.warn('Скан: таблицы и рисунки', e); }
  }
  // страница в две колонки (статьи, газеты): правую колонку ставим под левую — дальше всё собирается как одна колонка
  let colY = (y) => y;
  try { colY = pdfColumns(els, vp.width, H, [...tables.map((t) => ({ x0: t.x0, x1: t.x1, y0: t.y0, y1: t.y1 })), ...imgs.map((m) => ({ x0: m.x, x1: m.x + m.w, y0: m.y, y1: m.y + m.h })), ...figs.map((m) => ({ x0: m.x, x1: m.x + m.w, y0: m.y, y1: m.y + m.h }))]); } catch (e) { console.warn('Колонки PDF:', e); }
  els.sort((p, q) => p.y - q.y || p.x - q.x);
  const lines = [];
  for (const e of els) {
    // мелкий текст чуть выше/ниже строки (индексы м², H₂O) — часть той же строки
    // знак сноски стоит выше строки и попадает сюда первым: текст левее него — та же строка, если вплотную к нему
    const sameY = (l) => Math.abs(l.y - e.y) < Math.max(l.size, e.size) * 0.5;
    let ln = lines.find((l) => sameY(l) && e.x > l.x0 - 2 * e.size);
    if (!ln) { ln = lines.find((l) => sameY(l) && l.size < e.size * 0.85 && e.x + e.w > l.x0 - 2 * e.size); if (ln) ln.x0 = e.x; }
    if (ln) ln.items.push(e), (ln.size = Math.max(ln.size, e.size));
    else lines.push({ y: e.y, size: e.size, items: [e], x0: e.x });
  }
  for (const l of lines) {
    l.items.sort((p, q) => p.x - q.x);
    l.x0 = l.items[0].x;
    const last = l.items[l.items.length - 1];
    l.x1 = last.x + last.w;
    // базовая линия строки — у самого крупного текста
    const main = l.items.reduce((a, b) => (b.size > a.size ? b : a));
    l.y = main.y;
    // текст строки с пробелами по зазорам между кусками
    l.runs = [];
    let prevEnd = null;
    for (const it of l.items) {
      const small = it.size < l.size * 0.85;
      const va = small && l.y - it.y > l.size * 0.15 ? 'sup' : small && it.y - l.y > l.size * 0.08 ? 'sub' : null;
      // буквы вразрядку исправляем внутри куска: границы кусков — это границы слов («Б И Б Л И О…» | «С П И С О К»)
      let s = fixOcrSpacing(it.str);
      if (prevEnd != null && it.x - prevEnd > it.size * 0.2 && !/\s$/.test(l.runs.map((r) => r.t).join('')) && !/^\s/.test(s)) s = ' ' + s;
      const r = l.runs[l.runs.length - 1], sz = Math.round(it.size * 2) / 2;
      // пробел между кусками берёт оформление предыдущего куска, а не следующего
      if (r && s[0] === ' ' && (r.b !== it.bold || r.i !== it.it || r.bg !== it.bg)) { r.t += ' '; s = s.slice(1); }
      if (r && r.b === it.bold && r.va === va && r.i === it.it && r.fam === it.fam && (r.sz === sz || va) && r.bg === it.bg) r.t += s;
      else l.runs.push({ t: s, b: it.bold, i: it.it, fam: it.fam, sz, bg: it.bg, va });
      prevEnd = it.x + it.w;
    }
    // «математические» буквы (𝜆, 𝑥) есть не во всех шрифтах Word — заменяем обычными
    for (const r of l.runs) r.t = r.t.replace(/[\u{1D400}-\u{1D7FF}]/gu, (ch) => ch.normalize('NFKC'));
    l.text = l.runs.map((r) => r.t).join('').replace(/\s+/g, ' ').trim();
    l.bold = l.runs.every((r) => r.b || !r.t.trim());
  }
  // самые частые гарнитура и размер страницы: их не повторяем у каждого куска (в DOCX станут основным стилем)
  const famCount = {};
  for (const l of lines) for (const r of l.runs) if (!r.va) famCount[r.fam + '|' + r.sz] = (famCount[r.fam + '|' + r.sz] || 0) + r.t.length;
  const runHtml = (r, boldAll) => {
    let t = escapeHtml(r.t);
    if (r.va) t = `<${r.va}>${t.trim()}</${r.va}>`;
    const css = [r.fam && `font-family:'${r.fam}'`, !r.va && r.sz && `font-size:${r.sz}pt`, r.bg && `background-color:${r.bg}`].filter(Boolean).join(';');
    if (css) t = `<span style="${css}">${t}</span>`;
    if (r.i) t = `<i>${t}</i>`;
    return r.b && !boldAll ? `<b>${t}</b>` : t;
  };
  // номера страниц в колонтитулах в текст не берём
  const sheetY = (l) => l.y - (l.y > H * 0.5 ? colY.moved || 0 : 0); // строки под колонками сдвинуты вниз: место на листе — прежнее
  const pageNumber = (l) => PAGE_NUMBER.test(l.text) && (l.y > H * 0.9 || l.y < H * 0.08);
  const allLines = lines.filter((l) => l.text).sort((p, q) => p.y - q.y);
  // верхняя и нижняя строки, отделённые от текста, — возможно, колонтитулы; решит runningTitles по всем страницам
  const edges = edgeLines(allLines, sheetY, H);
  const textLines = allLines.filter((l) => !pageNumber(l) && !edges.top.includes(l) && !edges.bottom.includes(l));

  // типичные размеры: основной шрифт, межстрочный интервал, поля текста
  const median = (arr) => { if (!arr.length) return 0; const s = [...arr].sort((a, b) => a - b); return s[Math.floor(s.length / 2)]; };
  const bodySize = median(textLines.flatMap((l) => Array(Math.min(50, l.text.length)).fill(Math.round(l.size * 2) / 2))) || 11;
  const gaps = [];
  for (let i = 1; i < textLines.length; i++) {
    const g = textLines[i].y - textLines[i - 1].y;
    if (g > 0 && Math.abs(textLines[i].size - bodySize) < 1 && Math.abs(textLines[i - 1].size - bodySize) < 1) gaps.push(g);
  }
  const lineGap = median(gaps) || bodySize * 1.3;
  // поля текста: по строкам и таблицам (на странице может быть почти одна таблица)
  const starts = textLines.map((l) => Math.round(l.x0)).sort((a, b) => a - b);
  // на титульном листе строк мало и половина из них — по центру: середина списка попала бы на них
  let left = (starts.length <= 12 ? starts[Math.floor(starts.length / 4)] : median(starts)) || Math.min(...allLines.map((l) => l.x0), 1e6) % 1e6;
  let right = Math.max(...textLines.map((l) => l.x1), 0);
  const tableDx = (t) => (colY.dx ? colY.dx(t.x0, t.x1) : 0); // таблица из правой колонки стоит теперь в левой
  if (tables.length) { left = Math.min(left || 1e9, ...tables.map((t) => t.x0 - tableDx(t))); right = Math.max(right, ...tables.map((t) => t.x1 - tableDx(t))); }
  // текст по ширине: правый край полных строк. FineReader теряет знак переноса — такая строка
  // короче полной ровно на ширину дефиса (≈ 0,2–0,7 кегля), по этому и узнаём перенос
  // (верхняя четверть, а не медиана: строк с потерянным дефисом бывает почти половина)
  // в полосе с двумя колонками край — у колонки, а не у заголовка во всю ширину
  const inCols = (y) => (colY.areas || []).some((a) => y > a.y0 && y < a.y1);
  const rightOf = (l) => (colY.areas && inCols(l.y) ? colY.right : right);
  const quarter = (ls, lim) => { const a = ls.filter((l) => l.x1 > lim - l.size * 1.5).map((l) => l.x1).sort((p, q) => q - p); return a.length ? a[Math.floor(a.length / 4)] : lim; };
  const colLines = colY.areas ? textLines.filter((l) => inCols(l.y)) : [];
  const colFull = colLines.length ? quarter(colLines, colY.right) : 0, wideFull = quarter(colLines.length ? textLines.filter((l) => !inCols(l.y)) : textLines, right);
  const fullRight = (l) => (colLines.length && inCols(l.y) ? colFull : wideFull);
  const justified = textLines.filter((l) => Math.abs(fullRight(l) - l.x1) < l.size * 0.12).length >= Math.max(3, textLines.length * 0.25);
  const wordBreak = (l, next) => /[а-яёa-z]$/i.test(l.text) && /^[а-яёa-z]/.test(next.text);
  const lostHyphen = (l, next) => justified && wordBreak(l, next) && fullRight(l) - l.x1 >= l.size * 0.18 && fullRight(l) - l.x1 <= l.size * 0.75;
  // Дефисы потеряны (а не просто стоят у края)? Тогда стык строк «буква | строчная буква» помечаем:
  // перенос это или пробел, решит словарь всего документа (resolveLineBreaks). Подсказка по геометрии:
  // ⁣ — строка короче на ширину дефиса, ⁤ — строка полная.
  let geo = 0, explicit = 0, breaks = 0;
  for (let i = 1; i < textLines.length; i++) {
    const a = textLines[i - 1], b = textLines[i];
    if (/[а-яёa-z]-$/i.test(a.text) && /^[а-яёa-z]/.test(b.text)) explicit++;
    else if (wordBreak(a, b)) { breaks++; if (lostHyphen(a, b)) geo++; }
  }
  // распознанный скан (FineReader) — всегда; обычный PDF — если переносы есть, а дефисов на концах строк нет
  const markBreaks = scanBg || (justified && (geo > explicit || (explicit === 0 && breaks >= 3)));

  // строки → абзацы
  const headingLike = (l) => l.size >= bodySize * 1.12 || (l.bold && l.text.length < 90);
  const isCentered = (l) => l.x0 > left + l.size * 3 && Math.abs((l.x0 + l.x1) / 2 - (left + rightOf(l)) / 2) < l.size * 1.5;
  const paras = [];
  const edgeOf = (l) => (edges.top.includes(l) ? 3 : edges.bottom.includes(l) ? 4 : 0);
  let cur = null;
  // пункт списка: маркер, «1.», «2)», «а)» (но не «т. д.» и не инициалы)
  const listRe = /^([•●▪■◦○∙·–—*]|\d{1,3}[.)]|[a-zа-яё]\))\s/i;
  for (const l of [...edges.top, ...textLines, ...edges.bottom]) {
    const prev = cur && cur.lines[cur.lines.length - 1];
    let br = !cur;
    if (prev) {
      const gap = l.y - prev.y;
      if (edgeOf(l) !== edgeOf(prev) || gap > lineGap * 1.45 || gap < 0 || (colY.areas && inCols(l.y) !== inCols(prev.y))) br = true;                          // увеличенный интервал
      else if (Math.abs(l.size - prev.size) > Math.max(1, prev.size * 0.12)) br = true; // другой размер шрифта
      else if (l.bold !== prev.bold && (l.bold || prev.bold)) br = true;       // жирная строка-заголовок
      else if (listRe.test(l.text)) br = true;                                 // пункт списка
      else if (isCentered(l) !== isCentered(prev)) br = true;                  // другое выравнивание (заголовок → подпись)
      // прошлая строка короткая — абзац кончился (кроме многострочных заголовков: у них все строки короткие)
      else if (prev.x1 < rightOf(prev) - prev.size * 4 && !/[,;:\-]$/.test(prev.text) && !(headingLike(prev) && headingLike(l))) br = true;
      else if (l.x0 > left + l.size * 1.2 && Math.abs(prev.x0 - left) < l.size) br = true; // красная строка
    }
    if (br) { cur = { lines: [], size: l.size, edge: edgeOf(l) }; paras.push(cur); }
    cur.lines.push(l);
  }

  for (let i = paras.length - 1; i >= 0; i--) {
    const p = paras[i];
    if (!headingLike(p.lines[0]) && ownLines(p.lines.map((l) => l.text))) paras.splice(i, 1, ...p.lines.map((l) => ({ lines: [l], size: l.size, edge: p.edge })));
  }

  // край текста для отступов — самое левое место, где начинается заметная часть строк: на листе, где отступ у большинства, left стоит на нём
  const near = (x) => textLines.filter((l) => Math.abs(l.x0 - x) < 2).length;
  const flush = Math.min(left, ...textLines.map((l) => l.x0).filter((x) => near(x) >= Math.max(3, textLines.length * 0.08)));
  const blocks = [];
  for (const [kind, ls] of [[3, edges.top], [4, edges.bottom]]) {
    if (ls.length) blocks.push({ y: ls[0].y - ls[0].size, html: `<meta data-bc-page="-${kind},${paras.filter((p) => p.edge === kind).length},${[ls[0].y - ls[0].size, H - sheetY(ls.at(-1)) - ls.at(-1).size * 0.25].map((v) => Math.max(0, Math.round(v * 10) / 10)).join(',')}">` });
  }
  for (const p of paras) {
    let html = '';
    for (let i = 0; i < p.lines.length; i++) {
      const l = p.lines[i];
      const boldAll = p.lines.every((x) => x.bold);
      let part = l.runs.map((r) => runHtml(r, boldAll)).join('').replace(/\s+/g, ' ').replace(/^((?:<[^>]+>)*) /, '$1').replace(/ ((?:<\/[^>]+>)*)$/, '$1');
      if (i > 0) {
        // перенос слова: «конвер-» + «тация» → «конвертация»
        if (/[a-zа-яё]-$/i.test(html.replace(/<[^>]+>/g, '')) && /^[a-zа-яё]/.test(l.text)) html = html.replace(/-(<\/b>)?$/, '$1');
        else if (markBreaks && wordBreak(p.lines[i - 1], l)) html += lostHyphen(p.lines[i - 1], l) ? '⁣' : '⁤';
        else html += ' ';
      }
      html += part;
    }
    const allBold = p.lines.every((x) => x.bold);
    const x0 = Math.min(...p.lines.map((l) => l.x0)), x1 = Math.max(...p.lines.map((l) => l.x1));
    const edge = rightOf(p.lines[0]);
    const centered = x0 > left + p.size * 3 && Math.abs((x0 + x1) / 2 - (left + edge) / 2) < p.size * 1.5;
    const rightAl = !centered && x0 > left + p.size * 3 && Math.abs(x1 - edge) < p.size;
    // по ширине: все строки, кроме последней, доходят до правого края
    const just = !centered && p.lines.length >= 2 && p.lines.slice(0, -1).every((l) => edge - l.x1 < l.size * 0.8);
    const ratio = p.size / bodySize;
    const text = p.lines.map((l) => l.text).join(' ');
    let tag = 'p';
    if (ratio >= 1.7) tag = 'h1';
    else if (ratio >= 1.35) tag = 'h2';
    else if ((ratio >= 1.12 || allBold) && text.length < 150 && p.lines.length <= 3) tag = 'h3';
    if (tag === 'h3' && allBold && ratio < 1.12 && !/^[\dIVX]+[.)]?\s|^[А-ЯA-Z]/.test(text)) tag = 'p';
    const body = tag === 'p' && allBold ? `<b>${html}</b>` : html;
    // красная строка и отступ слева — от края текста; у одной строки отступ считаем красной строкой
    const rest = p.lines.slice(1).map((l) => l.x0 - flush), even = rest.length > 0 && Math.max(...rest) - Math.min(...rest) < p.size * 0.35;
    const firstX = p.lines[0].x0 - flush, shift = (v) => (v > 4 && v < (edge - left) * 0.6 ? v : 0);
    const indL = centered || rightAl ? 0 : even ? shift(Math.min(...rest)) : 0;
    const indF = centered || rightAl ? 0 : rest.length && !even ? 0 : (firstX > -4 && Math.abs(firstX - indL) > 4 && Math.abs(firstX - indL) < 150 ? firstX - indL : 0);
    const css = [centered ? 'text-align:center' : rightAl ? 'text-align:right' : just ? 'text-align:justify' : '',
      indL && `margin-left:${Math.round(indL * 10) / 10}pt`, indF && `text-indent:${Math.round(indF * 10) / 10}pt`].filter(Boolean).join(';');
    const style = css ? ` style="${css}"` : '';
    if (listRe.test(text) && tag === 'p') blocks.push({ y: p.lines[0].y - p.size, html: `<p class="li"${style}>${body}</p>` });
    else blocks.push({ y: p.lines[0].y - p.size, html: `<${tag}${style}>${body}</${tag}>` });
  }

  // рисунки внутри ячеек таблицы на скане
  if (canvas) for (const cell of tables.flatMap((t) => t.rows.flat())) {
    if (!cell || !cell.fig) continue;
    const m = cell.fig, k = canvas.width / vp.width, fit = Math.min(1, (cell.w - 8) / m.w), o = document.createElement('canvas');
    o.width = Math.max(1, Math.round(m.w * k)); o.height = Math.max(1, Math.round(m.h * k));
    o.getContext('2d').drawImage(canvas, m.x * k, m.y * k, m.w * k, m.h * k, 0, 0, o.width, o.height);
    const img = `<img ${await pdfPhotoSrc(o, state.images)} width="${Math.round(m.w * fit * 4 / 3)}" height="${Math.round(m.h * fit * 4 / 3)}">`;
    o.width = o.height = 0;
    cell.html = cell.onlyFig || !cell.html ? img : `${cell.html}<br>${img}`;
  }
  for (const t of tables) blocks.push({ y: colY(t.y0, t.x0, t.x1), html: pdfTableHtml(t) });

  // картинки: положение по матрице преобразования, вырезаем с отрисованной страницы
  const inTable = (m) => tables.some((t) => m.x >= t.x0 - 2 && m.x + m.w <= t.x1 + 2 && m.y >= t.y0 - 2 && m.y + m.h <= t.y1 + 2);
  // фото, стоящие рядом в ряд, — одной картинкой, иначе в документе они встанут столбиком (если между ними нет текста)
  const words = allEls.filter((e) => e.str.trim());
  const noText = ([x0, y0, x1, y1]) => !words.some((e) => { const cx = e.x + (e.w || 0) / 2, cy = e.y - e.size * 0.35; return cx > x0 && cx < x1 && cy > y0 && cy < y1; });
  const rows = mergeFigureRects(imgs.filter((m) => !inTable(m)).map((m) => [m.x, m.y, m.x + m.w, m.y + m.h]), noText)
    .map(([x0, y0, x1, y1]) => ({ x: x0, y: y0, w: x1 - x0, h: y1 - y0 }));
  const crops = [...rows, ...figs];
  if (crops.length) {
    // DOCX: фото подробнее, чем лист в масштабе 2, сохраняются в своём размере
    const maxArea = IS_IOS || IS_PHONE ? 8e6 : 40e6, own = new Map();
    if (state.images && !canvas) for (const m of crops) {
      const k = Math.max(0, ...imgs.filter((q) => q.x + q.w / 2 > m.x && q.x + q.w / 2 < m.x + m.w && q.y + q.h / 2 > m.y && q.y + q.h / 2 < m.y + m.h).map((q) => q.k));
      const fit = Math.min(canvasFit(m.w, m.h, k), Math.sqrt(maxArea / (m.w * m.h)));
      if (fit > 2.1) own.set(m, fit);
    }
    // одно фото, поверх которого ничего не нарисовано: крупнее его самого не сохраняем — деталей не прибавится, только вес
    const P = pdfjsLib.OPS, plain = state.images && ops && !ops.fnArray.some((f) => f === P.constructPath || f === P.shadingFill || f === P.paintImageMaskXObject);
    const photoScale = (m) => {
      const q = plain && noText([m.x, m.y, m.x + m.w, m.y + m.h]) ? imgs.filter((i) => i.x < m.x + m.w && i.x + i.w > m.x && i.y < m.y + m.h && i.y + i.h > m.y) : [];
      return q.length === 1 && q[0].k && q[0].w * q[0].h > m.w * m.h * 0.97 ? Math.max(1, Math.min(2, q[0].k)) : 2;
    };
    let c = canvas;
    // каждая отрисовка заново расшифровывает страницу: несколько фото вырезаем с одного подробного листа, если он помещается
    if (own.size > 1) {
      const k = Math.max(...own.values()), fit = Math.min(canvasFit(vp.width, H, k), Math.sqrt(maxArea / (vp.width * H)));
      if (fit >= k * 0.9 || own.size > 12) { try { c = await renderPdfRegion(page, { x: 0, y: 0, w: vp.width, h: H }, Math.max(2, fit)); } catch { c = null; } }
    }
    for (const m of crops) {
      const w = Math.round(m.w * 4 / 3), h = Math.round(m.h * 4 / 3), want = own.get(m) || 0;
      let src = '';
      // одно фото — отдельной отрисовкой; холст освобождается сразу, до следующего фото
      if (want && !c) {
        let o = null;
        try { o = await renderPdfRegion(page, m, want); src = await pdfPhotoSrc(o, state.images); }
        catch (e) { console.warn('Фото в родном размере не помещается в память, беру обычное:', e); }
        if (o) o.width = o.height = 0;
      }
      if (!src) {
        const sheet = c || (c = await renderPdfPage(page, vp.width * 2)), k = sheet.width / vp.width, z = Math.min(k, Math.max(photoScale(m), want)) / k;
        const o = document.createElement('canvas');
        o.width = Math.max(1, Math.round(m.w * k * z)); o.height = Math.max(1, Math.round(m.h * k * z));
        const og = o.getContext('2d');
        og.imageSmoothingQuality = 'high';
        og.drawImage(sheet, m.x * k, m.y * k, m.w * k, m.h * k, 0, 0, o.width, o.height);
        src = await pdfPhotoSrc(o, state.images);
        o.width = o.height = 0;
      }
      blocks.push({ y: colY(m.y, m.x, m.x + m.w), html: `<p style="text-align:center"><img ${src} width="${w}" height="${h}"></p>` });
    }
    if (c) c.width = c.height = 0;
  }
  if (canvas) canvas.width = canvas.height = 0;
  try { page.cleanup(); } catch { /* освобождаем память страницы */ }
  // метки начала и конца двух колонок: DOCX сделает из них разделы, остальные форматы их не замечают
  for (const a of colY.areas || []) {
    blocks.push({ y: a.y0, html: `<meta data-bc-page="-2,${colY.cols.map((v) => Math.round(v * 10) / 10).join(',')}">` });
    blocks.push({ y: a.y1, html: `<meta data-bc-page="-1,${a.long ? 1 : 0}">` });
  }
  blocks.sort((p, q) => p.y - q.y);
  // размер листа, поля, интервалы — для DOCX (страница как в PDF)
  if (textLines.length < 3) {
    // титул, лист с одним рисунком: полей по двум строкам не узнать, но размер листа и заполнение нужны; последняя 1 — «короткий лист»
    const ends = [...textLines.map((l) => l.y), ...tables.map((q) => q.y1), ...crops.map((m) => m.y + m.h)];
    const side = Math.max(18, Math.min(72, ...textLines.map((l) => l.x0), ...tables.map((q) => q.x0), ...crops.map((m) => m.x)));
    const top = Math.max(18, Math.min(72, ...textLines.map((l) => l.y - l.size), ...tables.map((q) => q.y0), ...crops.map((m) => m.y)));
    if (ends.length) blocks.unshift({ y: -1, html: `<meta data-bc-page="${[vp.width, H, side, side, top, Math.min(57, top), 8, 1.15, Math.max(...ends) / H, 0, 1].map((v) => Math.round(v * 100) / 100).join(',')}">` });
  } else {
    // межстрочный интервал — только по строкам внутри абзацев (промежутки между абзацами не в счёт)
    const inGaps = [], body = paras.filter((q) => !q.edge);
    for (const q of body) for (let i = 1; i < q.lines.length; i++) { const g = q.lines[i].y - q.lines[i - 1].y; if (g > 0 && Math.abs(q.lines[i].size - bodySize) < 1) inGaps.push(g); }
    // координаты в PDF часто округлены (шаг то 30, то 30,75 пт): середина списка ошибается на полпункта, и за страницу набегает
    // лишняя строка — берём среднее по обычным промежуткам
    const usual = (a) => { const m = median(a), b = a.filter((v) => Math.abs(v - m) <= 0.9); return b.length ? b.reduce((p, q) => p + q, 0) / b.length : m; };
    const lineIn = inGaps.length >= 2 ? usual(inGaps) : bodySize * 1.15;
    const paraGaps = [];
    for (let i = 1; i < body.length; i++) { const a = body[i - 1].lines.at(-1), b = body[i].lines[0]; const g = b.y - a.y - lineIn; if (g > 0 && g < lineIn * 3 && Math.abs(a.size - bodySize) < 1 && Math.abs(b.size - bodySize) < 1) paraGaps.push(g); }
    const yTop = Math.min(textLines[0].y - textLines[0].size, ...tables.map((t) => t.y0)), yBot = Math.max(textLines.at(-1).y, ...tables.map((t) => colY(t.y0, t.x0, t.x1) + t.y1 - t.y0), ...crops.map((m) => colY(m.y, m.x, m.x + m.w) + m.h)); // картинки тоже заполняют лист; место — как у уже сдвинутых строк
    const top = Math.max(18, yTop), bottom = Math.max(18, H - (colY.moved ? yBot - colY.moved : yBot));
    // две колонки: правая перенесена под левую — правое поле считаем по исходному краю текста
    const minX = Math.min(...textLines.map((l) => l.x0), ...tables.map((t) => t.x0)), maxX = Math.max(right, ...textLines.map((l) => l.x1), colY.xMax || 0);
    // 2 % ширины справа — запас: ширина строки в Word чуть другая, и последнее слово уходило бы на новую строку
    // последнее число — насколько заполнен лист: короткая страница значит, что автор сам начал новую
    const meta = [vp.width, H, Math.max(18, minX), Math.max(18, vp.width - maxX - (maxX - minX) * 0.02), top, Math.min(bottom, 57), usual(paraGaps) || 0, lineIn / bodySize, (yBot - (colY.moved || 0)) / H].map((v) => Math.round(v * 1000) / 1000);
    blocks.unshift({ y: -1, html: `<meta data-bc-page="${meta.join(',')}">` });
  }
  return blocks.map((b) => b.html).join('\n');
}

const PAGE_NUMBER = /^[-–—\s]*\d{1,4}[-–—\s]*$/;
/** Строки у верхнего и нижнего края листа (до двух), отделённые от текста промежутком больше обычного */
function edgeLines(lines, sheetY, H) {
  const rows = [];
  for (const l of lines) { const r = rows.at(-1); if (r && Math.abs(l.y - r[0].y) < 3) r.push(l); else rows.push([l]); }
  const steps = rows.slice(1).map((r, i) => r[0].y - rows[i][0].y).filter((g) => g > 0).sort((a, b) => a - b);
  const step = steps[Math.floor(steps.length / 2)] || 0, usual = (s) => Math.max(Math.min(step, s * 2), s * 1.2); // на листе с одной таблицей строк мало, и шаг не узнать
  const pick = (order, near) => {
    for (let n = Math.min(order.length > 3 ? 2 : 1, order.length - 1); n > 0; n--) {
      const a = order[n - 1], b = order[n], size = Math.max(a[0].size, b[0].size);
      if (order.slice(0, n).every((r) => near(sheetY(r[0]))) && Math.abs(sheetY(b[0]) - sheetY(a[0])) > usual(size) * (Math.abs(a[0].x0 - b[0].x0) > size || Math.abs(a[0].size - b[0].size) > 1 ? 1.2 : 1.45)) return order.slice(0, n).flat();
    }
    return [];
  };
  return { top: pick(rows, (y) => y < H * 0.12), bottom: pick([...rows].reverse(), (y) => y > H * 0.88).sort((a, b) => a.y - b.y) };
}

/** Имя шрифта PDF → гарнитура для Word */
const PDF_FONTS = [[/times|tinos|liberation ?serif/i, 'Times New Roman'], [/arial|helvetica|arimo|liberation ?sans/i, 'Arial'], [/calibri|carlito/i, 'Calibri'], [/cambria|caladea/i, 'Cambria'],
  [/courier|cousine|liberation ?mono/i, 'Courier New'], [/consolas/i, 'Consolas'], [/georgia/i, 'Georgia'], [/verdana/i, 'Verdana'], [/tahoma/i, 'Tahoma'], [/segoe ?ui/i, 'Segoe UI'],
  [/garamond/i, 'Garamond'], [/bookman/i, 'Bookman Old Style'], [/century ?gothic/i, 'Century Gothic'], [/trebuchet/i, 'Trebuchet MS'], [/pt ?sans|ptsans/i, 'PT Sans'], [/pt ?serif|ptserif/i, 'PT Serif'],
  [/roboto/i, 'Roboto'], [/open ?sans/i, 'Open Sans'], [/noto ?serif/i, 'Noto Serif'], [/noto ?sans/i, 'Noto Sans'], [/dejavu ?serif/i, 'DejaVu Serif'], [/dejavu ?sans/i, 'DejaVu Sans'],
  [/symbol/i, 'Symbol'], [/wingdings/i, 'Wingdings'], [/gost|гост/i, 'GOST type A']];
function pdfFontFamily(name, style) {
  const n = String(name || '').replace(/^[A-Z]{6}\+/, '');
  for (const [re, fam] of PDF_FONTS) if (re.test(n)) return fam;
  // встроенный шрифт без понятного имени — по типу: с засечками / моноширинный / без засечек
  const gen = style && style.fontFamily;
  if (!n || /^g_d\d|^f\d+$|^T\d|^F\d+$/i.test(n)) return gen === 'serif' ? 'Times New Roman' : gen === 'monospace' ? 'Courier New' : 'Arial';
  const clean = n.replace(/[-,_]?(bold|italic|oblique|regular|roman|light|medium|semibold|black|condensed|narrow|bd|it|ps|mt)+$/gi, '').replace(/(PS)?MT$/, '').replace(/([a-z])([A-Z])/g, '$1 $2').trim();
  return clean.length >= 3 ? clean : 'Arial';
}

/** Цветные заливки страницы (маркер под текстом): [{x0,y0,x1,y1,color}], координаты сверху вниз */
function pdfFills(ops, H, W) {
  const out = [];
  if (!ops || !window.pdfjsLib) return out;
  const OPS = pdfjsLib.OPS;
  const mul = (m, n) => [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3], m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]];
  const hex = (a) => {
    if (typeof a[0] === 'string') return a[0].toLowerCase();
    const c = a.length === 1 && a[0] && a[0].length === 3 ? a[0] : a;
    return '#' + [0, 1, 2].map((i) => Math.round(+c[i] || 0).toString(16).padStart(2, '0')).join('');
  };
  let ctm = [1, 0, 0, 1, 0, 0], fill = '#000000';
  const stack = [];
  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i], args = ops.argsArray[i];
    if (fn === OPS.save) stack.push([ctm, fill]);
    else if (fn === OPS.restore) [ctm, fill] = stack.pop() || [ctm, fill];
    else if (fn === OPS.transform) ctm = mul(ctm, args);
    else if (fn === OPS.paintFormXObjectBegin) { stack.push([ctm, fill]); if (args && args[0]) ctm = mul(ctm, args[0]); }
    else if (fn === OPS.paintFormXObjectEnd) [ctm, fill] = stack.pop() || [ctm, fill];
    else if (fn === OPS.setFillRGBColor) { try { fill = hex(args); } catch { /* другой вид цвета */ } }
    else if (fn === OPS.constructPath) {
      const next = ops.fnArray[i + 1];
      if (next !== OPS.fill && next !== OPS.eoFill) continue;
      const [sub, coords] = args;
      const xs = [], ys = [];
      let k = 0;
      for (const op of sub) {
        const n = op === OPS.rectangle ? 4 : op === OPS.curveTo ? 6 : op === OPS.curveTo2 || op === OPS.curveTo3 ? 4 : op === OPS.closePath ? 0 : 2;
        if (op === OPS.rectangle) { const [x, y, w, h] = coords.slice(k, k + 4); for (const [u, v] of [[x, y], [x + w, y + h]]) { xs.push(ctm[0] * u + ctm[2] * v + ctm[4]); ys.push(H - (ctm[1] * u + ctm[3] * v + ctm[5])); } }
        else if (n) { const u = coords[k + n - 2], v = coords[k + n - 1]; xs.push(ctm[0] * u + ctm[2] * v + ctm[4]); ys.push(H - (ctm[1] * u + ctm[3] * v + ctm[5])); }
        k += n;
      }
      if (!xs.length) continue;
      const r = { x0: Math.min(...xs), x1: Math.max(...xs), y0: Math.min(...ys), y1: Math.max(...ys), color: fill };
      const v = parseInt(fill.slice(1), 16), rr = v >> 16, gg = v >> 8 & 255, bb = v & 255;
      // белый, чёрный и серый фон, а также крупные плашки — не маркер
      if (Math.max(rr, gg, bb) - Math.min(rr, gg, bb) < 24 || r.x1 - r.x0 < 3 || r.y1 - r.y0 < 3 || (r.x1 - r.x0) * (r.y1 - r.y0) > W * H * 0.15) continue;
      out.push(r);
    }
  }
  return out;
}

function djvuPageText(page) {
  let text = '';
  try { text = page.getText() || ''; } catch { return ''; }
  text = text.replace(/\u0000/g, '');
  try {
    // собираем текст по строкам (зоны типа 5), а не по отдельным словам
    const lines = [];
    const walk = (z) => {
      if (z.type === 5) lines.push(text.substr(z.textStart, z.textLength).replace(/\s+/g, ' ').trim());
      else (z.children || []).forEach(walk);
    };
    const zone = page.getPageTextZone();
    if (zone) walk(zone);
    if (lines.length) return lines.filter(Boolean).join('\n');
  } catch { /* нет разметки зон — используем сырой текст */ }
  return text;
}

async function* djvuPages(file) {
  await loadLib('djvu');
  let doc;
  try { doc = new DjVu.Document(await file.arrayBuffer()); }
  catch { throw new Error('Не удалось открыть DjVu (файл повреждён или это не DjVu).'); }
  const total = doc.getPagesQuantity();
  for (let p = 1; p <= total; p++) {
    const page = await doc.getPage(p);
    const text = djvuPageText(page);
    const canvas = () => {
      const img = page.getImageData();
      const c = document.createElement('canvas');
      c.width = img.width; c.height = img.height;
      c.getContext('2d').putImageData(img, 0, 0);
      return c;
    };
    yield { index: p, total, text, canvas, release: () => { try { page.reset(); } catch { /* ignore */ } } };
  }
}

const pagesOf = (file, ext, opt) => (ext === 'pdf' ? pdfPages(file, 1700, opt) : ext === 'xps' ? xpsPages(file) : djvuPages(file));

/**
 * Метки листов: номер страницы, с которой начинается лист другого размера → метка (размер, поля). Поля берём с первой обычной
 * страницы этого размера, верхнее — по страницам, где текст начинается выше: у первой страницы над заголовком бывает лишний отступ.
 */
function sheetMetas(pages) {
  const out = new Map();
  let group = null;
  const close = () => {
    if (!group) return;
    const usual = group.metas.filter((m) => !m[10]), main = [...(usual[0] || group.metas[0])];
    const tops = usual.map((m) => m[4]).sort((a, b) => a - b);
    // лишний отступ первой страницы остаётся отступом перед её первым абзацем
    if (tops.length > 1) { const top = Math.min(main[4], tops[Math.floor((tops.length - 1) / 4)]); main[9] = usual[0] === group.metas[0] ? Math.round((main[4] - top) * 100) / 100 : 0; main[4] = top; }
    out.set(group.from, `<meta data-bc-page="${main.join(',')}">\n`);
  };
  pages.forEach((h, i) => {
    const mm = h.match(/^\s*<meta data-bc-page="([\d.,-]*)">/);
    if (!mm) return;
    const m = mm[1].split(',').map(Number);
    if (!(m[0] > 0)) return;
    if (group && Math.abs(group.metas[0][0] - m[0]) <= m[0] * 0.03 && Math.abs(group.metas[0][1] - m[1]) <= m[1] * 0.03) { group.metas.push(m); return; }
    close();
    group = { from: group ? i : 0, metas: [m] };
  });
  close();
  return out;
}

const HF_PAGE = '\uE001', HF_TOTAL = '\uE002'; // место номера страницы и числа страниц в тексте колонтитула
/**
 * Колонтитулы: крайняя строка листа, которая повторяется на большинстве страниц дословно или с номером, растущим вместе со страницей.
 * Со страниц такие строки убираются, а разметка для DOCX возвращается отдельно; остальные крайние строки остаются в тексте.
 */
function runningTitles(pages) {
  const found = [3, 4].map((kind) => pages.map((h, i) => {
    const m = new RegExp(`<meta data-bc-page="-${kind},(\\d),([\\d.]+),([\\d.]+)">\\n((?:[^\\n]*(?:\\n|$)){1,4})`).exec(h);
    if (!m) return null;
    const html = m[4].split('\n').slice(0, +m[1]);
    return { i, mark: m[0].slice(0, m[0].length - m[4].length), html, top: +m[2], bottom: +m[3], text: html.map((x) => x.replace(/<[^>]+>/g, '')).join('\n') };
  }));
  if (!found.flat().some(Boolean)) return { pages, xml: '' };
  // номер первой страницы: чаще всего встречающаяся разность «число в строке − порядковый номер»
  const diff = new Map();
  for (const e of found.flat()) if (e) for (const n of new Set((e.text.match(/\d{1,4}/g) || []).map((x) => +x - e.i))) diff.set(n, (diff.get(n) || 0) + 1);
  const best = [...diff].sort((a, b) => b[1] - a[1])[0], from = best && best[1] > 1 ? best[0] : null;
  const total = String(pages.length);
  const mask = (e, s) => s.replace(new RegExp(`((?:из|of|/)\\s*)${total}(?!\\d)`, 'gi'), `$1${HF_TOTAL}`).replace(/\d{1,4}/g, (n) => (from !== null && +n - e.i === from ? HF_PAGE : n));
  const out = pages.slice();
  let xml = '', numbered = false;
  found.forEach((list, k) => {
    const count = new Map();
    for (const e of list) if (e) { e.key = mask(e, e.text); count.set(e.key, (count.get(e.key) || 0) + 1); }
    const top = [...count].sort((a, b) => b[1] - a[1])[0];
    const key = top && top[1] >= Math.max(2, (pages.length - 1) * 0.6) ? top[0] : null;
    let sample = null;
    for (const e of list) {
      if (!e) continue;
      const running = e.key === key, block = e.html.join('\n');
      if (running) sample = sample || e;
      const stay = running ? [] : e.html.filter((x) => !PAGE_NUMBER.test(x.replace(/<[^>]+>/g, '')));
      let h = out[e.i].replace(e.mark + block, () => stay.join('\n')).replace(/\n{2,}/g, '\n');
      // строка осталась в тексте — поле листа начинается с неё
      if (stay.length) h = h.replace(/^(\s*<meta data-bc-page=")([^"]*)/, (m, a, v) => {
        const p = v.split(',').map(Number);
        if (!(p[0] > 0)) return m;
        if (k === 0) p[4] = Math.max(18, Math.min(p[4], e.top)); else { p[5] = Math.max(18, Math.min(p[5], e.bottom)); p[8] = Math.max(p[8], Math.round((1 - e.bottom / p[1]) * 1000) / 1000); }
        return a + p.join(',');
      });
      out[e.i] = h;
    }
    if (!sample) return;
    // на странице с заголовком промежуток под колонтитулом другой: узнаём строку по тексту, поле берём с обычной страницы
    const margin = +(/^\s*<meta data-bc-page="([^"]*)/.exec(pages[sample.i]) || ['', ''])[1].split(',')[k ? 5 : 4];
    list.forEach((e, i) => {
      if (e && e.key === key) return;
      const L = out[i].split('\n'), step = k ? -1 : 1;
      let at = k ? L.length - 1 : 0;
      while (L[at] !== undefined && /^\s*(<meta [^>]*>\s*)?$/.test(L[at])) at += step;
      if (L[at] === undefined || mask({ i }, L[at].replace(/<[^>]+>/g, '')) !== key) return;
      L.splice(at, 1);
      list[i] = { i, key };
      out[i] = L.join('\n').replace(/^(\s*<meta data-bc-page=")([^"]*)/, (m, a, v) => { const p = v.split(','); if (margin > 0 && p[0] > 0) p[k ? 5 : 4] = margin; return a + p.join(','); });
    });
    if (key.includes(HF_PAGE)) numbered = true;
    const body = sample.html.map((x) => x.replace(/(^|>)([^<]+)/g, (m, a, s) => a + mask(sample, s))).join('\n');
    const first = !list[0] || list[0].key !== key ? 1 : 0; // на первой странице (титуле) колонтитула нет
    xml += `<meta data-bc-page="-${k + 3},${k ? sample.bottom : sample.top},${first}">\n${body}\n`;
  });
  return { pages: out, xml: xml && `${xml}<meta data-bc-page="-5,${numbered ? from : 1}">\n` };
}

/**
 * Страницы → один документ. Абзац, разорванный границей страницы («…и по-» | «луавтоматического…»),
 * склеивается. В книге (много таких разрывов) разрывы страниц не ставятся: текст идёт сплошным потоком,
 * иначе в Word каждая маленькая страница книги заканчивается пустым местом.
 */
function joinPages(source, docx) {
  const { pages, xml } = runningTitles(source);
  // в DOCX колонтитулы — настоящие; в остальных форматах — один раз (верхний в начале, нижний в конце), а строка с номером страницы не нужна
  const once = (kind) => { const m = new RegExp(`<meta data-bc-page="-${kind},[^>]*>\\n([\\s\\S]*?)<meta `).exec(xml); return m ? m[1].split('\n').filter((x) => !x.includes(HF_PAGE)).join('\n') : ''; };
  const titles = docx ? xml : once(3), ending = docx ? '' : once(4);
  const out = [], fullAt = [], newSheet = new Set(), sheets = sheetMetas(pages);
  let pageNo = 0, lastCols = null; // промежуток и ширина последних колонок
  let merges = 0;
  const marked = pages.some((h) => /[⁣⁤]/.test(h));
  for (let h of pages) {
    // сведения о листе (размер, поля) — отдельно; в документ идут только с первой страницы
    const mm = h.match(/^\s*<meta data-bc-page="([^"]*)">\s*/);
    if (mm) h = h.slice(mm[0].length);
    const fill = mm ? +mm[1].split(',')[8] : 1;
    // лист другого размера или повёрнутый — в Word это свой раздел, с новой страницы
    const own = sheets.get(pageNo++);
    const opened = [...h.matchAll(/<meta data-bc-page="-2,([\d.,]+)">/g)].pop(), was = lastCols, geo = opened && opened[1].split(',').map(Number);
    if (own && out.length) { lastCols = geo || null; out.push(own + h); fullAt.push(fill); newSheet.add(out.length - 1); continue; }
    // колонки продолжаются на следующей странице — это один раздел: метки «конец» и «начало» на стыке не нужны
    const prevCols = out.length && /<meta data-bc-page="-1,[01]">\s*$/.test(out[out.length - 1]) && /^\s*<meta data-bc-page="-2,([\d.,]+)">\s*/.exec(h);
    if (geo) lastCols = geo;
    if (prevCols && was) {
      const a = was, b = prevCols[1].split(',').map(Number);
      if (a.length === b.length && a.every((v, i) => Math.abs(v - b[i]) < 25)) {
        out[out.length - 1] = out[out.length - 1].replace(/\s*<meta data-bc-page="-1,[01]">\s*$/, '');
        h = h.slice(prevCols[0].length);
      }
    }
    const prev = out[out.length - 1];
    const m = h.match(/^\s*<p(?: style="(?:text-align:justify)?;?(?:margin-left:[\d.]+pt)?")?>([\s\S]*?)<\/p>/); // с красной строки начинается новый абзац
    if (prev != null && m && /<\/p>\s*$/.test(prev)) {
      const tail = prev.replace(/<\/p>\s*$/, '').replace(/<[^>]+>/g, '');
      const head = m[1].replace(/<[^>]+>/g, '').trimStart();
      // абзац не закончен: нет точки в конце, а следующая страница начинается со строчной буквы
      if (/[a-zа-яё,;\-–—]$/i.test(tail.trimEnd()) && /^[a-zа-яё]/.test(head)) {
        const hyph = /[a-zа-яё]-$/i.test(tail.trimEnd());
        // «буква | буква» на стыке страниц — возможно, перенос без дефиса: решит словарь документа
        const sep = hyph ? '' : marked && /[a-zа-яё]$/i.test(tail.trimEnd()) ? '⁤' : ' ';
        out[out.length - 1] = prev.replace(/\s*<\/p>\s*$/, '').replace(/-((?:<\/[^>]+>)*)$/, hyph ? '$1' : '-$1') + sep + m[1].trimStart() + '</p>' + h.slice(m[0].length);
        merges++;
        fullAt[fullAt.length - 1] = fill; // дальше важно, где кончилась эта страница
        continue;
      }
    }
    out.push(h);
    fullAt.push(fill);
  }
  const book = pages.length > 3 && merges >= (pages.length - 1) * 0.15;
  // разрыв страницы — только после листа, который кончается заметно раньше низа (так задумал автор);
  // после полного листа текст просто продолжается, иначе в Word появятся полупустые страницы
  // лист с одними картинками — отдельная страница: иначе в Word фото с разных страниц встают на одну
  const figure = out.map((h) => /<img\b/.test(h) && !h.replace(/<[^>]+>/g, '').trim());
  const joined = out.map((h, i) => (i ? (book || newSheet.has(i) || (!figure[i - 1] && !figure[i] && (fullAt[i - 1] || 1) > 0.78) ? '\n' : '\n<hr>\n') : '') + h).join('');
  return resolveLineBreaks((sheets.get(0) || '') + titles + (titles && !docx ? '\n' : '') + joined + (ending && '\n' + ending));
}

/**
 * Стыки строк, помеченные при разборе PDF (FineReader теряет дефис переноса): «до⁣кументация» → «документация»,
 * «позволяют⁤получать» → «позволяют получать». Решаем по словарю этого же документа:
 * слово целиком встречается в тексте — перенос; обе части — обычные слова — пробел; иначе — по геометрии строки.
 */
const WORD_PREFIX = /^(про|раз|рас|вы|пре|пере|воз|вос|ис|низ|меж)$/; // приставки: отдельным словом на конце строки почти не бывают
function resolveLineBreaks(html) {
  if (!/[⁣⁤]/.test(html)) return html;
  const vocab = new Set(), prefixes = new Set();
  const plain = html.replace(/[a-zа-яё]+(?:<[^>]*>)*[⁣⁤](?:<[^>]*>)*[a-zа-яё]+/gi, ' ').replace(/<[^>]+>/g, ' ').toLowerCase();
  for (const w of plain.match(/[a-zа-яё]+/g) || []) {
    if (vocab.has(w)) continue;
    vocab.add(w);
    for (let i = 3; i < w.length; i++) prefixes.add(w.slice(0, i));
  }
  // одна и та же пара на стыке 3 раза и больше — повторяющаяся строка из двух слов, а не перенос слова
  const pairs = new Map();
  for (const m of html.matchAll(/([a-zа-яё]+)(?:<[^>]*>)*[⁣⁤](?:<[^>]*>)*([a-zа-яё]+)/gi)) { const k = (m[1] + ' ' + m[2]).toLowerCase(); pairs.set(k, (pairs.get(k) || 0) + 1); }
  // у строк со своим шрифтом между половинами стоят теги: «мягких</span>⁣<span…>французских»
  return html.replace(/([a-zа-яё]+)((?:<[^>]*>)*)([⁣⁤])((?:<[^>]*>)*)([a-zа-яё]+)/gi, (m, a, t1, mark, t2, b) => {
    const A = a.toLowerCase(), B = b.toLowerCase(), join = a + t1 + t2 + b, space = `${a} ${t1}${t2}${b}`;
    if (vocab.has(A + B)) return join;                      // слово целиком есть в тексте
    if (pairs.get(A + ' ' + B) >= 3) return space;
    const va = vocab.has(A), vb = vocab.has(B);
    // строка короче ровно на дефис — почти всегда перенос (в проверенной книге — 368 случаев из 371); в словарь
    // попадают и обрывки («барабан | ных»), поэтому известная вторая часть ещё не повод ставить пробел
    if (mark === '⁣') {
      if (!va && !(vb && A.length >= 8 && B.length >= 6)) return join;
      if (WORD_PREFIX.test(A) || (va && !vb && (A.length <= 4 || B.length <= 4))) return join;
    }
    if (va && vb) return space;                             // два обычных слова
    if (va && B.length <= 3 && /[а-яё]/i.test(B) && A.length >= 3) return join;                   // окончание: «сопровождает|ся»
    // «назна|чают» — есть «назначение», «назначать»; целое первое слово («с | помощью») склеиваем, только если строка короче на дефис
    if ((!va || mark === '⁣') && prefixes.has(A + B.slice(0, A.length <= 3 ? 3 : 2))) return join;
    if (vb && A.length >= 4) return space;                  // вторая часть — известное слово: «пространственная | структура»
    return mark === '⁣' && !va ? join : space;         // остальное — по длине строки
  }).replace(/⁣/g, '').replace(/⁤/g, ' ');
}

/** Сколько страниц сжимать одновременно: пределы — в perf-config.js */
function encodeThreads() {
  const lim = (typeof PERF_CONFIG !== 'undefined' && PERF_CONFIG.pdfReadThreads) || { reserveCores: 1, maxDesktop: 2 };
  return IS_IOS ? 1 : Math.max(1, Math.min(IS_PHONE ? 2 : lim.maxDesktop, (navigator.hardwareConcurrency || 2) - lim.reserveCores));
}

/** Страницы → картинки (одна страница — один файл, несколько — ZIP). */
async function pagesToImages(file, ext, target, opts, onProgress, onStatus) {
  const type = MIME[target];
  const auto = target !== 'png' && opts.quality >= 1 && (target !== 'webp' || CAN_WEBP);
  const files = [];
  // страницы сжимаются одновременно в нескольких потоках — столько же, сколько у чтения PDF; на телефоне не больше двух (память)
  const threads = encodeThreads();
  const busy = new Set();
  let failed = null, done = 0;
  for await (const pg of pagesOf(file, ext, { dpi: 200, draw: true })) {
    onStatus(`Страница ${pg.index} из ${pg.total}…`);
    const c = await pg.canvas();
    if (target === 'jpg') { // JPG без прозрачности
      const ctx = c.getContext('2d');
      ctx.globalCompositeOperation = 'destination-over';
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, c.width, c.height);
    }
    // PNG страниц через OxiPNG — в 2–3 раза меньше; JPG/WEBP страниц почти не выигрывают, а времени уходит больше
    const job = (async () => {
      const blob = (target === 'png' && await codecEncode(c, target, undefined, { threads })) || (auto ? (await fitQuality(c, type, file.size / pg.total * 1.05)).blob : await canvasToBlob(c, type, opts.quality));
      files.push({ index: pg.index, blob });
      c.width = c.height = 0;
      onProgress(++done / pg.total);
    })().catch((e) => { failed = failed || e; }).finally(() => busy.delete(job));
    busy.add(job);
    // огромные листы (чертежи) — по одному, остальные — по числу потоков
    while (busy.size >= (c.width * c.height > 12e6 ? 1 : threads)) await Promise.race(busy);
    if (failed) throw failed;
    if (pg.release) pg.release();
  }
  await Promise.all(busy);
  if (failed) throw failed;
  files.sort((a, b) => a.index - b.index);
  if (files.length === 1) return files[0].blob;
  await loadLib('jszip');
  const zip = new JSZip();
  const pad = String(files.length).length;
  const base = baseOf(file.name);
  for (const f of files) zip.file(`${base}_стр${String(f.index).padStart(pad, '0')}.${target}`, f.blob);
  return { blob: await zip.generateAsync({ type: 'blob' }), ext: 'zip', note: `${files.length} стр. в ZIP` };
}

/** DjVu → PDF: страницы как изображения (внешний вид сохраняется полностью). */
async function pagesToPdf(file, ext, opts, onProgress, onStatus) {
  const pdf = await createImagePdf();
  for await (const pg of pagesOf(file, ext)) {
    onStatus(`Страница ${pg.index} из ${pg.total}…`);
    let c = await pg.canvas();
    if (c.width > 1700) { // ~200 dpi для A4: чётко, но PDF не раздувается
      const k = 1700 / c.width;
      const s = document.createElement('canvas');
      s.width = 1700; s.height = Math.round(c.height * k);
      const sctx = s.getContext('2d');
      sctx.imageSmoothingQuality = 'high';
      sctx.drawImage(c, 0, 0, s.width, s.height);
      c.width = c.height = 0;
      c = s;
    }
    pdf.add(c, opts.quality || 0.92, c.width / 1700 * 595); // ширина страницы ≈ A4
    c.width = c.height = 0;
    if (pg.release) pg.release();
    onProgress(pg.index / pg.total * 0.95);
    await tick();
  }
  return pdf.blob();
}

/**
 * PDF → Excel: таблицы восстанавливаются по положению текста на странице —
 * строки по вертикали, колонки по общим левым краям. Каждая страница — отдельный лист.
 */
async function pdfToXlsx(file, onProgress, onStatus) {
  const pdfjs = await getPdfJs();
  const pdf = await pdfjs.getDocument({ data: new Uint8Array(await file.arrayBuffer()), ...PDFJS_OPTS() }).promise;
  try { return await pdfDocToXlsx(pdfjs, pdf, onProgress, onStatus); } finally { pdf.destroy().catch(() => {}); } // закрываем поток pdf.js
}

async function pdfDocToXlsx(pdfjs, pdf, onProgress, onStatus) {
  await loadLib('xlsx');
  const wb = XLSX.utils.book_new();
  const toCell = (s) => {
    const t = s.replace(/ /g, ' ').trim();
    // «1 200,50» / «-15.5» / «12%» → число, чтобы в Excel можно было считать
    if (/^-?\d{1,3}([  ]\d{3})*([.,]\d+)?$|^-?\d+([.,]\d+)?$/.test(t)) return Number(t.replace(/[  ]/g, '').replace(',', '.'));
    return t;
  };
  let anyText = false, ocrPages = 0;
  // сканы (страницы без текста) распознаём заранее и одновременно в нескольких потоках, а не по одной
  const scanPages = [], textOf = new Map(); // текст страниц запоминаем: второй раз не разбираем
  for (let p = 1; p <= pdf.numPages; p++) {
    onStatus(`Чтение: страница ${p} из ${pdf.numPages}…`);
    const tc = await pdfText(await pdf.getPage(p));
    textOf.set(p, tc);
    if (!tc.items.some((it) => it.str && it.str.trim())) scanPages.push(p);
  }
  const ocrJobs = new Map();
  if (scanPages.length) {
    if (!ocrWorkerPromise) onStatus('Загрузка модуля распознавания текста (один раз)…');
    const runner = await ocrRunner(scanPages.length);
    let ocrDone = 0;
    for (const p of scanPages) {
      const job = runner.run(async (worker) => {
        const page = await pdf.getPage(p);
        const vp = page.getViewport({ scale: 1 });
        const c = await renderPdfPage(page, 2000);
        const k = vp.width / c.width;
        const segs = imageSegments(canvasLum(c), k);
        // линии таблицы стираем: иначе распознавание принимает их за «|», «[» и путает цифры рядом
        const g = c.getContext('2d');
        g.fillStyle = '#fff';
        for (const sgm of segs.hs) g.fillRect(sgm.a / k - 1, sgm.y / k - 2, (sgm.b - sgm.a) / k + 2, 4);
        for (const sgm of segs.vs) g.fillRect(sgm.x / k - 2, sgm.a / k - 1, 4, (sgm.b - sgm.a) / k + 2);
        const { data } = await worker.recognize(c, {}, { text: true, blocks: true, hocr: false, tsv: false });
        c.width = c.height = 0;
        onStatus(`Распознавание таблиц: готово ${++ocrDone} из ${scanPages.length}…`);
        return { data, segs, k };
      });
      job.catch(() => {}); // ошибку покажет основной цикл
      ocrJobs.set(p, job);
    }
  }
  for (let p = 1; p <= pdf.numPages; p++) {
    onStatus(`Таблицы: страница ${p} из ${pdf.numPages}…`);
    const page = await pdf.getPage(p);
    const vp = page.getViewport({ scale: 1 });
    const tcp = textOf.get(p) || await pdfText(page);
    textOf.delete(p);
    let items = tcp.items
      .filter((it) => it.str && it.str.trim())
      .map((it) => {
        const tx = pdfjs.Util.transform(vp.transform, it.transform);
        const h = Math.hypot(tx[2], tx[3]) || 10;
        return { s: it.str, x: tx[4], y: tx[5], w: (it.width || it.str.length * h * 0.5) * vp.scale, h };
      });
    // линии таблиц: у PDF — из рисования страницы, у скана — с картинки
    let segs = null;
    if (!items.length) {
      // скан: распознаём слова с их положением
      // результат уже распознаётся в фоне (см. выше)
      if (!ocrJobs.has(p)) continue;
      const job = await ocrJobs.get(p);
      const { data, k } = job;
      segs = job.segs;
      const words = data.words || (data.blocks || []).flatMap((b) => b.paragraphs.flatMap((pp) => pp.lines.flatMap((l) => l.words)));
      items = words.filter((w) => w.text && w.text.trim() && w.confidence > 25 && !/^[|{}[\]_\-—–=~.:;,'"`]+$/.test(w.text.trim()))
        .map((w) => ({ s: w.text.trim().replace(/^[|[\]{}]+|[|[\]{}]+$/g, ''), x: w.bbox.x0 * k, y: w.bbox.y1 * k, w: (w.bbox.x1 - w.bbox.x0) * k, h: Math.max(4, (w.bbox.y1 - w.bbox.y0) * k) }))
        .filter((it) => it.s);
      if (items.length) ocrPages++;
    } else {
      try { segs = pdfSegments(uprightOps(await page.getOperatorList(), pdfUpright(vp)), vp.height); } catch { segs = null; }
    }
    if (!items.length) continue;
    anyText = true;
    // таблицы с рамками → отдельные листы с объединёнными ячейками
    if (segs) {
      const grid = gridTables(segs.hs, segs.vs, items.map((it) => ({ str: it.s, x: it.x, y: it.y, w: it.w, size: it.h, bold: false })));
      // фото даёт «сетку» из сотен пустых клеток — это не таблица
      const real = (t) => { const cells = t.rows.flat().filter(Boolean); const all = t.rows.length * t.rows[0].length; return all < 200 || cells.filter((c) => c.text).length >= all * 0.02; };
      if (grid.tables.some(real)) {
        grid.tables.forEach((t, ti) => {
          const aoa = t.rows.map((r) => r.map((c) => (c ? toCell(c.text) : '')));
          const ws = XLSX.utils.aoa_to_sheet(aoa);
          ws['!merges'] = [];
          t.rows.forEach((r, ri) => r.forEach((c, ci) => { if (c && (c.colspan > 1 || c.rowspan > 1)) ws['!merges'].push({ s: { r: ri, c: ci }, e: { r: ri + c.rowspan - 1, c: ci + c.colspan - 1 } }); }));
          // ширины столбцов по самой длинной строке
          ws['!cols'] = (aoa[0] || []).map((_, ci) => ({ wch: Math.min(60, Math.max(6, ...aoa.map((r) => String(r[ci] ?? '').length))) }));
          XLSX.utils.book_append_sheet(wb, ws, grid.tables.length > 1 ? `Стр. ${p} — табл. ${ti + 1}` : `Стр. ${p}`);
        });
        onProgress(p / pdf.numPages);
        continue;
      }
    }
    // строки: элементы с близкой базовой линией
    items.sort((a, b) => a.y - b.y || a.x - b.x);
    const lines = [];
    for (const it of items) {
      const line = lines[lines.length - 1];
      if (line && Math.abs(line.y - it.y) < Math.min(line.h, it.h) * 0.5) line.items.push(it);
      else lines.push({ y: it.y, h: it.h, items: [it] });
    }
    // ячейки: внутри строки склеиваем соседние куски, если промежуток меньше ~1 символа
    const rows = lines.map((l) => {
      const cells = [];
      for (const it of l.items.sort((a, b) => a.x - b.x)) {
        const last = cells[cells.length - 1];
        if (last && it.x - (last.x + last.w) < it.h * 0.9) { last.s += (it.x - (last.x + last.w) > it.h * 0.15 ? ' ' : '') + it.s; last.w = it.x + it.w - last.x; }
        else cells.push({ ...it });
      }
      return cells;
    });
    // колонки: кластеризуем левые края ячеек всех строк
    const xs = rows.flat().map((c) => c.x).sort((a, b) => a - b);
    const cols = [];
    for (const x of xs) { if (!cols.length || x - cols[cols.length - 1].max > 12) cols.push({ min: x, max: x }); else cols[cols.length - 1].max = x; }
    const colOf = (x) => { let best = 0, d = Infinity; cols.forEach((c, i) => { const dd = x < c.min ? c.min - x : x > c.max ? x - c.max : 0; if (dd < d) { d = dd; best = i; } }); return best; };
    const aoa = rows.map((cells) => {
      const r = new Array(cols.length).fill('');
      for (const c of cells) { const i = colOf(c.x); r[i] = r[i] === '' ? toCell(c.s) : `${r[i]} ${c.s}`; }
      return r;
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), `Стр. ${p}`);
    onProgress(p / pdf.numPages);
  }
  if (!anyText) throw new Error('Текст не найден — даже распознавание ничего не нашло.');
  return { blob: new Blob([XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true })], { type: MIME.xlsx }), ext: 'xlsx', note: `${wb.SheetNames.length} лист(ов)${ocrPages ? `, распознано стр.: ${ocrPages}` : ''}` };
}

/** Фото или скан таблицы → Excel: картинка становится страницей PDF без текста, дальше — распознавание с сеткой */
async function imageToXlsx(file, ext, opts, onProgress, onStatus) {
  const pdf = await convertImage(file, ext, 'pdf', { ...opts, maxWidth: null }, () => {}, onStatus);
  const blob = pdf instanceof Blob ? pdf : pdf.blob;
  return pdfToXlsx(new File([blob], 'scan.pdf'), onProgress, onStatus);
}

/** Текст всех страниц; страницы без текстового слоя (сканы) распознаются OCR. */
/** Страница целиком картинкой (обложка); почти белая страница — пропускается */
/** Какую долю страницы занимают картинки (скан — одна картинка на весь лист) → { cover, count } */
async function pdfImageCover(page) {
  try {
    // intent 'print' — тот же список операций, что потом рисует renderPdfPage: pdf.js не разбирает страницу дважды
    const OPS = pdfjsLib.OPS, ops = await page.getOperatorList({ intent: 'print' });
    const v = page.getViewport({ scale: 1 }), area = v.width * v.height;
    const mul = (m, n) => [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3], m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]];
    // начальная матрица — от листа PDF к листу на экране: учитывает поворот страницы и сдвиг начала координат
    let ctm = v.transform.slice(), best = 0, count = 0, native = 0;
    const rects = [];
    const st = [];
    for (let i = 0; i < ops.fnArray.length; i++) {
      const f = ops.fnArray[i];
      if (f === OPS.save) st.push(ctm);
      else if (f === OPS.restore) ctm = st.pop() || ctm;
      else if (f === OPS.transform) ctm = mul(ctm, ops.argsArray[i]);
      else if (f === OPS.paintFormXObjectBegin) { st.push(ctm); if (ops.argsArray[i] && ops.argsArray[i][0]) ctm = mul(ctm, ops.argsArray[i][0]); }
      else if (f === OPS.paintFormXObjectEnd) ctm = st.pop() || ctm;
      else if (f === OPS.paintImageXObject || f === OPS.paintInlineImageXObject || f === OPS.paintJpegXObject) {
        // площадь картинки на листе (с учётом поворота)
        const w = Math.hypot(ctm[0], ctm[1]), h = Math.hypot(ctm[2], ctm[3]);
        if (w * h > area * 0.01) {
          native = Math.max(native, ops.argsArray[i][1] / Math.max(1, w), ops.argsArray[i][2] / Math.max(1, h));
          count++; best = Math.max(best, Math.min(1, (w * h) / area));
          // рамка на листе (сверху вниз, в pt): углы единичного квадрата картинки
          const pts = [[0, 0], [1, 0], [0, 1], [1, 1]].map(([u, q]) => [ctm[0] * u + ctm[2] * q + ctm[4], ctm[1] * u + ctm[3] * q + ctm[5]]);
          const xs = pts.map((t) => t[0]), ys = pts.map((t) => t[1]);
          rects.push([Math.max(0, Math.min(...xs)), Math.max(0, Math.min(...ys)), Math.min(v.width, Math.max(...xs)), Math.min(v.height, Math.max(...ys))]);
        }
      }
    }
    // на странице только картинки: рисовать её подробнее, чем они сами, незачем — деталей не прибавится, только вес. native — их точек на pt
    // контур в pdf.js 6 всегда приходит через constructPath (отдельная fill — пустая); текст из одних пробелов не виден
    const drawn = [OPS.constructPath, OPS.shadingFill, OPS.paintImageMaskXObject, OPS.paintImageMaskXObjectGroup, OPS.paintImageMaskXObjectRepeat];
    const seen = (f, i) => drawn.includes(f) || (f === OPS.showText && (ops.argsArray[i][0] || []).some((g) => g && typeof g === 'object' && String(g.unicode || '?').trim()));
    return { cover: best, count, rects, native: ops.fnArray.some(seen) ? 0 : native };
  } catch { return { cover: 1, count: 1, rects: [] }; }
}

/** Наложенные рисунки и рисунки, стоящие рядом в одном ряду, — одна картинка: так их расположение не меняется */
function mergeFigureRects(rects, allow = () => true) {
  const list = rects.map((q) => q.slice());
  for (let again = true; again;) {
    again = false;
    for (let i = 0; i < list.length && !again; i++) for (let j = i + 1; j < list.length; j++) {
      const a = list[i], b = list[j];
      const common = Math.min(a[3], b[3]) - Math.max(a[1], b[1]);
      const over = common > 0 && a[0] < b[2] && a[2] > b[0];
      if (!over && common < Math.min(a[3] - a[1], b[3] - b[1]) * 0.3) continue;
      const all = [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])];
      if (!allow(all)) continue;
      list[i] = all;
      list.splice(j, 1);
      again = true;
      break;
    }
  }
  return list.sort((a, b) => a[1] - b[1] || a[0] - b[0]);
}

/** Рамки (в pt) всего, что нарисовано на странице вне известных картинок */
function inkOutside(c, pageWpt, rects) {
  const W = 600, H = Math.max(1, Math.round(W * c.height / c.width)), pt = pageWpt / W;
  const s = document.createElement('canvas'); s.width = W; s.height = H;
  const g = s.getContext('2d', { willReadFrequently: true });
  g.drawImage(c, 0, 0, W, H);
  g.fillStyle = '#fff';
  for (const [x0, y0, x1, y1] of rects) g.fillRect(x0 / pt - 2, y0 / pt - 2, (x1 - x0) / pt + 4, (y1 - y0) / pt + 4);
  const d = g.getImageData(0, 0, W, H).data, gap = Math.max(2, Math.round(12 / pt)), out = [];
  s.width = s.height = 0; // холсты освобождаем сразу: в Safari на iPhone общий предел памяти на них
  let box = null, blank = 0;
  const flush = () => { if (box && (box[2] - box[0] >= 3 || box[3] - box[1] >= 3)) out.push([Math.max(0, box[0] - 1) * pt, Math.max(0, box[1] - 1) * pt, Math.min(W, box[2] + 2) * pt, Math.min(H, box[3] + 2) * pt]); box = null; };
  for (let y = 0; y < H; y++) {
    let a = -1, b = -1;
    for (let x = 0; x < W; x++) { const i = (y * W + x) * 4; if (Math.min(d[i], d[i + 1], d[i + 2]) < 235) { if (a < 0) a = x; b = x; } }
    if (a < 0) { if (++blank >= gap) flush(); continue; }
    blank = 0;
    box = box ? [Math.min(box[0], a), box[1], Math.max(box[2], b), y] : [a, y, b, y];
  }
  flush();
  return out;
}

/**
 * Страница-рисунок (фото, графики) → картинки в документ: белые поля обрезаются, рисунки, разделённые
 * пустой полосой, становятся отдельными картинками своего настоящего размера.
 */
function cutFigureHtml(c, pageWpt, [x0, y0, x1, y1]) {
  const k = c.width / pageWpt;
  const sx = Math.max(0, Math.floor(x0 * k)), sy = Math.max(0, Math.floor(y0 * k));
  const sw = Math.max(1, Math.min(c.width - sx, Math.ceil((x1 - x0) * k))), sh = Math.max(1, Math.min(c.height - sy, Math.ceil((y1 - y0) * k)));
  const cut = document.createElement('canvas'); cut.width = sw; cut.height = sh;
  cut.getContext('2d').drawImage(c, sx, sy, sw, sh, 0, 0, sw, sh);
  const wPx = Math.round((x1 - x0) * 96 / 72), hPx = Math.round((y1 - y0) * 96 / 72);
  const mid = (x0 + x1) / 2 / pageWpt, src = cut.toDataURL('image/jpeg', 0.9);
  cut.width = cut.height = 0;
  return `<p${Math.abs(mid - 0.5) < 0.06 && x1 - x0 < pageWpt * 0.7 ? ' style="text-align:center"' : ''}><img src="${src}" width="${wPx}" height="${hPx}"></p>`;
}

function pageFiguresHtml(c, pageWpt, rects) {
  // рамки картинок известны из PDF — вырезаем ровно их (рисунок с белыми местами внутри не режется на куски)
  if (rects && rects.length) {
    const k = c.width / pageWpt;
    // к рамкам добавляем то, что нарисовано линиями вне их (схемы, подписи кривыми, мелкие значки)
    const merged = mergeFigureRects([...rects, ...inkOutside(c, pageWpt, rects)]);
    return merged.map((r) => cutFigureHtml(c, pageWpt, r)).join('\n');
  }
  const W = 300, H = Math.max(1, Math.round(W * c.height / c.width));
  const s = document.createElement('canvas'); s.width = W; s.height = H;
  const g = s.getContext('2d', { willReadFrequently: true });
  g.drawImage(c, 0, 0, W, H);
  const d = g.getImageData(0, 0, W, H).data;
  const ink = (x, y) => { const i = (y * W + x) * 4; return Math.min(d[i], d[i + 1], d[i + 2]) < 235; };
  const rowInk = new Uint16Array(H);
  for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) if (ink(x, y)) rowInk[y]++;
  const ptPerPx = pageWpt / W, gap = Math.max(2, Math.round(12 / ptPerPx));
  // полосы строк с «чернилами», разделённые пустыми промежутками от 12 pt
  const bands = [];
  let y0 = -1, blank = 0;
  for (let y = 0; y <= H; y++) {
    const on = y < H && rowInk[y] > 1;
    if (on) { if (y0 < 0) y0 = y; blank = 0; }
    else if (y0 >= 0 && (++blank >= gap || y === H)) { bands.push([y0, y - blank + 1]); y0 = -1; blank = 0; }
  }
  const out = [];
  for (const [a, b] of bands) {
    if (b - a < 3) continue;
    let x0 = W, x1 = -1;
    for (let y = a; y < b; y++) for (let x = 0; x < W; x++) if (ink(x, y)) { if (x < x0) x0 = x; if (x > x1) x1 = x; }
    if (x1 - x0 < 3) continue;
    const k = c.width / W, pad = 1;
    const sx = Math.max(0, Math.floor((x0 - pad) * k)), sy = Math.max(0, Math.floor((a - pad) * k));
    const sw = Math.min(c.width - sx, Math.ceil((x1 - x0 + 1 + 2 * pad) * k)), sh = Math.min(c.height - sy, Math.ceil((b - a + 2 * pad) * k));
    const cut = document.createElement('canvas'); cut.width = sw; cut.height = sh;
    cut.getContext('2d').drawImage(c, sx, sy, sw, sh, 0, 0, sw, sh);
    // размер в документе — как на странице PDF (px при 96 dpi)
    const wPx = Math.round((x1 - x0 + 1 + 2 * pad) * ptPerPx * 96 / 72), hPx = Math.round(wPx * sh / sw);
    const mid = (x0 + x1) / 2 / W;
    out.push(`<p${Math.abs(mid - 0.5) < 0.06 ? ' style="text-align:center"' : ''}><img src="${cut.toDataURL('image/jpeg', 0.9)}" width="${wPx}" height="${hPx}"></p>`);
  }
  return out.join('\n');
}

function pageImageHtml(c) {
  const s = document.createElement('canvas');
  s.width = 60; s.height = Math.max(1, Math.round(60 * c.height / c.width));
  const sc = s.getContext('2d', { willReadFrequently: true });
  sc.drawImage(c, 0, 0, s.width, s.height);
  const d = sc.getImageData(0, 0, s.width, s.height).data;
  let ink = 0;
  for (let i = 0; i < d.length; i += 4) if (d[i] + d[i + 1] + d[i + 2] < 600) ink++;
  if (ink < s.width * s.height * 0.01) return '';
  const w = 600, h = Math.round(c.height * w / c.width);
  return `<p style="text-align:center"><img src="${c.toDataURL('image/jpeg', 0.85)}" width="${w}" height="${h}"></p>`;
}

async function pagesToHtml(file, ext, onProgress, onStatus, images = null) {
  const pages = [];
  let ocrCount = 0, runner = null, pipe = null, done = 0;
  for await (const pg of pagesOf(file, ext, { parallel: true, images })) {
    const text = pg.text;
    const textless = text.replace(/\s/g, '').length < 10;
    // страница без текста, но и не скан: картинки занимают не весь лист (фото и графики, вставленные в документ)
    let figures = false, cover = null;
    if (textless && pg.imageCover) { cover = await pg.imageCover(); figures = cover.count > 0 && cover.cover < 0.8; }
    if (textless && (pg.textShare >= 0.6 || figures)) {
      // в документе с текстом страница без текста — обложка, рисунок или пустая: вставляем картинкой (распознавать нечего)
      onStatus(`Чтение: страница ${pg.index} из ${pg.total}…`);
      const c = await pg.canvas(cover && cover.native);
      const html = stashImages(pg.pageW ? pageFiguresHtml(c, pg.pageW, figures ? cover.rects : null) : pageImageHtml(c), images);
      c.width = c.height = 0;
      const idx = pages.length;
      pages.push(html);
      if (pipe) pipe.skip(idx, null); else onProgress(pg.index / pg.total * 0.9);
      continue;
    }
    if (text.replace(/\s/g, '').length < 10) {
      // скан: распознаём в нескольких потоках, пока следующие страницы уже рисуются
      ocrCount++;
      const drawing = pg.canvas(); // страница рисуется, пока загружается распознаватель
      drawing.catch(() => {}); // ошибка дойдёт до await ниже
      if (!runner) {
        if (!ocrWorkerPromise) onStatus('Загрузка модуля распознавания текста (один раз)…');
        // сначала один распознаватель: в книге со сканом-обложкой не ждём загрузки четырёх
        runner = await ocrRunner(1);
        pipe = orderedPipe(OCR_POOL_SIZE + 1, (i, t) => { if (t != null) pages[i] = typeof t === 'object' ? stashImages(t.html, images) : ocrTextToHtml(t); onProgress(++done / pg.total * 0.9); });
        for (let k = 0; k < pages.length; k++) pipe.skip(k, null); // страницы до первого скана уже готовы
      }
      // весь документ — скан (текста почти нет) и впереди ещё страницы: остальные распознаватели грузим в фоне сразу,
      // иначе 2–3 страницы шли бы одним потоком; в книге со сканом-обложкой — как раньше, с третьего скана
      if (ocrCount >= 3 || (pg.index < pg.total && !(pg.textShare > 0.2))) runner.grow();
      onStatus(`Распознавание текста: страница ${pg.index} из ${pg.total}…`);
      const c = await drawing;
      const idx = pages.length;
      pages.push('');
      const pw = pg.pageW;
      const oc = ocrSized(c);
      await pipe.submit(idx, runner.run((w) => w.recognize(oc, {}, OCR_TEXT_ONLY)).then(({ data }) => {
        // распознаватель не уверен (рукопись, фото, схема) — бессмысленный текст не нужен, оставляем страницу картинкой
        const words = (data.text.match(/[A-Za-zА-Яа-яЁё]{3,}/g) || []).length;
        if (data.confidence < 55 || words < 3) return { html: pw ? pageFiguresHtml(c, pw) : pageImageHtml(c) };
        return pw ? { html: ocrPageHtml(data, pw / oc.width, pw, pw * oc.height / oc.width, c) } : ocrPageText(data);
      }).finally(() => { c.width = c.height = 0; if (oc !== c) oc.width = oc.height = 0; }));
      if (pg.release) pg.release();
      continue;
    }
    onStatus(`Чтение: страница ${pg.index} из ${pg.total}…`);
    let html = '';
    // PDF с текстовым слоем: абзацы, заголовки и картинки по разметке страницы
    if (pg.html) {
      try { const h = await pg.html(); html = h.trim() ? h : ''; }
      catch (e) { if (e && e.fileLost) throw e; console.warn('Разметка страницы не удалась, беру просто текст:', e); }
    }
    if (pg.release) pg.release();
    const idx = pages.length;
    pages.push(html || textToHtml(text));
    if (pipe) pipe.skip(idx, null); else onProgress(pg.index / pg.total * 0.9);
  }
  if (pipe) await pipe.done();
  // документ из одних рисунков — тоже документ: картинки попадут в Word, HTML и книги
  if (!pages.join('').replace(/<(?!img\b)[^>]+>/g, '').trim()) throw new Error('Текст не найден — даже распознавание ничего не нашло.');
  if (images) await lightenImages(images, file.size);
  if (ocrCount) onStatus(`Распознано страниц: ${ocrCount} из ${pages.length}. Сохранение…`);
  return joinPages(pages.map((h) => h || ''), !!images);
}

/* =========================== ЭЛЕКТРОННЫЕ КНИГИ =========================== */

function resolvePath(base, rel) {
  rel = rel.split('#')[0];
  try { rel = decodeURIComponent(rel); } catch { /* «100%.html» — знак процента как есть */ }
  if (rel.startsWith('/')) return rel.slice(1);
  const parts = base ? base.split('/').filter(Boolean) : [];
  for (const seg of rel.split('/')) {
    if (seg === '..') parts.pop();
    else if (seg && seg !== '.') parts.push(seg);
  }
  return parts.join('/');
}
const dirOf = (p) => (p.includes('/') ? p.slice(0, p.lastIndexOf('/')) : '');
const IMG_MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml', webp: 'image/webp' };

async function zipDataUrl(zip, path) {
  const f = zip.file(path);
  if (!f) return null;
  return `data:${IMG_MIME[extOf(path)] || 'application/octet-stream'};base64,${await f.async('base64')}`;
}

async function epubToHtml(file) {
  await loadLib('jszip');
  const zip = await JSZip.loadAsync(file);
  const cont = zip.file('META-INF/container.xml');
  if (!cont) throw new Error('Повреждённый EPUB: нет container.xml.');
  const xml = (s) => new DOMParser().parseFromString(s, 'application/xml');
  const opfPath = xml(await cont.async('string')).getElementsByTagNameNS('*', 'rootfile')[0]?.getAttribute('full-path');
  if (!opfPath || !zip.file(opfPath)) throw new Error('Повреждённый EPUB: не найдено описание книги.');
  const opf = xml(await zip.file(opfPath).async('string'));
  if (opf.getElementsByTagName('encryption').length || zip.file('META-INF/encryption.xml')) {
    const enc = zip.file('META-INF/encryption.xml') && await zip.file('META-INF/encryption.xml').async('string');
    if (enc && /EncryptedData/.test(enc) && !/obfuscation/i.test(enc)) throw new Error('Книга защищена DRM — конвертировать нельзя.');
  }
  const base = dirOf(opfPath);
  const manifest = {};
  for (const it of opf.getElementsByTagNameNS('*', 'item')) manifest[it.getAttribute('id')] = { href: it.getAttribute('href'), type: it.getAttribute('media-type') || '' };

  const pages = new Map(); // путь → глава
  for (const ref of opf.getElementsByTagNameNS('*', 'itemref')) {
    const it = manifest[ref.getAttribute('idref')];
    if (!it || !/html/.test(it.type)) continue;
    const path = resolvePath(base, it.href);
    const f = zip.file(path);
    if (!f || pages.has(path)) continue;
    const src = await f.async('string');
    let doc = new DOMParser().parseFromString(src, 'application/xhtml+xml');
    if (doc.getElementsByTagName('parsererror').length) doc = new DOMParser().parseFromString(src, 'text/html');
    const body = doc.getElementsByTagName('body')[0];
    if (body) pages.set(path, { doc, body, n: pages.size + 1 });
  }
  // главы сливаются в один текст: метки делаем неповторяющимися, ссылки между главами — внутренними
  for (const { body, n } of pages.values()) {
    for (const el of body.querySelectorAll('[id]')) el.setAttribute('id', `bk${n}-${el.getAttribute('id')}`);
    const first = body.firstElementChild;
    if (first && !first.getAttribute('id')) first.setAttribute('id', `bk${n}`);
  }
  const parts = [];
  for (const [path, { doc, body, n }] of pages) {
    const dir = dirOf(path);
    for (const a of body.querySelectorAll('a[href]')) {
      let [to, id] = a.getAttribute('href').split('#');
      try { id = id && decodeURIComponent(id); } catch { /* метка как есть */ }
      if (/^[a-z][a-z0-9+.-]*:/i.test(to)) continue;
      const page = to ? pages.get(resolvePath(dir, to)) : { body, n };
      if (page) a.setAttribute('href', '#' + (id ? `bk${page.n}-${id}` : page.body.firstElementChild?.getAttribute('id') || ''));
    }
    for (const el of body.getElementsByTagName('*')) {
      const type = el.getAttribute('epub:type') || '', role = el.getAttribute('role') || '';
      if (/noteref/.test(type + role)) el.setAttribute('class', 'noteref');
      else if (/\b(foot|end|rear)note\b/.test(type + ' ' + role)) el.setAttribute('class', 'footnote');
    }
    for (const img of [...body.getElementsByTagName('img')]) {
      const s = img.getAttribute('src');
      if (s && !s.startsWith('data:')) {
        const d = await zipDataUrl(zip, resolvePath(dir, s));
        if (d) img.setAttribute('src', d); else img.remove();
      }
    }
    for (const im of [...body.getElementsByTagName('image')]) { // <svg><image xlink:href>
      let href = '';
      for (const a of im.attributes) if (a.localName === 'href') href = a.value;
      const d = href && await zipDataUrl(zip, resolvePath(dir, href));
      const holder = im.closest('svg') || im;
      if (d) { const img = doc.createElementNS('http://www.w3.org/1999/xhtml', 'img'); img.setAttribute('src', d); holder.replaceWith(img); }
      else holder.remove();
    }
    for (const n of [...body.querySelectorAll('script, style, link')]) n.remove();
    parts.push(body.innerHTML);
  }
  if (!parts.length) throw new Error('В EPUB не найден текст.');
  return parts.join('\n<hr>\n');
}

function fb2ToHtml(text) {
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('Повреждённый FB2 (ошибка в XML).');
  const bin = {};
  for (const b of doc.getElementsByTagNameNS('*', 'binary')) {
    bin[b.getAttribute('id')] = `data:${b.getAttribute('content-type') || 'image/jpeg'};base64,${b.textContent.replace(/\s+/g, '')}`;
  }
  const hrefOf = (el) => { for (const a of el.attributes) if (a.localName === 'href') return a.value.replace(/^#/, ''); return ''; };
  const ids = new Set([...doc.getElementsByTagNameNS('*', 'section')].map((s) => s.getAttribute('id')).filter(Boolean));
  const imgTag = (el) => (bin[hrefOf(el)] ? `<img src="${bin[hrefOf(el)]}">` : '');

  const inline = (node) => [...node.childNodes].map((n) => {
    if (n.nodeType === 3) return escapeHtml(n.textContent);
    if (n.nodeType !== 1) return '';
    const inner = () => inline(n);
    switch (n.localName) {
      case 'strong': return `<strong>${inner()}</strong>`;
      case 'emphasis': return `<em>${inner()}</em>`;
      case 'strikethrough': return `<s>${inner()}</s>`;
      case 'sup': return `<sup>${inner()}</sup>`;
      case 'sub': return `<sub>${inner()}</sub>`;
      case 'code': return `<code>${inner()}</code>`;
      case 'image': return imgTag(n);
      case 'a': {
        const to = hrefOf(n);
        if (ids.has(to)) return n.getAttribute('type') === 'note' ? `<a class="noteref" href="#fb-${escapeXml(to)}"><sup>${inner().replace(/<\/?sup>/g, '')}</sup></a>` : `<a href="#fb-${escapeXml(to)}">${inner()}</a>`;
        const href = safeHref(to); return href ? `<a href="${escapeXml(href)}">${inner()}</a>` : inner(); }
      default: return inner();
    }
  }).join('');

  const block = (node, depth) => [...node.children].map((n) => {
    const h = (lv, s) => `<h${Math.min(lv, 6)}>${s}</h${Math.min(lv, 6)}>`;
    switch (n.localName) {
      case 'section': {
        const id = n.getAttribute('id'), titled = [...n.children].some((c) => c.localName === 'title');
        return (id && !titled ? `<div id="fb-${escapeXml(id)}"></div>` : '') + block(n, depth + 1);
      }
      case 'title': {
        const ps = [...n.children].filter((c) => c.localName === 'p').map(inline);
        const id = node.localName === 'section' && node.getAttribute('id');
        return h(depth + 1, ps.length ? ps.join(' ') : inline(n)).replace('>', id ? ` id="fb-${escapeXml(id)}">` : '>');
      }
      case 'subtitle': return h(depth + 2, inline(n));
      case 'p': return `<p>${inline(n)}</p>`;
      case 'empty-line': return '<br>';
      case 'image': return `<p>${imgTag(n)}</p>`;
      case 'epigraph': case 'cite': case 'annotation': return `<blockquote>${block(n, depth)}</blockquote>`;
      case 'text-author': case 'date': return `<p><em>${inline(n)}</em></p>`;
      case 'poem': return `<div>${block(n, depth)}</div>`;
      case 'stanza': return `<p>${[...n.children].filter((v) => v.localName === 'v').map(inline).join('<br>')}</p>`;
      case 'v': return `<p>${inline(n)}</p>`;
      case 'table': return `<table>${[...n.children].map((tr) => `<tr>${[...tr.children].map((td) => {
        const t = td.localName === 'th' ? 'th' : 'td';
        const cs = td.getAttribute('colspan'), rs = td.getAttribute('rowspan'), al = td.getAttribute('align');
        return `<${t}${cs ? ` colspan="${cs}"` : ''}${rs ? ` rowspan="${rs}"` : ''}${al ? ` style="text-align:${al}"` : ''}>${inline(td)}</${t}>`;
      }).join('')}</tr>`).join('')}</table>`;
      default: return block(n, depth);
    }
  }).join('\n');

  /** Примечания: номер и текст одним абзацем, а не отдельной главой на каждое */
  const notes = (node) => [...node.children].map((n) => {
    if (n.localName !== 'section') return block({ children: [n] }, 0);
    if ([...n.children].some((c) => c.localName === 'section')) return notes(n);
    const [head, rest] = [true, false].map((want) => [...n.children].filter((c) => (c.localName === 'title') === want));
    const num = escapeHtml(head.map((x) => x.textContent.trim()).join(' '));
    const text = block({ children: rest }, 1), id = n.getAttribute('id');
    return `<div class="footnote"${id ? ` id="fb-${escapeXml(id)}"` : ''}>${/^<p>/.test(text) ? text.replace('<p>', `<p>${num ? `<sup>${num}</sup> ` : ''}`) : `<p>${num}</p>${text}`}</div>`;
  }).join('\n');

  const parts = [];
  const cover = doc.getElementsByTagNameNS('*', 'coverpage')[0]?.getElementsByTagNameNS('*', 'image')[0];
  if (cover && imgTag(cover)) parts.push(`<p>${imgTag(cover)}</p>`);
  const bookTitle = doc.getElementsByTagNameNS('*', 'book-title')[0];
  const bodies = [...doc.getElementsByTagNameNS('*', 'body')];
  if (!bodies.length) throw new Error('В FB2 нет текста книги.');
  bodies.forEach((b, i) => {
    const hasTitle = [...b.children].some((c) => c.localName === 'title');
    if (i === 0 && bookTitle && !hasTitle) parts.push(`<h1>${escapeHtml(bookTitle.textContent.trim())}</h1>`);
    const isNotes = i > 0 && /note|comment/i.test(b.getAttribute('name') || '');
    parts.push(isNotes ? `${hasTitle ? '' : '<h1>Примечания</h1>'}${notes(b)}` : block(b, 0));
  });
  return parts.join('\n<hr>\n');
}

/* ---- MOBI / AZW / PRC (PalmDOC) ---- */

function mobiTrailingSize(data, flags) {
  let num = 0;
  const size = data.length;
  for (let f = flags >> 1; f; f >>= 1) {
    if (f & 1) {
      let pos = size - num, result = 0, bitpos = 0;
      while (pos > 0) {
        const v = data[pos - 1];
        result |= (v & 0x7F) << bitpos;
        bitpos += 7; pos--;
        if ((v & 0x80) || bitpos >= 28) break;
      }
      num += result;
    }
  }
  if (flags & 1) num += (data[size - num - 1] & 0x3) + 1;
  return Math.min(num, size);
}

function palmDecompress(src) {
  const out = new Uint8Array(src.length * 9);
  let o = 0, i = 0;
  while (i < src.length) {
    const c = src[i++];
    if (c === 0 || (c >= 0x09 && c <= 0x7F)) out[o++] = c;
    else if (c <= 0x08) { for (let k = 0; k < c && i < src.length; k++) out[o++] = src[i++]; }
    else if (c >= 0xC0) { out[o++] = 0x20; out[o++] = c ^ 0x80; }
    else {
      const v = (c << 8) | src[i++];
      const dist = (v >> 3) & 0x7FF, len = (v & 7) + 3;
      for (let k = 0; k < len; k++) { out[o] = out[o - dist]; o++; }
    }
  }
  return out.subarray(0, o);
}

function imageMimeOf(u8) {
  if (u8[0] === 0xFF && u8[1] === 0xD8) return 'image/jpeg';
  if (u8[0] === 0x89 && u8[1] === 0x50) return 'image/png';
  if (u8[0] === 0x47 && u8[1] === 0x49) return 'image/gif';
  if (u8[0] === 0x42 && u8[1] === 0x4D) return 'image/bmp';
  return null;
}

async function mobiToHtml(file) {
  const buf = new Uint8Array(await file.arrayBuffer());
  const dv = new DataView(buf.buffer);
  const type = String.fromCharCode(...buf.subarray(60, 68));
  if (type !== 'BOOKMOBI' && type !== 'TEXtREAd') throw new Error('Это не книга MOBI/PRC.');
  const n = dv.getUint16(76);
  const offs = [];
  for (let i = 0; i < n; i++) offs.push(dv.getUint32(78 + i * 8));
  offs.push(buf.length);
  const rec = (i) => (i >= 0 && i < n ? buf.subarray(offs[i], offs[i + 1]) : null);
  const r0 = rec(0);
  const d0 = new DataView(r0.buffer, r0.byteOffset, r0.byteLength);
  const compression = d0.getUint16(0);
  const textRecords = d0.getUint16(8);
  if (d0.getUint16(12)) throw new Error('Книга защищена DRM — конвертировать нельзя.');
  if (compression === 17480) throw new Error('Этот MOBI сжат методом HUFF/CDIC — такой вариант не поддерживается.');
  let encoding = 'windows-1252', extraFlags = 0, firstImage = -1;
  if (r0.length > 20 && String.fromCharCode(...r0.subarray(16, 20)) === 'MOBI') {
    const hlen = d0.getUint32(20);
    encoding = d0.getUint32(28) === 65001 ? 'utf-8' : 'windows-1252';
    if (hlen >= 0xE4 && r0.length >= 0xF4) extraFlags = d0.getUint16(0xF2);
    if (r0.length >= 0x70) firstImage = d0.getUint32(0x6C);
  }
  const chunks = [];
  let total = 0;
  for (let i = 1; i <= textRecords && i < n; i++) {
    let r = rec(i);
    r = r.subarray(0, r.length - mobiTrailingSize(r, extraFlags));
    const t = compression === 2 ? palmDecompress(r) : r;
    chunks.push(t); total += t.length;
  }
  const all = new Uint8Array(total);
  let o = 0;
  for (const c of chunks) { all.set(c, o); o += c.length; }
  let html = new TextDecoder(encoding).decode(all);
  if (firstImage > 0 && firstImage < n) {
    html = html.replace(/<img\b[^>]*?recindex=["']?(\d+)["']?[^>]*>/gi, (m, idx) => {
      const r = rec(firstImage + parseInt(idx, 10) - 1);
      const mime = r && imageMimeOf(r);
      return mime ? `<img src="data:${mime};base64,${bytesToBase64(r)}">` : '';
    });
  }
  html = html.replace(/<mbp:pagebreak\s*\/?>/gi, '<hr class="page">').replace(/<\/?mbp:[^>]*>/gi, '');
  if (!/<(p|div|br|h\d)\b/i.test(html)) return textToHtml(html); // старые PRC — простой текст
  const doc = new DOMParser().parseFromString(html, 'text/html');
  doc.querySelectorAll('script, style').forEach((x) => x.remove());
  return doc.body.innerHTML;
}

/* ===================== RTF, ODT, PPTX → HTML ===================== */

/** RTF: текст, абзацы, жирный/курсив/подчёркнутый, таблицы (ячейки через табуляцию), кириллица (\'xx и \uN). */
async function rtfToHtml(rtf) {
  // группы, которые не являются текстом документа
  const SKIP = new Set(['fonttbl', 'colortbl', 'stylesheet', 'info', 'header', 'footer', 'headerl', 'headerr', 'headerf', 'footerl', 'footerr', 'footerf',
    'themedata', 'colorschememapping', 'latentstyles', 'datastore', 'xmlnstbl', 'listtable', 'listoverridetable',
    'rsidtbl', 'generator', 'filetbl', 'revtbl', 'listtext', 'pgdsctbl', 'mmathPr', 'fldinst', 'bkmkstart', 'bkmkend', 'shpinst', 'nonshppict', 'objdata', 'footnote', 'annotation', 'pntext']);
  let codepage = 1252;
  const m = rtf.match(/\\ansicpg(\d+)/);
  if (m) codepage = +m[1];
  let dec;
  try { dec = new TextDecoder('windows-' + codepage); } catch { dec = new TextDecoder('windows-1252'); }

  const items = [];      // абзацы { runs, align } и таблицы { rows }
  let runs = [];
  let st = { b: false, i: false, u: false, s: false, va: null, skip: false, uc: 1, align: '', intbl: false, pict: null };
  const stack = [];
  let bytes = [];
  let skipChars = 0;
  // таблица: описание ячеек строки (\cellx и флаги объединения), собранные ячейки, строки
  let rowDefs = [], curDef = {}, rowCells = [], curCell = [], tableRows = null;
  const flushBytes = () => { if (bytes.length) { addText(dec.decode(new Uint8Array(bytes))); bytes = []; } };
  function addText(t) {
    if (st.skip || !t) return;
    if (st.pict) return;
    const last = runs[runs.length - 1];
    if (last && !last.img && last.b === st.b && last.i === st.i && last.u === st.u && last.s === st.s && last.va === st.va) last.t += t;
    else runs.push({ t, b: st.b, i: st.i, u: st.u, s: st.s, va: st.va });
  }
  const closeTable = () => { if (tableRows) { if (rowCells.length) tableRows.push({ cells: rowCells, defs: rowDefs }); items.push({ rows: tableRows }); tableRows = null; rowCells = []; } };
  const endPara = () => {
    flushBytes();
    if (st.intbl) { curCell.push({ runs, align: st.align }); runs = []; return; }
    closeTable();
    items.push({ runs, align: st.align });
    runs = [];
  };
  const endCell = () => {
    flushBytes();
    if (runs.length || !curCell.length) curCell.push({ runs, align: st.align });
    runs = [];
    rowCells.push(curCell);
    curCell = [];
    if (!tableRows) tableRows = [];
  };
  const endRow = () => { flushBytes(); if (!tableRows) tableRows = []; tableRows.push({ cells: rowCells, defs: rowDefs }); rowCells = []; };
  const finishPict = (p) => {
    const hex = p.hex.join('').replace(/[^0-9a-fA-F]/g, '');
    if (!hex || !p.type) return;
    const u8 = new Uint8Array(hex.length >> 1);
    for (let k = 0; k < u8.length; k++) u8[k] = parseInt(hex.substr(k * 2, 2), 16);
    // размер на странице: \picwgoal/\pichgoal в твипах (1/20 pt) с учётом масштаба
    const w = p.wgoal ? p.wgoal / 20 * (p.scalex || 100) / 100 : null, h = p.hgoal ? p.hgoal / 20 * (p.scaley || 100) / 100 : null;
    runs.push({ img: true, type: p.type, data: u8, w, h });
  };

  for (let i = 0; i < rtf.length; i++) {
    const c = rtf[i];
    if (c === '{') { flushBytes(); stack.push({ ...st }); continue; }
    if (c === '}') {
      flushBytes();
      if (st.pict && stack.length === st.pict.depth) { const p = st.pict; st.pict = null; finishPict(p); }
      const prev = stack.pop() || st;
      // свойства абзаца и таблицы живут дольше группы, где их задали
      st = { ...prev, align: st.align, intbl: st.intbl };
      continue;
    }
    if (c === '\r' || c === '\n') continue;
    if (c !== '\\') {
      if (st.pict) { st.pict.hex.push(c); continue; }
      if (skipChars > 0) { flushBytes(); skipChars--; continue; }
      // «сырые» 8-битные символы в RTF записаны в кодировке документа (например, Windows-1251)
      if (c.charCodeAt(0) >= 0x80) { if (!st.skip) bytes.push(c.charCodeAt(0)); continue; }
      flushBytes();
      addText(c);
      continue;
    }
    const n = rtf[i + 1];
    if (n === '\\' || n === '{' || n === '}') { flushBytes(); if (skipChars > 0) skipChars--; else addText(n); i++; continue; }
    if (n === "'") {
      const hex = parseInt(rtf.substr(i + 2, 2), 16);
      i += 3;
      if (skipChars > 0) { skipChars--; continue; }
      if (!st.skip) bytes.push(hex);
      continue;
    }
    if (n === '*') { st.skip = true; i++; continue; }
    if (n === '~') { flushBytes(); addText(' '); i++; continue; }
    if (n === '_') { flushBytes(); addText('-'); i++; continue; }
    if (n === '-') { i++; continue; }
    const w = /^([a-zA-Z]+)(-?\d+)? ?/.exec(rtf.slice(i + 1, i + 40));
    if (!w) { i++; continue; }
    i += w[0].length;
    const word = w[1], arg = w[2] !== undefined ? +w[2] : null;
    if (SKIP.has(word)) { st.skip = true; continue; }
    if (st.pict) {
      const p = st.pict;
      switch (word) {
        case 'pngblip': p.type = 'png'; break;
        case 'jpegblip': p.type = 'jpeg'; break;
        case 'wmetafile': p.type = 'wmf'; break;
        case 'emfblip': p.type = 'emf'; break;
        case 'picwgoal': p.wgoal = arg; break;
        case 'pichgoal': p.hgoal = arg; break;
        case 'picscalex': p.scalex = arg; break;
        case 'picscaley': p.scaley = arg; break;
        case 'bin': i += arg || 0; break;
      }
      continue;
    }
    switch (word) {
      case 'pict': if (!st.skip) st.pict = { hex: [], depth: stack.length }; break;
      case 'par': case 'sect': endPara(); break;
      case 'page': endPara(); closeTable(); items.push({ pageBreak: true }); break;
      case 'line': flushBytes(); addText('\n'); break;
      case 'tab': flushBytes(); addText('\t'); break;
      case 'pard': flushBytes(); st.align = ''; st.intbl = false; break;
      case 'intbl': st.intbl = true; break;
      case 'qc': st.align = 'center'; break;
      case 'qr': st.align = 'right'; break;
      case 'qj': st.align = 'justify'; break;
      case 'ql': st.align = ''; break;
      case 'trowd': rowDefs = []; curDef = {}; break;
      case 'clmgf': curDef.hm = 'first'; break;
      case 'clmrg': curDef.hm = 'cont'; break;
      case 'clvmgf': curDef.vm = 'first'; break;
      case 'clvmrg': curDef.vm = 'cont'; break;
      case 'cellx': rowDefs.push(curDef); curDef = {}; break;
      case 'cell': case 'nestcell': endCell(); break;
      case 'row': case 'nestrow': endRow(); break;
      case 'b': flushBytes(); st.b = arg !== 0; break;
      case 'i': flushBytes(); st.i = arg !== 0; break;
      case 'ul': flushBytes(); st.u = arg !== 0; break;
      case 'ulnone': flushBytes(); st.u = false; break;
      case 'strike': flushBytes(); st.s = arg !== 0; break;
      case 'super': flushBytes(); st.va = 'sup'; break;
      case 'sub': flushBytes(); st.va = 'sub'; break;
      case 'nosupersub': flushBytes(); st.va = null; break;
      case 'plain': flushBytes(); st.b = st.i = st.u = st.s = false; st.va = null; break;
      case 'uc': st.uc = arg ?? 1; break;
      case 'u': {
        flushBytes();
        addText(String.fromCharCode(arg < 0 ? arg + 65536 : arg));
        skipChars = st.uc;
        break;
      }
      case 'emdash': flushBytes(); addText('—'); break;
      case 'endash': flushBytes(); addText('–'); break;
      case 'lquote': case 'rquote': flushBytes(); addText('’'); break;
      case 'ldblquote': flushBytes(); addText('«'); break;
      case 'rdblquote': flushBytes(); addText('»'); break;
      case 'bullet': flushBytes(); addText('•'); break;
      default: break;
    }
  }
  endPara();
  closeTable();

  // картинки → data URL (WMF/EMF — рисуем сами)
  const allRuns = [];
  const collect = (rs) => rs.forEach((r) => r.img && allRuns.push(r));
  for (const it of items) {
    if (it.runs) collect(it.runs);
    if (it.rows) it.rows.forEach((row) => row.cells.forEach((cell) => cell.forEach((p) => collect(p.runs))));
  }
  for (const r of allRuns) {
    if (r.type === 'png' || r.type === 'jpeg') r.url = `data:image/${r.type};base64,${bytesToBase64(r.data)}`;
    else if (typeof metafileToPng === 'function') {
      try { r.url = await metafileToPng(r.data.buffer.slice(r.data.byteOffset, r.data.byteOffset + r.data.byteLength), r.type); } catch { r.url = null; }
    }
  }

  const runsHtml = (rs) => rs.map((r) => {
    if (r.img) return r.url ? `<img src="${r.url}"${r.w ? ` width="${Math.round(r.w * 4 / 3)}"` : ''}${r.h ? ` height="${Math.round(r.h * 4 / 3)}"` : ''}>` : '';
    let t = escapeHtml(r.t).replace(/\n/g, '<br>').replace(/\t/g, '&emsp;');
    if (r.va) t = `<${r.va}>${t}</${r.va}>`;
    if (r.s) t = `<s>${t}</s>`;
    if (r.b) t = `<b>${t}</b>`;
    if (r.i) t = `<i>${t}</i>`;
    if (r.u) t = `<u>${t}</u>`;
    return t;
  }).join('');
  const paraHtml = (p) => {
    const inner = runsHtml(p.runs);
    if (!inner.replace(/&emsp;|\s|&nbsp;| /g, '')) return '';
    return p.align ? `<p style="text-align:${p.align}">${inner}</p>` : `<p>${inner}</p>`;
  };
  const tableHtml = (rows) => {
    // объединения: \clmrg — продолжение слева (colspan), \clvmrg — продолжение сверху (rowspan)
    const grid = rows.map((row) => row.cells.map((cell, ci) => ({ html: cell.map((p) => runsHtml(p.runs)).filter((x) => x.trim()).join('<br>'), def: row.defs[ci] || {}, cs: 1, rs: 1, skip: false })));
    grid.forEach((row, ri) => row.forEach((c, ci) => {
      if (c.def.hm === 'cont') { for (let k = ci - 1; k >= 0; k--) if (!row[k].skip) { row[k].cs++; break; } c.skip = true; }
      if (c.def.vm === 'cont') { for (let r = ri - 1; r >= 0; r--) { const up = grid[r][ci]; if (up && !up.skip) { up.rs++; break; } } c.skip = true; }
    }));
    return '<table>' + grid.map((row) => '<tr>' + row.filter((c) => !c.skip).map((c) => `<td${c.cs > 1 ? ` colspan="${c.cs}"` : ''}${c.rs > 1 ? ` rowspan="${c.rs}"` : ''}>${c.html}</td>`).join('') + '</tr>').join('') + '</table>';
  };
  const html = items.map((it) => (it.pageBreak ? '<hr class="page">' : it.rows ? tableHtml(it.rows) : paraHtml(it))).filter(Boolean).join('\n');
  if (!html.replace(/<hr>/g, '').trim()) throw new Error('В RTF не найден текст.');
  return html;
}


/** ODT (LibreOffice/OpenOffice Writer): заголовки, абзацы, списки, таблицы, жирный/курсив, картинки */
async function odtToHtml(file) {
  await loadLib('jszip');
  const zip = await JSZip.loadAsync(file);
  const content = zip.file('content.xml');
  if (!content) throw new Error('Повреждённый ODT: нет content.xml.');
  const doc = new DOMParser().parseFromString(await content.async('string'), 'application/xml');
  const attr = (el, name) => { for (const a of el.attributes) if (a.localName === name) return a.value; return ''; };
  // автоматические стили: какие из них жирные/курсивные/подчёркнутые
  const styles = {};
  for (const s of doc.getElementsByTagNameNS('*', 'style')) {
    const tp = [...s.children].find((c) => c.localName === 'text-properties');
    const pp = [...s.children].find((c) => c.localName === 'paragraph-properties');
    if (!tp && !pp) continue;
    const al = pp ? attr(pp, 'text-align') : '';
    styles[attr(s, 'name')] = {
      b: !!tp && attr(tp, 'font-weight') === 'bold',
      i: !!tp && attr(tp, 'font-style') === 'italic',
      u: !!tp && !!attr(tp, 'text-underline-style') && attr(tp, 'text-underline-style') !== 'none',
      align: { center: 'center', end: 'right', right: 'right', justify: 'justify' }[al] || '',
    };
  }
  const images = {};
  const inline = async (node) => {
    let out = '';
    for (const n of node.childNodes) {
      if (n.nodeType === 3) { out += escapeHtml(n.textContent); continue; }
      if (n.nodeType !== 1) continue;
      switch (n.localName) {
        case 's': out += ' '.repeat(+attr(n, 'c') || 1); break;
        case 'tab': out += '&emsp;'; break;
        case 'line-break': out += '<br>'; break;
        case 'span': case 'a': {
          let t = await inline(n);
          const s = styles[attr(n, 'style-name')];
          if (s) { if (s.b) t = `<b>${t}</b>`; if (s.i) t = `<i>${t}</i>`; if (s.u) t = `<u>${t}</u>`; }
          const href = n.localName === 'a' && safeHref(attr(n, 'href'));
          out += href ? `<a href="${escapeXml(href)}">${t}</a>` : t;
          break;
        }
        case 'frame': {
          // формула (объект с MathML внутри) — переносим как формулу
          const obj = [...n.children].find((c) => c.localName === 'object');
          const objHref = obj && attr(obj, 'href').replace(/^\.\//, '').replace(/\/$/, '');
          if (objHref && zip.file(`${objHref}/content.xml`)) {
            const mdoc = new DOMParser().parseFromString(await zip.file(`${objHref}/content.xml`).async('string'), 'application/xml');
            const math = mdoc.getElementsByTagNameNS('http://www.w3.org/1998/Math/MathML', 'math')[0];
            if (math) {
              math.querySelectorAll('annotation, annotation-xml').forEach((a) => a.remove());
              out += new XMLSerializer().serializeToString(math);
              break;
            }
          }
          const im = [...n.children].find((c) => c.localName === 'image');
          const href = im && attr(im, 'href');
          if (href) {
            if (!(href in images)) images[href] = await zipDataUrl(zip, href);
            if (images[href]) out += `<img src="${images[href]}">`;
          }
          break;
        }
        case 'note': case 'annotation': case 'bookmark': case 'bookmark-start': case 'bookmark-end': break;
        default: out += await inline(n);
      }
    }
    return out;
  };
  const block = async (node) => {
    let out = '';
    for (const n of node.children) {
      switch (n.localName) {
        case 'h': { const lv = Math.min(+attr(n, 'outline-level') || 1, 6); out += `<h${lv}>${await inline(n)}</h${lv}>\n`; break; }
        case 'p': {
          let t = await inline(n);
          const s = styles[attr(n, 'style-name')];
          if (s) { if (s.b) t = `<b>${t}</b>`; if (s.i) t = `<i>${t}</i>`; }
          out += s && s.align ? `<p style="text-align:${s.align}">${t}</p>\n` : `<p>${t}</p>\n`;
          break;
        }
        case 'list': out += `<ul>${(await Promise.all([...n.children].filter((c) => c.localName === 'list-item').map(async (li) => `<li>${(await block(li)).replace(/<\/?p>/g, '')}</li>`))).join('')}</ul>\n`; break;
        case 'table': {
          const rows = [...n.getElementsByTagNameNS('*', 'table-row')];
          // объединённые ячейки: covered-table-cell пропускаем, у ячейки — colspan/rowspan
          out += '<table>' + (await Promise.all(rows.map(async (r) =>
            '<tr>' + (await Promise.all([...r.children].filter((c) => c.localName === 'table-cell').map(async (c) => {
              const cs = +attr(c, 'number-columns-spanned') || 1, rs = +attr(c, 'number-rows-spanned') || 1;
              const inner = (await block(c)).trim().replace(/^<p>|<\/p>$/g, '').replace(/<\/p>\s*<p[^>]*>/g, '<br>');
              return `<td${cs > 1 ? ` colspan="${cs}"` : ''}${rs > 1 ? ` rowspan="${rs}"` : ''}>${inner}</td>`;
            }))).join('') + '</tr>'))).join('') + '</table>\n';
          break;
        }
        case 'section': case 'text': out += await block(n); break;
        default: break;
      }
    }
    return out;
  };
  const body = doc.getElementsByTagNameNS('*', 'text')[0];
  const html = body ? await block(body) : '';
  if (!html.replace(/<[^>]+>/g, '').trim() && !html.includes('<img')) throw new Error('В ODT не найден текст.');
  return html;
}

/** PPTX (PowerPoint): по слайду — заголовок, текст, таблицы и картинки */
async function pptxToHtml(file, onStatus) {
  await loadLib('jszip');
  const zip = await JSZip.loadAsync(file);
  const xml = async (p) => { const f = zip.file(p); return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; };
  const attr = (el, name) => { for (const a of el.attributes) if (a.localName === name) return a.value; return ''; };
  const rels = async (p) => {
    const dir = dirOf(p), name = p.split('/').pop();
    const d = await xml(`${dir}/_rels/${name}.rels`);
    const map = {};
    if (d) for (const r of d.getElementsByTagNameNS('*', 'Relationship')) map[r.getAttribute('Id')] = resolvePath(dir, r.getAttribute('Target'));
    return map;
  };
  const pres = await xml('ppt/presentation.xml');
  if (!pres) throw new Error('Повреждённый PPTX: нет описания презентации.');
  const presRels = await rels('ppt/presentation.xml');
  // у sldId два атрибута с именем id: свой (id) и ссылка (r:id) — нужна ссылка
  const relId = (el) => { for (const a of el.attributes) if (a.localName === 'id' && /relationships/.test(a.namespaceURI || '')) return a.value; return ''; };
  const slides = [...pres.getElementsByTagNameNS('*', 'sldId')].map((s) => presRels[relId(s)]).filter(Boolean);
  if (!slides.length) throw new Error('В презентации нет слайдов.');
  const paraText = (p) => [...p.getElementsByTagNameNS('*', 't')].map((t) => t.textContent).join('');
  const parts = [];
  for (let k = 0; k < slides.length; k++) {
    onStatus(`Слайд ${k + 1} из ${slides.length}…`);
    const path = slides[k];
    const d = await xml(path);
    if (!d) continue;
    const r = await rels(path);
    let title = '';
    const body = [];
    const tree = d.getElementsByTagNameNS('*', 'spTree')[0];
    const walk = async (node) => {
      for (const el of node.children) {
        if (el.localName === 'grpSp') { await walk(el); continue; }
        if (el.localName === 'sp') {
          const ph = el.getElementsByTagNameNS('*', 'ph')[0];
          const isTitle = ph && /title|ctrTitle/i.test(ph.getAttribute('type') || '');
          const ps = [...el.getElementsByTagNameNS('*', 'p')].filter((p) => p.namespaceURI && p.namespaceURI.includes('drawingml'));
          const texts = ps.map(paraText).filter((t) => t.trim());
          if (!texts.length) continue;
          if (isTitle && !title) title = texts.join(' ');
          else if (texts.length > 1) body.push('<ul>' + texts.map((t) => `<li>${escapeHtml(t)}</li>`).join('') + '</ul>');
          else body.push(`<p>${escapeHtml(texts[0])}</p>`);
        } else if (el.localName === 'pic') {
          const blip = el.getElementsByTagNameNS('*', 'blip')[0];
          const target = blip && r[attr(blip, 'embed')];
          const data = target && await zipDataUrl(zip, target);
          if (data && /^data:image\/(png|jpe?g|gif|svg)/.test(data)) body.push(`<p><img src="${data}"></p>`);
        } else if (el.localName === 'graphicFrame') {
          const tbl = el.getElementsByTagNameNS('*', 'tbl')[0];
          if (tbl) body.push('<table>' + [...tbl.getElementsByTagNameNS('*', 'tr')].map((tr) =>
            '<tr>' + [...tr.getElementsByTagNameNS('*', 'tc')].map((tc) => `<td>${escapeHtml([...tc.getElementsByTagNameNS('*', 'p')].map(paraText).join(' '))}</td>`).join('') + '</tr>').join('') + '</table>');
        }
      }
    };
    if (tree) await walk(tree);
    // заметки докладчика — под своим слайдом
    const notesPath = Object.values(r).find((p) => /notesSlides\/[^/]+\.xml$/i.test(p));
    const nd = notesPath && await xml(notesPath);
    if (nd) for (const sp of nd.getElementsByTagNameNS('*', 'sp')) {
      const ph = sp.getElementsByTagNameNS('*', 'ph')[0];
      if (!ph || ph.getAttribute('type') !== 'body') continue;
      const lines = [...sp.getElementsByTagNameNS('*', 'p')].map(paraText).filter((t) => t.trim());
      if (lines.length) body.push(`<p><b>Заметки:</b> ${lines.map(escapeHtml).join('<br>')}</p>`);
    }
    parts.push(`<h2>Слайд ${k + 1}${title ? '. ' + escapeHtml(title) : ''}</h2>\n${body.join('\n')}`);
  }
  return parts.join('\n<hr>\n');
}

/* =========================== ДОКУМЕНТЫ =========================== */

function htmlPage(title, body) {
  return `<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${escapeHtml(title)}</title>
<style>
:root { --text: #1b1f24; --muted: #667085; --line: #e3e6eb; --head: #f1f4fb; --zebra: #fafbfd; --accent: #3b5bdb; --code: #f5f6f8; }
@media (prefers-color-scheme: dark) { :root { --text: #e8eaee; --muted: #98a1b0; --line: #2f3540; --head: #1e2433; --zebra: #171a20; --accent: #6d8bff; --code: #1d2027; } body { background: #111317; } }
body { max-width: 780px; margin: 48px auto; padding: 0 20px; font: 17px/1.7 Georgia, "Times New Roman", serif; color: var(--text); }
h1, h2, h3, h4 { font-family: system-ui, -apple-system, "Segoe UI", Roboto, sans-serif; line-height: 1.25; margin: 1.6em 0 .5em; }
h1 { font-size: 2em; letter-spacing: -.01em; margin-top: 0; } h2 { font-size: 1.45em; } h3 { font-size: 1.2em; }
p { margin: 0 0 .9em; } a { color: var(--accent); }
table { border-collapse: collapse; margin: 1em 0 1.4em; font: 15px/1.45 system-ui, sans-serif; width: auto; max-width: 100%; }
td, th { border: 1px solid var(--line); padding: 6px 10px; vertical-align: top; }
th { background: var(--head); font-weight: 600; text-align: left; } tr:nth-child(even) td { background: var(--zebra); }
img { max-width: 100%; height: auto; border-radius: 4px; }
pre, code { font-family: Consolas, "Courier New", monospace; font-size: .9em; background: var(--code); border-radius: 6px; }
pre { padding: 12px 14px; overflow: auto; } code { padding: 1px 4px; } pre code { padding: 0; }
blockquote { margin: 1em 0; padding: .2em 1em; border-left: 3px solid var(--accent); color: var(--muted); }
hr { border: none; border-top: 1px solid var(--line); margin: 2em 0; }
</style>
</head>
<body>
${body}
</body>
</html>
`;
}

/**
 * Распознанный текст → абзацы: строки абзаца склеиваются (в Word текст перетекает по ширине),
 * перенос слова «автома-/тический» убирается; строка, кончившаяся заметно раньше остальных, — намеренный разрыв
 */
/**
 * Выравнивание освещения (фото документа с тенью): яркость делится на «фон» — размытый максимум окрестности.
 * Текст становится тёмным на ровном белом, распознаватель не путает тень с буквами. Меняет холст на месте (в серый).
 */
function evenLight(c) {
  const w = c.width, h = c.height;
  if (w < 64 || h < 64) return;
  const s = 16, sw = Math.max(4, Math.ceil(w / s)), sh = Math.max(4, Math.ceil(h / s));
  const sm = document.createElement('canvas'); sm.width = sw; sm.height = sh;
  const sg = sm.getContext('2d'); sg.imageSmoothingQuality = 'high'; sg.drawImage(c, 0, 0, sw, sh);
  const sd = sg.getImageData(0, 0, sw, sh).data; sm.width = sm.height = 0;
  let bg = new Float32Array(sw * sh);
  for (let i = 0; i < sw * sh; i++) bg[i] = (sd[i * 4] * 299 + sd[i * 4 + 1] * 587 + sd[i * 4 + 2] * 114) / 1000;
  // максимум по окрестности (убирает буквы), затем сглаживание (ровный фон)
  const pass = (src, r, op) => {
    const out = new Float32Array(sw * sh);
    for (let y = 0; y < sh; y++) for (let x = 0; x < sw; x++) {
      let a = op === 'max' ? 0 : 0, n = 0;
      for (let dy = -r; dy <= r; dy++) { const yy = y + dy; if (yy < 0 || yy >= sh) continue; for (let dx = -r; dx <= r; dx++) { const xx = x + dx; if (xx < 0 || xx >= sw) continue; const v = src[yy * sw + xx]; if (op === 'max') { if (v > a) a = v; } else { a += v; n++; } } }
      out[y * sw + x] = op === 'max' ? a : a / n;
    }
    return out;
  };
  bg = pass(pass(bg, 2, 'max'), 2, 'avg');
  // ровно освещённый лист (фон везде почти одинаковый) — не трогаем
  let lo = 255, hi = 0; for (const v of bg) { if (v < lo) lo = v; if (v > hi) hi = v; }
  if (hi - lo < 25 || hi < 60) return;
  const g = c.getContext('2d'), id = g.getImageData(0, 0, w, h), d = id.data;
  for (let y = 0; y < h; y++) {
    const fy = Math.min(sh - 1.001, Math.max(0, y / s - 0.5)), y0 = fy | 0, ty = fy - y0;
    for (let x = 0; x < w; x++) {
      const fx = Math.min(sw - 1.001, Math.max(0, x / s - 0.5)), x0 = fx | 0, tx = fx - x0;
      const i0 = y0 * sw + x0;
      const b = (bg[i0] * (1 - tx) + bg[i0 + 1] * tx) * (1 - ty) + (bg[i0 + sw] * (1 - tx) + bg[i0 + sw + 1] * tx) * ty;
      const q = (y * w + x) * 4, v = (d[q] * 299 + d[q + 1] * 587 + d[q + 2] * 114) / 1000;
      const o = Math.min(255, v * 255 / Math.max(30, b));
      d[q] = d[q + 1] = d[q + 2] = o;
    }
  }
  g.putImageData(id, 0, 0);
}

/** Холст для распознавания: не больше ~3500 точек по длинной стороне (≈300 dpi для A4) — быстрее, точность та же */
function ocrSized(c) {
  const k = 3500 / Math.max(c.width, c.height);
  if (k >= 1) return c;
  const o = document.createElement('canvas');
  o.width = Math.round(c.width * k); o.height = Math.round(c.height * k);
  const g = o.getContext('2d'); g.imageSmoothingQuality = 'high'; g.drawImage(c, 0, 0, o.width, o.height);
  return o;
}

/**
 * Текст распознанной страницы. Распознаватель иногда принимает обычный пробел, повторённый в соседних строках
 * («Строка 1: | текст»), за промежуток между колонками и рвёт строки пополам: сначала все левые половины, потом правые.
 * Половины на одной высоте с зазором не шире пробела сшиваем обратно; настоящие колонки разделены шире.
 */
function ocrPageText(data) {
  const got = ocrLines(data);
  if (!got || !got.joined) return data.text;
  let out = '', prev = null;
  for (const l of got.lines) if (!l.gone) { out += (prev ? (prev === l.para ? '\n' : '\n\n') : '') + l.text; prev = l.para; }
  return out;
}

/** Строки распознанной страницы с местами (точки холста); сшитые половины помечены gone. null — строк слишком много */
function ocrLines(data) {
  const lines = [];
  (data.blocks || []).forEach((b, bi) => b.paragraphs.forEach((p, pi) => p.lines.forEach((l) => {
    const text = l.text.trim();
    // row — высота строки от верха заглавных до низа «р» по оценке распознавателя (есть и у строк без «р»)
    if (text) lines.push({ text, block: bi, para: bi + ':' + pi, ...l.bbox, h: l.bbox.y1 - l.bbox.y0, row: (l.rowAttributes && l.rowAttributes.rowHeight) || 0 });
  })));
  if (lines.length > 3000) return null;
  let joined = 0;
  for (const a of lines) {
    for (;;) {
      if (a.gone) break;
      const b = lines.find((q) => !q.gone && q.block !== a.block && q.x0 >= a.x1 && q.x0 - a.x1 < Math.max(a.h, q.h) * 0.7
        && Math.min(a.y1, q.y1) - Math.max(a.y0, q.y0) > Math.min(a.h, q.h) * 0.6);
      if (!b) break;
      a.text += ' ' + b.text; a.x1 = b.x1; a.y0 = Math.min(a.y0, b.y0); a.y1 = Math.max(a.y1, b.y1); a.h = a.y1 - a.y0; a.row = Math.max(a.row, b.row);
      b.gone = true; joined++;
    }
  }
  return { lines, joined };
}

/**
 * Распознанная страница → HTML для Word. Без размеров весь скан шёл мелким шрифтом по умолчанию, заголовки — как текст.
 * Кегль — по высоте строки, крупные строки — заголовки, лист, поля и интервалы — по местам строк (метка data-bc-page,
 * как у PDF с текстом). k — пунктов на точку холста распознавания, pageH — высота листа, пт.
 */
function ocrPageHtml(data, k, pageW, pageH, c = null) {
  const got = ocrLines(data);
  // номера страниц сверху и снизу листа в текст не берём (как в pdfPageToHtml): иначе не склеится перенос на стыке страниц
  const lines = got ? got.lines.filter((l) => !l.gone && !(/^[-–—\s]*\d{1,4}[-–—\s]*$/.test(l.text) && (l.y0 * k > pageH * 0.9 || l.y1 * k < pageH * 0.08))) : [];
  if (!lines.length) return ocrTextToHtml(data.text);
  const median = (arr) => { const s = [...arr].sort((a, b) => a - b); return s[Math.floor(s.length / 2)]; };
  // от верха заглавных до низа «р» — около 0,95 кегля: scan3.pdf (Arial 16 и 28 пт) распознаётся как 16 и 28
  for (const l of lines) l.size = Math.max(4, Math.round((l.row || l.h) * k / 0.95));
  const paras = [];
  for (const l of lines) { const p = paras[paras.length - 1]; if (p && p.para === l.para) p.lines.push(l); else paras.push({ para: l.para, lines: [l] }); }
  const chars = {};
  for (const l of lines) chars[l.size] = (chars[l.size] || 0) + l.text.length;
  const body = +Object.entries(chars).sort((a, b) => b[1] - a[1])[0][0];
  for (const l of lines) if (Math.abs(l.size - body) <= 1) l.size = body; // высота строк одного шрифта гуляет на точку-две
  const left = Math.min(...lines.map((l) => l.x0)), right = Math.max(...lines.map((l) => l.x1));
  const blocks = paras.map((p) => {
    const size = median(p.lines.map((l) => l.size)), ratio = size / body, em = size / k;
    const short = p.lines.length <= 3 && p.lines.reduce((n, l) => n + l.text.length, 0) < 150;
    const tag = !short ? 'p' : ratio >= 1.7 ? 'h1' : ratio >= 1.35 ? 'h2' : 'p';
    const a = Math.min(...p.lines.map((l) => l.x0)), b = Math.max(...p.lines.map((l) => l.x1));
    const centered = a > left + em * 3 && Math.abs((a + b) / 2 - (left + right) / 2) < em * 1.5;
    const inner = ocrTextToHtml(p.lines.map((l) => l.text).join('\n'));
    // отступ слева и красная строка — как у PDF с текстом (pdfPageToHtml): в пунктах, меньше 4 пт не считаем
    const css = [];
    if (centered) css.push('text-align:center');
    else {
      // строки абзаца, кроме первой, должны начинаться ровно: иначе распознаватель свёл в абзац подпись или ячейки таблицы;
      // одна строка — только красная строка (до 3 кеглей), а не строка из середины таблицы
      const pt = (x) => Math.round((x - left) * k * 10) / 10;
      const rest = p.lines.slice(1).map((l) => pt(l.x0)), even = rest.length && Math.max(...rest) - Math.min(...rest) < 4;
      const ml = even ? median(rest) : 0, ti = Math.round((pt(p.lines[0].x0) - ml) * 10) / 10;
      const okFirst = rest.length ? even : ti <= size * 3;
      if (ml >= 4) css.push(`margin-left:${ml}pt`);
      if (okFirst && Math.abs(ti) >= 4 && (inner.match(/<p>/g) || []).length === 1) css.push(`text-indent:${ti}pt`); // строки по отдельности — без красной строки
    }
    const style = css.length ? ` style="${css.join(';')}"` : '';
    return { y: p.lines[0].y0 * k, html: inner.replace(/<p>/g, `<${tag}${style}><span style="font-size:${size}pt">`).replace(/<\/p>/g, `</span></${tag}>`) };
  });
  const figs = c ? ocrFigures(c, pageW, pageH, lines.map((l) => [l.x0 * k, l.y0 * k, l.x1 * k, l.y1 * k])) : [];
  const html = [...blocks, ...figs].sort((a, b) => a.y - b.y).map((b) => b.html).join('\n');
  if (lines.length < 3) return html;
  // интервалы: между строками абзаца и добавка между абзацами (основной кегль), как в разборе PDF с текстом
  const inGaps = [], paraGaps = [];
  for (const p of paras) for (let i = 1; i < p.lines.length; i++) { const g = (p.lines[i].y0 - p.lines[i - 1].y0) * k; if (g > 0 && p.lines[i].size === body) inGaps.push(g); }
  const lineIn = inGaps.length >= 2 ? median(inGaps) : body * 1.15;
  for (let i = 1; i < paras.length; i++) {
    const a = paras[i - 1].lines[paras[i - 1].lines.length - 1], b = paras[i].lines[0], g = (b.y0 - a.y0) * k - lineIn;
    if (g > 0 && g < lineIn * 3 && a.size === body && b.size === body) paraGaps.push(g);
  }
  const top = lines.reduce((a, l) => (l.y0 < a.y0 ? l : a)), yTop = top.y0 * k - top.size * 0.25, yBot = Math.max(...lines.map((l) => l.y1 * k), ...figs.map((f) => f.y1));
  const meta = [pageW, pageH, Math.max(18, left * k), Math.max(18, pageW - right * k - (right - left) * k * 0.02), Math.max(18, yTop),
    Math.min(Math.max(18, pageH - yBot), 57), paraGaps.length ? median(paraGaps) : 0, lineIn / body, yBot / pageH].map((v) => Math.round(v * 100) / 100);
  return `<meta data-bc-page="${meta.join(',')}">\n${html}`;
}

/**
 * Рисунки распознанной страницы: всё нарисованное вне строк текста (фото, схемы, печати), пт. Куски со строками
 * внутри (таблица — её текст уже в документе), мелкие точки и полосы у края листа (тень сканера) не берём.
 */
function ocrFigures(c, pageW, pageH, rects) {
  return inkOutside(c, pageW, rects).filter(([x0, y0, x1, y1]) => x1 - x0 >= 12 && y1 - y0 >= 12 && x0 > 3 && y0 > 3 && x1 < pageW - 3 && y1 < pageH - 3
    && !rects.some(([a, b, r, d]) => a < x1 && r > x0 && b < y1 && d > y0))
    .map((r) => ({ y: r[1], y1: r[3], html: cutFigureHtml(c, pageW, r) }));
}

/** Строки, каждая из которых начинается с большой буквы или цифры, — отдельные (перечень, стихи, адреса), а не один абзац */
function ownLines(lines) {
  if (lines.length < 4) return false;
  const all = lines.join('');
  if ((all.match(/[A-ZА-ЯЁ]/g) || []).length > (all.match(/[a-zа-яё]/g) || []).length) return false; // абзац заглавными буквами
  return lines.slice(1).filter((t) => /^[«"“(\[]?[A-ZА-ЯЁ\d]/.test(t)).length >= (lines.length - 1) * 0.8;
}

function ocrTextToHtml(text) {
  return text.replace(/\r\n?/g, '\n').split(/\n\s*\n/).filter((p) => p.trim()).map((p) => {
    const lines = p.split('\n').map((l) => l.trim()).filter(Boolean);
    if (ownLines(lines)) return lines.map((l) => `<p>${escapeHtml(l)}</p>`).join('\n');
    const max = Math.max(...lines.map((l) => l.length));
    let out = '';
    lines.forEach((l, i) => {
      const prev = lines[i - 1];
      if (!i) out = escapeHtml(l);
      else if (/[A-Za-zА-Яа-яЁё]-$/.test(prev) && /^[a-zа-яё]/.test(l)) out = out.slice(0, -1) + escapeHtml(l);
      else if (prev.length < max * 0.7) out += '<br>' + escapeHtml(l);
      else out += ' ' + escapeHtml(l);
    });
    return `<p>${out}</p>`;
  }).join('\n');
}

function textToHtml(text) {
  return text.replace(/\r\n?/g, '\n').split(/\n\s*\n/).filter((p) => p.trim())
    .map((p) => `<p>${escapeHtml(p.trim()).replace(/\n/g, '<br>')}</p>`).join('\n');
}

/** Документ → HTML. Содержимое чужое, поэтому наружу выходит только очищенным (clean.js) */
async function docToHtml(file, ext, onProgress, onStatus, images = null) {
  await guardZipFile(file);
  return cleanHtml(await docToRawHtml(file, ext, onProgress, onStatus, images));
}

/** Выравнивание стилей DOCX: код стиля → jc с учётом родителей (mammoth видит только заданное в самом абзаце) */
async function docxStyleAlign(buffer) {
  await loadLib('jszip');
  const f = (await JSZip.loadAsync(buffer)).file('word/styles.xml'), out = {};
  if (!f) return out;
  const doc = new DOMParser().parseFromString(await f.async('string'), 'application/xml');
  const val = (el, name) => { const x = el && el.getElementsByTagNameNS('*', name)[0]; return x ? [...x.attributes].find((a) => a.localName === 'val')?.value : null; };
  const own = {};
  for (const s of doc.getElementsByTagNameNS('*', 'style')) {
    const id = [...s.attributes].find((a) => a.localName === 'styleId')?.value;
    if (id) own[id] = { jc: val(s.getElementsByTagNameNS('*', 'pPr')[0], 'jc'), up: val(s, 'basedOn') };
  }
  for (const id in own) for (let s = id, k = 0; own[s] && k < 20; s = own[s].up, k++) if (own[s].jc) { out[id] = own[s].jc; break; }
  return out;
}
/** mammoth теряет выравнивание и подчёркивание: абзацу даём служебный стиль, а его класс потом меняем на text-align */
const DOCX_ALIGN = { center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify' };
const DOCX_STYLE_MAP = ['u => u', ...['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6'].flatMap((t) => ['center', 'right', 'justify'].map((a) => `p[style-name='bc-${t}-${a}'] => ${t}.bc-${a}:fresh`))];
const docxAlignStyles = (byStyle) => mammoth.transforms.paragraph((p) => {
  const align = DOCX_ALIGN[p.alignment || byStyle[p.styleId]];
  if (!align || p.numbering) return p;
  const head = /^heading\s?([1-6])$/i.exec(p.styleName || '') || /^Heading([1-6])$/.exec(p.styleId || '');
  return { ...p, styleId: null, styleName: `bc-${head ? 'h' + head[1] : 'p'}-${align}` };
});

async function docToRawHtml(file, ext, onProgress, onStatus, images) {
  switch (canon(ext)) {
    case 'txt': return CODE_TEXT.includes(ext) ? `<pre>${escapeHtml((await readText(file)).replace(/\t/g, '    '))}</pre>` : textToHtml(await readText(file)); // код: отступы и моноширинный шрифт
    case 'md':
      await loadLib('marked');
      return marked.parse(await readText(file));
    case 'html': {
      const doc = new DOMParser().parseFromString(await readText(file), 'text/html');
      doc.querySelectorAll('script, style, link, meta, noscript').forEach((n) => n.remove());
      return doc.body.innerHTML;
    }
    case 'docx': {
      await loadLib('mammoth');
      // формулы mammoth выбрасывает — заменяем их метками и возвращаем как MathML
      const prep = typeof docxMathPrepare === 'function' ? await docxMathPrepare(await file.arrayBuffer()) : { buffer: await file.arrayBuffer(), formulas: [] };
      const html = (await mammoth.convertToHtml({ arrayBuffer: prep.buffer }, {
        styleMap: DOCX_STYLE_MAP,
        transformDocument: docxAlignStyles(await docxStyleAlign(prep.buffer)),
        // рисунки WMF/EMF (схемы, старые формулы) браузер не показывает — рисуем их сами
        convertImage: mammoth.images.imgElement(async (image) => {
          const type = image.contentType || '';
          if (/wmf|emf|x-wmf|x-emf/i.test(type) && typeof metafileToPng === 'function') {
            const png = await metafileToPng(await image.read().then((b) => (b.buffer ? b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) : b)), /emf/i.test(type) ? 'emf' : 'wmf');
            if (png) return { src: png };
          }
          return { src: `data:${type};base64,${await image.read('base64')}` };
        }),
      })).value.replace(/ class="bc-(center|right|justify)"/g, ' style="text-align:$1"');
      return docxMathRestore(html, prep.formulas);
    }
    case 'pdf': case 'djvu': return pagesToHtml(file, canon(ext), onProgress, onStatus, images);
    case 'epub': return epubToHtml(file);
    case 'fb2': return fb2ToHtml(await readText(file));
    case 'mobi': return mobiToHtml(file);
    case 'rtf': return rtfToHtml(new TextDecoder('latin1').decode(new Uint8Array(await file.arrayBuffer())));
    case 'odt': return odtToHtml(file);
    case 'odp': return odpToHtml(file);
    case 'srt': case 'vtt': case 'ass': return subtitlesToHtml(file);
    case 'eml': return emlToHtml(file);
    case 'pptx': return pptxToHtml(file, onStatus);
    case 'doc': case 'ppt': return legacyOfficeToHtml(file, ext, onProgress, onStatus);
  }
  throw new Error('Неизвестный формат документа.');
}

/** Текст ячейки одной строкой: абзацы, переносы и вложенные таблицы разделяются пробелом */
function cellText(cell) {
  const c = cell.cloneNode(true);
  c.querySelectorAll('br, p, div, li, td, th').forEach((n) => n.after(' '));
  return c.textContent.replace(/\s+/g, ' ').trim();
}

function htmlToText(html) {
  const el = document.createElement('div');
  el.style.cssText = 'position:fixed;left:-99999px;top:0;width:800px;white-space:normal';
  el.innerHTML = html.replace(/<img\b[^>]*>/gi, '');
  // строка таблицы — строка текста: абзацы внутри ячеек разбивали её на части
  el.querySelectorAll('td, th').forEach((c) => { if (el.contains(c) && c.querySelector('p, div, br, li, table')) c.textContent = cellText(c); });
  document.body.appendChild(el);
  const text = el.innerText;
  el.remove();
  return text.replace(/\n{3,}/g, '\n\n').trim() + '\n';
}

/* ---- HTML → PDF: настоящий текстовый PDF (pdfmake), запасной вариант — картинкой ---- */

async function htmlToPdf(html, title) {
  try {
    return await htmlToPdfText(html, title);
  } catch (e) {
    console.warn('pdfmake не справился, делаю PDF картинкой:', e);
    return htmlToPdfRaster(html);
  }
}

async function htmlToPdfText(html, title, opt = {}) {
  await loadLib('pdfmake');
  await loadLib('pdfmakeFonts');
  await loadLib('htmlToPdfmake');
  const root = document.createElement('div');
  root.innerHTML = html;
  root.querySelectorAll('script, style, link, meta, iframe, object, video, audio, svg, input, button').forEach((n) => n.remove());
  // разрыв страницы (слайды PPT, разрывы в DOC/MOBI) — следующий блок с новой страницы
  for (const hr of [...root.querySelectorAll('hr.page')]) {
    let next = hr.nextElementSibling;
    while (next && next.matches('hr.page')) next = next.nextElementSibling;
    if (next) next.classList.add('pdf-pagebreak-before');
    hr.remove();
  }
  for (const img of [...root.querySelectorAll('img')]) {
    const s = img.getAttribute('src') || '';
    try {
      if (!/^data:image\/(png|jpe?g);base64,/i.test(s)) {
        if (!/^data:image\//i.test(s)) { img.remove(); continue; }
        img.setAttribute('src', await toPngDataUrl(s));
      }
      ['width', 'height', 'style'].forEach((a) => img.removeAttribute(a));
      // запоминаем настоящий размер, чтобы маленькие картинки (формулы, значки) не растягивались на весь лист
      try { const im = await imageFromUrl(img.getAttribute('src')); img.setAttribute('width', String(Math.round(im.naturalWidth * 0.75))); img.setAttribute('height', String(Math.round(im.naturalHeight * 0.75))); } catch { /* размер неизвестен */ }
    } catch { img.remove(); }
  }
  // оформление: иерархия заголовков, шапка таблиц, ссылки
  // ссылки на скрипты в документ не переносим
  root.querySelectorAll('a[href^="#"]').forEach((el) => { if (/^[↑↩]\ufe0e?$/.test(el.textContent.trim())) el.remove(); }); // «вернуться к тексту»: знака нет в шрифте
  root.querySelectorAll('a[href]').forEach((el) => { if (!el.getAttribute('href').startsWith('#') && !safeHref(el.getAttribute('href'))) el.removeAttribute('href'); });
  const content = htmlToPdfmake(root.innerHTML, { window, defaultStyles: {
    h1: { fontSize: 20, bold: true, color: '#1f2a44', marginBottom: 8, marginTop: 4 },
    h2: { fontSize: 16, bold: true, color: '#1f2a44', marginBottom: 6, marginTop: 10 },
    h3: { fontSize: 13.5, bold: true, color: '#2b3550', marginBottom: 5, marginTop: 8 },
    h4: { fontSize: 12, bold: true, marginBottom: 4, marginTop: 6 },
    th: { bold: true, fillColor: '#eef1f8' }, a: { color: '#3b5bdb', decoration: 'underline' },
    p: { margin: [0, 0, 0, 6] }, blockquote: { italics: true, color: '#555' },
  } });
  // класс pdf-pagebreak-before (html-to-pdfmake кладёт классы в style) → разрыв страницы pdfmake
  const breaks = (n) => {
    if (Array.isArray(n)) { n.forEach(breaks); return; }
    if (!n || typeof n !== 'object') return;
    if ([].concat(n.style || []).includes('pdf-pagebreak-before')) n.pageBreak = 'before';
    ['stack', 'text', 'ul', 'ol', 'columns'].forEach((k) => Array.isArray(n[k]) && breaks(n[k]));
  };
  breaks(content);
  const fit = (n) => {
    if (Array.isArray(n)) { n.forEach(fit); return; }
    if (!n || typeof n !== 'object') return;
    if (n.image) {
      const box = opt.landscape ? [760, 470] : [515, 700];
      const w = parseFloat(n.width), h = parseFloat(n.height);
      delete n.width; delete n.height;
      n.fit = w > 0 && h > 0 ? [Math.min(box[0], w), Math.min(box[1], h)] : box;
    }
    if (n.table) {
      // шапка таблицы на каждой странице; если её ячейка объединена со строкой ниже, повтор сдвигает столбцы
      n.table.headerRows = n.table.body && n.table.body.length > 1 && !n.table.body[0].some((c) => c && c.rowSpan > 1) ? 1 : 0;
      // строки разной длины останавливали вёрстку навсегда — дополняем пустыми ячейками
      const cols = Math.max(1, ...(n.table.body || []).map((row) => row.length));
      for (const row of n.table.body || []) while (row.length < cols) row.push({ text: '' });
      if (!n.layout) n.layout = 'bcLight'; // светлая аккуратная сетка
    }
    for (const v of Object.values(n)) if (v && typeof v === 'object') fit(v);
  };
  fit(content);
  const dd = {
    info: { title },
    pageSize: 'A4',
    pageOrientation: opt.landscape ? 'landscape' : 'portrait',
    pageMargins: [40, 40, 40, 44],
    content,
    defaultStyle: { font: 'Roboto', fontSize: opt.fontSize || 11, lineHeight: 1.25, color: '#1b1f24' },
    // номер страницы внизу — только если страниц больше одной
    footer: (page, count) => (count > 1 ? { text: `${page} / ${count}`, alignment: 'center', fontSize: 8, color: '#98a1b0', margin: [0, 14, 0, 0] } : null),
  };
  const layouts = { bcLight: {
    hLineWidth: () => 0.5, vLineWidth: () => 0.5, hLineColor: () => '#c9ced8', vLineColor: () => '#c9ced8',
    paddingLeft: () => 5, paddingRight: () => 5, paddingTop: () => 3, paddingBottom: () => 3,
  } };
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error('pdfmake timeout')), Math.max(120000, layoutTimeout(JSON.stringify(content).length)));
    try {
      pdfMake.createPdf(dd, layouts).getBlob((b) => { clearTimeout(timer); resolve(b); });
    } catch (e) { clearTimeout(timer); reject(e); }
  });
}

async function htmlToPdfRaster(html) {
  await loadLib('html2pdf');
  const el = document.createElement('div');
  el.style.cssText = 'width:680px;padding:0;color:#111;background:#fff;font:14px/1.55 Arial, sans-serif';
  el.innerHTML = `<style>
    img{max-width:100%} table{border-collapse:collapse} td,th{border:1px solid #bbb;padding:3px 6px}
    h1,h2,h3{page-break-after:avoid} pre{white-space:pre-wrap;background:#f4f4f4;padding:8px}
    p,li,tr,img{page-break-inside:avoid}</style>` + html;
  return html2pdf().set({
    margin: [15, 15, 15, 15],
    image: { type: 'jpeg', quality: 0.95 },
    html2canvas: { scale: 2, useCORS: true, backgroundColor: '#ffffff' },
    jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' },
    pagebreak: { mode: ['css', 'legacy'] },
  }).from(el).outputPdf('blob');
}

/* ---- HTML → блоки (для DOCX и FB2) ---- */

const BLOCK_CONTAINERS = new Set(['div', 'section', 'article', 'main', 'header', 'footer', 'nav', 'aside', 'ul', 'ol', 'table', 'thead', 'tbody', 'tfoot', 'tr', 'body', 'figure', 'blockquote']);
const BLOCK_TAGS = new Set([...BLOCK_CONTAINERS, 'p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'li', 'pre', 'td', 'th', 'hr']);

/** Адрес ссылки, который можно перенести в документ (веб, почта, телефон), иначе — пусто */
function safeHref(h) {
  h = String(h || '').trim();
  if (!/^(https?:|mailto:|tel:)/i.test(h)) return '';
  try { return new URL(h).href.replace(/%(?![0-9a-f]{2})/gi, '%25').replace(/["<>\s\\{}]/g, (c) => encodeURIComponent(c)); } catch { return ''; }
}

/** Соседние куски с одной ссылкой → одна ссылка: one(кусок) — разметка куска, wrap(адрес, разметка) — ссылка */
function joinLinks(runs, one, wrap) {
  let out = '';
  for (let i = 0; i < runs.length;) {
    const href = runs[i].href;
    if (!href) { out += one(runs[i++]); continue; }
    let inner = '';
    while (i < runs.length && runs[i].href === href) inner += one(runs[i++]);
    out += wrap(href, inner);
  }
  return out;
}

function runsOf(node, fmt = { b: false, i: false, u: false }) {
  const runs = [];
  for (const n of node.childNodes) {
    if (n.nodeType === 3) {
      const t = n.textContent.replace(/\s+/g, ' ');
      if (t) runs.push({ text: t, ...fmt });
    } else if (n.nodeType === 1) {
      const tag = n.tagName.toLowerCase();
      if (tag === 'br') { runs.push({ br: true }); continue; }
      if (tag === 'img') { if (n.dataset.bc) runs.push({ img: n.dataset.bc }); continue; }
      const f = { ...fmt };
      if (tag === 'b' || tag === 'strong') f.b = true;
      if (tag === 'i' || tag === 'em') f.i = true;
      if (tag === 'u') f.u = true;
      if (tag === 'a') { const href = safeHref(n.getAttribute('href')); if (href) { f.href = href; f.u = true; f.col = '0563C1'; } }
      if (tag === 'a' && n.dataset.note) f.note = n.dataset.note;
      if (tag === 's' || tag === 'del' || tag === 'strike') f.s = true;
      if (tag === 'sup') f.va = 'superscript';
      if (tag === 'sub') f.va = 'subscript';
      if (tag === 'code' || tag === 'kbd') f.mono = true;
      // оформление из стиля: гарнитура, размер, цвет, маркер (так переносится вид PDF и веб-страниц)
      const cs = n.style;
      if (cs && cs.length) {
        const fam = (cs.fontFamily || '').split(',')[0].replace(/["']/g, '').trim();
        if (fam) f.ff = { serif: 'Times New Roman', 'sans-serif': 'Arial', monospace: 'Courier New' }[fam] || fam;
        const m = (cs.fontSize || '').match(/^([\d.]+)(pt|px)$/);
        if (m) f.sz = Math.round((m[2] === 'px' ? m[1] * 0.75 : +m[1]) * 2) / 2;
        const bg = cssHex(cs.backgroundColor), col = cssHex(cs.color);
        if (bg && bg !== 'FFFFFF') f.bg = bg;
        if (col && col !== '000000') f.col = col;
        if (cs.fontStyle === 'italic') f.i = true;
        if (/^(bold|[6-9]00)$/.test(cs.fontWeight)) f.b = true;
        if (/underline/.test(cs.textDecoration)) f.u = true;
      }
      runs.push(...runsOf(n, f));
      if (tag === 'li' || tag === 'p') runs.push({ br: true });
    }
  }
  return runs;
}

/** Цвет CSS → RRGGBB (прозрачный — пусто) */
function cssHex(c) {
  if (!c) return '';
  let m = c.match(/^#([0-9a-f]{6})$/i);
  if (m) return m[1].toUpperCase();
  m = c.match(/^rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)$/);
  if (!m || (m[4] !== undefined && +m[4] < 0.5)) return '';
  return [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('').toUpperCase();
}

/** Отступ слева и красная строка абзаца, если они заданы в пунктах (так пишет разбор PDF) */
function ptIndent(n) {
  const pt = (v) => (/^-?[\d.]+pt$/.test(v || '') ? parseFloat(v) : 0);
  const left = Math.max(0, pt(n.style && n.style.marginLeft)), first = pt(n.style && n.style.textIndent);
  return left || first ? { ind: [left, first] } : {};
}

function collectBlocks(root, sections = false) {
  const blocks = [];
  const walk = (node, listDepth) => {
    for (const n of node.childNodes) {
      if (n.nodeType === 3) {
        if (n.textContent.trim()) blocks.push({ runs: [{ text: n.textContent.trim() }] });
        continue;
      }
      if (n.nodeType !== 1) continue;
      const tag = n.tagName.toLowerCase();
      const align = (n.style && n.style.textAlign) || n.getAttribute('align') || '';
      if (tag === 'meta' && sections && n.dataset.bcPage) blocks.push({ section: n.dataset.bcPage.split(',').map(Number) });
      else if (/^h[1-6]$/.test(tag)) blocks.push({ style: 'Heading' + Math.min(+tag[1], 3), runs: runsOf(n), align, ...ptIndent(n) });
      else if (tag === 'li') {
        const inline = document.createElement('div');
        for (const c of n.childNodes) if (!(c.nodeType === 1 && ['ul', 'ol'].includes(c.tagName.toLowerCase()))) inline.appendChild(c.cloneNode(true));
        const marker = n.parentElement && n.parentElement.tagName.toLowerCase() === 'ol'
          ? ([...n.parentElement.children].indexOf(n) + 1) + '. ' : '• ';
        blocks.push({ indent: listDepth, runs: [{ text: marker }, ...runsOf(inline)] });
        for (const c of n.children) if (['ul', 'ol'].includes(c.tagName.toLowerCase())) walk(c, listDepth + 1);
      } else if (tag === 'pre') {
        const lines = n.textContent.replace(/\n$/, '').split('\n');
        blocks.push({ mono: true, runs: lines.flatMap((l, i) => (i ? [{ br: true }, { text: l }] : [{ text: l }])) });
      } else if (tag === 'table') {
        const rows = [...n.rows].map((tr) => [...tr.cells].map((td) => ({ runs: runsOf(td), th: td.tagName === 'TH', colspan: Math.max(1, +td.colSpan || 1), rowspan: Math.max(1, +td.rowSpan || 1), align: (td.style && td.style.textAlign) || td.getAttribute('align') || '',
          w: /pt$/.test(td.style.width) ? parseFloat(td.style.width) : 0 })));
        if (rows.length) blocks.push({ table: rows });
      } else if (tag === 'img') {
        if (n.dataset.bc) blocks.push({ runs: [{ img: n.dataset.bc }], align });
      } else if (tag === 'hr') blocks.push({ pageBreak: true });
      else if (tag === 'ul' || tag === 'ol') walk(n, listDepth + 1);
      else if (BLOCK_CONTAINERS.has(tag) && [...n.children].some((c) => BLOCK_TAGS.has(c.tagName.toLowerCase()))) walk(n, listDepth);
      else if (n.textContent.trim() || n.querySelector('img')) blocks.push({ runs: runsOf(n), align, ...ptIndent(n) });
    }
  };
  walk(root, -1);
  return blocks;
}

/* ---- HTML → DOCX ---- */

/**
 * Картинки в HTML → список для вложения в DOCX/FB2. Каждой <img> ставится data-bc=id.
 * Только PNG/JPEG (остальное перекодируется в PNG), с размерами в пикселях.
 */
async function prepareImages(root, stash = null) {
  const images = {};
  let n = 0;
  for (const img of [...root.querySelectorAll('img')]) {
    let src = img.getAttribute('src') || '';
    const blob = stash && stash.get(img.dataset.bcimg);
    if (blob) {
      const id = 'img' + (++n);
      images[id] = { id, ext: blob.type === 'image/png' ? 'png' : 'jpeg', blob, w: +img.getAttribute('width') || 300, h: +img.getAttribute('height') || 200 };
      img.dataset.bc = id;
      continue;
    }
    try {
      if (!/^data:image\//i.test(src)) { img.remove(); continue; }
      if (!/^data:image\/(png|jpe?g);base64,/i.test(src)) src = await toPngDataUrl(src);
      const el = await imageFromUrl(src);
      const m = src.match(/^data:image\/(png|jpe?g);base64,(.*)$/i);
      const id = 'img' + (++n);
      // размер: из атрибутов (так он задан в исходном документе), иначе по самой картинке
      const aw = parseFloat(img.getAttribute('width')), ah = parseFloat(img.getAttribute('height'));
      const nw = el.naturalWidth || 300, nh = el.naturalHeight || 200;
      const w = aw > 0 ? aw : ah > 0 ? ah * nw / nh : nw, h = ah > 0 ? ah : aw > 0 ? aw * nh / nw : nh;
      images[id] = { id, ext: m[1].toLowerCase() === 'png' ? 'png' : 'jpeg', b64: m[2], w, h };
      img.dataset.bc = id;
    } catch { img.remove(); }
  }
  return images;
}

function docxRun(r, b, ctx) {
  if (r.br) return '<w:r><w:br/></w:r>';
  if (r.img) {
    const im = ctx.images[r.img];
    if (!im) return '';
    const k = Math.min(1, 620 / im.w, (ctx.maxH || 728) * 4 / 3 / im.h); // не шире полосы набора (~16 см) и не выше листа
    const cx = Math.round(im.w * k * 9525), cy = Math.round(im.h * k * 9525);
    const n = Object.keys(ctx.images).indexOf(r.img) + 1;
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${n}" name="Рисунок ${n}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${n}" name="${im.id}.${im.ext}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId_${im.id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  }
  const def = ctx.def || {};
  // смайликам нужен шрифт, в котором они есть: иначе Word показывает пустые квадраты
  const emoji = /\p{Emoji_Presentation}/u.test(r.text) && !/[\p{L}\p{N}]/u.test(r.text);
  const ff = emoji ? 'Segoe UI Emoji' : b.mono || r.mono ? 'Consolas' : r.ff && r.ff !== def.ff ? r.ff : '';
  const sz = r.sz && r.sz !== def.sz && !r.va ? Math.round(r.sz * 2) : 0;
  // порядок свойств в Word строгий
  const rpr = (ff ? `<w:rFonts w:ascii="${escapeXml(ff)}" w:hAnsi="${escapeXml(ff)}" w:cs="${escapeXml(ff)}" w:eastAsia="${escapeXml(ff)}"/>` : '') +
    (r.b ? '<w:b/>' : '') + (r.i ? '<w:i/>' : '') + (r.s ? '<w:strike/>' : '') + (r.col ? `<w:color w:val="${r.col}"/>` : '') +
    (sz ? `<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>` : '') + (r.u ? '<w:u w:val="single"/>' : '') +
    (r.bg ? `<w:shd w:val="clear" w:color="auto" w:fill="${r.bg}"/>` : '') + (r.va ? `<w:vertAlign w:val="${r.va}"/>` : '');
  return `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:t xml:space="preserve">${escapeXml(r.text)}</w:t></w:r>`;
}

/** Куски абзаца DOCX, ссылки — нажимаемые */
function docxRuns(runs, b, ctx) {
  return joinLinks(runs, (r) => docxRun(r, b, ctx), (href, xml) => {
    if (!ctx.links.has(href)) ctx.links.set(href, `rId_link${ctx.links.size + 1}`);
    return `<w:hyperlink r:id="${ctx.links.get(href)}" w:history="1">${xml}</w:hyperlink>`;
  });
}

function docxTable(rows, ctx) {
  // сетка с учётом объединений: colspan → gridSpan, rowspan → vMerge
  const grid = [];
  rows.forEach((r, ri) => {
    grid[ri] = grid[ri] || [];
    let c = 0;
    for (const cell of r) {
      while (grid[ri][c]) c++;
      for (let dr = 0; dr < cell.rowspan; dr++) for (let dc = 0; dc < cell.colspan; dc++) {
        grid[ri + dr] = grid[ri + dr] || [];
        grid[ri + dr][c + dc] = dr === 0 && dc === 0 ? { cell } : { cover: cell, first: dc === 0, origin: dr === 0 };
      }
      c += cell.colspan;
    }
  });
  const cols = Math.max(1, ...grid.map((r) => r.length));
  // ширина столбцов (если известна — например, из PDF): по ячейкам без объединения
  const colW = Array(cols).fill(0);
  grid.forEach((r) => r.forEach((g, c) => { if (g && g.cell && g.cell.colspan === 1 && g.cell.w) colW[c] = Math.max(colW[c], g.cell.w); }));
  const known = colW.every((w) => w > 0);
  // таблица шире полосы набора (альбомная страница PDF в книжном документе) — сжимаем, чтобы не ушла за край
  const sumW = colW.reduce((a, b) => a + b, 0);
  if (known && ctx.maxW && sumW > ctx.maxW * 1.03) colW.forEach((w, i) => { colW[i] = w * ctx.maxW / sumW; });
  const tw = (pt) => Math.round(pt * 20);
  const border = (s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`;
  const jc = (a) => ({ center: 'center', right: 'right', justify: 'both' }[a] || '');
  const cellXml = (c, span, merge) => {
    // абзацы внутри ячейки разделены переводами строки
    const paras = [[]];
    for (const r of (c ? c.runs : [])) { if (r.br) paras.push([]); else paras[paras.length - 1].push(c.th && !r.img ? { ...r, b: true } : r); }
    const al = c && jc(c.align || (c.th ? 'center' : ''));
    // в ячейках абзацы идут без отступа после и с одинарным интервалом — как в таблицах Word
    const ps = paras.filter((p, i) => p.length || i === 0).map((p) => `<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>${al ? `<w:jc w:val="${al}"/>` : ''}</w:pPr>${docxRuns(p, {}, ctx)}</w:p>`).join('');
    return `<w:tc><w:tcPr>${known ? `<w:tcW w:w="${tw(colW.slice(cIdx, cIdx + span).reduce((a, b) => a + b, 0))}" w:type="dxa"/>` : '<w:tcW w:w="0" w:type="auto"/>'}${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}${merge || ''}</w:tcPr>${ps || '<w:p/>'}</w:tc>`;
  };
  let cIdx = 0;
  const rowXml = (r) => {
    let out = '';
    for (let c = 0; c < cols; c++) {
      cIdx = c;
      const g = r[c];
      if (!g) { out += cellXml(null, 1); continue; }
      if (g.cell) { out += cellXml(g.cell, g.cell.colspan, g.cell.rowspan > 1 ? '<w:vMerge w:val="restart"/>' : ''); c += g.cell.colspan - 1; continue; }
      if (g.first && !g.origin) { out += cellXml(null, g.cover.colspan, '<w:vMerge/>'); c += g.cover.colspan - 1; }
    }
    return out;
  };
  return `<w:tbl><w:tblPr>${known ? `<w:tblW w:w="${tw(colW.reduce((a, b) => a + b, 0))}" w:type="dxa"/>` : '<w:tblW w:w="5000" w:type="pct"/>'}<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(border).join('')}</w:tblBorders>${known ? '<w:tblLayout w:type="fixed"/>' : ''}<w:tblCellMar><w:left w:w="40" w:type="dxa"/><w:right w:w="40" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
    `<w:tblGrid>${known ? colW.map((w) => `<w:gridCol w:w="${tw(w)}"/>`).join('') : '<w:gridCol/>'.repeat(cols)}</w:tblGrid>` +
    grid.map((r, i) => `<w:tr>${i === 0 && rows[0] && rows[0].every((c) => c.th) ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${rowXml(r)}</w:tr>`).join('') +
    '</w:tbl><w:p/>';
}

function blockToXml(b, ctx) {
  if (b.pageBreak) return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  if (b.table) return docxTable(b.table, ctx);
  const runs = [...b.runs];
  while (runs.length && runs[runs.length - 1].br) runs.pop();
  const ppr = [];
  if (b.style) ppr.push(`<w:pStyle w:val="${b.style}"/>`);
  if (b.newPage) ppr.push('<w:pageBreakBefore/>');
  if (b.tight) ppr.push('<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>');
  else if (b.before) ppr.push(`<w:spacing w:before="${b.before}"/>`);
  if (b.indent >= 0) ppr.push(`<w:ind w:left="${360 * (b.indent + 1)}"/>`);
  else if (b.ind) {
    const [left, first] = b.ind.map((v) => Math.round(Math.min(400, Math.max(-400, v)) * 20));
    ppr.push(`<w:ind w:left="${left}"${first > 0 ? ` w:firstLine="${first}"` : first < 0 ? ` w:hanging="${-first}"` : ''}/>`);
  }
  const jc = { center: 'center', right: 'right', justify: 'both' }[b.align];
  if (jc) ppr.push(`<w:jc w:val="${jc}"/>`);
  return `<w:p>${ppr.length ? `<w:pPr>${ppr.join('')}</w:pPr>` : ''}${docxRuns(runs, b, ctx)}</w:p>`;
}

const CRC_TABLE = Uint32Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xEDB88320 ^ (n >>> 1) : n >>> 1; return n; });
/** Дописать в готовый ZIP файлы без сжатия (фото уже сжаты). Файлы остаются Blob: гигабайт картинок не собирается в памяти целиком */
async function zipAppend(zipBlob, files) {
  const u = new Uint8Array(await zipBlob.arrayBuffer()), v = new DataView(u.buffer);
  const end = u.length - 22; // JSZip пишет архив без комментария: последние 22 байта — оглавление
  if (v.getUint32(end, true) !== 0x06054B50) throw new Error('Не удалось собрать DOCX.');
  const count = v.getUint16(end + 10, true), dirSize = v.getUint32(end + 12, true), dirAt = v.getUint32(end + 16, true);
  const parts = [u.subarray(0, dirAt)], dir = [u.subarray(dirAt, dirAt + dirSize)];
  let at = dirAt, dirLen = dirSize;
  for (const { path, blob } of files) {
    const bytes = new Uint8Array(await blob.arrayBuffer()), name = new TextEncoder().encode(path);
    let crc = -1;
    for (let i = 0; i < bytes.length; i++) crc = CRC_TABLE[(crc ^ bytes[i]) & 255] ^ (crc >>> 8);
    // общие поля: версия 2.0, без сжатия, 01.01.1980, CRC, размеры, длина имени
    const h = new DataView(new ArrayBuffer(26));
    h.setUint16(0, 20, true); h.setUint16(8, 0x21, true); h.setUint32(10, crc ^ -1, true);
    h.setUint32(14, bytes.length, true); h.setUint32(18, bytes.length, true); h.setUint16(22, name.length, true);
    const tail = new DataView(new ArrayBuffer(14)); // комментарий, диск, атрибуты — нули; в конце — место файла
    tail.setUint32(10, at, true);
    parts.push(new Uint8Array([0x50, 0x4B, 3, 4]), h.buffer, name, blob);
    dir.push(new Uint8Array([0x50, 0x4B, 1, 2, 20, 0]), h.buffer, tail.buffer, name);
    at += 30 + name.length + bytes.length; dirLen += 46 + name.length;
    if (at + dirLen > 0xFFFFFFFF) throw new Error('DOCX получится больше 4 ГБ. Разделите PDF на части.');
  }
  const eocd = u.slice(end), e = new DataView(eocd.buffer), total = count + files.length;
  if (total > 0xFFFE) throw new Error('В документе слишком много картинок. Разделите PDF на части.');
  e.setUint16(8, total, true); e.setUint16(10, total, true); e.setUint32(12, dirLen, true); e.setUint32(16, at, true);
  return new Blob([...parts, ...dir, eocd], { type: zipBlob.type });
}

/** Колонтитулы, найденные в PDF (метки -3, -4 … -5), вынимаются из списка блоков; .from — номер первой страницы */
function takeTitles(blocks) {
  const at = blocks.findIndex((b) => b.section && (b.section[0] === -3 || b.section[0] === -4)), out = [];
  const end = blocks.findIndex((b) => b.section && b.section[0] === -5);
  if (at < 0 || end < at) return out;
  out.from = Math.round(blocks[end].section[1]);
  for (const b of blocks.splice(at, end - at + 1)) {
    if (b.section) { if (b.section[0] !== -5) out.push({ kind: b.section[0] === -3 ? 'header' : 'footer', gap: b.section[1] || 0, first: !!b.section[2], blocks: [] }); }
    else if (b.runs && out.length) out.at(-1).blocks.push({ ...b, style: '', runs: b.runs.filter((r) => r.text).map((r) => ({ ...r, href: undefined })) });
  }
  return out;
}

/** Номер страницы и число страниц в колонтитуле — поля Word */
const titleFields = (xml) => xml.replace(/<w:r>((?:<w:rPr>(?:(?!<\/w:rPr>).)*<\/w:rPr>)?)<w:t[^>]*>([^<]*[\uE001\uE002][^<]*)<\/w:t><\/w:r>/g, (m, pr, s) => s.split(/([\uE001\uE002])/).filter(Boolean).map((x) => {
  const run = (v) => `<w:r>${pr}<w:t xml:space="preserve">${v}</w:t></w:r>`;
  return x === HF_PAGE ? `<w:fldSimple w:instr=" PAGE ">${run('1')}</w:fldSimple>` : x === HF_TOTAL ? `<w:fldSimple w:instr=" NUMPAGES ">${run('1')}</w:fldSimple>` : run(x);
}).join(''));

async function htmlToDocx(html, stash = null) {
  await loadLib('jszip');
  const root = document.createElement('div');
  root.innerHTML = html;
  const images = await prepareImages(root, stash);
  const blocks = collectBlocks(root, true), titles = takeTitles(blocks);
  // основная гарнитура и размер — самые частые в тексте (из PDF и веб-страниц), остальное — у отдельных кусков
  const cnt = {};
  const count = (runs) => { for (const r of runs || []) if (r.text && (r.ff || r.sz)) { const k = (r.ff || '') + '|' + (r.sz || ''); cnt[k] = (cnt[k] || 0) + r.text.length; } };
  for (const b of blocks) { if (b.table) b.table.flat().forEach((c) => count(c.runs)); else if (!b.style) count(b.runs); }
  const top = Object.entries(cnt).sort((a, b) => b[1] - a[1])[0];
  const def = top ? { ff: top[0].split('|')[0] || 'Calibri', sz: +top[0].split('|')[1] || 11 } : { ff: 'Calibri', sz: 11 };
  const ctx = { images, def, links: new Map() };
  // лист и поля как в PDF; интервалы между абзацами и строками — тоже
  const pm = root.querySelector('meta[data-bc-page]');
  const pg = pm ? pm.dataset.bcPage.split(',').map(Number) : null;
  const fits = (p) => !!p && p.length >= 9 && p.every(Number.isFinite) && p[0] > 200 && p[1] > 200 && p[0] < 2000 && p[1] < 2000;
  const ok = fits(pg);
  const t = (v, lo, hi) => Math.round(Math.min(hi, Math.max(lo, v * 20)));
  const titleGap = (kind) => { const q = titles.find((x) => x.kind === kind); return q ? t(q.gap, 200, 2000) : 708; };
  const sheetXml = (p) => (fits(p) ? `<w:pgSz w:w="${t(p[0], 4000, 40000)}" w:h="${t(p[1], 4000, 40000)}"${p[0] > p[1] ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${t(p[4], 360, 2880)}" w:right="${t(p[3], 360, 2880)}" w:bottom="${t(p[5], 360, 2880)}" w:left="${t(p[2], 360, 2880)}" w:header="${titleGap('header')}" w:footer="${titleGap('footer')}" w:gutter="0"/>`
    : '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701" w:header="708" w:footer="708" w:gutter="0"/>');
  // место для текста на листе, pt
  const roomFor = (p) => {
    ctx.maxW = fits(p) ? p[0] - Math.max(18, p[2]) - Math.max(18, p[3]) : 467;
    ctx.maxH = fits(p) ? Math.max(150, p[1] - Math.max(18, p[4]) - Math.max(18, p[5]) - 10) : 720;
  };
  roomFor(pg);
  // разделы: лист (размер, поля) и число колонок; новый лист — с новой страницы, колонки — на той же
  let sheet = pg, cols = null, type = '', openCols = false, lead = 0;
  const colsXml = (c) => {
    if (!c) return '';
    const [gap, a, b] = c, W2 = ctx.maxW - gap;
    if (!(gap > 0 && a > 0 && b > 0 && W2 > 60)) return '<w:cols w:num="2" w:space="425"/>';
    if (Math.abs(a - b) < Math.max(a, b) * 0.06) return `<w:cols w:num="2" w:space="${t(gap, 100, 4000)}"/>`;
    const w1 = Math.round(W2 * a / (a + b) * 20);
    return `<w:cols w:num="2" w:space="${t(gap, 100, 4000)}" w:equalWidth="0"><w:col w:w="${w1}" w:space="${t(gap, 100, 4000)}"/><w:col w:w="${Math.round(W2 * 20) - w1}"/></w:cols>`;
  };
  // колонтитулы — у первого раздела, остальные берут их у него; на титуле без колонтитула — пустой
  let firstSect = true;
  const refs = () => {
    if (!firstSect || !titles.length) return '';
    firstSect = false;
    return titles.map((q) => `<w:${q.kind}Reference w:type="default" r:id="rId_${q.kind}"/>${titles.some((x) => x.first) ? `<w:${q.kind}Reference w:type="first" r:id="rId_${q.kind}${q.first ? 'First' : ''}"/>` : ''}`).join('');
  };
  const numXml = (head) => (head ? `${titles.from >= 0 && titles.from !== 1 ? `<w:pgNumType w:start="${titles.from}"/>` : ''}` : '');
  const sectXml = () => {
    const head = refs();
    return `<w:sectPr>${head}${type ? `<w:type w:val="${type}"/>` : ''}${sheetXml(sheet)}${numXml(head)}${colsXml(cols)}${head && titles.some((q) => q.first) ? '<w:titlePg/>' : ''}</w:sectPr>`;
  };
  // разрыв страницы — свойство следующего абзаца: отдельная строка с разрывом не помещалась под рисунком во весь лист
  // и давала пустую страницу. Перед таблицей свойства нет — там разрыв остаётся строкой
  const onNext = (i) => blocks[i] && blocks[i].pageBreak && blocks[i + 1] && blocks[i + 1].runs;
  const xml = [];
  let since = 0; // сколько блоков в текущем разделе
  // конец раздела записывается в свойствах его последнего абзаца
  const THIN = '<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr>';
  const endSection = () => {
    const s = sectXml(), last = xml[xml.length - 1] || '';
    since = 0;
    if (/<\/w:tbl><w:p\/>$/.test(last)) xml[xml.length - 1] = last.replace(/<w:p\/>$/, `<w:p><w:pPr>${s}</w:pPr></w:p>`);
    // по ширине: последнюю строку перед концом раздела Word растянул бы — раздел закрывает отдельный абзац почти без высоты
    else if (last.includes('<w:jc w:val="both"/>') && /^<w:p>/.test(last)) xml.push(`<w:p><w:pPr>${THIN}${s}</w:pPr></w:p>`);
    else if (/^<w:p><w:pPr>/.test(last)) xml[xml.length - 1] = last.replace('</w:pPr>', s + '</w:pPr>');
    else if (/^<w:p>/.test(last)) xml[xml.length - 1] = last.replace('<w:p>', `<w:p><w:pPr>${s}</w:pPr>`);
    else xml.push(`<w:p><w:pPr>${s}</w:pPr></w:p>`);
  };
  blocks.forEach((b, i) => {
    if (b.section) {
      const q = b.section, more = blocks.slice(i + 1).some((x) => !x.section);
      if (fits(q)) {
        if (since) endSection();
        if (xml.length) type = 'nextPage';
        sheet = q; cols = null; roomFor(sheet); lead = q[9] > 2 ? t(q[9], 0, 4000) : 0;
      } else if (q[0] === -2) {
        if (since) { endSection(); type = 'continuous'; }
        cols = q.slice(1, 4);
      } else if (q[0] === -1 && cols) {
        // последние колонки документа: Word ровняет их, только если дальше есть ещё раздел; левая была длиннее — ровнять не нужно
        if (!more && q[1] === 1) return;
        if (since) { endSection(); type = 'continuous'; }
        cols = null; openCols = !more;
      }
      return;
    }
    if (onNext(i)) return;
    xml.push(blockToXml({ ...b, newPage: onNext(i - 1), before: lead }, ctx));
    lead = 0;
    since++;
  });
  // после выровненных колонок в конце документа нужен абзац последнего раздела — почти без высоты
  if (openCols) xml.push(`<w:p><w:pPr>${THIN}</w:pPr></w:p>`);
  const body = xml.join('\n'), sect = sectXml();
  const spacing = ok && pg[7] > 0.9 && pg[7] < 3 ? `<w:spacing w:after="${t(pg[6], 0, 480)}" w:line="${Math.round(Math.min(480, Math.max(220, 240 * pg[7] / 1.15)))}" w:lineRule="auto"/>` : '<w:spacing w:after="160" w:line="276" w:lineRule="auto"/>';
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
  const zip = new JSZip();
  for (const im of Object.values(images)) if (!im.blob) zip.file(`word/media/${im.id}.${im.ext}`, im.b64, { base64: true });
  const titleParts = titles.flatMap((q) => {
    const tag = q.kind === 'header' ? 'hdr' : 'ftr';
    const part = (inner) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:${tag} ${W}>${inner}</w:${tag}>`;
    return [{ id: q.kind, kind: q.kind, xml: part(q.blocks.map((b) => titleFields(blockToXml({ ...b, tight: true }, ctx))).join('')) },
      ...(q.first ? [{ id: `${q.kind}First`, kind: q.kind, xml: part('<w:p/>') }] : [])];
  });
  for (const q of titleParts) zip.file(`word/${q.id}.xml`, q.xml);
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Default Extension="jpeg" ContentType="image/jpeg"/>
${titleParts.map((q) => `<Override PartName="/word/${q.id}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${q.kind}+xml"/>`).join('\n')}
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`);
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`);
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
${titleParts.map((q) => `<Relationship Id="rId_${q.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${q.kind}" Target="${q.id}.xml"/>`).join('\n')}
${Object.values(images).map((im) => `<Relationship Id="rId_${im.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${im.id}.${im.ext}"/>`).join('\n')}
${[...ctx.links].map(([href, id]) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escapeXml(href)}" TargetMode="External"/>`).join('\n')}
</Relationships>`);
  const heading = (n, sz) => `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:sz w:val="${sz}"/></w:rPr></w:style>`;
  zip.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles ${W}>
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${escapeXml(def.ff)}" w:hAnsi="${escapeXml(def.ff)}" w:cs="${escapeXml(def.ff)}" w:eastAsia="${escapeXml(def.ff)}"/><w:sz w:val="${Math.round(def.sz * 2)}"/><w:szCs w:val="${Math.round(def.sz * 2)}"/><w:lang w:val="ru-RU"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr>${spacing}</w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
${heading(1, 32)}${heading(2, 28)}${heading(3, 24)}
</w:styles>`);
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document ${W}><w:body>
${body || '<w:p/>'}
${sect}
</w:body></w:document>`);
  const out = await zip.generateAsync({ type: 'blob', mimeType: MIME.docx, compression: 'DEFLATE', compressionOptions: { level: 6 } }); // без сжатия DOCX в разы больше
  const media = Object.values(images).filter((im) => im.blob).map((im) => ({ path: `word/media/${im.id}.${im.ext}`, blob: im.blob }));
  return media.length ? zipAppend(out, media) : out;
}

/* ---- HTML → EPUB ---- */

/** Название, автор и язык из самой книги (EPUB, FB2); из остального — пусто */
async function bookMeta(file, c) {
  const xml = (s) => new DOMParser().parseFromString(s, 'application/xml');
  const get = (el, name) => (el && el.getElementsByTagNameNS('*', name)[0]?.textContent.trim()) || '';
  try {
    if (c === 'fb2') {
      const info = xml(await readText(file)).getElementsByTagNameNS('*', 'title-info')[0];
      const a = info && info.getElementsByTagNameNS('*', 'author')[0];
      return { title: get(info, 'book-title'), author: ['first-name', 'middle-name', 'last-name'].map((n) => get(a, n)).filter(Boolean).join(' '), lang: get(info, 'lang') };
    }
    if (c === 'epub') {
      await loadLib('jszip');
      const zip = await JSZip.loadAsync(file);
      const path = xml(await zip.file('META-INF/container.xml').async('string')).getElementsByTagNameNS('*', 'rootfile')[0].getAttribute('full-path');
      const opf = xml(await zip.file(path).async('string'));
      return { title: get(opf, 'title'), author: get(opf, 'creator'), lang: get(opf, 'language') };
    }
  } catch { /* без сведений о книге */ }
  return {};
}

/** Сноски в тексте: ссылка-номер → абзац с этой меткой. Возвращает тексты сносок, на ссылках остаётся data-note */
function markNotes(root) {
  const notes = new Map(), byId = new Map([...root.querySelectorAll('[id]')].map((el) => [el.id, el]));
  for (const a of root.querySelectorAll('a[href^="#"]')) {
    let id = a.getAttribute('href').slice(1);
    if (!byId.has(id)) try { id = decodeURIComponent(id); } catch { /* метка как есть */ }
    const el = byId.get(id);
    if (!el) { a.removeAttribute('href'); continue; }
    a.setAttribute('href', '#' + id);
    if (!(a.classList.contains('noteref') || a.closest('sup') || a.querySelector('sup'))) continue;
    if (!/^(LI|P|DIV|ASIDE|DD)$/.test(el.tagName) || el.contains(a) || [...notes.values()].some((n) => n.contains(a))) continue;
    notes.set(id, el);
    a.dataset.note = id;
  }
  return notes;
}

async function htmlToEpub(html, title, meta = {}) {
  await loadLib('jszip');
  const root = document.createElement('div');
  root.innerHTML = html;
  root.querySelectorAll('script, style, link, meta, iframe, object').forEach((n) => n.remove());
  title = meta.title || title;
  for (const el of markNotes(root).values()) el.setAttribute('epub:type', 'footnote');
  root.querySelectorAll('a[data-note]').forEach((a) => { a.setAttribute('epub:type', 'noteref'); a.removeAttribute('data-note'); });

  const images = [];
  for (const img of [...root.querySelectorAll('img')]) {
    const m = (img.getAttribute('src') || '').match(/^data:(image\/[\w+.-]+);base64,(.*)$/);
    if (!m) { img.remove(); continue; }
    const ext = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/gif': 'gif', 'image/svg+xml': 'svg', 'image/webp': 'webp' }[m[1]] || 'img';
    const name = `images/img${images.length + 1}.${ext}`;
    images.push({ name, mime: m[1], data: m[2] });
    for (const a of [...img.attributes]) if (a.name !== 'id') img.removeAttribute(a.name);
    img.setAttribute('src', '../' + name);
    img.setAttribute('alt', '');
  }

  // главы: новая глава на каждом H1/H2 и на разрыве страницы
  const chapters = [];
  let cur = null;
  const start = (t) => { cur = { title: t, nodes: [] }; chapters.push(cur); };
  for (const node of [...root.childNodes]) {
    if (node.nodeType === 1 && /^H[12]$/.test(node.tagName)) {
      if (!cur || cur.nodes.length) start(node.textContent.trim()); else cur.title = node.textContent.trim();
    } else if (node.nodeType === 1 && node.tagName === 'HR') {
      if (cur && cur.nodes.length) start(null);
      continue;
    }
    if (!cur) start(null);
    cur.nodes.push(node);
  }
  if (!chapters.length) start(title);
  chapters.forEach((c, i) => { c.title = c.title || (i === 0 ? title : `Часть ${i + 1}`); });

  // ссылки внутри книги: метка могла оказаться в другой главе
  const where = new Map();
  chapters.forEach((c, i) => c.nodes.forEach((n) => { if (n.nodeType === 1) for (const el of [n, ...n.querySelectorAll('[id]')]) if (el.id) where.set(el.id, i + 1); }));
  for (const a of root.querySelectorAll('a[href^="#"]')) { const id = a.getAttribute('href').slice(1); if (where.has(id)) a.setAttribute('href', `ch${where.get(id)}.xhtml#${id}`); else a.removeAttribute('href'); }

  const ser = new XMLSerializer();
  const xhtml = (t, body) => `<?xml version="1.0" encoding="utf-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" xml:lang="ru" lang="ru">
<head><meta charset="utf-8"/><title>${escapeXml(t)}</title><link rel="stylesheet" type="text/css" href="../style.css"/></head>
<body>
${body}
</body>
</html>`;
  const uid = (crypto.randomUUID && crypto.randomUUID()) || String(Date.now());

  const zip = new JSZip();
  zip.file('mimetype', 'application/epub+zip', { compression: 'STORE' });
  zip.file('META-INF/container.xml', `<?xml version="1.0" encoding="UTF-8"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
<rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles>
</container>`);
  zip.file('OEBPS/style.css', 'body{font-family:serif;line-height:1.5;margin:0 4%}img{max-width:100%}h1,h2,h3{line-height:1.2}table{border-collapse:collapse}td,th{border:1px solid #999;padding:2px 6px}');
  chapters.forEach((c, i) => {
    const body = c.nodes.map((n) => (n.nodeType === 3 ? escapeXml(n.textContent) : n.nodeType === 1 ? ser.serializeToString(n) : '')).join('\n');
    zip.file(`OEBPS/text/ch${i + 1}.xhtml`, xhtml(c.title, body));
  });
  for (const im of images) zip.file('OEBPS/' + im.name, im.data, { base64: true });

  const navItems = chapters.map((c, i) => `<li><a href="text/ch${i + 1}.xhtml">${escapeXml(c.title)}</a></li>`).join('\n');
  zip.file('OEBPS/nav.xhtml', `<?xml version="1.0" encoding="utf-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" xml:lang="ru" lang="ru">
<head><meta charset="utf-8"/><title>Оглавление</title></head>
<body><nav epub:type="toc" id="toc"><h1>Оглавление</h1><ol>
${navItems}
</ol></nav></body></html>`);
  zip.file('OEBPS/toc.ncx', `<?xml version="1.0" encoding="UTF-8"?>
<ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1">
<head><meta name="dtb:uid" content="urn:uuid:${uid}"/></head>
<docTitle><text>${escapeXml(title)}</text></docTitle>
<navMap>
${chapters.map((c, i) => `<navPoint id="np${i + 1}" playOrder="${i + 1}"><navLabel><text>${escapeXml(c.title)}</text></navLabel><content src="text/ch${i + 1}.xhtml"/></navPoint>`).join('\n')}
</navMap>
</ncx>`);
  const modified = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  zip.file('OEBPS/content.opf', `<?xml version="1.0" encoding="utf-8"?>
<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="uid" xml:lang="ru">
<metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
<dc:identifier id="uid">urn:uuid:${uid}</dc:identifier>
<dc:title>${escapeXml(title)}</dc:title>
${meta.author ? `<dc:creator>${escapeXml(meta.author)}</dc:creator>\n` : ''}<dc:language>${escapeXml(meta.lang || 'ru')}</dc:language>
<meta property="dcterms:modified">${modified}</meta>
</metadata>
<manifest>
<item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>
<item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>
<item id="css" href="style.css" media-type="text/css"/>
${chapters.map((c, i) => `<item id="ch${i + 1}" href="text/ch${i + 1}.xhtml" media-type="application/xhtml+xml"/>`).join('\n')}
${images.map((im, i) => `<item id="img${i + 1}" href="${im.name}" media-type="${im.mime}"/>`).join('\n')}
</manifest>
<spine toc="ncx">
${chapters.map((c, i) => `<itemref idref="ch${i + 1}"/>`).join('\n')}
</spine>
</package>`);
  return zip.generateAsync({ type: 'blob', mimeType: MIME.epub, compression: 'DEFLATE', compressionOptions: { level: 6 } }); // mimetype остаётся STORE (задано у файла)
}

/* ---- HTML → FB2 ---- */

async function htmlToFb2(html, title, meta = {}) {
  const root = document.createElement('div');
  root.innerHTML = html;
  title = meta.title || title;
  // сноски — в отдельную часть книги, как принято в FB2
  const notes = [...markNotes(root)].map(([id, el]) => {
    const refs = [...root.querySelectorAll('a[data-note]')].filter((a) => a.dataset.note === id);
    const num = refs[0].textContent.trim();
    const holder = el.closest('ol, ul');
    el.querySelectorAll('a[href^="#"]').forEach((a) => { if (/^[↑↩^]/.test(a.textContent.trim())) a.remove(); }); // «вернуться к тексту»
    const head = el.querySelector('sup');
    if (head && head.textContent.trim() === num) head.remove();
    const box = document.createElement('div');
    if (el.tagName === 'P') box.append(el.cloneNode(true)); else box.append(...el.childNodes);
    el.remove();
    if (holder && !holder.children.length) holder.remove();
    return { id, num, box };
  });
  // заголовок «Примечания» без самих примечаний
  if (notes.length) for (const h of root.querySelectorAll('h1, h2')) if (/^(примечания|сноски|notes)$/i.test(h.textContent.trim()) && (!h.nextElementSibling || /^(HR|H1|H2)$/.test(h.nextElementSibling.tagName))) h.remove();
  notes.forEach((n) => root.append(n.box)); // чтобы картинки внутри сносок тоже попали в книгу
  const images = await prepareImages(root);
  notes.forEach((n) => n.box.remove());
  const blocks = collectBlocks(root);
  const noteId = new Map(notes.map((n, i) => [n.id, `n${i + 1}`]));
  // строки: '<p>…</p>' или '<image l:href="#id"/>' (картинка в FB2 — отдельный блок)
  const paras = (runs) => {
    const out = [];
    let cur = '';
    const flush = () => { if (cur.trim()) out.push(`<p>${cur.trim()}</p>`); cur = ''; };
    for (const r of runs) {
      if (r.br) { flush(); continue; }
      if (r.img) { flush(); if (images[r.img]) out.push(`<image l:href="#${r.img}"/>`); continue; }
      let t = escapeXml(r.text);
      if (noteId.has(r.note)) { cur += `<a l:href="#${noteId.get(r.note)}" type="note">${t}</a>`; continue; }
      if (r.va === 'superscript') t = `<sup>${t}</sup>`;
      if (r.va === 'subscript') t = `<sub>${t}</sub>`;
      if (r.s) t = `<strikethrough>${t}</strikethrough>`;
      if (r.b) t = `<strong>${t}</strong>`;
      if (r.i) t = `<emphasis>${t}</emphasis>`;
      if (r.href) t = `<a l:href="${escapeXml(r.href)}">${t}</a>`;
      cur += t;
    }
    flush();
    return out;
  };
  const inline = (runs) => paras(runs).filter((p) => p.startsWith('<p>')).map((p) => p.slice(3, -4)).join(' ');
  const sections = [];
  let sec = null;
  const open = (t) => { sec = { title: t, body: [] }; sections.push(sec); };
  for (const b of blocks) {
    if (b.pageBreak) continue;
    if (b.style === 'Heading1' || b.style === 'Heading2') { open(`<p>${inline(b.runs)}</p>`); continue; }
    if (!sec) open(null);
    if (b.table) {
      sec.body.push('<table>' + b.table.map((row) => '<tr>' + row.map((c) => {
        const t = c.th ? 'th' : 'td';
        // объединённые ячейки FB2 понимает так же, как HTML
        return `<${t}${c.colspan > 1 ? ` colspan="${c.colspan}"` : ''}${c.rowspan > 1 ? ` rowspan="${c.rowspan}"` : ''}>${inline(c.runs)}</${t}>`;
      }).join('') + '</tr>').join('') + '</table>');
    } else if (b.style === 'Heading3') sec.body.push(`<subtitle>${inline(b.runs)}</subtitle>`);
    else sec.body.push(...paras(b.runs));
  }
  if (!sections.length) open(null);
  const date = new Date().toISOString().slice(0, 10);
  const uid = (crypto.randomUUID && crypto.randomUUID()) || String(Date.now());
  // в FB2 секция должна начинаться с текста, а не с картинки/таблицы — тогда добавляем пустую строку
  const xml = sections.map((s) => `<section>${s.title ? `<title>${s.title}</title>` : ''}\n${s.body.join('\n') || '<empty-line/>'}\n</section>`).join('\n');
  const notesXml = notes.map((n) => {
    const body = collectBlocks(n.box).flatMap((b) => (b.table ? b.table.map((row) => `<p>${row.map((c) => inline(c.runs)).join(' ')}</p>`) : b.runs ? paras(b.runs) : []));
    return `<section id="${noteId.get(n.id)}"><title><p>${escapeXml(n.num)}</p></title>\n${body.join('\n') || '<empty-line/>'}\n</section>`;
  }).join('\n');
  const [, first, last] = /^(?:(.*)\s)?(\S*)$/.exec((meta.author || '').trim().replace(/\s+/g, ' ')) || [];
  const binaries = Object.values(images).map((im) => `<binary id="${im.id}" content-type="image/${im.ext}">${im.b64}</binary>`).join('\n');
  return `<?xml version="1.0" encoding="UTF-8"?>
<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">
<description>
<title-info><genre>prose</genre><author><first-name>${escapeXml(first || '')}</first-name><last-name>${escapeXml(last || '')}</last-name></author><book-title>${escapeXml(title)}</book-title><lang>${escapeXml(meta.lang || 'ru')}</lang></title-info>
<document-info><author><nickname>BullConvert</nickname></author><program-used>BullConvert</program-used><date value="${date}">${date}</date><id>${uid}</id><version>1.0</version></document-info>
</description>
<body>
<title><p>${escapeXml(title)}</p></title>
${xml}
</body>
${notes.length ? `<body name="notes">\n<title><p>Примечания</p></title>\n${notesXml}\n</body>\n` : ''}${binaries}
</FictionBook>
`;
}

async function convertDoc(file, ext, target, opts, onProgress, onStatus, htmlOverride) {
  const c = canon(ext);
  const title = baseOf(file.name);
  if (ext === 'ai') { // Illustrator с 9-й версии хранит рисунок как PDF
    const head = new Uint8Array(await file.slice(0, 1024).arrayBuffer());
    if (!String.fromCharCode(...head).includes('%PDF')) throw new Error('Этот файл AI сохранён без PDF-совместимости (старый Illustrator). Пересохраните его в Illustrator с галочкой «Создать PDF-совместимый файл».');
    if (target === 'pdf') return new Blob([file], { type: 'application/pdf' });
  }
  if (c === 'xps' && target === 'pdf') return pagesToPdf(file, c, opts, onProgress, onStatus);
  if ((c === 'pdf' || c === 'djvu' || c === 'xps') && (target === 'png' || target === 'jpg')) return pagesToImages(file, c, target, opts, onProgress, onStatus);
  if ((c === 'srt' || c === 'vtt' || c === 'ass') && ['srt', 'vtt', 'ass', 'sbv', 'lrc'].includes(target)) return convertSubtitles(file, target);
  if ((c === 'pdf' || c === 'djvu') && target === 'pptx') return pagesToPptx(file, c, opts, onProgress, onStatus);
  if ((c === 'pdf' || c === 'djvu' || c === 'xps') && target === 'tiff') return pagesToTiff(file, c, onProgress, onStatus);
  if ((c === 'pdf' || c === 'djvu') && target === 'cbz') {
    const r = await pagesToImages(file, c, 'jpg', opts, onProgress, onStatus);
    let blob = r.blob || r;
    if (!r.blob) { await loadLib('jszip'); const z = new JSZip(); z.file(`${title}_стр1.jpg`, blob); blob = await z.generateAsync({ type: 'blob' }); }
    return { blob: new Blob([blob], { type: MIME.cbz }), ext: 'cbz' };
  }
  // ODP → PPTX: слайды через PDF, каждый — картинкой
  if (c === 'odp' && target === 'pptx') {
    const pdf = await convertDoc(file, ext, 'pdf', opts, () => {}, onStatus, htmlOverride);
    return pagesToPptx(new File([pdf.blob || pdf], `${title}.pdf`), 'pdf', opts, onProgress, onStatus);
  }
  if (c === 'eml' && target === 'attach') return emlAttachments(file);
  if (c === 'pdf' && target === 'xlsx') return pdfToXlsx(file, onProgress, onStatus);
  if (c === 'djvu' && target === 'pdf' && !htmlOverride) return pagesToPdf(file, c, opts, onProgress, onStatus);
  // старый DOC: сначала в DOCX со всем оформлением, дальше — как любой DOCX. Word 6/95 и повреждённые — простым разбором ниже
  if (c === 'doc' && !htmlOverride && typeof doc97ToDocx === 'function') {
    try {
      onStatus('Чтение старого формата Office…');
      const docx = await doc97ToDocx(file, onStatus);
      return target === 'docx' ? docx : await convertDoc(new File([docx], `${title}.docx`), 'docx', target, opts, onProgress, onStatus);
    } catch (e) { console.warn('Подробный разбор DOC не удался, беру простой:', e); }
  }
  // RTF и ODT — так же: сначала DOCX со всем оформлением
  if ((c === 'rtf' || c === 'odt') && !htmlOverride && typeof richDocx === 'function') {
    try {
      await guardZipFile(file);
      const docx = await (c === 'rtf' ? rtfToDocx : odtToDocx)(file, onStatus);
      return target === 'docx' ? docx : await convertDoc(new File([docx], `${title}.docx`), 'docx', target, opts, onProgress, onStatus);
    } catch (e) { console.warn('Подробный разбор не удался, беру простой:', e); }
  }
  if (target === 'xlsx' && c !== 'pdf') return tablesToXlsx(htmlOverride ?? await docToHtml(file, ext, onProgress, onStatus));
  // DOCX → PDF/картинки: вёрстка прямо по разметке Word (поля, отступы, таблицы, шрифты как в документе)
  if (c === 'docx' && !htmlOverride && ['pdf', 'png', 'jpg'].includes(target)) {
    try {
      const { blob, skippedImages } = await docxToPdf(file, onStatus);
      const warn = skippedImages ? `⚠ не перенесено картинок: ${skippedImages} (формат EMF/WMF)` : undefined;
      if (target === 'pdf') return warn ? { blob, ext: 'pdf', warn } : blob;
      return pagesToImages(new File([blob], `${title}.pdf`), 'pdf', target, opts, onProgress, onStatus);
    } catch (e) {
      console.warn('Прямая вёрстка DOCX не удалась, делаю через HTML:', e);
    }
  }

  // «DOCX по ГОСТ»: сначала DOCX (из Word — как есть, из остального — через текст), затем оформление
  if (target === 'gost') {
    let docxBlob = c === 'docx' && !htmlOverride ? file : null;
    if (!docxBlob) {
      let h = htmlOverride ?? await docToHtml(file, ext, onProgress, onStatus);
      if (typeof mathToImages === 'function') h = await mathToImages(h);
      docxBlob = await htmlToDocx(h);
    }
    onStatus('Оформление по ГОСТ…');
    return { blob: await docxToGost(docxBlob), ext: 'docx', suffix: ' (ГОСТ)', note: 'поля 30/15/20/20, Times New Roman 14, интервал 1,5' };
  }

  // отчёт с рамками из знаков (программы DOS): моноширинный шрифт, строки и пробелы как есть
  if (c === 'txt' && target === 'pdf' && !htmlOverride && file.size <= 1048576) {
    const text = await readText(file);
    if ((text.match(/[\u2500-\u259f]/g) || []).length >= 10) {
      const docx = await htmlToDocx(`<pre>${escapeHtml(text.replace(/\r\n?/g, '\n').replace(/\t/g, '        '))}</pre>`);
      return (await docxToPdf(new File([docx], `${title}.docx`), onStatus)).blob;
    }
  }
  // большой простой текст → PDF напрямую (универсальная вёрстка на таком объёме работает минутами)
  if (c === 'txt' && target === 'pdf' && !htmlOverride && file.size > 150 * 1024) return textToPdfFast(await readText(file), title, onStatus);
  // htmlOverride — текст, отредактированный пользователем в конвертере
  const images = target === 'docx' ? new Map() : null; // фото страниц PDF — отдельно от текста
  let html = htmlOverride ?? await docToHtml(file, ext, onProgress, onStatus, images);
  // формулы: в HTML остаются настоящими (MathML), в TXT/Markdown — линейной записью, в остальных — картинками
  if (typeof mathToImages === 'function' && /<math[\s>]/i.test(html)) {
    if (target === 'txt' || target === 'md') html = mathToLinear(html);
    else if (target !== 'html') { onStatus('Формулы…'); html = await mathToImages(html); }
  }
  // Word, RTF, ODT, книги… → JPG/PNG: сначала PDF, затем его страницы картинками
  if (target === 'png' || target === 'jpg') {
    onStatus('Вёрстка страниц…');
    const pdf = await htmlToPdf(html, title);
    return pagesToImages(new File([pdf], `${title}.pdf`), 'pdf', target, opts, onProgress, onStatus);
  }
  switch (target) {
    case 'html': return new Blob([htmlPage(title, html)], { type: MIME.html });
    case 'txt': {
      const txt = htmlToText(html);
      if (!txt.trim() && /<img\b/i.test(html)) throw new Error('В файле только картинки, текста нет. Выберите Word, HTML или JPG.');
      return new Blob([txt], { type: MIME.txt });
    }
    case 'md': {
      await loadLib('turndown');
      const td = new TurndownService({ headingStyle: 'atx', codeBlockStyle: 'fenced', bulletListMarker: '-' });
      // встроенные (data:) картинки сделали бы .md огромным — пропускаем, ссылки на файлы оставляем
      td.addRule('dataImages', {
        filter: (n) => n.nodeName === 'IMG' && /^data:/i.test(n.getAttribute('src') || ''),
        replacement: () => '',
      });
      // таблицы → таблицы Markdown (первая строка — заголовок)
      td.addRule('tables', {
        filter: 'table',
        replacement: (content, node) => {
          // объединённые ячейки: текст в первой, остальные места пустые — столбцы не съезжают
          const rows = [...node.rows].map(() => []);
          [...node.rows].forEach((tr, y) => {
            let x = 0;
            for (const c of tr.cells) {
              while (rows[y][x] !== undefined) x++;
              const w = Math.min(100, c.colSpan || 1), h = Math.min(rows.length - y, c.rowSpan || 1);
              for (let i = 0; i < h; i++) for (let k = 0; k < w; k++) rows[y + i][x + k] = '';
              rows[y][x] = cellText(c).replace(/\|/g, '\\|');
              x += w;
            }
          });
          if (!rows.length) return '';
          const cols = Math.max(...rows.map((r) => r.length));
          const line = (r) => `| ${Array.from({ length: cols }, (_, i) => r[i] || '').join(' | ')} |`;
          return '\n\n' + [line(rows[0]), `| ${Array(cols).fill('---').join(' | ')} |`, ...rows.slice(1).map(line)].join('\n') + '\n\n';
        },
      });
      const md = td.turndown(html.replace(/ href="([^"]*)"/g, (m, u) => ` href="${u.trim().replace(/ /g, '%20')}"`)); // пробел в адресе обрывает ссылку Markdown
      if (!md.replace(/[\s*_-]/g, '') && /<img\b/i.test(html)) throw new Error('В файле только картинки, текста нет. Выберите Word, HTML или JPG.');
      return new Blob([md], { type: MIME.md });
    }
    case 'pdf':
      onStatus('Создание PDF…');
      // слайды старого PowerPoint — на альбомных листах
      if (c === 'ppt' || c === 'odp') return htmlToPdfText(html, title, { landscape: true }).catch(() => htmlToPdf(html, title));
      return htmlToPdf(html, title);
    case 'docx': return htmlToDocx(html, images);
    case 'odt': return htmlToOdt(html);
    case 'rtf': return htmlToRtf(html);
    case 'epub': return htmlToEpub(html, title, await bookMeta(file, c));
    case 'fb2': return new Blob([await htmlToFb2(html, title, await bookMeta(file, c))], { type: MIME.fb2 });
  }
  throw new Error('Неизвестный целевой формат.');
}

/* ========================= АУДИО И ВИДЕО ========================= */

/** AIFF/AIFC (без сжатия) и Sun AU → AudioBuffer; для других файлов — null */
function decodePcmAudio(ab) {
  const v = new DataView(ab), s4 = (o) => String.fromCharCode(v.getUint8(o), v.getUint8(o + 1), v.getUint8(o + 2), v.getUint8(o + 3));
  if (ab.byteLength < 28) return null;
  let ch, rate, bits, data, len, le = false, enc = 'pcm';
  if (s4(0) === 'FORM' && (s4(8) === 'AIFF' || s4(8) === 'AIFC')) {
    for (let o = 12; o + 8 <= ab.byteLength;) {
      const id = s4(o), size = v.getUint32(o + 4);
      if (id === 'COMM') {
        ch = v.getUint16(o + 8); bits = v.getUint16(o + 14);
        const e = (v.getUint16(o + 16) & 0x7FFF) - 16383;
        rate = Math.round(v.getUint32(o + 18) * 2 ** (e - 31) + v.getUint32(o + 22) * 2 ** (e - 63));
        if (s4(8) === 'AIFC') { const c = s4(o + 26); if (c === 'sowt') le = true; else if (c === 'fl32' || c === 'FL32') enc = 'float'; else if (c === 'ulaw' || c === 'ULAW') { enc = 'ulaw'; bits = 8; } else if (!['NONE', 'twos', 'in24', 'in32'].includes(c)) throw new Error(`Сжатый AIFF (${c}) браузер не читает.`); }
      } else if (id === 'SSND') { const off = v.getUint32(o + 8); data = o + 16 + off; len = size - 8 - off; }
      o += 8 + size + (size & 1);
    }
  } else if (s4(0) === '.snd') {
    data = v.getUint32(4); len = v.getUint32(8); ch = v.getUint32(20); rate = v.getUint32(16);
    const code = v.getUint32(12);
    bits = { 1: 8, 2: 8, 3: 16, 4: 24, 5: 32, 6: 32 }[code];
    if (code === 6) enc = 'float';
    if (code === 1) enc = 'ulaw'; // μ-law — самый частый вид старых .au
    if (!bits) throw new Error('Этот вид файла AU (сжатый) браузер не читает.');
    if (len === 0xFFFFFFFF) len = ab.byteLength - data;
  } else return null;
  if (!(ch > 0 && ch <= 32 && rate > 0 && bits && data != null)) throw new Error('Файл звука повреждён.');
  const bps = Math.ceil(bits / 8), frames = Math.floor(Math.min(len, ab.byteLength - data) / (bps * ch));
  if (!(frames > 0)) throw new Error('В файле нет звука.');
  const out = new AudioBuffer({ length: frames, numberOfChannels: ch, sampleRate: Math.min(384000, Math.max(3000, rate)) });
  const chans = Array.from({ length: ch }, (_, c) => out.getChannelData(c));
  let o = data;
  for (let i = 0; i < frames; i++) for (let c = 0; c < ch; c++, o += bps) {
    let x;
    if (enc === 'float') x = v.getFloat32(o, le);
    else if (enc === 'ulaw') { const u = ~v.getUint8(o) & 255, e = (u >> 4) & 7, m = u & 15, s = ((m << 3) + 132 << e) - 132; x = (u & 128 ? -s : s) / 32768; }
    else if (bps === 1) x = v.getInt8(o) / 128; // 8 бит в AIFF и AU — со знаком
    else if (bps === 2) x = v.getInt16(o, le) / 32768;
    else if (bps === 3) x = (le ? (v.getInt8(o + 2) << 16) | (v.getUint8(o + 1) << 8) | v.getUint8(o) : (v.getInt8(o) << 16) | (v.getUint8(o + 1) << 8) | v.getUint8(o + 2)) / 8388608;
    else x = v.getInt32(o, le) / 2147483648;
    chans[c][i] = x;
  }
  return out;
}

/** AMR (диктофоны, старые телефоны) → AudioBuffer; модуль opencore-amr (Apache-2.0) встроен в один файл ≈240 КБ */
async function decodeAmr(raw) {
  let decode;
  try { decode = (await import(vendorUrl('npm/@audio/decode-amr@1.3.1/decode-amr.js'))).default; }
  catch (e) { throw new Error('Не удалось загрузить модуль для AMR. Обновите страницу.', { cause: e }); }
  const { channelData, sampleRate } = await decode(new Uint8Array(raw));
  if (!channelData.length || !channelData[0].length) throw new Error('В файле AMR нет звука (файл повреждён?).');
  const buf = new AudioBuffer({ length: channelData[0].length, sampleRate, numberOfChannels: 1 });
  buf.copyToChannel(channelData[0], 0);
  return buf;
}

async function decodeAudio(file) {
  const raw = await file.arrayBuffer();
  const pcm = decodePcmAudio(raw);
  if (pcm) return pcm;
  const head = new Uint8Array(raw, 0, Math.min(9, raw.byteLength));
  if (String.fromCharCode(...head).startsWith('#!AMR')) return decodeAmr(raw);
  const Ctx = window.AudioContext || window.webkitAudioContext;
  const ctx = new Ctx();
  try {
    return await ctx.decodeAudioData(raw);
  } catch {
    throw new Error('Браузер не смог прочитать звук из этого файла (кодек не поддерживается или нет звуковой дорожки).');
  } finally {
    ctx.close();
  }
}

function floatTo16(f32) {
  const out = new Int16Array(f32.length);
  for (let i = 0; i < f32.length; i++) {
    const s = Math.max(-1, Math.min(1, f32[i]));
    out[i] = s < 0 ? s * 0x8000 : s * 0x7fff;
  }
  return out;
}

/** AIFF (Apple): 16 бит, big-endian; частота — 80-битным числом */
function encodeAIFF(buf) {
  const ch = buf.numberOfChannels, rate = buf.sampleRate, len = buf.length, dataSize = len * ch * 2;
  const ab = new ArrayBuffer(54 + dataSize), v = new DataView(ab);
  const str = (o, s) => { for (let i = 0; i < s.length; i++) v.setUint8(o + i, s.charCodeAt(i)); };
  str(0, 'FORM'); v.setUint32(4, 46 + dataSize); str(8, 'AIFF');
  str(12, 'COMM'); v.setUint32(16, 18); v.setUint16(20, ch); v.setUint32(22, len); v.setUint16(26, 16);
  const e = Math.floor(Math.log2(rate)); // частота как 80-битное число с плавающей точкой
  v.setUint16(28, 16383 + e); v.setUint32(30, Math.floor(rate / 2 ** (e - 31)) >>> 0); v.setUint32(34, 0);
  str(38, 'SSND'); v.setUint32(42, 8 + dataSize); v.setUint32(46, 0); v.setUint32(50, 0);
  const chans = Array.from({ length: ch }, (_, c) => buf.getChannelData(c));
  let o = 54;
  for (let i = 0; i < len; i++) for (let c = 0; c < ch; c++) { const s = Math.max(-1, Math.min(1, chans[c][i])); v.setInt16(o, s < 0 ? s * 0x8000 : s * 0x7fff); o += 2; }
  return new Blob([ab], { type: MIME.aiff });
}

/** Многостраничный TIFF (RGB, сжатие PackBits — открывается везде): страница — 150 dpi */
async function pagesToTiff(file, ext, onProgress, onStatus) {
  const pages = [];
  let total = 0;
  for await (const pg of pagesOf(file, ext)) {
    onStatus(`Страница ${pg.index} из ${pg.total}…`);
    let c = await pg.canvas();
    if (c.width > 1240) { const s = document.createElement('canvas'); s.width = 1240; s.height = Math.round(c.height * 1240 / c.width); s.getContext('2d').drawImage(c, 0, 0, s.width, s.height); c.width = 0; c = s; }
    const w = c.width, h = c.height, g = c.getContext('2d');
    g.globalCompositeOperation = 'destination-over'; g.fillStyle = '#fff'; g.fillRect(0, 0, w, h);
    const px = g.getImageData(0, 0, w, h).data;
    c.width = c.height = 0;
    if (pg.release) pg.release();
    // PackBits по строкам: одинаковые байты (белые поля) сжимаются в разы
    const out = new Uint8Array(w * h * 3 + Math.ceil(w * 3 / 128) * h + 16);
    let o = 0;
    const row = new Uint8Array(w * 3);
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) { const s = (y * w + x) * 4; row[x * 3] = px[s]; row[x * 3 + 1] = px[s + 1]; row[x * 3 + 2] = px[s + 2]; }
      let i = 0;
      while (i < row.length) {
        let r = 1;
        while (i + r < row.length && r < 128 && row[i + r] === row[i]) r++;
        if (r > 2) { out[o++] = 257 - r; out[o++] = row[i]; i += r; continue; }
        let j = i;
        while (j < row.length && j - i < 128 && !(j + 2 < row.length && row[j] === row[j + 1] && row[j] === row[j + 2])) j++;
        out[o++] = j - i - 1; out.set(row.subarray(i, j), o); o += j - i; i = j;
      }
    }
    total += o;
    if (total > 1500 * 1024 * 1024) throw new Error('TIFF получится больше 1,5 ГБ. Выберите PNG или JPG.');
    pages.push({ w, h, data: out.slice(0, o) });
    onProgress(pg.index / pg.total * 0.95);
  }
  // файл: заголовок, затем для каждой страницы данные и её каталог тегов (IFD)
  const TAGS = 12, ifdSize = 2 + TAGS * 12 + 4 + 6 + 16; // + BitsPerSample (3×2) + разрешение (2×8)
  const size = 8 + pages.reduce((n, p) => n + p.data.length + (p.data.length & 1) + ifdSize, 0);
  const ab = new Uint8Array(size), v = new DataView(ab.buffer);
  v.setUint16(0, 0x4949); v.setUint16(2, 42, true);
  let o = 8, link = 4;
  for (const p of pages) {
    const dataAt = o; ab.set(p.data, o); o += p.data.length + (p.data.length & 1);
    v.setUint32(link, o, true);
    const ifd = o, extra = ifd + 2 + TAGS * 12 + 4;
    v.setUint16(ifd, TAGS, true);
    let t = ifd + 2;
    const tag = (id, type, count, val) => { v.setUint16(t, id, true); v.setUint16(t + 2, type, true); v.setUint32(t + 4, count, true); if (type === 3 && count === 1) v.setUint16(t + 8, val, true); else v.setUint32(t + 8, val, true); t += 12; };
    tag(256, 4, 1, p.w); tag(257, 4, 1, p.h); tag(258, 3, 3, extra); tag(259, 3, 1, 32773); tag(262, 3, 1, 2);
    tag(273, 4, 1, dataAt); tag(277, 3, 1, 3); tag(278, 4, 1, p.h); tag(279, 4, 1, p.data.length);
    tag(282, 5, 1, extra + 6); tag(283, 5, 1, extra + 14); tag(296, 3, 1, 2);
    link = t; v.setUint32(t, 0, true);
    for (let k = 0; k < 3; k++) v.setUint16(extra + k * 2, 8, true);
    v.setUint32(extra + 6, 150, true); v.setUint32(extra + 10, 1, true); v.setUint32(extra + 14, 150, true); v.setUint32(extra + 18, 1, true);
    o = ifd + ifdSize;
  }
  return pages.length > 1 ? { blob: new Blob([ab], { type: MIME.tiff }), ext: 'tiff', note: `${pages.length} стр.` } : new Blob([ab], { type: MIME.tiff });
}

/** Таблицы из документа (Word, ODT, RTF, HTML, Markdown) → книга Excel: каждая таблица — свой лист */
async function tablesToXlsx(html) {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const tables = [...doc.querySelectorAll('table')].filter((t) => !t.parentElement.closest('table'));
  if (!tables.length) throw new Error('В документе нет таблиц — переводить в Excel нечего.');
  await loadLib('xlsx');
  const wb = XLSX.utils.book_new();
  tables.forEach((t, i) => XLSX.utils.book_append_sheet(wb, XLSX.utils.table_to_sheet(t, { raw: false }), `Таблица ${i + 1}`));
  return { blob: new Blob([XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true })], { type: MIME.xlsx }), ext: 'xlsx', note: `таблиц: ${tables.length}` };
}

function encodeWAV(buf) {
  const ch = buf.numberOfChannels, rate = buf.sampleRate, len = buf.length;
  const dataSize = len * ch * 2;
  const ab = new ArrayBuffer(44 + dataSize);
  const v = new DataView(ab);
  const str = (o, s) => { for (let i = 0; i < s.length; i++) v.setUint8(o + i, s.charCodeAt(i)); };
  str(0, 'RIFF'); v.setUint32(4, 36 + dataSize, true); str(8, 'WAVE');
  str(12, 'fmt '); v.setUint32(16, 16, true); v.setUint16(20, 1, true); v.setUint16(22, ch, true);
  v.setUint32(24, rate, true); v.setUint32(28, rate * ch * 2, true); v.setUint16(32, ch * 2, true); v.setUint16(34, 16, true);
  str(36, 'data'); v.setUint32(40, dataSize, true);
  const chans = Array.from({ length: ch }, (_, c) => buf.getChannelData(c));
  let o = 44;
  for (let i = 0; i < len; i++) {
    for (let c = 0; c < ch; c++) {
      const s = Math.max(-1, Math.min(1, chans[c][i]));
      v.setInt16(o, s < 0 ? s * 0x8000 : s * 0x7fff, true);
      o += 2;
    }
  }
  return new Blob([ab], { type: MIME.wav });
}

/** Не больше, чем занимает весь исходный файл: 320 кбит/с из слабого звука — лишний вес без пользы */
const mp3Kbps = (want, file, seconds) => {
  const src = file && seconds > 0 ? file.size * 8 / seconds / 1000 * 1.05 : Infinity;
  return [320, 256, 224, 192, 160, 128, 96].find((k) => k <= Math.min(want || 192, src)) || 96;
};
async function encodeMP3(buf, kbps, onProgress) {
  await loadLib('lame');
  const ch = Math.min(2, buf.numberOfChannels);
  const enc = new lamejs.Mp3Encoder(ch, buf.sampleRate, kbps);
  const L = floatTo16(buf.getChannelData(0));
  const R = ch > 1 ? floatTo16(buf.getChannelData(1)) : null;
  const block = 1152 * 16;
  const parts = [];
  for (let i = 0, n = 0; i < L.length; i += block, n++) {
    const out = ch > 1 ? enc.encodeBuffer(L.subarray(i, i + block), R.subarray(i, i + block)) : enc.encodeBuffer(L.subarray(i, i + block));
    if (out.length) parts.push(new Uint8Array(out));
    if (n % 20 === 0) { onProgress(i / L.length); await tick(); }
  }
  const end = enc.flush();
  if (end.length) parts.push(new Uint8Array(end));
  return new Blob(parts, { type: MIME.mp3 });
}

/**
 * Звук → MP3 потоком: Mediabunny достаёт звук кусками (WebCodecs), lamejs кодирует в отдельном потоке (mp3.js).
 * null — так нельзя (нет WebCodecs, редкий кодек, частота выше 48 кГц): тогда старый путь целиком.
 */
async function mp3Stream(file, kbps, trim, onProgress, onStatus) {
  if (typeof AudioDecoder === 'undefined' || typeof Worker === 'undefined') return null;
  const M = await mediabunny();
  const input = new M.Input({ source: new M.BlobSource(file), formats: M.ALL_FORMATS });
  let worker = null;
  try {
    const track = await input.getPrimaryAudioTrack();
    if (!track || !(await track.canDecode())) return null;
    const sr = track.sampleRate, ch = Math.min(2, track.numberOfChannels);
    if (![8000, 11025, 12000, 16000, 22050, 24000, 32000, 44100, 48000].includes(sr)) return null;
    const total = await track.computeDuration();
    const from = (trim && trim.start) || 0, to = Math.min(total, (trim && trim.end) || total);
    worker = new Worker('mp3.js');
    let wait = null;
    worker.onmessage = ({ data }) => { const w = wait; wait = null; if (w) (data.error ? w.reject(new Error(data.error)) : w.resolve(data)); };
    worker.onerror = () => { const w = wait; wait = null; if (w) w.reject(new Error('кодировщик MP3 не загрузился')); };
    // поток, убитый системой без события error, не должен подвесить очередь: не больше 60 с на кусок
    const ask = (msg, tr) => new Promise((resolve, reject) => {
      const t = setTimeout(() => { wait = null; reject(new Error('кодировщик MP3 не отвечает')); }, 60000);
      wait = { resolve: (v) => { clearTimeout(t); resolve(v); }, reject: (e) => { clearTimeout(t); reject(e); } };
      worker.postMessage(msg, tr || []);
    });
    await ask({ init: { ch, sr, kbps: mp3Kbps(kbps, file, total), lib: new URL(CDN.lame, location.href).href } });
    onStatus('Перевод звука в MP3…');
    const parts = [];
    const sink = new M.AudioSampleSink(track);
    const to16 = (f) => { const o = new Int16Array(f.length); for (let i = 0; i < f.length; i++) { const s = f[i] < -1 ? -1 : f[i] > 1 ? 1 : f[i]; o[i] = s < 0 ? s * 0x8000 : s * 0x7fff; } return o; };
    let L = [], R = [], have = 0;
    const send = async () => {
      if (!have) return;
      const join = (a) => { const o = new Float32Array(have); let p = 0; for (const x of a) { o.set(x, p); p += x.length; } return o; };
      const l = to16(join(L)), r = ch > 1 ? to16(join(R)) : null;
      L = []; R = []; have = 0;
      const { mp3 } = await ask({ pcm: r ? [l, r] : [l] }, r ? [l.buffer, r.buffer] : [l.buffer]);
      if (mp3.length) parts.push(mp3);
    };
    for await (const s of sink.samples(from, to)) {
      try {
        const n = s.numberOfFrames, l = new Float32Array(n);
        s.copyTo(l, { planeIndex: 0, format: 'f32-planar' });
        L.push(l);
        if (ch > 1) { const r = new Float32Array(n); s.copyTo(r, { planeIndex: Math.min(1, s.numberOfChannels - 1), format: 'f32-planar' }); R.push(r); }
        have += n;
        onProgress(Math.min(0.99, (s.timestamp - from) / Math.max(0.01, to - from)));
      } finally { s.close(); }
      if (have >= sr * 4) await send(); // ~4 секунды звука за раз
    }
    await send();
    const { mp3 } = await ask({ flush: true });
    if (mp3.length) parts.push(mp3);
    if (!parts.length) return null;
    return new Blob(parts, { type: MIME.mp3 });
  } finally {
    if (worker) worker.terminate();
    input.dispose && input.dispose();
  }
}

/** Перекодирование видео (WEBM или MP4) записью воспроизведения — идёт в реальном времени */
async function recordVideo(file, target, onProgress, trim) {
  if (!window.MediaRecorder) throw new Error('Этот браузер не поддерживает запись видео.');
  const mime = recordable(target === 'mp4' ? MP4_TYPES : WEBM_TYPES);
  if (!mime) throw new Error(`Этот браузер не умеет сохранять видео в ${target.toUpperCase()}${target === 'mp4' ? ' — выберите WEBM или откройте сайт в Chrome/Edge/Safari' : ''}.`);

  const url = URL.createObjectURL(file);
  const video = document.createElement('video');
  video.src = url;
  video.playsInline = true;
  let actx, rec = null;
  try {
    await new Promise((res, rej) => {
      video.onloadedmetadata = res;
      video.onerror = () => rej(new Error('Браузер не может воспроизвести это видео (кодек не поддерживается).'));
    });
    const capture = video.captureStream ? () => video.captureStream() : video.mozCaptureStream ? () => video.mozCaptureStream() : null;
    if (!capture) throw new Error('Этот браузер не умеет перекодировать видео. Откройте сайт в Chrome, Edge или Firefox.');
    actx = new (window.AudioContext || window.webkitAudioContext)();
    const dest = actx.createMediaStreamDestination();
    actx.createMediaElementSource(video).connect(dest);
    const cap = capture();

    await video.play();
    video.pause();
    const from = trim ? trim.start : 0;
    video.currentTime = from;
    await new Promise((r) => { video.onseeked = r; });

    const stream = new MediaStream([...cap.getVideoTracks(), ...dest.stream.getAudioTracks()]);
    rec = new MediaRecorder(stream, { mimeType: mime, videoBitsPerSecond: 4_000_000 });
    const chunks = [];
    rec.ondataavailable = (e) => e.data.size && chunks.push(e.data);
    // видео испорчено посреди записи — без этого ожидание не кончилось бы никогда
    const done = new Promise((r, rej) => { rec.onstop = r; video.onerror = () => rej(new Error('Видео повреждено: браузер не смог дочитать его до конца.')); });

    const stop = () => { video.pause(); if (rec.state !== 'inactive') rec.stop(); };
    video.ontimeupdate = () => {
      const end = trim && trim.end ? trim.end : video.duration;
      if (isFinite(end)) onProgress((video.currentTime - from) / Math.max(0.1, end - from));
      if (trim && trim.end && video.currentTime >= trim.end) stop();
    };
    video.onended = stop;
    rec.start(1000);
    await video.play();
    await done;
    return new Blob(chunks, { type: MIME[target] });
  } finally {
    video.pause();
    if (rec && rec.state !== 'inactive') try { rec.stop(); } catch { /* уже остановлен */ }
    URL.revokeObjectURL(url);
    if (actx) actx.close();
  }
}

/** Открыть видео для покадрового чтения; узнаёт длительность даже у WEBM без неё */
async function openVideo(file) {
  const url = URL.createObjectURL(file);
  const video = document.createElement('video');
  video.muted = true;
  video.playsInline = true;
  video.preload = 'auto';
  video.src = url;
  await new Promise((res, rej) => {
    video.onloadeddata = res;
    video.onerror = () => rej(new Error('Браузер не может открыть это видео (кодек не поддерживается).'));
  });
  // у WEBM, записанных браузером, длительность неизвестна (Infinity) — узнаём её перемоткой в самый конец
  if (!isFinite(video.duration)) {
    video.currentTime = 1e7;
    await new Promise((r) => { video.onseeked = r; setTimeout(r, 3000); });
    video.currentTime = 0;
    await new Promise((r) => { video.onseeked = r; setTimeout(r, 3000); });
  }
  const dur = isFinite(video.duration) && video.duration > 0 ? video.duration : 0;
  // перемотка: если кадр так и не нашёлся (испорченный файл) — ошибка через 15 с вместо вечного ожидания
  const seek = (t) => new Promise((r, rej) => {
    const to = setTimeout(() => rej(new Error('Видео повреждено: не удалось перейти к нужному месту.')), 15000);
    video.onseeked = () => { clearTimeout(to); r(); };
    video.currentTime = dur ? Math.min(t, Math.max(0, dur - 0.01)) : t; // длительность неизвестна — не ограничиваем
  });
  return { video, dur, seek, close: () => URL.revokeObjectURL(url) };
}

/** Видео → анимированный GIF: 10 кадров/с, ширина до 480 px, не длиннее 30 секунд */
async function videoToGif(file, onProgress, onStatus, trim) {
  const v = await openVideo(file);
  try {
    const MAX_SEC = 30, FPS = 10;
    const from = trim ? trim.start : 0;
    const to = Math.min(trim && trim.end ? trim.end : (v.dur || MAX_SEC), from + MAX_SEC);
    const k = Math.min(1, 480 / (v.video.videoWidth || 480));
    const w = Math.max(2, Math.round((v.video.videoWidth || 480) * k)), h = Math.max(2, Math.round((v.video.videoHeight || 270) * k));
    const c = document.createElement('canvas');
    c.width = w; c.height = h;
    const ctx = c.getContext('2d', { willReadFrequently: true });
    const frames = [];
    const total = Math.max(1, Math.floor((to - from) * FPS));
    for (let f = 0; f < total; f++) {
      await v.seek(from + f / FPS);
      ctx.drawImage(v.video, 0, 0, w, h);
      frames.push(ctx.getImageData(0, 0, w, h));
      onStatus(`Кадр ${f + 1} из ${total}…`);
      onProgress((f + 1) / total * 0.85);
    }
    onStatus('Сборка GIF…');
    const blob = await encodeGIF(frames, w, h, 100 / FPS);
    const cut = (trim && trim.end ? trim.end : v.dur) - from > MAX_SEC;
    return { blob, ext: 'gif', note: cut ? `${MAX_SEC} с (GIF длиннее не бывает разумного размера)` : '' };
  } finally { v.close(); }
}

/** Видео → кадры JPG в ZIP: по кадру в секунду (для коротких — чаще), не больше 300 кадров */
async function videoFrames(file, onProgress, onStatus, opts, png = false) {
  const v = await openVideo(file);
  try {
    const trim = opts.trim;
    const from = trim ? trim.start : 0;
    const to = trim && trim.end ? trim.end : v.dur;
    if (!(to > from)) throw new Error('Не удалось определить длительность видео.');
    const step = to - from <= 10 ? 0.5 : 1;
    const total = Math.min(300, Math.floor((to - from) / step) + 1);
    const c = document.createElement('canvas');
    c.width = v.video.videoWidth; c.height = v.video.videoHeight;
    const ctx = c.getContext('2d');
    await loadLib('jszip');
    const zip = new JSZip();
    const base = baseOf(file.name);
    for (let f = 0; f < total; f++) {
      const t = from + f * step;
      await v.seek(t);
      ctx.drawImage(v.video, 0, 0, c.width, c.height);
      const mm = String(Math.floor(t / 60)).padStart(2, '0'), ss = (t % 60).toFixed(1).padStart(4, '0').replace('.', ',');
      zip.file(`${base}_${mm}-${ss}.${png ? 'png' : 'jpg'}`, png ? await canvasToBlob(c, 'image/png') : await canvasToBlob(c, 'image/jpeg', opts.quality || 0.9));
      onStatus(`Кадр ${f + 1} из ${total}…`);
      onProgress((f + 1) / total * 0.9);
    }
    return { blob: await zip.generateAsync({ type: 'blob' }), ext: 'zip', note: `${total} кадров` };
  } finally { v.close(); }
}

/** Вырезать фрагмент звука [start, end) секунд */
function sliceAudio(buf, start, end) {
  const a = Math.max(0, Math.floor(start * buf.sampleRate));
  const b = Math.min(buf.length, end ? Math.floor(end * buf.sampleRate) : buf.length);
  if (b <= a) throw new Error('Неверный отрезок: конец раньше начала.');
  // настоящий AudioBuffer: его требует модуль видео (звук → MP4)
  const out = new AudioBuffer({ length: b - a, numberOfChannels: buf.numberOfChannels, sampleRate: buf.sampleRate });
  for (let c = 0; c < buf.numberOfChannels; c++) out.copyToChannel(buf.getChannelData(c).subarray(a, b), c);
  return out;
}

let mbPromise = null;
const mediabunny = () => (mbPromise ||= import(vendorUrl('npm/mediabunny@1.66.8/dist/bundles/mediabunny.min.mjs'))
  .catch((e) => { mbPromise = null; throw new Error('Не удалось загрузить модуль видео. Обновите страницу.', { cause: e }); }));

/** Видео и звук через Mediabunny: где можно — без перекодирования (MKV → MP4 за секунды), иначе на видеокарте */
async function mediaConvert(file, target, trim, onProgress, onStatus) {
  const M = await mediabunny();
  const Format = { mp4: M.Mp4OutputFormat, m4a: M.Mp4OutputFormat, m4r: M.Mp4OutputFormat, aac: M.AdtsOutputFormat, mov: M.MovOutputFormat,
    webm: M.WebMOutputFormat, mkv: M.MkvOutputFormat, ogg: M.OggOutputFormat, opus: M.OggOutputFormat, flac: M.FlacOutputFormat }[target];
  const audioOnly = AUDIO_OUT.includes(target);
  const input = new M.Input({ source: new M.BlobSource(file), formats: M.ALL_FORMATS });
  let cut = '';
  try {
    // рингтон iPhone — не длиннее 40 секунд
    if (target === 'm4r' && (!trim || (trim.end || Infinity) - (trim.start || 0) > 40)) {
      const from = (trim && trim.start) || 0, len = await input.computeDuration();
      if (len - from > 40) { trim = { start: from, end: from + 40 }; cut = 'ℹ рингтон iPhone — первые 40 секунд (другой отрезок — через «Обрезать»)'; }
    }
    const output = new M.Output({ format: new Format(), target: new M.BufferTarget() });
    // MP4 и MOV — с H.264 и AAC: их играют все плееры, телевизоры и телефоны (VP9/Opus внутри MP4 — не все)
    const classic = ['mp4', 'mov'].includes(target);
    const avc = classic && await M.canEncodeVideo('avc').catch(() => false);
    const aac = classic && await M.canEncodeAudio('aac').catch(() => false);
    const conv = await M.Conversion.init({
      input, output,
      ...(audioOnly ? { video: { discard: true }, audio: { codec: { m4a: 'aac', m4r: 'aac', aac: 'aac', ogg: 'opus', opus: 'opus', flac: 'flac' }[target] } }
        : { ...(avc ? { video: { codec: 'avc' } } : {}), ...(aac ? { audio: { codec: 'aac' } } : {}) }),
      ...(trim ? { trim: { start: trim.start || 0, ...(trim.end ? { end: trim.end } : {}) } } : {}),
    });
    const lost = conv.discardedTracks.map((d) => d.track.type);
    if (!conv.isValid || (!audioOnly && lost.includes('video')) || (audioOnly && !conv.utilizedTracks.some((t) => t.type === 'audio'))) {
      throw new Error(audioOnly ? 'В файле нет звука, который этот браузер может прочитать.' : 'Этот браузер не может перекодировать видео из этого файла.');
    }
    onStatus(lost.length ? 'Конвертация (часть дорожек не поддерживается)…' : 'Конвертация…');
    conv.onProgress = (p) => onProgress(p);
    await conv.execute();
    const blob = new Blob([output.target.buffer], { type: MIME[target] });
    if (lost.includes('audio')) return { blob, ext: target, warn: '⚠ звук этого формата браузер не смог перенести' };
    return cut ? { blob, ext: target, warn: cut } : blob;
  } finally {
    try { input.dispose(); } catch { /* уже закрыт */ }
  }
}

/** Видеодорожка для MP4/WEBM с чётными сторонами (H.264 иначе не кодирует) */
async function videoWriter(M, target, w, h) {
  const out = new M.Output({ format: target === 'webm' ? new M.WebMOutputFormat() : new M.Mp4OutputFormat({ fastStart: 'in-memory' }), target: new M.BufferTarget() });
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(2, w + (w % 2)); canvas.height = Math.max(2, h + (h % 2));
  const codec = target === 'webm' ? 'vp9' : 'avc';
  if (!(await M.canEncodeVideo(codec, { width: canvas.width, height: canvas.height }))) throw new Error(`Этот браузер не умеет записывать видео ${target.toUpperCase()}.`);
  const video = new M.CanvasSource(canvas, { codec, bitrate: M.QUALITY_HIGH });
  out.addVideoTrack(video);
  return { out, canvas, video };
}

/** Анимированный GIF → анимированный WEBP: кадры кодирует браузер, файл собираем сами (RIFF: VP8X, ANIM, ANMF). null — не получится */
async function gifToAnimatedWebp(file, opts, onProgress) {
  await loadLib('omggif');
  const gif = new GifReader(new Uint8Array(await file.arrayBuffer()));
  const w = gif.width, h = gif.height, n = gif.numFrames();
  if (n < 2 || w > 16383 || h > 16383) return null;
  const probe = document.createElement('canvas'); probe.width = probe.height = 1;
  if (!probe.toDataURL('image/webp').startsWith('data:image/webp')) return null; // Safari не умеет WEBP
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  const g = c.getContext('2d');
  const pix = new Uint8ClampedArray(w * h * 4), img = new ImageData(pix, w, h);
  const q = Math.min(1, opts.quality || 0.9);
  const frames = [];
  let prev = null, saved = null;
  for (let i = 0; i < n; i++) {
    const f = gif.frameInfo(i);
    if (prev && prev.disposal === 2) for (let y = prev.y; y < prev.y + prev.height; y++) pix.fill(0, (y * w + prev.x) * 4, (y * w + prev.x + prev.width) * 4);
    if (prev && prev.disposal === 3 && saved) pix.set(saved);
    saved = f.disposal === 3 ? pix.slice() : null;
    gif.decodeAndBlitFrameRGBA(i, pix);
    g.putImageData(img, 0, 0);
    const webp = new Uint8Array(await (await canvasToBlob(c, 'image/webp', q)).arrayBuffer());
    // из одиночного WEBP берём только картинку (ALPH, VP8 / VP8L): VP8X и цветовой профиль ICCP внутри кадра запрещены
    const parts = [];
    for (let o = 12; o + 8 <= webp.length;) {
      const id = String.fromCharCode(...webp.subarray(o, o + 4)), size = webp[o + 4] | (webp[o + 5] << 8) | (webp[o + 6] << 16) | (webp[o + 7] << 24);
      if (['ALPH', 'VP8 ', 'VP8L'].includes(id)) parts.push(webp.subarray(o, o + 8 + size + (size & 1)));
      o += 8 + size + (size & 1);
    }
    frames.push({ parts, ms: (f.delay > 1 ? f.delay : 10) * 10 });
    prev = f;
    onProgress((i + 1) / n * 0.95);
  }
  const u24 = (a, o, x) => { a[o] = x & 255; a[o + 1] = (x >> 8) & 255; a[o + 2] = (x >> 16) & 255; };
  const chunk = (id, body) => { const len = body.length, a = new Uint8Array(8 + len + (len & 1)); for (let k = 0; k < 4; k++) a[k] = id.charCodeAt(k); new DataView(a.buffer).setUint32(4, len, true); a.set(body, 8); return a; };
  const vp8x = new Uint8Array(10); vp8x[0] = 0x12; u24(vp8x, 4, w - 1); u24(vp8x, 7, h - 1); // анимация + прозрачность
  const anim = new Uint8Array(6); // фон прозрачный, повторять бесконечно
  const list = [chunk('VP8X', vp8x), chunk('ANIM', anim)];
  for (const fr of frames) {
    const size = fr.parts.reduce((s, p) => s + p.length, 0), body = new Uint8Array(16 + size);
    u24(body, 6, w - 1); u24(body, 9, h - 1); u24(body, 12, Math.min(0xFFFFFF, fr.ms)); body[15] = 2; // кадр целиком, без наложения
    let o = 16; for (const p of fr.parts) { body.set(p, o); o += p.length; }
    list.push(chunk('ANMF', body));
  }
  const total = 4 + list.reduce((s, p) => s + p.length, 0), out = new Uint8Array(8 + total);
  out.set([82, 73, 70, 70]); new DataView(out.buffer).setUint32(4, total, true); out.set([87, 69, 66, 80], 8);
  let o = 12; for (const p of list) { out.set(p, o); o += p.length; }
  return { blob: new Blob([out], { type: MIME.webp }), ext: 'webp', note: `анимация: ${n} кадров` };
}

/** Анимированный GIF → MP4/WEBM: кадры с их паузами, прозрачное — на белом */
async function gifToVideo(file, target, onProgress) {
  await loadLib('omggif');
  const M = await mediabunny();
  const gif = new GifReader(new Uint8Array(await file.arrayBuffer()));
  const w = gif.width, h = gif.height, n = gif.numFrames();
  if (w * h * n > 4e9) throw new Error('GIF слишком большой для видео.');
  const { out, canvas, video } = await videoWriter(M, target, w, h);
  const g = canvas.getContext('2d');
  const pix = new Uint8ClampedArray(w * h * 4), frame = new ImageData(pix, w, h);
  const tmp = document.createElement('canvas'); tmp.width = w; tmp.height = h;
  const tg = tmp.getContext('2d');
  await out.start();
  let t = 0, saved = null, prev = null;
  try {
  for (let i = 0; i < n; i++) {
    const f = gif.frameInfo(i);
    if (prev && prev.disposal === 2) for (let y = prev.y; y < prev.y + prev.height; y++) pix.fill(0, (y * w + prev.x) * 4, (y * w + prev.x + prev.width) * 4);
    if (prev && prev.disposal === 3 && saved) pix.set(saved);
    saved = f.disposal === 3 ? pix.slice() : null;
    gif.decodeAndBlitFrameRGBA(i, pix);
    tg.putImageData(frame, 0, 0);
    g.fillStyle = '#fff'; g.fillRect(0, 0, canvas.width, canvas.height); g.drawImage(tmp, 0, 0);
    const d = (f.delay > 1 ? f.delay : 10) / 100; // браузеры показывают паузу 0–1 сотых как 0,1 с
    await video.add(t, d);
    t += d; prev = f;
    onProgress((i + 1) / n);
  }
  video.close();
  await out.finalize();
  } catch (e) { await out.cancel().catch(() => {}); throw e; } // освобождаем кодировщик
  return new Blob([out.target.buffer], { type: MIME[target] });
}

/** Звук → MP4 с неподвижной картинкой (название файла): так музыку и подкасты загружают на YouTube */
async function audioToVideo(file, trim, onProgress, onStatus) {
  const M = await mediabunny();
  let buf = await decodeAudio(file);
  if (trim) buf = sliceAudio(buf, trim.start, trim.end);
  if (!(await M.canEncodeAudio('aac'))) throw new Error('Этот браузер не умеет записывать звук AAC для MP4.');
  const { out, canvas, video } = await videoWriter(M, 'mp4', 1280, 720);
  const audio = new M.AudioBufferSource({ codec: 'aac', bitrate: 192000 });
  out.addAudioTrack(audio);
  const g = canvas.getContext('2d');
  const grad = g.createLinearGradient(0, 0, 1280, 720);
  grad.addColorStop(0, '#1d2b24'); grad.addColorStop(1, '#3d5c4b');
  g.fillStyle = grad; g.fillRect(0, 0, 1280, 720);
  g.fillStyle = '#fff'; g.textAlign = 'center'; g.textBaseline = 'middle';
  let size = 64; const title = baseOf(file.name);
  do { g.font = `600 ${size}px system-ui, sans-serif`; size -= 4; } while (g.measureText(title).width > 1120 && size > 24);
  g.fillText(title, 640, 360, 1160);
  onStatus('Сборка видео…');
  await out.start();
  try {
  await audio.add(buf);
  audio.close();
  // картинка не меняется: кадр раз в 2 секунды — файл почти не больше самого звука
  for (let t = 0; t < buf.duration; t += 2) { await video.add(t, Math.min(2, buf.duration - t)); onProgress(Math.min(1, t / buf.duration)); }
  video.close();
  await out.finalize();
  } catch (e) { await out.cancel().catch(() => {}); throw e; }
  return new Blob([out.target.buffer], { type: MIME.mp4 });
}

async function convertMedia(file, ext, target, opts, onProgress, onStatus = () => {}) {
  const trim = opts.trim || null;
  if (AUDIO_OUT.includes(target)) return mediaConvert(file, target, trim, onProgress, onStatus);
  if (target === 'mp4' && !VIDEO_EXT.includes(ext)) return audioToVideo(file, trim, onProgress, onStatus);
  if (['mp4', 'webm', 'mkv', 'mov'].includes(target)) {
    if (FAST_MEDIA) {
      try { return await mediaConvert(file, target, trim, onProgress, onStatus); } catch (e) {
        if (!['mp4', 'webm'].includes(target) || !recordable(target === 'mp4' ? MP4_TYPES : WEBM_TYPES)) throw e;
        console.warn('Быстрая перекодировка не удалась — записываю в реальном времени:', e);
        onStatus('Запись видео в реальном времени — не закрывайте вкладку…');
      }
    }
    return recordVideo(file, target, onProgress, trim);
  }
  if (target === 'gif') return videoToGif(file, onProgress, onStatus, trim);
  if (target === 'frames' || target === 'framespng') return videoFrames(file, onProgress, onStatus, opts, target === 'framespng');
  if (target === 'mp3') {
    // по кускам: длинное видео или подкаст не раскладывается целиком в память (на телефоне вкладка падала)
    const b = await mp3Stream(file, opts.bitrate, trim, onProgress, onStatus).catch((e) => { console.warn('MP3 по кускам не вышел, делаю целиком:', e); return null; });
    if (b) return b;
  }
  let buf = await decodeAudio(file);
  const kbps = mp3Kbps(opts.bitrate, file, buf.duration);
  if (trim) buf = sliceAudio(buf, trim.start, trim.end);
  onProgress(0.1);
  if (target === 'wav') return encodeWAV(buf);
  if (target === 'aiff') return encodeAIFF(buf);
  return encodeMP3(buf, kbps, (p) => onProgress(0.1 + p * 0.9));
}

/* ================== КОМПАС-3D / DWG / DXF (через сервер) ================== */

const SERVER_ERRORS = {
  KOMPAS_ERROR: 'КОМПАС-3D выдал ошибку при конвертации. Повторите; если не помогло — откройте файл в КОМПАС и пересохраните.',
  TOO_LARGE: 'Файл слишком большой (больше 2 ГБ).',
  KOMPAS_NOT_INSTALLED: 'На этом компьютере не установлен КОМПАС-3D — без него файлы КОМПАС конвертировать нельзя.',
  KOMPAS_START_TIMEOUT: 'КОМПАС-3D не запустился за 3 минуты. Попробуйте ещё раз.',
  IMPORT_FAILED: 'КОМПАС не смог прочитать этот DWG/DXF.',
  OPEN_FAILED: 'КОМПАС не смог открыть файл (повреждён или из более новой версии КОМПАС).',
  EXPORT_FAILED: 'КОМПАС не смог сохранить файл в выбранный формат.',
  UNSUPPORTED: 'Для этого типа документа КОМПАС такое преобразование не поддерживает.',
  ARCHIVE_FAILED: 'Не удалось распаковать архив (повреждён или формат не поддерживается).',
  ARCHIVE_NO_SPACE: 'На диске компьютера мало свободного места для распаковки архива.',
  ARCHIVE_TOO_BIG: 'Архив слишком большой: распакуйте его на компьютере и добавьте нужные файлы. Если сам архив маленький, это может быть ловушка.',
  ARCHIVE_ENCRYPTED: 'Архив защищён паролем — распаковать нельзя.',
  ADMIN_ONLY: 'Сервер не принял запрос. Обновите страницу (F5) и повторите.',
  BAD_PARAMS: 'Неверный запрос к серверу.',
  OFFICE_NOT_INSTALLED: 'На компьютере не найден Microsoft Office.',
  OFFICE_EXTERNAL: 'Документ ссылается на файлы на чужих компьютерах — ради безопасности через Office его не открываю.',
  OFFICE_BLOCKED: 'Word/PowerPoint показал вопрос на экране компьютера и ждёт ответа. Ответьте на него (лучше отметить «Не показывать это сообщение») и повторите.',
  OFFICE_FAILED: 'Office не смог открыть или сохранить файл (повреждён или защищён паролем?).',
};

function serverError(text) {
  const code = (text || '').split(':')[0].trim();
  return SERVER_ERRORS[code] || (text ? 'Ошибка: ' + text : 'Неизвестная ошибка сервера.');
}

/* ---- Автоподключение: страница, открытая как файл, ищет сервер и переходит на него ---- */

const SERVER_URLS = ['http://bullconvert.localhost/', 'http://bullconvert.localhost:8765/'];

async function serverAlive(base) {
  // no-cors: ответ не прочитать, но если сервер не запущен — запрос упадёт с ошибкой
  const ctrl = new AbortController();
  const t = setTimeout(() => ctrl.abort(), 1500);
  try { await fetch(base + 'api/status?' + Date.now(), { mode: 'no-cors', cache: 'no-store', signal: ctrl.signal }); return true; }
  catch { return false; }
  finally { clearTimeout(t); }
}

async function findServer() {
  for (const u of SERVER_URLS) if (await serverAlive(u)) return u;
  return null;
}

async function autoConnect() {
  if (location.protocol !== 'file:') return;
  const banner = document.createElement('div');
  banner.className = 'banner';
  banner.innerHTML = '<div class="banner-text">Подключение к BullConvert…</div>';
  document.querySelector('.top').after(banner);
  const text = banner.querySelector('.banner-text');

  let url = await findServer();
  if (url) { location.replace(url); return; }

  text.innerHTML = '<b>Сервер BullConvert не запущен.</b> Фото, документы и таблицы работают и так, а для некоторых форматов он нужен.';
  const btn = document.createElement('button');
  btn.className = 'btn primary';
  btn.textContent = 'Запустить BullConvert';
  banner.appendChild(btn);
  btn.onclick = async () => {
    btn.disabled = true;
    text.textContent = 'Запускаю… Если браузер спросит «Открыть BullConvert?» — нажмите «Открыть».';
    location.href = 'bullconvert://start'; // обработчик ставит «Установить ярлык и автозапуск.bat»
    for (let i = 0; i < 40; i++) {
      await new Promise((r) => setTimeout(r, 1000));
      url = await findServer();
      if (url) { location.replace(url); return; }
    }
    btn.disabled = false;
    text.innerHTML = 'Не получилось запустить автоматически. Откройте ярлык <b>BullConvert</b> на рабочем столе (или start.bat в папке конвертера).';
  };
}

async function serverPost(path, file) {
  if (location.protocol === 'file:') throw new Error('Нужен сервер BullConvert: нажмите «Запустить BullConvert» вверху страницы или откройте ярлык BullConvert на рабочем столе.');
  let r;
  try { r = await fetch(path, { method: 'POST', body: file, headers: { 'Content-Type': 'application/octet-stream', 'X-BC-Admin': '1' } }); }
  catch { throw new Error('Нет связи с сервером BullConvert. Откройте ярлык BullConvert на рабочем столе и повторите.'); }
  if (r.status === 404 || r.status === 405) {
    throw new Error('Этот формат здесь не поддерживается.');
  }
  if (!r.ok) throw new Error(serverError(await r.text()));
  return { data: await r.arrayBuffer(), headers: r.headers };
}

/**
 * Сборки (A3D) и чертежи ссылаются на файлы деталей. Поэтому вместе с основным файлом
 * отправляем все CAD-файлы из той же папки/архива — КОМПАС найдёт их рядом.
 */
// Что Office (Word/PowerPoint) на компьютере владельца делает точнее браузера
const OFFICE_EXACT = { doc: ['pdf', 'docx', 'rtf', 'odt', 'txt'], ppt: ['pdf', 'pptx', 'jpg'], pptx: ['pdf', 'jpg'], docx: ['pdf'], rtf: ['pdf'], odt: ['pdf'] };
// Что умеет браузер сам — запасной путь, если Office занят, задал вопрос или не установлен
const BROWSER_OK = { doc: ['pdf', 'docx', 'txt', 'rtf', 'odt'], ppt: ['pdf'], pptx: ['pdf', 'jpg'], docx: ['pdf'], rtf: ['pdf'], odt: ['pdf'] };
// Word/PowerPoint ждёт ответа на вопрос на экране — 10 минут не обращаемся к этой программе,
// чтобы не ждать каждый раз (запоминается и после перезагрузки страницы)
const officeApp = (c) => (['ppt', 'pptx'].includes(c) ? 'powerpoint' : 'word');
// Основной путь у всех — встроенный конвертер (Word не нужен). Office на компьютере владельца — только для
// старых DOC/PPT (их браузер переводит проще) или по галочке «Точно как в Word» в настройках.
const exactOffice = () => { try { return localStorage.getItem('bcExactOffice') === '1'; } catch { return false; } };
const usesOffice = (c, target) => pcFeatures && officeAvailable && (OFFICE_EXACT[c] || []).includes(target)
  && (['doc', 'ppt'].includes(c) || exactOffice());
const officeBlocked = (app) => { try { return Date.now() < +(localStorage.getItem('bcOfficeBlocked_' + app) || 0); } catch { return false; } };
const setOfficeBlocked = (app) => { try { localStorage.setItem('bcOfficeBlocked_' + app, String(Date.now() + 10 * 60 * 1000)); } catch { /* приватный режим */ } };

/** Документы: старые DOC/PPT и слайды PPTX — сначала через Office (если есть), иначе или при сбое — в браузере */
async function convertDocument(item, opts, onProgress, onStatus) {
  const { file, ext, target } = item;
  if (ext === 'cbz') return comicToPdf(file, onProgress);
  const c = canon(ext);
  const browser = () => (c === 'pptx' && ['pdf', 'jpg', 'png'].includes(target) && !item.editedHtml
    ? slidesConvert(file, target, opts, onProgress, onStatus)
    : convertDoc(file, ext, target, opts, onProgress, onStatus, item.editedHtml));
  const app = officeApp(c);
  const canBrowser = (BROWSER_OK[c] || []).includes(target);
  const viaOffice = usesOffice(c, target) && !item.editedHtml && !(canBrowser && officeBlocked(app));
  if (!viaOffice) return browser();
  try {
    // Word обычно отвечает за 1–2 секунды; если он завис, а браузер умеет сам, — не ждём дольше 20 секунд
    const office = convertOffice(item, onStatus);
    if (!canBrowser) return await office;
    office.catch(() => {});
    return await Promise.race([office, new Promise((_, rej) => setTimeout(() => rej(new Error('OFFICE_SLOW')), 20000))]);
  } catch (e) {
    if (e && e.message === SERVER_ERRORS.OFFICE_BLOCKED) setOfficeBlocked(app);
    if (!canBrowser) throw e;
    console.warn('Office не справился — конвертирую в браузере:', e);
    onStatus('Office не ответил — конвертирую в браузере…');
    if (item.el) setProgress(item, null);
    const r = await browser();
    // DOCX браузер верстает почти как Word; у старых форматов оформление проще
    const warn = c === 'docx' ? 'ℹ Word не ответил — PDF собран в BullConvert' : '⚠ без Office: оформление упрощённое';
    return r instanceof Blob ? { blob: r, ext: target, warn } : { ...r, warn: r.warn ? `${r.warn}; ${warn}` : warn };
  }
}

/** DOC, PPT и точная PPTX → PDF через установленный на компьютере владельца Microsoft Office */
async function convertOffice(item, onStatus) {
  const { file, ext, target } = item;
  onStatus(`Конвертация через Microsoft ${['ppt', 'pptx'].includes(canon(ext)) ? 'PowerPoint' : 'Word'}…`);
  const { data } = await serverPost(`/api/office?from=${encodeURIComponent(ext)}&to=${encodeURIComponent(target)}`, file);
  if (target === 'jpg') return { blob: new Blob([data], { type: MIME.zip }), ext: 'zip', note: 'слайды в ZIP' };
  const types = { rtf: 'application/rtf', odt: 'application/vnd.oasis.opendocument.text', pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' };
  return new Blob([data], { type: MIME[target] || types[target] || 'application/octet-stream' });
}

/** Чертёж: DXF — в браузере (везде) или через КОМПАС (на компьютере владельца, с запасным путём) */
const cadFailed = new Set(); // DXF, которые КОМПАС не открыл (до перезагрузки страницы)
async function convertDrawing(item, opts, onStatus) {
  const { file, ext, target } = item;
  const inBrowser = ext === 'dxf' && typeof dxfConvert === 'function' && ['pdf', 'svg', 'png', 'jpg'].includes(target);
  // КОМПАС уже не смог открыть этот файл — сразу рисуем в браузере (не ждём его повторно)
  const key = `${file.name}|${file.size}|${file.lastModified}`;
  if (inBrowser && (!pcFeatures || target === 'svg' || TEST_MODE || cadFailed.has(key))) return dxfConvert(file, target, opts, onStatus);
  // KDW, SPW, FRW, CDW → Word и др.: КОМПАС сохраняет PDF, остальное делается из него в браузере
  const direct = CAD_2D.includes(ext) ? ['pdf', 'dwg', 'dxf', 'png', 'jpg'] : ['pdf'];
  if ([...CAD_2D, ...CAD_SPEC].includes(ext) && !direct.includes(target)) {
    const r = await convertCad(item, onStatus, 'pdf');
    const pdf = new File([r instanceof Blob ? r : r.blob], `${item.outBase || 'drawing'}.pdf`, { type: MIME.pdf });
    const onProgress = item.el ? (p) => setProgress(item, p) : () => {};
    const res = CAD_2D.includes(ext)
      ? await drawingPdfToDoc(pdf, target, onProgress, onStatus) // чертёж: листы картинками, чтобы сохранить графику
      : await convertDoc(pdf, 'pdf', target, opts, onProgress, onStatus); // текст и спецификация: редактируемый текст и таблицы
    const warn = r instanceof Blob ? '' : r.warn;
    return warn ? (res instanceof Blob ? { blob: res, ext: target, warn } : { ...res, warn }) : res;
  }
  try { return await convertCad(item, onStatus); }
  catch (e) {
    if (!inBrowser) throw e;
    cadFailed.add(key);
    console.warn('КОМПАС не справился, рисую DXF в браузере:', e);
    const blob = await dxfConvert(file, target, opts, onStatus);
    return { blob, ext: target, warn: '⚠ без КОМПАС: нарисовано в браузере' };
  }
}

/** PDF чертежа → DOCX/ODT/RTF/HTML: каждый лист — картинкой во всю ширину страницы */
async function drawingPdfToDoc(pdf, target, onProgress, onStatus) {
  const parts = [];
  for await (const pg of pdfPages(pdf, 2600)) {
    onStatus(`Лист ${pg.index} из ${pg.total}…`);
    const c = await pg.canvas();
    const w = 640, h = Math.round(c.height * w / c.width);
    parts.push(`<p style="text-align:center"><img src="${c.toDataURL('image/png')}" width="${w}" height="${h}"></p>`);
    c.width = c.height = 0;
    if (pg.release) pg.release();
    onProgress(pg.index / pg.total * 0.9);
  }
  if (!parts.length) throw new Error('В чертеже нет листов.');
  const html = parts.join('\n<hr>\n');
  onStatus('Сохранение…');
  switch (target) {
    case 'docx': return htmlToDocx(html);
    case 'odt': return htmlToOdt(html);
    case 'rtf': return htmlToRtf(html);
    case 'html': return new Blob([htmlPage(pdf.name.replace(/\.pdf$/i, ''), html)], { type: MIME.html });
  }
  throw new Error('Неизвестный целевой формат.');
}

async function convertCad(item, onStatus, targetOverride) {
  const { file, ext } = item;
  const target = targetOverride || item.target;
  // детали часто лежат в подпапках (STANDART PARTS\, OTHER\…) или уровнем выше —
  // берём все CAD-файлы из той же корневой папки/архива, сохраняя относительные пути
  const rootOf = (p) => (p || '').split('/')[0];
  const root = rootOf(item.path);
  const rel = (i) => {
    const parts = (i.path || '').split('/').slice(1);
    parts.push(`${i.outBase}.${i.ext}`);
    return parts.join('/');
  };
  const mainName = rel(item);
  const companions = items.filter((i) => i !== item && i.cat === 'cad' && rootOf(i.path) === root && [...CAD_2D, ...CAD_3D].includes(i.ext));
  let body = file;
  let query = `from=${encodeURIComponent(ext)}&to=${encodeURIComponent(target)}`;
  if (companions.length && (CAD_3D.includes(ext) || CAD_2D.includes(ext))) {
    onStatus(`Подготовка: файл + ${companions.length} связанных…`);
    await loadLib('jszip');
    const zip = new JSZip();
    for (const c of companions) zip.file(rel(c), c.file);
    zip.file(mainName, file);
    body = await zip.generateAsync({ type: 'blob', compression: 'STORE' });
    query += `&bundle=1&main=${encodeURIComponent(mainName)}`;
  }
  onStatus('Конвертация через КОМПАС-3D… (первый запуск КОМПАС занимает до минуты)');
  const { data, headers } = await serverPost(`/api/cad?${query}`, body);
  const missing = parseInt(headers.get('X-BC-Missing') || '0', 10);
  const blob = new Blob([data], { type: MIME[target] || 'application/octet-stream' });
  if (missing > 0) {
    return { blob, ext: target, warn: `⚠ не найдено деталей сборки: ${missing}. Добавьте папку или архив со сборкой целиком` };
  }
  return blob;
}

/* ============================ АРХИВЫ ============================ */

/** Распаковка: ZIP — в браузере, остальное — встроенным tar Windows через сервер. Возвращает [{file, path}]. */
/** «1 файл», «3 файла», «5 файлов» */
const filesWord = (n) => `${n} ${n % 10 === 1 && n % 100 !== 11 ? 'файл' : n % 10 >= 2 && n % 10 <= 4 && (n % 100 < 12 || n % 100 > 14) ? 'файла' : 'файлов'}`;

/** Архив → другой вид архива: распаковка (с теми же защитами) и запись через libarchive */
async function repackArchive(file, ext, target, onStatus = () => {}) {
  if (!REPACK[target]) throw new Error('Такой вид архива не поддерживается.');
  const [format, compression, outExt] = REPACK[target];
  onStatus('Распаковка…');
  const entries = await extractArchive(file, canon(ext));
  if (!entries.length) throw new Error('Архив пуст.');
  onStatus('Упаковка…');
  const files = entries.map((e) => ({ file: e.file, pathname: e.path ? `${e.path}/${e.file.name}` : e.file.name }));
  const note = filesWord(entries.length);
  if (target === 'zip') {
    await loadLib('jszip');
    const z = new JSZip();
    for (const f of files) z.file(f.pathname, f.file, { date: new Date(f.file.lastModified || Date.now()) });
    return { blob: await z.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 }, mimeType: MIME.zip }), ext: 'zip', note };
  }
  if (!format) {
    const tar = makeTar(files);
    if (compression !== 'gzip') return { blob: tar, ext: 'tar', note };
    return { blob: await new Response(tar.stream().pipeThrough(new CompressionStream('gzip'))).blob(), ext: 'tar.gz', note };
  }
  // .tar.bz2 / .tar.xz: свой TAR (правильные имена), сжатие — libarchive в режиме «raw»
  const Archive = await libarchive();
  let out;
  try { out = await Archive.write({ files: [{ file: new File([makeTar(files)], 'a.tar'), pathname: 'a.tar' }], outputFileName: 'a.' + outExt, compression, format }); }
  catch (e) { throw new Error('Не удалось собрать архив (не хватило памяти?).', { cause: e }); }
  if (!out || !out.size) throw new Error('Не удалось собрать архив.');
  return { blob: new Blob([out], { type: MIME[target] || 'application/octet-stream' }), ext: outExt, note };
}

/** TAR (ustar; нелатинские и длинные имена — через заголовок PAX). Данные не копируются: собирается Blob из частей */
function makeTar(files) {
  const enc = new TextEncoder(), parts = [];
  const oct = (n, len) => n.toString(8).padStart(len - 1, '0') + '\0';
  const header = (name, size, type, mtime) => {
    const h = new Uint8Array(512);
    const put = (str, off, len) => h.set(enc.encode(str).subarray(0, len), off);
    put(name, 0, 100); put(oct(0o644, 8), 100, 8); put(oct(0, 8), 108, 8); put(oct(0, 8), 116, 8);
    put(oct(size, 12), 124, 12); put(oct(Math.floor(mtime / 1000), 12), 136, 12);
    h.fill(32, 148, 156); h[156] = type.charCodeAt(0); put('ustar\0', 257, 6); put('00', 263, 2);
    let sum = 0;
    for (const b of h) sum += b;
    put(sum.toString(8).padStart(6, '0') + '\0 ', 148, 8);
    return h;
  };
  const pad = (n) => (n % 512 ? new Uint8Array(512 - (n % 512)) : null);
  for (const { file, pathname } of files) {
    const mtime = file.lastModified || Date.now();
    const plain = /^[\x20-\x7e]*$/.test(pathname) && pathname.length <= 100;
    if (!plain) { // запись PAX (UTF-8 по стандарту — так русские имена читаются везде, в том числе в Windows): «длина path=имя\n», длина считается вместе с собой
      const rec = ` path=${pathname}\n`, L = enc.encode(rec).length;
      let n = L + String(L).length;
      if (String(n).length !== String(L).length) n++;
      const data = enc.encode(n + rec);
      parts.push(header('PaxHeader/' + String(parts.length), data.length, 'x', mtime), data);
      const p = pad(data.length); if (p) parts.push(p);
    }
    const short = plain ? pathname : pathname.split('/').pop().replace(/[^\x20-\x7e]/g, '_').slice(-100);
    parts.push(header(short, file.size, '0', mtime), file);
    const p = pad(file.size); if (p) parts.push(p);
  }
  parts.push(new Uint8Array(1024));
  return new Blob(parts, { type: 'application/x-tar' });
}

async function extractArchive(file, ext, budget = zipBudget(file.size, true)) {
  await loadLib('jszip');
  let zip;
  // имена в старых ZIP из Windows записаны в DOS-кодировке (CP866), в новых — в UTF-8
  const decodeFileName = (bytes) => {
    try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes); }
    catch { return new TextDecoder('ibm866').decode(bytes); }
  };
  // TAR, GZ, TGZ распаковываются прямо в браузере
  if (['tar', 'gz', 'tgz'].includes(ext)) return extractTarGz(file, ext, budget);
  if (LIBARCHIVE_EXT.includes(ext)) {
    try { return await extractLibarchive(file, budget); }
    catch (e) { if (!pcFeatures || /пароль|слишком|ловушка/i.test(e.message)) throw e; } // у владельца — запасной путь через сервер
  }
  const data = ext === 'zip' ? file : (await serverPost(`/api/extract?from=${encodeURIComponent(ext)}`, file)).data;
  zip = await JSZip.loadAsync(data, { decodeFileName, budget });
  const out = [];
  for (const entry of Object.values(zip.files)) {
    const entryName = entry.name.replace(/\\/g, '/');
    if (entry.dir || /(^|\/)(__MACOSX|\.DS_Store|Thumbs\.db)/.test(entryName)) continue;
    takeFile(budget);
    const blob = await entry.async('blob');
    const name = entryName.split('/').pop();
    out.push({ file: new File([blob], name, { lastModified: entry.date ? entry.date.getTime() : Date.now() }), path: dirOf(entryName) });
  }
  return out;
}

/* ============================== UI ============================== */

const items = [];
let uid = 0;
const $ = (id) => document.getElementById(id);
const list = $('list');

/** entries: File[] или [{file, path}] */
async function addFiles(entries, parentPath = '', depth = 0, budget = undefined) {
  for (const e of entries) {
    const file = e instanceof File ? e : e.file;
    let path = e instanceof File ? (e.webkitRelativePath ? dirOf(e.webkitRelativePath) : '') : (e.path || '');
    if (parentPath) path = path ? `${parentPath}/${path}` : parentPath;

    const item = { id: ++uid, file, path, depth, budget, status: 'idle', result: null };
    items.push(item);
    list.appendChild(buildRow(item));
    await identify(item);
    limitItem(item);
    rebuildTargets(item);
    refreshRow(item);
    if (item.cat === 'archive' && archiveOpen(item.ext)) unpack(item);
    prefetchFor(item);
  }
  updateToolbar();
}

/** Пока пользователь выбирает формат, заранее загружаем нужные модули — конвертация начнётся без ожидания */
const prefetched = new Set();
/**
 * Фоновая подготовка: когда страница открыта и браузер свободен, самые нужные библиотеки
 * (PDF, Word, Excel, создание PDF и шрифты) тихо скачиваются в кэш устройства по одной.
 * Первая конвертация потом не ждёт скачивания. Не выполняется в режиме экономии трафика и в мобильной сети.
 */
function warmLibraries() {
  if (TEST_MODE || !('caches' in window) || !navigator.serviceWorker || !navigator.serviceWorker.controller) return;
  const c = navigator.connection || {};
  if (c.saveData || /2g/.test(c.effectiveType || '') || c.type === 'cellular') return;
  const urls = ['pdfjs', 'pdfjsWorker', 'jszip', 'mammoth', 'xlsx', 'pdfmake', 'pdfmakeFonts', 'htmlToPdfmake', 'jspdf', 'pdflib', 'fontkit', 'turndown', 'marked']
    .map((k) => CDN[k]).filter(Boolean).concat(PDFJS_WASM);
  if (typeof DOCX_FONTS !== 'undefined' && typeof docxFontUrl === 'function') {
    for (const f of Object.keys(DOCX_FONTS)) for (const st of Object.keys(DOCX_FONT_STYLES)) urls.push(docxFontUrl(f, st));
  }
  (async () => {
    const libs = await caches.open('bc-vendor-1');
    for (const u of urls) {
      if (document.hidden) await new Promise((r) => document.addEventListener('visibilitychange', r, { once: true }));
      try {
        const abs = new URL(u, location.href).href;
        if (await libs.match(abs)) continue;
        await fetch(abs, { priority: 'low' }).then((r) => r.arrayBuffer()); // service worker кладёт в кэш
      } catch { return; } // нет сети — в следующий раз
    }
  })();
}
window.addEventListener('load', () => setTimeout(() => (window.requestIdleCallback || ((f) => f()))(warmLibraries), 3000));

let kompasWarmed = false;
const officeWarmed = new Set();
function prefetchFor(item) {
  if (!item || !item.cat || !item.target || item.cat === 'archive') return;
  const e = canon(item.ext), t = item.target, libs = [];
  // результат начинает готовиться сразу (в фоне)
  setTimeout(() => speculate(item), 0);
  // файл пойдёт через Word/PowerPoint — запускаем его заранее (держится открытым 10 минут)
  if (!TEST_MODE && usesOffice(e, t)) {
    const app = officeApp(e);
    if (!officeWarmed.has(app)) { officeWarmed.add(app); fetch(`/api/warm?app=${app}`, { method: 'POST', headers: { 'X-BC-Admin': '1' } }).catch(() => officeWarmed.delete(app)); }
  }
  // чертёж КОМПАС на компьютере владельца: КОМПАС запускается заранее (первый запуск — до минуты)
  if (item.cat === 'cad' && pcFeatures && !TEST_MODE && !kompasWarmed && e !== 'dxf') {
    kompasWarmed = true;
    fetch('/api/warm?app=kompas', { method: 'POST', headers: { 'X-BC-Admin': '1' } }).catch(() => { kompasWarmed = false; });
  }
  if (e === 'pdf' || (item.cat === 'doc' && ['png', 'jpg'].includes(t))) libs.push('pdfjs');
  if (['docx', 'odt', 'epub', 'pptx', 'xlsx', 'ods'].includes(e) || ['docx', 'gost', 'epub', 'xlsx'].includes(t)) libs.push('jszip');
  if (e === 'docx') libs.push('mammoth');
  if (item.cat === 'data' || t === 'xlsx' || ['xls', 'doc', 'ppt'].includes(e)) libs.push('xlsx');
  if (t === 'pdf' && ['doc', 'data', 'cad'].includes(item.cat)) libs.push('pdfmake', 'pdfmakeFonts', 'htmlToPdfmake');
  if (e === 'pptx' && t === 'pdf') libs.push('pdflib', 'fontkit');
  if (['heic'].includes(e)) libs.push('heic2any');
  if (e === 'djvu') libs.push('djvu');
  if (['tiff'].includes(e)) libs.push('utif');
  const todo = libs.filter((l) => !prefetched.has(l));
  if (!todo.length) return;
  todo.forEach((l) => prefetched.add(l));
  const run = () => todo.forEach((l) => (l === 'pdfjs' ? getPdfJs() : loadLib(l)).catch(() => prefetched.delete(l)));
  (window.requestIdleCallback || ((f) => setTimeout(f, 200)))(run);
  // шрифты Word для точного PDF — тоже заранее
  if (e === 'docx' && t === 'pdf' && typeof docxLoadFonts === 'function' && !prefetched.has('docxFonts')) {
    prefetched.add('docxFonts');
    setTimeout(() => Object.keys(DOCX_FONTS).forEach((f) => Object.keys(DOCX_FONT_STYLES).forEach((st) => fetch(docxFontUrl(f, st)).catch(() => {}))), 500);
  }
}

/** Определение формата: по расширению, а для .bak, файлов без расширения и неизвестных — по содержимому. */
async function identify(item) {
  const name = item.file.name;
  let ext = extOf(name);
  item.outBase = baseOf(name);
  item.detected = false;
  if (ext === 'bak') {
    const inner = extOf(baseOf(name)); // «Чертёж.cdw.bak»
    if (catOf(inner)) { ext = inner; item.outBase = baseOf(baseOf(name)); item.detected = true; }
  }
  if (!catOf(ext)) {
    const sniffed = await sniff(item.file).catch(() => null);
    if (sniffed && catOf(sniffed)) {
      if (extOf(name) === 'bak' && extOf(item.outBase) === sniffed) item.outBase = baseOf(item.outBase);
      ext = sniffed; item.detected = true;
    }
  }
  item.ext = ext;
  item.cat = catOf(ext);
  if (item.cat === 'archive') item.outBase = item.outBase.replace(/\.tar$/i, ''); // «x.tar.gz» → папка и архив «x»
  item.targets = item.cat ? targetsFor(item.cat, ext) : [];
  // формат, выбранный в прошлый раз для такого типа файла
  const remembered = rememberedTarget(ext);
  item.target = (remembered && item.targets.includes(remembered) ? remembered : item.targets[0]) || null;
}

/* ---- запоминание форматов и шаблон имени ---- */
function rememberedTarget(ext) {
  try { return (JSON.parse(localStorage.getItem('bcTargets') || '{}'))[canon(ext)] || null; } catch { return null; }
}
function rememberTarget(ext, t) {
  try { const m = JSON.parse(localStorage.getItem('bcTargets') || '{}'); m[canon(ext)] = t; localStorage.setItem('bcTargets', JSON.stringify(m)); } catch { /* приватный режим */ }
}
/** Имя результата по шаблону: {имя}, {дата}, {номер}, {формат} */
function outputName(item, ext) {
  let tpl = '{имя}';
  try { tpl = localStorage.getItem('bcNameTpl') || '{имя}'; } catch { /* приватный режим */ }
  const d = new Date();
  const date = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  const n = String(Math.max(1, items.indexOf(item) + 1)).padStart(String(items.length).length, '0');
  const name = tpl.replace(/\{имя\}|\{name\}/gi, item.outBase).replace(/\{дата\}|\{date\}/gi, date).replace(/\{номер\}|\{n\}/gi, n).replace(/\{формат\}|\{ext\}/gi, ext.toUpperCase())
    .replace(/[\\/:*?"<>|]+/g, '_').trim();
  return name || item.outBase;
}

async function unpack(item) {
  if (item.depth >= 3) { item.status = 'error'; item.error = 'Слишком глубокая вложенность архивов.'; refreshRow(item); return; }
  item.status = 'work';
  item.workText = 'Распаковка…';
  refreshRow(item);
  setProgress(item, null);
  try {
    const budget = item.budget || zipBudget(item.file.size, true); // один на все вложенные архивы
    const entries = await extractArchive(item.file, canon(item.ext), budget);
    if (!entries.length) throw new Error('Архив пуст.');
    item.unpacked = entries.length;
    item.status = 'idle';
    refreshRow(item);
    const base = item.path ? `${item.path}/${item.outBase}` : item.outBase;
    await addFiles(entries, base, item.depth + 1, budget);
  } catch (e) {
    console.error(e);
    item.status = 'error';
    item.error = e.message || String(e);
    refreshRow(item);
  }
  updateToolbar();
}

function buildRow(item) {
  const li = document.createElement('li');
  li.className = 'row';

  const badge = document.createElement('span');
  badge.className = 'badge';

  const info = document.createElement('div');
  info.className = 'info';
  const name = document.createElement('div');
  name.className = 'name';
  const shown = item.path ? `${item.path}/${item.file.name}` : item.file.name;
  name.textContent = shown;
  name.title = shown;
  const meta = document.createElement('div');
  meta.className = 'meta';
  const progress = document.createElement('div');
  progress.className = 'progress';
  progress.hidden = true;
  progress.appendChild(document.createElement('i'));
  const links = document.createElement('div');
  links.className = 'row-links';
  links.onclick = (e) => {
    const b = e.target.closest('button');
    if (!b || item.status === 'work') return;
    const l = b.dataset.l;
    if (l === 'doc') openDocEditor(item);
    else if (l === 'translate') translateItem(item);
    else if (l === 'img') openImageEditor(item);
    else if (l === 'media') openTrim(item);
    else if (l === 'share') shareResult(item.result);
    else if (l === 'report') openReport(item);
    else openTools(l, item.file);
  };
  info.append(name, meta, links, progress);

  const arrow = document.createElement('span');
  arrow.className = 'arrow';
  arrow.textContent = '→';

  const target = document.createElement('select');
  target.className = 'target';
  target.onchange = () => { item.target = target.value; rememberTarget(item.ext, item.target); item.status = 'idle'; item.result = null; refreshRow(item); updateToolbar(); prefetchFor(item); };

  const action = document.createElement('button');
  action.className = 'btn action';
  action.onclick = () => {
    if (item.result) return download(item.result);
    if (item.cat === 'archive' && !item.unpacked) return unpack(item); // распаковка не удалась — ещё раз
    convUI.start([item]);
    convertItem(item);
  };

  const remove = document.createElement('button');
  remove.className = 'remove';
  remove.title = 'Убрать';
  remove.textContent = '×';
  remove.onclick = () => { if (item.status !== 'work') { removeItem(item); updateToolbar(); } };

  li.append(badge, info, arrow, target, action, remove);
  item.el = { li, badge, meta, links, progress, bar: progress.firstChild, action, target, remove };
  refreshRow(item);
  return li;
}

function rebuildTargets(item) {
  const sel = item.el.target;
  sel.innerHTML = '';
  if (item.targets.length) for (const t of item.targets) sel.add(new Option(targetLabel(t), t));
  else sel.add(new Option('—', ''));
  if (item.target) sel.value = item.target;
}

function removeItem(item, keepDom = false) {
  const i = items.indexOf(item);
  if (i >= 0) items.splice(i, 1);
  item.el.li.remove();
}

function refreshRow(item) {
  if (typeof convUI !== 'undefined') convUI.track(item);
  const { badge, meta, progress, action, target } = item.el;
  badge.className = 'badge ' + (item.cat || '');
  badge.textContent = item.ext || '?';
  item.el.li.dataset.status = item.status || 'idle'; // для оформления: готово / ошибка / в работе
  meta.className = 'meta';
  progress.hidden = item.status !== 'work';
  target.disabled = item.status === 'work' || !item.targets || !item.targets.length;
  target.hidden = !!item.cat && (!item.targets || !item.targets.length || (item.cat === 'archive' && !item.unpacked));
  item.el.li.querySelector('.arrow').hidden = target.hidden;
  action.disabled = false;
  action.className = 'btn action';
  const size = formatSize(item.file.size);
  const kind = item.cat ? CATEGORIES[item.cat].label : '';
  const detected = (item.detected ? ` · определён как ${item.ext.toUpperCase()}` : '') + (item.editedHtml != null ? ' · изменён' : '');

  // быстрые действия: редактирование документа и инструменты PDF
  const L = [];
  const open = !!item.target; // закрытый формат: правку было бы не во что сохранить
  if (open && item.cat === 'doc' && item.ext) L.push(['doc', '✏ Редактировать текст'], ['translate', item.translated ? `🌐 Переведено (${item.translated})` : '🌐 Перевести']);
  // правка самого файла Office (с сохранением оформления) — в «Инструментах»
  if (['docx', 'docm'].includes(item.ext)) L.push(['wedit', '📝 Править файл Word']);
  if (['xlsx', 'xlsm'].includes(item.ext)) L.push(['xedit', '📝 Править таблицу']);
  if (item.ext === 'pptx') L.push(['pedit', '📝 Править слайды']);
  if (item.ext === 'pdf') L.push(['pages', '🛠 Страницы'], ['compress', '🗜 Сжать'], ['edit', '✍ Текст/подпись'], ['stamp', '# Номера/знак'], ['protect', '🔒 Пароль'], ['redact', '⬛ Скрыть данные']);
  if (open && item.cat === 'image' && item.ext) L.push(['img', item.editedImage ? '✂ Изменить фото (изменено)' : '✂ Обрезать, повернуть, сжать']);
  if (open && item.cat === 'media' && item.ext) L.push(['media', item.trim ? `✂ Обрезка ${fmtTime(item.trim.start)}–${item.trim.end ? fmtTime(item.trim.end) : 'конец'}` : '✂ Обрезать']);
  if (item.status === 'done' && canShareFiles()) L.push(['share', '📤 Поделиться']);
  if (item.status === 'error' && typeof canReport === 'function' && canReport()) L.push(['report', 'Сообщить об ошибке']);
  const sig = L.map((x) => x.join(':')).join('|');
  if (item.el.links.dataset.sig !== sig) {
    item.el.links.dataset.sig = sig;
    item.el.links.innerHTML = L.map(([k, t]) => `<button class="link-btn" data-l="${k}">${t.replace(/^[^\p{L}\p{N}]+/u, '')}</button>`).join('');
  }

  if (item.ext === undefined) {
    meta.textContent = `${size} · определение формата…`;
    action.textContent = '…';
    action.disabled = true;
  } else if (item.status === 'work') {
    meta.textContent = item.workText || 'Конвертация…';
    action.textContent = '…';
    action.disabled = true;
  } else if (item.status === 'error') {
    meta.textContent = 'Ошибка: ' + item.error;
    meta.classList.add('err');
    action.textContent = 'Ещё раз';
    action.disabled = item.cat === 'archive' ? false : !item.cat;
  } else if (!item.cat) {
    meta.textContent = `${size} · формат не поддерживается`;
    meta.classList.add('err');
    action.textContent = 'Нет';
    action.disabled = true;
  } else if (!item.target && item.cat === 'archive' && item.unpacked) {
    meta.textContent = `${size} · распакован · ${filesWord(item.unpacked)}`;
    action.textContent = 'Готово';
    action.disabled = true;
  } else if (!item.target && !(item.cat === 'archive' && archiveOpen(item.ext))) {
    meta.textContent = `${size} · этот формат появится чуть позже, после проверок`;
    action.textContent = 'Скоро';
    action.disabled = true;
  } else if (item.status === 'done') {
    meta.textContent = `Готово · ${formatSize(item.result.blob.size)}${item.result.note ? ' · ' + item.result.note : ''}${item.result.warn ? ' · ' + item.result.warn : ''}`;
    meta.classList.add(item.result.warn ? 'warn' : 'ok');
    action.textContent = 'Скачать';
    action.classList.add('ok');
  } else {
    meta.textContent = item.cat === 'archive' && item.unpacked ? `${size} · распакован · ${filesWord(item.unpacked)} · можно перепаковать` : `${size} · ${kind}${detected}`;
    action.textContent = item.cat === 'archive' ? 'Перепаковать' : 'Конвертировать';
    action.classList.add('primary');
  }
}

function setProgress(item, p) {
  item._p = p == null ? null : Math.min(1, p);
  if (typeof convUI !== 'undefined') convUI.track(item);
  const { progress, bar } = item.el;
  if (p == null) { progress.classList.add('indet'); bar.style.width = ''; }
  else { progress.classList.remove('indet'); bar.style.width = Math.round(Math.min(1, p) * 100) + '%'; }
}

/** Любой поддерживаемый файл → нужный формат без строки в списке (для инструментов: «Всё в один PDF» и др.) */
/** Понятное сообщение об ошибке вместо технического текста библиотек */
function friendlyError(e, ext) {
  const msg = e && e.message ? e.message : String(e || '');
  const E = String(ext || '').toUpperCase();
  if (/zero bytes|is empty|пустой/i.test(msg)) return 'Файл пустой (0 байт).';
  if (/password|encrypt/i.test(msg) && !/[а-яё]/i.test(msg)) return 'Файл защищён паролем — сначала снимите защиту.';
  if (/central directory|corrupted zip|is this a zip|zip file|end of data reached|invalid (zip|signature)/i.test(msg)) return `Файл повреждён или это не настоящий ${E} (внутренний архив не читается).`;
  if (/Invalid PDF|InvalidPDFException|Missing PDF|PDF header/i.test(msg)) return 'Файл повреждён или это не PDF.';
  if (/JSON/i.test(msg) && /Unexpected|position|end of/i.test(msg)) return 'В JSON ошибка: файл оборван или нарушена структура (скобки, запятые, кавычки).';
  if (/out of memory|allocation failed|Array buffer allocation|Invalid array length|Maximum call stack/i.test(msg)) return 'Не хватило памяти браузера: файл слишком большой для этого устройства. Попробуйте на компьютере.';
  if (msg && !/[а-яё]/i.test(msg)) return `Не удалось прочитать файл: он повреждён или эта разновидность ${E} не поддерживается. (${msg.slice(0, 120)})`;
  return msg || 'Неизвестная ошибка.';
}

async function convertFileTo(file, target, onStatus = () => {}) {
  if (!file.size) throw new Error('Файл пустой (0 байт).');
  try { return await convertFileToRaw(file, target, onStatus); }
  catch (e) { throw new Error(friendlyError(e, extOf(file.name))); }
}

async function convertFileToRaw(file, target, onStatus = () => {}) {
  const item = { file, path: '', depth: 0, status: 'idle' };
  await identify(item);
  if (!item.cat || !item.targets.includes(target)) {
    throw new Error(`«${file.name}»: этот файл нельзя перевести в ${target.toUpperCase()}.`);
  }
  item.target = target;
  await guardZipFile(file);
  const opts = getOptions(), onProgress = () => {};
  let res;
  if (target === 'spdf') res = await searchablePdf(file, canon(item.ext), onProgress, onStatus);
  else if (item.cat === 'image' && target === 'xlsx') res = await imageToXlsx(file, canon(item.ext), opts, onProgress, onStatus);
  else switch (item.cat) {
    case 'image': res = await convertImage(file, canon(item.ext), target, opts, onProgress, onStatus); break;
    case 'data': res = await convertData(file, item.ext, target, opts); break;
    case 'doc': res = await convertDocument(item, opts, onProgress, onStatus); break;
    case 'media': res = await convertMedia(file, item.ext, target, opts, onProgress, onStatus); break;
    case 'font': res = await convertFont(file, item.ext, target, opts, onStatus); break;
    case 'cad': res = await convertDrawing(item, opts, onStatus); break;
    case 'archive': res = await repackArchive(file, item.ext, target, onStatus); break;
  }
  return res instanceof Blob ? res : res.blob;
}

/** Сама конвертация одного файла из списка (без отображения) */
async function runConversion(item, opts, onProgress, onStatus) {
  const { file, ext, target } = item;
  if (item.cat === 'archive') return repackArchive(file, ext, target, onStatus);
  await guardZipFile(file);
  if (target === 'spdf') {
    const src = item.editedImage ? new File([item.editedImage], item.outBase + '.png', { type: 'image/png' }) : file;
    return searchablePdf(src, item.editedImage ? 'png' : canon(ext), onProgress, onStatus);
  }
  if (item.cat === 'image' && target === 'xlsx') {
    const src = item.editedImage ? new File([item.editedImage], item.outBase + '.png', { type: 'image/png' }) : file;
    return imageToXlsx(src, item.editedImage ? 'png' : canon(ext), opts, onProgress, onStatus);
  }
  switch (item.cat) {
    case 'image':
      // фото, отредактированное в конвертере (обрезка, поворот, размер, фон), хранится как PNG
      // GIF → видео: правка фото — один кадр, анимацию берём из исходного файла
      return item.editedImage && !(target === 'mp4' || target === 'webm')
        ? convertImage(new File([item.editedImage], item.outBase + '.png', { type: 'image/png' }), 'png', target, opts, onProgress, onStatus)
        : convertImage(file, canon(ext), target, opts, onProgress, onStatus);
    case 'data':  return convertData(file, ext, target, opts);
    case 'doc':   return convertDocument(item, opts, onProgress, onStatus);
    case 'media': return convertMedia(file, ext, target, opts, onProgress, onStatus);
    case 'font':  return convertFont(file, ext, target, opts, onStatus);
    case 'cad':   return convertDrawing(item, opts, onStatus);
  }
  throw new Error('Неизвестный тип файла.');
}

/**
 * Конвертация заранее: как только файл добавлен и формат выбран, результат тихо готовится в фоне
 * (по одному файлу, пока браузер свободен). К нажатию «Конвертировать» он обычно уже готов — сохранение мгновенное.
 * Только быстрые и лёгкие случаи: без распознавания текста, нейросетей, видео, чертежей и правок вручную.
 */
const specKey = (item, opts) => `${item.target}|${JSON.stringify(opts)}|${exactOffice() ? 1 : 0}`;
let specQueue = Promise.resolve();
function speculate(item) {
  if (TEST_MODE || !item || !item.cat || !item.target || item.status !== 'idle') return;
  if (!['doc', 'data', 'image', 'font'].includes(item.cat)) return;
  if (['spdf', 'gost', 'frames', 'framespng'].includes(item.target)) return;
  if (item.cat === 'image' && ['txt', 'docx', 'xlsx'].includes(item.target)) return;  // распознавание текста — тяжело
  if (item.editedImage || item.editedHtml || item.trim || item.maxKB || item.file.size > 30 * 1024 * 1024 || !item.file.size) return;
  if (item.cat === 'doc' && ['pdf', 'djvu'].includes(canon(item.ext)) && item.file.size > 5 * 1024 * 1024) return; // большие сканы
  // PDF/DjVu/XPS → текстовые форматы может запустить распознавание сканов (~20 МБ и нагрузка) — только по кнопке
  if (item.cat === 'doc' && ['pdf', 'djvu', 'xps'].includes(canon(item.ext)) && !['png', 'jpg', 'tiff', 'cbz', 'pdf'].includes(item.target)) return;
  const net = navigator.connection || {};
  if (net.saveData || /2g/.test(net.effectiveType || '') || net.type === 'cellular') return;
  const opts = { ...getOptions(), trim: null };
  const key = specKey(item, opts);
  if (item.spec && item.spec.key === key) return;
  const s = { key, started: false, promise: null };
  s.promise = specQueue.then(() => {
    if (item.spec !== s || item.status !== 'idle') throw new Error('cancelled'); // файл уже конвертируют или формат сменили
    s.started = true;
    return runConversion(item, opts, () => {}, () => {});
  });
  s.promise.catch(() => {});
  specQueue = s.promise.catch(() => {});
  item.spec = s;
}

async function convertItem(item) {
  if (!item.cat || !item.target || item.status === 'work' || (item.cat === 'archive' && !item.unpacked)) return;
  if (!item.file.size) { item.status = 'error'; item.error = 'Файл пустой (0 байт).'; refreshRow(item); updateToolbar(); return; }
  item.status = 'work';
  item.workText = !FAST_MEDIA && (item.target === 'webm' || item.target === 'mp4') ? 'Запись видео в реальном времени — не закрывайте вкладку…' : 'Конвертация…';
  refreshRow(item);
  setProgress(item, null);
  const onProgress = (p) => setProgress(item, p);
  const onStatus = (text) => { item.workText = text; item.el.meta.textContent = text; convUI.track(item); };
  const opts = { ...getOptions(), trim: item.trim || null };
  const started = performance.now();
  if (item.maxKB) opts.maxKB = item.maxKB;
  const { ext, target } = item;
  try {
    let res;
    // результат уже готовится (или готов) в фоне с теми же настройками — берём его, иначе считаем сейчас
    // при правках (перевод, текст, фото) фоновый результат устарел — он считался по исходному файлу
    const spec = item.spec && item.spec.started && !item.editedHtml && !item.editedImage && item.spec.key === specKey(item, opts) ? item.spec.promise : null;
    item.spec = null;
    if (spec) {
      try { res = await spec; } catch { res = null; }
    }
    if (!res) res = await runConversion(item, opts, onProgress, onStatus);
    const blob = res instanceof Blob ? res : res.blob;
    const outExt = res instanceof Blob ? target : res.ext;
    item.result = { blob, name: `${outputName(item, outExt)}${res.suffix || ''}.${outExt}`, path: item.path, note: res.note, warn: res.warn };
    item.status = 'done';
    if (typeof addHistory === 'function') addHistory(item.result).catch(() => {});
    if (typeof statsConvert === 'function') statsConvert(target, ext, true, performance.now() - started);
  } catch (e) {
    console.error(e);
    item.status = 'error';
    item.error = friendlyError(e, item.ext);
    if (typeof statsConvert === 'function') statsConvert(target, ext, false);
  }
  refreshRow(item);
  updateToolbar();
}

function download({ blob, name }) {
  // результат инструмента (объединить, сжать, подписать…) сохранён — это реальное использование
  const tools = document.getElementById('toolsDlg');
  if (tools && tools.open && typeof statsTool === 'function' && typeof T !== 'undefined') statsTool(T.tab);
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 30_000);
}

function updateToolbar() {
  $('toolbar').hidden = items.length === 0;
  $('toolbar').classList.toggle('one', items.length < 2); // для одного файла хватает кнопок в его строке
  const done = items.filter((i) => i.status === 'done');
  $('count').textContent = `Файлов: ${items.length}` + (done.length ? ` · готово: ${done.length}` : '');
  $('zipAll').disabled = done.length === 0;
  $('convertAll').disabled = !items.some((i) => i.target && i.cat !== 'archive' && i.status !== 'done' && i.status !== 'work');
  updateBulk();
}

/* ---- «Формат для всех» ---- */

function updateBulk() {
  const sel = $('bulkTarget');
  const counts = {};
  for (const i of items) if (i.cat && i.cat !== 'archive' && i.status !== 'work') for (const t of i.targets) counts[t] = (counts[t] || 0) + 1;
  const prev = sel.value;
  sel.innerHTML = '';
  sel.add(new Option('Формат для всех…', ''));
  for (const t of Object.keys(counts).sort((a, b) => counts[b] - counts[a])) sel.add(new Option(`${targetLabel(t)} (${counts[t]})`, t));
  sel.value = counts[prev] ? prev : '';
  sel.hidden = Object.keys(counts).length === 0;
}

$('bulkTarget').onchange = (e) => {
  const t = e.target.value;
  if (!t) return;
  for (const i of items) {
    if (i.status === 'work' || !i.targets || !i.targets.includes(t) || i.target === t) continue;
    i.target = t; i.el.target.value = t; i.status = 'idle'; i.result = null;
    rememberTarget(i.ext, t);
    refreshRow(i);
    prefetchFor(i); // как при выборе формата в строке: библиотеки и фоновая подготовка
  }
  updateToolbar();
};

/* ---- события ---- */

const drop = $('drop');
const picker = $('picker');
const folderPicker = $('folderPicker');
picker.onchange = () => { addFiles([...picker.files]); picker.value = ''; };
folderPicker.onchange = () => { addFiles([...folderPicker.files]); folderPicker.value = ''; };
$('pickFolder').onclick = (e) => { e.preventDefault(); e.stopPropagation(); folderPicker.click(); };
drop.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); picker.click(); } });
['dragenter', 'dragover'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('over'); }));
['dragleave', 'drop'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('over'); }));
drop.addEventListener('drop', async (e) => {
  // папки: обходим вложенные файлы с сохранением структуры
  const roots = [...e.dataTransfer.items].map((i) => i.webkitGetAsEntry && i.webkitGetAsEntry()).filter(Boolean);
  if (!roots.length) { addFiles([...e.dataTransfer.files]); return; }
  const out = [];
  const walk = async (entry, prefix) => {
    if (entry.isFile) {
      const f = await new Promise((res, rej) => entry.file(res, rej));
      out.push({ file: f, path: prefix });
    } else if (entry.isDirectory) {
      const reader = entry.createReader();
      const dir = prefix ? `${prefix}/${entry.name}` : entry.name;
      for (;;) {
        const batch = await new Promise((res, rej) => reader.readEntries(res, rej));
        if (!batch.length) break;
        for (const child of batch) await walk(child, dir);
      }
    }
  };
  for (const r of roots) await walk(r, '');
  addFiles(out);
});
window.addEventListener('dragover', (e) => e.preventDefault());
window.addEventListener('drop', (e) => e.preventDefault());

$('quality').oninput = (e) => { $('qualityVal').textContent = e.target.value; };

// Несколько файлов — параллельно (по числу ядер), а тяжёлые (видео, нейросети, распознавание,
// КОМПАС, файлы больше 50 МБ) — по одному, чтобы не упереться в память
const PARALLEL = IS_IOS ? 1 : IS_PHONE ? Math.min(2, Math.max(1, Math.floor((navigator.hardwareConcurrency || 2) / 2))) : Math.max(1, Math.min(3, Math.floor((navigator.hardwareConcurrency || 2) / 2)));
const heavyItem = (it) => it.cat === 'media' || it.cat === 'cad' || it.file.size > 50 * 1048576
  || ['spdf', 'gost'].includes(it.target) || (it.cat === 'image' && ['txt', 'docx', 'xlsx'].includes(it.target))
  || (canon(it.ext) === 'pdf' && ['xlsx', 'docx'].includes(it.target))
  // большая книга Excel → PDF сама верстается в нескольких потоках — вместе с другими не запускаем
  || (['xlsx', 'xlsm', 'xltx', 'xltm'].includes(canon(it.ext)) && it.target === 'pdf' && it.file.size > 1048576);
/* ====================== Окно конвертации ======================
 * Отдельное окно с анимацией «файл → файл»: текущий файл, этап, общий ход, время, список файлов.
 * «Свернуть» — работа продолжается в списке; в конце — «Скачать» (или ZIP для нескольких файлов).
 */
var convUI = (() => {
  const dlg = $('convDlg');
  if (!dlg) return { start() {}, track() {} };
  const S = { items: [], t0: 0, timer: 0, shownAt: 0, finishTimer: 0, last: null };
  const CAT_COLOR = { image: 'var(--img)', data: 'var(--data)', doc: 'var(--doc)', media: 'var(--media)', font: 'var(--font)', cad: 'var(--cad)', archive: 'var(--arch)' };
  const fmtT = (ms) => { const s = Math.floor(ms / 1000); return `${Math.floor(s / 60)}:${String(s % 60).padStart(2, '0')}`; };
  const statusOf = (it) => (it.status === 'done' ? 'done' : it.status === 'error' ? 'error' : it.status === 'work' ? 'work' : 'wait');

  function start(list) {
    list = list.filter((i) => i.cat && i.cat !== 'archive');
    if (!list.length || TEST_MODE) return;
    const running = dlg.open && S.items.some((i) => i.status === 'work' || i.status === 'idle');
    if (running) { for (const i of list) if (!S.items.includes(i)) S.items.push(i); }
    else { S.items = list.slice(); S.t0 = performance.now(); S.last = null; }
    S.shownAt = performance.now();
    clearTimeout(S.finishTimer);
    $('convStage').dataset.state = 'work';
    if (!dlg.open) dlg.showModal();
    if (!running && typeof bullRun !== 'undefined' && bullRun) bullRun.start();
    clearInterval(S.timer);
    S.timer = setInterval(render, 250);
    render();
  }

  function track(item) {
    if (dlg.open && S.items.includes(item)) render();
  }

  function render() {
    const its = S.items, total = its.length;
    if (!total) return;
    const done = its.filter((i) => i.status === 'done').length, errs = its.filter((i) => i.status === 'error').length;
    const finished = done + errs === total;
    const cur = its.find((i) => i.status === 'work') || S.last || its.find((i) => i.status === 'idle') || its[total - 1];
    if (cur && cur.status === 'work') S.last = cur;
    const stage = $('convStage');
    // бык успевает пробежать, даже если результат был готов сразу
    const minShow = performance.now() - S.shownAt < 1100;
    const state = finished && !minShow ? (errs === total ? 'error' : 'done') : 'work';
    if (finished && minShow) { clearTimeout(S.finishTimer); S.finishTimer = setTimeout(render, 1130 - (performance.now() - S.shownAt)); }
    stage.dataset.state = state;
    if (cur) {
      $('convFrom').textContent = (cur.ext || '?').toUpperCase().slice(0, 5);
      $('convTo').textContent = targetLabel(cur.target || '').split(' ')[0].slice(0, 6) || (cur.target || '').toUpperCase();
      stage.style.setProperty('--c-from', CAT_COLOR[cur.cat] || 'var(--doc)');
    }
    // доля: готовые файлы + доля текущего
    const p = cur && cur.status === 'work' && cur._p != null ? cur._p : null;
    const frac = (done + errs + (state === 'work' && p != null ? p : 0)) / total;
    const indet = state === 'work' && total === 1 && p == null;
    stage.toggleAttribute('data-indet', indet);
    $('convFill').style.height = state === 'work' ? Math.round((total > 1 ? frac : (p || 0)) * 100) + '%' : '';
    if (typeof bullRun !== 'undefined' && bullRun) bullRun.set(state, indet ? null : frac);
    const bar = $('convBar');
    bar.classList.toggle('indet', indet);
    bar.classList.toggle('done', state !== 'work');
    $('convBarFill').style.width = (state === 'work' ? Math.max(4, Math.round(frac * 100)) : 100) + '%';
    // тексты
    if (state === 'work') {
      $('convTitle').textContent = total > 1 ? `Конвертация ${Math.min(total, done + errs + 1)} из ${total}` : 'Конвертация…';
      $('convName').textContent = cur ? cur.file.name : '';
      $('convStatus').textContent = cur && cur.status === 'work' ? (cur.workText || 'Конвертация…') : 'Подготовка…';
    } else {
      const ok = its.filter((i) => i.status === 'done');
      const size = ok.reduce((a, i) => a + (i.result ? i.result.blob.size : 0), 0);
      $('convTitle').textContent = errs === total ? 'Не получилось' : errs ? 'Готово, но не всё' : 'Готово!';
      $('convName').textContent = total === 1 ? (ok[0] ? ok[0].result.name : its[0].file.name) : `${filesWord(done)} · ${formatSize(size)}`;
      const warn = ok.length === 1 && ok[0].result.warn ? ok[0].result.warn : '';
      $('convStatus').textContent = errs === total && total === 1 ? its[0].error : errs ? `Ошибок: ${errs} — подробности в списке` : (warn || (total === 1 ? formatSize(size) : 'Все файлы сконвертированы'));
    }
    $('convCount').textContent = total > 1 ? `Готово ${done} из ${total}${errs ? ` · ошибок ${errs}` : ''}` : '';
    $('convTime').textContent = fmtT((finished ? (S.tEnd || (S.tEnd = performance.now())) : (S.tEnd = 0, performance.now())) - S.t0);
    // список
    const list = $('convList');
    list.hidden = total < 2;
    if (total > 1) {
      list.innerHTML = its.map((i) => {
        const st = statusOf(i);
        const right = st === 'done' ? formatSize(i.result.blob.size) : st === 'error' ? 'ошибка' : st === 'work' ? (i._p != null ? Math.round(i._p * 100) + '%' : '…') : `${(i.ext || '').toUpperCase()} → ${(i.target || '').toUpperCase()}`;
        return `<li data-s="${st}" title="${escapeHtml(i.error || '')}"><span class="ic"></span><span class="n">${escapeHtml(i.file.name)}</span><span class="s">${escapeHtml(right)}</span></li>`;
      }).join('');
    }
    // кнопки
    const main = $('convMain');
    const okCount = done;
    main.hidden = state === 'work' || !okCount;
    main.textContent = okCount > 1 ? 'Скачать всё (ZIP)' : 'Скачать';
    $('convHide').textContent = state === 'work' ? 'Свернуть' : 'Закрыть';
    if (state !== 'work') { clearInterval(S.timer); if (!main.hidden) main.focus(); }
  }

  $('convHide').onclick = () => dlg.close();
  $('convMain').onclick = () => {
    const ok = S.items.filter((i) => i.status === 'done');
    if (ok.length === 1) download(ok[0].result);
    else if (ok.length > 1) $('zipAll').click();
    dlg.close();
  };
  dlg.addEventListener('close', () => { if (typeof bullRun !== 'undefined' && bullRun) bullRun.stop(); if (!S.items.some((i) => i.status === 'work')) clearInterval(S.timer); });
  return { start, track };
})();

$('convertAll').onclick = async () => {
  convUI.start(items.filter((i) => i.target && i.cat !== 'archive' && i.status !== 'done' && i.status !== 'work'));
  const running = new Set();
  const start = (item) => { const p = convertItem(item).finally(() => running.delete(p)); running.add(p); };
  for (const item of [...items]) {
    if (!item.target || item.cat === 'archive' || item.status === 'done' || item.status === 'work') continue;
    if (heavyItem(item) || PARALLEL === 1) { await Promise.all(running); await convertItem(item); continue; }
    while (running.size >= PARALLEL) await Promise.race(running);
    start(item);
  }
  await Promise.all(running);
};

$('clearAll').onclick = () => {
  for (const item of [...items]) if (item.status !== 'work') removeItem(item);
  updateToolbar();
};

$('zipAll').onclick = async () => {
  const done = items.filter((i) => i.status === 'done');
  if (done.length === 1) return download(done[0].result);
  await loadLib('jszip');
  const zip = new JSZip();
  const used = new Set();
  for (const { result } of done) {
    const full = (p, n) => (p ? `${p}/${n}` : n);
    let name = full(result.path, result.name), n = 1;
    while (used.has(name)) name = full(result.path, `${baseOf(result.name)} (${n++}).${extOf(result.name)}`);
    used.add(name);
    zip.file(name, result.blob);
  }
  download({ blob: await zip.generateAsync({ type: 'blob' }), name: 'bullconvert.zip' });
};

/* ================= Приложение (PWA) и другие устройства ================= */

const isStandalone = () => matchMedia('(display-mode: standalone)').matches || navigator.standalone === true;
const isAndroid = /Android/i.test(navigator.userAgent);
const onThisPC = ['localhost', '127.0.0.1', 'bullconvert.localhost'].includes(location.hostname);

if ('serviceWorker' in navigator && window.isSecureContext && location.protocol.startsWith('http')) {
  navigator.serviceWorker.register('sw.js').catch((e) => console.warn('Service worker:', e));
  // При первом заходе страница ещё не изолирована (нейросети считают в один поток).
  // Как только service worker взял страницу под контроль — тихо перезагружаем, пока пользователь ничего не добавил.
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    let once = false;
    try { once = !!sessionStorage.getItem('bcCoiReload'); sessionStorage.setItem('bcCoiReload', '1'); } catch { once = true; }
    if (!window.crossOriginIsolated && !once && !items.length && !document.querySelector('dialog[open]:not(#consentDlg)')) location.reload();
  });
}

// Файлы, открытые через «Открыть с помощью → BullConvert» в установленном приложении
if ('launchQueue' in window) {
  window.launchQueue.setConsumer(async (params) => {
    if (params.files && params.files.length) addFiles(await Promise.all(params.files.map((h) => h.getFile())));
  });
}

let deferredInstall = null;
function updateInstallButton() {
  // Кнопка видна всем, кто открыл сайт в браузере: где можно — ставит сразу, иначе показывает инструкцию.
  // Скрыта, только если приложение уже установлено и открыто как приложение.
  $('installBtn').hidden = isStandalone() || location.protocol === 'file:';
}
window.addEventListener('beforeinstallprompt', (e) => { e.preventDefault(); deferredInstall = e; updateInstallButton(); });
window.addEventListener('appinstalled', () => { deferredInstall = null; updateInstallButton(); });
updateInstallButton();

function openDialog(title, html) {
  const dlg = $('devicesDlg');
  dlg.querySelector('h2').textContent = title;
  $('devicesBody').innerHTML = html;
  if (!dlg.open) dlg.showModal();
}

// значок «Поделиться» как в Safari на iPhone: квадрат, открытый сверху, со стрелкой вверх
const IOS_SHARE_ICON = `<svg class="ios-share" viewBox="0 0 24 24" aria-label="Поделиться" role="img">
  <path d="M8.5 9.5H6.75A1.75 1.75 0 0 0 5 11.25v8A1.75 1.75 0 0 0 6.75 21h10.5A1.75 1.75 0 0 0 19 19.25v-8a1.75 1.75 0 0 0-1.75-1.75H15.5"/>
  <path d="M12 3v11.5M8.25 6.75 12 3l3.75 3.75"/></svg>`;

function installHelpHtml() {
  if (IS_IOS) {
    return `<ol class="steps"><li>Откройте эту страницу в <b>Safari</b>.</li>
      <li>Нажмите <b>«Поделиться»</b> ${IOS_SHARE_ICON} внизу экрана.</li>
      <li>Выберите <b>На экран «Домой»</b> → <b>Добавить</b>.</li></ol>
      <p class="muted">На экране появится значок BullConvert с быком — он открывается как отдельное приложение.</p>`;
  }
  if (isAndroid) {
    return `<ol class="steps"><li>Откройте меню браузера <span class="kbd">⋮</span> (Chrome — справа вверху).</li>
      <li>Выберите <b>«Добавить на главный экран»</b> (или «Установить приложение»).</li>
      <li>Подтвердите — значок BullConvert появится на рабочем столе телефона.</li></ol>`;
  }
  const ua = navigator.userAgent;
  if (/Firefox\//.test(ua)) {
    return `<p>Firefox на компьютере не умеет устанавливать сайты как приложения.</p>
      <ol class="steps"><li>Откройте эту страницу в <b>Google Chrome</b>, <b>Microsoft Edge</b> или <b>Яндекс Браузере</b>.</li>
      <li>Нажмите кнопку <b>«Установить приложение»</b> вверху страницы.</li></ol>
      <p class="muted">Пользоваться сайтом в Firefox можно и без установки — всё работает так же.</p>`;
  }
  if (/Safari\//.test(ua) && !/Chrome|Chromium|Edg\//.test(ua)) {
    return `<ol class="steps"><li>В Safari откройте меню <b>«Файл»</b>.</li>
      <li>Выберите <b>«Добавить в Dock»</b> → <b>«Добавить»</b>.</li></ol>`;
  }
  return `<ol class="steps"><li>В Chrome или Edge откройте меню <span class="kbd">⋮</span> / <span class="kbd">…</span>.</li>
    <li>Выберите <b>«Установить BullConvert»</b> (в Edge: «Приложения → Установить этот сайт как приложение»).</li></ol>`;
}

/** Что даёт установка — одинаково для всех устройств */
const INSTALL_INFO = `<ul class="muted">
  <li>Значок BullConvert с быком на рабочем столе или экране телефона — открывается отдельным окном, без вкладок браузера.</li>
  <li>Файлы по-прежнему обрабатываются только на вашем устройстве и никуда не загружаются.</li>
  <li>Работа без интернета: после установки откройте «Настройки» и нажмите «Подготовить к работе без интернета».</li>
  <li>На компьютере файлы можно открывать через «Открыть с помощью → BullConvert».</li>
</ul>`;

$('installBtn').onclick = async () => {
  if (deferredInstall) {
    deferredInstall.prompt();
    await deferredInstall.userChoice;
    deferredInstall = null;
    updateInstallButton();
    return;
  }
  openDialog('Установить BullConvert', installHelpHtml() + '<h3>Что даёт установка</h3>' + INSTALL_INFO);
};

async function qrSvg(text) {
  try {
    await loadLib('qrcode');
    const qr = qrcode(0, 'M');
    qr.addData(text);
    qr.make();
    return qr.createSvgTag({ cellSize: 5, margin: 2, scalable: true });
  } catch { return ''; }
}

$('devicesBtn').onclick = async () => {
  openDialog('BullConvert на других устройствах', '<p>Проверяю…</p>');
  if (location.protocol === 'file:') {
    $('devicesBody').innerHTML = '<p>Сначала запустите BullConvert (кнопка вверху страницы или ярлык на рабочем столе).</p>';
    return;
  }
  let st = null;
  try { st = await (await fetch('/api/status', { cache: 'no-store' })).json(); } catch { /* сервер недоступен */ }

  if (!st) {
    // публичный сайт (GitHub Pages): сервера BullConvert нет, всё работает на самом устройстве
    $('devicesBody').innerHTML = `<p>Этот сайт работает прямо на вашем устройстве — файлы никуда не загружаются.</p>
      <p class="muted">Установите его как приложение и нажмите в «Настройках» «Подготовить к работе без интернета» — дальше конвертер работает даже в самолёте.</p>
      <h3>Значок на экран</h3>${installHelpHtml()}
      <h3>Поделиться</h3><div class="qr-list"><div class="qr-card">${await qrSvg(location.origin + location.pathname)}<a href="${escapeHtml(location.origin + location.pathname)}">${escapeHtml(location.origin + location.pathname)}</a></div></div>`;
    return;
  }
  if (!onThisPC) {
    const how = location.protocol === 'https:' ? 'через интернет (защищённое соединение)' : 'по домашней сети';
    $('devicesBody').innerHTML = `<p>Вы подключены к компьютеру с BullConvert ${how}.</p>
      <p class="muted">Фото, документы, книги и таблицы конвертируются прямо на этом устройстве.</p>
      <h3>Значок на экран</h3>${installHelpHtml()}`;
    return;
  }
  if (!st || !st.lan) {
    $('devicesBody').innerHTML = `<p>Сейчас BullConvert доступен только на этом компьютере.</p>
      <p>Чтобы открыть его с телефона, планшета или другого компьютера <b>в той же сети Wi-Fi</b>:</p>
      <ol class="steps"><li>В папке конвертера запустите <b>«Включить доступ с других устройств.bat»</b>.</li>
      <li>Если Windows спросит про брандмауэр — разрешите доступ <b>для частных сетей</b>.</li>
      <li>Откройте это окно снова — здесь появятся адрес и QR-код.</li></ol>
      <p class="muted">Из интернета доступа не будет — только из вашей домашней сети. Выключить: «Выключить доступ с других устройств.bat».</p>`;
    return;
  }
  const urls = (st.addresses || []).map((ip) => `http://${ip}${st.port && st.port !== 80 ? ':' + st.port : ''}/`);
  if (!urls.length) {
    $('devicesBody').innerHTML = '<p>Доступ по сети включён, но компьютер не подключён ни к одной сети.</p>';
    return;
  }
  const blocks = [];
  for (const u of urls) blocks.push(`<div class="qr-card">${await qrSvg(u)}<a href="${u}" target="_blank" rel="noopener">${u}</a></div>`);
  $('devicesBody').innerHTML = `<p>Наведите камеру телефона на QR-код или введите адрес в браузере на устройстве <b>в той же сети Wi-Fi</b>:</p>
    <div class="qr-list">${blocks.join('')}</div>
    <h3>Значок на экран телефона</h3>
    <p class="muted"><b>iPhone:</b> Safari → «Поделиться» ${IOS_SHARE_ICON} → На экран «Домой». <b>Android:</b> Chrome → меню ⋮ → «Добавить на главный экран».</p>
    <p class="muted">Компьютер должен быть включён, а BullConvert — запущен (он стартует вместе с Windows).</p>`;
};

/* ---- Работа без интернета: заранее скачать все модули в кэш приложения ---- */

async function prepareOffline() {
  const out = $('offlineMsg');
  const btn = $('offlineBtn');
  btn.disabled = true;
  const sw = 'serviceWorker' in navigator && navigator.serviceWorker.controller;
  // просим браузер не удалять скачанные модули при нехватке места
  try { if (navigator.storage && navigator.storage.persist) await navigator.storage.persist(); } catch { /* не поддерживается */ }
  try {
    const names = Object.keys(CDN).filter((k) => !/^pdfjs(Worker|Old)/.test(k));
    for (let i = 0; i < names.length; i++) {
      out.textContent = `Скачиваю модули: ${i + 1} из ${names.length}…`;
      try { if (names[i] === 'pdfjs') { await getPdfJs(); await Promise.all(PDFJS_WASM.map((u) => fetch(u))); } else await loadLib(names[i]); } catch { /* модуль не критичен */ }
    }
    // шрифты для точного PDF из Word (как Times New Roman, Arial, Calibri, Courier)
    if (typeof docxFontUrl === 'function') {
      const fonts = Object.keys(DOCX_FONTS).flatMap((fam) => Object.keys(DOCX_FONT_STYLES).map((st) => docxFontUrl(fam, st)));
      for (let i = 0; i < fonts.length; i++) {
        out.textContent = `Скачиваю шрифты документов: ${i + 1} из ${fonts.length}…`;
        try { await fetch(fonts[i]); } catch { /* шрифт не критичен */ }
      }
    }
    out.textContent = 'Скачиваю распознавание текста (≈20 МБ, один раз)…';
    await getOcrWorker();
    try { localStorage.setItem('bcOffline', new Date().toISOString()); } catch { /* приватный режим */ }
    out.textContent = sw
      ? '✓ Готово: BullConvert работает без интернета (фото, PDF, документы, книги, таблицы, аудио, распознавание).'
      : '✓ Модули загружены. Чтобы работать без интернета, установите приложение с сайта (кнопка «Установить приложение»).';
  } catch (e) {
    out.textContent = 'Не удалось скачать всё: ' + e.message;
  } finally { btn.disabled = false; }
}
$('offlineBtn').onclick = prepareOffline;
try { if (localStorage.getItem('bcOffline')) $('offlineMsg').textContent = '✓ Подготовлено к работе без интернета.'; } catch { /* нет доступа */ }

/* ---- Администратор: кнопка и счётчик посетителей за сегодня (только на этом компьютере) ---- */

/**
 * Сервер закрылся, а страница открылась из кэша: админки и программ компьютера нет.
 * Показываем причину и кнопку запуска (только на этом компьютере).
 */
let serverOffBanner = null, serverMisses = 0;
function showServerOff() {
  if (serverOffBanner || TEST_MODE) return;
  $('adminBtn').hidden = true;
  const box = document.createElement('div');
  box.className = 'banner';
  box.innerHTML = '<div class="banner-text"><b>Сервер BullConvert выключен.</b> Поэтому не видно кнопки «Администратор». Обычные конвертации работают и без него.</div>';
  const btn = document.createElement('button');
  btn.className = 'btn primary';
  btn.textContent = 'Запустить сервер';
  box.append(btn);
  document.querySelector('.top').after(box);
  serverOffBanner = box;
  const text = box.querySelector('.banner-text');
  btn.onclick = async () => {
    btn.disabled = true;
    text.textContent = 'Запускаю… Если браузер спросит «Открыть приложение?» — согласитесь.';
    location.href = 'bullconvert://start'; // обработчик ставит «Установить ярлык и автозапуск.bat»
    for (let i = 0; i < 40 && serverOffBanner === box; i++) {
      await new Promise((r) => setTimeout(r, 1000));
      await pollAdmin();
    }
    if (serverOffBanner !== box) return;
    btn.disabled = false;
    text.innerHTML = 'Не получилось запустить. Откройте папку конвертера и запустите <b>Установить ярлык и автозапуск.bat</b>, затем ярлык <b>BullConvert</b> на рабочем столе.';
  };
}
function serverBack() {
  serverMisses = 0;
  if (!serverOffBanner) return;
  serverOffBanner.remove();
  serverOffBanner = null;
  detectServer(); // КОМПАС, Word и архивы снова доступны
}

async function pollAdmin() {
  let r;
  try { r = await fetch('/api/admin/state', { headers: { 'X-BC-Admin': '1' }, cache: 'no-store' }); }
  catch { if (++serverMisses >= 2) showServerOff(); return; } // один пропуск — сервер мог быть занят
  serverBack();
  try {
    if (!r.ok) return;
    const s = await r.json();
    $('adminBtn').hidden = false;
    // счётчик посетителей за сегодня: публичный сайт + этот компьютер
    const b = $('adminBadge');
    const t = s.today || {};
    const n = (t.local || 0) + (t.site || 0);
    b.hidden = false;
    b.classList.add('visitors');
    b.innerHTML = `<svg class="ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M2.5 12S6 5.5 12 5.5 21.5 12 21.5 12 18 18.5 12 18.5 2.5 12 2.5 12z"/><circle cx="12" cy="12" r="3"/></svg>${n}`;
    $('adminBtn').title = `Посетителей сегодня: ${n}` + (t.site == null ? ' (только домашняя сеть — подключите ключ GoatCounter, чтобы видеть публичный сайт)' : ` — сайт ${t.site}, домашняя сеть ${t.local || 0}`);
  } catch { /* сервер недоступен */ }
}
if (onThisPC && location.protocol.startsWith('http')) {
  pollAdmin().then(() => { if (serverMisses) setTimeout(pollAdmin, 1500); });
  setInterval(pollAdmin, 10000);
}

// Возможности компьютера владельца (КОМПАС/DWG, RAR/7Z) включаются только когда
// BullConvert открыт на этом компьютере и его сервер отвечает
/** Надписи страницы: полный или короткий набор конвертаций (style.css: .only-limited, .hide-limited) */
const showAccess = () => document.body.classList.toggle('limited', !!guestLimit());
async function detectServer() {
  if (GUEST_VIEW || !onThisPC || !location.protocol.startsWith('http')) return;
  try {
    const st = await (await fetch('/api/status', { cache: 'no-store' })).json();
    if (!st.server) return;
    pcFeatures = true;
    officeAvailable = !!st.office && !TEST_MODE;
    document.body.classList.add('pc');
    // файлы, добавленные до ответа сервера, определяем заново
    for (const it of items) {
      if (it.status === 'work') continue;
      if (it.cat) {
        limitItem(it); rebuildTargets(it); refreshRow(it); // владельцу открыто всё
        if (it.cat === 'archive' && !it.unpacked) unpack(it);
        continue;
      }
      await identify(it); limitItem(it); rebuildTargets(it); refreshRow(it);
      if (it.cat === 'archive') unpack(it);
    }
    updateToolbar();
  } catch { /* сервера нет — только браузерные форматы */ }
}
if (!onThisPC || GUEST_VIEW) showAccess(); // у владельца — после ответа сервера, чтобы надписи не мигали
detectServer().finally(showAccess);

autoConnect();
