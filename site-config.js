'use strict';

/* Настройки публичного сайта BullConvert.
   goatcounter — код счётчика из адреса https://КОД.goatcounter.com (пусто — счётчик выключен).
   Счётчик работает только на публичном сайте и только после согласия пользователя с Политикой. */
const SITE_CONFIG = {
  goatcounter: 'mmm07bullcovert',
  // Почта для кнопки «Сообщить об ошибке»; пусто — кнопки нет
  feedbackEmail: 'onconvertsupport@gmail.com',
  // Конвертации, открытые на чужих устройствах: из чего: [во что] (первый формат предлагается сам).
  // Остальные закрыты до проверки; на компьютере владельца работают все. Открыть всё — guestConversions: null.
  // Посмотреть сайт глазами посетителя: http://bullconvert.localhost/?guest=1
  guestConversions: {
    pdf: ['docx', 'jpg', 'png', 'xlsx', 'txt'],
    docx: ['pdf', 'txt'],
    doc: ['docx', 'pdf'],
    rtf: ['docx', 'pdf'],
    odt: ['docx', 'pdf'],
    txt: ['pdf', 'docx'],
    epub: ['pdf', 'fb2', 'docx', 'txt'],
    fb2: ['epub', 'pdf', 'docx', 'txt'],
    pptx: ['pdf', 'jpg', 'png'],
    xlsx: ['pdf', 'csv'],
    xls: ['csv'],
    ods: ['csv'],
    csv: ['xlsx', 'pdf'],
    jpg: ['pdf', 'png', 'webp'],
    png: ['pdf', 'jpg', 'webp'],
    heic: ['jpg', 'pdf'],
    webp: ['jpg', 'png', 'pdf'],
    avif: ['jpg', 'png', 'pdf'],
    bmp: ['jpg', 'png', 'pdf'],
    gif: ['jpg', 'png'],
    tiff: ['pdf'],
    mp4: ['mp3', 'wav'],
    m4a: ['mp3', 'wav'],
    wav: ['mp3'],
    mp3: ['wav'],
    ogg: ['mp3', 'wav'],
    srt: ['vtt'],
    vtt: ['srt'],
  },
};
