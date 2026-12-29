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
    pdf: ['docx', 'jpg', 'png', 'xlsx'],
    docx: ['pdf'],
    xlsx: ['pdf'],
    pptx: ['pdf'],
    jpg: ['pdf', 'png'],
    png: ['pdf', 'jpg'],
    heic: ['jpg', 'pdf'],
    webp: ['jpg', 'png'],
    mp4: ['mp3'],
  },
};
