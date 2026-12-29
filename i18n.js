'use strict';

/* =====================================================================
   BullConvert — английский интерфейс.
   Русские надписи переводятся «на лету» (включая появляющиеся позже),
   оригиналы запоминаются, поэтому язык переключается без перезагрузки.
   Имена файлов и редактируемый текст не трогаются.
   ===================================================================== */

const I18N_EN = {
  // оформление
  // окно конвертации и кнопки-значки
  'Подготовка…': 'Preparing…', 'Свернуть': 'Minimize', 'Готово!': 'Done!', 'Не получилось': 'It didn’t work', 'Готово, но не всё': 'Done, but not everything', 'Все файлы сконвертированы': 'All files converted', 'ошибка': 'error', 'изменён': 'edited', 'Картинка / подпись': 'Picture / signature', 'Маркер': 'Highlighter', 'Двигать объекты': 'Move objects', 'Повернуть влево': 'Rotate left', 'Повернуть вправо': 'Rotate right', 'Отразить': 'Flip',
  'Архив распакуется сам. Перетащите его в область загрузки и выберите формат для файлов внутри.': 'Archives are unpacked automatically. Drop one into the upload area and pick a format for the files inside.',
  'Шрифты': 'Fonts', 'Архивы': 'Archives', 'Письма': 'E-mail', 'Субтитры': 'Subtitles', 'Контакты и календарь': 'Contacts & calendar',
  'DOCX по ГОСТ': 'DOCX per GOST', 'PDF с поиском': 'Searchable PDF', 'Кадры JPG': 'JPG frames',
  'Установить': 'Install', 'Устройства': 'Devices', 'Светлая или тёмная тема': 'Light or dark theme', 'Цвет оформления': 'Colour scheme',
  'Работает прямо на вашем устройстве': 'Runs right on your device', 'Любой файл —': 'Any file,', 'в нужном формате': 'in the format you need',
  'Файл': 'File', 'Формат': 'Format', 'Результат': 'Result', 'Приватно': 'Private', 'Файлы не покидают устройство': 'Files never leave your device',
  'Подготовить за один раз': 'One-time setup', 'Больше, чем конвертер': 'More than a converter', 'Правка PDF, Word, Excel и фото': 'Edit PDF, Word, Excel and photos',
  'Из чего — во что': 'From — to', 'Найти формат, например heic': 'Find a format, e.g. heic', 'Найти формат': 'Find a format', 'Есть файл': 'I have',
  'можно превратить в': 'converts to', 'Остальные форматы — через поиск': 'Other formats — use search', 'Такого формата нет. Попробуйте другое название.': 'No such format. Try another name.',
  'Больше конвертаций появится чуть позже, после проверок.': 'More conversions are coming a little later, after testing.', 'Этот формат появится чуть позже, после проверок.': 'This format is coming a little later, after testing.',
  'PDF, Word, Excel, PowerPoint, фото и звук из видео': 'PDF, Word, Excel, PowerPoint, photos and audio from video', 'этот формат появится чуть позже, после проверок': 'this format is coming a little later, after testing', 'Скоро': 'Soon',
  'Нажмите на нужный формат и выберите файл.': 'Pick a target format, then choose your file.', 'Полный список возможностей': 'Full list of features',
  'Документы и книги': 'Documents & books', 'Чертежи': 'Drawings',
  // шапка и общие
  'Инструменты': 'Tools', '🛠 Инструменты': '🛠 Tools', '🕘 История': '🕘 History', '⤓ Установить приложение': '⤓ Install app',
  'Сервер BullConvert выключен.': 'The BullConvert server is off.', 'Запустить сервер': 'Start the server',
  'Поэтому не видно кнопки «Администратор». Обычные конвертации работают и без него.': 'That is why the Admin button is missing. Ordinary conversions work without it.',
  'Запускаю… Если браузер спросит «Открыть приложение?» — согласитесь.': 'Starting… If the browser asks to open the app, agree.',
  '📱 Другие устройства': '📱 Other devices', '⚙ Администратор': '⚙ Admin',
  'Документы, PDF, книги, DjVu, фото, таблицы, аудио, видео, архивы': 'Documents, PDF, e-books, DjVu, photos, spreadsheets, audio, video, archives',
  ', чертежи КОМПАС и AutoCAD': ', KOMPAS and AutoCAD drawings',
  '. Файлы никуда не загружаются, работает без интернета.': '. Files are never uploaded, works offline too.',
  'Перетащите файлы, папки или архивы сюда': 'Drop files, folders or archives here',
  'или нажмите, чтобы выбрать файлы ·': 'or click to choose files ·', 'выбрать папку': 'choose a folder',
  'Настройки': 'Settings', 'Качество JPG / WEBP:': 'JPG / WEBP quality:', 'Макс. ширина изображения, px': 'Max image width, px',
  'Фото не больше, КБ': 'Photo no larger than, KB', 'Битрейт MP3': 'MP3 bitrate', 'Разделитель в CSV': 'CSV separator', 'Запятая (обычный)': 'Comma (standard)', 'Точка с запятой (для русского Excel)': 'Semicolon (for European Excel)',
  'В файле только картинки, текста нет. Выберите Word, HTML или JPG.': 'This file has only pictures and no text. Choose Word, HTML or JPG.', 'Заметки:': 'Notes:', 'без изменений': 'unchanged', 'без ограничения': 'no limit',
  'Без интернета': 'Offline', '⤓ Подготовить к работе без интернета': '⤓ Prepare for offline use',
  'Скачает все модули один раз (≈35 МБ), дальше конвертер работает офлайн.': 'Downloads all modules once (≈35 MB), then the converter works offline.',
  '✓ Подготовлено к работе без интернета.': '✓ Ready for offline use.',
  'Формат для всех…': 'Format for all…', 'Очистить': 'Clear', '🗜 Упаковать в ZIP': '🗜 Pack to ZIP', 'Скачать всё (ZIP)': 'Download all (ZIP)',
  'Конвертировать все': 'Convert all', 'Конвертировать': 'Convert', 'Перепаковать': 'Repack', 'распакован': 'unpacked', 'можно перепаковать': 'can be repacked', 'Упаковка…': 'Packing…', 'Распаковка…': 'Unpacking…', 'Такой вид архива не поддерживается.': 'This archive type is not supported.', 'Не удалось собрать архив.': 'Could not build the archive.', 'Не удалось собрать архив (не хватило памяти?).': 'Could not build the archive (out of memory?).', 'распаковка': 'unpacking', ', затем любой файл из архива — в нужный формат; перепаковка в': ', then any file from the archive into the format you need; repacking into', 'Скачать': 'Download', 'Ещё раз': 'Retry', 'Нет': 'No',
  'Конвертация…': 'Converting…', 'определение формата…': 'detecting format…', 'формат не поддерживается': 'format not supported',
  'Готово': 'Done', 'Убрать': 'Remove',
  // категории
  'Фото': 'Photo', 'Данные': 'Data', 'Док': 'Doc', 'Медиа': 'Media', 'Архив': 'Archive',
  // ссылки в строке
  '✏ Редактировать текст': '✏ Edit text', '🛠 Страницы': '🛠 Pages', '🗜 Сжать': '🗜 Compress', '✍ Текст/подпись': '✍ Text/signature',
  'Номера/знак': 'Numbers/watermark', '🔒 Пароль': '🔒 Password', '⬛ Скрыть данные': '⬛ Redact',
  '✂ Обрезать, повернуть, сжать': '✂ Crop, rotate, compress', '✂ Изменить фото (изменено)': '✂ Edit photo (edited)', '✂ Обрезать': '✂ Trim',
  '📤 Поделиться': '📤 Share', 'Кадры JPG (ZIP)': 'JPG frames (ZIP)', 'Кадры PNG без потерь (ZIP)': 'Lossless PNG frames (ZIP)',
  // что умеет
  'Что умеет': 'Features', 'Инструменты PDF': 'PDF tools', 'PDF и DjVu': 'PDF & DjVu', 'Электронные книги': 'E-books', 'Документы': 'Documents',
  'Фото → текст': 'Photo → text', 'Таблицы и данные': 'Spreadsheets & data', 'Аудио и видео': 'Audio & video', 'Архивы и папки': 'Archives & folders',
  // инструменты
  'Объединить PDF': 'Merge PDF', 'Страницы и разделение': 'Pages & split', 'Сжать PDF': 'Compress PDF', 'Текст и подпись': 'Text & signature',
  'Номера и водяной знак': 'Numbers & watermark', 'Пароль': 'Password', 'Скрыть данные': 'Redact', 'Склеить фото': 'Photo collage',
  'Открыть PDF': 'Open PDF', 'или перетащите файл сюда': 'or drop a file here', '+ Добавить файлы': '+ Add files', '+ Добавить фото': '+ Add photos',
  'Другой файл': 'Another file', 'Объединить и скачать': 'Merge & download', 'Сохранить PDF': 'Save PDF', 'Скрыть и скачать': 'Redact & download',
  'Сжать и скачать': 'Compress & download', 'Применить и скачать': 'Apply & download', 'Склеить и скачать': 'Make collage & download',
  'Зашифровать и скачать': 'Encrypt & download', 'Снять пароль и скачать': 'Remove password & download',
  'Выбрать все': 'Select all', 'Снять выбор': 'Deselect', 'Удалить выбранные': 'Delete selected', 'Извлечь выбранные в PDF': 'Extract selected to PDF',
  'Разделить:': 'Split:', 'Разделить (ZIP)': 'Split (ZIP)', 'каждую страницу в отдельный PDF': 'every page to its own PDF', 'по диапазонам…': 'by ranges…', 'каждые N страниц': 'every N pages',
  'Найти': 'Find', 'Номера страниц': 'Page numbers', 'Водяной знак': 'Watermark', 'Поставить пароль': 'Set password', 'Снять пароль': 'Remove password',
  'запретить печать': 'disallow printing', 'запретить копирование текста': 'disallow copying text',
  'удалить метаданные, комментарии, вложения': 'remove metadata, comments, attachments',
  'Сохранить правки': 'Save changes', 'Вернуть оригинал': 'Restore original', 'Сохранить': 'Save', 'Без обрезки': 'No trim',
  'Сбросить обрезку': 'Reset crop', 'Ширина, px': 'Width, px', 'Не больше, КБ': 'Max size, KB', 'как есть': 'as is', 'авто': 'auto', 'любой': 'any',
  'Чтобы обрезать — выделите нужную область мышью или пальцем.': 'To crop, select the area with your mouse or finger.',
  'Начало': 'Start', 'Конец': 'End', '⇤ текущий момент': '⇤ current time', 'текущий момент ⇥': 'current time ⇥', 'до конца': 'to the end',
  '🕘 История конвертаций': '🕘 Conversion history', 'Очистить историю': 'Clear history',
  'Хранится только на этом устройстве (последние 50 файлов).': 'Stored only on this device (last 50 files).',
  'Пока пусто — здесь появятся сконвертированные файлы.': 'Empty so far — converted files will appear here.',
  'Правки применятся при конвертации в любой формат.': 'Changes apply when converting to any format.',
  'Абзац': 'Paragraph', '• Список': '• List', '1. Список': '1. List',
  // установка и устройства
  'Установить BullConvert': 'Install BullConvert', 'BullConvert на других устройствах': 'BullConvert on other devices', 'Значок на экран': 'Home screen icon', 'Поделиться': 'Share',
  'Откройте эту страницу в': 'Open this page in', 'Нажмите': 'Tap', '«Поделиться»': '“Share”', 'внизу экрана.': 'at the bottom of the screen.',
  'Выберите': 'Choose', 'На экран «Домой»': 'Add to Home Screen', 'Добавить': 'Add',
  'На экране появится значок BullConvert с быком — он открывается как отдельное приложение.': 'A BullConvert bull icon appears on your home screen — it opens as a separate app.',
  '✅ Этот сайт работает прямо на вашем устройстве — файлы никуда не загружаются.': '✅ This site runs right on your device — files are never uploaded.',
  'Сообщить об ошибке': 'Report a problem', 'Опишите, что делали и что получилось не так. Ваш файл к письму не прикладывается.': 'Tell us what you did and what went wrong. Your file is not attached to the email.',
  'Выберите свою почту: откроется готовое письмо, отправите его вы сами. Или скопируйте текст и отправьте на адрес': 'Choose your mail: a ready email opens and you send it yourself. Or copy the text and send it to',
  'Автор увидит адрес вашей почты и текст письма. Они нужны только для ответа и исправления ошибки.': 'The author will see your email address and message. They are used only to reply and fix the problem.',
  'Яндекс Почта': 'Yandex Mail', 'Почта на устройстве': 'Mail app on this device', 'Скопировать адрес и текст': 'Copy address and text', 'Скопировано': 'Copied', 'Текст скопирован': 'Text copied',
  'Проверяю…': 'Checking…', 'Закрыть': 'Close',
  '📄 Всё в один PDF': '📄 All into one PDF', 'Всё в один PDF': 'All into one PDF',
  'Соберите в один PDF что угодно: PDF, фото (JPG, PNG, HEIC…), Word (DOCX, DOC), Excel, презентации, тексты, книги. Каждый файл сначала переводится в PDF. Порядок меняется стрелками или перетаскиванием.': 'Combine anything into one PDF: PDFs, photos (JPG, PNG, HEIC…), Word (DOCX, DOC), Excel, presentations, texts, books. Each file is converted to PDF first. Reorder with arrows or drag and drop.',
  'PDF с поиском (распознать текст)': 'Searchable PDF (OCR)', '📄 Скан документа': '📄 Scan document', '☀ Выровнять свет': '☀ Even out lighting', 'Обработка…': 'Processing…',
  'текст уже был': 'text was already there',
  'Презентации': 'Presentations', 'Аудио': 'Audio', 'Видео': 'Video', 'DjVu': 'DjVu', 'Защита данных': 'Data protection',
  'PDF, DOCX, DOCX по ГОСТ, EPUB, FB2, HTML, Markdown, TXT, PNG, JPG': 'PDF, DOCX, DOCX per GOST, EPUB, FB2, HTML, Markdown, TXT, PNG, JPG',
  'DOCX, DOCX по ГОСТ, Excel, PDF с поиском, TXT, Markdown, HTML, EPUB, FB2, PNG, JPG': 'DOCX, DOCX per GOST, Excel, searchable PDF, TXT, Markdown, HTML, EPUB, FB2, PNG, JPG',
  'PDF, PDF с поиском, DOCX, TXT, Markdown, HTML, EPUB, FB2, PNG, JPG': 'PDF, searchable PDF, DOCX, TXT, Markdown, HTML, EPUB, FB2, PNG, JPG',
  'Меню': 'Menu', 'Тема': 'Theme', 'Цвет': 'Color',
  'Быстрые ссылки': 'Quick links', 'PDF в Word': 'PDF to Word', 'Word в PDF': 'Word to PDF', 'Excel в PDF': 'Excel to PDF', 'PDF в JPG': 'PDF to JPG', 'JPG в PDF': 'JPG to PDF', 'Все инструменты': 'All tools',
  'О сайте': 'About', 'О нас': 'About us (in Russian)', 'Контакты': 'Contact', 'Скопировать адрес': 'Copy the address',
  'Бесплатный конвертер файлов. Работает прямо на вашем устройстве.': 'A free file converter that runs right on your device.',
  'Лицензии': 'Licenses', 'HEIC, TIFF, PSD, TGA, PNG, JPG, JFIF, WEBP, BMP, GIF, SVG, ICO, AVIF, EMF, WMF, PPM, JPEG 2000, JPEG XL, DDS, EXR, HDR, PCX, XCF, DICOM и ещё около 30, RAW с фотоаппаратов (CR2, CR3, NEF, ARW, DNG, RAF, ORF, PEF, RW2) →': 'HEIC, TIFF, PSD, TGA, PNG, JPG, JFIF, WEBP, BMP, GIF, SVG, ICO, AVIF, EMF, WMF, PPM, JPEG 2000, JPEG XL, DDS, EXR, HDR, PCX, XCF, DICOM and about 30 more, camera RAW (CR2, CR3, NEF, ARW, DNG, RAF, ORF, PEF, RW2) →', 'PNG, JPG, WEBP, AVIF, JPEG XL, JPEG 2000, PDF, PDF с поиском, SVG, EPS, PSD, PPTX, GIF, TIFF, BMP, TGA, ICO, CUR, DDS, EXR, HDR, PCX и другие, TXT, DOCX, Excel': 'PNG, JPG, WEBP, AVIF, JPEG XL, JPEG 2000, PDF, searchable PDF, SVG, EPS, PSD, PPTX, GIF, TIFF, BMP, TGA, ICO, CUR, DDS, EXR, HDR, PCX and more, TXT, DOCX, Excel', 'MP4, WEBM, анимированный WEBP': 'MP4, WEBM, animated WEBP', 'PNG, JPG, WEBP, PDF, PDF с поиском, SVG, PPTX, GIF, TIFF, BMP, ICO, TXT, DOCX, Excel': 'PNG, JPG, WEBP, PDF, searchable PDF, SVG, PPTX, GIF, TIFF, BMP, ICO, TXT, DOCX, Excel',
  'MP4, WEBM, MKV, MOV, GIF, MP3, WAV, M4A, AAC, OGG, OPUS, M4R, кадры JPG и PNG': 'MP4, WEBM, MKV, MOV, GIF, MP3, WAV, M4A, AAC, OGG, OPUS, M4R, JPG and PNG frames', 'MP3, WAV, AIFF, M4A, AAC, OGG, OPUS, рингтон iPhone (M4R), MP4 с картинкой': 'MP3, WAV, AIFF, M4A, AAC, OGG, OPUS, iPhone ringtone (M4R), MP4 with a picture', '; таблицы из документа →': '; tables from a document →', 'DOCX, DOC, RTF, ODT, TXT, Markdown, HTML, а также код и журналы (LOG, INI, PY, JS, CSS, C, Java и др.) →': 'DOCX, DOC, RTF, ODT, TXT, Markdown, HTML, plus code and logs (LOG, INI, PY, JS, CSS, C, Java, etc.) →', 'PDF, PNG, JPG, многостраничный TIFF': 'PDF, PNG, JPG, multipage TIFF', 'TTF, WOFF, WOFF2, EOT, SVG-шрифт': 'TTF, WOFF, WOFF2, EOT, SVG font', 'DOCX, DOCX по ГОСТ, ODT, Excel, PowerPoint (слайды), PDF с поиском, TXT, Markdown, HTML, EPUB, FB2, RTF, PNG, JPG, многостраничный TIFF, комикс CBZ': 'DOCX, DOCX per GOST, ODT, Excel, PowerPoint (slides), searchable PDF, TXT, Markdown, HTML, EPUB, FB2, RTF, PNG, JPG, multipage TIFF, CBZ comic', 'PDF, PPTX, PNG, JPG, DOCX, ODT, TXT, Markdown, HTML': 'PDF, PPTX, PNG, JPG, DOCX, ODT, TXT, Markdown, HTML', '; анимированный GIF →': '; animated GIF →', 'ASS, SBV (YouTube), LRC (тексты песен)': 'ASS, SBV (YouTube), LRC (song lyrics)', '; комиксы CBZ →': '; CBZ comics →', ', а также ': ', and also ',
  'Файлы конвертируются ': 'Files are converted ', 'прямо на вашем устройстве': 'right on your device',
  ' — в браузере. Они не загружаются на сервер, их никто не видит и не хранит. Сайт не требует регистрации, не использует рекламу и cookie; посещения считаются только в обезличенном виде, без имён файлов и IP-адресов.': ' — in the browser. They are not uploaded to a server; nobody sees or stores them. No sign-up, no ads, no cookies; visits are counted anonymously, without file names or IP addresses.',
  'История конвертаций, настройки и сохранённая подпись хранятся только в вашем браузере — их можно удалить в любой момент.': 'Conversion history, settings and a saved signature stay only in your browser — you can delete them at any time.',
  'Политика конфиденциальности': 'Privacy policy (in Russian)', 'Понятно': 'Got it',
  'BullConvert обрабатывает файлы на вашем устройстве — они никуда не загружаются. Для использования приложения необходимо принять': 'BullConvert processes files on your device — they are never uploaded. To use the app, please accept the',
  'Политику конфиденциальности': 'Privacy Policy', ' и дать': ' and give', 'согласие на обработку персональных данных': 'consent to personal data processing',
  'Я ознакомлен(а) с Политикой конфиденциальности и даю согласие на обработку персональных данных': 'I have read the Privacy Policy and consent to the processing of personal data',
  'Согласие на обработку данных': 'Consent to data processing',
  'BullConvert обрабатывает файлы на вашем устройстве — они никуда не загружаются. Для использования приложения необходимо ознакомиться с': 'BullConvert processes files on your device — they are never uploaded. To use the app, please read the',
  'Политикой конфиденциальности': 'Privacy Policy', 'Согласие на обработку персональных данных': 'Consent to personal data processing (in Russian)',
  'Я ознакомлен(а) с': 'I have read the', 'Я даю согласие на обработку персональных данных на условиях': 'I consent to the processing of personal data under the terms of the', 'Согласия': 'Consent',
  'Текст согласия, дата его получения и кнопка отзыва всегда доступны внизу страницы — ссылка «Согласие на обработку персональных данных».': 'The consent text, the date it was given and a withdraw button are always available at the bottom of the page — link “Consent to personal data processing”.',
  'Фото и сканы': 'Photos & scans', 'Правка документа': 'Edit document', 'Правка таблицы': 'Edit sheet', 'Собрать таблицы': 'Combine tables', 'Правка слайдов': 'Edit slides', 'Найти и заменить': 'Find & replace',
  '📝 Править файл Word': '📝 Edit Word file', '📝 Править таблицу': '📝 Edit sheet', '📝 Править слайды': '📝 Edit slides', 'Сохранить файл': 'Save file', 'В список для конвертации': 'Add to conversion list',
  'Отменить все правки': 'Discard changes', 'Выбрать документ Word': 'Choose a Word document', 'Выбрать таблицу': 'Choose a spreadsheet', 'Выбрать презентацию': 'Choose a presentation',
  'Заменить и скачать': 'Replace and download', '+ Ещё замена': '+ Another replacement', 'Собрать и скачать': 'Combine and download', '+ Добавить таблицы': '+ Add tables', 
  'Отказаться': 'Decline', 'Принять': 'Accept', 'Без согласия использование BullConvert невозможно. Вы можете закрыть страницу.': 'BullConvert cannot be used without consent. You may close the page.',
  '🔒 Файлы конвертируются на вашем устройстве и никуда не загружаются. ': '🔒 Files are converted on your device and never uploaded. ',
  'Заполнить бланк': 'Fill a form', 'Сравнить': 'Compare', 'Скан документов': 'Scan documents', '✍ Нарисовать подпись': '✍ Draw signature',
  '📐 Выровнять лист': '📐 Straighten page', '✔ Выпрямить лист': '✔ Straighten now', '🌐 Перевести': '🌐 Translate', 'По имени ↓': 'By name ↓',
  'Имя результата': 'Output file name', 'Скачать отчёт (HTML)': 'Download report (HTML)', 'Было': 'Before', 'Стало': 'After', 'Выбрать файл': 'Choose file',
  'Заменить': 'Replace', 'Собрать PDF': 'Build PDF', 'Поставить': 'Place', 'Отмена': 'Cancel',
  'Моя сохранённая подпись': 'My saved signature', 'запомнить на этом устройстве': 'remember on this device', 'Толщина': 'Thickness',
  'Чертежи DXF': 'DXF drawings', 'DOCX по ГОСТ (поля, шрифт 14, интервал 1,5)': 'DOCX per GOST (margins, 14 pt, 1.5 spacing)',
  'найти и выпрямить лист': 'find and straighten the page', 'чёрно-белый скан (без теней)': 'black & white scan (no shadows)',
  'распознать текст (PDF с поиском)': 'recognize text (searchable PDF)', 'закрепить (поля больше нельзя изменить)': 'flatten (fields can no longer be changed)',
  'Тексты совпадают.': 'The texts are identical.', 'Формулы…': 'Formulas…', 'Оформление по ГОСТ…': 'Applying GOST formatting…', 'Разбор чертежа…': 'Reading drawing…',
  'Лист найден — поправьте углы, если нужно, и нажмите «Выпрямить лист».': 'Page found — adjust the corners if needed and press “Straighten now”.',
  'Лист не найден автоматически — перетащите углы на края листа.': 'Page not found automatically — drag the corners to the page edges.',
  'Выпрямляю…': 'Straightening…', 'Перевод: Переводчик браузера не отвечает — перевод работает в Google Chrome 138+ на компьютере.': 'Translation: the browser translator does not respond — translation works in Google Chrome 138+ on a computer.', 'Перевод: подготовка…': 'Translating: preparing…', 'Загрузка словаря для перевода (один раз)…': 'Downloading the translation dictionary (once)…',
  '⚠ Этот браузер не умеет переводить сам. Нужен Google Chrome 138+ на компьютере (перевод идёт на устройстве, без интернета).': '⚠ This browser cannot translate on its own. Google Chrome 138+ on a computer is needed (translation runs on the device, offline).',
  '⚠ без КОМПАС: нарисовано в браузере': '⚠ without KOMPAS: drawn in the browser', '⚠ диаграммы и картинки листа не перенесены': '⚠ sheet charts and pictures were not transferred', 'Нажмите на страницу, куда поставить подпись. Потом её можно двигать.': 'Tap the page where the signature should go. You can move it afterwards.',
  // старые Word/PowerPoint
  'Старый Word и PowerPoint': 'Old Word & PowerPoint', 'Чтение старого формата Office…': 'Reading old Office format…', 'Чтение RTF…': 'Reading RTF…', 'Чтение ODT…': 'Reading ODT…', 'Сохранение DOCX…': 'Saving DOCX…',
  'Office не ответил — конвертирую в браузере…': 'Office did not respond — converting in the browser…',
  '⚠ без Office: оформление упрощённое': '⚠ without Office: simplified layout', 'слайды в ZIP': 'slides in ZIP',
  'Конвертация через Microsoft Word…': 'Converting with Microsoft Word…', 'Конвертация через Microsoft PowerPoint…': 'Converting with Microsoft PowerPoint…',
};

// те же надписи без значка в начале («✏ Редактировать текст» → «Редактировать текст»)
for (const k of Object.keys(I18N_EN)) {
  const bare = (t) => t.replace(/^[^\p{L}\p{N}#«“(,.]+/u, '');
  const b = bare(k);
  if (b && b !== k && !(b in I18N_EN)) I18N_EN[b] = bare(I18N_EN[k]);
}

// Шаблоны с числами и вставками
const I18N_RULES = [
  [/^(\d+(?:[.,]\d+)?) (Б|КБ|МБ|ГБ)$/, (m, n, u) => `${n} ${{ 'Б': 'B', 'КБ': 'KB', 'МБ': 'MB', 'ГБ': 'GB' }[u]}`],
  [/^Конвертация (\d+) из (\d+)$/, 'Converting $1 of $2'], [/^Готово (\d+) из (\d+)$/, 'Done $1 of $2'], [/^ошибок (\d+)$/, 'errors: $1'],
  [/^Ошибок: (\d+) — подробности в списке$/, 'Errors: $1 — see the list for details'], [/^1 файл$/, '1 file'], [/^(\d+) файл(?:а|ов)?$/, '$1 files'],
  [/^Файлов: (\d+)$/, 'Files: $1'], [/^ещё (\d+)$/, '$1 more'], [/^готово: (\d+)$/, 'done: $1'],
  [/^Ошибка: (.*)$/, 'Error: $1'], [/^определён как (\S+)$/, 'detected as $1'],
  [/^Страница (\d+) из (\d+)…$/, 'Page $1 of $2…'], [/^Кадр (\d+) из (\d+)…$/, 'Frame $1 of $2…'],
  [/^Распознавание текста: страница (\d+) из (\d+)…$/, 'Recognizing text: page $1 of $2…'],
  [/^(\d+) стр\.$/, '$1 pages'], [/^(\d+) кадров$/, '$1 frames'], [/^(\d+) лист\(ов\)$/, '$1 sheet(s)'],
  [/^стр\. (\d+) из (\d+)$/, 'page $1 of $2'], [/^Итог: (\d+) × (\d+) px(.*)$/, 'Result: $1 × $2 px$3'],
  [/^✂ Обрезка (.*)$/, '✂ Trim $1'], [/^Обрезка (.*)$/, 'Trim $1'], [/^Переведено \((.*)\)$/, 'Translated ($1)'], [/^Слайд (\d+) из (\d+)…$/, 'Slide $1 of $2…'], [/^Слайдов: (\d+)$/, 'Slides: $1'],
  [/^Загрузка шрифта (\w+)…$/, 'Loading font $1…'], [/^Скачиваю шрифты документов: (\d+) из (\d+)…$/, 'Downloading document fonts: $1 of $2…'],
  [/^Надписи и рисунки поверх текста…$/, 'Placing text boxes and floating pictures…'],
  [/^ℹ Word не ответил — PDF собран в BullConvert$/, 'ℹ Word did not respond — PDF made by BullConvert'],
  [/^распознано стр\.: (\d+)$/, 'pages recognized: $1'],
  [/^Перевод: (\d+) из (\d+)…$/, 'Translating: $1 of $2…'], [/^Загрузка словаря: (\d+)%$/, 'Downloading dictionary: $1%'],
  [/^Страница (\d+) из (\d+): (.*)$/, 'Page $1 of $2: $3'], [/^Изменений: удалено (\d+), добавлено (\d+)\.$/, 'Changes: $1 removed, $2 added.'],
  [/^Полей: (\d+)$/, 'Fields: $1'], [/^Лист «(.*)»…$/, 'Sheet “$1”…'], [/^Создание PDF: готово (\d+) из (\d+) частей…$/, 'Making PDF: $1 of $2 parts done…'], [/^Создание PDF…$/, 'Making PDF…'], [/^Сборка PDF…$/, 'Assembling PDF…'], [/^Распознавание таблицы: страница (\d+) из (\d+)…$/, 'Recognizing table: page $1 of $2…'],
  [/^🌐 Переведено \((.*)\)$/, '🌐 Translated ($1)'], [/^Готово \((.*)\)\.$/, 'Done ($1).'], [/^Рисунки и формулы: (\d+)…$/, 'Pictures and formulas: $1…'],
  [/^(\d+) из (\d+): (.*) — (.*)$/, '$1 of $2: $3 — $4'], [/^Добавляю (\d+) из (\d+): (.*)$/, 'Adding $1 of $2: $3'],
  [/^⚠ не перенесено картинок: (\d+) \(формат EMF\/WMF\)$/, '⚠ images not transferred: $1 (EMF/WMF format)'],
  [/^⚠ не нарисовано (.*)$/, (m, x) => '⚠ not drawn: ' + x.replace('диаграмм', 'charts').replace('картинок', 'images')], [/^(\d+) стр\. в ZIP$/, '$1 pages in ZIP'],
];

const I18N_SKIP = '.name, .m-name, .t-name, .h-info b, #editTitle, #imgTitle, #mediaTitle, #editArea, .notranslate, script, style, code, .pv-text-in';

let LANG = (() => {
  try { const s = localStorage.getItem('bcLang'); if (s) return s; } catch { /* нет доступа */ }
  return /^ru|^uk|^be|^kk/i.test(navigator.language || 'ru') ? 'ru' : 'en';
})();

function trPiece(t) {
  if (I18N_EN[t]) return I18N_EN[t];
  for (const [re, rep] of I18N_RULES) if (re.test(t)) return t.replace(re, rep);
  return null;
}

/** перевод строки: целиком, иначе по частям, разделённым « · » */
function trText(s) {
  const t = s.trim();
  if (!t || !/[А-Яа-яЁё]/.test(t)) return null;
  let out = trPiece(t);
  if (out == null && t.includes(' · ')) {
    const parts = t.split(' · ').map((p) => trPiece(p) ?? p);
    out = parts.join(' · ');
    if (out === t) out = null;
  }
  return out == null ? null : s.replace(t, out);
}

function trNode(node) {
  if (node.nodeType === 3) {
    const p = node.parentElement;
    if (!p || p.closest(I18N_SKIP)) return;
    if (node.__bcEn !== undefined && node.data === node.__bcEn) return; // уже переведено нами
    const en = trText(node.data);
    if (en != null) { node.__bcRu = node.data; node.__bcEn = en; node.data = en; }
    return;
  }
  if (node.nodeType !== 1 || node.closest(I18N_SKIP)) return;
  for (const a of ['title', 'placeholder', 'aria-label']) {
    const v = node.getAttribute(a);
    if (!v) continue;
    const en = trText(v);
    if (en != null) { node.__bcAttrs = node.__bcAttrs || {}; node.__bcAttrs[a] = v; node.setAttribute(a, en); }
  }
  for (const o of node.querySelectorAll('option')) { const en = trText(o.text); if (en != null) { o.__bcRu = o.text; o.text = en; } }
  const walker = document.createTreeWalker(node, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
  let n = walker.nextNode();
  while (n) {
    if (n.nodeType === 3) trNode(n);
    else if (n !== node && n.attributes) for (const a of ['title', 'placeholder', 'aria-label']) {
      const v = n.getAttribute(a);
      const en = v && trText(v);
      if (en) { n.__bcAttrs = n.__bcAttrs || {}; n.__bcAttrs[a] = v; n.setAttribute(a, en); }
    }
    n = walker.nextNode();
  }
}

function restoreRu(root) {
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
  let n = walker.currentNode;
  while (n) {
    if (n.nodeType === 3 && n.__bcRu !== undefined && n.data === n.__bcEn) n.data = n.__bcRu;
    if (n.nodeType === 1) {
      if (n.__bcAttrs) for (const [a, v] of Object.entries(n.__bcAttrs)) n.setAttribute(a, v);
      if (n.tagName === 'OPTION' && n.__bcRu) n.text = n.__bcRu;
    }
    n = walker.nextNode();
  }
}

let i18nObserver = null;
function applyLang() {
  document.documentElement.lang = LANG;
  const btn = document.getElementById('langBtn');
  if (btn) btn.textContent = LANG === 'en' ? 'RU' : 'EN';
  if (LANG === 'en') {
    trNode(document.body);
    if (!i18nObserver) {
      i18nObserver = new MutationObserver((muts) => {
        if (LANG !== 'en') return;
        for (const m of muts) {
          if (m.type === 'characterData') trNode(m.target);
          else m.addedNodes.forEach(trNode);
        }
      });
      i18nObserver.observe(document.body, { childList: true, subtree: true, characterData: true });
    }
  } else {
    restoreRu(document.body);
  }
}

document.addEventListener('DOMContentLoaded', () => {
  applyLang();
  document.getElementById('langBtn').onclick = () => {
    LANG = LANG === 'en' ? 'ru' : 'en';
    try { localStorage.setItem('bcLang', LANG); } catch { /* приватный режим */ }
    applyLang();
  };
});
