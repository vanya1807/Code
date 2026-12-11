/**
 * АВТОПРОТОКОЛ: засідання групи забезпечення освітньої програми (група 3)
 *
 * Транскрипт (.docx / .vtt / .txt / Google Doc від Tactiq) АБО аудіозапис (.mp3 тощо) у папці Google Drive
 *   → Gemini (безкоштовний ключ) витягує структуру протоколу
 *   → копія Google Doc-шаблону з заповненими полями → папка «Протоколи»
 *   → доступ «коментувач» учасникам + лист Gmail з посиланням
 *   → повідомлення в Telegram кожному учаснику (і/або в групу)
 *
 * Секрети: Налаштування проєкту → Властивості скрипту:
 *   GEMINI_API_KEY          – ключ з https://aistudio.google.com/apikey
 *   TELEGRAM_BOT_TOKEN      – токен від @BotFather
 *   TELEGRAM_GROUP_CHAT_ID  – (необов'язково) id Telegram-групи
 *
 * Сервіси: «Служби» (+) → Drive API — лише якщо транскрипти будуть у .docx.
 * Перший запуск: installEverything().
 */

const CONFIG = {
  // ID папок/файлів заповнює installEverything() у властивостях скрипту.
  // INBOX порожній → скрипт сам шукає папку «Tactiq Transcription».
  INBOX_FOLDER_ID: '',
  PROCESSED_FOLDER_ID: '',
  OUTPUT_FOLDER_ID: '',
  TEMPLATE_DOC_ID: '',
  PARTICIPANTS_SHEET_ID: '',
  TACTIQ_FOLDER_NAME: 'Tactiq Transcription',

  GROUP_NAME: 'групи забезпечення освітньої програми',
  TZ: 'Europe/Kiev',
  // Моделі Gemini по черзі: якщо перша перевантажена, береться наступна
  GEMINI_MODELS: ['gemini-flash-lite-latest', 'gemini-3.8-flash', 'gemini-flash-latest'],
  SHARE_ROLE: 'commenter',          // 'commenter' або 'viewer'
  LINK_FALLBACK: true,              // якщо email не Google-акаунт → доступ за посиланням (коментування)
  SEND_TO: 'attendees',             // 'attendees' (хто є в транскрипті) або 'all' (вся група)
  REVIEW_DAYS: 2,                   // скільки днів на перегляд до підписання
  MAX_MEDIA_MB: 45,                 // ліміт аудіо/відео (MP3 64 кбіт/с ≈ 28 МБ за годину)
  NAME_FILTER: '',                  // напр. 'Група забезпечення' — обробляти лише файли, в назві яких є ці слова ('' = усі)
};
const START_ = Date.now(); // час старту запуску (ліміт Apps Script — 6 хв)
let LAST_DUP_KEY_ = null;

/* ===================== ЗАПУСК ===================== */

const ID_KEYS_ = ['INBOX_FOLDER_ID', 'PROCESSED_FOLDER_ID', 'OUTPUT_FOLDER_ID',
  'TEMPLATE_DOC_ID', 'PARTICIPANTS_SHEET_ID', 'GROUP_NAME', 'NAME_FILTER'];

/** Підтягує ID та налаштування з властивостей скрипту. Повертає false, якщо папки Tactiq ще немає. */
function loadIds_() {
  const props = PropertiesService.getScriptProperties();
  ID_KEYS_.forEach(k => { const v = props.getProperty(k); if (v) CONFIG[k] = v; });
  if (!CONFIG.INBOX_FOLDER_ID) {
    const it = DriveApp.getFoldersByName(CONFIG.TACTIQ_FOLDER_NAME);
    if (!it.hasNext()) return false;
    CONFIG.INBOX_FOLDER_ID = it.next().getId();
  }
  return true;
}

/**
 * Запустіть ОДИН раз: створює папки «Автопротокол ОП / Протоколи / Оброблені»,
 * шаблон протоколу, таблицю учасників, зберігає їхні ID і вмикає тригер.
 * Повторний запуск нічого не дублює.
 */
function installEverything() {
  const props = PropertiesService.getScriptProperties();
  const has = k => {
    const v = props.getProperty(k);
    if (!v) return false;
    try { DriveApp.getFileById(v); return true; } catch (e) {}
    try { DriveApp.getFolderById(v); return true; } catch (e) {}
    return false;
  };

  let root;
  if (has('ROOT_FOLDER_ID')) root = DriveApp.getFolderById(props.getProperty('ROOT_FOLDER_ID'));
  else { root = DriveApp.createFolder('Автопротокол ОП'); props.setProperty('ROOT_FOLDER_ID', root.getId()); }

  if (!has('OUTPUT_FOLDER_ID')) props.setProperty('OUTPUT_FOLDER_ID', root.createFolder('Протоколи').getId());
  if (!has('PROCESSED_FOLDER_ID')) props.setProperty('PROCESSED_FOLDER_ID', root.createFolder('Оброблені').getId());

  if (!has('TEMPLATE_DOC_ID')) {
    const doc = DocumentApp.create('Шаблон протоколу засідання групи забезпечення ОП');
    const b = doc.getBody();
    const C = DocumentApp.HorizontalAlignment.CENTER;
    const p0 = b.getParagraphs()[0];
    p0.setText('ПРОТОКОЛ № {{НОМЕР}}');
    p0.setAlignment(C);
    p0.editAsText().setBold(true).setFontSize(14);
    b.appendParagraph('засідання {{ГРУПА}}').setAlignment(C);
    b.appendParagraph('від {{ДАТА}}').setAlignment(C);
    b.appendParagraph('');
    b.appendParagraph('Головуючий (гарант ОП): {{ГОЛОВА}}');
    b.appendParagraph('Секретар: {{СЕКРЕТАР}}');
    b.appendParagraph('Присутні ({{ПРИСУТНІ_КІЛЬКІСТЬ}} осіб):');
    b.appendParagraph('{{ПРИСУТНІ}}');
    b.appendParagraph('');
    b.appendParagraph('ПОРЯДОК ДЕННИЙ:').editAsText().setBold(true);
    b.appendParagraph('{{ПОРЯДОК_ДЕННИЙ}}').editAsText().setBold(false);
    b.appendParagraph('');
    b.appendParagraph('ХІД ЗАСІДАННЯ:').editAsText().setBold(true);
    b.appendParagraph('{{ХІД_ЗАСІДАННЯ}}').editAsText().setBold(false);
    b.appendParagraph('');
    b.appendParagraph('Гарант освітньої програми    ____________    {{ГОЛОВА}}');
    b.appendParagraph('');
    b.appendParagraph('Секретар                     ____________    {{СЕКРЕТАР}}');
    doc.saveAndClose();
    DriveApp.getFileById(doc.getId()).moveTo(root);
    props.setProperty('TEMPLATE_DOC_ID', doc.getId());
  }

  if (!has('PARTICIPANTS_SHEET_ID')) {
    const ss = SpreadsheetApp.create('Учасники групи 3');
    const sh = ss.getSheets()[0];
    sh.getRange(1, 1, 1, 4).setValues([['ПІБ', 'Email', 'Telegram chat_id', 'Роль']]).setFontWeight('bold');
    sh.getRange('C:C').setNumberFormat('@');
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, 4, 220);
    DriveApp.getFileById(ss.getId()).moveTo(root);
    props.setProperty('PARTICIPANTS_SHEET_ID', ss.getId());
  }

  setup();
  console.log('Папка: ' + root.getUrl());
  console.log('Шаблон: ' + DocumentApp.openById(props.getProperty('TEMPLATE_DOC_ID')).getUrl());
  console.log('Учасники: ' + SpreadsheetApp.openById(props.getProperty('PARTICIPANTS_SHEET_ID')).getUrl());
}

/** Запустіть ОДИН раз вручну: створює тригер «кожні 10 хв». */
function setup() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'processNewTranscripts')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processNewTranscripts').timeBased().everyMinutes(1).create();
  console.log('Тригер створено.');
}

/** Головна функція: обробляє всі нові файли в папці «Транскрипти». */
function processNewTranscripts() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    const idsOk = loadIds_();
    try { linkTelegram_(); } catch (e) { console.warn('Telegram-прив\'язка: ' + e); }
    if (!idsOk) { console.log('Папки «' + CONFIG.TACTIQ_FOLDER_NAME + '» ще немає.'); return; }
    const inbox = DriveApp.getFolderById(CONFIG.INBOX_FOLDER_ID);
    const processed = DriveApp.getFolderById(CONFIG.PROCESSED_FOLDER_ID);
    const files = inbox.getFiles();
    while (files.hasNext()) {
      const f = files.next();
      if (Date.now() - START_ > 150000) break; // решту файлів — у наступному запуску
      if (f.getName().startsWith('ПОМИЛКА_')) continue;
      if (CONFIG.NAME_FILTER &&
          !f.getName().toLowerCase().includes(CONFIG.NAME_FILTER.toLowerCase())) continue;
      try {
        processFile_(f);
        f.moveTo(processed);
      } catch (e) {
        console.error(e.stack || e);
        if (e.retryable) continue;
        f.setName('ПОМИЛКА_' + f.getName());
        MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
          'Автопротокол: помилка обробки ' + f.getName(), String(e.stack || e));
      }
    }
  } finally {
    lock.releaseLock();
  }
}

/* ===================== ОБРОБКА ===================== */

function processFile_(file) {
  LAST_DUP_KEY_ = null;
  let transcript = '';
  let mediaPart = null;
  if (mediaMime_(file)) {
    mediaPart = uploadToGemini_(file);           // аудіо/відео → Gemini слухає запис сам
  } else {
    transcript = readTranscript_(file);
    if (!transcript || transcript.length < 50) throw new Error('Порожній або нечитабельний транскрипт');
    if (isDuplicate_(transcript)) { console.log('Дублікат, пропускаю: ' + file.getName()); return; }
    LAST_DUP_KEY_ = dupKey_(transcript);
  }

  const people = readParticipants_();
  const data = callGemini_(transcript, people, mediaPart);

  // Номер і дата
  const props = PropertiesService.getScriptProperties();
  const number = data.number || String(Number(props.getProperty('PROTOCOL_COUNTER') || 0) + 1);
  if (!data.number) props.setProperty('PROTOCOL_COUNTER', number);
  const tz = CONFIG.TZ;
  const date = data.date || Utilities.formatDate(file.getDateCreated(), tz, 'dd.MM.yyyy');
  const deadline = Utilities.formatDate(new Date(Date.now() + CONFIG.REVIEW_DAYS * 864e5), tz, 'dd.MM.yyyy');

  // Документ за шаблоном
  const title = `Протокол №${number} засідання групи забезпечення ОП від ${date} (проєкт)`;
  const docFile = DriveApp.getFileById(CONFIG.TEMPLATE_DOC_ID)
    .makeCopy(title, DriveApp.getFolderById(CONFIG.OUTPUT_FOLDER_ID));
  const doc = DocumentApp.openById(docFile.getId());
  const body = doc.getBody();

  const simple = {
    '{{НОМЕР}}': number,
    '{{ДАТА}}': date,
    '{{ГРУПА}}': CONFIG.GROUP_NAME,
    '{{ГОЛОВА}}': data.chair || '________________',
    '{{СЕКРЕТАР}}': data.secretary || '________________',
    '{{ПРИСУТНІ_КІЛЬКІСТЬ}}': String((data.present || []).length),
  };
  Object.keys(simple).forEach(k => body.replaceText(esc_(k), simple[k]));

  replaceWithBlock_(body, '{{ПРИСУТНІ}}',
    (data.present || []).map((n, i) => ({ text: `${i + 1}. ${n}` })));
  replaceWithBlock_(body, '{{ПОРЯДОК_ДЕННИЙ}}',
    (data.agenda || []).map((a, i) => ({ text: `${i + 1}. ${a}` })));

  const course = [];
  (data.items || []).forEach((it, i) => {
    course.push({ text: `${i + 1}. ${it.title || ''}`, bold: true });
    if (it.heard) course.push({ text: `СЛУХАЛИ: ${it.heard}` });
    if (it.speakers) course.push({ text: `ВИСТУПИЛИ: ${it.speakers}` });
    if (it.decided) course.push({ text: `УХВАЛИЛИ: ${it.decided}` });
    course.push({ text: '' });
  });
  replaceWithBlock_(body, '{{ХІД_ЗАСІДАННЯ}}', course);
  doc.saveAndClose();

  // Кому надсилати
  let recipients = people;
  if (CONFIG.SEND_TO === 'attendees') {
    const hay = (transcript + ' ' + (data.present || []).join(' ')).toLowerCase();
    const matched = people.filter(p => hay.includes(p.name.split(/\s+/)[0].toLowerCase()));
    if (matched.length) recipients = matched;
  }

  // Доступ
  let linkFallbackUsed = false;
  recipients.forEach(p => {
    if (!p.email) return;
    try {
      CONFIG.SHARE_ROLE === 'viewer' ? docFile.addViewer(p.email) : docFile.addCommenter(p.email);
    } catch (e) {
      linkFallbackUsed = true;
    }
  });
  if (linkFallbackUsed && CONFIG.LINK_FALLBACK) {
    docFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK,
      CONFIG.SHARE_ROLE === 'viewer' ? DriveApp.Permission.VIEW : DriveApp.Permission.COMMENT);
  }
  const url = docFile.getUrl();

  // Лист + Telegram
  const subject = `На погодження: ${title}`;
  recipients.forEach(p => {
    if (p.email) {
      const html =
        `<p>Шановна/шановний ${p.name}!</p>` +
        `<p>Сформовано проєкт протоколу засідання (${CONFIG.GROUP_NAME}) від ${date}.</p>` +
        `<p><a href="${url}"><b>Відкрити протокол</b></a></p>` +
        `<p>Прошу переглянути та залишити зауваження коментарями <b>до ${deadline}</b>, ` +
        `після чого протокол буде передано на підписання.</p>` + tgInviteHtml_(p);
      GmailApp.sendEmail(p.email, subject,
        `Проєкт протоколу: ${url}\nПрошу переглянути до ${deadline}.`,
        { htmlBody: html, name: 'Група забезпечення ОП' });
      // Telegram ще не підключено → запам'ятати протокол, щоб надіслати його при підключенні
      if (!p.chatId) props.setProperty('PENDING_TG_' + tgCode_(p.email),
        JSON.stringify({ number: number, date: date, deadline: deadline, url: url }));
    }
    if (p.chatId) {
      tgSend_(p.chatId,
        `📄 <b>${htmlEsc_(p.name)}</b>, на вашу пошту ${htmlEsc_(p.email || '')} надіслано лист ` +
        `з проєктом протоколу №${number} від ${date}.\n` +
        `Прошу переглянути до <b>${deadline}</b> перед підписанням.\n${url}`);
    }
  });

  const groupChat = props.getProperty('TELEGRAM_GROUP_CHAT_ID');
  if (groupChat) {
    tgSend_(groupChat,
      `📄 Проєкт протоколу №${number} від ${date} надіслано учасникам на пошту ` +
      `(${recipients.length} ос.). Термін перегляду — до <b>${deadline}</b>.\n${url}`);
  }
  if (LAST_DUP_KEY_) { markProcessed_(LAST_DUP_KEY_); LAST_DUP_KEY_ = null; }
  console.log(`Готово: ${title} → ${url}`);
}

/* ===================== ТРАНСКРИПТ ===================== */

function readTranscript_(file) {
  const name = file.getName().toLowerCase();
  const blob = file.getBlob();

  if (name.endsWith('.docx') || file.getMimeType() === MimeType.MICROSOFT_WORD) {
    const tmp = Drive.Files.create(
      { name: 'tmp_' + file.getName(), mimeType: MimeType.GOOGLE_DOCS }, blob);
    try {
      return DocumentApp.openById(tmp.id).getBody().getText();
    } finally {
      DriveApp.getFileById(tmp.id).setTrashed(true);
    }
  }
  if (file.getMimeType() === MimeType.GOOGLE_DOCS) {
    try {
      return DocumentApp.openById(file.getId()).getBody().getText();
    } catch (e) {
      // запасний шлях: експорт Google Doc у текст через Drive API
      const r = UrlFetchApp.fetch(
        `https://www.googleapis.com/drive/v3/files/${file.getId()}/export?mimeType=text/plain`,
        { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
      if (r.getResponseCode() !== 200) throw new Error('Не вдалося прочитати документ: ' + r.getContentText().slice(0, 300));
      return r.getContentText('UTF-8');
    }
  }

  let text = blob.getDataAsString('UTF-8');
  if (name.endsWith('.vtt')) text = cleanVtt_(text);
  return text;
}

/** Teams VTT: "<v Іваненко І.І.>текст</v>" → "Іваненко І.І.: текст" */
function cleanVtt_(vtt) {
  const out = [];
  let last = '';
  vtt.split(/\r?\n/).forEach(line => {
    line = line.trim();
    if (!line || line === 'WEBVTT' || line.includes('-->') || /^[0-9a-f-]+\/\d+-\d+$/i.test(line) || /^\d+$/.test(line)) return;
    const m = line.match(/^<v ([^>]+)>(.*?)(<\/v>)?$/);
    if (m) {
      const speaker = m[1].trim();
      if (speaker === last && out.length) out[out.length - 1] += ' ' + m[2];
      else out.push(`${speaker}: ${m[2]}`);
      last = speaker;
    } else {
      out.push(line.replace(/<[^>]+>/g, ''));
    }
  });
  return out.join('\n');
}

/* ===================== GEMINI ===================== */

function geminiKey_() {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('Не задано GEMINI_API_KEY у властивостях скрипту');
  return key;
}

/** Повертає MIME для аудіо/відео або null, якщо це текстовий транскрипт. */
function mediaMime_(file) {
  const ext = (file.getName().toLowerCase().match(/\.([a-z0-9]+)$/) || [])[1];
  const map = {
    mp3: 'audio/mp3', wav: 'audio/wav', ogg: 'audio/ogg', aac: 'audio/aac',
    flac: 'audio/flac', m4a: 'audio/mp4', mp4: 'video/mp4', webm: 'video/webm', mov: 'video/mov',
  };
  if (map[ext]) return map[ext];
  if (ext === 'mkv') throw new Error('Формат MKV не підтримується Gemini. Записуйте в MP3 (див. інструкцію OBS).');
  return null;
}

/** Завантажує аудіо/відео у Gemini Files API, повертає part для запиту. */
function uploadToGemini_(file) {
  const key = geminiKey_();
  const mime = mediaMime_(file);
  const sizeMb = file.getSize() / 1048576;
  if (sizeMb > CONFIG.MAX_MEDIA_MB) {
    throw new Error(`Файл ${sizeMb.toFixed(1)} МБ завеликий (ліміт ${CONFIG.MAX_MEDIA_MB} МБ). ` +
      'Записуйте лише звук у MP3 64 кбіт/с.');
  }
  const bytes = file.getBlob().getBytes();

  const start = UrlFetchApp.fetch(
    `https://generativelanguage.googleapis.com/upload/v1beta/files?key=${key}`, {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      headers: {
        'X-Goog-Upload-Protocol': 'resumable',
        'X-Goog-Upload-Command': 'start',
        'X-Goog-Upload-Header-Content-Length': String(bytes.length),
        'X-Goog-Upload-Header-Content-Type': mime,
      },
      payload: JSON.stringify({ file: { display_name: file.getName() } }),
    });
  const headers = start.getAllHeaders();
  const urlKey = Object.keys(headers).find(k => k.toLowerCase() === 'x-goog-upload-url');
  if (!urlKey) throw new Error('Gemini upload start: ' + start.getResponseCode() + ' ' + start.getContentText());

  const up = UrlFetchApp.fetch(headers[urlKey], {
    method: 'post',
    contentType: mime,
    muteHttpExceptions: true,
    headers: { 'X-Goog-Upload-Offset': '0', 'X-Goog-Upload-Command': 'upload, finalize' },
    payload: bytes,
  });
  let f = JSON.parse(up.getContentText()).file;
  if (!f) throw new Error('Gemini upload: ' + up.getContentText());

  for (let i = 0; i < 40 && f.state === 'PROCESSING'; i++) {
    Utilities.sleep(5000);
    f = JSON.parse(UrlFetchApp.fetch(
      `https://generativelanguage.googleapis.com/v1beta/${f.name}?key=${key}`).getContentText());
  }
  if (f.state !== 'ACTIVE') throw new Error('Gemini не обробив файл, стан: ' + f.state);
  return { file_data: { mime_type: f.mimeType || mime, file_uri: f.uri } };
}

function callGemini_(transcript, people, mediaPart) {
  const key = geminiKey_();

  const roster = people.map(p => `${p.name}${p.role ? ' (' + p.role + ')' : ''}`).join('; ');
  const source = mediaPart
    ? 'Прослухай аудіозапис онлайн-засідання (мова — українська). Визначай промовців за тим, як вони себе називають або як до них звертаються.'
    : 'Прочитай транскрипт онлайн-засідання в Microsoft Teams.';
  const prompt =
`Ти секретар засідання групи забезпечення освітньої програми у ЗВО України.
${source}
На цій основі склади зміст офіційного протоколу українською мовою, діловим стилем.
Імена учасників бери ЛИШЕ з транскрипту — точно так, як вони підписані в Teams (ім'я перед двокрапкою на початку репліки).
Не додавай людей, яких немає в транскрипті, і не підставляй імена з інших джерел.
Присутні — усі, хто говорив у транскрипті. Головуючий — той, хто відкриває та веде засідання. Секретар — лише якщо його названо.
Не вигадуй фактів: якщо чогось немає в транскрипті — залиш порожній рядок.
Поверни ЛИШЕ JSON такої структури:
{
  "number": "номер протоколу, якщо названо, інакше \\"\\"",
  "date": "дата засідання ДД.ММ.РРРР, якщо названо, інакше \\"\\"",
  "chair": "ПІБ головуючого",
  "secretary": "ПІБ секретаря",
  "present": ["ПІБ присутніх"],
  "agenda": ["питання порядку денного"],
  "items": [
    {"title": "питання", "heard": "кого слухали і суть доповіді",
     "speakers": "хто виступив і що запропонував", "decided": "ухвалене рішення"}
  ]
}` + (mediaPart ? '' : `

ТРАНСКРИПТ:
${transcript.slice(0, 800000)}`);

  const parts = mediaPart ? [mediaPart, { text: prompt }] : [{ text: prompt }];

  let res = null;
  outer:
  for (let round = 1; round <= 3; round++) {
    for (const model of CONFIG.GEMINI_MODELS) {
      if (Date.now() - START_ > 200000) break outer; // не ризикуємо таймаутом
      res = UrlFetchApp.fetch(
        `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${key}`,
        {
          method: 'post',
          contentType: 'application/json',
          muteHttpExceptions: true,
          payload: JSON.stringify({
            contents: [{ role: 'user', parts: parts }],
            generationConfig: { responseMimeType: 'application/json', temperature: 0.2 },
          }),
        });
      const code = res.getResponseCode();
      if (code === 200) { console.log('Gemini: ' + model); break outer; }
      if (![404, 429, 500, 503].includes(code)) {
        throw new Error('Gemini API ' + code + ': ' + res.getContentText().slice(0, 1000));
      }
      console.warn('Gemini ' + model + ' → ' + code + ', пробую наступну модель');
    }
    if (round < 3) Utilities.sleep(8000 * round);
  }
  if (!res || res.getResponseCode() !== 200) {
    const err = new Error('Gemini тимчасово недоступний, повторю під час наступного запуску');
    err.retryable = true;
    throw err;
  }
  const raw = JSON.parse(res.getContentText()).candidates[0].content.parts[0].text;
  return JSON.parse(raw.replace(/^```(?:json)?\s*|\s*```$/g, ''));
}

/* ===================== УЧАСНИКИ ===================== */

/** Таблиця: A – ПІБ, B – Email, C – Telegram chat_id, D – Роль. 1-й рядок – заголовки. */
function readParticipants_() {
  const rows = SpreadsheetApp.openById(CONFIG.PARTICIPANTS_SHEET_ID)
    .getSheets()[0].getDataRange().getValues().slice(1);
  return rows
    .map((r, i) => ({
      row: i + 2,
      name: String(r[0]).trim(),
      email: String(r[1]).trim(),
      chatId: String(r[2]).trim(),
      role: String(r[3] || '').trim(),
    }))
    .filter(p => p.name);
}

/* ===================== TELEGRAM ===================== */

function tgSend_(chatId, html) {
  const token = PropertiesService.getScriptProperties().getProperty('TELEGRAM_BOT_TOKEN');
  if (!token) return;
  const r = UrlFetchApp.fetch(`https://api.telegram.org/bot${token}/sendMessage`, {
    method: 'post',
    muteHttpExceptions: true,
    payload: { chat_id: chatId, text: html, parse_mode: 'HTML', disable_web_page_preview: 'true' },
  });
  if (r.getResponseCode() !== 200) console.warn('Telegram ' + chatId + ': ' + r.getContentText());
}

/**
 * Допоміжна: кожен учасник натискає Start у вашому боті (або бота додають у групу
 * й пишуть туди повідомлення) → запустіть цю функцію → у журналі будуть chat_id.
 */
function showTelegramChatIds() {
  const token = PropertiesService.getScriptProperties().getProperty('TELEGRAM_BOT_TOKEN');
  const res = JSON.parse(UrlFetchApp.fetch(`https://api.telegram.org/bot${token}/getUpdates`).getContentText());
  const seen = {};
  (res.result || []).forEach(u => {
    const m = u.message || u.my_chat_member || u.channel_post;
    if (!m || !m.chat || seen[m.chat.id]) return;
    seen[m.chat.id] = true;
    const c = m.chat;
    console.log(`${c.id}\t${c.type}\t${c.title || [c.first_name, c.last_name].join(' ')}\t@${c.username || ''}`);
  });
}

/** Тест без очікування тригера. */
function testRunNow() { processNewTranscripts(); }

/* ===================== УТИЛІТИ ===================== */

function replaceWithBlock_(body, placeholder, lines) {
  const found = body.findText(esc_(placeholder));
  if (!found) return;
  const para = found.getElement().getParent();
  if (para.getParent().getType() !== DocumentApp.ElementType.BODY_SECTION) {
    body.replaceText(esc_(placeholder), lines.map(l => l.text).join('\n'));
    return;
  }
  const idx = body.getChildIndex(para);
  if (!lines.length) lines = [{ text: '—' }];
  lines.forEach((l, i) => {
    const p = body.insertParagraph(idx + 1 + i, l.text);
    if (l.text) p.editAsText().setBold(!!l.bold);
  });
  para.removeFromParent();
}

function esc_(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
function htmlEsc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

/** Захист від дублікатів: ключ = початок транскрипту (Tactiq може надіслати ту саму зустріч кілька разів). */
function dupKey_(text) {
  const norm = text.replace(/\s+/g, ' ').trim().slice(0, 400);
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, norm, Utilities.Charset.UTF_8));
}
function isDuplicate_(text) {
  const seen = JSON.parse(PropertiesService.getScriptProperties().getProperty('PROCESSED_HASHES') || '[]');
  return seen.includes(dupKey_(text));
}
function markProcessed_(key) {
  const props = PropertiesService.getScriptProperties();
  const seen = JSON.parse(props.getProperty('PROCESSED_HASHES') || '[]');
  if (!seen.includes(key)) seen.push(key);
  props.setProperty('PROCESSED_HASHES', JSON.stringify(seen.slice(-100)));
}

/** Разова правка шаблону: прибирає блок «Відсутні». */
function updateTemplateV2() {
  loadIds_();
  const doc = DocumentApp.openById(CONFIG.TEMPLATE_DOC_ID);
  const body = doc.getBody();
  body.getParagraphs().forEach(p => {
    const t = p.getText().trim();
    if (t === 'Відсутні:' || t === '{{ВІДСУТНІ}}') p.removeFromParent();
  });
  doc.saveAndClose();
  console.log('Шаблон оновлено');
}

/* ===================== АВТОПРИВ'ЯЗКА TELEGRAM ===================== */

/** Код у посиланні на бота: 16 символів від пошти (сама пошта в посиланні не видна). */
function tgCode_(email) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(email).trim().toLowerCase())
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('').slice(0, 16);
}

/** Ім'я бота (без @), запам'ятовується після першого запиту. */
function botUsername_() {
  const props = PropertiesService.getScriptProperties();
  let u = props.getProperty('BOT_USERNAME');
  if (u) return u;
  const token = props.getProperty('TELEGRAM_BOT_TOKEN');
  if (!token) return '';
  const r = JSON.parse(UrlFetchApp.fetch(`https://api.telegram.org/bot${token}/getMe`).getContentText());
  u = (r.result && r.result.username) || '';
  if (u) props.setProperty('BOT_USERNAME', u);
  return u;
}

function tgLink_(p) {
  const u = botUsername_();
  return u && p.email ? `https://t.me/${u}?start=${tgCode_(p.email)}` : '';
}

/** Абзац для листа — лише тим, у кого ще немає chat_id. */
function tgInviteHtml_(p) {
  if (p.chatId) return '';
  const link = tgLink_(p);
  if (!link) return '';
  return `<p style="margin-top:16px">📲 Щоб отримувати сповіщення про нові протоколи в Telegram, ` +
    `один раз натисніть <a href="${link}"><b>Підключити Telegram</b></a> і потім «Start» у боті.</p>`;
}

/**
 * Щохвилини (із головного тригера): читає нові повідомлення бота.
 * «/start <код>» → записує chat_id у таблицю навпроти відповідної пошти.
 */
function linkTelegram_() {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('TELEGRAM_BOT_TOKEN');
  const sheetId = props.getProperty('PARTICIPANTS_SHEET_ID');
  if (!token || !sheetId) return;
  CONFIG.PARTICIPANTS_SHEET_ID = sheetId;
  const offset = Number(props.getProperty('TG_OFFSET') || 0);
  const res = JSON.parse(UrlFetchApp.fetch(
    `https://api.telegram.org/bot${token}/getUpdates?timeout=0&allowed_updates=%5B%22message%22%5D` +
    (offset ? `&offset=${offset}` : ''), { muteHttpExceptions: true }).getContentText());
  if (!res.ok || !res.result || !res.result.length) return;

  let people = null, sheet = null;
  res.result.forEach(u => {
    props.setProperty('TG_OFFSET', String(u.update_id + 1));
    const m = u.message;
    if (!m || !m.chat || m.chat.type !== 'private' || !m.text) return;
    const mt = m.text.trim().match(/^\/start(?:\s+([A-Za-z0-9_-]+))?/);
    if (!mt) return;
    if (!people) {
      people = readParticipants_();
      sheet = SpreadsheetApp.openById(sheetId).getSheets()[0];
    }
    const chatId = String(m.chat.id);
    const already = people.find(p => p.chatId === chatId);
    const p = mt[1] ? people.find(x => x.email && tgCode_(x.email) === mt[1]) : null;
    if (p) {
      sheet.getRange(p.row, 3).setValue(chatId);
      p.chatId = chatId;
      tgSend_(chatId, `✅ <b>${htmlEsc_(p.name)}</b>, Telegram підключено. ` +
        `Сюди надходитимуть сповіщення про нові протоколи групи.`);
      sendPendingProtocol_(p.email, chatId);
      console.log(`Telegram прив'язано: ${p.name} → ${chatId}`);
    } else if (already) {
      tgSend_(chatId, `✅ ${htmlEsc_(already.name)}, ваш Telegram уже підключено.`);
    } else {
      tgSend_(chatId, 'Не вдалося визначити вас. Відкрийте бота за посиланням ' +
        '«Підключити Telegram» з листа про протокол.');
    }
  });
}

/**
 * Запустіть вручну за потреби: надсилає на пошту посилання «Підключити Telegram»
 * усім учасникам, у яких у таблиці ще немає chat_id.
 */
function sendTelegramInvites() {
  loadIds_();
  readParticipants_().filter(p => p.email && !p.chatId).forEach(p => {
    const link = tgLink_(p);
    if (!link) return;
    GmailApp.sendEmail(p.email, 'Підключення сповіщень у Telegram',
      `Щоб отримувати сповіщення про протоколи, відкрийте: ${link} і натисніть Start.`,
      { name: 'Група забезпечення ОП',
        htmlBody: `<p>Шановна/шановний ${p.name}!</p>` +
          `<p>Щоб отримувати сповіщення про нові протоколи групи в Telegram, ` +
          `натисніть <a href="${link}"><b>Підключити Telegram</b></a> і потім «Start» у боті.</p>` });
    console.log('Запрошення: ' + p.email);
  });
}

/** Тест: показує в журналі особисті посилання «Підключити Telegram». */
function showTelegramLinks() {
  loadIds_();
  readParticipants_().forEach(p => console.log(`${p.name} | ${p.email} | chat_id: ${p.chatId || '—'} | ${tgLink_(p)}`));
}

/** При підключенні Telegram: надсилає останній протокол, який людина отримала лише на пошту. */
function sendPendingProtocol_(email, chatId) {
  const props = PropertiesService.getScriptProperties();
  const key = 'PENDING_TG_' + tgCode_(email);
  const raw = props.getProperty(key);
  if (!raw) return;
  const d = JSON.parse(raw);
  tgSend_(chatId,
    `📄 На вашу пошту ${htmlEsc_(email)} раніше надіслано лист ` +
    `з проєктом протоколу №${d.number} від ${d.date}.\n` +
    `Прошу переглянути до <b>${d.deadline}</b> перед підписанням.\n${d.url}`);
  props.deleteProperty(key);
}
