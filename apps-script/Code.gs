/**
 * Urban Auto: заявки з лендінгу PL-UA -> рядок у Google Sheet + картка в Telegram-групу.
 *
 * Розгортання (один раз):
 * 1. Створити Google Sheet -> Розширення -> Apps Script. Вставити цей файл замість Code.gs.
 * 2. Налаштування проєкту -> Властивості скрипту. Додати:
 *      TG_BOT_TOKEN = токен бота (з @BotFather)
 *      TG_CHAT_ID   = -5599343646  (група "Urban Auto — заявки")
 * 3. Вибрати функцію setup -> Виконати (дати дозволи). Створить аркуш "Заявки" з заголовками.
 * 4. Розгорнути -> Нове розгортання -> Веб-застосунок.
 *      Виконувати як: Я. Доступ: Усі. Скопіювати URL у WEBHOOK_URL (index.html).
 * 5. Після змін у коді: Керувати розгортаннями -> нова версія того самого розгортання (URL не зміниться).
 *
 * Секрети тільки у Властивостях скрипту, не в коді й не в репозиторії.
 */

const SHEET_NAME = 'Заявки';

// Порядок колонок відповідає таблиці з 04-dealtracker.md (A..AB)
const HEADERS = [
  'Код', 'Час заявки', 'Пріоритет', 'Авто', 'Бюджет', 'Старт', 'Локація',
  'Ім\'я', 'Телефон', 'Менеджер', 'Статус', 'Взято в роботу', 'Причина', 'Нотатка',
  'Вартість під ключ, $', 'Маржа, $', 'Дата угоди', 'deal_id',
  'fbclid', 'fbp', 'fbc', 'user_agent', 'page_url',
  'utm_source', 'utm_campaign', 'utm_term', 'utm_content', 'meta_events'
];

// Карта значень з 03-quizblock.md
const CAR = {suv: 'Кросовер / SUV', sedan: 'Седан', wagon_van: 'Універсал / Мінівен', sport: 'Купе / Спорт', ev_hybrid: 'Електро / Гібрид', undecided: 'Ще не визначився'};
const BUDGET = {lt_10k: 'До $10 000', '10_15k': '$10 000-15 000', '15_20k': '$15 000-20 000', '20_30k': '$20 000-30 000', gt_30k: 'Від $30 000'};
const START = {lt_1m: 'Протягом місяця', '1_3m': 'За 1-3 місяці', '3_6m': 'За 3-6 місяців', research: 'Поки порівнюю'};
const LOCATION = {waw: 'Варшава та область', pl: 'Інше місто Польщі', ua: 'Україна', other: 'Інша країна'};

/** Вебхук з лендінгу: POST, тіло - JSON-рядок (Content-Type: text/plain). */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (data.event !== 'lead_submitted') return out_('ignored');
    if (!isValidLead_(data)) return out_('invalid');

    const now = new Date();
    getSheet_().appendRow(buildRow_(data, now));   // рядок пишемо першим: заявка не губиться, навіть якщо Telegram недоступний
    sendCard_(data, now);
    return out_('ok');
  } catch (err) {
    console.error(err);
    return out_('error');
  } finally {
    lock.releaseLock();
  }
}

/** Ручна перевірка з'єднання з групою. Запускати вручну з редактора. */
function testConnection() {
  sendTelegram_('✅ Тест: бот підключено до групи заявок Urban Auto.');
}

/** Створити аркуш і заголовки, якщо їх ще немає. Запускати один раз вручну. */
function setup() {
  getSheet_();
}

function getSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function isValidLead_(d) {
  return /^UA-[2-9A-HJKMNP-Z]{4}$/.test(d.code || '')          // алфавіт коду без 0, 1, I, L, O
    && ['A', 'B', 'C'].indexOf(d.tier) !== -1
    && typeof d.name === 'string' && d.name.trim().length >= 2
    && /^\+\d{7,15}$/.test(d.phone || '');
}

function carText_(d) {
  return d.car_type === 'model' ? 'Модель: ' + (d.car_model || '') : (CAR[d.car_type] || '');
}

function buildRow_(d, now) {
  return [
    d.code,                       // A  Код
    now,                          // B  Час заявки (час сервера)
    d.tier,                       // C  Пріоритет
    carText_(d),                  // D  Авто
    BUDGET[d.budget] || '',       // E  Бюджет
    START[d.start] || '',         // F  Старт
    LOCATION[d.location] || '',   // G  Локація
    d.name.trim(),                // H  Ім'я
    d.phone,                      // I  Телефон (E.164)
    '',                           // J  Менеджер
    'Новий',                      // K  Статус
    '', '', '', '', '', '', '',   // L..R  Взято, Причина, Нотатка, Вартість, Маржа, Дата угоди, deal_id
    d.fbclid || '',               // S  fbclid
    d.fbp || '',                  // T  fbp
    d.fbc || '',                  // U  fbc
    d.ua || '',                   // V  user_agent
    d.page_url || '',             // W  page_url
    d.utm_source || '',           // X  utm_source
    d.utm_campaign || '',         // Y  utm_campaign
    d.utm_term || '',             // Z  utm_term (адсет)
    d.utm_content || '',          // AA utm_content (креатив)
    ''                            // AB meta_events
  ];
}

function sendCard_(d, now) {
  const text = [
    '🔔 Нова заявка з лендінгу PL-UA',
    '',
    '🚗 ' + carText_(d),
    '💰 Бюджет: ' + (BUDGET[d.budget] || '-'),
    '📅 Старт: ' + (START[d.start] || '-'),
    '📍 Локація: ' + (LOCATION[d.location] || '-'),
    '🏷 Пріоритет: ' + d.tier,
    '',
    '👤 Ім\'я: ' + d.name.trim(),
    '📱 Телефон: ' + d.phone,
    '',
    'Код: ' + d.code,
    'Лендінг PL-UA · ' + Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd.MM, HH:mm')
  ].join('\n');
  sendTelegram_(text);
}

/** Помилка Telegram не зупиняє скрипт: рядок у таблиці вже записано. */
function sendTelegram_(text) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('TG_BOT_TOKEN');
  const chatId = props.getProperty('TG_CHAT_ID');
  if (!token || !chatId) {
    console.warn('TG_BOT_TOKEN або TG_CHAT_ID не задано у Властивостях скрипту');
    return;
  }
  try {
    const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({chat_id: chatId, text: text, disable_web_page_preview: true}),
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) console.error('Telegram: ' + res.getResponseCode() + ' ' + res.getContentText());
  } catch (err) {
    console.error('Telegram: ' + err);
  }
}

function out_(text) {
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.TEXT);
}
