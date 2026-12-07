/**
 * Синхронизация приложения «Мои финансы» с Google Таблицей.
 * В коде НЕТ секретов: ключ хранится в «Свойствах скрипта» (SECRET_KEY).
 * Скрипт должен быть создан из самой таблицы: Расширения → Apps Script.
 */

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('SECRET_KEY');
    // Любой запрос без точного совпадения ключа отклоняется
    if (!key || typeof req.secret !== 'string' || !safeEqual(req.secret, key)) {
      return out({ error: 'Доступ запрещён' });
    }
    if (req.action === 'push') return out(push(req.data));
    if (req.action === 'pull') return out(pull());
    return out({ error: 'Неизвестное действие' });
  } catch (err) {
    return out({ error: 'Ошибка: ' + err.message });
  }
}

function doGet() {
  return out({ error: 'Только POST-запросы' });
}

function safeEqual(a, b) {
  if (a.length !== b.length) return false;
  let r = 0;
  for (let i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function put(name, rows) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  if (rows.length) sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
}

function push(d) {
  const ops = [['Дата', 'Тип', 'Категория', 'Сумма', 'Комментарий']]
    .concat((d.ops || []).map(o => [o.d, o.t === 'i' ? 'Доход' : 'Расход', o.cat, o.a, o.c || '']));
  const acc = [['Название', 'Тип', 'Сумма', 'Ставка, %']]
    .concat((d.acc || []).map(a => [a.n, a.t, a.a, a.r]));
  put('Операции', ops);
  put('Счета', acc);
  // Полная копия для загрузки обратно в приложение (кусками по 40 000 символов)
  const json = JSON.stringify(d), chunks = [];
  for (let i = 0; i < json.length; i += 40000) chunks.push([json.slice(i, i + 40000)]);
  put('Резерв', chunks);
  return { ok: true, saved: new Date().toISOString() };
}

function pull() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Резерв');
  if (!sh || sh.getLastRow() === 0) return { error: 'В таблице пока нет данных' };
  const json = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => r[0]).join('');
  return { ok: true, data: JSON.parse(json) };
}
