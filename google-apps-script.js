/**
 * Синхронизация приложения «Мои финансы» с Google Таблицей.
 * В коде НЕТ секретов: ключ хранится в «Свойствах скрипта» (SECRET_KEY).
 * Скрипт должен быть создан из самой таблицы: Расширения → Apps Script.
 *
 * Действие 'sync': сервер объединяет данные приложения с сохранёнными в таблице
 * по id (побеждает запись с более свежим updatedAt, удалённые помечены deleted)
 * и возвращает общий результат. Объединение идёт под блокировкой, поэтому
 * одновременные запросы с телефона и ПК не затирают друг друга.
 */

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('SECRET_KEY');
    // Любой запрос без точного совпадения ключа отклоняется
    if (!key || typeof req.secret !== 'string' || !safeEqual(req.secret, key)) {
      return out({ error: 'Доступ запрещён' });
    }
    if (req.action === 'sync' || req.action === 'push') return out(sync(req.data));
    if (req.action === 'pull') return out(sync(null));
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

// ---------- Объединение ----------
function mergeList(a, b) {
  const m = {};
  (a || []).concat(b || []).forEach(function (x) {
    if (!x || !x.id) return;
    const u = x.updatedAt || 1, o = m[x.id];
    if (!o || u > o.updatedAt) { x.updatedAt = u; m[x.id] = x; }
  });
  const lim = Date.now() - 1.55e10; // удалённые старше ~180 дней чистим
  return Object.keys(m).map(function (k) { return m[k]; })
    .filter(function (x) { return !(x.deleted && x.updatedAt < lim); });
}

function mergeData(a, b) {
  a = a || {}; b = b || {};
  const r = { v: 2, ops: mergeList(a.ops, b.ops), acc: mergeList(a.acc, b.acc) };
  const s = (b.setAt || 0) > (a.setAt || 0) ? b : a;
  const t = s.exp ? s : (a.exp ? a : b);
  r.exp = t.exp; r.inc = t.inc; r.kw = t.kw; r.setAt = t.setAt || 0;
  return r;
}

// ---------- Работа с листами ----------
function put(name, rows) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  if (rows.length) sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
}

function readData() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Резерв');
  if (!sh || sh.getLastRow() === 0) return null;
  const json = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(function (r) { return r[0]; }).join('');
  return JSON.parse(json);
}

function writeAll(d) {
  const ops = [['Дата', 'Тип', 'Категория', 'Сумма', 'Комментарий']].concat(
    d.ops.filter(function (o) { return !o.deleted; })
      .sort(function (x, y) { return String(x.d).localeCompare(String(y.d)); })
      .map(function (o) { return [o.d, o.t === 'i' ? 'Доход' : 'Расход', o.cat, o.a, o.c || '']; }));
  const acc = [['Название', 'Тип', 'Сумма', 'Ставка, %']].concat(
    d.acc.filter(function (a) { return !a.deleted; })
      .map(function (a) { return [a.n, a.t, a.a, a.r]; }));
  put('Операции', ops);
  put('Счета', acc);
  // Полная копия (с пометками об удалении) кусками по 40 000 символов
  const json = JSON.stringify(d), chunks = [];
  for (let i = 0; i < json.length; i += 40000) chunks.push([json.slice(i, i + 40000)]);
  put('Резерв', chunks);
}

function sync(client) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const merged = mergeData(readData(), client);
    if (client) writeAll(merged);
    return { ok: true, data: merged, saved: new Date().toISOString() };
  } finally {
    lock.releaseLock();
  }
}
