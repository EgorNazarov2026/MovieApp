/**
 * Movie App: связка Google Таблицы «Movie App» и приложения.
 * Читает все вкладки, меняет, добавляет и удаляет строки, загружает картинки
 * в папку «Movie App IMG» на Google Диске.
 *
 * Установка: Расширения > Apps Script, вставить этот код, Сохранить,
 * Развернуть > Новое развертывание > Тип «Веб-приложение»,
 * Выполнять от имени «Меня», Доступ «Все». Ссылку на веб-приложение
 * вписать в приложение (Настройки).
 */

var IMG_FOLDER_ID = '14klGLEbzdl8ceJxQI_CYMvBRl8P9BAB4'; // папка «Movie App IMG»
var FILM_KEY = 'ID фильма';

/* ---------- вход ---------- */

function doGet(e) {
  return out_({ ok: true, data: readAll_() });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var req = JSON.parse(e.postData.contents || '{}');
    checkKey_(req);
    var res = {};
    switch (req.action) {
      case 'update':     updateRow_(req.sheet, req.row, req.expect, req.values); break;
      case 'append':     appendRow_(req.sheet, req.values); break;
      case 'delete':     deleteRow_(req.sheet, req.row, req.expect); break;
      case 'newFilm':    res.id = newFilm_(req.values); break;
      case 'deleteFilm': deleteFilm_(req.id); break;
      case 'upload':     res.url = upload_(req.name, req.mime, req.data); break;
      default: throw new Error('Неизвестное действие: ' + req.action);
    }
    SpreadsheetApp.flush();
    res.ok = true;
    res.data = readAll_();
    return out_(res);
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- чтение ---------- */

function readAll_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var result = {};
  ss.getSheets().forEach(function (sh) {
    var range = sh.getDataRange();
    var values = range.getValues();
    if (!values.length) { result[sh.getName()] = { headers: [], rows: [] }; return; }
    var headers = values[0].map(function (h) { return String(h).trim(); });
    var rows = [];
    for (var i = 1; i < values.length; i++) {
      var r = values[i];
      if (r.every(function (c) { return c === '' || c === null; })) continue;
      var obj = { _row: i + 1 };
      headers.forEach(function (h, j) {
        if (!h) return;
        var v = r[j];
        if (v instanceof Date) v = Utilities.formatDate(v, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
        obj[h] = v;
      });
      rows.push(obj);
    }
    result[sh.getName()] = { headers: headers.filter(String), rows: rows };
  });
  return result;
}

/* ---------- запись ---------- */

function sheet_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('Нет вкладки «' + name + '»');
  return sh;
}

function headers_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
}

function guard_(sh, row, expect) {
  if (!row || row < 2) throw new Error('Неверная строка');
  if (expect === undefined || expect === null) return;
  var actual = sh.getRange(row, 1).getValue();
  if (String(actual) !== String(expect)) {
    throw new Error('Таблица изменилась. Обновите приложение и повторите.');
  }
}

function updateRow_(name, row, expect, values) {
  var sh = sheet_(name);
  guard_(sh, row, expect);
  var hs = headers_(sh);
  Object.keys(values || {}).forEach(function (k) {
    var col = hs.indexOf(k);
    if (col === -1) throw new Error('Нет столбца «' + k + '» во вкладке «' + name + '»');
    sh.getRange(row, col + 1).setValue(values[k]);
  });
}

function appendRow_(name, values) {
  var sh = sheet_(name);
  var hs = headers_(sh);
  var row = hs.map(function (h) { return values && values[h] !== undefined ? values[h] : ''; });
  sh.appendRow(row);
}

function deleteRow_(name, row, expect) {
  var sh = sheet_(name);
  guard_(sh, row, expect);
  sh.deleteRow(row);
}

function newFilm_(values) {
  var sh = sheet_('Фильмы');
  var hs = headers_(sh);
  var ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
  var max = 0;
  ids.forEach(function (r) { var n = Number(r[0]); if (n > max) max = n; });
  var id = max + 1;
  values = values || {};
  values['ID'] = id;
  sh.appendRow(hs.map(function (h) { return values[h] !== undefined ? values[h] : ''; }));

  // этапы из «Список этапов»
  var list = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Список этапов');
  var st = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Этапы');
  if (list && st && list.getLastRow() > 1) {
    var stages = list.getRange(2, 1, list.getLastRow() - 1, 2).getValues()
      .filter(function (r) { return r[1] !== ''; })
      .sort(function (a, b) { return Number(a[0]) - Number(b[0]); });
    var sh2 = headers_(st);
    var rows = stages.map(function (r) {
      var v = {}; v[FILM_KEY] = id; v['Этап'] = r[1]; v['Готово'] = false;
      return sh2.map(function (h) { return v[h] !== undefined ? v[h] : ''; });
    });
    if (rows.length) st.getRange(st.getLastRow() + 1, 1, rows.length, sh2.length).setValues(rows);
  }
  return id;
}

function deleteFilm_(id) {
  if (id === undefined || id === null || id === '') throw new Error('Нет ID фильма');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.getSheets().forEach(function (sh) {
    var hs = headers_(sh);
    var col = sh.getName() === 'Фильмы' ? hs.indexOf('ID') : hs.indexOf(FILM_KEY);
    if (col === -1 || sh.getLastRow() < 2) return;
    var vals = sh.getRange(2, col + 1, sh.getLastRow() - 1, 1).getValues();
    for (var i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0]) === String(id)) sh.deleteRow(i + 2);
    }
  });
}

function upload_(name, mime, base64) {
  var blob = Utilities.newBlob(Utilities.base64Decode(base64), mime || 'image/jpeg', name || 'image.jpg');
  var file = DriveApp.getFolderById(IMG_FOLDER_ID).createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1600';
}

/* ---------- служебное ---------- */

// Необязательный ключ: если в Свойствах скрипта задать EDIT_KEY, без него менять нельзя.
function checkKey_(req) {
  var key = PropertiesService.getScriptProperties().getProperty('EDIT_KEY');
  if (key && req.key !== key) throw new Error('Нет доступа');
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Запустить один раз вручную из редактора, чтобы выдать доступ к таблице и Диску.
function authorize() {
  readAll_();
  DriveApp.getFolderById(IMG_FOLDER_ID).getName();
}
