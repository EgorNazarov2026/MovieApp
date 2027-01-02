/**
 * КЛОД: до любой работы прочитай CLAUDE.md в этом репозитории.
 * Movie App: connects the "Movie App" Google Sheet with the app.
 * Reads all tabs, edits, adds and deletes rows, uploads images
 * to the "Movie App IMG" folder on Google Drive.
 */

var IMG_FOLDER_ID = '14klGLEbzdl8ceJxQI_CYMvBRl8P9BAB4'; // папка «Movie App IMG»
var FILM_KEY = 'Movie ID';
var STATUS_SHEET = 'Status';
var CAL_NAME = 'Movie App';                 // календарь Google, куда уходят публикации
var APP_URL = 'https://egornazarov2026.github.io/MovieApp/#/film/';
var DIR_URL = 'https://egornazarov2026.github.io/MovieApp/#/d/';
var NEED_SYNC = false;
var DIR_SHEETS = ['CloseUp', 'Game', 'DUK', 'ShortList', 'TechMe']; // рубрики, даты которых идут в календарь
/* рубрики, у которых на каждый проект заводится папка на Google Drive: Movie App / CloseUp / 1 НАЗВАНИЕ / ..., у ShortList так же, номера свои */
var PROJECT_DIRS = ['CloseUp', 'ShortList'];
var SUBFOLDERS = ['1 ThumbNail', '2 images', '3 video', '4 text', '5 sound', '6 other'];
var NEED_FOLDERS = {};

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
    var touched = {};
    if (req.action === 'batch') {
      (req.ops || []).forEach(function (op) { run_(op, res, touched); });
    } else {
      run_(req, res, touched);
    }
    stamp_(touched);
    SpreadsheetApp.flush();
    Object.keys(NEED_FOLDERS).forEach(function (k) { try { res.folder = projectFolder_(NEED_FOLDERS[k].sheet, NEED_FOLDERS[k].id); } catch (e) { res.folderError = String(e && e.message || e); } });
    if (NEED_SYNC) { try { res.cal = syncCalendar_(); } catch (e) { res.calError = String(e && e.message || e); } }
    res.ok = true;
    if (!req.lite) res.data = readAll_();
    return out_(res);
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function run_(req, res, touched) {
  if (dirSync_(req)) NEED_SYNC = true;
  if (['Schedule', 'Status', 'Movies', 'Calendars'].indexOf(req.sheet) !== -1 || req.action === 'newFilm' || req.action === 'deleteFilm') NEED_SYNC = true;
  switch (req.action) {
    case 'update':     touch_(touched, req.sheet, req.row, req.values); updateRow_(req.sheet, req.row, req.expect, req.values); if (req.values && req.values['Title'] !== undefined) wantFolder_(req.sheet, req.expect); break;
    case 'append':     touch_(touched, req.sheet, null, req.values); appendRow_(req.sheet, req.values); wantFolder_(req.sheet, req.values && req.values['ID']); break;
    case 'delete':     touch_(touched, req.sheet, req.row, null); deleteRow_(req.sheet, req.row, req.expect); break;
    case 'newFilm':    res.id = newFilm_(req.values); touched[res.id] = true; break;
    case 'deleteFilm': deleteFilm_(req.id); break;
    case 'upload':     if (req.thumb) { var up = addThumb_(req); res.url = up.url; res.file = up.file; } else res.url = upload_(req.name, req.mime, req.data); break;
    case 'thumbs':     res.thumbs = listThumbs_(req.sheet, req.id); break;
    case 'setThumb':   res.url = setThumb_(req.sheet, req.id, req.file); break;
    case 'folders':    wantFolder_(req.sheet, req.id); break;
    case 'migrateResearch': res.migrated = migrateResearch_(); break;
    default: throw new Error('Unknown action: ' + req.action);
  }
}

/* рубрика меняет календарь, только если тронули название, день или отметку Posted: сохранение текстов календарь не ждёт */
function dirSync_(req) {
  if (DIR_SHEETS.indexOf(req.sheet) === -1) return false;
  if (req.action === 'append' || req.action === 'delete') return true;
  var v = req.values || {};
  return req.action === 'update' && ['Title', 'Date', 'Posted'].some(function (k) { return v[k] !== undefined; });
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
  if (!sh) throw new Error('No tab "' + name + '"');
  return sh;
}

function headers_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
}

function guard_(sh, row, expect) {
  if (!row || row < 2) throw new Error('Wrong row');
  if (expect === undefined || expect === null) return;
  var actual = sh.getRange(row, 1).getValue();
  if (String(actual) !== String(expect)) {
    throw new Error('The table has changed. Refresh the app and try again.');
  }
}

function updateRow_(name, row, expect, values) {
  var sh = sheet_(name);
  guard_(sh, row, expect);
  var hs = headers_(sh);
  Object.keys(values || {}).forEach(function (k) {
    var col = hs.indexOf(k);
    if (col === -1) throw new Error('No column "' + k + '" in tab "' + name + '"');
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
  var sh = sheet_('Movies');
  var hs = headers_(sh);
  var ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
  var max = 0;
  ids.forEach(function (r) { var n = Number(r[0]); if (n > max) max = n; });
  var id = max + 1;
  values = values || {};
  values['ID'] = id;
  sh.appendRow(hs.map(function (h) { return values[h] !== undefined ? values[h] : ''; }));

  // одна строка статусов на фильм, все галочки сняты
  var st = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(STATUS_SHEET);
  if (st) {
    var sh2 = headers_(st);
    st.appendRow(sh2.map(function (h) { return h === FILM_KEY ? id : (h === 'Title' ? '' : false); }));
  }
  return id;
}

function deleteFilm_(id) {
  if (id === undefined || id === null || id === '') throw new Error('No movie ID');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.getSheets().forEach(function (sh) {
    var hs = headers_(sh);
    var col = sh.getName() === 'Movies' ? hs.indexOf('ID') : hs.indexOf(FILM_KEY);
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
  // папка уже открыта по ссылке, файлы наследуют доступ; отдельная настройка может быть запрещена Google
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1600';
}

/* ---------- папки проектов ---------- */

function wantFolder_(sheet, id) {
  if (PROJECT_DIRS.indexOf(sheet) !== -1 && id) NEED_FOLDERS[sheet + '|' + id] = { sheet: sheet, id: id };
}

function child_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function projectRow_(sheet, id) {
  if (PROJECT_DIRS.indexOf(sheet) === -1) throw new Error('No folders for "' + sheet + '"');
  var sh = sheet_(sheet), hs = headers_(sh), c = function (n) { return hs.indexOf(n); };
  if (sh.getLastRow() < 2) return null;
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, hs.length).getValues();
  for (var i = 0; i < vals.length; i++) if (String(vals[i][c('ID')]) === String(id)) {
    var row = vals[i], n = i + 2;
    return {
      all: vals, c: c,
      get: function (h) { return c(h) === -1 ? '' : String(row[c(h)]); },
      set: function (h, v) { if (c(h) !== -1) { sh.getRange(n, c(h) + 1).setValue(v); row[c(h)] = v; } }
    };
  }
  return null;
}

/* порядковый номер и папка проекта. Номер ставится один раз и не меняется; ссылка на папку в столбце Folder.
   Если папка уже есть, её название приводится к названию проекта. */
function projectFolder_(sheet, id) {
  var r = projectRow_(sheet, id);
  if (!r) return '';
  var title = r.get('Title').trim().toUpperCase();
  if (!title) return '';
  var link = r.get('Folder'), m = link.match(/folders\/([\w-]+)/), num = r.get('Num');
  if (m) {
    var old = DriveApp.getFolderById(m[1]);
    if (!num) { num = (old.getName().match(/^\d+/) || [''])[0]; if (num) r.set('Num', num); }
    var want = (num ? num + ' ' : '') + title;
    if (old.getName() !== want) old.setName(want);
    return link;
  }
  var dir = child_(DriveApp.getFolderById(IMG_FOLDER_ID).getParents().next(), sheet);
  if (!num) {
    var max = 0, it = dir.getFolders();
    while (it.hasNext()) { var n = parseInt(it.next().getName(), 10); if (n > max) max = n; }
    if (r.c('Num') !== -1) r.all.forEach(function (x) { var k = parseInt(x[r.c('Num')], 10); if (k > max) max = k; });
    num = max + 1;
    r.set('Num', String(num));
  }
  var f = dir.createFolder(num + ' ' + title);
  link = f.getUrl();
  r.set('Folder', link);
  SUBFOLDERS.forEach(function (x) { f.createFolder(x); });
  return link;
}

/* ---------- обложки проекта: папка «1 ThumbNail» ----------
   Файлы проекта остаются закрытыми. Выбранная обложка копируется в «Movie App IMG», оттуда её показывает приложение. */
function thumbFolder_(sheet, id) {
  var link = projectFolder_(sheet, id), m = String(link).match(/folders\/([\w-]+)/);
  if (!m) throw new Error('No project folder');
  return child_(DriveApp.getFolderById(m[1]), SUBFOLDERS[0]);
}

function listThumbs_(sheet, id) {
  var it = thumbFolder_(sheet, id).getFiles(), out = [];
  while (it.hasNext() && out.length < 60) {
    var f = it.next();
    if (!/^image\//.test(f.getMimeType())) continue;
    var b = null;
    try { b = f.getSize() <= 400000 ? f.getBlob() : f.getThumbnail(); } catch (e) {}
    out.push({ file: f.getId(), name: f.getName(), t: f.getDateCreated().getTime(), data: b ? 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()) : '' });
  }
  return out.sort(function (a, b) { return a.t - b.t; });
}

function setThumb_(sheet, id, fileId) {
  var folder = thumbFolder_(sheet, id), r = projectRow_(sheet, id), f = DriveApp.getFileById(fileId), ps = f.getParents(), ok = false;
  while (ps.hasNext()) if (ps.next().getId() === folder.getId()) ok = true;
  if (!ok) throw new Error('The picture is not in the project folder');
  var old = r.get('Thumbnail');
  if (r.get('Thumb file') === fileId && old) return old;
  var img = DriveApp.getFolderById(IMG_FOLDER_ID), mark = 'thumb ' + sheet + ' ' + id + ' ';
  var c = f.makeCopy(mark + f.getName(), img), url = 'https://drive.google.com/thumbnail?id=' + c.getId() + '&sz=w1600';
  r.set('Thumbnail', url);
  r.set('Thumb file', fileId);
  /* прежняя копия больше не нужна; сам файл в папке проекта остаётся */
  var m = old.match(/[?&]id=([\w-]+)/);
  if (m) try { var o = DriveApp.getFileById(m[1]); if (o.getName().indexOf(mark) === 0) o.setTrashed(true); } catch (e) {}
  return url;
}

function addThumb_(req) {
  var cache = CacheService.getScriptCache(), key = 'up:' + req.cid, done = req.cid && cache.get(key);
  if (!done) {
    var blob = Utilities.newBlob(Utilities.base64Decode(req.data), req.mime || 'image/jpeg', req.name || 'thumbnail.jpg');
    done = thumbFolder_(req.sheet, req.id).createFile(blob).getId();
    if (req.cid) cache.put(key, done, 21600);
  }
  return { file: done, url: setThumb_(req.sheet, req.id, done) };
}

/* ---------- время последнего изменения фильма ---------- */

function touch_(touched, name, row, values) {
  try {
    if (values && values[FILM_KEY] !== undefined && values[FILM_KEY] !== '') { touched[values[FILM_KEY]] = true; return; }
    if (!row) return;
    var sh = sheet_(name);
    var hs = headers_(sh);
    var col = name === 'Movies' ? hs.indexOf('ID') : hs.indexOf(FILM_KEY);
    if (col === -1) return;
    var id = sh.getRange(row, col + 1).getValue();
    if (id !== '') touched[id] = true;
  } catch (e) {}
}

function stamp_(touched) {
  var ids = Object.keys(touched || {});
  if (!ids.length) return;
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Movies');
  if (!sh || sh.getLastRow() < 2) return;
  var hs = headers_(sh);
  var col = hs.indexOf('Edited');
  if (col === -1) return;
  var now = Utilities.formatDate(new Date(), 'America/Los_Angeles', 'MM/dd/yyyy, h:mm a');
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  vals.forEach(function (r, i) {
    if (touched[String(r[0])]) sh.getRange(i + 2, col + 1).setValue(now);
  });
}

/* ---------- разовое объединение справок: один текст на раздел ---------- */

function migrateResearch_() {
  var sh = sheet_('Research');
  var values = sh.getDataRange().getValues();
  var hs = values[0].map(function (h) { return String(h).trim(); });
  if (hs.indexOf('Order') === -1) return 0;
  var c = function (n) { return hs.indexOf(n); };
  var groups = {}, order = [];
  for (var i = 1; i < values.length; i++) {
    var r = values[i];
    if (r[c('Movie ID')] === '') continue;
    var key = r[c('Movie ID')] + '|' + r[c('Section')];
    if (!groups[key]) { groups[key] = { id: r[c('Movie ID')], section: r[c('Section')], versions: [], parts: {} }; order.push(key); }
    var g = groups[key];
    var v = String(r[c('Version')] || '');
    if (g.versions.indexOf(v) === -1) { g.versions.push(v); g.parts[v] = []; }
    g.parts[v].push({ order: Number(r[c('Order')]) || 0, heading: String(r[c('Heading')] || ''), text: String(r[c('Text')] || '') });
  }
  var out = [['Movie ID', 'Section', 'Text']];
  order.forEach(function (key) {
    var g = groups[key];
    var many = g.versions.length > 1 || g.versions[0] !== '';
    var chunks = [];
    g.versions.forEach(function (v) {
      if (many && v) chunks.push('## ' + v);
      g.parts[v].sort(function (a, b) { return a.order - b.order; }).forEach(function (p) {
        chunks.push((p.heading ? '### ' + p.heading + '\n' : '') + p.text);
      });
    });
    out.push([g.id, g.section, chunks.join('\n\n')]);
  });
  sh.clearContents();
  sh.getRange(1, 1, out.length, 3).setValues(out);
  if (sh.getMaxColumns() > 3) sh.deleteColumns(4, sh.getMaxColumns() - 3);
  return out.length - 1;
}

/* ---------- служебное ---------- */

// Необязательный ключ: если в Свойствах скрипта задать EDIT_KEY, без него менять нельзя.
function checkKey_(req) {
  var key = PropertiesService.getScriptProperties().getProperty('EDIT_KEY');
  if (key && req.key !== key) throw new Error('No access');
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Запустить один раз вручную из редактора, чтобы выдать доступ к таблице и Диску.
function authorize() {
  readAll_();
  DriveApp.getFolderById(IMG_FOLDER_ID).getName();
}

/* ---------- Google Календарь: все календари группы Projects (лист Calendars) ----------
   Связь в одну сторону: таблица → календарь «Movie App».
   Каждое событие помечено тегами movieapp=1 и sid=<ID строки Schedule или Рубрика|ID>, по ним находим, меняем и удаляем. */

var PUB_CAL = {
  'Post':   function (st) { return st.posted ? {dot: '🟢', label: 'Post', color: CalendarApp.EventColor.GREEN} : {dot: '🔴', label: 'Post', color: CalendarApp.EventColor.RED}; },
  'Review': function (st) { return {dot: '🟣', label: 'Review', color: CalendarApp.EventColor.MAUVE}; }
};

function calendar_() {
  var cals = CalendarApp.getCalendarsByName(CAL_NAME);
  if (!cals.length) throw new Error('No Google calendar named "' + CAL_NAME + '"');
  return cals[0];
}

function table_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  var vals = sh.getDataRange().getValues(), hs = vals.shift().map(String);
  return vals.map(function (r) { var o = {}; hs.forEach(function (h, i) { o[h] = r[i]; }); return o; });
}

function dayOf_(v) {
  if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  var m = String(v || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null;
}

/* календари группы Projects из листа Calendars, кроме убранных. Выключатель Shown действует только в приложении */
function projectCals_() {
  if (!SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Calendars')) return [{id: 'movies', name: 'Movies', source: 'Movies'}];
  return table_('Calendars').filter(function (c) {
    return c['ID'] && c['Group'] === 'Projects' && c['Removed'] !== true && String(c['Removed']).toUpperCase() !== 'TRUE';
  }).map(function (c) { return {id: String(c['ID']), name: String(c['Name']), source: String(c['Source'] || '')}; });
}

function syncCalendar_() {
  var cal = calendar_();
  var films = {}; table_('Movies').forEach(function (f) { films[String(f['ID'])] = f; });
  var stat = {}; table_(STATUS_SHEET).forEach(function (r) {
    stat[String(r[FILM_KEY])] = {posted: r['Разместил кубики'] === true, planned: r['Только запланировал в календарь'] === true};
  });
  var want = {}, group = projectCals_(), own = {}, movies = false;
  var yes = function (v) { return v === true || String(v).toUpperCase() === 'TRUE'; };
  var plain = function (sid, title, d, name, posted, desc) {
    want[sid] = {title: (yes(posted) ? '🟢' : '🔴') + ' ' + title + ' · ' + name, date: d, color: yes(posted) ? CalendarApp.EventColor.GREEN : CalendarApp.EventColor.RED, desc: desc};
  };
  group.forEach(function (c) {
    if (c.source === 'Movies') movies = true;
    else if (!c.source) own[c.id] = c.name;
    else if (DIR_SHEETS.indexOf(c.source) !== -1) table_(c.source).forEach(function (r) {
      var d = dayOf_(r['Date']);
      if (d && r['ID'] && r['Title']) plain(c.source + '|' + r['ID'], r['Title'], d, c.name, r['Posted'], DIR_URL + c.source + '/' + encodeURIComponent(r['ID']));
    });
  });
  table_('Schedule').forEach(function (r) {
    if (r['Type'] === 'Event') {
      var name = own[String(r['Calendar'])], day = dayOf_(r['Date']);
      if (name && day && r['ID']) plain(String(r['ID']), r['Title'], day, name, r['Posted'], '');
      return;
    }
    if (!movies) return;
    var make = PUB_CAL[r['Type']], f = films[String(r[FILM_KEY])], d = dayOf_(r['Date']);
    if (!make || !f || !d || !r['ID']) return;
    var k = make(stat[String(r[FILM_KEY])] || {});
    want[String(r['ID'])] = {title: k.dot + ' ' + f['Title'] + ' · ' + k.label, date: d, color: k.color, desc: APP_URL + f['ID']};
  });
  var now = new Date(), from = new Date(now.getFullYear() - 2, 0, 1), to = new Date(now.getFullYear() + 3, 0, 1);
  var have = {}, n = {created: 0, updated: 0, deleted: 0};
  cal.getEvents(from, to).forEach(function (ev) {
    if (ev.getTag('movieapp') !== '1') return;
    var sid = ev.getTag('sid');
    if (!want[sid] || have[sid]) { ev.deleteEvent(); n.deleted++; return; }
    have[sid] = ev;
  });
  Object.keys(want).forEach(function (sid) {
    var w = want[sid], ev = have[sid];
    if (!ev) {
      ev = cal.createAllDayEvent(w.title, w.date, {description: w.desc});
      ev.setTag('movieapp', '1'); ev.setTag('sid', sid); ev.setColor(w.color); n.created++;
      return;
    }
    var changed = false;
    if (ev.getTitle() !== w.title) { ev.setTitle(w.title); changed = true; }
    if (ev.getAllDayStartDate().getTime() !== w.date.getTime()) { ev.setAllDayDate(w.date); changed = true; }
    if (ev.getColor() !== String(w.color)) { ev.setColor(w.color); changed = true; }
    if (ev.getDescription() !== w.desc) { ev.setDescription(w.desc); changed = true; }
    if (changed) n.updated++;
  });
  return n;
}

/* Запустить один раз вручную в редакторе: Google попросит разрешить доступ к календарю. Потом сразу синхронизирует всё. */
function authorizeCalendar() {
  Logger.log(JSON.stringify(syncCalendar_()));
}
