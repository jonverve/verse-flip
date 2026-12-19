/** @OnlyCurrentDoc */
// Lets the Verse Ring page read and change this one sheet (Sheet1).
// A verse, B version, C note, D text (row order = slot order), E flags (M memorized, R retired),
// F recited days from before per-verse tracking, I2 slot, I3 first letters, I4 day starts at (hour), I5 recites per day,
// K day, L verse, M count: what was recited, one row per verse per day.
var MAX = 100, LOGMAX = 3000, SCRIPT_VERSION = 4; // the page compares this number with its own
function doGet() { return reply(read()); }

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var q = JSON.parse(e.postData.contents);
    if (q.op === 'day') setDay(q.day, q.on === true);
    else if (q.op === 'order') setOrder(q.refs);
    else if (q.op === 'set') setSettings(q.slot, q.hide, q.hour, q.goal);
    else if (q.op === 'add') addVerse(q.verse);
    else if (q.op === 'edit') editVerse(q.ref, q.verse);
    else if (q.op === 'delete') deleteVerse(q.ref);
    else if (q.op === 'recite') setRecite(q.day, q.ref, q.n);
    else if (q.op === 'flag') setFlag(q.ref, q.flags);
    else throw new Error('Unknown request');
    SpreadsheetApp.flush();
    return reply(read());
  } catch (err) {
    return reply({ error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function sheet() { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet1'); }
function verseRows() {
  return sheet().getRange('A2:E101').getValues().filter(function (r) { return String(r[0]).trim() !== ''; });
}
function iso(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  var m = String(v).trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[1] + '-' + m[2] + '-' + m[3] : '';
}
function flagsOf(v) { var s = String(v == null ? '' : v).toUpperCase(); return (s.indexOf('M') >= 0 ? 'M' : '') + (s.indexOf('R') >= 0 ? 'R' : ''); }
function whole(v, lo, hi, dflt) {
  if (v === '' || v == null || isNaN(Number(v))) return dflt;
  return Math.min(hi, Math.max(lo, Math.round(Number(v))));
}
// The log: what was recited, by day and verse. Text format keeps a day from turning into a date.
function readLog() {
  var s = sheet();
  if (s.getRange('K2').getNumberFormat() !== '@') s.getRange('K2:L' + (LOGMAX + 1)).setNumberFormat('@');
  var raw = s.getRange(2, 11, LOGMAX, 3).getValues(), rows = [], used = 0;
  raw.forEach(function (r) {
    if (String(r[0]).trim() !== '' || String(r[1]).trim() !== '') used++;
    var d = iso(r[0]), n = Math.round(Number(r[2]));
    if (d && String(r[1]).trim() && n > 0) rows.push([d, String(r[1]), n]);
  });
  return { rows: rows, used: used };
}
function writeLog(rows, used) {
  rows = rows.slice().sort(function (a, b) { return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0; }).slice(-LOGMAX);
  var n = Math.max(rows.length, used), out = [], s = sheet();
  for (var i = 0; i < n; i++) out.push(i < rows.length ? rows[i] : ['', '', '']);
  s.getRange('K1:M1').setValues([['Day', 'Verse', 'Count']]);
  if (n) {
    s.getRange(2, 11, n, 2).setNumberFormat('@');
    s.getRange(2, 11, n, 3).setValues(out);
  }
}
function read() {
  var s = sheet(), set = s.getRange('I2:I5').getValues(), log = readLog().rows, legacy = s.getRange('F2:F401').getValues().map(function (r) { return iso(r[0]); }).filter(String);
  var seen = {}, days = [];
  legacy.concat(log.map(function (r) { return r[0]; })).forEach(function (d) { if (!seen[d]) { seen[d] = 1; days.push(d); } });
  days.sort();
  return {
    v: SCRIPT_VERSION,
    url: SpreadsheetApp.getActiveSpreadsheet().getUrl(),
    verses: verseRows().map(function (r) { return [String(r[0]), String(r[1]), String(r[2]), String(r[3]), flagsOf(r[4])]; }),
    days: days,
    legacy: legacy,
    log: log,
    slot: Number(set[0][0]) || 1,
    hide: Number(set[1][0]) === 1 ? 1 : 0,
    hour: whole(set[2][0], 0, 23, 4),
    goal: whole(set[3][0], 1, 20, 4)
  };
}
function setDay(day, on) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) throw new Error('Bad day');
  var days = read().legacy.filter(function (d) { return d !== day; });
  if (on) days.push(day);
  days.sort();
  days = days.slice(-400);
  var out = [];
  for (var i = 0; i < 400; i++) out.push([days[i] || '']);
  sheet().getRange('F2:F401').setNumberFormat('@').setValues(out);
}
// One verse on one day: the count it has now (0 takes it out).
function setRecite(day, ref, n) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) throw new Error('Bad day');
  ref = String(ref == null ? '' : ref).trim();
  if (indexOfRef(verseRows(), ref) < 0) throw new Error('Verse not found');
  n = Math.min(99, Math.max(0, Math.round(Number(n)) || 0));
  var log = readLog(), found = false, out = [];
  log.rows.forEach(function (r) {
    if (r[0] === day && r[1] === ref) { found = true; if (n > 0) out.push([day, ref, n]); }
    else out.push(r);
  });
  if (!found && n > 0) out.push([day, ref, n]);
  writeLog(out, log.used);
}
function setFlag(ref, flags) {
  var rows = verseRows(), i = indexOfRef(rows, ref);
  if (i < 0) throw new Error('Verse not found');
  rows[i] = rows[i].slice(0, 4).concat([flagsOf(flags)]);
  if (flagsOf(flags).indexOf('R') >= 0) rows.push(rows.splice(i, 1)[0]); // out of rotation goes last
  writeRows(rows);
}
function setOrder(refs) {
  // Keeps the order it is given for the verses that exist, and any others after them.
  var rows = verseRows(), by = {}, out = [];
  rows.forEach(function (r) { by[String(r[0])] = r; });
  (refs || []).forEach(function (ref) { var r = by[String(ref)]; if (r) { out.push(r); delete by[String(ref)]; } });
  rows.forEach(function (r) { if (by[String(r[0])]) out.push(r); });
  writeRows(out);
}
function writeRows(rows) {
  var out = rows.slice(0, MAX).map(function (r) { return [String(r[0]), String(r[1]), String(r[2]), String(r[3]), flagsOf(r[4])]; });
  while (out.length < MAX) out.push(['', '', '', '', '']);
  var range = sheet().getRange(2, 1, MAX, 5);
  range.setNumberFormat('@'); // plain text, so a verse that starts with = or + is not a formula
  range.setValues(out);
}
function cleanVerse(v) {
  if (!Array.isArray(v) || v.length < 4) throw new Error('Bad verse');
  var o = v.slice(0, 4).map(function (x) { return String(x == null ? '' : x).trim(); });
  if (!o[0]) throw new Error('Add a reference');
  if (!o[3]) throw new Error('Add the verse text');
  if (o[0].length > 80 || o[1].length > 20 || o[2].length > 200 || o[3].length > 5000) throw new Error('Too long');
  return o;
}
function indexOfRef(rows, ref) {
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]).trim() === String(ref).trim()) return i;
  return -1;
}
// What was recited stays with the verse when its reference changes, and goes with it when it is deleted.
function renameInLog(from, to) {
  var log = readLog(), changed = false;
  var rows = log.rows.map(function (r) { if (r[1] === from) { changed = true; return [r[0], to, r[2]]; } return r; });
  if (changed) writeLog(rows, log.used);
}
function dropFromLog(ref) {
  var log = readLog(), rows = log.rows.filter(function (r) { return r[1] !== ref; });
  if (rows.length !== log.rows.length) writeLog(rows, log.used);
}
function addVerse(v) {
  var rows = verseRows(); v = cleanVerse(v);
  if (rows.length >= MAX) throw new Error('The sheet holds ' + MAX + ' verses');
  if (indexOfRef(rows, v[0]) >= 0) throw new Error('That reference is already in the list');
  rows.push(v.concat([''])); writeRows(rows);
}
function editVerse(ref, v) {
  var rows = verseRows(), i = indexOfRef(rows, ref); v = cleanVerse(v);
  if (i < 0) throw new Error('Verse not found');
  var j = indexOfRef(rows, v[0]);
  if (j >= 0 && j !== i) throw new Error('That reference is already in the list');
  var old = String(rows[i][0]).trim();
  rows[i] = v.concat([flagsOf(rows[i][4])]); writeRows(rows);
  if (old !== v[0]) renameInLog(old, v[0]);
}
function deleteVerse(ref) {
  var rows = verseRows(), i = indexOfRef(rows, ref);
  if (i < 0) throw new Error('Verse not found');
  var old = String(rows[i][0]).trim();
  rows.splice(i, 1); writeRows(rows);
  dropFromLog(old);
}
function setSettings(slot, hide, hour, goal) {
  slot = Math.round(Number(slot));
  if (!(slot >= 1 && slot <= 7)) throw new Error('Bad slot');
  var s = sheet();
  s.getRange('I2:I3').setValues([[slot], [hide ? 1 : 0]]);
  if (hour !== undefined && hour !== null) s.getRange('I4').setValue(whole(hour, 0, 23, 4));
  if (goal !== undefined && goal !== null) s.getRange('I5').setValue(whole(goal, 1, 20, 4));
}
