/** @OnlyCurrentDoc */
// Lets the Verse Ring page read and change this one sheet (Sheet1).
// A verse, B version, C note, D text (row order = slot order), F recited days, I2 slot, I3 first letters.
var MAX = 100;
function doGet() { return reply(read()); }

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var q = JSON.parse(e.postData.contents);
    if (q.op === 'day') setDay(q.day, q.on === true);
    else if (q.op === 'order') setOrder(q.refs);
    else if (q.op === 'set') setSettings(q.slot, q.hide);
    else if (q.op === 'add') addVerse(q.verse);
    else if (q.op === 'edit') editVerse(q.ref, q.verse);
    else if (q.op === 'delete') deleteVerse(q.ref);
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
  return sheet().getRange('A2:D101').getValues().filter(function (r) { return String(r[0]).trim() !== ''; });
}
function iso(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  var m = String(v).trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[1] + '-' + m[2] + '-' + m[3] : '';
}
function read() {
  var s = sheet(), set = s.getRange('I2:I3').getValues();
  return {
    url: SpreadsheetApp.getActiveSpreadsheet().getUrl(),
    verses: verseRows().map(function (r) { return [String(r[0]), String(r[1]), String(r[2]), String(r[3])]; }),
    days: s.getRange('F2:F401').getValues().map(function (r) { return iso(r[0]); }).filter(String),
    slot: Number(set[0][0]) || 1,
    hide: Number(set[1][0]) === 1 ? 1 : 0
  };
}
function setDay(day, on) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) throw new Error('Bad day');
  var days = read().days.filter(function (d) { return d !== day; });
  if (on) days.push(day);
  days.sort();
  days = days.slice(-400);
  var out = [];
  for (var i = 0; i < 400; i++) out.push([days[i] || '']);
  sheet().getRange('F2:F401').setNumberFormat('@').setValues(out);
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
  var out = rows.slice(0, MAX).map(function (r) { return r.slice(0, 4).map(String); });
  while (out.length < MAX) out.push(['', '', '', '']);
  var range = sheet().getRange(2, 1, MAX, 4);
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
function addVerse(v) {
  var rows = verseRows(); v = cleanVerse(v);
  if (rows.length >= MAX) throw new Error('The sheet holds ' + MAX + ' verses');
  if (indexOfRef(rows, v[0]) >= 0) throw new Error('That reference is already in the list');
  rows.push(v); writeRows(rows);
}
function editVerse(ref, v) {
  var rows = verseRows(), i = indexOfRef(rows, ref); v = cleanVerse(v);
  if (i < 0) throw new Error('Verse not found');
  var j = indexOfRef(rows, v[0]);
  if (j >= 0 && j !== i) throw new Error('That reference is already in the list');
  rows[i] = v; writeRows(rows);
}
function deleteVerse(ref) {
  var rows = verseRows(), i = indexOfRef(rows, ref);
  if (i < 0) throw new Error('Verse not found');
  rows.splice(i, 1); writeRows(rows);
}
function setSettings(slot, hide) {
  slot = Math.round(Number(slot));
  if (!(slot >= 1 && slot <= 7)) throw new Error('Bad slot');
  sheet().getRange('I2:I3').setValues([[slot], [hide ? 1 : 0]]);
}
