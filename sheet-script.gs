/** @OnlyCurrentDoc */
// Lets the flip page read and change this one sheet.
// Columns: A id, B verse (row order = slot order), D recited days.
function doGet() { return reply(read()); }

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var q = JSON.parse(e.postData.contents);
    if (q.op === 'day') setDay(q.day, q.on === true);
    else if (q.op === 'order') setOrder(q.ids);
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
function rows() { return sheet().getRange('A2:D401').getValues(); }
function iso(v) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  return /^\d{4}-\d{2}-\d{2}$/.test(String(v)) ? String(v) : '';
}
function read() {
  var r = rows();
  return {
    url: SpreadsheetApp.getActiveSpreadsheet().getUrl(),
    order: r.filter(function (x) { return x[0] !== ''; }).map(function (x) { return Number(x[0]); }),
    days: r.map(function (x) { return iso(x[3]); }).filter(String)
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
  sheet().getRange('D2:D401').setNumberFormat('@').setValues(out);
}
function setOrder(ids) {
  var names = {};
  rows().forEach(function (x) { if (x[0] !== '') names[Number(x[0])] = x[1]; });
  var have = Object.keys(names).map(Number).sort(function (a, b) { return a - b; });
  var got = (ids || []).map(Number).sort(function (a, b) { return a - b; });
  if (JSON.stringify(have) !== JSON.stringify(got)) throw new Error('Verse list does not match the sheet');
  var out = ids.map(function (id) { return [Number(id), names[Number(id)]]; });
  sheet().getRange(2, 1, out.length, 2).setValues(out);
}
