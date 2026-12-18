/** @OnlyCurrentDoc */
// Lets the Verse Ring page read and change this one sheet (Sheet1).
// A verse, B version, C note, D text (row order = slot order), F recited days, I2 slot, I3 first letters.
function doGet() { return reply(read()); }

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var q = JSON.parse(e.postData.contents);
    if (q.op === 'day') setDay(q.day, q.on === true);
    else if (q.op === 'order') setOrder(q.refs);
    else if (q.op === 'set') setSettings(q.slot, q.hide);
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
  var rows = verseRows(), by = {};
  rows.forEach(function (r) { by[String(r[0])] = r; });
  var have = Object.keys(by).sort(), got = (refs || []).map(String).sort();
  if (JSON.stringify(have) !== JSON.stringify(got)) throw new Error('Verse list does not match the sheet');
  var out = refs.map(function (ref) { return by[String(ref)]; });
  sheet().getRange(2, 1, out.length, 4).setValues(out);
}
function setSettings(slot, hide) {
  slot = Math.round(Number(slot));
  if (!(slot >= 1 && slot <= 7)) throw new Error('Bad slot');
  sheet().getRange('I2:I3').setValues([[slot], [hide ? 1 : 0]]);
}
