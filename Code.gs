/**
 * PADEL PURGATORY: shared results
 * 1. New Google Sheet, then Extensions > Apps Script. Paste this in.
 * 2. Deploy > New deployment > Web app
 *      Execute as: Me      Who has access: Anyone
 * 3. Copy the /exec URL into SHEET_ENDPOINT in config.js.
 * 4. Open the Settings tab in the sheet and type a group PIN in B1.
 *    Change it there any time. Only share it with Steve, Shane and Jack.
 *
 * The first load fills the sheet with the first nine results.
 * You can correct scores by hand in the sheet. Rob & Steve's games come first.
 */
var TAB = 'Results';
var HEAD = ['ID', 'Date', 'Sets (Rob & Steve first)', 'Note', 'Added by', 'Updated', 'Deleted'];
var SEED = [
  ['m1', '2026-05-11', '8-9 7-5', ''],
  ['m2', '2026-05-15', '6-4 4-6 6-4', ''],
  ['m3', '2026-10-09', '7-5 4-6 2-6', ''],
  ['m4', '2026-11-13', '4-6 6-2 6-4', ''],
  ['m5', '2026-11-20', '5-7 3-6', ''],
  ['m6', '2026-11-28', '2-6 6-7', ''],
  ['m7', '2026-12-02', '3-6 7-6', ''],
  ['m8', '2026-12-07', '7-6 6-1', ''],
  ['m9', '2026-12-14', '6-3 7-5 6-3', '']
];

function doGet() {
  return locked(function () { return everything(); });
}

function doPost(e) {
  return locked(function () {
    var d = JSON.parse(e.postData.contents), m = d.match || {};
    var pin = groupPin();
    if (!pin) throw new Error('No group PIN yet. Rob needs to add one in the Settings tab of the sheet.');
    if (String(d.pin).trim() !== pin) throw new Error('Wrong PIN. Try again.');
    if (d.action === 'dates') { saveDates(d); SpreadsheetApp.flush(); return everything(); }
    if (!/^[a-z0-9]{1,30}$/.test(m.id)) throw new Error('That result has a bad ID.');

    var sh = tab(), ids = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues();
    var row = -1;
    for (var i = 1; i < ids.length; i++) if (ids[i][0] === m.id) row = i + 1;

    if (d.action === 'delete') {
      if (row > 0) sh.getRange(row, 5, 1, 3).setValues([[text(m.by, 20), stamp(), 'yes']]);
    } else if (d.action === 'save') {
      if (!/^\d{4}-\d\d-\d\d$/.test(m.date)) throw new Error('That date is not valid.');
      if (!Array.isArray(m.sets) || !m.sets.length || m.sets.length > 5) throw new Error('Enter one to five sets.');
      var sets = m.sets.map(function (s) {
        if (!Array.isArray(s) || s.length !== 2 || !s.every(function (n) { return Number.isInteger(n) && n >= 0 && n < 100; }))
          throw new Error('Those scores are not valid.');
        return s[0] + '-' + s[1];
      }).join(' ');
      if (row < 0) {
        row = sh.getLastRow() + 1;
        if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
      }
      var r = sh.getRange(row, 1, 1, HEAD.length);
      r.setNumberFormat('@');
      r.setValues([[m.id, m.date, sets, text(m.note, 120), text(m.by, 20), stamp(), '']]);
    } else throw new Error('Unknown action.');

    SpreadsheetApp.flush();
    return everything();
  });
}

function groupPin() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName('Settings');
  if (!sh) {
    sh = ss.insertSheet('Settings');
    sh.getRange(1, 1, 1, 2).setNumberFormat('@');
    sh.getRange(1, 1, 1, 2).setValues([['Group PIN (type it in B1)', '']]);
  }
  return sh.getRange(1, 2, 1, 1).getDisplayValues()[0][0].trim();
}

function locked(fn) {
  var lock = LockService.getScriptLock(), out;
  try { lock.waitLock(20000); out = fn(); }
  catch (err) { out = { ok: false, error: err.message || String(err) }; }
  finally { lock.releaseLock(); }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function tab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(TAB);
  if (sh) return sh;
  sh = ss.insertSheet(TAB);
  sh.getRange(1, 1, sh.getMaxRows(), HEAD.length).setNumberFormat('@'); // stops 6-3 turning into a date
  var rows = [HEAD].concat(SEED.map(function (s) { return s.concat(['Playtomic', stamp(), '']); }));
  sh.getRange(1, 1, rows.length, HEAD.length).setValues(rows);
  sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#1a4fc4').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  return sh;
}

function readAll(sh) {
  return sh.getRange(1, 1, sh.getLastRow(), HEAD.length).getDisplayValues().slice(1)
    .filter(function (r) { return r[0] && !r[6]; })
    .map(function (r) {
      return {
        id: r[0], date: r[1],
        sets: r[2].trim().split(/[\s,]+/).map(function (s) { return s.split('-').map(Number); }),
        note: r[3], by: r[4]
      };
    });
}

function text(v, max) {
  var s = String(v == null ? '' : v).slice(0, max);
  return /^[=+\-@]/.test(s) ? ' ' + s : s; // never let a note run as a formula
}
function stamp() { return Utilities.formatDate(new Date(), 'Europe/London', 'yyyy-MM-dd HH:mm'); }

/* ---------- availability: one row per slot, one column per player ---------- */
var DATES_TAB = 'Dates';
var PLAYERS = ['Rob', 'Steve', 'Shane', 'Jack'];
var SLOTS = { M: 'Morning', A: 'Afternoon', E: 'Evening' };

function everything() {
  groupPin(); // makes the Settings tab on first load
  var a = readDates(datesTab());
  return { ok: true, matches: readAll(tab()), dates: a.dates, seen: a.seen };
}

function datesTab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(DATES_TAB);
  if (sh) return sh;
  sh = ss.insertSheet(DATES_TAB);
  sh.getRange(1, 1, sh.getMaxRows(), 6).setNumberFormat('@');
  sh.getRange(1, 1, 2, 6).setValues([['Date', 'Slot'].concat(PLAYERS), ['Last sent', '', '', '', '', '']]);
  sh.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#1a4fc4').setFontColor('#ffffff');
  sh.setFrozenRows(2);
  var area = sh.getRange(3, 3, sh.getMaxRows() - 2, 4);
  sh.setConditionalFormatRules([['G', '#17803d', '#ffffff'], ['A', '#f4b01c', '#0d1f4f'], ['R', '#c9252f', '#ffffff']].map(function (c) {
    return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(c[0]).setBackground(c[1]).setFontColor(c[2]).setRanges([area]).build();
  }));
  return sh;
}

function readDates(sh) {
  var v = sh.getRange(1, 1, sh.getLastRow(), 6).getDisplayValues(), dates = {}, seen = {};
  PLAYERS.forEach(function (p, i) {
    dates[p] = {};
    if (v[1][i + 2]) seen[p] = v[1][i + 2];
    v.slice(2).forEach(function (r) {
      var s = r[1].charAt(0), x = r[i + 2].trim().toUpperCase();
      if (/^\d{4}-\d\d-\d\d$/.test(r[0]) && SLOTS[s] && /^[GAR]$/.test(x)) dates[p][r[0] + '|' + s] = x;
    });
  });
  return { dates: dates, seen: seen };
}

/** Replaces one player's column, leaves the others alone, and drops days that have gone. */
function saveDates(d) {
  if (PLAYERS.indexOf(d.name) < 0) throw new Error('Pick your name first.');
  var mine = {}, today = stamp().slice(0, 10), sh = datesTab(), a = readDates(sh), all = {};
  Object.keys(d.slots || {}).slice(0, 200).forEach(function (k) {
    if (!/^\d{4}-\d\d-\d\d\|[MAE]$/.test(k) || !/^[GAR]$/.test(d.slots[k])) throw new Error('Those dates are not valid.');
    mine[k] = d.slots[k];
  });
  a.dates[d.name] = mine;
  a.seen[d.name] = stamp();
  PLAYERS.forEach(function (p) { Object.keys(a.dates[p]).forEach(function (k) { if (k.slice(0, 10) >= today) all[k] = 1; }); });
  var order = { M: 0, A: 1, E: 2 };
  var rows = Object.keys(all).sort(function (x, y) {
    return x.slice(0, 10) === y.slice(0, 10) ? order[x.slice(11)] - order[y.slice(11)] : (x < y ? -1 : 1);
  }).map(function (k) {
    return [k.slice(0, 10), SLOTS[k.slice(11)]].concat(PLAYERS.map(function (p) { return a.dates[p][k] || ''; }));
  });
  var last = sh.getLastRow();
  if (last > 2) sh.getRange(3, 1, last - 2, 6).clearContent();
  sh.getRange(2, 1, 1, 6).setValues([['Last sent', ''].concat(PLAYERS.map(function (p) { return a.seen[p] || ''; }))]);
  if (rows.length) sh.getRange(3, 1, rows.length, 6).setValues(rows);
}
