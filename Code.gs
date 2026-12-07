/**
 * Trip Split — Google Sheets backend.
 * Paste this whole file into the Apps Script project, run setup() once,
 * then Deploy → New deployment → Web app (see SETUP.md).
 *
 * Safety rules (from the LLM council review):
 *  - Nothing in the app can wipe the trip. There is no "clear" action.
 *  - Deleting only marks a row as Deleted (with who/when), so it can be undone.
 *  - Starting a new trip is done by the owner in the Google Sheet.
 *  - backup() keeps 7 days of hidden copies of both tabs (run it from a daily trigger).
 */

// The Google Sheet this script stores data in (from its URL: /spreadsheets/d/<ID>/edit).
var SHEET_ID = '1QJE-gloYlPIAUZSiup2nVoKMy2OdLQTTcuEFXYn9YUQ';

function ss_() {
  return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive();
}

var PEOPLE = 'People';
var EXPENSES = 'Expenses';
var PEOPLE_HEADERS = ['ID', 'Name', 'Added', 'Status', 'Deleted by', 'Deleted at'];
var EXPENSE_HEADERS = ['ID', 'Date', 'Description', 'Amount (₹)', 'Paid by', 'Split between', 'Type', 'Status', 'Deleted by', 'Deleted at'];
var DELETED = 'Deleted';

// Limits that stop junk sent straight to the public URL.
var MAX_PEOPLE = 50;
var MAX_ROWS = 5000;
var MAX_AMOUNT = 10000000; // ₹1 crore per expense
var BACKUP_DAYS = 7;

/** Run once from the editor to create and format the tabs. Safe to run again. */
function setup() {
  var ss = ss_();
  sheet_(PEOPLE, PEOPLE_HEADERS);
  var ex = sheet_(EXPENSES, EXPENSE_HEADERS);
  ex.getRange('B:B').setNumberFormat('dd mmm yyyy, h:mm am/pm');
  ex.getRange('D:D').setNumberFormat('₹#,##0.00');
  ex.getRange('J:J').setNumberFormat('dd mmm yyyy, h:mm am/pm');
  ex.setColumnWidth(3, 220);
  ex.setColumnWidth(6, 220);
  var first = ss.getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
}

/** Returns the tab, creating it or adding any missing header columns (old rows stay; blank Status = active). */
function sheet_(name, headers) {
  var ss = ss_();
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  var head = sh.getRange(1, 1, 1, headers.length);
  if (sh.getLastRow() === 0 || head.getValues()[0].join('|') !== headers.join('|')) {
    head.setValues([headers]).setFontWeight('bold').setBackground('#e2f2ef');
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_(name, headers) {
  var sh = sheet_(name, headers);
  var n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, headers.length).getValues() : [];
}

function active_(r, statusCol) {
  return String(r[statusCol] || '') !== DELETED;
}

function state_() {
  var people = rows_(PEOPLE, PEOPLE_HEADERS)
    .filter(function (r) { return r[0] && r[1] && active_(r, 3); })
    .map(function (r) { return { id: String(r[0]), name: String(r[1]) }; });
  var expenses = rows_(EXPENSES, EXPENSE_HEADERS)
    .filter(function (r) { return r[0] && active_(r, 7); })
    .map(function (r) {
      return {
        id: String(r[0]),
        t: r[1] instanceof Date ? r[1].getTime() : Number(r[1]) || 0,
        desc: String(r[2]),
        amt: Math.round(Number(r[3]) * 100), // paise
        payer: String(r[4]),
        among: String(r[5]).split(',').map(function (s) { return s.trim(); }).filter(String),
        settle: r[6] === 'Settlement'
      };
    });
  return { ok: true, people: people, expenses: expenses };
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function clean_(s, max) {
  return String(s || '').replace(/[|,]/g, '').trim().slice(0, max);
}

function id_(v) {
  var s = String(v || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 40);
  return s || Utilities.getUuid();
}

/** Finds a row number (1-based, incl. header) by ID, or 0. */
function findRow_(sh, id) {
  var n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  var ids = sh.getRange(2, 1, n, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

function doGet() {
  return json_(state_());
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var b = JSON.parse(e.postData.contents);
    var st = state_();
    var active = st.people.map(function (p) { return p.name; });

    if (b.action === 'addPerson') {
      var name = clean_(b.name, 30);
      if (!name) throw new Error('Name required');
      if (active.length >= MAX_PEOPLE) throw new Error('Too many travelers');
      var exists = active.some(function (n) { return n.toLowerCase() === name.toLowerCase(); });
      var ps = sheet_(PEOPLE, PEOPLE_HEADERS);
      if (ps.getLastRow() > MAX_ROWS) throw new Error('Sheet is full');
      if (!exists) ps.appendRow([id_(b.id), name, new Date(), '', '', '']);

    } else if (b.action === 'addExpense') {
      var amt = Number(b.amt);
      if (!(amt > 0) || amt > MAX_AMOUNT) throw new Error('Bad amount');
      var desc = String(b.desc || '').trim().slice(0, 80);
      if (!desc) throw new Error('Description required');
      var payer = clean_(b.payer, 30);
      if (active.indexOf(payer) < 0) throw new Error('Unknown payer');
      var among = (b.among || []).map(function (n) { return clean_(n, 30); }).filter(String);
      if (!among.length) throw new Error('No one to split with');
      if (among.some(function (n) { return active.indexOf(n) < 0; })) throw new Error('Unknown traveler');
      var es = sheet_(EXPENSES, EXPENSE_HEADERS);
      if (es.getLastRow() > MAX_ROWS) throw new Error('Sheet is full');
      var t = Number(b.t);
      if (!(t > 946684800000 && t < Date.now() + 864e5)) t = Date.now(); // after 2000, not in the future
      es.appendRow([id_(b.id), new Date(t), desc, Math.round(amt * 100) / 100, payer, among.join(', '),
        b.settle ? 'Settlement' : 'Expense', '', '', '']);

    } else if (b.action === 'del' || b.action === 'restore') {
      var isPeople = b.tab === PEOPLE;
      var sh = sheet_(isPeople ? PEOPLE : EXPENSES, isPeople ? PEOPLE_HEADERS : EXPENSE_HEADERS);
      var row = findRow_(sh, b.id);
      if (!row) throw new Error('Not found');
      var statusCol = isPeople ? 4 : 8; // 1-based column of Status
      if (b.action === 'del') {
        if (isPeople) {
          var pname = String(sh.getRange(row, 2).getValue());
          var used = st.expenses.some(function (x) { return x.payer === pname || x.among.indexOf(pname) > -1; });
          if (used) throw new Error('This traveler has expenses');
        }
        sh.getRange(row, statusCol, 1, 3).setValues([[DELETED, clean_(b.by, 30) || 'Someone', new Date()]]);
      } else {
        if (isPeople) {
          var rname = String(sh.getRange(row, 2).getValue()).toLowerCase();
          if (active.some(function (n) { return n.toLowerCase() === rname; })) throw new Error('Name already in use');
        }
        sh.getRange(row, statusCol, 1, 3).setValues([['', '', '']]);
      }

    } else if (b.action === 'clear') {
      throw new Error('Clearing the trip is disabled. The owner can start a new trip in the Google Sheet.');

    } else {
      throw new Error('Unknown action');
    }
    SpreadsheetApp.flush();
    return json_(state_());
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Daily safety net: copies People and Expenses into hidden "Backup YYYY-MM-DD …" tabs
 * and removes backups older than BACKUP_DAYS. Add a time-driven trigger for it
 * (Apps Script → Triggers → Add trigger → backup → Time-driven → Day timer).
 * To restore: unhide a backup tab and copy its rows back.
 */
function backup() {
  var ss = ss_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
  var day = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  [PEOPLE, EXPENSES].forEach(function (name) {
    var src = ss.getSheetByName(name);
    if (!src) return;
    var title = 'Backup ' + day + ' ' + name;
    var old = ss.getSheetByName(title);
    if (old) ss.deleteSheet(old);
    var copy = src.copyTo(ss).setName(title);
    copy.hideSheet();
  });
  var cutoff = Utilities.formatDate(new Date(Date.now() - BACKUP_DAYS * 864e5), tz, 'yyyy-MM-dd');
  ss.getSheets().forEach(function (s) {
    var m = /^Backup (\d{4}-\d{2}-\d{2}) /.exec(s.getName());
    if (m && m[1] < cutoff) ss.deleteSheet(s);
  });
}
