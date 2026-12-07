/**
 * Trip Split — Google Sheets backend.
 * Paste this whole file into Extensions → Apps Script of your Google Sheet,
 * run setup() once, then Deploy → New deployment → Web app (see SETUP.md).
 */

// The Google Sheet this script stores data in (from its URL: /spreadsheets/d/<ID>/edit).
var SHEET_ID = '1QJE-gloYlPIAUZSiup2nVoKMy2OdLQTTcuEFXYn9YUQ';

function ss_() {
  return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive();
}

var PEOPLE = 'People';
var EXPENSES = 'Expenses';
var PEOPLE_HEADERS = ['ID', 'Name', 'Added'];
var EXPENSE_HEADERS = ['ID', 'Date', 'Description', 'Amount (₹)', 'Paid by', 'Split between', 'Type'];

/** Run once from the editor to create and format the tabs. */
function setup() {
  var ss = ss_();
  sheet_(PEOPLE, PEOPLE_HEADERS);
  var ex = sheet_(EXPENSES, EXPENSE_HEADERS);
  ex.getRange('B:B').setNumberFormat('dd mmm yyyy, h:mm am/pm');
  ex.getRange('D:D').setNumberFormat('₹#,##0.00');
  ex.setColumnWidth(3, 220);
  ex.setColumnWidth(6, 220);
  var first = ss.getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
}

function sheet_(name, headers) {
  var ss = ss_();
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e2f2ef');
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_(name, headers) {
  var sh = sheet_(name, headers);
  var n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, headers.length).getValues() : [];
}

function state_() {
  var people = rows_(PEOPLE, PEOPLE_HEADERS)
    .filter(function (r) { return r[0] && r[1]; })
    .map(function (r) { return { id: String(r[0]), name: String(r[1]) }; });
  var expenses = rows_(EXPENSES, EXPENSE_HEADERS)
    .filter(function (r) { return r[0]; })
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

function doGet() {
  return json_(state_());
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var b = JSON.parse(e.postData.contents);
    if (b.action === 'addPerson') {
      var name = clean_(b.name, 30);
      if (!name) throw new Error('Name required');
      var exists = state_().people.some(function (p) { return p.name.toLowerCase() === name.toLowerCase(); });
      if (!exists) sheet_(PEOPLE, PEOPLE_HEADERS).appendRow([String(b.id || Utilities.getUuid()), name, new Date()]);
    } else if (b.action === 'addExpense') {
      var amt = Number(b.amt);
      if (!(amt > 0)) throw new Error('Bad amount');
      var among = (b.among || []).map(function (n) { return clean_(n, 30); }).filter(String);
      if (!among.length) throw new Error('No one to split with');
      sheet_(EXPENSES, EXPENSE_HEADERS).appendRow([
        String(b.id || Utilities.getUuid()),
        new Date(Number(b.t) || Date.now()),
        String(b.desc || '').slice(0, 80),
        Math.round(amt * 100) / 100,
        clean_(b.payer, 30),
        among.join(', '),
        b.settle ? 'Settlement' : 'Expense'
      ]);
    } else if (b.action === 'del') {
      var tab = b.tab === PEOPLE ? PEOPLE : EXPENSES;
      var sh = sheet_(tab, tab === PEOPLE ? PEOPLE_HEADERS : EXPENSE_HEADERS);
      var ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
      for (var i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]) === String(b.id)) sh.deleteRow(i + 2);
      }
    } else if (b.action === 'clear') {
      [[PEOPLE, PEOPLE_HEADERS], [EXPENSES, EXPENSE_HEADERS]].forEach(function (t) {
        var s = sheet_(t[0], t[1]);
        if (s.getLastRow() > 1) s.deleteRows(2, s.getLastRow() - 1);
      });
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
