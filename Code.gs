/**
 * Personal Expense Tracker — Google Apps Script backend.
 * The Google Sheet this script is attached to is the database.
 * Tabs (created automatically): Transactions, Categories, Rules.
 */

var SHEETS = {
  TX: 'Transactions',
  CAT: 'Categories',
  RULES: 'Rules'
};

var TX_HEADERS = ['id', 'date', 'type', 'amount', 'category', 'payee', 'description',
  'mode', 'note', 'source', 'ref', 'importKey', 'createdAt', 'account', 'batchId'];
var CAT_HEADERS = ['name', 'kind', 'budget', 'order'];
var RULE_HEADERS = ['pattern', 'category', 'createdAt'];

// kind: expense = counts as spending, income = money in, excluded = ignored in totals
var DEFAULT_CATEGORIES = [
  ['Groceries', 'expense'], ['Food & Dining', 'expense'], ['Transport', 'expense'],
  ['Fuel', 'expense'], ['Rent', 'expense'], ['Bills & Recharges', 'expense'],
  ['Shopping', 'expense'], ['Health', 'expense'], ['Entertainment & Subscriptions', 'expense'],
  ['Travel', 'expense'], ['EMI & Loans', 'expense'], ['Credit Card Bill', 'expense'],
  ['Cash Withdrawal', 'excluded'], ['Other', 'expense'],
  ['Salary', 'income'], ['Interest', 'income'], ['Refunds & Cashback', 'income'], ['Other Income', 'income'],
  ['Investments & SIP', 'excluded'], ['Self Transfer', 'excluded']
];

var DEFAULT_RULES = [
  ['swiggy', 'Food & Dining'], ['zomato', 'Food & Dining'], ['eatsure', 'Food & Dining'],
  ['blinkit', 'Groceries'], ['zepto', 'Groceries'], ['bigbasket', 'Groceries'], ['instamart', 'Groceries'],
  ['dmart', 'Groceries'], ['jiomart', 'Groceries'],
  ['uber', 'Transport'], ['olacabs', 'Transport'], ['ola cabs', 'Transport'], ['rapido', 'Transport'], ['irctc', 'Travel'],
  ['makemytrip', 'Travel'], ['goibibo', 'Travel'], ['indigo', 'Travel'], ['redbus', 'Travel'],
  ['amazon', 'Shopping'], ['flipkart', 'Shopping'], ['myntra', 'Shopping'], ['ajio', 'Shopping'], ['meesho', 'Shopping'],
  ['airtel', 'Bills & Recharges'], ['jio', 'Bills & Recharges'], ['bescom', 'Bills & Recharges'],
  ['electricity', 'Bills & Recharges'], ['bsnl', 'Bills & Recharges'], ['vodafone', 'Bills & Recharges'],
  ['netflix', 'Entertainment & Subscriptions'], ['spotify', 'Entertainment & Subscriptions'],
  ['hotstar', 'Entertainment & Subscriptions'], ['bookmyshow', 'Entertainment & Subscriptions'],
  ['apollo', 'Health'], ['pharmeasy', 'Health'], ['1mg', 'Health'], ['netmeds', 'Health'],
  ['indianoil', 'Fuel'], ['iocl', 'Fuel'], ['hpcl', 'Fuel'], ['bpcl', 'Fuel'], ['petrol', 'Fuel'],
  ['zerodha', 'Investments & SIP'], ['groww', 'Investments & SIP'], ['mutual fund', 'Investments & SIP'],
  ['atm wdl', 'Cash Withdrawal'], ['atm cash', 'Cash Withdrawal'],
  ['salary', 'Salary'], ['int.pd', 'Interest'], ['interest', 'Interest'], ['credit interest', 'Interest'],
  ['cashback', 'Refunds & Cashback'], ['refund', 'Refunds & Cashback']
];

/* ---------------- Web app entry ---------------- */

function doGet() {
  // If the spreadsheet ID has not been initialized yet, show a clear setup message
  // instead of throwing the generic 'Run setup once...' error from the web app.
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) {
    return HtmlService.createHtmlOutput(
      '<!doctype html><html><head><meta name="viewport" content="width=device-width,initial-scale=1"><style>' +
      'body{font:16px/1.5 -apple-system,BlinkMacSystemFont,Segoe UI,Roboto,sans-serif;background:#f6f7f9;color:#191919;margin:0;display:grid;place-items:center;min-height:100vh;padding:24px;box-sizing:border-box}' +
      '.card{max-width:620px;background:#fff;border:1px solid #e3e6ea;border-radius:16px;padding:28px;box-shadow:0 8px 30px rgba(0,0,0,.08)}' +
      'h1{font-size:22px;margin:0 0 10px}ol{padding-left:22px}.muted{color:#666}' +
      '</style></head><body><div class="card"><h1>One-time setup needed</h1>' +
      '<p class="muted">Open the Google Sheet that stores your finance data, then open <b>Extensions → Apps Script</b> and run the <b>setup</b> function once. Return to this URL and reload.</p>' +
      '<ol><li>Open the spreadsheet.</li><li>Open Extensions → Apps Script.</li><li>Select <b>setup</b> and click Run.</li><li>Approve the permissions if prompted.</li><li>Reload this web app.</li></ol>' +
      '<p class="muted">You only need to do this once for this Apps Script project.</p></div></body></html>'
    ).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
  }
  ensureSetup_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Expenses Tracker')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

// Automatically initializes the spreadsheet ID when the bound spreadsheet is opened.
// This makes the one-time setup more forgiving for future deployments.
function onOpen() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return;
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
  ensureSetup_();
}

/* ---------------- Setup ---------------- */

function ensureSetup_() {
  var ss = spreadsheet_();
  var tx = ss.getSheetByName(SHEETS.TX);
  if (!tx) {
    tx = ss.insertSheet(SHEETS.TX);
    tx.getRange(1, 1, 1, TX_HEADERS.length).setValues([TX_HEADERS]).setFontWeight('bold');
    tx.setFrozenRows(1);
    // keep id, date, ref, importKey as plain text so Sheets doesn't reformat them
    tx.getRange('A:B').setNumberFormat('@');
    tx.getRange('K:M').setNumberFormat('@');
  }
  if (tx.getMaxColumns() < TX_HEADERS.length) tx.insertColumnsAfter(tx.getMaxColumns(), TX_HEADERS.length - tx.getMaxColumns());
  var oldHeaders = tx.getRange(1, 1, 1, TX_HEADERS.length).getValues()[0];
  TX_HEADERS.forEach(function(h,i) { if (!oldHeaders[i]) tx.getRange(1,i+1).setValue(h); else if (oldHeaders[i] !== h) throw new Error('Unexpected Transactions header: '+oldHeaders[i]); });
  var cat = ss.getSheetByName(SHEETS.CAT);
  if (!cat) {
    cat = ss.insertSheet(SHEETS.CAT);
    cat.getRange(1, 1, 1, CAT_HEADERS.length).setValues([CAT_HEADERS]).setFontWeight('bold');
    cat.setFrozenRows(1);
    var rows = DEFAULT_CATEGORIES.map(function (c, i) { return [c[0], c[1], '', i + 1]; });
    cat.getRange(2, 1, rows.length, CAT_HEADERS.length).setValues(rows);
  }
  var rules = ss.getSheetByName(SHEETS.RULES);
  if (!rules) {
    rules = ss.insertSheet(SHEETS.RULES);
    rules.getRange(1, 1, 1, RULE_HEADERS.length).setValues([RULE_HEADERS]).setFontWeight('bold');
    rules.setFrozenRows(1);
    var now = nowIso_();
    var r = DEFAULT_RULES.map(function (x) { return [x[0], x[1], now]; });
    rules.getRange(2, 1, r.length, RULE_HEADERS.length).setValues(r);
  }
  // remove the blank default sheet if it is still empty
  var s1 = ss.getSheetByName('Sheet1');
  if (s1 && ss.getSheets().length > 1 && s1.getLastRow() === 0) ss.deleteSheet(s1);
}

/** Run once from the spreadsheet-bound editor to initialize the project. */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open the spreadsheet first, then run setup from Extensions → Apps Script.');
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
  ensureSetup_();
  return 'Setup complete for: ' + ss.getName();
}
function spreadsheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  // Helpful fallback when called from the spreadsheet-bound editor / trigger.
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', active.getId());
    return active;
  }
  throw new Error('Open the spreadsheet and run setup once from Extensions → Apps Script.');
}

/* ---------------- Helpers ---------------- */

function sheet_(name) { return spreadsheet_().getSheetByName(name); }

function nowIso_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss");
}

function uid_() { return Utilities.getUuid().slice(0, 8) + Date.now().toString(36); }

function cellStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v);
}

function readTable_(name, headers) {
  var sh = sheet_(name);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2, 1, last - 1, headers.length).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (row.join('') === '') continue;
    var o = { _row: i + 2 };
    for (var j = 0; j < headers.length; j++) o[headers[j]] = row[j];
    out.push(o);
  }
  return out;
}

function txToRow_(t) {
  return TX_HEADERS.map(function (h) {
    var v = t[h];
    if (h === 'amount') return Number(v) || 0;
    return safeText_(v);
  });
}

function safeText_(v) { var s = v == null ? '' : String(v); return /^[\s]*[=+@-]/.test(s) ? "'" + s : s; }
function cleanTx_(t) {
  var out = {};
  TX_HEADERS.forEach(function (h) { out[h] = h === 'amount' ? Number(t[h]) || 0 : cellStr_(t[h]); });
  return out;
}

function findRowById_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function validateTx_(t) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(t.date || ''))) throw new Error('Invalid date');
  var d = new Date(t.date + 'T00:00:00Z');
  if (!isFinite(d.getTime()) || d.toISOString().slice(0,10) !== t.date) throw new Error('Invalid calendar date');
  if (!isFinite(Number(t.amount)) || !(Number(t.amount) > 0)) throw new Error('Amount must be more than 0');
  if (t.type !== 'expense' && t.type !== 'income') throw new Error('Invalid type');
  validateCategory_(t.category,t.type);
}

function validateCategory_(name,type) {
  if (!name) return;
  var c = readTable_(SHEETS.CAT,CAT_HEADERS).filter(function(x){return x.name===name;})[0];
  if (!c || (c.kind !== 'excluded' && c.kind !== type)) throw new Error('Category does not match transaction type: '+name);
}
/* ---------------- API called from the app ---------------- */

function getData() {
  ensureSetup_();
  var tx = readTable_(SHEETS.TX, TX_HEADERS).map(function (t) { return cleanTx_(t); });
  var cats = readTable_(SHEETS.CAT, CAT_HEADERS).map(function (c) {
    return { name: cellStr_(c.name), kind: cellStr_(c.kind) || 'expense',
      budget: Number(c.budget) || 0, order: Number(c.order) || 0 };
  }).filter(function (c) { return c.name; });
  cats.sort(function (a, b) { return a.order - b.order; });
  var rules = readTable_(SHEETS.RULES, RULE_HEADERS).map(function (r) {
    return { pattern: cellStr_(r.pattern).toLowerCase(), category: cellStr_(r.category) };
  }).filter(function (r) { return r.pattern && r.category; });
  return { transactions: tx, categories: cats, rules: rules };
}

function addTransaction(t) {
  validateTx_(t);
  return withLock_(function () {
    t.id = uid_();
    t.createdAt = nowIso_();
    t.source = t.source || 'manual';
    sheet_(SHEETS.TX).appendRow(txToRow_(t));
    return cleanTx_(t);
  });
}

function updateTransaction(t) {
  validateTx_(t);
  return withLock_(function () {
    var sh = sheet_(SHEETS.TX);
    var row = findRowById_(sh, t.id);
    if (row < 0) throw new Error('Transaction not found');
    var existing = sh.getRange(row, 1, 1, TX_HEADERS.length).getValues()[0];
    var merged = {};
    TX_HEADERS.forEach(function (h, j) { merged[h] = t.hasOwnProperty(h) ? t[h] : existing[j]; });
    sh.getRange(row, 1, 1, TX_HEADERS.length).setValues([txToRow_(merged)]);
    return cleanTx_(merged);
  });
}

function deleteTransaction(id) {
  return withLock_(function () {
    var sh = sheet_(SHEETS.TX);
    var row = findRowById_(sh, id);
    if (row > 0) sh.deleteRow(row);
    return true;
  });
}

/** Set the category on many transactions at once. updates = [{id, category}] */
function setCategories(updates) {
  return withLock_(function () {
    var sh = sheet_(SHEETS.TX);
    var last = sh.getLastRow();
    if (last < 2 || !updates.length) return 0;
    var col = TX_HEADERS.indexOf('category') + 1;
    var ids = sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); });
    var cats = sh.getRange(2, col, last - 1, 1).getValues();
    var map = Object.create(null);
    var types = sh.getRange(2, 3, last-1, 1).getValues();
    updates.forEach(function (u) { var i=ids.indexOf(String(u.id)); if(i>=0) { validateCategory_(u.category,types[i][0]); map[u.id]=safeText_(u.category); } });
    var n = 0;
    for (var i = 0; i < ids.length; i++) {
      if (Object.prototype.hasOwnProperty.call(map,ids[i])) { cats[i][0] = map[ids[i]]; n++; }
    }
    sh.getRange(2, col, last - 1, 1).setValues(cats);
    return n;
  });
}

/**
 * Import parsed statement rows.
 * payload = { rows: [tx...], merges: [{id, importKey, ref, description, date}] }
 * Rows whose importKey already exists are skipped (safe to re-import overlapping statements).
 */
function importTransactions(payload) {
  return withLock_(function () {
    var sh = sheet_(SHEETS.TX);
    var existing = readTable_(SHEETS.TX, TX_HEADERS);
    var keys = {};
    existing.forEach(function (t) { if (t.importKey) keys[JSON.stringify([String(t.account || ''),String(t.importKey)])] = true; });

    var now = nowIso_(), batch = uid_();
    var toAdd = [];
    var skipped = 0;
    (payload.rows || []).forEach(function (t) {
      if (!t.account || !t.importKey) throw new Error('Import requires account and key');
      var key = JSON.stringify([String(t.account),String(t.importKey)]);
      if (keys[key]) { skipped++; return; }
      validateTx_(t);
      keys[key] = true;
      t.id = uid_();
      t.createdAt = now;
      t.source = 'import';
      t.batchId = batch;
      toAdd.push(txToRow_(t));
    });
    if (toAdd.length) {
      sh.getRange(sh.getLastRow() + 1, 1, toAdd.length, TX_HEADERS.length).setValues(toAdd);
    }

    return { added: toAdd.length, skipped: skipped, merged: 0 };
  });
}

/* ---------------- Rules ---------------- */

function saveRule(pattern, category) {
  pattern = String(pattern || '').trim().toLowerCase();
  if (!pattern || !category) throw new Error('Rule needs a pattern and a category');
  return withLock_(function () {
    var sh = sheet_(SHEETS.RULES);
    var rules = readTable_(SHEETS.RULES, RULE_HEADERS);
    for (var i = 0; i < rules.length; i++) {
      if (String(rules[i].pattern).toLowerCase() === pattern) {
        sh.getRange(rules[i]._row, 2).setValue(category);
        return true;
      }
    }
    sh.appendRow([pattern, category, nowIso_()]);
    return true;
  });
}

function deleteRule(pattern) {
  pattern = String(pattern || '').toLowerCase();
  return withLock_(function () {
    var sh = sheet_(SHEETS.RULES);
    var rules = readTable_(SHEETS.RULES, RULE_HEADERS);
    for (var i = rules.length - 1; i >= 0; i--) {
      if (String(rules[i].pattern).toLowerCase() === pattern) sh.deleteRow(rules[i]._row);
    }
    return true;
  });
}

/* ---------------- Categories ---------------- */

/** Replace the full category list. Renames are passed as {from: to} and applied to transactions and rules. */
function saveCategories(list, renames) {
  return withLock_(function () {
    var sh = sheet_(SHEETS.CAT);
    var last = sh.getLastRow();
    var names = Object.create(null);
    list.forEach(function(c){var n=String(c.name||'').trim();if(!n||names[n.toLowerCase()]||!/^(expense|income|excluded)$/.test(c.kind)||/^[\s]*[=+@-]/.test(n))throw new Error('Invalid or duplicate category: '+n);names[n.toLowerCase()]=true;});
    readTable_(SHEETS.TX,TX_HEADERS).forEach(function(t){var n=(renames||{})[t.category]||t.category;if(n&&!list.some(function(c){return c.name===n&&(c.kind==='excluded'||c.kind===t.type);}))throw new Error('Category in use or incompatible: '+n);});
    if (last > 1) sh.getRange(2, 1, last - 1, CAT_HEADERS.length).clearContent();
    var rows = list.map(function (c, i) {
      return [String(c.name).trim(), c.kind || 'expense', Number(c.budget) || '', i + 1];
    }).filter(function (r) { return r[0]; });
    if (rows.length) sh.getRange(2, 1, rows.length, CAT_HEADERS.length).setValues(rows);

    renames = renames || {};
    var froms = Object.keys(renames);
    if (froms.length) {
      [[SHEETS.TX, TX_HEADERS.indexOf('category') + 1], [SHEETS.RULES, 2]].forEach(function (p) {
        var s = sheet_(p[0]);
        var n = s.getLastRow();
        if (n < 2) return;
        var rng = s.getRange(2, p[1], n - 1, 1);
        var vals = rng.getValues();
        var changed = false;
        vals.forEach(function (v) {
          if (renames.hasOwnProperty(v[0])) { v[0] = renames[v[0]]; changed = true; }
        });
        if (changed) rng.setValues(vals);
      });
    }
    return true;
  });
}

/* ---------------- Backup ---------------- */

/** Makes a dated copy of the whole spreadsheet in your Google Drive. */
function backupNow() {
  var ss = spreadsheet_();
  var name = ss.getName() + ' — backup ' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HHmm');
  var copy = ss.copy(name);
  return { name: name, url: copy.getUrl() };
}
