'use strict';

const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const ROOT_DIR = path.resolve(__dirname, '..');
const CODE_PATH = path.join(ROOT_DIR, 'Code.gs');
const SAMPLE_CSV = fs.readFileSync(path.join(__dirname, 'sample_daily_report.csv'), 'utf8');
const SAMPLE_DAILY_HTML = fs.readFileSync(path.join(__dirname, 'sample_daily_email.html'), 'utf8');
const SAMPLE_PAYOUT_HTML = fs.readFileSync(path.join(__dirname, 'sample_payout_email.html'), 'utf8');

// ============================================================================
// MOCK APPS SCRIPT RUNTIME
// ============================================================================

class MockRange {
  constructor(sheet, row, col, numRows, numCols) {
    this.sheet = sheet;
    this.row = row;
    this.col = col;
    this.numRows = numRows;
    this.numCols = numCols;
  }

  getValues() {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const rowArr = [];
      for (let c = 0; c < this.numCols; c++) {
        rowArr.push(this.sheet._getCell(this.row + r, this.col + c));
      }
      out.push(rowArr);
    }
    return out;
  }

  getValue() {
    return this.sheet._getCell(this.row, this.col);
  }

  getFormula() {
    const v = this.getValue();
    return typeof v === 'string' && v.startsWith('=') ? v : '';
  }

  setValues(values) {
    assert.strictEqual(values.length, this.numRows, 'setValues row count mismatch');
    for (let r = 0; r < this.numRows; r++) {
      assert.strictEqual(values[r].length, this.numCols, 'setValues col count mismatch');
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._setCell(this.row + r, this.col + c, values[r][c]);
      }
    }
    return this;
  }

  clearContent() {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._setCell(this.row + r, this.col + c, '');
      }
    }
    return this;
  }

  setBackground() { return this; }
  setFontColor() { return this; }
  setFontWeight() { return this; }
  setFontSize() { return this; }
  setFontStyle() { return this; }
  setNumberFormat() { return this; }
  setDataValidation() { return this; }
}

class MockSheet {
  constructor(name) {
    this.name = name;
    this.grid = [];
    this.frozenRows = 0;
    this.maxRows = 1000;
    this.maxCols = 26;
  }

  getName() { return this.name; }
  setFrozenRows(n) { this.frozenRows = n; }
  getMaxRows() { return Math.max(this.maxRows, this.grid.length); }
  getMaxColumns() { return this.maxCols; }
  insertRowsAfter(_, n) { this.maxRows += n; }
  insertColumnsAfter(_, n) { this.maxCols += n; }

  clearContents() {
    this.grid = [];
  }

  _getCell(r, c) {
    if (r - 1 >= this.grid.length) return '';
    const row = this.grid[r - 1];
    if (!row || c - 1 >= row.length) return '';
    const v = row[c - 1];
    return v === undefined ? '' : v;
  }

  _setCell(r, c, val) {
    while (this.grid.length < r) this.grid.push([]);
    const row = this.grid[r - 1];
    while (row.length < c) row.push('');
    row[c - 1] = val;
  }

  getLastRow() {
    for (let r = this.grid.length - 1; r >= 0; r--) {
      if (this.grid[r].some((v) => v !== '' && v !== null && v !== undefined)) {
        return r + 1;
      }
    }
    return 0;
  }

  getLastColumn() {
    let maxC = 0;
    for (let r = 0; r < this.grid.length; r++) {
      for (let c = this.grid[r].length - 1; c >= 0; c--) {
        if (this.grid[r][c] !== '' && this.grid[r][c] !== null && this.grid[r][c] !== undefined) {
          if (c + 1 > maxC) maxC = c + 1;
          break;
        }
      }
    }
    return maxC;
  }

  getRange(a, b, c, d) {
    if (typeof a === 'string') {
      const m = a.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
      if (!m) throw new Error('Invalid A1 range: ' + a);
      const col1 = letterToCol(m[1]);
      const row1 = Number(m[2]);
      const col2 = m[3] ? letterToCol(m[3]) : col1;
      const row2 = m[4] ? Number(m[4]) : row1;
      return new MockRange(this, row1, col1, row2 - row1 + 1, col2 - col1 + 1);
    }
    return new MockRange(this, a, b, c || 1, d || 1);
  }
}

function letterToCol(letters) {
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    n = n * 26 + (letters.charCodeAt(i) - 64);
  }
  return n;
}

class MockSpreadsheet {
  constructor() {
    this.sheets = {};
    this.tz = 'Asia/Jakarta';
  }
  getSpreadsheetTimeZone() { return this.tz; }
  setSpreadsheetTimeZone(tz) { this.tz = tz; }
  getSheetByName(name) { return this.sheets[name] || null; }
  insertSheet(name) {
    const s = new MockSheet(name);
    this.sheets[name] = s;
    return s;
  }
}

class MockAttachment {
  constructor(name, content) {
    this.name = name;
    this.content = content;
  }
  getName() { return this.name; }
  getDataAsString() { return this.content; }
}

class MockMessage {
  constructor({ id, subject, date, htmlBody = '', plainBody = '', attachments = [], thread }) {
    this._id = id;
    this._subject = subject;
    this._date = date instanceof Date ? date : new Date(date);
    this._htmlBody = htmlBody;
    this._plainBody = plainBody;
    this._attachments = attachments;
    this._thread = thread;
  }
  getId() { return this._id; }
  getSubject() { return this._subject; }
  getDate() { return this._date; }
  getBody() { return this._htmlBody; }
  getPlainBody() { return this._plainBody; }
  getAttachments() { return this._attachments; }
  getThread() { return this._thread; }
}

class MockThread {
  constructor(id, labels = []) {
    this._id = id;
    this.labels = new Set(labels);
    this.messages = [];
  }
  getId() { return this._id; }
  getMessages() { return this.messages; }
  addLabel(labelObj) { this.labels.add(labelObj.name); }
  hasLabel(name) { return this.labels.has(name); }
}

function createSandbox(options = {}) {
  const ss = new MockSpreadsheet();
  const threads = options.threads || [];
  const urlResponses = options.urlResponses || {};
  const userLabels = new Map();
  const logs = [];
  const triggers = [];

  const mockCsvParse = (text, delimiter = ',') => {
    const rows = [];
    let row = [];
    let field = '';
    let inQuotes = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      const next = text[i + 1] || '';
      if (inQuotes) {
        if (ch === '"' && next === '"') { field += '"'; i++; }
        else if (ch === '"') { inQuotes = false; }
        else { field += ch; }
      } else {
        if (ch === '"') { inQuotes = true; }
        else if (ch === delimiter) { row.push(field); field = ''; }
        else if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
        else { field += ch; }
      }
    }
    row.push(field);
    rows.push(row);
    return rows;
  };

  const sandbox = {
    console,
    Date,
    Math,
    Number,
    String,
    Array,
    Object,
    RegExp,
    Error,
    JSON,
    isNaN,
    isFinite,
    Logger: {
      log: (msg) => logs.push(String(msg))
    },
    LockService: {
      getScriptLock: () => ({
        tryLock: () => true,
        releaseLock: () => {}
      })
    },
    Utilities: {
      parseCsv: mockCsvParse,
      unzip: (blob) => (blob._zipEntries || [])
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      getUi: () => { throw new Error('Headless test environment'); },
      newDataValidation: () => ({
        requireValueInList: function () { return this; },
        setAllowInvalid: function () { return this; },
        build: function () { return {}; }
      })
    },
    GmailApp: {
      search: (query) => {
        const includeMatch = [...query.matchAll(/(?:^|\s)label:([^\s]+)/g)].map((m) => m[1]);
        const excludeMatch = [...query.matchAll(/-label:([^\s]+)/g)].map((m) => m[1]);
        return threads.filter((th) => {
          const okInc = includeMatch.every((l) => th.hasLabel(l));
          const okExc = excludeMatch.every((l) => !th.hasLabel(l));
          return okInc && okExc;
        });
      },
      getUserLabelByName: (name) => userLabels.get(name) || null,
      createLabel: (name) => {
        const lbl = { name };
        userLabels.set(name, lbl);
        return lbl;
      }
    },
    UrlFetchApp: {
      fetch: (url) => {
        const res = urlResponses[url] || { code: 404, body: '<Error><Code>AccessDenied</Code></Error>', headers: {} };
        return {
          getResponseCode: () => res.code,
          getContentText: () => res.body,
          getAllHeaders: () => res.headers || {},
          getBlob: () => ({ _zipEntries: res.zipEntries || [] })
        };
      }
    },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (t) => {
        const idx = triggers.indexOf(t);
        if (idx !== -1) triggers.splice(idx, 1);
      },
      newTrigger: (fnName) => {
        const spec = { handler: fnName, hour: null, minute: null, tz: null };
        return {
          timeBased() { return this; },
          everyDays() { return this; },
          atHour(h) { spec.hour = h; return this; },
          nearMinute(m) { spec.minute = m; return this; },
          inTimezone(tz) { spec.tz = tz; return this; },
          create() {
            const triggerObj = {
              getHandlerFunction: () => spec.handler,
              spec
            };
            triggers.push(triggerObj);
            return triggerObj;
          }
        };
      }
    }
  };

  vm.createContext(sandbox);
  const code = fs.readFileSync(CODE_PATH, 'utf8');
  vm.runInContext(code, sandbox, { filename: 'Code.gs' });

  return { sandbox, ss, logs, triggers, userLabels };
}

function makeThread({ id, labels, messages }) {
  const th = new MockThread(id, labels);
  th.messages = messages.map((m) => new MockMessage({ ...m, thread: th }));
  return th;
}

// ============================================================================
// TEST CASES
// ============================================================================

const tests = [];
function test(name, fn) {
  tests.push({ name, fn });
}

test('1. normalizeNumber parses IDR, negative MDR, US, and blank formats', () => {
  const { sandbox } = createSandbox();
  assert.strictEqual(sandbox.normalizeNumber('Rp95.000,00'), 95000);
  assert.strictEqual(sandbox.normalizeNumber('Rp 100.000,00'), 100000);
  assert.strictEqual(sandbox.normalizeNumber('-Rp 500,00'), -500);
  assert.strictEqual(sandbox.normalizeNumber('Rp 0,00'), 0);
  assert.strictEqual(sandbox.normalizeNumber('5000'), 5000);
  assert.strictEqual(sandbox.normalizeNumber('5000.0'), 5000);
  assert.strictEqual(sandbox.normalizeNumber('250.50'), 250.5);
  assert.strictEqual(sandbox.normalizeNumber('1,250,000.50'), 1250000.5);
  assert.strictEqual(sandbox.normalizeNumber('1.250.000'), 1250000);
  assert.strictEqual(sandbox.normalizeNumber('(25.000)'), -25000);
  assert.strictEqual(sandbox.normalizeNumber(''), 0);
  assert.strictEqual(sandbox.normalizeNumber('-'), 0);
});

test('2. normalizeDate parses ISO +07:00, DD-MM-YYYY, and Midtrans Payout Details dates in Asia/Jakarta', () => {
  const { sandbox } = createSandbox();

  const d1 = sandbox.normalizeDate('2026-12-25T16:44:27.000+07:00');
  assert.strictEqual(sandbox.formatJakartaDateKey_(d1), '2026-12-25');

  // Late-night WIB timestamp must still stay on 2026-12-25 (not shift to Dec 26 or Dec 24)
  const dLate = sandbox.normalizeDate('2026-12-25T23:55:00.000+07:00');
  assert.strictEqual(sandbox.formatJakartaDateKey_(dLate), '2026-12-25');

  const d2 = sandbox.normalizeDate('24-12-2026');
  assert.strictEqual(sandbox.formatJakartaDateKey_(d2), '2026-12-24');

  const d3 = sandbox.normalizeDate('Dec 25 2026, 06:25');
  assert.strictEqual(sandbox.formatJakartaDateKey_(d3), '2026-12-25');

  assert.strictEqual(sandbox.normalizeDate(''), null);
});

test('3. CSV parser handles UTF-8 BOM, CRLF, quoted commas, and semicolon delimiters', () => {
  const { sandbox } = createSandbox();
  const semicolonBomCsv = '\uFEFFPayment Type;Transaction time;Order ID;Currency;Amount;Transaction status\r\n' +
    'QRIS;2026-12-25T10:00:00+07:00;\'ORD-SEMI-1;IDR;"15.000,00";settlement\r\n';
  const parsed = sandbox.parseDailyCsvRecords_(semicolonBomCsv, 'csv_attachment');
  assert.strictEqual(parsed.ok, true);
  assert.strictEqual(parsed.rows.length, 1);
  assert.strictEqual(parsed.rows[0].orderId, 'ORD-SEMI-1');
  assert.strictEqual(parsed.rows[0].amount, 15000);
  assert.strictEqual(parsed.rows[0].status, 'settlement');
  assert.strictEqual(parsed.rows[0]._composite_key, 'ORD-SEMI-1|Payment');
});

test('4. setupSheet creates all 5 tabs, builds IFERROR dynamic formulas, and preserves user inputs on re-run', () => {
  const { sandbox, ss } = createSandbox();
  sandbox.setupSheet();

  assert.ok(ss.getSheetByName('Raw_Transactions'));
  assert.ok(ss.getSheetByName('Raw_Payouts'));
  assert.ok(ss.getSheetByName('Manual_Expenses'));
  assert.ok(ss.getSheetByName('Summary_PnL'));
  assert.ok(ss.getSheetByName('Sync_Log'));

  const summary = ss.getSheetByName('Summary_PnL');
  const janRevenueFormula = summary.getRange('B6').getValue();
  assert.ok(janRevenueFormula.includes('IFERROR(SUMIFS('), 'Revenue formula must use IFERROR + SUMIFS');
  assert.ok(janRevenueFormula.includes('"settlement"'), 'Revenue formula must filter settlement only');
  assert.ok(janRevenueFormula.includes('"Payment"'), 'Revenue formula must filter Payment type');

  // Verify user-entered Report Year & Received in Bank survive re-running setupSheet()
  summary.getRange('B2').setValues([[2026]]);
  summary.getRange('D23').setValues([[99500]]);
  sandbox.setupSheet();
  assert.strictEqual(summary.getRange('B2').getValue(), 2026);
  assert.strictEqual(summary.getRange('D23').getValue(), 99500);
});

test('5. Tier 2 CSV download link syncs 20 orders (decodes &amp;, strips leading apostrophe) and is idempotent', () => {
  const signedUrl = 'https://example-reports.oss-ap-southeast-5.aliyuncs.com/reports/DEMO_25-12-2026.csv?x-oss-expires=172800&x-oss-sig=ok';
  const htmlEncodedUrl = signedUrl.replace(/&/g, '&amp;');
  const html = `<html><body><a href="${htmlEncodedUrl}">Download Report</a></body></html>`;

  const th = makeThread({
    id: 'th-daily-25',
    labels: ['Midtrans-Daily'],
    messages: [{
      id: 'msg-daily-25',
      subject: 'Midtrans Daily Report for 25-12-2026',
      date: '2026-12-27T04:04:00+07:00',
      htmlBody: html
    }]
  });

  const { sandbox, ss } = createSandbox({
    threads: [th],
    urlResponses: {
      [signedUrl]: { code: 200, body: SAMPLE_CSV, headers: { 'Content-Type': 'text/csv' } }
    }
  });

  sandbox.setupSheet();
  const run1 = sandbox.syncMidtransDailyReports();
  assert.strictEqual(run1.messagesProcessed, 1);
  assert.strictEqual(run1.rowsAdded, 20);
  assert.strictEqual(run1.rowsUpdated, 0);
  assert.strictEqual(th.hasLabel('Midtrans-Processed'), true);

  const txnSheet = ss.getSheetByName('Raw_Transactions');
  const headers = txnSheet.getRange(1, 1, 1, txnSheet.getLastColumn()).getValues()[0];
  const orderCol = headers.indexOf('Order ID');
  const amountCol = headers.indexOf('Amount');
  const sourceCol = headers.indexOf('_source_type');
  const data = txnSheet.getRange(2, 1, txnSheet.getLastRow() - 1, headers.length).getValues();

  assert.strictEqual(data.length, 20);
  assert.strictEqual(data[0][orderCol], 'ORD-DEMO-1001', 'Leading apostrophe must be stripped');
  assert.strictEqual(data[0][sourceCol], 'csv_link');
  const totalGross = data.reduce((sum, r) => sum + r[amountCol], 0);
  assert.strictEqual(totalGross, 100000);

  // Re-run on same email (even if Midtrans-Processed label removed) must be 100% idempotent
  th.labels.delete('Midtrans-Processed');
  const run2 = sandbox.syncMidtransDailyReports();
  assert.strictEqual(run2.rowsAdded, 0);
  assert.strictEqual(run2.rowsUpdated, 0);
  assert.strictEqual(run2.rowsSkipped, 20);
  assert.strictEqual(txnSheet.getLastRow() - 1, 20);
});

test('6. Tier 3 HTML summary fallback handles expired OSS link (nested tables) and is superseded when CSV arrives', () => {
  const thExpired = makeThread({
    id: 'th-daily-24-expired',
    labels: ['Midtrans-Daily'],
    messages: [{
      id: 'msg-daily-24-expired',
      subject: 'Midtrans Daily Report for 24-12-2026',
      date: '2026-12-26T04:04:00+07:00',
      htmlBody: SAMPLE_DAILY_HTML
    }]
  });

  const threads = [thExpired];
  const { sandbox, ss } = createSandbox({
    threads,
    urlResponses: {
      // Simulate Aliyun OSS 403 expired response
      'https://example-reports.oss-ap-southeast-5.aliyuncs.com/reports/DEMO_24-12-2026.csv?x-oss-expires=172800&x-oss-signature=expired_sig': {
        code: 403,
        body: '<?xml version="1.0"?><Error><Code>AccessDenied</Code><Message>Request has expired.</Message></Error>'
      }
    }
  });

  sandbox.setupSheet();
  const res1 = sandbox.syncMidtransDailyReports();
  assert.strictEqual(res1.htmlFallbackUsed, 1);
  assert.strictEqual(res1.rowsAdded, 2);

  const txnSheet = ss.getSheetByName('Raw_Transactions');
  const headers = txnSheet.getRange(1, 1, 1, txnSheet.getLastColumn()).getValues()[0];
  const ptCol = headers.indexOf('Payment Type');
  const amtCol = headers.indexOf('Amount');
  const srcCol = headers.indexOf('_source_type');

  let rows = txnSheet.getRange(2, 1, txnSheet.getLastRow() - 1, headers.length).getValues();
  assert.strictEqual(rows.length, 2);
  assert.strictEqual(rows[0][ptCol], 'QRIS');
  assert.strictEqual(rows[0][amtCol], 95000);
  assert.strictEqual(rows[1][ptCol], 'GO-PAY', 'GOPAY in HTML must normalize to GO-PAY');
  assert.strictEqual(rows[1][amtCol], 10000);
  assert.strictEqual(rows[0][srcCol], 'html_fallback');

  // Now simulate full CSV arriving later for 2026-12-24 -> must supersede html_fallback rows!
  const csv24 = 'Payment Type,Transaction time,Order ID,Currency,Amount,Transaction status\n' +
    'QRIS,2026-12-24T12:00:00+07:00,\'ORD-24-1,IDR,95000,settlement\n' +
    'GO-PAY,2026-12-24T13:00:00+07:00,\'ORD-24-2,IDR,10000,settlement\n';
  threads.push(makeThread({
    id: 'th-daily-24-csv',
    labels: ['Midtrans-Daily'],
    messages: [{
      id: 'msg-daily-24-csv',
      subject: 'Midtrans Daily Report for 24-12-2026 (Resend)',
      date: '2026-12-26T09:00:00+07:00',
      attachments: [new MockAttachment('report_24.csv', csv24)]
    }]
  }));

  const res2 = sandbox.syncMidtransDailyReports();
  assert.strictEqual(res2.rowsAdded, 2);
  rows = txnSheet.getRange(2, 1, txnSheet.getLastRow() - 1, headers.length).getValues();
  assert.strictEqual(rows.length, 2, 'Old html_fallback rows must be superseded to prevent 2x revenue');
  assert.strictEqual(rows[0][srcCol], 'csv_attachment');
});

test('7. Header drift appends new columns to right end & status transitions update in place', () => {
  const csvDay1 = 'Payment Type,Transaction time,Order ID,Currency,Amount,Transaction status\n' +
    'QRIS,2026-12-25T10:00:00+07:00,\'ORD-UPD-1,IDR,50000,pending\n';
  const csvDay2 = 'Payment Type,Transaction time,Order ID,Currency,Amount,Transaction status,Refund Type,Transaction Split\n' +
    'QRIS,2026-12-25T10:00:00+07:00,\'ORD-UPD-1,IDR,50000,settlement,none,split_A\n';

  const th1 = makeThread({
    id: 'th-1',
    labels: ['Midtrans-Daily'],
    messages: [{
      id: 'm1',
      subject: 'Midtrans Daily Report for 25-12-2026',
      date: '2026-12-26T04:00:00+07:00',
      attachments: [new MockAttachment('d1.csv', csvDay1)]
    }]
  });
  const th2 = makeThread({
    id: 'th-2',
    labels: ['Midtrans-Daily'],
    messages: [{
      id: 'm2',
      subject: 'Midtrans Daily Report for 25-12-2026 (Updated)',
      date: '2026-12-27T04:00:00+07:00',
      attachments: [new MockAttachment('d2.csv', csvDay2)]
    }]
  });

  // Intentionally pass newest thread first to verify oldest-to-newest sorting!
  const { sandbox, ss } = createSandbox({ threads: [th2, th1] });
  sandbox.setupSheet();
  const stats = sandbox.syncMidtransDailyReports();

  assert.strictEqual(stats.rowsAdded, 1);
  assert.strictEqual(stats.rowsUpdated, 1);

  const txnSheet = ss.getSheetByName('Raw_Transactions');
  const headers = txnSheet.getRange(1, 1, 1, txnSheet.getLastColumn()).getValues()[0];
  assert.strictEqual(headers[0], 'Payment Type', 'Existing columns must never shift');
  assert.strictEqual(headers[headers.length - 2], 'Refund Type');
  assert.strictEqual(headers[headers.length - 1], 'Transaction Split');

  const row = txnSheet.getRange(2, 1, 1, headers.length).getValues()[0];
  assert.strictEqual(row[headers.indexOf('Transaction status')], 'settlement', 'Newer status must overwrite older pending');
  assert.strictEqual(row[headers.indexOf('Transaction Split')], 'split_A');
});

test('8. Unsupported attachment (.xlsx) without CSV/summary skips Midtrans-Processed label and logs warning', () => {
  const th = makeThread({
    id: 'th-xlsx',
    labels: ['Midtrans-Daily'],
    messages: [{
      id: 'm-xlsx',
      subject: 'Midtrans Daily Report for 25-12-2026',
      date: '2026-12-27T04:00:00+07:00',
      htmlBody: '<p>See attached Excel file.</p>',
      attachments: [new MockAttachment('report.xlsx', 'binary')]
    }]
  });

  const { sandbox } = createSandbox({ threads: [th] });
  sandbox.setupSheet();
  const stats = sandbox.syncMidtransDailyReports();

  assert.strictEqual(stats.messagesProcessed, 0);
  assert.ok(stats.warnings.some((w) => w.includes('Unsupported attachment format')));
  assert.strictEqual(th.hasLabel('Midtrans-Processed'), false, 'Must NOT apply processed label on failure');
});

test('9. Payout Request email auto-sync parses Payout Summary HTML cleanly & deduplicateRawPayouts cleans manual pastes', () => {
  const thPayout = makeThread({
    id: 'th-payout-1',
    labels: ['Midtrans-Payout'],
    messages: [{
      id: 'msg-payout-1',
      subject: 'Payout Request',
      date: '2026-12-27T04:28:00+07:00',
      htmlBody: SAMPLE_PAYOUT_HTML
    }]
  });

  const { sandbox, ss } = createSandbox({ threads: [thPayout] });
  sandbox.setupSheet();
  const res1 = sandbox.syncMidtransPayoutEmails();

  assert.strictEqual(res1.messagesProcessed, 1);
  assert.strictEqual(res1.rowsAdded, 1);
  assert.strictEqual(thPayout.hasLabel('Midtrans-Processed'), true);

  const payoutSheet = ss.getSheetByName('Raw_Payouts');
  const headers = payoutSheet.getRange(1, 1, 1, payoutSheet.getLastColumn()).getValues()[0];
  let row = payoutSheet.getRange(2, 1, 1, headers.length).getValues()[0];

  assert.strictEqual(row[headers.indexOf('Payout ID')], 'P790918486');
  assert.strictEqual(row[headers.indexOf('Gross Amount')], 100000);
  assert.strictEqual(row[headers.indexOf('Total MDR')], 500, 'Negative -Rp 500,00 must store as positive cost 500');
  assert.strictEqual(row[headers.indexOf('Payable (Nett)')], 99500);
  assert.strictEqual(row[headers.indexOf('Destination Bank')], 'PT. BANK CENTRAL ASIA TBK.');

  // Simulate manual paste of duplicate Payout ID + a new Payout ID with raw IDR strings
  const manualRows = [
    ['P790918486', '27-12-2026', 'Rp 100.000,00', '-Rp 500,00', 'Rp 0,00', 'Rp 0,00', 'Rp 0,00', '', 'Rp 99.500,00', 'BCA', 'Processed', 'Manual paste', '', '', ''],
    ['P790753690', '26-12-2026', 'Rp 235.000,00', '-Rp 1.250,00', 'Rp 0,00', 'Rp 0,00', 'Rp 0,00', '', 'Rp 233.750,00', 'BCA', 'Processed', 'Manual paste', '', '', '']
  ];
  payoutSheet.getRange(3, 1, 2, headers.length).setValues(manualRows);

  const dedupeRes = sandbox.deduplicateRawPayouts();
  assert.strictEqual(dedupeRes.kept, 2);
  assert.strictEqual(dedupeRes.removed, 1);
  assert.strictEqual(payoutSheet.getLastRow() - 1, 2);

  const row2 = payoutSheet.getRange(3, 1, 1, headers.length).getValues()[0];
  assert.strictEqual(row2[headers.indexOf('Payout ID')], 'P790753690');
  assert.strictEqual(row2[headers.indexOf('Total MDR')], 1250);
  assert.strictEqual(row2[headers.indexOf('Payable (Nett)')], 233750);
});

test('10. dryRunLatestEmail makes zero mutations to Sheets or Gmail labels', () => {
  const thDaily = makeThread({
    id: 'th-dry-daily',
    labels: ['Midtrans-Daily'],
    messages: [{
      id: 'm-dry-1',
      subject: 'Midtrans Daily Report for 24-12-2026',
      date: '2026-12-26T04:04:00+07:00',
      htmlBody: SAMPLE_DAILY_HTML
    }]
  });
  const thPayout = makeThread({
    id: 'th-dry-payout',
    labels: ['Midtrans-Payout'],
    messages: [{
      id: 'm-dry-2',
      subject: 'Payout Request',
      date: '2026-12-27T04:28:00+07:00',
      htmlBody: SAMPLE_PAYOUT_HTML
    }]
  });

  const { sandbox, ss } = createSandbox({ threads: [thDaily, thPayout] });
  sandbox.setupSheet();
  const preview = sandbox.dryRunLatestEmail();

  assert.strictEqual(preview.daily.rowsAdded, 2);
  assert.strictEqual(preview.payouts.rowsAdded, 1);
  assert.strictEqual(ss.getSheetByName('Raw_Transactions').getLastRow(), 1, 'Dry run must not append rows');
  assert.strictEqual(ss.getSheetByName('Raw_Payouts').getLastRow(), 1, 'Dry run must not append payouts');
  assert.strictEqual(ss.getSheetByName('Sync_Log').getLastRow(), 1, 'Dry run must not write Sync_Log');
  assert.strictEqual(thDaily.hasLabel('Midtrans-Processed'), false);
  assert.strictEqual(thPayout.hasLabel('Midtrans-Processed'), false);
});

test('11. installDailyTrigger deduplicates existing triggers and schedules syncMidtransAll at 07:30 WIB', () => {
  const { sandbox, triggers } = createSandbox();
  sandbox.installDailyTrigger();
  sandbox.installDailyTrigger(); // Running twice must still leave only 1 trigger

  assert.strictEqual(triggers.length, 1);
  assert.strictEqual(triggers[0].getHandlerFunction(), 'syncMidtransAll');
  assert.strictEqual(triggers[0].spec.hour, 7);
  assert.strictEqual(triggers[0].spec.minute, 30);
  assert.strictEqual(triggers[0].spec.tz, 'Asia/Jakarta');
});

test('12. syncMidtransAll handles empty sheets, empty/malformed CSVs safely and is idempotent', () => {
  const thEmptyCsv = makeThread({
    id: 'th-empty-csv',
    labels: ['Midtrans-Daily'],
    messages: [{
      id: 'm-empty',
      subject: 'Midtrans Daily Report for 20-12-2026',
      date: '2026-12-22T04:00:00+07:00',
      attachments: [new MockAttachment('empty.csv', '   \r\n  ')]
    }]
  });
  const thMalformed = makeThread({
    id: 'th-malformed',
    labels: ['Midtrans-Daily'],
    messages: [{
      id: 'm-malformed',
      subject: 'Midtrans Daily Report for 21-12-2026',
      date: '2026-12-23T04:00:00+07:00',
      attachments: [new MockAttachment('ragged.csv',
        'Payment Type,Transaction time,Order ID,Currency,Amount,Transaction status\n' +
        'QRIS,2026-12-21T10:00:00+07:00,,IDR,5000,settlement\n' + // missing Order ID -> skipped cleanly
        'QRIS,2026-12-21T10:05:00+07:00,\'ORD-OK-1,IDR,7500,settlement\n'
      )]
    }]
  });
  const thPayout = makeThread({
    id: 'th-payout-all',
    labels: ['Midtrans-Payout'],
    messages: [{
      id: 'm-pay-all',
      subject: 'Payout Request',
      date: '2026-12-27T04:28:00+07:00',
      htmlBody: SAMPLE_PAYOUT_HTML
    }]
  });

  const { sandbox, ss } = createSandbox({ threads: [thEmptyCsv, thMalformed, thPayout] });
  const r1 = sandbox.syncMidtransAll();
  assert.strictEqual(r1.daily.rowsAdded, 1);
  assert.strictEqual(r1.payouts.rowsAdded, 1);
  assert.strictEqual(thEmptyCsv.hasLabel('Midtrans-Processed'), false, 'Empty CSV must not mark processed');
  assert.strictEqual(thMalformed.hasLabel('Midtrans-Processed'), true);
  assert.strictEqual(thPayout.hasLabel('Midtrans-Processed'), true);

  // Second run must be completely idempotent
  const r2 = sandbox.syncMidtransAll();
  assert.strictEqual(r2.daily.rowsAdded, 0);
  assert.strictEqual(r2.payouts.rowsAdded, 0);
  assert.strictEqual(ss.getSheetByName('Raw_Transactions').getLastRow() - 1, 1);
  assert.strictEqual(ss.getSheetByName('Raw_Payouts').getLastRow() - 1, 1);
});

test('13. appsscript.json manifest is valid with Asia/Jakarta, V8, and minimal scopes', () => {
  const manifest = JSON.parse(fs.readFileSync(path.join(ROOT_DIR, 'appsscript.json'), 'utf8'));
  assert.strictEqual(manifest.timeZone, 'Asia/Jakarta');
  assert.strictEqual(manifest.runtimeVersion, 'V8');
  assert.deepStrictEqual(manifest.oauthScopes, [
    'https://www.googleapis.com/auth/spreadsheets.currentonly',
    'https://www.googleapis.com/auth/gmail.modify',
    'https://www.googleapis.com/auth/script.scriptapp',
    'https://www.googleapis.com/auth/script.external_request'
  ]);
});

// ============================================================================
// RUN ALL TESTS
// ============================================================================

let passed = 0;
let failed = 0;

for (const t of tests) {
  try {
    t.fn();
    console.log(`PASS  ${t.name}`);
    passed++;
  } catch (err) {
    console.error(`FAIL  ${t.name}`);
    console.error('      ' + (err.stack || err.message));
    failed++;
  }
}

console.log(`\nResults: ${passed} passed, ${failed} failed (total ${tests.length})`);
if (failed > 0) {
  process.exit(1);
}
