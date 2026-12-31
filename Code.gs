/**
 * Midtrans Daily Report & Payout Sync for Google Sheets (Apps Script V8)
 *
 * Automates:
 * 1. Daily revenue ingestion from Gmail ("Midtrans Daily Report") into Raw_Transactions
 *    via 3-tier extraction: CSV/ZIP attachment -> Signed CSV download link -> HTML summary fallback.
 * 2. Payout & fee ingestion from Gmail ("Payout Request") into Raw_Payouts
 *    plus manual Payout CSV paste normalization & deduplication.
 * 3. Manual expense tracking (Manual_Expenses) and live formula-driven P&L + Bank Reconciliation (Summary_PnL).
 */

const CONFIG = {
  // Gmail queries & labels (adjust if you use custom Gmail labels)
  DAILY_GMAIL_QUERY: 'label:Midtrans-Daily -label:Midtrans-Processed',
  DAILY_DRY_RUN_QUERY: 'label:Midtrans-Daily',
  PAYOUT_GMAIL_QUERY: 'label:Midtrans-Payout -label:Midtrans-Processed',
  PAYOUT_DRY_RUN_QUERY: 'label:Midtrans-Payout',
  PROCESSED_LABEL: 'Midtrans-Processed',
  MAX_THREADS_PER_RUN: 100,

  // Locale & scheduling
  TIMEZONE: 'Asia/Jakarta',
  TRIGGER_HOUR: 7, // ~07:30 WIB (Daily Report arrives ~04:04 WIB; OSS link valid 48h)
  TRIGGER_MINUTE: 30,

  // Upsert & fallback behavior
  COMPOSITE_KEY_FIELDS: ['Order ID', 'Transaction Type'],
  DEFAULT_TRANSACTION_TYPE: 'Payment',
  ALLOW_HTML_FALLBACK: true,
  LOCK_TIMEOUT_MS: 30000,

  // Link detection for Midtrans signed CSV download buttons (e.g. Aliyun OSS / S3 / Midtrans)
  DOWNLOAD_LINK_TEXT_REGEX: /download\s+(?:daily\s+)?report|download\s+csv/i,
  DOWNLOAD_URL_REGEX: /https?:\/\/[^\s"'<>]+\.csv(?:\?[^\s"'<>]*)?/i,

  // Tab names
  SHEETS: {
    RAW_TRANSACTIONS: 'Raw_Transactions',
    RAW_PAYOUTS: 'Raw_Payouts',
    MANUAL_EXPENSES: 'Manual_Expenses',
    SUMMARY_PNL: 'Summary_PnL',
    SYNC_LOG: 'Sync_Log'
  },

  // Manual_Expenses dropdown options
  EXPENSE_CATEGORIES: [
    'COGS',
    'Hosting/Domain',
    'Ads',
    'Tools',
    'Operasional',
    'Gaji',
    'Lainnya'
  ],
  PAYMENT_METHODS: [
    'Bank Transfer',
    'QRIS',
    'E-Wallet',
    'Debit/Credit Card',
    'Cash',
    'Lainnya'
  ]
};

/**
 * Header aliases used to resolve columns dynamically by header name.
 * Never rely on hardcoded column letters or positions.
 */
const COLUMN_ALIASES = {
  transactions: {
    paymentType: ['Payment Type', 'payment_type', 'Channel', 'Payment Method'],
    transactionTime: ['Transaction time', 'Transaction Time', 'transaction_time', 'Settlement Time', 'Date'],
    orderId: ['Order ID', 'Order', 'order_id', 'Transaction ID'],
    currency: ['Currency', 'currency'],
    amount: ['Amount', 'Gross Amount', 'amount', 'gross_amount'],
    status: ['Transaction status', 'Transaction Status', 'Status', 'transaction_status'],
    transactionType: ['Transaction Type', 'transaction_type', 'Type'],
    txnDate: ['_txn_date'],
    sourceType: ['_source_type'],
    rowCount: ['_row_count'],
    compositeKey: ['_composite_key'],
    ingestedAt: ['_ingested_at'],
    sourceMessageId: ['_source_message_id'],
    lastUpdatedAt: ['_last_updated_at']
  },
  payouts: {
    payoutId: ['Payout ID', 'Reference ID', 'Payout Reference', 'Transfer ID', 'payout_id', 'Reference No'],
    payoutDate: ['Payout Date', 'Settlement Date', 'Transfer Date', 'Date', 'Settlement Time', 'payout_date'],
    grossAmount: ['Gross Amount', 'Gross payout amount', 'Amount', 'gross_amount'],
    totalMdr: ['Total MDR', 'MDR', 'mdr'],
    totalTransactionFee: ['Total Transaction Fee', 'Transaction fee', 'Transaction Fee', 'transaction_fee'],
    bankTransferFee: ['Bank Transfer Fee', 'Transfer fee', 'Transfer Fee', 'bank_transfer_fee'],
    refund: ['Refund', 'Refund Amount', 'Total Refund', 'refund'],
    refundType: ['Refund Type', 'refund_type'],
    payableNett: ['Payable (Nett)', 'Net (Rounded) Payout Amount', 'Net Payout Amount', 'Payable Amount', 'Merchant Has', 'Net Amount'],
    destinationBank: ['Destination Bank', 'Bank Name', 'Bank'],
    status: ['Status', 'Payout Status'],
    notes: ['Notes', 'Remarks'],
    ingestedAt: ['_ingested_at'],
    sourceMessageId: ['_source_message_id'],
    lastUpdatedAt: ['_last_updated_at']
  },
  expenses: {
    date: ['Date', 'Tanggal'],
    category: ['Category', 'Kategori'],
    description: ['Description', 'Deskripsi'],
    amount: ['Amount (IDR)', 'Amount', 'Nominal'],
    paymentMethod: ['Payment Method', 'Metode Pembayaran'],
    notes: ['Notes', 'Catatan']
  }
};

const DEFAULT_HEADERS = {
  RAW_TRANSACTIONS: [
    'Payment Type',
    'Transaction time',
    'Order ID',
    'Currency',
    'Amount',
    'Transaction status',
    'Transaction Type',
    '_txn_date',
    '_source_type',
    '_row_count',
    '_composite_key',
    '_ingested_at',
    '_source_message_id',
    '_last_updated_at'
  ],
  RAW_PAYOUTS: [
    'Payout ID',
    'Payout Date',
    'Gross Amount',
    'Total MDR',
    'Total Transaction Fee',
    'Bank Transfer Fee',
    'Refund',
    'Refund Type',
    'Payable (Nett)',
    'Destination Bank',
    'Status',
    'Notes',
    '_ingested_at',
    '_source_message_id',
    '_last_updated_at'
  ],
  MANUAL_EXPENSES: [
    'Date',
    'Category',
    'Description',
    'Amount (IDR)',
    'Payment Method',
    'Notes'
  ],
  SYNC_LOG: [
    'Timestamp',
    'Mode',
    'Messages Processed',
    'Rows Added',
    'Rows Updated',
    'Rows Skipped',
    'HTML Fallback Used',
    'Warnings'
  ]
};

// ============================================================================
// MENU & PUBLIC ENTRYPOINTS
// ============================================================================

/**
 * Adds custom "Midtrans Sync" menu when the spreadsheet opens.
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Midtrans Sync')
      .addItem('Setup / Repair Sheets', 'setupSheet')
      .addSeparator()
      .addItem('Dry Run Latest Emails', 'dryRunLatestEmail')
      .addItem('Sync All Now (Daily + Payouts)', 'syncMidtransAll')
      .addItem('Sync Daily Reports Only', 'syncMidtransDailyReports')
      .addItem('Sync Payout Emails Only', 'syncMidtransPayoutEmails')
      .addSeparator()
      .addItem('Deduplicate Raw_Payouts', 'deduplicateRawPayouts')
      .addItem('Refresh Summary Formulas', 'refreshSummaryFormulas')
      .addItem('Install Daily Trigger (07:30 WIB)', 'installDailyTrigger')
      .addToUi();
  } catch (err) {
    Logger.log('onOpen skipped UI registration: ' + err.message);
  }
}

/**
 * Creates missing tabs, initializes headers/formatting/validations, and builds live formulas
 * on Summary_PnL without wiping any existing user data.
 */
function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSpreadsheetTimeZone() !== CONFIG.TIMEZONE) {
    ss.setSpreadsheetTimeZone(CONFIG.TIMEZONE);
  }

  const rawTxnSheet = ensureSheetWithHeaders_(ss, CONFIG.SHEETS.RAW_TRANSACTIONS, DEFAULT_HEADERS.RAW_TRANSACTIONS);
  styleHeaderRow_(rawTxnSheet, '#1F4E78', '#FFFFFF');
  formatRawTransactionsColumns_(rawTxnSheet);

  const rawPayoutSheet = ensureSheetWithHeaders_(ss, CONFIG.SHEETS.RAW_PAYOUTS, DEFAULT_HEADERS.RAW_PAYOUTS);
  styleHeaderRow_(rawPayoutSheet, '#2F5597', '#FFFFFF');
  formatRawPayoutsColumns_(rawPayoutSheet);

  const manualExpSheet = ensureSheetWithHeaders_(ss, CONFIG.SHEETS.MANUAL_EXPENSES, DEFAULT_HEADERS.MANUAL_EXPENSES);
  styleHeaderRow_(manualExpSheet, '#548235', '#FFFFFF');
  formatManualExpensesSheet_(manualExpSheet);

  const syncLogSheet = ensureSheetWithHeaders_(ss, CONFIG.SHEETS.SYNC_LOG, DEFAULT_HEADERS.SYNC_LOG);
  styleHeaderRow_(syncLogSheet, '#595959', '#FFFFFF');

  refreshSummaryFormulas();

  Logger.log('setupSheet completed successfully.');
  notifyUi_('Setup Complete', 'All Midtrans tabs, validations, and Summary_PnL formulas are ready.');
}

/**
 * Rebuilds Summary_PnL formulas dynamically from current sheet header positions
 * while preserving user control/input cells (Report Year, Daily Month,
 * Received in Bank, Reserve Retained %, Split Count).
 * Never modifies Raw_Transactions, Raw_Payouts, Manual_Expenses, or Sync_Log data.
 */
function refreshSummaryFormulas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawTxnSheet = ensureSheetWithHeaders_(ss, CONFIG.SHEETS.RAW_TRANSACTIONS, DEFAULT_HEADERS.RAW_TRANSACTIONS);
  const rawPayoutSheet = ensureSheetWithHeaders_(ss, CONFIG.SHEETS.RAW_PAYOUTS, DEFAULT_HEADERS.RAW_PAYOUTS);
  const manualExpSheet = ensureSheetWithHeaders_(ss, CONFIG.SHEETS.MANUAL_EXPENSES, DEFAULT_HEADERS.MANUAL_EXPENSES);
  const syncLogSheet = ensureSheetWithHeaders_(ss, CONFIG.SHEETS.SYNC_LOG, DEFAULT_HEADERS.SYNC_LOG);

  let summarySheet = ss.getSheetByName(CONFIG.SHEETS.SUMMARY_PNL);
  const preserved = summarySheet
    ? readPreservedSummaryInputs_(summarySheet)
    : {
      year: null,
      month: null,
      bankSelectedYear: '',
      bankAllTime: '',
      reservePct: '',
      splitCount: ''
    };

  if (!summarySheet) {
    summarySheet = ss.insertSheet(CONFIG.SHEETS.SUMMARY_PNL);
  }

  const txnHeaders = getSheetHeaders_(rawTxnSheet);
  const payoutHeaders = getSheetHeaders_(rawPayoutSheet);
  const expHeaders = getSheetHeaders_(manualExpSheet);
  const logHeaders = getSheetHeaders_(syncLogSheet);

  const txnCols = {
    date: resolveColLetter_(txnHeaders, COLUMN_ALIASES.transactions.txnDate) ||
      resolveColLetter_(txnHeaders, COLUMN_ALIASES.transactions.transactionTime),
    amount: resolveColLetter_(txnHeaders, COLUMN_ALIASES.transactions.amount),
    status: resolveColLetter_(txnHeaders, COLUMN_ALIASES.transactions.status),
    txnType: resolveColLetter_(txnHeaders, COLUMN_ALIASES.transactions.transactionType),
    paymentType: resolveColLetter_(txnHeaders, COLUMN_ALIASES.transactions.paymentType),
    rowCount: resolveColLetter_(txnHeaders, COLUMN_ALIASES.transactions.rowCount),
    sourceType: resolveColLetter_(txnHeaders, COLUMN_ALIASES.transactions.sourceType)
  };

  const payoutCols = {
    payoutId: resolveColLetter_(payoutHeaders, COLUMN_ALIASES.payouts.payoutId),
    date: resolveColLetter_(payoutHeaders, COLUMN_ALIASES.payouts.payoutDate),
    gross: resolveColLetter_(payoutHeaders, COLUMN_ALIASES.payouts.grossAmount),
    mdr: resolveColLetter_(payoutHeaders, COLUMN_ALIASES.payouts.totalMdr),
    txnFee: resolveColLetter_(payoutHeaders, COLUMN_ALIASES.payouts.totalTransactionFee),
    transferFee: resolveColLetter_(payoutHeaders, COLUMN_ALIASES.payouts.bankTransferFee),
    refund: resolveColLetter_(payoutHeaders, COLUMN_ALIASES.payouts.refund),
    payableNett: resolveColLetter_(payoutHeaders, COLUMN_ALIASES.payouts.payableNett),
    status: resolveColLetter_(payoutHeaders, COLUMN_ALIASES.payouts.status)
  };

  const expCols = {
    date: resolveColLetter_(expHeaders, COLUMN_ALIASES.expenses.date),
    amount: resolveColLetter_(expHeaders, COLUMN_ALIASES.expenses.amount)
  };

  const logTimestampCol = resolveColLetter_(logHeaders, ['Timestamp']) || 'A';

  const T = quoteSheetName_(CONFIG.SHEETS.RAW_TRANSACTIONS);
  const P = quoteSheetName_(CONFIG.SHEETS.RAW_PAYOUTS);
  const E = quoteSheetName_(CONFIG.SHEETS.MANUAL_EXPENSES);
  const L = quoteSheetName_(CONFIG.SHEETS.SYNC_LOG);

  // Open-ended range helper (never caps at :1000)
  const openCol = function (sheetRef, colLetter) {
    return sheetRef + '!' + colLetter + '$2:' + colLetter;
  };

  // Transaction SUMIFS builder (supports Amount or _row_count)
  const buildTxnColSum = function (sumColLetter, startExpr, endExpr, txnTypeLiteral, extraCriteria) {
    if (!sumColLetter) return '0';
    if ((startExpr || endExpr) && !txnCols.date) return '0';
    const parts = [openCol(T, sumColLetter)];
    if (startExpr && endExpr) {
      parts.push(openCol(T, txnCols.date), '">="&' + startExpr);
      parts.push(openCol(T, txnCols.date), '"<"&(' + endExpr + '+1)');
    }
    if (txnCols.status) {
      parts.push(openCol(T, txnCols.status), '"settlement"');
    }
    if (txnCols.txnType && txnTypeLiteral) {
      parts.push(openCol(T, txnCols.txnType), '"' + txnTypeLiteral + '"');
    }
    if (extraCriteria && extraCriteria.length > 0) {
      for (let i = 0; i < extraCriteria.length; i++) {
        parts.push(extraCriteria[i]);
      }
    }
    return 'IFERROR(SUMIFS(' + parts.join(', ') + '), 0)';
  };

  const buildTxnSum = function (startExpr, endExpr, txnTypeLiteral, extraCriteria) {
    return buildTxnColSum(txnCols.amount, startExpr, endExpr, txnTypeLiteral, extraCriteria);
  };

  // Payout SUMIFS builder (optionally filtered to Status = "Processed")
  const buildPayoutColSum = function (colLetter, startExpr, endExpr, processedOnly) {
    if (!colLetter) return '0';
    const hasDates = Boolean(startExpr && endExpr);
    if (hasDates && !payoutCols.date) return '0';

    const useStatusFilter = Boolean(processedOnly && payoutCols.status);
    if (!hasDates && !useStatusFilter) {
      return 'IFERROR(SUM(' + openCol(P, colLetter) + '), 0)';
    }

    const parts = [openCol(P, colLetter)];
    if (hasDates) {
      parts.push(openCol(P, payoutCols.date), '">="&' + startExpr);
      parts.push(openCol(P, payoutCols.date), '"<"&(' + endExpr + '+1)');
    }
    if (useStatusFilter) {
      parts.push(openCol(P, payoutCols.status), '"Processed"');
    }
    return 'IFERROR(SUMIFS(' + parts.join(', ') + '), 0)';
  };

  const buildMidtransFeesSum = function (startExpr, endExpr, processedOnly) {
    const feeTerms = [
      buildPayoutColSum(payoutCols.mdr, startExpr, endExpr, processedOnly),
      buildPayoutColSum(payoutCols.txnFee, startExpr, endExpr, processedOnly),
      buildPayoutColSum(payoutCols.transferFee, startExpr, endExpr, processedOnly),
      buildPayoutColSum(payoutCols.refund, startExpr, endExpr, processedOnly)
    ];
    return 'IFERROR(' + feeTerms.join(' + ') + ', 0)';
  };

  const buildOtherPayoutFeesSum = function (startExpr, endExpr, processedOnly) {
    const feeTerms = [
      buildPayoutColSum(payoutCols.txnFee, startExpr, endExpr, processedOnly),
      buildPayoutColSum(payoutCols.transferFee, startExpr, endExpr, processedOnly),
      buildPayoutColSum(payoutCols.refund, startExpr, endExpr, processedOnly)
    ];
    return 'IFERROR(' + feeTerms.join(' + ') + ', 0)';
  };

  const buildManualExpSum = function (startExpr, endExpr) {
    if (!expCols.amount) return '0';
    if (!startExpr || !endExpr) {
      return 'IFERROR(SUM(' + openCol(E, expCols.amount) + '), 0)';
    }
    if (!expCols.date) return '0';
    return 'IFERROR(SUMIFS(' +
      openCol(E, expCols.amount) + ', ' +
      openCol(E, expCols.date) + ', ">="&' + startExpr + ', ' +
      openCol(E, expCols.date) + ', "<"&(' + endExpr + '+1)), 0)';
  };

  const buildDailySourceTypeFormula = function (dateCell) {
    if (!txnCols.date || !txnCols.sourceType) return '""';
    const dRange = openCol(T, txnCols.date);
    const sRange = openCol(T, txnCols.sourceType);
    const base = dRange + ', ">="&' + dateCell + ', ' + dRange + ', "<"&(' + dateCell + '+1)';
    const cntFb = 'COUNTIFS(' + base + ', ' + sRange + ', "html_fallback")';
    const cntNonFb = 'COUNTIFS(' + base + ', ' + sRange + ', "<>html_fallback", ' + sRange + ', "<>")';
    const cntLink = 'COUNTIFS(' + base + ', ' + sRange + ', "csv_link")';
    const cntAtt = 'COUNTIFS(' + base + ', ' + sRange + ', "csv_attachment")';
    return 'IF(' + dateCell + '="", "", IFERROR(' +
      'IF(' + cntFb + '>0, IF(' + cntNonFb + '>0, "mixed", "html_fallback"), ' +
      'IF(' + cntLink + '>0, "csv_link", IF(' + cntAtt + '>0, "csv_attachment", ""))), ""))';
  };

  // Build full 2D grid in memory and write in a single batch (8 columns A:H)
  const rows = [];
  const padRow = function (arr) {
    const out = arr.slice(0, 8);
    while (out.length < 8) out.push('');
    return out;
  };

  // Rows 1-3: Title & Controls
  rows.push(padRow(['MIDTRANS P&L & BANK RECONCILIATION', '', '', '', '', '', '', '']));
  rows.push(padRow([
    'Report Year',
    preserved.year || '=YEAR(TODAY())',
    '',
    'Daily Month',
    preserved.month || '=DATE(YEAR(TODAY()), MONTH(TODAY()), 1)',
    '',
    'Timezone',
    CONFIG.TIMEZONE
  ]));
  rows.push(padRow(['', '', '', '', '', '', '', '']));

  // Data Freshness & Integrity Strip (Rows 4-7)
  const freshnessTitleRow = rows.length + 1;
  rows.push(padRow(['DATA FRESHNESS & INTEGRITY CHECK', '', '', '', '', '', '', '']));
  const freshnessHeaderRow = rows.length + 1;
  rows.push(padRow([
    'Latest Txn Date',
    'Latest Payout Date',
    'Last Sync Run',
    'Payouts Internal Check',
    'Non-Processed Payouts',
    'All-Time Gross Gap (Payouts - Txns)',
    'Gap Status',
    ''
  ]));

  const latestTxnFormula = txnCols.date
    ? '=IFERROR(IF(COUNTA(' + openCol(T, txnCols.date) + ')=0, "", MAX(' + openCol(T, txnCols.date) + ')), "")'
    : '""';
  const latestPayoutFormula = payoutCols.date
    ? '=IFERROR(IF(COUNTA(' + openCol(P, payoutCols.date) + ')=0, "", MAX(' + openCol(P, payoutCols.date) + ')), "")'
    : '""';
  const lastSyncFormula = '=IFERROR(IF(COUNTA(' + openCol(L, logTimestampCol) + ')=0, "", MAX(' + openCol(L, logTimestampCol) + ')), "")';

  const payoutsInternalCheckFormula = (payoutCols.payableNett && payoutCols.gross)
    ? '=IFERROR(SUM(' + openCol(P, payoutCols.payableNett) + ') - (SUM(' + openCol(P, payoutCols.gross) + ')' +
      (payoutCols.mdr ? ' - SUM(' + openCol(P, payoutCols.mdr) + ')' : '') +
      (payoutCols.txnFee ? ' - SUM(' + openCol(P, payoutCols.txnFee) + ')' : '') +
      (payoutCols.transferFee ? ' - SUM(' + openCol(P, payoutCols.transferFee) + ')' : '') +
      (payoutCols.refund ? ' - SUM(' + openCol(P, payoutCols.refund) + ')' : '') +
      '), 0)'
    : '=0';

  const nonProcessedPayoutsFormula = (payoutCols.payoutId && payoutCols.status)
    ? '=IFERROR(COUNTIFS(' + openCol(P, payoutCols.payoutId) + ', "<>", ' + openCol(P, payoutCols.status) + ', "<>Processed"), 0)'
    : '=0';

  const grossGapFormula = payoutCols.gross
    ? '=IFERROR(SUM(' + openCol(P, payoutCols.gross) + ') - ' + buildTxnSum(null, null, 'Payment') + ', 0)'
    : '=0';

  const freshnessValueRow = rows.length + 1;
  rows.push(padRow([
    latestTxnFormula,
    latestPayoutFormula,
    lastSyncFormula,
    payoutsInternalCheckFormula,
    nonProcessedPayoutsFormula,
    grossGapFormula,
    '=IF(F' + freshnessValueRow + '=0, "Synced", "Missing older daily reports or T+2 in-transit sales")',
    ''
  ]));

  const freshnessNoteRow = rows.length + 1;
  rows.push(padRow([
    'Note: Midtrans daily report emails typically lag ~2 days (D+2 around 07:26 WIB), while payout emails usually arrive same-day (paused on weekends/holidays). Non-zero Gross Gap typically reflects missing historical daily reports or T+2 in-transit sales.',
    '', '', '', '', '', '', ''
  ]));

  rows.push(padRow(['', '', '', '', '', '', '', '']));

  // Section 1: Monthly P&L Summary (Payout / Cash Basis - Safe for Profit Split)
  const monthlyTitleRow = rows.length + 1;
  rows.push(padRow(['1. MONTHLY P&L SUMMARY (Payout / Cash Basis - Safe for Profit Split)', '', '', '', '', '', '', '']));
  const monthlyHeaderRow = rows.length + 1;
  rows.push(padRow([
    'Month',
    'Payout Gross [Raw_Payouts]',
    'Midtrans Fees & Refund [Raw_Payouts]',
    'Nett Payout (After Midtrans)',
    'Manual Pengeluaran',
    'Net Profit (Cash Basis)',
    'Profit Margin',
    ''
  ]));

  const monthlyStartRow = rows.length + 1;
  for (let m = 1; m <= 12; m++) {
    const r = monthlyStartRow + m - 1;
    const monthStart = '$A' + r;
    const monthEnd = 'EOMONTH($A' + r + ', 0)';
    rows.push(padRow([
      '=DATE($B$2, ' + m + ', 1)',
      '=' + buildPayoutColSum(payoutCols.gross, monthStart, monthEnd, true),
      '=' + buildMidtransFeesSum(monthStart, monthEnd, true),
      '=IFERROR(B' + r + '-C' + r + ', 0)',
      '=' + buildManualExpSum(monthStart, monthEnd),
      '=IFERROR(D' + r + '-E' + r + ', 0)',
      '=IFERROR(F' + r + '/B' + r + ', 0)',
      ''
    ]));
  }

  const monthlyEndRow = monthlyStartRow + 11;
  const yearTotalRow = rows.length + 1;
  rows.push(padRow([
    'Total (Selected Year)',
    '=IFERROR(SUM(B' + monthlyStartRow + ':B' + monthlyEndRow + '), 0)',
    '=IFERROR(SUM(C' + monthlyStartRow + ':C' + monthlyEndRow + '), 0)',
    '=IFERROR(SUM(D' + monthlyStartRow + ':D' + monthlyEndRow + '), 0)',
    '=IFERROR(SUM(E' + monthlyStartRow + ':E' + monthlyEndRow + '), 0)',
    '=IFERROR(SUM(F' + monthlyStartRow + ':F' + monthlyEndRow + '), 0)',
    '=IFERROR(F' + yearTotalRow + '/B' + yearTotalRow + ', 0)',
    ''
  ]));

  const allTimeRow = rows.length + 1;
  rows.push(padRow([
    'Total (All-Time)',
    '=' + buildPayoutColSum(payoutCols.gross, null, null, true),
    '=' + buildMidtransFeesSum(null, null, true),
    '=IFERROR(B' + allTimeRow + '-C' + allTimeRow + ', 0)',
    '=' + buildManualExpSum(null, null),
    '=IFERROR(D' + allTimeRow + '-E' + allTimeRow + ', 0)',
    '=IFERROR(F' + allTimeRow + '/B' + allTimeRow + ', 0)',
    ''
  ]));

  rows.push(padRow(['', '', '', '', '', '', '', '']));

  // Profit Split Helper Strip (references Daily Month in E2 for monthly profit split)
  const splitTitleRow = rows.length + 1;
  rows.push(padRow(['PROFIT SPLIT HELPER (Pulls Cash-Basis Net Profit for Daily Month in Cell E2)', '', '', '', '', '', '', '']));
  const splitHeaderRow = rows.length + 1;
  rows.push(padRow([
    'Target Month (Cell E2)',
    'Selected Month Net Profit',
    'Reserve Retained (%)',
    'Retained Reserve',
    'Distributable Pool',
    'Split Count (People)',
    'Per Person Share',
    ''
  ]));

  const splitValueRow = rows.length + 1;
  const selectedMonthStartExpr = 'DATE(YEAR($E$2), MONTH($E$2), 1)';
  const selectedMonthEndExpr = 'EOMONTH($E$2, 0)';
  const directSelectedMonthNetExpr =
    '(' + buildPayoutColSum(payoutCols.gross, selectedMonthStartExpr, selectedMonthEndExpr, true) +
    ' - ' + buildMidtransFeesSum(selectedMonthStartExpr, selectedMonthEndExpr, true) +
    ' - ' + buildManualExpSum(selectedMonthStartExpr, selectedMonthEndExpr) + ')';

  rows.push(padRow([
    '=' + selectedMonthStartExpr,
    '=IFERROR(IF(YEAR($E$2)=$B$2, SUMIFS($F$' + monthlyStartRow + ':$F$' + monthlyEndRow + ', $A$' + monthlyStartRow + ':$A$' + monthlyEndRow + ', ' + selectedMonthStartExpr + '), ' + directSelectedMonthNetExpr + '), 0)',
    preserved.reservePct === '' ? 0 : preserved.reservePct,
    '=IFERROR(B' + splitValueRow + '*C' + splitValueRow + ', 0)',
    '=IFERROR(B' + splitValueRow + '-D' + splitValueRow + ', 0)',
    preserved.splitCount === '' ? 2 : preserved.splitCount,
    '=IFERROR(E' + splitValueRow + '/F' + splitValueRow + ', 0)',
    ''
  ]));

  rows.push(padRow(['', '', '', '', '', '', '', '']));

  // Section 2: Bank Reconciliation (Cash-Flow Check, Separate from P&L)
  const bankTitleRow = rows.length + 1;
  rows.push(padRow(['2. BANK RECONCILIATION (Cash-Flow Check, Separate from P&L)', '', '', '', '', '', '', '']));
  const bankHeaderRow = rows.length + 1;
  rows.push(padRow([
    'Scope',
    'Expected Payable (Nett) [Raw_Payouts]',
    'Recorded Withdrawals [Raw_Transactions]',
    'Received in Bank (Manual Input)',
    'Variance (Received - Expected)',
    'Status',
    '',
    ''
  ]));

  const yearStartExpr = 'DATE($B$2, 1, 1)';
  const yearEndExpr = 'DATE($B$2, 12, 31)';
  const bankYearRow = rows.length + 1;
  rows.push(padRow([
    'Selected Year',
    '=' + buildPayoutColSum(payoutCols.payableNett, yearStartExpr, yearEndExpr, true),
    '=' + buildTxnSum(yearStartExpr, yearEndExpr, 'Withdrawal'),
    preserved.bankSelectedYear === '' ? 0 : preserved.bankSelectedYear,
    '=IFERROR(D' + bankYearRow + '-B' + bankYearRow + ', 0)',
    '=IF(AND(B' + bankYearRow + '>0, OR(D' + bankYearRow + '="", D' + bankYearRow + '=0)), "Pending Manual Input", IF(E' + bankYearRow + '=0, "Matched", "Check Variance"))',
    '',
    ''
  ]));

  const bankAllTimeRow = rows.length + 1;
  rows.push(padRow([
    'All-Time',
    '=' + buildPayoutColSum(payoutCols.payableNett, null, null, true),
    '=' + buildTxnSum(null, null, 'Withdrawal'),
    preserved.bankAllTime === '' ? 0 : preserved.bankAllTime,
    '=IFERROR(D' + bankAllTimeRow + '-B' + bankAllTimeRow + ', 0)',
    '=IF(AND(B' + bankAllTimeRow + '>0, OR(D' + bankAllTimeRow + '="", D' + bankAllTimeRow + '=0)), "Pending Manual Input", IF(E' + bankAllTimeRow + '=0, "Matched", "Check Variance"))',
    '',
    ''
  ]));

  const bankNoteRow = rows.length + 1;
  rows.push(padRow([
    'Note: Enter actual bank deposits in column D (yellow cells). Bank payouts/withdrawals to your own account are cash transfers tracked here and are NEVER counted as P&L expenses.',
    '', '', '', '', '', '', ''
  ]));

  rows.push(padRow(['', '', '', '', '', '', '', '']));

  // Section 3: Daily Payouts / Cash Breakdown (Raw_Payouts by Payout Date)
  const dailyPayoutTitleRow = rows.length + 1;
  rows.push(padRow(['3. DAILY PAYOUTS / CASH BREAKDOWN (Raw_Payouts by Payout Date — Selected Month in Cell E2)', '', '', '', '', '', '', '']));
  const dailyPayoutHeaderRow = rows.length + 1;
  rows.push(padRow([
    'Date',
    'Payout Gross',
    'Total MDR',
    'Other Fees & Refund',
    'Payable (Nett)',
    'Manual Pengeluaran',
    'Daily Cash Net',
    ''
  ]));

  const dailyPayoutStartRow = rows.length + 1;
  for (let d = 1; d <= 31; d++) {
    const r = dailyPayoutStartRow + d - 1;
    const dateCell = '$A' + r;
    rows.push(padRow([
      '=IF(DAY(EOMONTH($E$2, 0))>=' + d + ', DATE(YEAR($E$2), MONTH($E$2), ' + d + '), "")',
      '=IF(' + dateCell + '="", "", ' + buildPayoutColSum(payoutCols.gross, dateCell, dateCell, true) + ')',
      '=IF(' + dateCell + '="", "", ' + buildPayoutColSum(payoutCols.mdr, dateCell, dateCell, true) + ')',
      '=IF(' + dateCell + '="", "", ' + buildOtherPayoutFeesSum(dateCell, dateCell, true) + ')',
      '=IF(' + dateCell + '="", "", ' + buildPayoutColSum(payoutCols.payableNett, dateCell, dateCell, true) + ')',
      '=IF(' + dateCell + '="", "", ' + buildManualExpSum(dateCell, dateCell) + ')',
      '=IF(' + dateCell + '="", "", IFERROR(E' + r + '-F' + r + ', 0))',
      ''
    ]));
  }

  const dailyPayoutEndRow = dailyPayoutStartRow + 30;
  const dailyPayoutTotalRow = rows.length + 1;
  rows.push(padRow([
    'Total (Selected Month)',
    '=IFERROR(SUM(B' + dailyPayoutStartRow + ':B' + dailyPayoutEndRow + '), 0)',
    '=IFERROR(SUM(C' + dailyPayoutStartRow + ':C' + dailyPayoutEndRow + '), 0)',
    '=IFERROR(SUM(D' + dailyPayoutStartRow + ':D' + dailyPayoutEndRow + '), 0)',
    '=IFERROR(SUM(E' + dailyPayoutStartRow + ':E' + dailyPayoutEndRow + '), 0)',
    '=IFERROR(SUM(F' + dailyPayoutStartRow + ':F' + dailyPayoutEndRow + '), 0)',
    '=IFERROR(SUM(G' + dailyPayoutStartRow + ':G' + dailyPayoutEndRow + '), 0)',
    ''
  ]));

  rows.push(padRow(['', '', '', '', '', '', '', '']));

  // Section 4: Daily Sales Breakdown (Raw_Transactions by _txn_date - Reference Only)
  const dailySalesTitleRow = rows.length + 1;
  rows.push(padRow(['4. DAILY SALES BREAKDOWN (Raw_Transactions by _txn_date - Reference Only)', '', '', '', '', '', '', '']));
  const dailySalesHeaderRow = rows.length + 1;
  rows.push(padRow([
    'Date',
    'Sales Gross',
    'QRIS',
    'GO-PAY',
    'Other Payment',
    'Order Count',
    'Source Type',
    ''
  ]));

  const dailySalesStartRow = rows.length + 1;
  for (let d = 1; d <= 31; d++) {
    const r = dailySalesStartRow + d - 1;
    const dateCell = '$A' + r;
    const qrisCriteria = txnCols.paymentType
      ? [openCol(T, txnCols.paymentType), '"QRIS"']
      : null;
    const gopayCriteria = txnCols.paymentType
      ? [openCol(T, txnCols.paymentType), '"GO-PAY"']
      : null;

    rows.push(padRow([
      '=IF(DAY(EOMONTH($E$2, 0))>=' + d + ', DATE(YEAR($E$2), MONTH($E$2), ' + d + '), "")',
      '=IF(' + dateCell + '="", "", ' + buildTxnSum(dateCell, dateCell, 'Payment') + ')',
      '=IF(' + dateCell + '="", "", ' + (qrisCriteria ? buildTxnSum(dateCell, dateCell, 'Payment', qrisCriteria) : '0') + ')',
      '=IF(' + dateCell + '="", "", ' + (gopayCriteria ? buildTxnSum(dateCell, dateCell, 'Payment', gopayCriteria) : '0') + ')',
      '=IF(' + dateCell + '="", "", IFERROR(B' + r + '-C' + r + '-D' + r + ', 0))',
      '=IF(' + dateCell + '="", "", ' + (txnCols.rowCount ? buildTxnColSum(txnCols.rowCount, dateCell, dateCell, 'Payment') : '0') + ')',
      '=' + buildDailySourceTypeFormula(dateCell),
      ''
    ]));
  }

  const dailySalesEndRow = dailySalesStartRow + 30;
  const dailySalesTotalRow = rows.length + 1;
  rows.push(padRow([
    'Total (Selected Month)',
    '=IFERROR(SUM(B' + dailySalesStartRow + ':B' + dailySalesEndRow + '), 0)',
    '=IFERROR(SUM(C' + dailySalesStartRow + ':C' + dailySalesEndRow + '), 0)',
    '=IFERROR(SUM(D' + dailySalesStartRow + ':D' + dailySalesEndRow + '), 0)',
    '=IFERROR(SUM(E' + dailySalesStartRow + ':E' + dailySalesEndRow + '), 0)',
    '=IFERROR(SUM(F' + dailySalesStartRow + ':F' + dailySalesEndRow + '), 0)',
    '',
    ''
  ]));

  const dailySalesNoteRow = rows.length + 1;
  rows.push(padRow([
    'Note: Reference sales view by transaction date (_txn_date). Midtrans payout MDR & fees are accounted for in Sections 1 and 3 on their settlement/payout date.',
    '', '', '', '', '', '', ''
  ]));

  // Clear old layout cleanly (including stale formatting from previous layout versions) and batch write
  if (summarySheet.getMaxRows() < rows.length) {
    summarySheet.insertRowsAfter(summarySheet.getMaxRows(), rows.length - summarySheet.getMaxRows());
  }
  if (summarySheet.getMaxColumns() < 8) {
    summarySheet.insertColumnsAfter(summarySheet.getMaxColumns(), 8 - summarySheet.getMaxColumns());
  }
  if (typeof summarySheet.clear === 'function') {
    summarySheet.clear();
  } else {
    summarySheet.clearContents();
  }
  summarySheet.getRange(1, 1, rows.length, 8).setValues(rows);

  // Formatting (preserve navy headers, yellow editable cells, #,##0, 0.0%, yyyy-mm / yyyy-mm-dd)
  summarySheet.setFrozenRows(2);
  summarySheet.getRange('A1:H1').setBackground('#1F4E78').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(12);
  summarySheet.getRange('A2').setFontWeight('bold');
  summarySheet.getRange('B2').setBackground('#FFF2CC').setNumberFormat('0').setFontWeight('bold');
  summarySheet.getRange('D2').setFontWeight('bold');
  summarySheet.getRange('E2').setBackground('#FFF2CC').setNumberFormat('yyyy-mm').setFontWeight('bold');

  // Section titles & headers
  [freshnessTitleRow, monthlyTitleRow, splitTitleRow, bankTitleRow, dailyPayoutTitleRow, dailySalesTitleRow].forEach(function (rowIdx) {
    summarySheet.getRange(rowIdx, 1, 1, 8).setBackground('#D9E1F2').setFontWeight('bold');
  });
  [freshnessHeaderRow, monthlyHeaderRow, splitHeaderRow, bankHeaderRow, dailyPayoutHeaderRow, dailySalesHeaderRow].forEach(function (rowIdx) {
    summarySheet.getRange(rowIdx, 1, 1, 8).setBackground('#305496').setFontColor('#FFFFFF').setFontWeight('bold');
  });

  // Data Freshness formatting
  summarySheet.getRange(freshnessValueRow, 1, 1, 2).setNumberFormat('yyyy-mm-dd');
  summarySheet.getRange(freshnessValueRow, 3, 1, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  summarySheet.getRange(freshnessValueRow, 4, 1, 3).setNumberFormat('#,##0');
  summarySheet.getRange(freshnessNoteRow, 1, 1, 8).setFontStyle('italic').setFontColor('#595959');

  // Section 1 Monthly P&L formatting
  summarySheet.getRange(monthlyStartRow, 1, 12, 1).setNumberFormat('yyyy-mm');
  summarySheet.getRange(monthlyStartRow, 2, 14, 5).setNumberFormat('#,##0');
  summarySheet.getRange(monthlyStartRow, 7, 14, 1).setNumberFormat('0.0%');
  summarySheet.getRange(yearTotalRow, 1, 2, 8).setFontWeight('bold').setBackground('#F2F2F2');

  // Profit Split Helper formatting
  summarySheet.getRange(splitValueRow, 1, 1, 1).setNumberFormat('yyyy-mm');
  summarySheet.getRange(splitValueRow, 2, 1, 1).setNumberFormat('#,##0');
  summarySheet.getRange(splitValueRow, 3, 1, 1).setBackground('#FFF2CC').setNumberFormat('0.0%').setFontWeight('bold');
  summarySheet.getRange(splitValueRow, 4, 1, 2).setNumberFormat('#,##0');
  summarySheet.getRange(splitValueRow, 6, 1, 1).setBackground('#FFF2CC').setNumberFormat('0').setFontWeight('bold');
  summarySheet.getRange(splitValueRow, 7, 1, 1).setNumberFormat('#,##0').setFontWeight('bold').setBackground('#E2EFDA');

  // Section 2 Bank Reconciliation formatting
  summarySheet.getRange(bankYearRow, 2, 2, 4).setNumberFormat('#,##0');
  summarySheet.getRange(bankYearRow, 4, 2, 1).setBackground('#FFF2CC').setFontWeight('bold');
  summarySheet.getRange(bankYearRow, 6, 2, 1).setFontWeight('bold');
  summarySheet.getRange(bankNoteRow, 1, 1, 8).setFontStyle('italic').setFontColor('#595959');

  // Section 3 Daily Payouts formatting
  summarySheet.getRange(dailyPayoutStartRow, 1, 31, 1).setNumberFormat('yyyy-mm-dd');
  summarySheet.getRange(dailyPayoutStartRow, 2, 32, 6).setNumberFormat('#,##0');
  summarySheet.getRange(dailyPayoutTotalRow, 1, 1, 8).setFontWeight('bold').setBackground('#F2F2F2');

  // Section 4 Daily Sales formatting
  summarySheet.getRange(dailySalesStartRow, 1, 31, 1).setNumberFormat('yyyy-mm-dd');
  summarySheet.getRange(dailySalesStartRow, 2, 32, 5).setNumberFormat('#,##0');
  summarySheet.getRange(dailySalesTotalRow, 1, 1, 8).setFontWeight('bold').setBackground('#F2F2F2');
  summarySheet.getRange(dailySalesNoteRow, 1, 1, 8).setFontStyle('italic').setFontColor('#595959');
}

/**
 * Orchestrated sync entrypoint used by daily trigger and "Sync All Now".
 */
function syncMidtransAll() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(CONFIG.LOCK_TIMEOUT_MS)) {
    Logger.log('Another Midtrans sync is currently running; skipping.');
    return null;
  }

  try {
    const dailyStats = runDailySync_(false);
    const payoutStats = runPayoutSync_(false);
    const summary = { daily: dailyStats, payouts: payoutStats };
    Logger.log('syncMidtransAll completed: ' + JSON.stringify(summary));
    return summary;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Syncs unread/unprocessed Midtrans Daily Report emails into Raw_Transactions.
 */
function syncMidtransDailyReports() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(CONFIG.LOCK_TIMEOUT_MS)) {
    Logger.log('Another Midtrans sync is currently running; skipping.');
    return null;
  }

  try {
    return runDailySync_(false);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Syncs unread/unprocessed Midtrans Payout Request emails into Raw_Payouts.
 */
function syncMidtransPayoutEmails() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(CONFIG.LOCK_TIMEOUT_MS)) {
    Logger.log('Another Midtrans sync is currently running; skipping.');
    return null;
  }

  try {
    return runPayoutSync_(false);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Parses the newest Daily Report and Payout Request emails, validates headers & extraction tiers,
 * and logs simulated add/update/skip counts with zero edits to Sheets or Gmail labels.
 */
function dryRunLatestEmail() {
  const dailyPreview = runDailySync_(true);
  const payoutPreview = runPayoutSync_(true);
  const report = [
    '=== DRY RUN SUMMARY (No Sheet or Gmail changes made) ===',
    'Daily Report: ' + formatStatsSummary_(dailyPreview),
    'Payout Email: ' + formatStatsSummary_(payoutPreview)
  ].join('\n');

  Logger.log(report);
  notifyUi_('Dry Run Complete', report);
  return { daily: dailyPreview, payouts: payoutPreview };
}

/**
 * Normalizes dates/numbers in Raw_Payouts and deduplicates rows by Payout/Reference ID.
 * Useful when manually pasting extracted Payout Report CSVs from Midtrans Dashboard.
 */
function deduplicateRawPayouts() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ensureSheetWithHeaders_(ss, CONFIG.SHEETS.RAW_PAYOUTS, DEFAULT_HEADERS.RAW_PAYOUTS);
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  if (lastRow <= 1 || lastCol === 0) {
    Logger.log('Raw_Payouts is empty; nothing to deduplicate.');
    return { kept: 0, removed: 0 };
  }

  const allValues = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = allValues[0].map(function (h) { return String(h || '').trim(); });
  const idCol = resolveHeaderIndex_(headers, COLUMN_ALIASES.payouts.payoutId);

  if (idCol === -1) {
    throw new Error('Could not locate a Payout ID / Reference ID header in Raw_Payouts.');
  }

  const dateCol = resolveHeaderIndex_(headers, COLUMN_ALIASES.payouts.payoutDate);
  const grossCol = resolveHeaderIndex_(headers, COLUMN_ALIASES.payouts.grossAmount);
  const mdrCol = resolveHeaderIndex_(headers, COLUMN_ALIASES.payouts.totalMdr);
  const txnFeeCol = resolveHeaderIndex_(headers, COLUMN_ALIASES.payouts.totalTransactionFee);
  const transferFeeCol = resolveHeaderIndex_(headers, COLUMN_ALIASES.payouts.bankTransferFee);
  const refundCol = resolveHeaderIndex_(headers, COLUMN_ALIASES.payouts.refund);
  const netCol = resolveHeaderIndex_(headers, COLUMN_ALIASES.payouts.payableNett);

  const seenMap = {};
  const deduped = [];
  let removedCount = 0;

  for (let i = 1; i < allValues.length; i++) {
    const row = allValues[i].slice();
    const isEmpty = row.every(function (v) { return v === '' || v === null || v === undefined; });
    if (isEmpty) {
      removedCount++;
      continue;
    }

    // Normalize values in place so pasted CSV text works cleanly with SUMIFS
    const rawId = stripLeadingApostrophe_(String(row[idCol] || '').trim());
    row[idCol] = rawId;

    if (dateCol !== -1 && row[dateCol] !== '') {
      const parsedDate = normalizeDate(row[dateCol]);
      if (parsedDate) row[dateCol] = toJakartaDateOnly_(parsedDate);
    }
    if (grossCol !== -1 && row[grossCol] !== '') row[grossCol] = normalizeNumber(row[grossCol]);
    if (mdrCol !== -1 && row[mdrCol] !== '') row[mdrCol] = Math.abs(normalizeNumber(row[mdrCol]));
    if (txnFeeCol !== -1 && row[txnFeeCol] !== '') row[txnFeeCol] = Math.abs(normalizeNumber(row[txnFeeCol]));
    if (transferFeeCol !== -1 && row[transferFeeCol] !== '') row[transferFeeCol] = Math.abs(normalizeNumber(row[transferFeeCol]));
    if (refundCol !== -1 && row[refundCol] !== '') row[refundCol] = Math.abs(normalizeNumber(row[refundCol]));
    if (netCol !== -1 && row[netCol] !== '') row[netCol] = normalizeNumber(row[netCol]);

    const key = rawId.toLowerCase();
    if (!key) {
      // Keep rows without Payout ID rather than silently dropping data
      deduped.push(row);
      continue;
    }

    if (Object.prototype.hasOwnProperty.call(seenMap, key)) {
      // Replace with latest occurrence (newer paste wins)
      deduped[seenMap[key]] = row;
      removedCount++;
    } else {
      seenMap[key] = deduped.length;
      deduped.push(row);
    }
  }

  // Batch rewrite data rows
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
  }
  if (deduped.length > 0) {
    sheet.getRange(2, 1, deduped.length, lastCol).setValues(deduped);
  }
  formatRawPayoutsColumns_(sheet);
  refreshSummaryFormulas();

  const stats = {
    mode: 'dedupe_payouts',
    messagesProcessed: 0,
    rowsAdded: 0,
    rowsUpdated: deduped.length,
    rowsSkipped: removedCount,
    htmlFallbackUsed: 0,
    warnings: []
  };
  appendSyncLog_(ss, stats);
  Logger.log('deduplicateRawPayouts finished: kept=' + deduped.length + ', removed=' + removedCount);
  notifyUi_('Deduplication Complete', 'Kept ' + deduped.length + ' unique payout rows; removed ' + removedCount + ' duplicate/blank rows.');
  return { kept: deduped.length, removed: removedCount };
}

/**
 * Installs a single daily time-driven trigger around 07:30 Asia/Jakarta,
 * removing any duplicate triggers for Midtrans sync functions first.
 */
function installDailyTrigger() {
  const managedHandlers = {
    syncMidtransAll: true,
    syncMidtransDailyReports: true,
    syncMidtransPayoutEmails: true
  };
  const existing = ScriptApp.getProjectTriggers();
  for (let i = 0; i < existing.length; i++) {
    if (managedHandlers[existing[i].getHandlerFunction()]) {
      ScriptApp.deleteTrigger(existing[i]);
    }
  }

  ScriptApp.newTrigger('syncMidtransAll')
    .timeBased()
    .everyDays(1)
    .atHour(CONFIG.TRIGGER_HOUR)
    .nearMinute(CONFIG.TRIGGER_MINUTE)
    .inTimezone(CONFIG.TIMEZONE)
    .create();

  Logger.log('Installed daily trigger for syncMidtransAll at ~' + CONFIG.TRIGGER_HOUR + ':' + CONFIG.TRIGGER_MINUTE + ' ' + CONFIG.TIMEZONE);
  notifyUi_('Trigger Installed', 'Daily trigger set for syncMidtransAll around 07:30 WIB.');
}

// ============================================================================
// DAILY REPORT SYNC ENGINE (RAW_TRANSACTIONS)
// ============================================================================

function runDailySync_(isDryRun) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = isDryRun
    ? ss.getSheetByName(CONFIG.SHEETS.RAW_TRANSACTIONS)
    : ensureSheetWithHeaders_(ss, CONFIG.SHEETS.RAW_TRANSACTIONS, DEFAULT_HEADERS.RAW_TRANSACTIONS);

  const stats = {
    mode: isDryRun ? 'dry_run_daily' : 'sync_daily',
    messagesProcessed: 0,
    rowsAdded: 0,
    rowsUpdated: 0,
    rowsSkipped: 0,
    htmlFallbackUsed: 0,
    warnings: []
  };

  const query = isDryRun ? CONFIG.DAILY_DRY_RUN_QUERY : CONFIG.DAILY_GMAIL_QUERY;
  const threads = GmailApp.search(query, 0, isDryRun ? 10 : CONFIG.MAX_THREADS_PER_RUN);
  let messages = flattenAndSortMessages_(threads);

  if (messages.length === 0) {
    Logger.log('No Daily Report messages matched query: ' + query);
    if (!isDryRun) appendSyncLog_(ss, stats);
    return stats;
  }

  if (isDryRun) {
    messages = [messages[messages.length - 1]]; // Newest message only
  }

  // Load existing sheet state into memory once
  let headers = sheet ? getSheetHeaders_(sheet) : DEFAULT_HEADERS.RAW_TRANSACTIONS.slice();
  if (headers.length === 0) headers = DEFAULT_HEADERS.RAW_TRANSACTIONS.slice();

  const existingData = (sheet && sheet.getLastRow() > 1)
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues()
    : [];

  let headersChanged = false;
  let rewriteNeeded = false;
  const now = new Date();

  const compositeColIdx = ensureHeaderInList_(headers, '_composite_key');
  const sourceTypeColIdx = ensureHeaderInList_(headers, '_source_type');
  const txnDateColIdx = ensureHeaderInList_(headers, '_txn_date');
  const ingestedAtColIdx = ensureHeaderInList_(headers, '_ingested_at');
  const sourceMsgColIdx = ensureHeaderInList_(headers, '_source_message_id');
  const lastUpdatedColIdx = ensureHeaderInList_(headers, '_last_updated_at');

  if (sheet && headers.length > sheet.getLastColumn()) {
    headersChanged = true;
  }

  // Normalize existing row widths if headers grew
  for (let r = 0; r < existingData.length; r++) {
    while (existingData[r].length < headers.length) existingData[r].push('');
  }

  // Build composite key index
  const keyToIndex = {};
  for (let r = 0; r < existingData.length; r++) {
    const k = String(existingData[r][compositeColIdx] || '').trim();
    if (k) keyToIndex[k] = r;
  }

  const processedThreads = [];
  const failedThreadIds = {};
  const rowsToAppend = [];

  for (let m = 0; m < messages.length; m++) {
    const msg = messages[m];
    const msgId = msg.getId();
    const subject = msg.getSubject() || '(no subject)';
    const extraction = extractDailyReportFromMessage_(msg);

    if (extraction.warnings.length > 0) {
      for (let w = 0; w < extraction.warnings.length; w++) {
        stats.warnings.push('[' + subject + '] ' + extraction.warnings[w]);
      }
    }

    if (!extraction.ok) {
      // Do NOT mark processed when extraction fails
      failedThreadIds[msg.getThread().getId()] = true;
      continue;
    }

    stats.messagesProcessed++;
    if (extraction.sourceType === 'html_fallback') {
      stats.htmlFallbackUsed++;
    }

    if (isDryRun) {
      Logger.log(
        '[DryRun Daily] Subject="' + subject + '", tier=' + extraction.sourceType +
        ', headers=' + JSON.stringify(extraction.headers) + ', parsedRows=' + extraction.rows.length
      );
    }

    // Handle header drift: append any unknown future CSV columns to the right end of row 1
    if (extraction.headers && extraction.headers.length > 0) {
      for (let h = 0; h < extraction.headers.length; h++) {
        const incomingHeader = String(extraction.headers[h] || '').trim();
        if (!incomingHeader) continue;
        const mappedCol = findOrMatchTransactionHeader_(headers, incomingHeader);
        if (mappedCol === -1) {
          headers.push(incomingHeader);
          headersChanged = true;
          for (let r = 0; r < existingData.length; r++) existingData[r].push('');
          for (let r = 0; r < rowsToAppend.length; r++) rowsToAppend[r].push('');
        }
      }
    }

    // Anti-double-counting: if real CSV rows arrive for a date that had html_fallback rows, supersede them
    if (extraction.sourceType !== 'html_fallback' && extraction.rows.length > 0) {
      const csvDateSet = {};
      for (let i = 0; i < extraction.rows.length; i++) {
        const dKey = formatJakartaDateKey_(extraction.rows[i]._txn_date);
        if (dKey) csvDateSet[dKey] = true;
      }

      let removedFallback = 0;
      for (let r = existingData.length - 1; r >= 0; r--) {
        const rowSource = String(existingData[r][sourceTypeColIdx] || '');
        const rowDateKey = formatJakartaDateKey_(existingData[r][txnDateColIdx]);
        if (rowSource === 'html_fallback' && csvDateSet[rowDateKey]) {
          existingData.splice(r, 1);
          removedFallback++;
          rewriteNeeded = true;
        }
      }

      if (removedFallback > 0) {
        // Rebuild key index after removal
        Object.keys(keyToIndex).forEach(function (k) { delete keyToIndex[k]; });
        for (let r = 0; r < existingData.length; r++) {
          const k = String(existingData[r][compositeColIdx] || '').trim();
          if (k) keyToIndex[k] = r;
        }
        stats.warnings.push('[' + subject + '] Superseded ' + removedFallback + ' html_fallback row(s) with full CSV.');
      }
    }

    // Upsert each parsed transaction record
    for (let i = 0; i < extraction.rows.length; i++) {
      const rec = extraction.rows[i];
      const compositeKey = rec._composite_key;
      if (!compositeKey) {
        stats.rowsSkipped++;
        continue;
      }

      const rowArr = buildTransactionRowArray_(headers, rec, now, msgId);

      if (Object.prototype.hasOwnProperty.call(keyToIndex, compositeKey)) {
        const existingIdx = keyToIndex[compositeKey];
        const targetRow = existingIdx >= 0
          ? existingData[existingIdx]
          : rowsToAppend[-(existingIdx + 1)];

        if (hasTransactionRowChanged_(headers, targetRow, rowArr)) {
          // Preserve original _ingested_at timestamp
          rowArr[ingestedAtColIdx] = targetRow[ingestedAtColIdx] || now;
          rowArr[lastUpdatedColIdx] = now;
          if (existingIdx >= 0) {
            existingData[existingIdx] = rowArr;
            rewriteNeeded = true;
          } else {
            rowsToAppend[-(existingIdx + 1)] = rowArr;
          }
          stats.rowsUpdated++;
        } else {
          stats.rowsSkipped++;
        }
      } else {
        const appendIdx = rowsToAppend.length;
        rowsToAppend.push(rowArr);
        // Store negative index to distinguish newly queued rows from existingData rows
        keyToIndex[compositeKey] = -(appendIdx + 1);
        stats.rowsAdded++;
      }
    }

    if (!isDryRun) {
      processedThreads.push(msg.getThread());
    }
  }

  if (!isDryRun) {
    if (headersChanged) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      styleHeaderRow_(sheet, '#1F4E78', '#FFFFFF');
    }

    if (rewriteNeeded) {
      const finalRows = existingData.concat(rowsToAppend);
      const oldLastRow = sheet.getLastRow();
      if (oldLastRow > 1) {
        sheet.getRange(2, 1, oldLastRow - 1, headers.length).clearContent();
      }
      if (finalRows.length > 0) {
        sheet.getRange(2, 1, finalRows.length, headers.length).setValues(finalRows);
      }
    } else if (rowsToAppend.length > 0) {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rowsToAppend.length, headers.length).setValues(rowsToAppend);
    }

    if (headersChanged || rewriteNeeded || rowsToAppend.length > 0) {
      formatRawTransactionsColumns_(sheet);
    }

    const safeThreads = processedThreads.filter(function (th) { return !failedThreadIds[th.getId()]; });
    if (safeThreads.length > 0) {
      applyProcessedLabel_(safeThreads);
    }

    appendSyncLog_(ss, stats);
    Logger.log('syncMidtransDailyReports completed: ' + formatStatsSummary_(stats));
  }

  return stats;
}

/**
 * 3-tier Daily Report extractor:
 *   Tier 1: Direct .csv or .zip (containing .csv) attachment
 *   Tier 2: Signed CSV download link inside email body via UrlFetchApp.fetch()
 *   Tier 3: HTML summary table fallback when download link is expired/unavailable
 */
function extractDailyReportFromMessage_(message) {
  const warnings = [];
  const subject = message.getSubject() || '';
  const htmlBody = message.getBody() || '';
  const plainBody = message.getPlainBody() || '';

  // --- Tier 1: Direct CSV or ZIP attachment ---
  const attachments = message.getAttachments({ includeInlineImages: false, includeAttachments: true }) || [];
  for (let i = 0; i < attachments.length; i++) {
    const att = attachments[i];
    const name = String(att.getName() || '').toLowerCase();

    if (name.endsWith('.csv')) {
      const csvText = att.getDataAsString('UTF-8');
      const parsed = parseDailyCsvRecords_(csvText, 'csv_attachment');
      if (parsed.ok) {
        return {
          ok: true,
          sourceType: 'csv_attachment',
          headers: parsed.headers,
          rows: parsed.rows,
          warnings: warnings.concat(parsed.warnings)
        };
      }
      warnings.push('CSV attachment "' + att.getName() + '" could not be parsed: ' + parsed.warnings.join('; '));
    } else if (name.endsWith('.zip')) {
      const unzipped = extractCsvFromZipBlob_(att);
      if (unzipped.ok) {
        const parsed = parseDailyCsvRecords_(unzipped.csvText, 'csv_attachment');
        if (parsed.ok) {
          return {
            ok: true,
            sourceType: 'csv_attachment',
            headers: parsed.headers,
            rows: parsed.rows,
            warnings: warnings.concat(parsed.warnings)
          };
        }
        warnings.push('Zipped CSV could not be parsed: ' + parsed.warnings.join('; '));
      } else {
        warnings.push(unzipped.error);
      }
    } else if (name.endsWith('.xlsx') || name.endsWith('.xls') || name.endsWith('.7z')) {
      warnings.push('Unsupported attachment format "' + att.getName() + '" (expected .csv).');
    }
  }

  // --- Tier 2: Signed CSV download URL in email body ---
  const downloadUrl = extractCsvDownloadUrl_(htmlBody, plainBody);
  if (downloadUrl) {
    const fetched = fetchCsvFromUrl_(downloadUrl);
    if (fetched.ok) {
      const parsed = parseDailyCsvRecords_(fetched.csvText, 'csv_link');
      if (parsed.ok) {
        return {
          ok: true,
          sourceType: 'csv_link',
          headers: parsed.headers,
          rows: parsed.rows,
          warnings: warnings.concat(parsed.warnings)
        };
      }
      warnings.push('Downloaded CSV failed to parse: ' + parsed.warnings.join('; '));
    } else {
      warnings.push('CSV download link unavailable (' + fetched.error + ')');
    }
  }

  // --- Tier 3: HTML summary table fallback (for expired links) ---
  if (CONFIG.ALLOW_HTML_FALLBACK) {
    const fallback = parseDailyHtmlSummary_(htmlBody, subject, message.getDate());
    if (fallback.ok) {
      warnings.push('Used HTML summary fallback (CSV link expired or unavailable).');
      return {
        ok: true,
        sourceType: 'html_fallback',
        headers: [],
        rows: fallback.rows,
        warnings: warnings.concat(fallback.warnings)
      };
    }
    if (fallback.warnings.length > 0) {
      warnings.push(fallback.warnings.join('; '));
    }
  }

  if (warnings.length === 0) {
    warnings.push('No CSV attachment, download link, or recognizable summary table found.');
  }
  return { ok: false, sourceType: 'none', headers: [], rows: [], warnings: warnings };
}

/**
 * Parses Daily Report CSV text into normalized transaction objects.
 */
function parseDailyCsvRecords_(csvText, sourceType) {
  const resolvedSourceType = sourceType || 'csv';
  const warnings = [];
  const table = parseCsvText_(csvText);
  if (table.length === 0) {
    return { ok: false, headers: [], rows: [], warnings: ['CSV is empty.'] };
  }

  const rawHeaders = table[0].map(function (h) { return String(h || '').trim(); });
  const orderIdIdx = resolveHeaderIndex_(rawHeaders, COLUMN_ALIASES.transactions.orderId);
  const amountIdx = resolveHeaderIndex_(rawHeaders, COLUMN_ALIASES.transactions.amount);

  if (orderIdIdx === -1 && amountIdx === -1) {
    return { ok: false, headers: rawHeaders, rows: [], warnings: ['CSV missing expected Order ID / Amount headers.'] };
  }

  const paymentTypeIdx = resolveHeaderIndex_(rawHeaders, COLUMN_ALIASES.transactions.paymentType);
  const timeIdx = resolveHeaderIndex_(rawHeaders, COLUMN_ALIASES.transactions.transactionTime);
  const currencyIdx = resolveHeaderIndex_(rawHeaders, COLUMN_ALIASES.transactions.currency);
  const statusIdx = resolveHeaderIndex_(rawHeaders, COLUMN_ALIASES.transactions.status);
  const txnTypeIdx = resolveHeaderIndex_(rawHeaders, COLUMN_ALIASES.transactions.transactionType);

  const rows = [];
  for (let i = 1; i < table.length; i++) {
    const line = table[i];
    if (!line || line.every(function (c) { return String(c || '').trim() === ''; })) continue;

    const rawOrderId = orderIdIdx !== -1 ? stripLeadingApostrophe_(String(line[orderIdIdx] || '').trim()) : '';
    if (!rawOrderId) {
      warnings.push('Skipped CSV row ' + (i + 1) + ': missing Order ID.');
      continue;
    }

    const parsedTime = timeIdx !== -1 ? normalizeDate(line[timeIdx]) : null;
    const txnDate = parsedTime ? toJakartaDateOnly_(parsedTime) : '';
    const paymentType = paymentTypeIdx !== -1 ? normalizePaymentType_(line[paymentTypeIdx]) : '';
    const currency = currencyIdx !== -1 ? String(line[currencyIdx] || 'IDR').trim().toUpperCase() : 'IDR';
    const amount = amountIdx !== -1 ? normalizeNumber(line[amountIdx]) : 0;
    const status = statusIdx !== -1 ? String(line[statusIdx] || '').trim().toLowerCase() : '';
    const txnType = (txnTypeIdx !== -1 && String(line[txnTypeIdx] || '').trim())
      ? String(line[txnTypeIdx]).trim()
      : CONFIG.DEFAULT_TRANSACTION_TYPE;

    // Capture all raw/extra columns by header name for drift preservation
    const extraFields = {};
    for (let c = 0; c < rawHeaders.length; c++) {
      const hName = rawHeaders[c];
      if (!hName) continue;
      extraFields[hName] = c < line.length ? line[c] : '';
    }

    const rec = {
      paymentType: paymentType,
      transactionTime: parsedTime || (timeIdx !== -1 ? String(line[timeIdx] || '') : ''),
      orderId: rawOrderId,
      currency: currency || 'IDR',
      amount: amount,
      status: status,
      transactionType: txnType,
      _txn_date: txnDate,
      _source_type: resolvedSourceType,
      _row_count: 1,
      extraFields: extraFields
    };
    rec._composite_key = buildCompositeKey_(rec);
    rows.push(rec);
  }

  return { ok: true, headers: rawHeaders, rows: rows, warnings: warnings };
}

/**
 * Extracts signed CSV download link from Midtrans email HTML/plain body.
 * Properly decodes HTML entities (&amp; -> &) so OSS/S3 signatures validate.
 */
function extractCsvDownloadUrl_(htmlBody, plainBody) {
  if (htmlBody) {
    // Prefer anchor whose text matches "Download Report"
    const anchorRegex = /<a\b[^>]*href\s*=\s*["']([^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi;
    let match;
    let fallbackCsvAnchor = null;

    while ((match = anchorRegex.exec(htmlBody)) !== null) {
      const rawUrl = decodeHtmlEntities_(match[1]).trim();
      const text = stripHtmlTags_(match[2]).trim();
      if (CONFIG.DOWNLOAD_LINK_TEXT_REGEX.test(text) && /^https?:\/\//i.test(rawUrl)) {
        return rawUrl;
      }
      if (!fallbackCsvAnchor && CONFIG.DOWNLOAD_URL_REGEX.test(rawUrl)) {
        fallbackCsvAnchor = rawUrl;
      }
    }

    if (fallbackCsvAnchor) return fallbackCsvAnchor;

    const rawHtmlMatch = htmlBody.match(CONFIG.DOWNLOAD_URL_REGEX);
    if (rawHtmlMatch) return decodeHtmlEntities_(rawHtmlMatch[0]).trim();
  }

  if (plainBody) {
    const plainMatch = plainBody.match(CONFIG.DOWNLOAD_URL_REGEX);
    if (plainMatch) return plainMatch[0].trim();
  }

  return null;
}

/**
 * Downloads CSV content from signed URL via UrlFetchApp.fetch().
 */
function fetchCsvFromUrl_(url) {
  try {
    const response = UrlFetchApp.fetch(url, {
      method: 'get',
      muteHttpExceptions: true,
      followRedirects: true
    });
    const code = response.getResponseCode();
    if (code !== 200) {
      return { ok: false, error: 'HTTP ' + code };
    }

    const headers = response.getAllHeaders ? response.getAllHeaders() : {};
    const contentType = String(headers['Content-Type'] || headers['content-type'] || '').toLowerCase();
    const blob = response.getBlob();

    if (contentType.indexOf('zip') !== -1 || url.toLowerCase().indexOf('.zip') !== -1) {
      return extractCsvFromZipBlob_(blob);
    }

    const text = response.getContentText('UTF-8') || '';
    const trimmed = text.trim();
    if (!trimmed) {
      return { ok: false, error: 'Empty response body' };
    }

    // Reject expired OSS XML (<Error><Code>AccessDenied</Code>...) or HTML login/error pages
    if (/^<\?xml\b|^<error\b|^<!doctype\s+html|^<html\b/i.test(trimmed)) {
      return { ok: false, error: 'Response is XML/HTML error page (likely expired link)' };
    }

    return { ok: true, csvText: text };
  } catch (err) {
    return { ok: false, error: err.message || String(err) };
  }
}

/**
 * Parses the Midtrans Daily Report HTML summary tables when CSV download link has expired.
 * Extracts "Transaction Summary per payment type" and cross-checks against "Total Transaction Summary".
 */
function parseDailyHtmlSummary_(htmlBody, subject, messageDate) {
  const warnings = [];
  if (!htmlBody) {
    return { ok: false, rows: [], warnings: ['Empty HTML body.'] };
  }

  // Extract report date from subject ("Midtrans Daily Report for 24-12-2026") or body
  let reportDate = null;
  const dateMatch = (subject + ' ' + stripHtmlTags_(htmlBody)).match(/\b(\d{2}-\d{2}-\d{4})\b/);
  if (dateMatch) {
    reportDate = normalizeDate(dateMatch[1]);
  }
  if (!reportDate && messageDate) {
    reportDate = normalizeDate(messageDate);
  }
  if (!reportDate) {
    return { ok: false, rows: [], warnings: ['Could not determine report date from email.'] };
  }

  const txnDate = toJakartaDateOnly_(reportDate);
  const dateKey = formatJakartaDateKey_(txnDate);
  const tables = parseHtmlTables_(htmlBody);

  let paymentRows = [];
  let settledTotal = null;
  let settledCount = 0;

  for (let t = 0; t < tables.length; t++) {
    const tbl = tables[t];
    if (tbl.length < 2) continue;

    const headerCells = tbl[0].map(function (c) { return c.toLowerCase(); });
    const hasPaymentType = headerCells.indexOf('payment type') !== -1;
    const hasStatus = headerCells.indexOf('status') !== -1;

    if (hasPaymentType && headerCells.indexOf('amount') !== -1) {
      const pIdx = headerCells.indexOf('payment type');
      const totalIdx = headerCells.indexOf('total');
      const amtIdx = headerCells.indexOf('amount');

      for (let r = 1; r < tbl.length; r++) {
        const row = tbl[r];
        const pType = normalizePaymentType_(row[pIdx]);
        const amt = normalizeNumber(row[amtIdx]);
        const cnt = totalIdx !== -1 ? normalizeNumber(row[totalIdx]) : 1;
        if (pType && amt > 0) {
          paymentRows.push({ paymentType: pType, count: cnt || 1, amount: amt });
        }
      }
    } else if (hasStatus && headerCells.indexOf('amount') !== -1) {
      const sIdx = headerCells.indexOf('status');
      const totalIdx = headerCells.indexOf('total');
      const amtIdx = headerCells.indexOf('amount');

      for (let r = 1; r < tbl.length; r++) {
        const row = tbl[r];
        if (/^settled$/i.test(String(row[sIdx] || '').trim())) {
          settledTotal = normalizeNumber(row[amtIdx]);
          settledCount = totalIdx !== -1 ? normalizeNumber(row[totalIdx]) : 0;
        }
      }
    }
  }

  if (paymentRows.length === 0 && settledTotal === null) {
    return { ok: false, rows: [], warnings: ['No Midtrans summary tables found in HTML body.'] };
  }

  // Legitimate zero-transaction day
  if (paymentRows.length === 0 && settledTotal === 0) {
    warnings.push('Report shows 0 settled transactions for ' + dateKey + '.');
    return { ok: true, rows: [], warnings: warnings };
  }

  if (paymentRows.length === 0 && settledTotal > 0) {
    paymentRows.push({ paymentType: 'OTHER', count: settledCount || 1, amount: settledTotal });
  }

  const paymentSum = paymentRows.reduce(function (acc, item) { return acc + item.amount; }, 0);
  if (settledTotal !== null && Math.abs(paymentSum - settledTotal) > 1) {
    warnings.push(
      'HTML summary cross-check mismatch on ' + dateKey + ': payment sum=' + paymentSum + ', settled total=' + settledTotal
    );
  }

  const records = paymentRows.map(function (item) {
    const safeType = item.paymentType.replace(/[^A-Z0-9_-]/gi, '_');
    const orderId = 'HTML-SUMMARY-' + dateKey + '-' + safeType;
    return {
      paymentType: item.paymentType,
      transactionTime: txnDate,
      orderId: orderId,
      currency: 'IDR',
      amount: item.amount,
      status: 'settlement',
      transactionType: CONFIG.DEFAULT_TRANSACTION_TYPE,
      _txn_date: txnDate,
      _source_type: 'html_fallback',
      _row_count: item.count,
      _composite_key: 'HTML-SUMMARY|' + dateKey + '|' + safeType,
      extraFields: {}
    };
  });

  return { ok: true, rows: records, warnings: warnings };
}

// ============================================================================
// PAYOUT REQUEST EMAIL SYNC ENGINE (RAW_PAYOUTS)
// ============================================================================

function runPayoutSync_(isDryRun) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = isDryRun
    ? ss.getSheetByName(CONFIG.SHEETS.RAW_PAYOUTS)
    : ensureSheetWithHeaders_(ss, CONFIG.SHEETS.RAW_PAYOUTS, DEFAULT_HEADERS.RAW_PAYOUTS);

  const stats = {
    mode: isDryRun ? 'dry_run_payouts' : 'sync_payouts',
    messagesProcessed: 0,
    rowsAdded: 0,
    rowsUpdated: 0,
    rowsSkipped: 0,
    htmlFallbackUsed: 0,
    warnings: []
  };

  const query = isDryRun ? CONFIG.PAYOUT_DRY_RUN_QUERY : CONFIG.PAYOUT_GMAIL_QUERY;
  const threads = GmailApp.search(query, 0, isDryRun ? 10 : CONFIG.MAX_THREADS_PER_RUN);
  let messages = flattenAndSortMessages_(threads);

  if (messages.length === 0) {
    Logger.log('No Payout messages matched query: ' + query);
    if (!isDryRun) appendSyncLog_(ss, stats);
    return stats;
  }

  if (isDryRun) {
    messages = [messages[messages.length - 1]];
  }

  let headers = sheet ? getSheetHeaders_(sheet) : DEFAULT_HEADERS.RAW_PAYOUTS.slice();
  if (headers.length === 0) headers = DEFAULT_HEADERS.RAW_PAYOUTS.slice();

  const existingData = (sheet && sheet.getLastRow() > 1)
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues()
    : [];

  const payoutIdCol = resolveHeaderIndex_(headers, COLUMN_ALIASES.payouts.payoutId);
  const ingestedAtCol = ensureHeaderInList_(headers, '_ingested_at');
  const lastUpdatedCol = ensureHeaderInList_(headers, '_last_updated_at');
  const headersChanged = sheet && headers.length > sheet.getLastColumn();

  for (let r = 0; r < existingData.length; r++) {
    while (existingData[r].length < headers.length) existingData[r].push('');
  }

  const keyToIndex = {};
  if (payoutIdCol !== -1) {
    for (let r = 0; r < existingData.length; r++) {
      const k = stripLeadingApostrophe_(String(existingData[r][payoutIdCol] || '').trim()).toLowerCase();
      if (k) keyToIndex[k] = r;
    }
  }

  const now = new Date();
  let rewriteNeeded = false;
  const rowsToAppend = [];
  const processedThreads = [];
  const failedThreadIds = {};

  for (let m = 0; m < messages.length; m++) {
    const msg = messages[m];
    const subject = msg.getSubject() || '(no subject)';
    const extracted = extractPayoutFromMessage_(msg);

    if (!extracted.ok) {
      stats.warnings.push('[' + subject + '] ' + extracted.warnings.join('; '));
      failedThreadIds[msg.getThread().getId()] = true;
      continue;
    }

    stats.messagesProcessed++;
    const rec = extracted.payout;

    if (isDryRun) {
      Logger.log(
        '[DryRun Payout] Subject="' + subject + '", payoutId=' + rec.payoutId +
        ', gross=' + rec.grossAmount + ', mdr=' + rec.totalMdr + ', net=' + rec.payableNett
      );
    }

    const rowArr = buildPayoutRowArray_(headers, rec, now, msg.getId());
    const key = rec.payoutId.toLowerCase();

    if (Object.prototype.hasOwnProperty.call(keyToIndex, key)) {
      const existingIdx = keyToIndex[key];
      const targetRow = existingIdx >= 0
        ? existingData[existingIdx]
        : rowsToAppend[-(existingIdx + 1)];

      if (hasPayoutRowChanged_(headers, targetRow, rowArr)) {
        rowArr[ingestedAtCol] = targetRow[ingestedAtCol] || now;
        rowArr[lastUpdatedCol] = now;
        if (existingIdx >= 0) {
          existingData[existingIdx] = rowArr;
          rewriteNeeded = true;
        } else {
          rowsToAppend[-(existingIdx + 1)] = rowArr;
        }
        stats.rowsUpdated++;
      } else {
        stats.rowsSkipped++;
      }
    } else {
      const appendIdx = rowsToAppend.length;
      rowsToAppend.push(rowArr);
      keyToIndex[key] = -(appendIdx + 1);
      stats.rowsAdded++;
    }

    if (!isDryRun) {
      processedThreads.push(msg.getThread());
    }
  }

  if (!isDryRun) {
    if (headersChanged) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      styleHeaderRow_(sheet, '#2F5597', '#FFFFFF');
    }

    if (rewriteNeeded) {
      const finalRows = existingData.concat(rowsToAppend);
      const oldLastRow = sheet.getLastRow();
      if (oldLastRow > 1) {
        sheet.getRange(2, 1, oldLastRow - 1, headers.length).clearContent();
      }
      if (finalRows.length > 0) {
        sheet.getRange(2, 1, finalRows.length, headers.length).setValues(finalRows);
      }
    } else if (rowsToAppend.length > 0) {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rowsToAppend.length, headers.length).setValues(rowsToAppend);
    }

    if (headersChanged || rewriteNeeded || rowsToAppend.length > 0) {
      formatRawPayoutsColumns_(sheet);
    }

    const safeThreads = processedThreads.filter(function (th) { return !failedThreadIds[th.getId()]; });
    if (safeThreads.length > 0) {
      applyProcessedLabel_(safeThreads);
    }

    appendSyncLog_(ss, stats);
    Logger.log('syncMidtransPayoutEmails completed: ' + formatStatsSummary_(stats));
  }

  return stats;
}

/**
 * Parses Midtrans "Payout Request" email HTML summary table.
 * Handles both English ("Payout Request") and Indonesian ("Pembayaran Berhasil") formats cleanly.
 */
function extractPayoutFromMessage_(message) {
  const htmlBody = message.getBody() || '';
  const plainBody = message.getPlainBody() || stripHtmlTags_(htmlBody);
  const fullText = stripHtmlTags_(htmlBody) + ' ' + plainBody;

  // Match Payout ID like P790918486
  const idMatch = fullText.match(/payout(?:\s+request)?\s+([A-Z]\d{6,})/i);
  if (!idMatch) {
    return { ok: false, payout: null, warnings: ['Could not find Payout ID in email body.'] };
  }
  const payoutId = idMatch[1].trim().toUpperCase();

  // Parse key-value tables in HTML
  const tables = parseHtmlTables_(htmlBody);
  const kv = {};
  for (let t = 0; t < tables.length; t++) {
    for (let r = 0; r < tables[t].length; r++) {
      const row = tables[t][r];
      if (row.length >= 2) {
        const key = row[0].replace(/\s+/g, ' ').trim().toLowerCase();
        const val = row[1].replace(/\s+/g, ' ').trim();
        if (key) kv[key] = val;
      }
    }
  }

  const pickVal = function (keys) {
    for (let i = 0; i < keys.length; i++) {
      if (Object.prototype.hasOwnProperty.call(kv, keys[i])) return kv[keys[i]];
    }
    return null;
  };

  const grossRaw = pickVal(['gross payout amount', 'gross amount']);
  const mdrRaw = pickVal(['mdr', 'total mdr']);
  const txnFeeRaw = pickVal(['transaction fee', 'total transaction fee']);
  const refundRaw = pickVal(['refund', 'refund amount', 'total refund']);
  const transferFeeRaw = pickVal(['transfer fee', 'bank transfer fee']);
  const netRaw = pickVal(['net (rounded) payout amount', 'net payout amount', 'payable (nett)', 'payable amount']);
  const bankName = pickVal(['bank name', 'destination bank']) || '';

  if (grossRaw === null && netRaw === null) {
    return { ok: false, payout: null, warnings: ['Could not find Payout Summary amounts in HTML table.'] };
  }

  const msgDate = normalizeDate(message.getDate()) || new Date();
  const payoutDate = toJakartaDateOnly_(msgDate);

  const grossAmount = grossRaw !== null ? normalizeNumber(grossRaw) : 0;
  const totalMdr = mdrRaw !== null ? Math.abs(normalizeNumber(mdrRaw)) : 0;
  const totalTransactionFee = txnFeeRaw !== null ? Math.abs(normalizeNumber(txnFeeRaw)) : 0;
  const refund = refundRaw !== null ? Math.abs(normalizeNumber(refundRaw)) : 0;
  const bankTransferFee = transferFeeRaw !== null ? Math.abs(normalizeNumber(transferFeeRaw)) : 0;
  const payableNett = netRaw !== null
    ? normalizeNumber(netRaw)
    : (grossAmount - totalMdr - totalTransactionFee - refund - bankTransferFee);

  return {
    ok: true,
    warnings: [],
    payout: {
      payoutId: payoutId,
      payoutDate: payoutDate,
      grossAmount: grossAmount,
      totalMdr: totalMdr,
      totalTransactionFee: totalTransactionFee,
      bankTransferFee: bankTransferFee,
      refund: refund,
      refundType: '',
      payableNett: payableNett,
      destinationBank: bankName,
      status: 'Processed',
      notes: 'Synced from Gmail Payout Request'
    }
  };
}

// ============================================================================
// NORMALIZATION & PARSING UTILITIES
// ============================================================================

/**
 * Cleans IDR & generic currency strings into plain JS numbers.
 * Examples:
 *   "Rp95.000,00"    -> 95000
 *   "Rp 100.000,00"  -> 100000
 *   "-Rp 500,00"     -> -500
 *   "5000" / "5000.0"-> 5000
 *   "1,250,000.50"   -> 1250000.5
 *   "(25.000)"       -> -25000
 */
function normalizeNumber(value) {
  if (typeof value === 'number') {
    return isFinite(value) ? value : 0;
  }
  if (value === null || value === undefined) return 0;

  let str = String(value).trim();
  if (!str || str === '-' || str === '--') return 0;

  let isNegative = false;
  if (/^\(.*\)$/.test(str)) {
    isNegative = true;
    str = str.slice(1, -1).trim();
  }
  if (str.indexOf('-') !== -1) {
    isNegative = true;
  }

  // Strip currency markers, spaces, and signs
  str = str.replace(/rp\.?|idr/gi, '').replace(/[\s+()-]/g, '');
  if (!str) return 0;

  const hasDot = str.indexOf('.') !== -1;
  const hasComma = str.indexOf(',') !== -1;

  if (hasDot && hasComma) {
    // Whichever separator appears last is the decimal separator
    if (str.lastIndexOf(',') > str.lastIndexOf('.')) {
      str = str.replace(/\./g, '').replace(',', '.');
    } else {
      str = str.replace(/,/g, '');
    }
  } else if (hasComma) {
    // e.g. "95000,50" -> decimal; "95,000" or "1,250,000" -> thousands
    if (/,\d{1,2}$/.test(str) && str.indexOf(',') === str.lastIndexOf(',')) {
      str = str.replace(',', '.');
    } else {
      str = str.replace(/,/g, '');
    }
  } else if (hasDot) {
    // e.g. "95.000" or "1.250.000" -> Indonesian thousands; "5000.0" / "5000.00" -> decimal
    if (/^\d{1,3}(\.\d{3})+$/.test(str)) {
      str = str.replace(/\./g, '');
    }
  }

  const num = Number(str);
  if (!isFinite(num)) return 0;
  return isNegative ? -Math.abs(num) : num;
}

/**
 * Parses Midtrans timestamp/date strings into real Date objects compatible with Asia/Jakarta.
 * Supports:
 *   - Date instances
 *   - ISO 8601 ("2026-12-25T16:44:27.000+07:00")
 *   - "YYYY-MM-DD" / "YYYY-MM-DD HH:mm:ss"
 *   - "DD-MM-YYYY" / "DD/MM/YYYY" (with optional HH:mm:ss)
 *   - Midtrans Payout Details format ("Dec 25 2026, 06:25")
 */
function normalizeDate(value) {
  if (value instanceof Date) {
    return isNaN(value.getTime()) ? null : new Date(value.getTime());
  }
  if (value === null || value === undefined) return null;

  const str = String(value).trim();
  if (!str) return null;

  // ISO 8601 with explicit timezone offset or Z
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})$/i.test(str)) {
    const isoDate = new Date(str);
    return isNaN(isoDate.getTime()) ? null : isoDate;
  }

  // YYYY-MM-DD or YYYY/MM/DD with optional time (assume Asia/Jakarta +07:00)
  let m = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if (m) {
    return buildJakartaDate_(Number(m[1]), Number(m[2]), Number(m[3]), Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0));
  }

  // DD-MM-YYYY or DD/MM/YYYY with optional time (Midtrans subject format: 24-12-2026)
  m = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if (m) {
    return buildJakartaDate_(Number(m[3]), Number(m[2]), Number(m[1]), Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0));
  }

  // "Dec 25 2026, 06:25" or "25 Dec 2026 06:25"
  const monthNames = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12
  };
  m = str.match(/^([A-Za-z]{3,9})\s+(\d{1,2}),?\s+(\d{4})(?:,?\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if (m) {
    const mon = monthNames[m[1].slice(0, 3).toLowerCase()];
    if (mon) {
      return buildJakartaDate_(Number(m[3]), mon, Number(m[2]), Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0));
    }
  }
  m = str.match(/^(\d{1,2})\s+([A-Za-z]{3,9}),?\s+(\d{4})(?:,?\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if (m) {
    const mon = monthNames[m[2].slice(0, 3).toLowerCase()];
    if (mon) {
      return buildJakartaDate_(Number(m[3]), mon, Number(m[1]), Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0));
    }
  }

  // Last-resort JS Date fallback
  const fallback = new Date(str);
  return isNaN(fallback.getTime()) ? null : fallback;
}

/**
 * Parses CSV text handling UTF-8 BOM, \r\n line endings, quoted commas,
 * and automatic comma vs semicolon delimiter detection.
 */
function parseCsvText_(rawText) {
  if (!rawText) return [];
  let text = String(rawText);
  if (text.charCodeAt(0) === 0xFEFF) {
    text = text.slice(1);
  }
  text = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  if (!text) return [];

  const delimiter = detectCsvDelimiter_(text);
  try {
    const parsed = Utilities.parseCsv(text, delimiter);
    return Array.isArray(parsed) ? parsed : [];
  } catch (err) {
    Logger.log('Utilities.parseCsv failed, falling back to manual CSV parser: ' + err.message);
    return fallbackCsvParse_(text, delimiter);
  }
}

function detectCsvDelimiter_(text) {
  const firstLineEnd = text.indexOf('\n');
  const firstLine = firstLineEnd === -1 ? text : text.slice(0, firstLineEnd);
  let commas = 0;
  let semicolons = 0;
  let inQuotes = false;

  for (let i = 0; i < firstLine.length; i++) {
    const ch = firstLine[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
    } else if (!inQuotes) {
      if (ch === ',') commas++;
      else if (ch === ';') semicolons++;
    }
  }
  return semicolons > commas ? ';' : ',';
}

function fallbackCsvParse_(text, delimiter) {
  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const next = i + 1 < text.length ? text[i + 1] : '';

    if (inQuotes) {
      if (ch === '"' && next === '"') {
        field += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        field += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === delimiter) {
        row.push(field);
        field = '';
      } else if (ch === '\n') {
        row.push(field);
        rows.push(row);
        row = [];
        field = '';
      } else {
        field += ch;
      }
    }
  }
  row.push(field);
  rows.push(row);
  return rows;
}

// ============================================================================
// INTERNAL HELPERS (SHEETS, HTML PARSING, UPSERT, GMAIL)
// ============================================================================

function ensureSheetWithHeaders_(ss, sheetName, defaultHeaders) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  if (sheet.getLastRow() === 0 || getSheetHeaders_(sheet).every(function (h) { return h === ''; })) {
    sheet.getRange(1, 1, 1, defaultHeaders.length).setValues([defaultHeaders]);
  }
  sheet.setFrozenRows(1);
  return sheet;
}

function getSheetHeaders_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0 || sheet.getLastRow() === 0) return [];
  return sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
    return String(h || '').trim();
  });
}

function resolveHeaderIndex_(headers, aliases) {
  if (!headers || !aliases) return -1;
  const normalized = headers.map(function (h) { return String(h || '').trim().toLowerCase(); });
  for (let a = 0; a < aliases.length; a++) {
    const idx = normalized.indexOf(String(aliases[a]).trim().toLowerCase());
    if (idx !== -1) return idx;
  }
  return -1;
}

function resolveColLetter_(headers, aliases) {
  const idx = resolveHeaderIndex_(headers, aliases);
  return idx === -1 ? null : colIndexToLetter_(idx);
}

function colIndexToLetter_(zeroBasedIdx) {
  let col = zeroBasedIdx + 1;
  let letter = '';
  while (col > 0) {
    const rem = (col - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    col = Math.floor((col - 1) / 26);
  }
  return letter;
}

function quoteSheetName_(name) {
  return "'" + String(name).replace(/'/g, "''") + "'";
}

function ensureHeaderInList_(headers, headerName) {
  const target = headerName.toLowerCase();
  for (let i = 0; i < headers.length; i++) {
    if (String(headers[i] || '').trim().toLowerCase() === target) return i;
  }
  headers.push(headerName);
  return headers.length - 1;
}

function findOrMatchTransactionHeader_(sheetHeaders, incomingHeader) {
  const target = incomingHeader.trim().toLowerCase();
  for (let i = 0; i < sheetHeaders.length; i++) {
    if (String(sheetHeaders[i] || '').trim().toLowerCase() === target) return i;
  }
  // Check canonical aliases so alias variations map to existing canonical column
  const groups = Object.keys(COLUMN_ALIASES.transactions);
  for (let g = 0; g < groups.length; g++) {
    const aliases = COLUMN_ALIASES.transactions[groups[g]].map(function (a) { return a.toLowerCase(); });
    if (aliases.indexOf(target) !== -1) {
      const existing = resolveHeaderIndex_(sheetHeaders, COLUMN_ALIASES.transactions[groups[g]]);
      if (existing !== -1) return existing;
    }
  }
  return -1;
}

function buildCompositeKey_(rec) {
  const fieldLookup = {
    'order id': rec.orderId,
    'transaction type': rec.transactionType || CONFIG.DEFAULT_TRANSACTION_TYPE,
    'payment type': rec.paymentType,
    'transaction time': rec.transactionTime ? formatJakartaDateKey_(rec.transactionTime) : ''
  };
  const parts = CONFIG.COMPOSITE_KEY_FIELDS.map(function (f) {
    const k = String(f).trim().toLowerCase();
    return String(fieldLookup[k] !== undefined ? fieldLookup[k] : '').trim();
  });
  return parts.join('|');
}

function buildTransactionRowArray_(headers, rec, timestamp, messageId) {
  const row = new Array(headers.length).fill('');
  const setByAlias = function (aliases, val) {
    const idx = resolveHeaderIndex_(headers, aliases);
    if (idx !== -1) row[idx] = val;
  };

  // Fill any extra/drift CSV columns first so canonical normalized values take precedence
  if (rec.extraFields) {
    Object.keys(rec.extraFields).forEach(function (hName) {
      const idx = findOrMatchTransactionHeader_(headers, hName);
      if (idx !== -1) row[idx] = rec.extraFields[hName];
    });
  }

  setByAlias(COLUMN_ALIASES.transactions.paymentType, rec.paymentType);
  setByAlias(COLUMN_ALIASES.transactions.transactionTime, rec.transactionTime);
  setByAlias(COLUMN_ALIASES.transactions.orderId, rec.orderId);
  setByAlias(COLUMN_ALIASES.transactions.currency, rec.currency);
  setByAlias(COLUMN_ALIASES.transactions.amount, rec.amount);
  setByAlias(COLUMN_ALIASES.transactions.status, rec.status);
  setByAlias(COLUMN_ALIASES.transactions.transactionType, rec.transactionType);
  setByAlias(COLUMN_ALIASES.transactions.txnDate, rec._txn_date);
  setByAlias(COLUMN_ALIASES.transactions.sourceType, rec._source_type);
  setByAlias(COLUMN_ALIASES.transactions.rowCount, rec._row_count);
  setByAlias(COLUMN_ALIASES.transactions.compositeKey, rec._composite_key);
  setByAlias(COLUMN_ALIASES.transactions.ingestedAt, timestamp);
  setByAlias(COLUMN_ALIASES.transactions.sourceMessageId, messageId);
  setByAlias(COLUMN_ALIASES.transactions.lastUpdatedAt, timestamp);

  return row;
}

function hasTransactionRowChanged_(headers, existingRow, incomingRow) {
  const ignoredCols = {};
  ['_ingested_at', '_source_message_id', '_last_updated_at'].forEach(function (h) {
    const idx = resolveHeaderIndex_(headers, [h]);
    if (idx !== -1) ignoredCols[idx] = true;
  });

  for (let i = 0; i < headers.length; i++) {
    if (ignoredCols[i]) continue;
    if (normalizeComparableValue_(existingRow[i]) !== normalizeComparableValue_(incomingRow[i])) {
      return true;
    }
  }
  return false;
}

function buildPayoutRowArray_(headers, rec, timestamp, messageId) {
  const row = new Array(headers.length).fill('');
  const setByAlias = function (aliases, val) {
    const idx = resolveHeaderIndex_(headers, aliases);
    if (idx !== -1) row[idx] = val;
  };

  setByAlias(COLUMN_ALIASES.payouts.payoutId, rec.payoutId);
  setByAlias(COLUMN_ALIASES.payouts.payoutDate, rec.payoutDate);
  setByAlias(COLUMN_ALIASES.payouts.grossAmount, rec.grossAmount);
  setByAlias(COLUMN_ALIASES.payouts.totalMdr, rec.totalMdr);
  setByAlias(COLUMN_ALIASES.payouts.totalTransactionFee, rec.totalTransactionFee);
  setByAlias(COLUMN_ALIASES.payouts.bankTransferFee, rec.bankTransferFee);
  setByAlias(COLUMN_ALIASES.payouts.refund, rec.refund);
  setByAlias(COLUMN_ALIASES.payouts.refundType, rec.refundType);
  setByAlias(COLUMN_ALIASES.payouts.payableNett, rec.payableNett);
  setByAlias(COLUMN_ALIASES.payouts.destinationBank, rec.destinationBank);
  setByAlias(COLUMN_ALIASES.payouts.status, rec.status);
  setByAlias(COLUMN_ALIASES.payouts.notes, rec.notes);
  setByAlias(COLUMN_ALIASES.payouts.ingestedAt, timestamp);
  setByAlias(COLUMN_ALIASES.payouts.sourceMessageId, messageId);
  setByAlias(COLUMN_ALIASES.payouts.lastUpdatedAt, timestamp);

  return row;
}

function hasPayoutRowChanged_(headers, existingRow, incomingRow) {
  const ignoredCols = {};
  ['_ingested_at', '_source_message_id', '_last_updated_at'].forEach(function (h) {
    const idx = resolveHeaderIndex_(headers, [h]);
    if (idx !== -1) ignoredCols[idx] = true;
  });

  for (let i = 0; i < headers.length; i++) {
    if (ignoredCols[i]) continue;
    if (normalizeComparableValue_(existingRow[i]) !== normalizeComparableValue_(incomingRow[i])) {
      return true;
    }
  }
  return false;
}

function normalizeComparableValue_(val) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date) return isNaN(val.getTime()) ? '' : String(val.getTime());
  if (typeof val === 'number') return String(val);
  return String(val).trim();
}

function normalizePaymentType_(val) {
  const cleaned = String(val || '').trim().toUpperCase();
  if (!cleaned) return '';
  if (cleaned === 'GOPAY' || cleaned === 'GO_PAY' || cleaned === 'GO-PAY') return 'GO-PAY';
  if (cleaned === 'QRIS') return 'QRIS';
  return cleaned;
}

function stripLeadingApostrophe_(str) {
  return String(str || '').replace(/^'+/, '').trim();
}

function buildJakartaDate_(year, month, day, hour, minute, second) {
  // Asia/Jakarta is permanently UTC+7 (no DST)
  const utcMs = Date.UTC(year, month - 1, day, hour - 7, minute, second, 0);
  const d = new Date(utcMs);
  return isNaN(d.getTime()) ? null : d;
}

function toJakartaDateOnly_(date) {
  if (!(date instanceof Date) || isNaN(date.getTime())) return '';
  // Shift to WIB (+7h) to read Jakarta calendar Y-M-D safely regardless of runtime host TZ
  const wib = new Date(date.getTime() + 7 * 3600 * 1000);
  return buildJakartaDate_(wib.getUTCFullYear(), wib.getUTCMonth() + 1, wib.getUTCDate(), 0, 0, 0);
}

function formatJakartaDateKey_(val) {
  const d = val instanceof Date ? val : normalizeDate(val);
  if (!d) return '';
  const wib = new Date(d.getTime() + 7 * 3600 * 1000);
  const y = wib.getUTCFullYear();
  const m = String(wib.getUTCMonth() + 1).padStart(2, '0');
  const day = String(wib.getUTCDate()).padStart(2, '0');
  return y + '-' + m + '-' + day;
}

function extractCsvFromZipBlob_(blob) {
  try {
    const files = Utilities.unzip(blob) || [];
    for (let i = 0; i < files.length; i++) {
      const name = String(files[i].getName() || '').toLowerCase();
      if (name.endsWith('.csv')) {
        return { ok: true, csvText: files[i].getDataAsString('UTF-8') };
      }
    }
    return { ok: false, error: 'ZIP archive does not contain a .csv file' };
  } catch (err) {
    return { ok: false, error: 'Failed to unzip archive: ' + err.message };
  }
}

/**
 * Stack-based HTML table parser that correctly extracts leaf (innermost) tables
 * even when Midtrans wraps email content inside nested layout tables.
 */
function parseHtmlTables_(html) {
  const tables = [];
  if (!html) return tables;

  const tokenRegex = /<\/?table\b[^>]*>/gi;
  const stack = [];
  const leafBlocks = [];
  let match;

  while ((match = tokenRegex.exec(html)) !== null) {
    const tag = match[0];
    if (/^<table\b/i.test(tag)) {
      stack.push({ start: match.index + tag.length, hasChildTable: false });
      if (stack.length >= 2) {
        stack[stack.length - 2].hasChildTable = true;
      }
    } else if (stack.length > 0) {
      const top = stack.pop();
      if (!top.hasChildTable) {
        leafBlocks.push(html.slice(top.start, match.index));
      }
    }
  }

  for (let b = 0; b < leafBlocks.length; b++) {
    const rows = [];
    const trRegex = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
    let rMatch;
    while ((rMatch = trRegex.exec(leafBlocks[b])) !== null) {
      const cells = [];
      const cellRegex = /<t[dh]\b[^>]*>([\s\S]*?)<\/t[dh]>/gi;
      let cMatch;
      while ((cMatch = cellRegex.exec(rMatch[1])) !== null) {
        cells.push(stripHtmlTags_(cMatch[1]).replace(/\s+/g, ' ').trim());
      }
      if (cells.length > 0) rows.push(cells);
    }
    if (rows.length > 0) tables.push(rows);
  }
  return tables;
}

function stripHtmlTags_(html) {
  return decodeHtmlEntities_(String(html || '').replace(/<[^>]+>/g, ' '));
}

function decodeHtmlEntities_(str) {
  return String(str || '')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&nbsp;/gi, ' ');
}

function flattenAndSortMessages_(threads) {
  const messages = [];
  for (let t = 0; t < threads.length; t++) {
    const threadMsgs = threads[t].getMessages() || [];
    for (let m = 0; m < threadMsgs.length; m++) {
      messages.push(threadMsgs[m]);
    }
  }
  // Oldest-to-newest so newer statuses accurately overwrite older ones
  messages.sort(function (a, b) {
    return a.getDate().getTime() - b.getDate().getTime();
  });
  return messages;
}

function applyProcessedLabel_(threads) {
  if (!threads || threads.length === 0) return;
  let label = GmailApp.getUserLabelByName(CONFIG.PROCESSED_LABEL);
  if (!label) {
    label = GmailApp.createLabel(CONFIG.PROCESSED_LABEL);
  }

  // Deduplicate threads before applying label
  const seen = {};
  for (let i = 0; i < threads.length; i++) {
    const id = threads[i].getId();
    if (!seen[id]) {
      seen[id] = true;
      threads[i].addLabel(label);
    }
  }
}

function appendSyncLog_(ss, stats) {
  const logSheet = ensureSheetWithHeaders_(ss, CONFIG.SHEETS.SYNC_LOG, DEFAULT_HEADERS.SYNC_LOG);
  const nextRow = logSheet.getLastRow() + 1;
  logSheet.getRange(nextRow, 1, 1, 8).setValues([[
    new Date(),
    stats.mode,
    stats.messagesProcessed,
    stats.rowsAdded,
    stats.rowsUpdated,
    stats.rowsSkipped,
    stats.htmlFallbackUsed,
    stats.warnings.join(' | ')
  ]]);
}

/**
 * Reads user-entered manual inputs from Summary_PnL by label before a rebuild
 * so Report Year, Daily Month, Received in Bank, Reserve %, and Split Count
 * survive layout updates and refreshes untouched.
 */
function readPreservedSummaryInputs_(summarySheet) {
  const result = {
    year: null,
    month: null,
    bankSelectedYear: '',
    bankAllTime: '',
    reservePct: '',
    splitCount: ''
  };
  const lastRow = summarySheet.getLastRow();
  if (lastRow < 2) return result;

  result.year = summarySheet.getRange('B2').getFormula() || summarySheet.getRange('B2').getValue();
  result.month = summarySheet.getRange('E2').getFormula() || summarySheet.getRange('E2').getValue();

  const colsToRead = Math.min(Math.max(summarySheet.getLastColumn(), 6), 8);
  const values = summarySheet.getRange(1, 1, lastRow, colsToRead).getValues();
  for (let r = 0; r < values.length; r++) {
    const label = String(values[r][0] || '').trim();
    if (label === 'Selected Year' && colsToRead >= 4) {
      result.bankSelectedYear = values[r][3];
    } else if (label === 'All-Time' && colsToRead >= 4) {
      result.bankAllTime = values[r][3];
    } else if (label === 'Target Month (Cell E2)' && r + 1 < values.length && colsToRead >= 6) {
      result.reservePct = values[r + 1][2];
      result.splitCount = values[r + 1][5];
    }
  }
  return result;
}

function styleHeaderRow_(sheet, bgColor, fontColor) {
  const lastCol = sheet.getLastColumn();
  if (lastCol <= 0) return;
  sheet.getRange(1, 1, 1, lastCol)
    .setBackground(bgColor)
    .setFontColor(fontColor)
    .setFontWeight('bold');
}

function formatRawTransactionsColumns_(sheet) {
  const headers = getSheetHeaders_(sheet);
  const maxRows = Math.max(sheet.getLastRow(), 2);
  const dataRowCount = maxRows - 1;

  const orderIdx = resolveHeaderIndex_(headers, COLUMN_ALIASES.transactions.orderId);
  const amountIdx = resolveHeaderIndex_(headers, COLUMN_ALIASES.transactions.amount);
  const timeIdx = resolveHeaderIndex_(headers, COLUMN_ALIASES.transactions.transactionTime);
  const dateIdx = resolveHeaderIndex_(headers, COLUMN_ALIASES.transactions.txnDate);

  if (orderIdx !== -1) sheet.getRange(2, orderIdx + 1, dataRowCount, 1).setNumberFormat('@');
  if (amountIdx !== -1) sheet.getRange(2, amountIdx + 1, dataRowCount, 1).setNumberFormat('#,##0');
  if (timeIdx !== -1) sheet.getRange(2, timeIdx + 1, dataRowCount, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  if (dateIdx !== -1) sheet.getRange(2, dateIdx + 1, dataRowCount, 1).setNumberFormat('yyyy-mm-dd');
}

function formatRawPayoutsColumns_(sheet) {
  const headers = getSheetHeaders_(sheet);
  const maxRows = Math.max(sheet.getLastRow(), 2);
  const dataRowCount = maxRows - 1;

  const idIdx = resolveHeaderIndex_(headers, COLUMN_ALIASES.payouts.payoutId);
  const dateIdx = resolveHeaderIndex_(headers, COLUMN_ALIASES.payouts.payoutDate);
  const moneyKeys = ['grossAmount', 'totalMdr', 'totalTransactionFee', 'bankTransferFee', 'refund', 'payableNett'];

  if (idIdx !== -1) sheet.getRange(2, idIdx + 1, dataRowCount, 1).setNumberFormat('@');
  if (dateIdx !== -1) sheet.getRange(2, dateIdx + 1, dataRowCount, 1).setNumberFormat('yyyy-mm-dd');

  moneyKeys.forEach(function (k) {
    const idx = resolveHeaderIndex_(headers, COLUMN_ALIASES.payouts[k]);
    if (idx !== -1) sheet.getRange(2, idx + 1, dataRowCount, 1).setNumberFormat('#,##0');
  });
}

function formatManualExpensesSheet_(sheet) {
  const headers = getSheetHeaders_(sheet);
  const validationRows = Math.max(sheet.getMaxRows() - 1, 500);
  const dateIdx = resolveHeaderIndex_(headers, COLUMN_ALIASES.expenses.date);
  const catIdx = resolveHeaderIndex_(headers, COLUMN_ALIASES.expenses.category);
  const amtIdx = resolveHeaderIndex_(headers, COLUMN_ALIASES.expenses.amount);
  const pmIdx = resolveHeaderIndex_(headers, COLUMN_ALIASES.expenses.paymentMethod);

  if (dateIdx !== -1) sheet.getRange(2, dateIdx + 1, validationRows, 1).setNumberFormat('yyyy-mm-dd');
  if (amtIdx !== -1) sheet.getRange(2, amtIdx + 1, validationRows, 1).setNumberFormat('#,##0');

  if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.newDataValidation) {
    if (catIdx !== -1) {
      const catRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(CONFIG.EXPENSE_CATEGORIES, true)
        .setAllowInvalid(true)
        .build();
      sheet.getRange(2, catIdx + 1, validationRows, 1).setDataValidation(catRule);
    }
    if (pmIdx !== -1) {
      const pmRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(CONFIG.PAYMENT_METHODS, true)
        .setAllowInvalid(true)
        .build();
      sheet.getRange(2, pmIdx + 1, validationRows, 1).setDataValidation(pmRule);
    }
  }
}

function formatStatsSummary_(stats) {
  return 'messages=' + stats.messagesProcessed +
    ', added=' + stats.rowsAdded +
    ', updated=' + stats.rowsUpdated +
    ', skipped=' + stats.rowsSkipped +
    ', htmlFallback=' + stats.htmlFallbackUsed +
    (stats.warnings.length > 0 ? ', warnings=' + stats.warnings.length : '');
}

function notifyUi_(title, message) {
  try {
    SpreadsheetApp.getUi().alert(title, message, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (err) {
    // Non-UI execution (triggers / script editor / tests)
  }
}
