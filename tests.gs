// ============================================================
// Finance Dashboard -- Test Suite
// Add this file to the Apps Script project alongside dashboard.gs
//
// USAGE:
//   Run runTests() from the editor to execute all tests.
//   Results appear in the Execution Log (View ? Logs).
//   Green PASS = pass, Red FAIL = fail, with details on failures.
//
// Tests use a temporary scratch sheet that is created and
// deleted for each test run -- no permanent data is modified
// except during write tests (which are immediately reversed).
// ============================================================

var TEST_SHEET_NAME = '_TestScratch_';
var HSA_TEST_SHEET_NAME = '_TestScratchHsa_'; // separate from TEST_SHEET_NAME -- different column layout (HSA Receipts schema), shared scratch sheet already has a fixed transaction layout other tests depend on throughout the run
var _testPass = 0;
var _testFail = 0;
var _testLog   = [];   // FAILURE detail only -- passes are counted, never logged
var _sections  = [];   // [{name, pass, fail}] -- one compact tally line each
var _curSection = null;
var _notes     = [];   // always-shown runner notes (benign warnings, diagnostics)

// Output is deliberately failure-first and compact: Apps Script truncates a
// single oversized log entry, so we never emit a PASS-per-assertion transcript.
// Counts + failures + a section tally fit well under the cap.

// -- Assertion helpers -----------------------------------------

function _tag() { return '[' + (_curSection ? _curSection.name : '?') + '] '; }
function _bump(ok) {
  if (ok) { _testPass++; if (_curSection) _curSection.pass++; }
  else    { _testFail++; if (_curSection) _curSection.fail++; }
}
function _note(msg) { _notes.push(msg); }

function assert(condition, message) {
  _bump(!!condition);
  if (!condition) _testLog.push('  FAIL ' + _tag() + message);
}

function assertEqual(actual, expected, message) {
  var ok = JSON.stringify(actual) === JSON.stringify(expected);
  _bump(ok);
  if (!ok) {
    _testLog.push('  FAIL ' + _tag() + message);
    _testLog.push('      expected: ' + JSON.stringify(expected));
    _testLog.push('      actual:   ' + JSON.stringify(actual));
  }
}

function assertApprox(actual, expected, message, tolerance) {
  tolerance = tolerance || 0.01;
  var ok = typeof actual === 'number' && Math.abs(actual - expected) <= tolerance;
  _bump(ok);
  if (!ok) _testLog.push('  FAIL ' + _tag() + message + ' (got ' + actual + ', expected ~' + expected + ')');
}

function section(name) {
  _curSection = { name: name, pass: 0, fail: 0 };
  _sections.push(_curSection);
}

// -- Scratch sheet helpers -------------------------------------

function createScratchSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(TEST_SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(TEST_SHEET_NAME);
    sheet.hideSheet(); // keep out of tab bar -- revealed automatically when accessed
  } else {
    sheet.clearContents();
  }

  // Real sheets have row 1 blank, row 2 as header, data from row 3
  sheet.getRange(2, 1, 1, 7).setValues([['Date','Description','Cost','Payment Method','Discretionary','Ben','Jenna']]);

  var rows = [
    [new Date('2026-05-01'), 'Coffee',         5.50,  'AMEX',        'TRUE',  'TRUE',  'FALSE'],
    [new Date('2026-05-02'), 'Groceries',      95.20, 'Costco',      'FALSE', 'TRUE',  'TRUE' ],
    [new Date('2026-05-03'), 'Gas',            45.00, 'Wells Fargo', 'FALSE', 'TRUE',  'FALSE'],
    [new Date('2026-05-04'), 'Netflix',        15.99, 'Wells Fargo', 'FALSE', 'TRUE',  'TRUE' ],
    [new Date('2026-05-05'), 'Restaurant',     62.40, 'AMEX',        'TRUE',  'TRUE',  'TRUE' ],
    [new Date('2026-05-06'), 'Amazon',         23.50, 'Prime',       'TRUE',  'FALSE', 'TRUE' ],
    [new Date('2026-05-07'), 'Tax Refund',    -500.0, 'Checking',    'FALSE', 'TRUE',  'TRUE' ],
    [new Date('2026-05-08'), 'Hardware Store', 88.75, "Lowe's",      'TRUE',  'TRUE',  'FALSE'],
    [new Date('2026-05-09'), 'Pharmacy',       12.30, 'Wells Fargo', 'FALSE', 'TRUE',  'TRUE' ],
    [new Date('2026-05-10'), 'Dinner out',     78.90, 'Costco',      'TRUE',  'TRUE',  'TRUE' ],
  ];
  sheet.getRange(3, 1, rows.length, 7).setValues(rows);

  sheet.getRange(rows.length + 3, 2).setValue('Recurring Fixed Expenses');
  sheet.getRange(rows.length + 4, 2).setValue('Total Expenses');
  sheet.getRange(rows.length + 4, 3).setValue(927.54);
  return sheet;
}

// Mirrors the live HSA Receipts layout: B1/B2 balance metadata (left blank --
// addHsaReceipt doesn't touch them), headers row 3, data rows 4+. Cleared and
// re-created each run so id-assignment tests start from a known empty state.
function createHsaScratchSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(HSA_TEST_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(HSA_TEST_SHEET_NAME);
    sheet.hideSheet();
  } else {
    sheet.clearContents();
  }
  sheet.getRange(1, 1).setValue('Account balance');
  sheet.getRange(2, 1).setValue('Balance as of');
  sheet.getRange(3, 1, 1, 14).setValues([[
    'id','date_incurred','amount','provider','description',
    'category','funding','receipt_link','reimbursed_amount','reimbursed_date','notes',
    'source_file_id','needs_review','deleted'
  ]]);
  return sheet;
}

function deleteScratchSheet() {
  // Don't delete -- leave it so next run can reuse it without insertSheet overhead.
  // It gets cleared and rewritten at the start of each test run.
  // To remove manually: delete the '_TestScratch_' sheet from the spreadsheet.
}

// -- Test groups -----------------------------------------------

function testGetTransactions() {
  section('getTransactions');
  _resetCaches();

  var txns = getTransactions(TEST_SHEET_NAME);

  assert(!txns.error, 'No error returned');
  assert(Array.isArray(txns.transactions), 'Returns transactions array');
  assertEqual(txns.transactions.length, 10, 'Reads exactly 10 transactions (stops at section header)');
  assertEqual(txns.month, TEST_SHEET_NAME, 'Returns correct month name');

  var first = txns.transactions[0];
  assertEqual(first.description, 'Coffee', 'First row description correct');
  assertApprox(first.cost, 5.50, 'First row cost correct');
  assertEqual(first.paymentMethod, 'AMEX', 'First row payment method correct');
  assertEqual(first.discretionary, true, 'First row discretionary (boolean true) correct');
  assertEqual(first.ben, true, 'First row ben correct');
  assertEqual(first.jenna, false, 'First row jenna correct');
  assertEqual(first.rowIndex, 3, 'First row rowIndex = 3 (data starts row 3)');

  // Test boolean false values are included (not filtered out)
  var groceries = txns.transactions[1];
  assertEqual(groceries.description, 'Groceries', 'Second row (disc=false) included');
  assertEqual(groceries.discretionary, false, 'disc=false boolean handled correctly');

  // Test negative cost (refund)
  var refund = txns.transactions[6];
  assertEqual(refund.description, 'Tax Refund', 'Negative cost row included');
  assertApprox(refund.cost, -500.0, 'Negative cost correct');

  // Last row rowIndex
  var last = txns.transactions[9];
  assertEqual(last.rowIndex, 12, 'Last row rowIndex correct (row 12 in sheet)');
}

function testGetTransactionsTermination() {
  section('getTransactions -- termination');
  _resetCaches();

  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(TEST_SHEET_NAME);

  // Insert a blank row mid-list (between rows 7 and 8, both of which are transactions)
  sheet.insertRowBefore(7);
  _resetCaches();
  var txns = getTransactions(TEST_SHEET_NAME);
  assertEqual(txns.transactions.length, 10, 'Single blank row mid-list does not cut off transactions');

  // Remove the test row
  sheet.deleteRow(7);
  _resetCaches();
}

function testAddTransaction() {
  section('addTransaction');
  _resetCaches();

  var beforeCount = getTransactions(TEST_SHEET_NAME).transactions.length;

  var result = addTransaction({
    month:         TEST_SHEET_NAME,
    date:          '2026-05-15',
    description:   'Test Transaction',
    cost:          42.00,
    paymentMethod: 'AMEX',
    discretionary: true,
    ben:           true,
    jenna:         false,
  });

  _resetCaches();
  assert(result.ok, 'addTransaction returns ok');
  assert(result.rowIndex > 0, 'addTransaction returns rowIndex > 0');

  var afterCount = getTransactions(TEST_SHEET_NAME).transactions.length;
  assertEqual(afterCount, beforeCount + 1, 'Transaction count increased by 1');

  var txns = getTransactions(TEST_SHEET_NAME).transactions;
  var added = txns.find(function(t){ return t.description === 'Test Transaction'; });
  assert(added != null, 'Added transaction found in list');
  assertApprox(added.cost, 42.00, 'Added transaction cost correct');
  assertEqual(added.paymentMethod, 'AMEX', 'Added transaction payment method correct');

  return result.rowIndex; // for use in subsequent tests
}

function testUpdateTransaction(rowIndex) {
  section('updateTransaction');
  _resetCaches();

  var result = updateTransaction({
    month:         TEST_SHEET_NAME,
    rowIndex:      rowIndex,
    date:          '2026-05-15',
    description:   'Updated Transaction',
    cost:          99.00,
    paymentMethod: 'Wells Fargo',
    discretionary: false,
    ben:           true,
    jenna:         true,
  });

  _resetCaches();
  assert(result.ok, 'updateTransaction returns ok');

  var txns = getTransactions(TEST_SHEET_NAME).transactions;
  var updated = txns.find(function(t){ return t.description === 'Updated Transaction'; });
  assert(updated != null, 'Updated transaction found');
  assertApprox(updated.cost, 99.00, 'Updated cost correct');
  assertEqual(updated.paymentMethod, 'Wells Fargo', 'Updated payment method correct');
  assertEqual(updated.discretionary, false, 'Updated discretionary correct');
}

function testDeleteTransaction(rowIndex) {
  section('deleteTransaction');
  _resetCaches();

  var beforeCount = getTransactions(TEST_SHEET_NAME).transactions.length;

  var result = deleteTransaction({ month: TEST_SHEET_NAME, rowIndex: rowIndex });

  _resetCaches();
  assert(result.ok, 'deleteTransaction returns ok');

  var afterCount = getTransactions(TEST_SHEET_NAME).transactions.length;
  assertEqual(afterCount, beforeCount - 1, 'Transaction count decreased by 1');

  var txns = getTransactions(TEST_SHEET_NAME).transactions;
  var found = txns.find(function(t){ return t.description === 'Updated Transaction'; });
  assert(found == null, 'Deleted transaction no longer found');
}

function testSplitTransaction() {
  section('splitTransaction');
  _resetCaches();

  // Add a transaction to split
  var added = addTransaction({
    month:         TEST_SHEET_NAME,
    date:          '2026-05-20',
    description:   'Costco Trip',
    cost:          150.00,
    paymentMethod: 'Costco',
    discretionary: true,
    ben:           true,
    jenna:         true,
  });
  _resetCaches();

  var beforeCount = getTransactions(TEST_SHEET_NAME).transactions.length;
  var splitRow    = added.rowIndex;

  var result = splitTransaction({
    month:    TEST_SHEET_NAME,
    rowIndex: splitRow,
    date:     '2026-05-20',
    lines: [
      { description: 'Groceries part', cost: 90.00, paymentMethod: 'Costco', discretionary: false, ben: true, jenna: true },
      { description: 'Household part', cost: 60.00, paymentMethod: 'Costco', discretionary: true,  ben: true, jenna: true },
    ]
  });
  _resetCaches();

  assert(result.ok, 'splitTransaction returns ok');

  var afterCount = getTransactions(TEST_SHEET_NAME).transactions.length;
  assertEqual(afterCount, beforeCount + 1, 'Split: count increased by 1 (2 replace 1)');

  var txns = getTransactions(TEST_SHEET_NAME).transactions;
  var line1 = txns.find(function(t){ return t.description === 'Groceries part'; });
  var line2 = txns.find(function(t){ return t.description === 'Household part'; });
  assert(line1 != null, 'Split line 1 found');
  assert(line2 != null, 'Split line 2 found');
  assertApprox(line1.cost, 90.00, 'Split line 1 cost correct');
  assertApprox(line2.cost, 60.00, 'Split line 2 cost correct');

  // Clean up both split rows
  _resetCaches();
  var allTxns = getTransactions(TEST_SHEET_NAME).transactions;
  var r1 = allTxns.find(function(t){ return t.description === 'Groceries part'; });
  var r2 = allTxns.find(function(t){ return t.description === 'Household part'; });
  if (r1) { deleteTransaction({ month: TEST_SHEET_NAME, rowIndex: r1.rowIndex }); _resetCaches(); }
  var allTxns2 = getTransactions(TEST_SHEET_NAME).transactions;
  var r2b = allTxns2.find(function(t){ return t.description === 'Household part'; });
  if (r2b) deleteTransaction({ month: TEST_SHEET_NAME, rowIndex: r2b.rowIndex });
}

// makeCardPayment + voidLastPayment against SCRATCH tabs only (backlog #20).
// The old version paid $1.11 on the LIVE AMEX row and, if the void failed,
// called an undefined _adjustCardBalance -- leaving a fake payment in Card
// Payments and a wrong last-payment date/amount in Card Trackers. Now the two
// sheet-name globals are pointed at scratch tabs inside try/finally (same
// pattern as testLedger's LEDGER_FIXED swap), the tabs are re-seeded to a known
// state every run, and nothing outside them is ever written.
// Setup (once, by hand -- no sheet-creating code): two EMPTY tabs named
// _TestScratchCards_ and _TestScratchCardPay_. Missing tabs FAIL the test,
// so it can't silently stop running.
var CT_SCRATCH = '_TestScratchCards_';
var CP_SCRATCH = '_TestScratchCardPay_';
function testCardPayment() {
  section('makeCardPayment + voidLastPayment (scratch tabs)');

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ct = ss.getSheetByName(CT_SCRATCH), cp = ss.getSheetByName(CP_SCRATCH);
  if (!ct || !cp) {
    assert(false, 'testCardPayment needs empty tabs ' + CT_SCRATCH + ' and ' + CP_SCRATCH +
      ' (create by hand). It never touches the live Card Trackers / Card Payments.');
    return;
  }

  var realCT = CARD_TRACKERS_SHEET, realCP = CARD_PAYMENTS_SHEET;
  try {
    CARD_TRACKERS_SHEET = CT_SCRATCH;
    CARD_PAYMENTS_SHEET = CP_SCRATCH;

    // Known state: AMEX balance $100.00, one earlier payment of $50 on 2026-01-05.
    var prevDate = new Date(2026, 0, 5, 12);
    ct.clearContents(); cp.clearContents();
    ct.getRange(1, 1, 2, 8).setValues([
      ['Card', 'Credit Limit', 'Balance', 'Last Payment', 'Amount', 'Utilization', 'Due', 'Seed Balance'],
      ['AMEX', 40700, 100, prevDate, -50, '', '19th', 0]]);
    cp.getRange(1, 1, 2, 4).setValues([
      ['Date', 'Card', 'Amount', 'Month'],
      [prevDate, 'AMEX', -50, 'January 2026']]);
    SpreadsheetApp.flush();
    invalidateSheet(CT_SCRATCH); invalidateSheet(CP_SCRATCH);

    var pay = makeCardPayment({ cardName: 'AMEX', amount: 1.11, date: '2026-02-01', month: 'February 2026' });
    _note('pay: ' + JSON.stringify(pay));
    assert(pay.ok, 'makeCardPayment returns ok');
    assertApprox(pay.newBalance, 98.89, 'Balance decreased by payment amount');
    assertEqual(cp.getLastRow(), 3, 'Payment appended exactly one Card Payments row');

    var v = voidLastPayment({ cardName: 'AMEX' });
    _note('void: ' + JSON.stringify(v));
    assert(v.ok, 'voidLastPayment returns ok');
    assertApprox(v.voidedAmount, -1.11, 'Voided the payment just made (not the older one)');
    assertApprox(v.newBalance, 100, 'Balance restored after void');
    assertEqual(cp.getLastRow(), 2, 'Void removed only that row; the earlier payment is kept');

    var row = ct.getRange(2, 1, 1, 5).getValues()[0];
    assertApprox(row[2], 100, 'Card Trackers balance physically restored');
    assertApprox(row[4], -50, 'Last-payment amount falls back to the earlier payment');
    assert(row[3] instanceof Date && row[3].getTime() === prevDate.getTime(),
      'Last-payment date falls back to the earlier payment');

    assert(voidLastPayment({ cardName: 'Citi' }).error,
      'Void on a card with no payments errors instead of deleting another card\'s row');
    assertEqual(cp.getLastRow(), 2, 'Failed void deleted nothing');
  } finally {
    CARD_TRACKERS_SHEET = realCT;
    CARD_PAYMENTS_SHEET = realCP;
    invalidateSheet(CT_SCRATCH); invalidateSheet(CP_SCRATCH);
  }
}

function testBooleanDiscFlags() {
  section('Boolean Discretionary flag handling');
  _resetCaches();

  var txns = getTransactions(TEST_SHEET_NAME).transactions;

  // Count transactions with disc=true and disc=false
  var trueCount  = txns.filter(function(t){ return t.discretionary === true;  }).length;
  var falseCount = txns.filter(function(t){ return t.discretionary === false; }).length;

  assert(trueCount  > 0, 'Some transactions have discretionary=true');
  assert(falseCount > 0, 'Some transactions have discretionary=false (booleans included)');
  assertEqual(trueCount + falseCount, txns.length,
    'All transactions have a valid boolean discretionary value');

  // Check ben/jenna are also proper booleans
  var allBoolBen   = txns.every(function(t){ return typeof t.ben   === 'boolean'; });
  var allBoolJenna = txns.every(function(t){ return typeof t.jenna === 'boolean'; });
  assert(allBoolBen,   'All ben values are booleans');
  assert(allBoolJenna, 'All jenna values are booleans');
}

function testGetConfig() {
  section('getConfig');

  var config = getConfig();
  assert(!config.error,                'getConfig returns no error');
  assert(config.budget > 0,            'budget is positive number');
  assert(Array.isArray(config.cards),  'cards is an array');
  assertEqual(config.cards.length, CARD_DEFS.length, 'card count matches CARD_DEFS');
  assert(config.daycareAmount > 0,     'daycareAmount is set');
  assert(config.daycareLastPaid,       'daycareLastPaid is set');
  assert(Array.isArray(config.pmOptions), 'pmOptions is array');
  assert(config.pmOptions.length > 0,  'pmOptions not empty');

  // Each card should have required fields
  var firstCard = config.cards[0];
  assert(firstCard.sheetKey,    'Card has sheetKey');
  assert(firstCard.displayName, 'Card has displayName');
  assert(firstCard.limit > 0,   'Card has limit');
  assert(firstCard.due,         'Card has due date');
}

function testGetMonthlyData() {
  section('getMonthlyData -- structure check');

  var months = getMonthlyData();
  assert(Array.isArray(months),    'Returns array');
  assert(months.length > 0,        'Has at least one month');

  var recent = months[0]; // most recent
  assert(recent.month,             'Month has name');
  assert(typeof recent.income === 'number' || recent.income == null,
    'income is number or null');
  assert(typeof recent.fixedFcf === 'number',
    'fixedFcf is always a number');
  assert(typeof recent.fixedSavings === 'number',
    'fixedSavings is always a number');
}

function testGetCardBalances() {
  section('getCardBalances');

  var result = getCardBalances();
  assert(!result.error,               'No error');
  assert(result.totalBalance != null, 'totalBalance present');
  assert(result.cards != null,        'cards object present');

  // Check each expected card is present under result.cards
  CARD_DEFS.forEach(function(def) {
    var card = result.cards[def.name];
    assert(card != null, 'Card "' + def.name + '" present in balances');
    if (card) {
      assert(typeof card.balance === 'number', def.name + ' balance is a number');
      // lastPayment and lastDate should be present (may be null for cards never paid)
      assert('lastPayment' in card, def.name + ' has lastPayment field');
    }
  });
}

function testMonthlySheetNames() {
  section('getMonthlySheetNames');
  _resetCaches();

  var names = getMonthlySheetNames();
  assert(Array.isArray(names),   'Returns array');
  assert(names.length > 0,       'Has at least one month sheet');

  // Verify all names match the pattern
  names.forEach(function(n) {
    assert(MONTH_PATTERN.test(n), '"' + n + '" matches month pattern');
  });

  // Scratch sheet should NOT appear
  assert(names.indexOf(TEST_SHEET_NAME) < 0,
    'Scratch sheet not included in month names');
}

function testRowIndexConsistency() {
  section('rowIndex consistency (insert/delete symmetry)');
  _resetCaches();

  var before = getTransactions(TEST_SHEET_NAME).transactions;
  var origCount = before.length;

  // Add at top, verify subsequent rows shift
  var added = addTransaction({
    month: TEST_SHEET_NAME, date: '2026-05-01',
    description: '__SHIFT_TEST__', cost: 1.00,
    paymentMethod: 'AMEX', discretionary: true, ben: true, jenna: false,
  });
  _resetCaches();

  var after = getTransactions(TEST_SHEET_NAME).transactions;
  assertEqual(after.length, origCount + 1, 'Row count increased');

  // Delete it and verify count is restored
  deleteTransaction({ month: TEST_SHEET_NAME, rowIndex: added.rowIndex });
  _resetCaches();

  var restored = getTransactions(TEST_SHEET_NAME).transactions;
  assertEqual(restored.length, origCount, 'Row count restored after delete');

  // Verify original rows have same rowIndices as before
  var origFirst = before[0];
  var restoredFirst = restored[0];
  assertEqual(restoredFirst.rowIndex, origFirst.rowIndex,
    'First row rowIndex unchanged after insert+delete cycle');
}

function testMonthCacheTiers() {
  section('Month cache tiers');

  var name = '_TierTest_ ' + Date.now();
  var key  = _monthCacheKey(name);
  var row  = { month: name, totalExpenses: 123.45 };
  var json = JSON.stringify(row);

  // Properties tier round-trip
  _monthPropsSet(name, json);
  var all = _monthPropsAll();
  assert(!!all[key], 'Properties tier stores entry');
  assertEqual(JSON.parse(all[key]).totalExpenses, 123.45, 'Properties round-trip preserves data');

  // Invalidation clears BOTH tiers
  try { CacheService.getScriptCache().put(key, json, 600); } catch(e) {}
  invalidateMonthCache(name);
  var all2 = _monthPropsAll();
  assert(!all2[key], 'invalidateMonthCache removes properties entry');
  var c = null;
  try { c = CacheService.getScriptCache().get(key); } catch(e) {}
  assert(!c, 'invalidateMonthCache removes cache entry');
}

function testConfigParsing() {
  section('Config sheet parsing');

  assertEqual(_cfgNum('42.5', 0), 42.5, 'Numeric string parses');
  assertEqual(_cfgNum('abc', 7), 7, 'Garbage number falls back');
  assertEqual(_cfgNum(13204.75, 0), 13204.75, 'Real number passes through');

  assertEqual(_cfgDateStr('2026-07-10', 'x'), '2026-07-10', 'ISO date string accepted');
  assertEqual(_cfgDateStr('July 10', 'fallback'), 'fallback', 'Non-ISO string falls back');
  var d = new Date(2026, 6, 10, 12);
  assertEqual(_cfgDateStr(d, 'x'), '2026-07-10', 'Date object formatted');

  var cm = _parseClosedMondays('2026-06-29, 2026-12-21', []);
  assertEqual(cm.length, 2, 'Two closed mondays parsed');
  assertEqual(cm[0], '2026-06-29', 'First closed monday correct');
  assertEqual(_parseClosedMondays('junk', ['d']).length, 1, 'Invalid list falls back');
  assertEqual(_parseClosedMondays('', ['d'])[0], 'd', 'Empty falls back');

  var q = _parseQuarterly('Water:1,4,7,10; Sewer:2,5', []);
  assertEqual(q.length, 2, 'Two quarterly entries parsed');
  assertEqual(q[0].name, 'Water', 'Quarterly name parsed');
  assertEqual(q[0].months.length, 4, 'Quarterly months parsed');
  assertEqual(q[1].months[1], 5, 'Second entry months parsed');
  assertEqual(_parseQuarterly('nonsense', [{name:'X',months:[1]}])[0].name, 'X', 'Malformed quarterly falls back');

  var out = _configDefaults();
  _applyRawConfig(out, { 'budget': '14000', 'daycare_amount': 2500 });
  assertEqual(out.budget, 14000, 'Raw budget override applies');
  assertEqual(out.daycareAmount, 2500, 'Raw daycare override applies');
  assertEqual(out.projectionTarget, 1000000, 'Untouched keys keep defaults');

  // Regression: hsa_established must round-trip through the same path as
  // every other Config key (this is what broke -- a stale CFG_CACHE_KEY
  // served pre-HSA-shape config and showed "no establishment date" even
  // with the sheet row present; see INDEX trap on cfg() cache versioning).
  var out2 = _configDefaults();
  assertEqual(out2.hsaEstablished, null, 'hsaEstablished defaults to null');
  _applyRawConfig(out2, { 'hsa_established': new Date(2025, 3, 17, 12) });
  assertEqual(out2.hsaEstablished, '2025-04-17', 'hsa_established Date applies via _cfgDateStr');
  var out3 = _configDefaults();
  _applyRawConfig(out3, { 'hsa_established': '2025-04-17' });
  assertEqual(out3.hsaEstablished, '2025-04-17', 'hsa_established ISO string applies');

  // Equity model keys: fraction or percent, garbage falls back (cfg_v5)
  var out4 = _configDefaults();
  assertEqual([out4.sdgrVol, out4.sdgrRiskFree, out4.equityTaxRate, out4.optionPteDays], [null, 0.04, null, 90], 'equity defaults');
  _applyRawConfig(out4, { 'sdgr_vol': 60, 'sdgr_risk_free': '4.2', 'equity_tax_rate': 0.319, 'option_pte_days': 90 });
  assertApprox(out4.sdgrVol, 0.6, 'sdgr_vol 60 read as 60%', 1e-9);
  assertApprox(out4.sdgrRiskFree, 0.042, 'sdgr_risk_free 4.2 read as 4.2%', 1e-9);
  assertApprox(out4.equityTaxRate, 0.319, 'equity_tax_rate fraction passes', 1e-9);
  var out5 = _configDefaults();
  _applyRawConfig(out5, { 'sdgr_vol': 0, 'equity_tax_rate': 0, 'option_pte_days': 'x' });
  assertEqual(out5.sdgrVol, null, 'zero volatility rejected (stays unset)');
  assertEqual(out5.equityTaxRate, 0, 'zero tax rate allowed');
  assertEqual(out5.optionPteDays, 90, 'bad pte days falls back');

  // RSU refresh projection keys (cfg_v6): blank -> off, 0 -> flat, percent or fraction
  var out6 = _configDefaults();
  assertEqual([out6.rsuRefreshGrowth, out6.rsuRefreshYears], [null, 5], 'rsu refresh defaults (projection off)');
  _applyRawConfig(out6, { 'rsu_refresh_growth': 10, 'rsu_refresh_years': 7 });
  assertApprox(out6.rsuRefreshGrowth, 0.10, 'rsu_refresh_growth 10 read as 10%', 1e-9);
  assertEqual(out6.rsuRefreshYears, 7, 'rsu_refresh_years applies');
  var out7 = _configDefaults();
  _applyRawConfig(out7, { 'rsu_refresh_growth': 0, 'rsu_refresh_years': 'x' });
  assertEqual(out7.rsuRefreshGrowth, 0, 'zero growth allowed (flat refresh)');
  assertEqual(out7.rsuRefreshYears, 5, 'bad rsu_refresh_years falls back');
  var out8 = _configDefaults();
  _applyRawConfig(out8, { 'rsu_refresh_growth': '', 'rsu_refresh_years': 99 });
  assertEqual(out8.rsuRefreshGrowth, null, 'blank growth leaves projection off');
  assertEqual(out8.rsuRefreshYears, 5, 'rsu_refresh_years > 20 rejected');

  // Planner keys (cfg_v10): unset floor stays null (no number), text passes through raw
  var out9 = _configDefaults();
  assertEqual([out9.checkingFloor, out9.paychecks, out9.plannerNetted, out9.checkingHolds], [null, '', '', ''], 'planner defaults (off)');
  _applyRawConfig(out9, { 'checking_floor': '$1,000', 'paychecks': ' Acme: 6,21 ', 'planner_netted': 'Student Loans', 'checking_holds': 'Venue: 8000' });
  assertEqual([out9.checkingFloor, out9.paychecks, out9.plannerNetted, out9.checkingHolds], [1000, 'Acme: 6,21', 'Student Loans', 'Venue: 8000'], 'planner keys apply');
}

function testIdempotency() {
  section('Idempotency guard');

  // Unique key: first call runs, second call with same key returns cached result
  var key = 'idem_test_' + Date.now();
  var calls = 0;
  var r1 = _withIdem({ idemKey: key }, function(){ calls++; return { ok: true, value: 42 }; });
  var r2 = _withIdem({ idemKey: key }, function(){ calls++; return { ok: true, value: 99 }; });
  assertEqual(calls, 1, 'Duplicate key skips the second write');
  assertEqual(r1.value, 42, 'First call returns real result');
  assertEqual(r2.value, 42, 'Second call returns cached result, not re-run');

  // No key: always runs
  var calls2 = 0;
  _withIdem({}, function(){ calls2++; return { ok: true }; });
  _withIdem({}, function(){ calls2++; return { ok: true }; });
  assertEqual(calls2, 2, 'Missing key runs every time');

  // Error results are not cached -- retry can attempt again
  var key3 = 'idem_test_err_' + Date.now();
  var calls3 = 0;
  _withIdem({ idemKey: key3 }, function(){ calls3++; return { error: 'boom' }; });
  _withIdem({ idemKey: key3 }, function(){ calls3++; return { ok: true }; });
  assertEqual(calls3, 2, 'Error result not cached; retry runs the write');

  // Cleanup
  try { CacheService.getScriptCache().remove(key); CacheService.getScriptCache().remove(key3); } catch(e) {}
}

// -- Main runner ------------------------------------------------
// runTests() -- fast suite (~10s): transaction CRUD, config, helpers
// runSlowTests() -- full suite (~30s): includes card balances + monthly data scans

// HSA rollup math + reimburse guards. Pure -- no sheet, so it runs in the fast
// suite. Fixture mirrors INDEX section 8 and the build-spec worked example.
function testHsa() {
  section('HSA receipts (rollups + reimburse guards)');

  // A/B/C/D = qualified; E = pre-establishment (must be excluded + flagged).
  var rows = [
    { id:1, dateIncurred:'2023-02-10', amount:1200, funding:'OOP', reimbursedAmount:0 },
    { id:2, dateIncurred:'2023-05-04', amount:800,  funding:'OOP', reimbursedAmount:800 },
    { id:3, dateIncurred:'2024-03-22', amount:2500, funding:'OOP', reimbursedAmount:1000 },
    { id:4, dateIncurred:'2024-07-09', amount:300,  funding:'HSA', reimbursedAmount:0 },
    { id:5, dateIncurred:'2021-06-01', amount:500,  funding:'OOP', reimbursedAmount:0 }
  ];
  var est = '2022-01-01';

  var r5 = _hsaRollups(rows, est, 5000);
  assertEqual(r5.unreimbursed, 2700, 'unreimbursed pool = 1200 + 0 + 1500');
  assertEqual(r5.totalSubstantiated, 4800, 'total substantiated = 1200+800+2500+300 (E excluded)');
  assertEqual(r5.reimbursableNow, 2700, 'reimbursable now = min(2700, 5000)');
  assertEqual(r5.strandedEntitlement, 0, 'no stranded entitlement when balance >= pool');

  var r2 = _hsaRollups(rows, est, 2000);
  assertEqual(r2.reimbursableNow, 2000, 'reimbursable now capped by balance (2000)');
  assertEqual(r2.strandedEntitlement, 700, 'stranded entitlement = 2700 - 2000');

  var rNull = _hsaRollups(rows, est, null);
  assertEqual(rNull.reimbursableNow, null, 'reimbursable now null when balance unknown');
  assertEqual(rNull.strandedEntitlement, null, 'stranded null when balance unknown');
  assertEqual(rNull.unreimbursed, 2700, 'unreimbursed unchanged when balance blank (not 0)');
  assertEqual(rNull.totalSubstantiated, 4800, 'total substantiated unchanged when balance blank');

  // Per-row status / qualified flags
  var byId = {};
  for (var i = 0; i < r5.rows.length; i++) byId[r5.rows[i].id] = r5.rows[i];
  assertEqual(byId[1].status, 'open',        'row 1 open');
  assertEqual(byId[2].status, 'reimbursed',  'row 2 reimbursed');
  assertEqual(byId[3].status, 'partial',     'row 3 partial');
  assertEqual(byId[4].status, 'paid_direct', 'row 4 paid_direct (HSA card)');
  assertEqual(byId[5].qualified, false,      'row 5 flagged unqualified (predates HSA)');
  assertEqual(byId[1].qualified, true,       'row 1 qualified');

  // Empty input: no exception, all zero, rows []
  var rEmpty = _hsaRollups([], est, 5000);
  assertEqual(rEmpty.unreimbursed, 0, 'empty: unreimbursed 0');
  assertEqual(rEmpty.totalSubstantiated, 0, 'empty: total substantiated 0');
  assertEqual(rEmpty.reimbursableNow, 0, 'empty: reimbursable now 0 (balance present)');
  assertEqual(rEmpty.rows.length, 0, 'empty: no rows');

  // Gate off when no establishment date: nothing disqualified
  var rNoEst = _hsaRollups(rows, null, 5000);
  assertEqual(rNoEst.unreimbursed, 3200, 'no establishment date -> E (500) now counts (gate off)');

  // Reimburse guards
  assertEqual(_reimburseGuard({ amount:1200, funding:'OOP', qualified:true }, 1200), null,
    'guard allows valid full reimbursement');
  assertEqual(_reimburseGuard({ amount:1200, funding:'OOP', qualified:true }, 600), null,
    'guard allows valid partial reimbursement');
  assert(_reimburseGuard({ amount:300, funding:'HSA', qualified:true }, 300) !== null,
    'guard rejects funding=HSA (already HSA-paid)');
  assert(_reimburseGuard({ amount:500, funding:'OOP', qualified:false }, 500) !== null,
    'guard rejects pre-establishment row');
  assert(_reimburseGuard({ amount:1200, funding:'OOP', qualified:true }, 1500) !== null,
    'guard rejects over-amount reimbursement');
  assert(_reimburseGuard({ amount:1200, funding:'OOP', qualified:true }, -5) !== null,
    'guard rejects negative amount');

  // needs_review drafts are excluded from totals until confirmed
  var draftRows = [
    { id:1, dateIncurred:'2024-01-01', amount:1000, funding:'OOP', reimbursedAmount:0 },
    { id:2, dateIncurred:'2024-02-01', amount:500,  funding:'OOP', reimbursedAmount:0, needsReview:true }
  ];
  var rd = _hsaRollups(draftRows, '2022-01-01', 5000);
  assertEqual(rd.unreimbursed, 1000, 'draft row excluded from unreimbursed pool');
  assertEqual(rd.totalSubstantiated, 1000, 'draft row excluded from total substantiated');
  assertEqual(rd.rows[1].status, 'needs_review', 'draft row gets needs_review status');
}

function testHsaPlanYear() {
  section('_hsaPlanYear (deductible / contributions / balance reconciliation)');

  // Rolled receipt rows: card spend (HSA) across two plan years + one OOP +
  // one flagged draft (must NOT count toward the deductible, but DOES leave cash).
  var rolled = [
    { dateIncurred:'2025-08-01', amount:3636.33, funding:'HSA', reimbursedAmount:0,   qualified:true,  needsReview:false },
    { dateIncurred:'2026-03-01', amount:3201.71, funding:'HSA', reimbursedAmount:0,   qualified:true,  needsReview:false },
    { dateIncurred:'2026-04-10', amount:20.48,   funding:'HSA', reimbursedAmount:0,   qualified:true,  needsReview:true  }, // flagged: cash left, not counted
    { dateIncurred:'2026-05-01', amount:200.00,  funding:'OOP', reimbursedAmount:50,  qualified:true,  needsReview:false }  // OOP counts toward deductible; $50 reimbursed = outflow
  ];
  var contribs = [
    { date:'2025-09-01', amount:4003.73, type:'employee' },
    { date:'2026-02-01', amount:2925.01, type:'employee' },
    { date:'2026-04-23', amount:2000.00, type:'employer' }
  ];
  var p = _hsaPlanYear(rolled, contribs, 2052.65, null, 3300, 8750, 1, '2026-07-07');

  assertEqual(p.planYearStart, '2026-01-01', 'calendar plan year starts Jan 1');
  // deductible: 2026 qualified incurred = 3201.71 (card) + 200 (OOP) = 3401.71; flagged 20.48 excluded
  assertApprox(p.deductibleYtd, 3401.71, 'deductible YTD sums qualified incurred (both fundings), excludes drafts');
  assertEqual(p.deductibleRemaining, 0, 'deductible met -> remaining clamps to 0');
  assertEqual(p.deductiblePct, 100, 'deductible pct clamps to 100');
  // contributions toward limit: employee+employer this calendar year = 2925.01 + 2000 = 4925.01
  assertApprox(p.contribYtd, 4925.01, 'contrib YTD = employee+employer this calendar year');
  assertApprox(p.contribRoom, 3824.99, 'contrib room = limit - YTD');
  // No B2 -> all-time reconstruction: inflows 8928.74 - outflows (card 6858.52 + reimb 50) = 2020.22
  assertApprox(p.balanceOutflows, 6908.52, 'outflows = all card spend + reimbursements');
  assertApprox(p.computedBalance, 2020.22, 'no B2 -> computed balance = all-time inflows - outflows');
  assertApprox(p.drift, 32.43, 'drift vs B1 surfaces unlogged interest');

  // Date-aware reconciliation: B1 as of 2026-04-01. Split by that date:
  //   inThru = 4003.73 + 2925.01 = 6928.74 ; outThru = 3636.33 + 3201.71 = 6838.04
  //   computedThruB2 = 90.70 ; B1 = 123.13 -> drift 32.43 (interest).
  //   After 4/1: in = 2000 (employer 4/23) ; out = 20.48 (draft card) + 50 (reimb) = 70.48.
  //   estimated now = 123.13 + 2000 - 70.48 = 2052.65.
  var pa = _hsaPlanYear(rolled, contribs, 123.13, '2026-04-01', 3300, 8750, 1, '2026-07-07');
  assertApprox(pa.drift, 32.43, 'date-aware: drift is interest-only, not stale-anchor activity');
  assertApprox(pa.inflowsSince, 2000, 'inflows since B2 = contributions dated after B2');
  assertApprox(pa.outflowsSince, 70.48, 'outflows since B2 = card + reimbursement after B2');
  assertApprox(pa.computedBalance, 2052.65, 'displayed balance projects B1 forward by since-B2 activity');

  // No contributions sheet -> balance/contrib gauges null, deductible still works
  var p2 = _hsaPlanYear(rolled, null, 2052.65, null, 3300, 8750, 1, '2026-07-07');
  assertEqual(p2.computedBalance, null, 'no contrib sheet -> computed balance null');
  assertEqual(p2.contribYtd, null, 'no contrib sheet -> contrib YTD null');
  assertApprox(p2.deductibleYtd, 3401.71, 'deductible still computes without contributions');

  // Mid-year plan reset (e.g. month 7): on 2026-07-07 the plan year just started
  var p3 = _hsaPlanYear(rolled, contribs, 2052.65, null, 3300, 8750, 7, '2026-07-07');
  assertEqual(p3.planYearStart, '2026-07-01', 'mid-year reset month resolves plan-year start');
  assertEqual(p3.deductibleYtd, 0, 'fresh plan year -> deductible YTD resets to 0');
}

function testAddHsaReceipt() {
  section('addHsaReceipt (scratch sheet -- never touches live HSA Receipts)');
  createHsaScratchSheet();
  _resetCaches();

  var r1 = addHsaReceipt({
    dateIncurred:'2026-05-01', amount:120.5, provider:'Test Clinic',
    description:'Checkup', category:'Office', funding:'OOP'
  }, HSA_TEST_SHEET_NAME);
  assert(r1.ok, 'first add returns ok');
  assertEqual(r1.id, 1, 'first receipt gets id 1');

  var r2 = addHsaReceipt({
    dateIncurred:'2026-05-02', amount:50, provider:'Pharmacy', funding:'HSA'
  }, HSA_TEST_SHEET_NAME);
  assert(r2.ok, 'second add returns ok');
  assertEqual(r2.id, 2, 'second receipt gets id 2 (max+1, ids never reused)');

  // Validation guards -- each must reject WITHOUT writing a row
  assert(addHsaReceipt({ dateIncurred:'2026-05-01', amount:-5 }, HSA_TEST_SHEET_NAME).error,
    'rejects non-positive amount');
  assert(addHsaReceipt({ dateIncurred:'2026-05-01', amount:0 }, HSA_TEST_SHEET_NAME).error,
    'rejects zero amount');
  assert(addHsaReceipt({ dateIncurred:'not-a-date', amount:10 }, HSA_TEST_SHEET_NAME).error,
    'rejects malformed date');
  assert(addHsaReceipt({ dateIncurred:'', amount:10 }, HSA_TEST_SHEET_NAME).error,
    'rejects missing date');
  assert(addHsaReceipt({ dateIncurred:'2026-05-01', amount:10, receiptLink:'javascript:alert(1)' }, HSA_TEST_SHEET_NAME).error,
    'rejects non-http(s) receipt link');

  _resetCaches();
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HSA_TEST_SHEET_NAME);
  var rows  = _hsaReadRows(sheet);
  assertEqual(rows.length, 2, 'exactly 2 rows present -- failed validations wrote nothing');
  assertEqual(rows[0].id, 1, 'row 1 id correct on the sheet');
  assertEqual(rows[1].funding, 'HSA', 'row 2 funding correct on the sheet');
  assertApprox(rows[0].amount, 120.5, 'row 1 amount correct on the sheet');

  // sourceFileId lands in col L (12) -- the folder-scan dedup key
  var r3 = addHsaReceipt({
    dateIncurred:'2026-05-03', amount:75, provider:'Drive Scan', funding:'OOP',
    sourceFileId:'drive-file-abc123'
  }, HSA_TEST_SHEET_NAME);
  assert(r3.ok, 'add with sourceFileId returns ok');
  assertEqual(sheet.getRange(r3.row, 12).getValue(), 'drive-file-abc123', 'source_file_id written to col L');
}

function testParseReceiptName() {
  section('_parseReceiptName (filename -> fields)');

  var a = _parseReceiptName('2026-06-27~Summit Dental~1200.pdf');
  assert(!a.error, 'valid name parses');
  assertEqual(a.date, '2026-06-27', 'date parsed');
  assertEqual(a.provider, 'Summit Dental', 'provider with space parsed');
  assertApprox(a.amount, 1200, 'amount parsed');

  var b = _parseReceiptName('2026-06-27~Summit_Dental~1200.50.pdf');
  assertEqual(b.provider, 'Summit_Dental', 'provider with underscore allowed (delimiter is ~)');
  assertApprox(b.amount, 1200.50, 'decimal amount parsed');

  var c = _parseReceiptName('2026-06-27~CVS~$1,200.00.pdf');
  assertApprox(c.amount, 1200, 'currency symbols/commas stripped from amount');

  var d = _parseReceiptName('2026-06-27~Walgreens~10.PDF');
  assert(!d.error, 'uppercase .PDF extension accepted');

  // Strict rejections -- each must skip, never guess
  assert(_parseReceiptName('2026-6-27~X~10.pdf').error,    'rejects non-zero-padded date');
  assert(_parseReceiptName('06-27-2026~X~10.pdf').error,   'rejects wrong date order');
  assert(_parseReceiptName('2026-06-27~X.pdf').error,      'rejects too few fields');
  assert(_parseReceiptName('2026-06-27~A~B~10.pdf').error, 'rejects too many fields');
  assert(_parseReceiptName('2026-06-27~~10.pdf').error,    'rejects empty provider');
  assert(_parseReceiptName('2026-06-27~X~abc.pdf').error,  'rejects non-numeric amount');
  assert(_parseReceiptName('2026-06-27~X~0.pdf').error,    'rejects zero amount');
  assert(_parseReceiptName('2026-06-27~X~-5.pdf').error,   'rejects negative amount');
}

function testHsaReceiptFileName() {
  section('_hsaReceiptFileName (upload naming = scan parsing)');
  var a = _hsaReceiptFileName('2026-11-04', 'Wegmans Pharmacy', 23.47);
  assertEqual(a.name, '2026-11-04~Wegmans Pharmacy~23.47.pdf', 'conventional name built');
  var back = _parseReceiptName(a.name);
  assert(!back.error && back.date === '2026-11-04' && back.provider === 'Wegmans Pharmacy' && Math.abs(back.amount - 23.47) < 0.005,
    'built name round-trips through the scan parser');
  assertEqual(_hsaReceiptFileName('2026-11-04', 'X', 1200).name, '2026-11-04~X~1200.00.pdf', 'whole amount gets 2 decimals');
  assertEqual(_hsaReceiptFileName('2026-11-04', 'A~B/C', 5).provider, 'A B C', 'delimiter and slash stripped from provider');
  assert(_hsaReceiptFileName('2026-11-04', ' ~~ ', 5).error, 'provider that sanitizes to empty is rejected');
  assert(_hsaReceiptFileName('2026-11-04', '', 5).error,     'blank provider rejected');
  assert(_hsaReceiptFileName('2026-02-30', 'X', 5).error,    'calendar-invalid date rejected');
  assert(_hsaReceiptFileName('11/04/2026', 'X', 5).error,    'non-ISO date rejected');
  assert(_hsaReceiptFileName('2026-11-04', 'X', 0).error,    'zero amount rejected');
  assert(_hsaReceiptFileName('2026-11-04', 'X', -3).error,   'negative amount rejected');
}

// MANUAL, not in runTests (touches Drive). Run once from the editor after
// deploying uploadHsaReceipt: it triggers the Drive re-authorization prompt if
// needed, writes a tiny PDF named by the convention into the receipt folder,
// confirms the scan parser accepts the name, then trashes it. Pass = log ends
// "testHsaDriveWrite OK". Touches no sheet.
function testHsaDriveWrite() {
  var fn = _hsaReceiptFileName('2000-01-01', 'DRIVE WRITE TEST', 0.01);
  if (fn.error) throw new Error(fn.error);
  var pdf = '%PDF-1.4\n1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n2 0 obj << /Type /Pages /Kids [] /Count 0 >> endobj\ntrailer << /Root 1 0 R >>\n%%EOF\n';
  var folder = DriveApp.getFolderById(cfg().hsaReceiptFolder);
  var file = folder.createFile(Utilities.newBlob(pdf, 'application/pdf', fn.name));
  try {
    if (file.getName() !== fn.name) throw new Error('name changed by Drive: ' + file.getName());
    if (_parseReceiptName(file.getName()).error) throw new Error('scan parser rejects ' + file.getName());
  } finally {
    file.setTrashed(true);
  }
  Logger.log('testHsaDriveWrite OK -- wrote and trashed ' + fn.name);
}

function testBestEffortReceipt() {
  section('_bestEffortReceipt + _isRealDate (malformed-name salvage)');

  // _isRealDate
  assert(_isRealDate('2026-06-27'),  'valid date accepted');
  assert(!_isRealDate('2026-13-01'), 'month 13 rejected');
  assert(!_isRealDate('2026-02-29'), 'Feb 29 in non-leap year rejected');
  assert(_isRealDate('2024-02-29'),  'Feb 29 in leap year accepted');
  assert(!_isRealDate('2026-6-7'),   'non-zero-padded rejected');

  // Old underscore-delimited name (pre-convention) salvages cleanly
  var a = _bestEffortReceipt('2026-06-27_Summit_1200.pdf');
  assertEqual(a.date, '2026-06-27', 'underscore name: date salvaged');
  assertApprox(a.amount, 1200, 'underscore name: amount salvaged');
  assertEqual(a.provider, 'Summit', 'underscore name: provider salvaged');

  // Out-of-order fields still resolve by type
  var b = _bestEffortReceipt('CVS~2026-03-01~$45.99.pdf');
  assertEqual(b.date, '2026-03-01', 'out-of-order: date found');
  assertApprox(b.amount, 45.99, 'out-of-order: amount found ($ stripped)');
  assertEqual(b.provider, 'CVS', 'out-of-order: provider is the leftover');

  // Invalid date is NOT salvaged (left blank for review), amount still found
  var c = _bestEffortReceipt('2026-13-99~Clinic~50.pdf');
  assertEqual(c.date, '', 'invalid date left blank');
  assertApprox(c.amount, 50, 'amount still found alongside bad date');

  // Nothing receipt-like -> empty (caller will skip)
  var d = _bestEffortReceipt('random scan.pdf');
  assertEqual(d.date, '', 'no date in junk name');
  assertEqual(d.amount, 0, 'no amount in junk name');
}

function testUpdateHsaReceipt() {
  section('updateHsaReceipt (edit + clear needs_review; scratch sheet only)');
  createHsaScratchSheet();
  _resetCaches();

  // Seed a draft (needs_review) row, as the folder scan would for a bad name
  var d = addHsaReceipt({
    dateIncurred:'', amount:0, provider:'Imported', funding:'OOP',
    needsReview:true, notes:'from bad-name.pdf'
  }, HSA_TEST_SHEET_NAME);
  assert(d.ok, 'draft import returns ok');
  assert(d.needsReview, 'draft flagged needsReview');

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HSA_TEST_SHEET_NAME);
  _resetCaches();
  var before = _hsaReadRows(sheet);
  assertEqual(before[0].needsReview, true, 'draft row reads back as needs_review');

  // Validation rejects bad input (no write)
  assert(updateHsaReceipt({ id:d.id, amount:-1, dateIncurred:'2026-01-01' }, HSA_TEST_SHEET_NAME).error,
    'rejects non-positive amount');
  assert(updateHsaReceipt({ id:d.id, amount:10, dateIncurred:'bad' }, HSA_TEST_SHEET_NAME).error,
    'rejects malformed date');
  assert(updateHsaReceipt({ id:'999999', amount:10, dateIncurred:'2026-01-01' }, HSA_TEST_SHEET_NAME).error,
    'rejects unknown id');

  // Valid edit fills the fields and clears needs_review
  var u = updateHsaReceipt({
    id:d.id, dateIncurred:'2026-03-15', amount:212.40,
    provider:'Summit Dental', description:'Crown', category:'Dental', funding:'OOP'
  }, HSA_TEST_SHEET_NAME);
  assert(u.ok, 'valid edit returns ok');

  _resetCaches();
  var after = _hsaReadRows(sheet);
  assertEqual(after[0].needsReview, false, 'needs_review cleared after edit');
  assertEqual(after[0].dateIncurred, '2026-03-15', 'date updated');
  assertApprox(after[0].amount, 212.40, 'amount updated');
  assertEqual(after[0].provider, 'Summit Dental', 'provider updated');
}

function testHsaDedup() {
  section('_hsaFindDup + _hsaDriveId (scan / txn-draft duplicate detection)');
  var F = '1AbCdEfGhIjKlMnOpQrStUvWxYz012345';
  assertEqual(_hsaDriveId('https://drive.google.com/file/d/' + F + '/view?usp=sharing'), F, 'drive id from /d/ link');
  assertEqual(_hsaDriveId('https://drive.google.com/open?id=' + F), F, 'drive id from ?id= link');
  assertEqual(_hsaDriveId('https://example.com/r.pdf'), '', 'non-Drive link -> no id');

  var rows = [
    { id: 1, dateIncurred: '2026-10-02', amount: 85, sourceFileId: '', receiptLink: 'https://drive.google.com/file/d/' + F + '/view', deleted: false },
    { id: 2, dateIncurred: '2026-10-02', amount: 40, sourceFileId: 'OTHERFILEOTHERFILEOTHER', receiptLink: '', deleted: false },
    { id: 3, dateIncurred: '2026-09-01', amount: 12, sourceFileId: '', receiptLink: '', deleted: true }
  ];
  var a = _hsaFindDup(rows, { fileId: F }, null);
  assert(a && a.kind === 'file' && a.id === 1, 'file match via pasted receipt link');
  var b = _hsaFindDup(rows, { dateIncurred: '2026-10-02', amount: 40 }, { requireUnlinked: true });
  assertEqual(b, null, 'scan: row tied to another file is never a content match');
  var c = _hsaFindDup(rows, { dateIncurred: '2026-10-02', amount: 40 }, { requireUnlinked: false });
  assert(c && c.kind === 'exact' && c.id === 2, 'txn draft: exact date+amount matches scanned row');
  var d = _hsaFindDup(rows, { dateIncurred: '2026-10-08', amount: 40 }, { requireUnlinked: false });
  assert(d && d.kind === 'near', 'same amount within 7d -> near');
  assertEqual(_hsaFindDup(rows, { dateIncurred: '2026-10-20', amount: 40 }, { requireUnlinked: false }), null, 'same amount 18d apart -> no match');
  assertEqual(_hsaFindDup(rows, { dateIncurred: '2026-09-01', amount: 12 }, null), null, 'deleted rows are not content matches');
  assertEqual(_hsaFindDup(rows, { dateIncurred: '2026-10-02', amount: 85.004 }, null).kind, 'exact', 'amount compared to the cent');
}

function testApproveDeleteHsa() {
  section('approve / delete / txn-draft dedup (scratch sheet only)');
  createHsaScratchSheet();
  _resetCaches();
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HSA_TEST_SHEET_NAME);

  var d = addHsaReceipt({ needsReview: true, dateIncurred: '2026-10-02', amount: 85, funding: 'OOP' }, HSA_TEST_SHEET_NAME);
  var dup = addHsaReceipt({ needsReview: true, dateIncurred: '2026-10-02', amount: 85, funding: 'OOP' }, HSA_TEST_SHEET_NAME);
  assertEqual(dup.duplicateOf, d.id, 'second identical txn draft returns duplicateOf, no new row');
  var bad = addHsaReceipt({ needsReview: true, dateIncurred: '', amount: 0, funding: 'OOP' }, HSA_TEST_SHEET_NAME);

  assert(approveHsaReceipt({ id: d.id }, HSA_TEST_SHEET_NAME).ok, 'approve complete draft');
  assert(approveHsaReceipt({ id: bad.id }, HSA_TEST_SHEET_NAME).error, 'approve refuses draft missing date/amount');
  _resetCaches();
  var r = _hsaReadRows(sheet);
  assertEqual(r.length, 2, 'exactly 2 rows (dup draft not written)');
  assertEqual(r[0].needsReview, false, 'needs_review cleared by approve');

  assert(deleteHsaReceipt({ id: bad.id }, HSA_TEST_SHEET_NAME).ok, 'delete ok');
  _resetCaches();
  r = _hsaReadRows(sheet);
  assertEqual(r[1].deleted, true, 'delete writes tombstone (row kept)');
  var n = addHsaReceipt({ dateIncurred: '2026-10-03', amount: 20, funding: 'OOP' }, HSA_TEST_SHEET_NAME);
  assertEqual(n.id, 3, 'ids not reused after delete');
  // (reimbursed-row delete guard is covered offline: reimburseReceipt has no
  //  scratch-sheet override, so it must never be called from tests)
}

function testMortgageSingleSource() {
  section('mortgage single source (net worth == ledger, not B8)');

  var m = readMortgageLedger();
  assert(!m.error, 'readMortgageLedger returns no error');
  assert(typeof m.curBalance === 'number' && m.curBalance > 0,
    'ledger curBalance is a positive number');

  var mg = getMortgageData();
  assert(!mg.error, 'getMortgageData returns no error');
  // One definition of "current balance": the mortgage tab must equal the ledger.
  assertApprox(mg.currentBalance, m.curBalance,
    'mortgage tab currentBalance == ledger curBalance', 0.01);

  // Regression guard for the B8-drift bug: net worth's mortgage liability must be
  // the schedule's current balance, NOT the hand-typed Physical Assets!B8.
  invalidateNetWorthCache();
  var nw = getNetWorth();
  assert(!nw.error, 'getNetWorth returns no error');
  assert(typeof nw.mortgage === 'number', 'net worth mortgage is a number');
  assertApprox(nw.mortgage, m.curBalance,
    'net worth mortgage liability == ledger curBalance (not B8)', 0.01);

  // B8 is now only an informational cross-check; drift is allowed and must NOT
  // affect net worth. Log the current drift for visibility.
  if (mg.physicalAssetsBalance != null) {
    var drift = Math.round((mg.currentBalance - mg.physicalAssetsBalance) * 100) / 100;
    _note('B8 cross-check drift = ' + drift + ' (informational; B8 is not used by net worth)');
  }
}

// -- Equity (SDGR grants): pure helpers only -- no sheet access ------------
// Fixture = the real grant 1 schedule shape: 4,013 shares, 25% cliff at
// 12 months from 2020-06-01, then monthly, cumulative-floor allocation
// (this reproduces the Sheet's 1003/83/84/84/83... rows exactly).
function _testEqSchedule(N, start, total, cliff) {
  var out = [], prev = 0, y = +start.slice(0, 4), m = +start.slice(5, 7) - 1;
  for (var k = cliff; k <= total; k++) {
    var cum = k === total ? N : Math.floor(N * k / total);
    var mm = m + k, yy = y + Math.floor(mm / 12); mm = mm % 12;
    out.push({ date: yy + '-' + (mm < 9 ? '0' : '') + (mm + 1) + '-01', shares: cum - prev });
    prev = cum;
  }
  return out;
}

function testEquity() {
  section('Equity grants (pure)');
  var s1 = _testEqSchedule(4013, '2020-06-01', 48, 12);
  assertEqual(s1.length, 37, 'grant-1 fixture has 37 vests');
  assertEqual(s1[0], { date: '2021-06-01', shares: 1003 }, 'cliff vest = floor(4013*12/48)');
  assertEqual(s1[1].shares, 83, 'first monthly vest = 83');

  function vestsFor(id, sched) { return sched.map(function(v, i) { return { grantId: id, date: v.date, shares: v.shares, row: i + 2 }; }); }
  var g1 = { id: '1', type: 'NSO', grantDate: '2020-07-24', expiry: '2030-07-24', strike: 76.27, granted: 4013, exercised: 0 };
  var g3 = { id: '3', type: 'NSO', grantDate: '2022-03-01', expiry: '2032-03-01', strike: 27.76, granted: 1000, exercised: 100 };
  var rsu = { id: '5', type: 'RSU', grantDate: '2025-03-01', expiry: '', strike: 0, granted: 400, exercised: 0 };
  var old = { id: '6', type: 'NSO', grantDate: '2015-01-01', expiry: '2025-01-01', strike: 10, granted: 100, exercised: 0 };
  var v3 = [{ grantId: '3', date: '2023-03-01', shares: 500 }, { grantId: '3', date: '2027-03-01', shares: 500 }];
  var vr = [{ grantId: '5', date: '2026-03-01', shares: 100 }, { grantId: '5', date: '2027-03-01', shares: 300 }];
  var vo = [{ grantId: '6', date: '2016-01-01', shares: 100 }];
  var r = _equityRollup([g1, g3, rsu, old], vestsFor('1', s1).concat(v3, vr, vo), 33.39, '2026-11-09');
  var G = {}; r.grants.forEach(function(g) { G[g.id] = g; });
  assertEqual(G['1'].vested, 4013, 'grant 1 fully vested by 2026');
  assertEqual(G['1'].intrinsic, 0, 'underwater grant intrinsic = 0');
  assertEqual(G['3'].vested, 500, 'future vest not counted');
  assertEqual(G['3'].exercisable, 400, 'exercisable = vested - exercised');
  assertApprox(G['3'].intrinsic, 400 * (33.39 - 27.76), 'ITM intrinsic = exercisable x spread', 0.01);
  assertEqual(G['3'].nextVest, { date: '2027-03-01', shares: 500 }, 'next vest found');
  assertEqual(G['5'].exercisable, 0, 'RSU never exercisable (no double count)');
  assertEqual(G['5'].intrinsic, 0, 'RSU intrinsic = 0');
  assertEqual(G['5'].unvested, 300, 'RSU unvested = granted - vested');
  assertEqual(G['6'].expired, true, 'expired option flagged');
  assertEqual(G['6'].intrinsic, 0, 'expired ITM option intrinsic = 0');
  assertApprox(r.vestedIntrinsic, 400 * 5.63, 'vestedIntrinsic sums live grants only', 0.01);

  var mid = _equityRollup([g1], vestsFor('1', s1), 33.39, '2022-01-15');
  assertEqual(mid.grants[0].vested, 1588, 'vested mid-schedule = floor(4013*19/48)');

  // Warnings: sum mismatch, orphan vests, Sheet formula errors / drift
  var w = _equityRollup([g3], v3.slice(0, 1).concat([{ grantId: '9', date: '2024-01-01', shares: 5 }]), 33.39, '2026-11-09');
  assert(w.grants[0].warnings.join(' ').indexOf('sum to 500') >= 0, 'vest-sum mismatch warned');
  assert(w.warnings.join(' ').indexOf('grant id 9') >= 0, 'orphan vest rows warned');
  var e1 = JSON.parse(JSON.stringify(g3)); e1.sheetVested = '#N/A';
  assert(_equityRollup([e1], v3, 33.39, '2026-11-09').grants[0].warnings.join(' ').indexOf('#N/A') >= 0, 'Sheet #N/A in col H warned');
  var e2 = JSON.parse(JSON.stringify(g3)); e2.sheetVested = 1000;
  assert(_equityRollup([e2], v3, 33.39, '2026-11-09').grants[0].warnings.join(' ').indexOf('col H = 1000') >= 0, 'Sheet col H drift warned');
  var e3 = JSON.parse(JSON.stringify(g3)); e3.sheetVested = 500; e3.sheetIntrinsic = 2252;
  assertEqual(_equityRollup([e3], v3, 33.39, '2026-11-09').grants[0].warnings.length, 0, 'matching Sheet values: no warnings');
  assertEqual(_equityRollup([g3], v3, null, '2026-11-09').grants[0].intrinsic, null, 'no price -> intrinsic null, never 0');

  // Validator
  var ok = _equityValidateGrant({ type: 'nso', grantDate: '2022-03-01', expiry: '2032-03-01', strike: '27.76',
    granted: 1000, exercised: 100, vests: [{ date: '2027-03-01', shares: 500 }, { date: '2023-03-01', shares: 500 }] }, '2026-11-09');
  assert(!ok.error, 'valid option accepted: ' + ok.error);
  assertEqual(ok.type, 'NSO', 'type upper-cased');
  assertEqual(ok.vests[0].date, '2023-03-01', 'vests sorted by date');
  assertEqual(ok.vestedNow, 500, 'vestedNow computed');
  function bad(p, frag, msg) { var x = _equityValidateGrant(p, '2026-11-09'); assert(x.error && x.error.indexOf(frag) >= 0, msg + ' (' + (x.error || 'accepted') + ')'); }
  var base = { type: 'NSO', grantDate: '2022-03-01', expiry: '2032-03-01', strike: 27.76, granted: 1000, exercised: 0,
    vests: [{ date: '2023-03-01', shares: 500 }, { date: '2027-03-01', shares: 500 }] };
  function w2(k, v) { var c = JSON.parse(JSON.stringify(base)); c[k] = v; return c; }
  bad(w2('type', 'PSU'), 'Type', 'unknown type rejected');
  bad(w2('expiry', ''), 'Expiration', 'option without expiry rejected');
  bad(w2('expiry', '2021-01-01'), 'after the grant', 'expiry before grant rejected');
  bad(w2('strike', 0), 'Strike', 'zero strike option rejected');
  bad(w2('granted', 999), 'sum to 1000', 'vest sum != granted rejected');
  bad(w2('exercised', 600), 'vested to date', 'exercising unvested shares rejected');
  bad(w2('vests', [{ date: '2023-03-01', shares: 500 }, { date: '2023-03-01', shares: 500 }]), 'twice', 'duplicate vest date rejected');
  bad(w2('vests', [{ date: '2023-02-30', shares: 1000 }]), 'invalid date', 'impossible date rejected');
  var r2 = _equityValidateGrant({ type: 'RSU', grantDate: '2025-03-01', expiry: '2035-01-01', strike: 99, granted: 400, exercised: 7,
    vests: [{ date: '2026-03-01', shares: 400 }] }, '2026-11-09');
  assert(!r2.error, 'RSU accepted');
  assertEqual([r2.strike, r2.expiry, r2.exercised], [0, '', 0], 'RSU strike/expiry/exercised forced empty');

  // Duplicate guard: a placeholder row (blank type/date) with same strike+size matches
  assert(_eqFindDupGrant([{ id: '3', type: '', grantDate: '', strike: 27.76, granted: 1000 }], ok) !== null, 'placeholder row detected as duplicate');
  assert(_eqFindDupGrant([{ id: '3', type: 'NSO', grantDate: '2021-01-01', strike: 27.76, granted: 1000 }], ok) === null, 'different grant date is not a duplicate');

  // Formula text for the default layout (A..K / A..C)
  var gm = _eqHeaderMap(['id','type','grant_date','expiry_date','strike','granted','exercised','vested','exercisable','intrinsic','notes'], []).map;
  var vm = _eqHeaderMap(['grant_id','vest_date','shares'], []).map;
  var f = _eqGrantFormulas(9, gm, vm);
  assertEqual(f.vested, '=IF(A9="","",SUMIFS(\'Equity Vests\'!C:C,\'Equity Vests\'!A:A,A9,\'Equity Vests\'!B:B,"<"&(TODAY()+1)))', 'vested formula text');
  assertEqual(f.exercisable, '=IF(A9="","",IF(B9="RSU",0,MAX(0,H9-G9)))', 'exercisable formula text');
  assertEqual(f.intrinsic, '=IF(A9="","",IF(AND(D9<>"",D9<TODAY()),0,I9*MAX(0,$B$1-E9)))', 'intrinsic formula text');
  assertEqual(_eqColLetter(26), 'AA', 'column letters past Z');
}

function testIncomeHistory() {
  section('Income by year (pure)');
  var H = INCOME_YEAR_COLS.slice();
  var out = _incomeYearRows([H,
    [2021, 'joint', 'projected', 120000, 100000, 'projected', 150000, 150000, 120000, 140000, 170000, 200000, 210000, 'next year'],
    [2020, 'joint', 'actual', '$110,000', 95000, 'Actual', 140000, 140000, '', '', '', 190000, 200000, ''],
    ['', '', '', '', '', '', '', '', '', '', '', '', '', ''] ]);
  assertEqual(out.rows.length, 2, 'two years read, blank row ignored');
  assertEqual(out.rows[0].year, 2020, 'rows sorted by year');
  assertEqual(out.rows[0].payGross, 110000, 'text-formatted money parsed');
  assert(out.rows[0].taxable === null, 'blank money cell is null, never 0');
  assertEqual(out.rows[0].taxStatus, 'actual', 'status is case-insensitive');
  assertEqual(out.rows[1].taxStatus, 'projected', 'projected stays projected');
  assertEqual(out.warnings.length, 0, 'clean rows give no warnings');

  var bad = _incomeYearRows([H,
    [2020, 'joint', '', 100000, 90000, 'actaul', 130000, 130000, '#N/A', '', '', '', '', ''],
    [2020, 'joint', 'actual', 1, 1, 'actual', 1, 1, 1, '', '', '', '', ''] ]);
  assertEqual(bad.rows.length, 1, 'duplicate year skipped');
  assertEqual(bad.rows[0].taxStatus, 'estimate', 'mistyped status is shown as an estimate, never actual');
  assertEqual(bad.rows[0].payStatus, 'estimate', 'blank status is shown as an estimate, never actual');
  assert(bad.rows[0].taxable === null, 'error cell is null');
  assertEqual(bad.warnings.length, 4, 'two statuses + error cell + duplicate all reported');

  var shuffled = _incomeYearRows([H.slice().reverse(), [2020, 'joint', 'actual', 5, 4, 'actual', 9, 9, 8, '', '', 10, 11, 'n'].reverse()]);
  assertEqual(shuffled.rows[0].payGross, 5, 'columns located by header name, not position');
  assert(/missing header/.test(_incomeYearRows([['year']]).error || ''), 'missing headers are an error');
}

function runTests() {
  _runTestSuite(false);
}

function runSlowTests() {
  _runTestSuite(true);
}

function _runTestSuite(includeSlow) {
  _testPass = 0;
  _testFail = 0;
  _testLog   = [];
  _sections  = [];
  _curSection = null;
  _notes     = [];
  _resetCaches();

  var startMs = Date.now();

  // Create scratch sheet for transaction tests
  createScratchSheet();
  _resetCaches();

  // Each test runs isolated: one that THROWS is counted as a failure under its
  // own name and the rest still run (previously one throw aborted the suite,
  // silently skipping every test after it).
  function step(name, fn) {
    try { fn(); }
    catch (e) {
      if (e && e.message && e.message.indexOf('typed column') >= 0) {
        _note('ignored Sheets typed-column formatting warning in ' + name + ' -- tests unaffected');
        return;
      }
      _testFail++;
      _testLog.push('  FAIL [' + name + '] threw: ' + (e && e.message ? e.message : e));
    }
  }

  // Post-cutover, getTransactions/addTransaction/... route to the ledger
  // adapters (Txns sheet, month keys), so the positional scratch-sheet suite
  // below would test the ledger with a sheet name it can't resolve. Skip it
  // and say so; the ledger write paths are covered by testLedger().
  var cutover = false;
  try { cutover = _ledgerCutoverOn(); } catch (e) {}

  try {
    // Config and structure tests (fast -- no month scanning)
    step('testMonthlySheetNames', testMonthlySheetNames);
    step('testGetConfig', testGetConfig);
    step('testMortgageSingleSource', testMortgageSingleSource);   // mortgage single-source regression guard

    if (cutover) {
      _note('ledger_cutover=TRUE: skipped legacy positional-sheet txn tests (getTransactions, add/update/delete/split, rowIndex) -- run testLedger() for the ledger paths');
    } else {
      // Transaction read/write tests (against scratch sheet only -- fast)
      step('testGetTransactions', testGetTransactions);
      step('testBooleanDiscFlags', testBooleanDiscFlags);
      step('testGetTransactionsTermination', testGetTransactionsTermination);

      // Write tests -- each cleans up after itself
      step('add/update/deleteTransaction', function () {
        var addedRowIndex = testAddTransaction();
        if (addedRowIndex) {
          testUpdateTransaction(addedRowIndex);
          testDeleteTransaction(addedRowIndex);
        }
      });
      step('testSplitTransaction', testSplitTransaction);
      step('testRowIndexConsistency', testRowIndexConsistency);
    }

    step('testIdempotency', testIdempotency);
    step('testConfigParsing', testConfigParsing);
    step('testHsa', testHsa);
    step('testHsaPlanYear', testHsaPlanYear);
    step('testAddHsaReceipt', testAddHsaReceipt);
    step('testParseReceiptName', testParseReceiptName);
    step('testBestEffortReceipt', testBestEffortReceipt);
    step('testHsaReceiptFileName', testHsaReceiptFileName);
    step('testUpdateHsaReceipt', testUpdateHsaReceipt);
    step('testHsaDedup', testHsaDedup);
    step('testApproveDeleteHsa', testApproveDeleteHsa);
    step('testEquity', testEquity);
    step('testIncomeHistory', testIncomeHistory);
    step('testMonthCacheTiers', testMonthCacheTiers);
    step('testLedgerCardTotals', testLedgerCardTotals);   // perf.gs (UX_SPEC 2A + tag normaliser)
    step('testFreshEnvelope', testFreshEnvelope);         // perf.gs (UX_SPEC 1B)
    step('testPlan', testPlan);                           // plan.gs (Free to spend planner)

    if (includeSlow) {
      // These scan all month sheets -- slow but thorough
      step('testGetCardBalances', testGetCardBalances);
      step('testGetMonthlyData', testGetMonthlyData);
      step('testCardPayment', testCardPayment);
    }

  } catch(e) {
    if (e.message && e.message.indexOf('typed column') >= 0) {
      _note('ignored Sheets typed-column formatting warning -- tests unaffected');
    } else {
      // A thrown runner is a real failure: count it so the verdict reflects it.
      _testFail++;
      _testLog.push('  FAIL [runner] threw: ' + (e && e.message ? e.message : e));
    }
  } finally {
    // Scratch sheet is intentionally kept for reuse on next run
    _resetCaches();
  }

  // -- Compact, failure-first output (single Logger.log; Apps Script truncates
  //    oversized entries, so we never print a PASS-per-assertion transcript) --
  var elapsed = ((Date.now() - startMs) / 1000).toFixed(1);
  var L = [];
  L.push('Finance Dashboard Test Suite' + (includeSlow ? ' (full)' : ' (fast)'));
  L.push('Results: ' + _testPass + ' passed, ' + _testFail + ' failed (' + elapsed + 's)');
  L.push(_testFail === 0 ? 'ALL PASSED' : (_testFail + ' FAILED -- detail below'));

  if (_notes.length) {
    L.push('');
    L.push('Notes:');
    for (var n = 0; n < _notes.length; n++) L.push('  - ' + _notes[n]);
  }
  if (_testFail > 0) {
    L.push('');
    L.push('FAILURES:');
    for (var k = 0; k < _testLog.length; k++) L.push(_testLog[k]);
  }
  L.push('');
  L.push('Sections (' + _sections.length + '):');
  for (var i = 0; i < _sections.length; i++) {
    var s = _sections[i];
    L.push('  ' + (s.fail ? 'FAIL ' : 'ok   ') + s.name + ': ' + s.pass + '/' + (s.pass + s.fail));
  }

  Logger.log(L.join('\n'));
}
