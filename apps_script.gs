// ============================================================
// See INDEX.md for the file map, invariants, traps, and change protocol. Keep it updated.
// Finance Dashboard -- Google Apps Script v3
// Paste into Tools > Apps Script, deploy as Web App:
//   Execute as: Me  |  Who has access: Anyone
// After any edit: Deploy > Manage deployments > pencil-edit > New version.
// NEVER 'New deployment' -- it mints a new URL that the dashboard won't use.
// ============================================================

// -- Per-request caches (reset at start of every doGet/doPost) --
var _sheetCache  = {};   // name -> values[][]
var _monthsCache = null; // cached sheet name list

function _resetCaches() {
  _sheetCache  = {};
  _monthsCache = null;
}

// Single bulk read per sheet per request -- the single biggest perf win.
// Every getDataRange().getValues() call is replaced by readSheet(name).
function readSheet(nameOrSheet) {
  var name = (typeof nameOrSheet === 'string') ? nameOrSheet : nameOrSheet.getName();
  if (_sheetCache[name]) return _sheetCache[name];
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = (typeof nameOrSheet === 'string') ? ss.getSheetByName(name) : nameOrSheet;
  if (!sheet) return null;
  return _sheetCache[name] = sheet.getDataRange().getValues();
}

// Invalidate a single sheet after a write so subsequent reads in the same
// request see fresh data (important for multi-step operations).
function invalidateSheet(name) {
  delete _sheetCache[name];
}

// Simple trigger: Apps Script auto-fires any top-level function literally
// named onEdit on every spreadsheet edit -- no manual trigger setup needed.
// PURPOSE: app-driven writes already call invalidateCardBalanceCache /
// invalidateLedgerCache / invalidateConfigCache themselves, but a manual
// edit made directly in the Sheet (typing a value, deleting a row, ticking
// a checkbox) bypasses the app entirely and none of those get called --
// the 5-minute CacheService TTLs would otherwise serve stale numbers
// (checking balance, card balances, monthly totals) until they expire on
// their own. This busts the relevant caches so the next read is fresh.
// CAVEAT (be honest about the limit): onEdit is known to fire reliably for
// cell-value edits and checkbox toggles; whether it fires for a full
// right-click "Delete row" varies by Sheets version/edit path -- if a
// manual edit still looks stale after this, the 5-minute TTL is the
// guaranteed fallback (just wait), or call the four invalidate* functions
// from the Apps Script editor's Run menu directly.
// TRAP: this must be the ONLY function named onEdit across every .gs file
// in the project -- Apps Script silently keeps just one definition if
// there are duplicates (same class of bug as the stray doGet in tests.gs,
// see the traps section). Grep the whole project for 'function onEdit'
// before relying on this.
var ONEDIT_WATCH_SHEETS = ['Txns', 'Fixed Log', 'Income Log', 'Variable History',
  'Config', 'Card Payments', 'Card Trackers'];

function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var name = e.range.getSheet().getName();
    // Equity sheets feed Portfolio Management 'SDGR Options' -> net worth
    if (name === EQ_GRANTS_SHEET || name === EQ_VESTS_SHEET) { invalidateNetWorthCache(); return; }
    // Loans / Credit / Discover Savings feed the cached loans + accounts payloads
    // (perf.gs) and net worth (Loans!D26, Discover Savings!H4).
    if (name === 'Loans' || name === 'Credit' || name === 'Discover Savings') {
      invalidateLoanAcctCache(); invalidateNetWorthCache(); return;
    }
    if (ONEDIT_WATCH_SHEETS.indexOf(name) < 0) return;
    invalidateLedgerCache();
    invalidateCardBalanceCache();
    if (name === 'Config') invalidateConfigCache();
  } catch (err) {
    // Simple triggers must never throw -- a bad edit should never block
    // the user's typing or corrupt the edit they were making.
  }
}

// -- Month sheet discovery ------------------------------------
var MONTH_PATTERN = /^(January|February|March|April|May|June|July|August|September|October|November|December) \d{4}$/;

function getMonthlySheetNames() {
  if (_monthsCache) return _monthsCache;
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var names = [];
  ss.getSheets().forEach(function(s) {
    if (MONTH_PATTERN.test(s.getName())) names.push(s.getName());
  });
  return _monthsCache = names;
}

var PORTFOLIO_SHEET = 'Portfolio Management';
var BUDGET = 13204.75208;
// The month whose ending balance is used as the seed for card balance calculations.
// When you archive and reset, update this to the last archived month.
var SEED_MONTH_CONFIG = 'December 2024';


// -- DISPATCH -------------------------------------------------
// Single entry point for google.script.run calls from HtmlService.
// Handles both read (GET-style) and write (POST-style) actions.
// -- Idempotency guard -----------------------------------------
// Client sends a unique idemKey with create operations. If the same key
// arrives again (an automatic retry after a dropped response), return the
// original result instead of performing the write a second time.
// Keys live in CacheService for 6 hours -- far longer than any retry window.
function _withIdem(p, fn) {
  var key = p && p.idemKey ? String(p.idemKey).slice(0, 240) : '';
  if (!key) return fn();
  var cache = CacheService.getScriptCache();
  try {
    var hit = cache.get(key);
    if (hit) return JSON.parse(hit); // duplicate request -- skip the write
  } catch (e) {}
  var result = fn();
  // Only record the key on success; a failed write should be retryable
  if (result && !result.error) {
    try { cache.put(key, JSON.stringify(result), 21600); } catch (e) {}
  }
  return result;
}

function dispatch(payload) {
  _resetCaches();
  var action = payload.action || '';
  try {
    // Read actions
    if      (action === 'all')             return getAllData();
    else if (action === 'quick')           return getQuickData();
    else if (action === 'monthly')         return getMonthlyData();
    else if (action === 'networth')        return getNetWorth();
    else if (action === 'transactions')    return getTransactions(payload.month);
    else if (action === 'fixed')           return getFixedExpenses(payload.month);
    else if (action === 'variableEntries') return getVariableEntries(payload.month);
    else if (action === 'accounts')        return getAccountsData();
    else if (action === 'cardTotals')      return getCardTotals();
    else if (action === 'cardBalances')    return getCardBalances();
    else if (action === 'loans')           return getLoanData();
    else if (action === 'mortgage')        return getMortgageData();
    else if (action === 'cardTxns')        return getTransactionsByCard(payload.pm, payload.limit);
    else if (action === 'config')          return getConfig();
    else if (action === 'hsa')             return getHsa();
    else if (action === 'ledgerMonthly')   return getLedgerMonthly();
    else if (action === 'ledgerTxns')      return getLedgerTxns(payload.month);
    else if (action === 'ledgerFixed')     return getLedgerFixed(payload.month);
    else if (action === 'ledgerTags')      return getLedgerTags();
    else if (action === 'ledgerCheckingHistory') return getLedgerCheckingHistory(payload.limit);
    else if (action === 'equity')          return getEquity();
    else if (action === 'incomeHistory')   return getIncomeHistory();
    // Write actions
    else if (action === 'updateTransaction')  { var r = updateTransaction(payload);  if (payload.month) invalidateMonthCache(payload.month); invalidateCardBalanceCache(); return r; }
    else if (action === 'addTransaction')     { var r = _withIdem(payload, function(){ return addTransaction(payload); });     if (payload.month) invalidateMonthCache(payload.month); invalidateCardBalanceCache(); return r; }
    else if (action === 'deleteTransaction')  { var r = deleteTransaction(payload);  if (payload.month) invalidateMonthCache(payload.month); invalidateCardBalanceCache(); return r; }
    else if (action === 'splitTransaction')   { var r = splitTransaction(payload);   if (payload.month) invalidateMonthCache(payload.month); invalidateCardBalanceCache(); return r; }
    else if (action === 'setFixedPaid')       { var r = setFixedPaid(payload);       if (payload.month) invalidateMonthCache(payload.month); return r; }
    else if (action === 'updateFixedCost')    { var r = updateFixedCost(payload);    if (payload.month) invalidateMonthCache(payload.month); return r; }
    else if (action === 'updateFixedName')    { var r = updateFixedName(payload);    if (payload.month) invalidateMonthCache(payload.month); return r; }
    else if (action === 'updateLoanBalance')  return _withIdem(payload, function(){ return updateLoanBalance(payload); }); // invalidates Loans + net worth internally
    else if (action === 'logCreditSnapshot')  return _withIdem(payload, function(){ return logCreditSnapshot(payload); });
    else if (action === 'makeCardPayment')    { var r = _withIdem(payload, function(){ return makeCardPayment(payload); });    invalidateCardBalanceCache(); return r; }
    else if (action === 'voidLastPayment')    { var r = _withIdem(payload, function(){ return voidLastPayment(payload); });    invalidateCardBalanceCache(); return r; }
    else if (action === 'setSeedBalance')     { var r = setSeedBalance(payload);     invalidateCardBalanceCache(); return r; }
    else if (action === 'saveNetWorthSnapshot') { invalidateNetWorthCache(); return _withIdem(payload, function(){ return saveNetWorthSnapshot(payload); }); }
    else if (action === 'makeCheckingEntry')  { var r = _withIdem(payload, function(){ return makeCheckingEntry(payload); });  if (payload.month) invalidateMonthCache(payload.month); return r; }
    else if (action === 'addVariableEntry')   { var r = _withIdem(payload, function(){ return addVariableEntry(payload); });   if (payload.month) invalidateMonthCache(payload.month); invalidateCardBalanceCache(); return r; }
    else if (action === 'updateVariableEntry') { invalidateCardBalanceCache(); return updateVariableEntry(payload); }
    else if (action === 'deleteVariableEntry') { invalidateCardBalanceCache(); return deleteVariableEntry(payload); }
    else if (action === 'reimburseReceipt')   return _withIdem(payload, function(){ return reimburseReceipt(payload); }); // invalidates HSA cache internally
    else if (action === 'addHsaReceipt')      return _withIdem(payload, function(){ return addHsaReceipt(payload); });   // invalidates HSA cache internally
    else if (action === 'scanHsaFolder')      return scanHsaFolder(); // idempotent via fileId dedup, not _withIdem
    else if (action === 'uploadHsaReceipt')   return _withIdem(payload, function(){ return uploadHsaReceipt(payload); }); // creates a Drive file: retry must not make a 2nd
    else if (action === 'updateHsaReceipt')   return _withIdem(payload, function(){ return updateHsaReceipt(payload); }); // invalidates HSA cache internally
    else if (action === 'approveHsaReceipt')  return _withIdem(payload, function(){ return approveHsaReceipt(payload); });
    else if (action === 'deleteHsaReceipt')   return _withIdem(payload, function(){ return deleteHsaReceipt(payload); });
    else if (action === 'ledgerAddTxn')         { var r = _withIdem(payload, function(){ return ledgerAddTxn(payload); });         invalidateCardBalanceCache(); return r; }
    else if (action === 'ledgerUpdateTxn')      { var r = _withIdem(payload, function(){ return ledgerUpdateTxn(payload); });      invalidateCardBalanceCache(); return r; }
    else if (action === 'ledgerDeleteTxn')      { var r = _withIdem(payload, function(){ return ledgerDeleteTxn(payload); });      invalidateCardBalanceCache(); return r; }
    else if (action === 'ledgerSplitTxn')       { var r = _withIdem(payload, function(){ return ledgerSplitTxn(payload); });       invalidateCardBalanceCache(); return r; }
    else if (action === 'ledgerAddFixed')       { var r = _withIdem(payload, function(){ return ledgerAddFixed(payload); });       invalidateCardBalanceCache(); return r; }
    else if (action === 'ledgerUpdateFixed')    { var r = _withIdem(payload, function(){ return ledgerUpdateFixed(payload); });    invalidateCardBalanceCache(); return r; }
    else if (action === 'ledgerSeedFixedMonth') { var r = _withIdem(payload, function(){ return ledgerSeedFixedMonth(payload); }); invalidateCardBalanceCache(); return r; }
    else if (action === 'ledgerEnsureQuarterly') return _withIdem(payload, function(){ return ledgerEnsureQuarterly(payload); }); // no balance impact: rows land unpaid
    else if (action === 'ledgerAddIncome')      { var r = _withIdem(payload, function(){ return ledgerAddIncome(payload); });      invalidateCardBalanceCache(); return r; }
    else if (action === 'ledgerSetTags')        return _withIdem(payload, function(){ return ledgerSetTags(payload); }); // display data; no balance impact
    else if (action === 'ledgerSetPending')     { var r = _withIdem(payload, function(){ return ledgerSetPending(payload); });     invalidateCardBalanceCache(); return r; } // tiles carry pending counts
    else if (action === 'ledgerSetTxnDate')     { var r = _withIdem(payload, function(){ return ledgerSetTxnDate(payload); });     invalidateCardBalanceCache(); return r; } // moves statement split
    else if (action === 'setCheckingHolds')     { var r = _withIdem(payload, function(){ return setCheckingHolds(payload); });     invalidateCardBalanceCache(); return r; } // plan.gs: set-asides on the Free to spend tile
    else if (action === 'addEquityGrant')       return _withIdem(payload, function(){ return addEquityGrant(payload); }); // invalidates net-worth cache internally
    else return { error: 'Unknown action: ' + action };
  } catch(err) {
    return { error: err.message };
  }
}


function doGet(e) {
  _resetCaches();
  var _t0 = Date.now(); // UX_SPEC 1B: server execution ms -> data._ms
  var action = (e.parameter && e.parameter.action) || 'all';
  var data;
  try {
    if      (action === 'all')             data = getAllData();
    else if (action === 'quick')           data = getQuickData();
    else if (action === 'monthly')         data = getMonthlyData();
    else if (action === 'networth')        data = getNetWorth();
    else if (action === 'transactions')    data = getTransactions(e.parameter.month);
    else if (action === 'fixed')           data = getFixedExpenses(e.parameter.month);
    else if (action === 'variableEntries') data = getVariableEntries(e.parameter.month);
    else if (action === 'accounts')        data = getAccountsData();
    else if (action === 'cardTotals')      data = getCardTotals();
    else if (action === 'cardBalances')    data = getCardBalances();
    else if (action === 'loans')           data = getLoanData();
    else if (action === 'mortgage')        data = getMortgageData();
    else if (action === 'cardTxns')        data = getTransactionsByCard(e.parameter.pm, e.parameter.limit);
    else if (action === 'config')          data = getConfig();
    else if (action === 'hsa')             data = getHsa();
    else if (action === 'ledgerMonthly')   data = getLedgerMonthly();
    else if (action === 'ledgerTxns')      data = getLedgerTxns(e.parameter.month);
    else if (action === 'ledgerFixed')     data = getLedgerFixed(e.parameter.month);
    else if (action === 'ledgerTags')      data = getLedgerTags();
    else if (action === 'ledgerCheckingHistory') data = getLedgerCheckingHistory(e.parameter.limit);
    else if (action === 'equity')          data = getEquity();
    else if (action === 'incomeHistory')   data = getIncomeHistory();
    else data = { error: 'Unknown action: ' + action };
  } catch(err) {
    data = { error: err.message };
  }
  _perfStampMs(data, _t0);
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  _resetCaches();
  var _t0 = Date.now(); // UX_SPEC 1B: server execution ms -> data._ms
  var data;
  try {
    var p = JSON.parse(e.postData.contents);
    _lastPostParams = p; // captured for getQuickData to know which month changed
    if      (p.action === 'updateTransaction')  data = updateTransaction(p);
    else if (p.action === 'addTransaction')     data = _withIdem(p, function(){ return addTransaction(p); });
    else if (p.action === 'deleteTransaction')  data = deleteTransaction(p);
    else if (p.action === 'setFixedPaid')       data = setFixedPaid(p);
    else if (p.action === 'updateFixedCost')    data = updateFixedCost(p);
    else if (p.action === 'updateFixedName')    data = updateFixedName(p);
    else if (p.action === 'updateLoanBalance')  data = _withIdem(p, function(){ return updateLoanBalance(p); });
    else if (p.action === 'logCreditSnapshot')  data = _withIdem(p, function(){ return logCreditSnapshot(p); });
    else if (p.action === 'makeCardPayment')    data = _withIdem(p, function(){ return makeCardPayment(p); });
    else if (p.action === 'voidLastPayment')    data = _withIdem(p, function(){ return voidLastPayment(p); });
    else if (p.action === 'setSeedBalance')     data = setSeedBalance(p);
    else if (p.action === 'saveNetWorthSnapshot') { data = _withIdem(p, function(){ return saveNetWorthSnapshot(p); }); invalidateNetWorthCache(); }
    else if (p.action === 'splitTransaction')   data = splitTransaction(p);
    else if (p.action === 'addVariableEntry')   data = _withIdem(p, function(){ return addVariableEntry(p); });
    else if (p.action === 'makeCheckingEntry')  data = _withIdem(p, function(){ return makeCheckingEntry(p); });
    else if (p.action === 'updateVariableEntry') data = updateVariableEntry(p);
    else if (p.action === 'deleteVariableEntry') data = deleteVariableEntry(p);
    else if (p.action === 'reimburseReceipt')   data = _withIdem(p, function(){ return reimburseReceipt(p); }); // invalidates HSA cache internally
    else if (p.action === 'addHsaReceipt')      data = _withIdem(p, function(){ return addHsaReceipt(p); });   // invalidates HSA cache internally
    else if (p.action === 'scanHsaFolder')      data = scanHsaFolder(); // idempotent via fileId dedup, not _withIdem
    else if (p.action === 'uploadHsaReceipt')   data = _withIdem(p, function(){ return uploadHsaReceipt(p); }); // creates a Drive file: retry must not make a 2nd
    else if (p.action === 'updateHsaReceipt')   data = _withIdem(p, function(){ return updateHsaReceipt(p); }); // invalidates HSA cache internally
    else if (p.action === 'approveHsaReceipt')  data = _withIdem(p, function(){ return approveHsaReceipt(p); });
    else if (p.action === 'deleteHsaReceipt')   data = _withIdem(p, function(){ return deleteHsaReceipt(p); });
    else if (p.action === 'ledgerAddTxn')       data = _withIdem(p, function(){ return ledgerAddTxn(p); }); // invalidates ledger cache internally
    else if (p.action === 'ledgerUpdateTxn')    data = _withIdem(p, function(){ return ledgerUpdateTxn(p); }); // invalidates ledger cache internally
    else if (p.action === 'ledgerDeleteTxn')    data = _withIdem(p, function(){ return ledgerDeleteTxn(p); }); // invalidates ledger cache internally
    else if (p.action === 'ledgerSplitTxn')     data = _withIdem(p, function(){ return ledgerSplitTxn(p); }); // invalidates ledger cache internally
    else if (p.action === 'ledgerAddFixed')     data = _withIdem(p, function(){ return ledgerAddFixed(p); }); // invalidates ledger cache internally
    else if (p.action === 'ledgerUpdateFixed')  data = _withIdem(p, function(){ return ledgerUpdateFixed(p); }); // invalidates ledger cache internally
    else if (p.action === 'ledgerSeedFixedMonth') data = _withIdem(p, function(){ return ledgerSeedFixedMonth(p); }); // invalidates ledger cache internally
    else if (p.action === 'ledgerEnsureQuarterly') data = _withIdem(p, function(){ return ledgerEnsureQuarterly(p); });
    else if (p.action === 'ledgerAddIncome')      data = _withIdem(p, function(){ return ledgerAddIncome(p); }); // invalidates ledger cache internally
    else if (p.action === 'ledgerSetTags')        data = _withIdem(p, function(){ return ledgerSetTags(p); });
    else if (p.action === 'ledgerSetPending')     data = _withIdem(p, function(){ return ledgerSetPending(p); }); // was missing: client calls it (pending toggle + migrateLocalPending)
    else if (p.action === 'ledgerSetTxnDate')     data = _withIdem(p, function(){ return ledgerSetTxnDate(p); }); // drawer date edit; invalidates ledger cache internally
    else if (p.action === 'setCheckingHolds')     data = _withIdem(p, function(){ return setCheckingHolds(p); }); // plan.gs; clears the config cache internally
    else if (p.action === 'addEquityGrant')       data = _withIdem(p, function(){ return addEquityGrant(p); }); // invalidates net-worth cache internally
    else data = { error: 'Unknown POST action: ' + p.action };
    // Invalidate caches for the affected month and card balances
    if (p.month) invalidateMonthCache(p.month);
    // Invalidate card balance cache for any action that could change balances
    var BALANCE_ACTIONS = ['updateTransaction','addTransaction','deleteTransaction',
      'splitTransaction','addVariableEntry','updateVariableEntry','deleteVariableEntry',
      'makeCardPayment','voidLastPayment','setSeedBalance','makeCheckingEntry',
      'setFixedPaid','updateFixedCost',
      'ledgerAddTxn','ledgerUpdateTxn','ledgerDeleteTxn','ledgerSplitTxn',
      'ledgerAddFixed','ledgerUpdateFixed',
      'ledgerSeedFixedMonth','ledgerAddIncome', // move the checking balance
      'ledgerSetPending',                       // cardBalances carries pending counts
      'ledgerSetTxnDate',                       // date moves charges across a statement close
      'setCheckingHolds'];                      // no balance moves, but cardBalances.plan does
    if (BALANCE_ACTIONS.indexOf(p.action) >= 0) {
      invalidateCardBalanceCache();
      // UX_SPEC 1B: the write returns the new truth. Attached HERE -- after _withIdem
      // has cached its small {ok,id,...} result and after every cache is
      // invalidated -- never inside the wrapped function (CacheService rejects
      // values over 100 KB; an oversized put would silently drop the idem key and
      // make a retry write twice). A failure here never fails the write.
      _perfAttachFresh(data, _perfBuildFresh);
    }
  } catch(err) {
    data = { error: err.message };
  }
  _perfStampMs(data, _t0);
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// -- GET: all ------------------------------------------------
function getAllData() {
  var _t = {}; // UX_SPEC 1B: per-section server ms, returned as _t (perf log records it)
  var loanData = _perfTimeIt(_t, 'loans', function(){ return getLoanData(); });
  var useLedger = _ledgerCutoverOn(); // Config key 'ledger_cutover' = TRUE
  return {
    config:        _perfTimeIt(_t, 'config',       function(){ return getConfig(); }),
    monthly:       _perfTimeIt(_t, 'monthly',      function(){ return useLedger ? ledgerComputeMonths() : getMonthlyData(); }),
    accounts:      _perfTimeIt(_t, 'accounts',     function(){ return getAccountsData(); }),
    cardTotals:    _perfTimeIt(_t, 'cardTotals',   function(){ return getCardTotals(); }),
    cardBalances:  _perfTimeIt(_t, 'cardBalances', function(){ return getCardBalances(); }),
    budget:        cfg().budget,
    months:        _perfTimeIt(_t, 'months',       function(){ return useLedger ? ledgerMonthNames() : getMonthlySheetNames(); }),
    _t:            _t,
    loanInterest:  loanData.sheetTotalInterest || loanData.totalInterest || 0,
    loanPrincipal: loanData.sheetTotalPayment  ? (loanData.sheetTotalPayment - (loanData.sheetTotalInterest||0)) : 0,
    updated:       new Date().toISOString()
  };
}

// Fast refresh -- called after every save. Only recomputes the current month;
// all other months served from CacheService. Typically reads 1 sheet, not 17.
function getQuickData() {
  if (_ledgerCutoverOn()) {
    // Ledger path needs no per-month cache surgery: one aggregate pass,
    // already invalidated by every ledger write.
    var _t = {};
    var qMonthly = _perfTimeIt(_t, 'monthly', function(){ return ledgerComputeMonths(); });
    var qMonths  = _perfTimeIt(_t, 'months',  function(){ return ledgerMonthNames(); });
    return { monthly: qMonthly, months: qMonths, updated: new Date().toISOString(),
             _t: _perfMergeT(_t, _perfMonthsT, 'm.') };
  }
  var p = _lastPostParams || {};
  var currentMonth = p.month || getMonthlySheetNames()[0] || '';
  return {
    monthly:       getMonthlyDataQuick(currentMonth),
    months:        getMonthlySheetNames(),
    updated:       new Date().toISOString()
  };
}

// Holds the params from the most recent doPost call so getQuickData
// knows which month to invalidate without an extra parameter.
var _lastPostParams = null;

// -- CACHE UTILITIES -------------------------------------------
// Run warmMonthlyCache() manually after adding a new month sheet,
// or whenever you want to prime the cache cold.
function warmMonthlyCache() {
  var months  = getMonthlySheetNames();
  var cache   = CacheService.getScriptCache();
  var count   = 0;
  var startMs = Date.now();
  months.forEach(function(name) {
    if (Date.now() - startMs > 4.5 * 60 * 1000) {
      Logger.log('Timeout guard: cached ' + count + ' of ' + months.length + ' months');
      return;
    }
    var row = _computeOneMonth(name);
    if (row) {
      var json = JSON.stringify(row);
      try { cache.put(_monthCacheKey(name), json, 21600); count++; } catch(e) {}
      _monthPropsSet(name, json);
    }
  });
  Logger.log('warmMonthlyCache: cached ' + count + ' months in ' + Math.round((Date.now()-startMs)/1000) + 's');
}

// Wipe all cached monthly summaries (useful after changing FCF exclusion list or labels).
function clearMonthlyCache() {
  var months = getMonthlySheetNames();
  var keys   = months.map(function(n){ return _monthCacheKey(n); });
  try {
    CacheService.getScriptCache().removeAll(keys);
  } catch(e) {}
  months.forEach(function(n){ _monthPropsRemove(n); });
  Logger.log('Cleared ' + keys.length + ' monthly cache entries (both tiers)');
}

// -- GET: monthly summaries --------------------------
// Fixed expense rows to exclude from FCF (savings & wealth-building only)
var FCF_EXCLUDE_FIXED = [
  'Wesley 529', 'Max 529', '529',
  'IRA', 'Roth IRA',
  'Extra loan payments',
  'Emergency Fund',
  'Investment', 'Brokerage',
];

// Savings items to track separately (for pre-savings FCF add-back)
var FCF_SAVINGS_ITEMS = [
  'Wesley 529', 'Max 529', '529',
  'IRA', 'Roth IRA',
  'Emergency Fund',
];

// Daycare FSA annual contribution: Ben is paid bimonthly (24 pay periods/yr ? $312.50)
var DAYCARE_FSA_ANNUAL = 24 * 312.50; // $7,500/yr -> $625/mo net benefit

// -- MONTHLY DATA CACHE ---------------------------------------
// CacheService stores pre-computed monthly summaries for up to 6 hours.
// Key: 'monthly_v2_<monthName>'  Value: JSON of one month's summary row
// This avoids re-scanning every month sheet on every quick refresh.

var CACHE_VERSION      = 'monthly_v3'; // bump when getMonthlyData fields change
var CARD_CACHE_VERSION = 'cards_v5';   // bump when getCardBalances fields change. v5: plan.daycare (hold per due date). v4: plan (plan.gs, Free to spend). v3: daycare (paid/open Fixed Log rows). v2: pendingCount/pendingTotal per card + checkingPending
var CARD_CACHE_KEY     = CARD_CACHE_VERSION + '_balances';
var CARD_CACHE_TTL     = 300;          // 5 minutes -- short since balances change often

function _monthCacheKey(name) {
  return CACHE_VERSION + '_' + name.replace(/\s+/g, '_');
}

// -- Durable month-summary tier (PropertiesService) ------------
// CacheService expires after 6h max, so the first load each day was
// recomputing every month sheet. ScriptProperties never expire: closed
// months are effectively immutable, and any edit invalidates both tiers.
// Keys share _monthCacheKey, so CACHE_VERSION bumps apply here too
// (old-version property entries become orphans; clearMonthlyCache sweeps
// the current version, and total size is ~1KB/month -- negligible).
function _monthPropsAll() {
  try { return PropertiesService.getScriptProperties().getProperties(); }
  catch (e) { return {}; }
}
function _monthPropsSet(name, json) {
  try { PropertiesService.getScriptProperties().setProperty(_monthCacheKey(name), json); }
  catch (e) {}
}
function _monthPropsRemove(name) {
  try { PropertiesService.getScriptProperties().deleteProperty(_monthCacheKey(name)); }
  catch (e) {}
}

function _computeOneMonth(name) {
  var values = readSheet(name);
  if (!values) return null;
  var row = { month: name };
  var inIncome = false, income = 0, benIncome = 0, jennaIncome = 0;
  var inFixed  = false;
  var fixedFcf = 0, fixedSavings = 0, daycareGross = 0, daycareReimb = 0;

  for (var i = 0; i < values.length; i++) {
    var r     = values[i];
    var label = String(r[1] || '').trim();
    var val   = parseFloat(r[2]);

    if (!isNaN(val)) {
      if      (label === 'Total Expenses')                               row.totalExpenses  = val;
      else if (label === 'Budget')                                       row.budget         = val;
      else if (label === 'Deficit/Surplus')                              row.surplusDeficit = val;
      else if (label === 'Total Discretionary expenses')                 row.discretionary  = val;
      else if (label === 'Total Recurring Fixed Expenses')               row.fixed          = val;
      else if (label.indexOf('Total Actual Recurring Variable') === 0)   row.variable       = val;
      else if (label === 'Total One-time Expenses')                      row.oneTime        = val;
      else if (label === 'Total Non-Descretionary One-time' ||
               label === 'Total Non-Discretionary One-time')             row.nonDiscOneTime = val;
      else if (label === 'Net for month')                                row.netForMonth    = val;
      else if (inIncome && val > 0) {
        income += val;
        if      (label.indexOf('Schrodinger') >= 0 || label.indexOf('Schr') >= 0) benIncome   += val;
        else if (label.indexOf('St. Joe') >= 0 || label.indexOf('St Joe') >= 0)   jennaIncome += val;
      }
    }

    if (label === 'Income') { inIncome = true; continue; }
    if (inIncome && !label && isNaN(val)) inIncome = false;

    if (label === 'Recurring Fixed Expenses') { inFixed = true; continue; }
    if (inFixed && (label === 'Actual Recurring Variable Expenses' || label === 'Totals')) inFixed = false;

    if (inFixed && label && !isNaN(val)) {
      var isSavings  = FCF_SAVINGS_ITEMS.some(function(kw){ return label.indexOf(kw) >= 0; });
      var isExcluded = FCF_EXCLUDE_FIXED.some(function(kw){ return label.indexOf(kw) >= 0; });
      if (label === 'Daycare') {
        daycareGross += val;
      } else if (label.indexOf('Daycare Reimbursement') >= 0) {
        daycareReimb += val;
      } else {
        if (isSavings)   fixedSavings += val;
        if (!isExcluded) fixedFcf     += val;
      }
    }
  }

  var daycareNet = daycareGross - (cfg().daycareFsaAnnual / 12);
  if (daycareGross > 0) fixedFcf += Math.max(0, daycareNet);

  if (income > 0)      row.income       = Math.round(income      * 100) / 100;
  if (benIncome > 0)   row.benIncome    = Math.round(benIncome   * 100) / 100;
  if (jennaIncome > 0) row.jennaIncome  = Math.round(jennaIncome * 100) / 100;
  row.fixedFcf      = Math.round(fixedFcf      * 100) / 100;
  row.fixedSavings  = Math.round(fixedSavings  * 100) / 100;
  row.daycareGross  = Math.round(daycareGross  * 100) / 100;
  row.daycareNet    = Math.round(Math.max(0, daycareNet) * 100) / 100;
  return row;
}

// Full recalculate -- reads all months, writes results to cache.
// Called by getAllData and the monthly endpoint.
function getMonthlyData() {
  var cache   = CacheService.getScriptCache();
  var props   = _monthPropsAll(); // one read for all months
  var months  = getMonthlySheetNames();
  var results = [];

  months.forEach(function(name) {
    var key    = _monthCacheKey(name);
    var cached = null;
    try { cached = cache.get(key); } catch(e) {}

    var row;
    if (cached) {
      try { row = JSON.parse(cached); } catch(e) {}
    }
    // Tier 2: durable properties (survives CacheService 6h expiry)
    if (!row && props[key]) {
      try { row = JSON.parse(props[key]); } catch(e) {}
      if (row) { try { cache.put(key, props[key], 21600); } catch(e) {} }
    }
    if (!row) {
      row = _computeOneMonth(name);
      if (row) {
        var json = JSON.stringify(row);
        try { cache.put(key, json, 21600); } catch(e) {}
        _monthPropsSet(name, json);
      }
    }
    if (row) results.push(row);
  });
  return results;
}

// Partial recalculate -- only recomputes the current month, serves rest from cache.
// Called by getQuickData after every save. Typically reads just 1 sheet instead of 17.
function getMonthlyDataQuick(currentMonth) {
  var cache   = CacheService.getScriptCache();
  var months  = getMonthlySheetNames();
  var results = [];

  var props = _monthPropsAll();
  months.forEach(function(name) {
    var key = _monthCacheKey(name);
    var row;
    if (name === currentMonth) {
      // Always recompute the current month -- it just changed
      invalidateSheet(name);
      row = _computeOneMonth(name);
      if (row) {
        var json = JSON.stringify(row);
        try { cache.put(key, json, 21600); } catch(e) {}
        _monthPropsSet(name, json);
      }
    } else {
      // Serve older months: cache -> durable properties -> compute
      var cached = null;
      try { cached = cache.get(key); } catch(e) {}
      if (cached) {
        try { row = JSON.parse(cached); } catch(e) {}
      }
      if (!row && props[key]) {
        try { row = JSON.parse(props[key]); } catch(e) {}
        if (row) { try { cache.put(key, props[key], 21600); } catch(e) {} }
      }
      if (!row) {
        row = _computeOneMonth(name);
        if (row) {
          var json2 = JSON.stringify(row);
          try { cache.put(key, json2, 21600); } catch(e) {}
          _monthPropsSet(name, json2);
        }
      }
    }
    if (row) results.push(row);
  });
  return results;
}

// Invalidate one month's cache entry (call when a month's summary labels change).
function invalidateMonthCache(name) {
  try {
    CacheService.getScriptCache().remove(_monthCacheKey(name));
  } catch(e) {}
  _monthPropsRemove(name);
}

// -- GET: transactions ----------------------------------------
function getTransactions(monthName) {
  if (_ledgerCutoverOn()) return ledgerGetTransactions(monthName);
  if (!monthName) return { error: 'month parameter required' };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(monthName);
  if (!sheet) return { error: 'Sheet not found: ' + monthName };
  var values = readSheet(sheet);
  var SECTION_HEADERS = [
    'Recurring Fixed Expenses', 'Actual Recurring Variable Expenses',
    'Total Expenses', 'Total One-time Expenses', 'Total Discretionary expenses',
    'Total Non-Descretionary One-time', 'Total Non-Discretionary One-time',
    'Budget', 'Deficit/Surplus', 'Income', 'Net for month',
    'Discretionary', 'Ben Discretionary', 'Jenna Discretionary',
    'Estimated Recurring Variable Expenses', 'Deposits/Withdrawals',
    'Totals', 'Total Estimated Expenses', 'Total Recurring Fixed Expenses',
  ];

  // Find the hard end of the transaction section
  var endRow = values.length;
  for (var i = 2; i < values.length; i++) {
    var label = String(values[i][1] || '').trim();
    if (SECTION_HEADERS.indexOf(label) >= 0) { endRow = i; break; }
    if (label === 'Activity 2' || label === 'Mileage Plus') { endRow = i; break; }
  }

  // Helper: handles both boolean checkboxes and legacy 'True'/'False' strings
  function boolCol(v) {
    if (v === true)  return true;
    if (v === false) return false;
    return String(v || '').toLowerCase() === 'true';
  }

  var txns = [];
  for (var i = 2; i < endRow; i++) {
    var r       = values[i];
    var dateVal = r[0];
    var desc    = String(r[1] || '').trim();
    var cost    = r[2];
    var costNum = parseFloat(cost);
    var disc = r[4] === true  ? 'true'
             : r[4] === false ? 'false'
             : String(r[4] || '').trim().toLowerCase();

    // Only include rows with a valid Discretionary flag (True/False) and a date.
    // Handles both boolean checkboxes and legacy string values.
    if (disc !== 'true' && disc !== 'false') continue;
    if (!dateVal) continue;

    var dateStr = '';
    if (dateVal instanceof Date) {
      dateStr = dateVal.toISOString().split('T')[0];
    } else if (typeof dateVal === 'number' && dateVal > 40000) {
      dateStr = new Date((dateVal - 25569) * 86400 * 1000).toISOString().split('T')[0];
    } else if (dateVal) {
      dateStr = String(dateVal).split('T')[0];
    }

    txns.push({
      rowIndex: i + 1, date: dateStr, description: desc,
      cost: isNaN(costNum) ? null : costNum,
      paymentMethod: String(r[3] || '').trim(),
      discretionary: boolCol(r[4]),
      ben:           boolCol(r[5]),
      jenna:         boolCol(r[6]),
    });
  }
  return { month: monthName, transactions: txns };
}

// -- GET: fixed + variable expenses ---------------------------
function getFixedExpenses(monthName) {
  if (_ledgerCutoverOn()) return ledgerGetFixedExpenses(monthName);
  if (!monthName) return { error: 'month parameter required' };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(monthName);
  if (!sheet) return { error: 'Sheet not found: ' + monthName };
  var values = readSheet(sheet);

  var fixed = [], variable = [];

  // Find "Recurring Fixed Expenses" header row
  var fixedStart = -1, variableStart = -1;
  for (var i = 0; i < values.length; i++) {
    var label = String(values[i][1] || '').trim();
    if (label === 'Recurring Fixed Expenses') fixedStart = i + 1;
    if (label === 'Actual Recurring Variable Expenses') variableStart = i + 1;
  }

  // Parse fixed expenses -- carry forward merged col A (source/payment method)
  if (fixedStart > 0) {
    var lastSource = '';
    for (var i = fixedStart; i < values.length; i++) {
      var r = values[i];
      var name = String(r[1] || '').trim();
      var cost = parseFloat(r[2]);
      if (name === 'Actual Recurring Variable Expenses' || name.indexOf('Total') === 0 || name === 'Totals') break;
      if (!name || isNaN(cost)) continue;

      // Carry forward merged col A value
      var rawSource = String(r[0] || '').trim();
      if (rawSource) lastSource = rawSource;

      var paidVal = String(r[3] || '').trim();
      var paid = paidVal.toLowerCase() === 'true';
      var dateStr = '';
      var d = r[4];
      if (d instanceof Date) dateStr = d.toISOString().split('T')[0];
      else if (typeof d === 'number' && d > 40000) dateStr = new Date((d - 25569) * 86400 * 1000).toISOString().split('T')[0];

      fixed.push({
        rowIndex: i + 1,
        source:   lastSource,
        name:     name,
        cost:     cost,
        paid:     paid,
        paidDate: dateStr
      });
    }
  }

  // Parse variable expenses
  if (variableStart > 0) {
    for (var i = variableStart; i < values.length; i++) {
      var r = values[i];
      var name = String(r[1] || '').trim();
      var cost = parseFloat(r[2]);
      if (name.indexOf('Total') === 0 || name === 'Totals' || name === '') {
        if (name.indexOf('Total') === 0) break;
        continue;
      }
      if (!name || isNaN(cost)) continue;
      variable.push({ rowIndex: i + 1, name: name, cost: cost });
    }
  }

  return { month: monthName, fixed: fixed, variable: variable };
}

// -- GET: variable tracker entries (groceries, gas) ------------
// Returns the individual line items from each tracker section.
// Groceries: cols L=date, M=store, N=cost, O=payment  (rows 4-9, total at N17)
// Gas:       cols L=date, M=cost, N=payment            (rows 21-26, total at M34)
function getVariableEntries(monthName) {
  if (_ledgerCutoverOn()) return ledgerGetVariableEntries(monthName);
  if (!monthName) return { error: 'month required' };
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(monthName);
  if (!sheet) return { error: 'Sheet not found: ' + monthName };
  var values = readSheet(sheet);

  function parseDate(v) {
    if (v instanceof Date) return v.toISOString().split('T')[0];
    if (typeof v === 'number' && v > 40000) return new Date((v-25569)*86400000).toISOString().split('T')[0];
    return v ? String(v).split('T')[0] : '';
  }

  // -- Groceries: find header row (L='Date', M='Store', N='Cost', O='Payment Method')
  var groceries = [], groceryTotalRow = -1, groceryEntryStart = -1, groceryEntryEnd = -1;
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][11]||'').trim()==='Date' && String(values[i][12]||'').trim()==='Store') {
      groceryEntryStart = i + 1; // 0-based index of first entry row
      // Scan forward for 'Total' in col M (idx 12)
      for (var j = i + 1; j < Math.min(i + 20, values.length); j++) {
        if (String(values[j][12]||'').trim() === 'Total') { groceryTotalRow = j + 1; break; }
        if (values[j][11] instanceof Date || (typeof values[j][11]==='number' && values[j][11]>40000) ||
            (!values[j][11] && !values[j][12] && values[j][13]!=null && parseFloat(values[j][13])>0) ||
            (values[j][11] && String(values[j][11]).trim() && String(values[j][11]).trim()!=='Date')) {
          groceryEntryEnd = j; // last valid entry candidate
        }
      }
      break;
    }
  }
  // Collect grocery entries: rows from groceryEntryStart up to but not including groceryTotalRow
  if (groceryEntryStart > 0 && groceryTotalRow > 0) {
    for (var i = groceryEntryStart; i < groceryTotalRow - 1; i++) {
      var r = values[i];
      var cost = parseFloat(r[13]); // col N (idx 13)
      if (isNaN(cost) || (!r[11] && !r[12] && isNaN(cost))) continue; // skip blank + subtotals
      if (String(r[12]||'').trim().match(/Total|AMEX|Citi|Wells|Prime|Discover|United/i)) continue;
      groceries.push({
        rowIndex: i + 1,
        date:    parseDate(r[11]),
        store:   String(r[12]||'').trim(),
        cost:    isNaN(cost) ? null : Math.round(cost*100)/100,
        payment: String(r[14]||'').trim(),
      });
    }
  }

  // -- Gas: find header row after 'Gas' label (L='Date', M='Cost', N='Payment Method')
  var gas = [], gasTotalRow = -1, gasEntryStart = -1;
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][11]||'').trim() === 'Gas') {
      // Find header row immediately after label
      for (var j = i + 1; j < Math.min(i + 5, values.length); j++) {
        if (String(values[j][11]||'').trim() === 'Date') {
          gasEntryStart = j + 1; // first entry row after header
          break;
        }
      }
      if (gasEntryStart < 0) gasEntryStart = i + 2; // fallback: skip label row
      // Scan forward to find Total row
      for (var j = gasEntryStart; j < Math.min(i + 30, values.length); j++) {
        if (String(values[j][11]||'').trim() === 'Total') { gasTotalRow = j + 1; break; }
      }
      break;
    }
  }
  if (gasEntryStart > 0 && gasTotalRow > 0) {
    for (var i = gasEntryStart; i < gasTotalRow - 1; i++) {
      var r = values[i];
      var cost = parseFloat(r[12]); // col M (idx 12)
      // Skip blank rows and SUMIF label rows (United Total, AMEX, Citi, etc.)
      if (!r[11] && isNaN(cost)) continue;
      if (String(r[11]||'').trim().match(/United|AMEX|Citi|Wells|Prime|Discover|Lowe/i)) break; // hit SUMIF block
      if (isNaN(cost)) continue;
      gas.push({
        rowIndex: i + 1,
        date:    parseDate(r[11]),
        cost:    Math.round(cost*100)/100,
        payment: String(r[13]||'').trim(),
      });
    }
  }

  return {
    month: monthName,
    groceries: { entries: groceries, totalRow: groceryTotalRow, entryStart: groceryEntryStart },
    gas:       { entries: gas,       totalRow: gasTotalRow,     entryStart: gasEntryStart },
  };
}

// -- POST: add entry to a variable expense tracker -------------
// category: 'groceries' | 'gas'
// Groceries: insert in cols L-O before Total row (N17 = SUM(N4:N9))
// Gas:       insert in cols L-N before Total row (M34 = SUM(M21:M26))
function addVariableEntry(p) {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(p.month);
  if (!sheet) return { error: 'Sheet not found: ' + p.month };
  invalidateSheet(p.month);

  var amount  = parseFloat(p.amount);
  if (isNaN(amount) || amount <= 0) return { error: 'Invalid amount' };
  var dateObj = p.date ? new Date(p.date + 'T12:00:00') : new Date();
  var values  = readSheet(sheet);

  function parseDate(v) {
    if (v instanceof Date) return true;
    if (typeof v === 'number' && v > 40000) return true;
    return false;
  }

  if (p.category === 'groceries') {
    var headerRow = -1, firstSumifRow = -1, totalRow = -1;
    for (var i = 0; i < values.length; i++) {
      var l = String(values[i][11]||'').trim();
      var m = String(values[i][12]||'').trim();
      var n = String(values[i][13]||'').trim();
      // Header: L='Date', M='Store'
      if (l === 'Date' && (m === 'Store' || m === 'Grocery' || m === 'Groceries')) {
        headerRow = i + 1;
        // Scan forward: find first non-entry row (blank L or SUMIF/Total row in M/N)
        // Entry rows have a date in col L; anything else is SUMIF or Total
        for (var j = i + 1; j < Math.min(i + 60, values.length); j++) {
          var jl = String(values[j][11]||'').trim();
          var jm = String(values[j][12]||'').trim();
          if (jm === 'Total') { totalRow = j + 1; break; }
          // SUMIF label rows in col M mark the end of entries
          if (jm.match(/United|AMEX|Citi|Wells|Prime|Discover|Lowe/i)) { totalRow = j + 1; break; }
          var isDate = values[j][11] instanceof Date ||
            (typeof values[j][11] === 'number' && values[j][11] > 40000);
          if (isDate) {
            // Real entry row -- track the last one seen
            // insertRow = the next row after this one (may be blank or SUMIF)
            firstSumifRow = j + 2; // 1-based row after last entry
          }
        }
        break;
      }
    }
    if (headerRow < 0) return { error: 'Groceries header not found in ' + p.month };
    if (totalRow < 0)  return { error: 'Groceries Total row not found in ' + p.month };

    // Use the row right after the last entry as insertRow
    var insertRow = (firstSumifRow > 0 && firstSumifRow < totalRow)
      ? firstSumifRow
      : headerRow + 1;

    // If the target row is already blank (L and M empty, no date), write directly without inserting
    var targetVals = sheet.getRange(insertRow, 12, 1, 5).getValues()[0];
    var targetIsBlank = !targetVals[0] && !targetVals[1] && !targetVals[2];
    if (!targetIsBlank) {
      // Target row has content (shouldn't happen but be safe) -- insert first
      sheet.getRange(insertRow, 12, 1, 5).insertCells(SpreadsheetApp.Dimension.ROWS);
    }
    sheet.getRange(insertRow, 12).setValue(dateObj);          // L = date
    sheet.getRange(insertRow, 13).setValue(p.store || '');    // M = store
    sheet.getRange(insertRow, 14).setValue(amount);           // N = cost
    sheet.getRange(insertRow, 15).setValue(p.payment || '');  // O = payment
    // col P left blank (no data in that column for groceries)

    // Fix SUM range: Total row shifted down by 1, extend its SUM to cover new row
    var newTotalRow = totalRow + 1;
    var totalFormula = sheet.getRange(newTotalRow, 14).getFormula();
    var sumMatch = totalFormula.match(/SUM\(N(\d+):N(\d+)\)/i);
    if (sumMatch) {
      var sumStart = parseInt(sumMatch[1]);
      var sumEnd   = parseInt(sumMatch[2]);
      if (sumEnd < insertRow) {
        sheet.getRange(newTotalRow, 14).setFormula(
          totalFormula.replace(/SUM\(N\d+:N\d+\)/i, 'SUM(N'+sumStart+':N'+insertRow+')')
        );
      }
    }

    // Fix SUMIF ranges if we inserted a new row (not when writing to existing blank)
    if (!targetIsBlank) {
      var newTotalRow = totalRow + 1;
      for (var si = insertRow; si < newTotalRow; si++) {
        var cellFormula = sheet.getRange(si, 14).getFormula();
        if (!cellFormula) continue;
        var newFormula = cellFormula.replace(/([NO]\d+:[NO])(\d+)/gi, function(m, prefix, end) {
          return parseInt(end) < insertRow ? prefix + insertRow : m;
        });
        if (newFormula !== cellFormula) sheet.getRange(si, 14).setFormula(newFormula);
      }
    }

    // Adjust card balance for the charge

    return { ok: true, category: 'groceries', insertRow: insertRow, totalRow: newTotalRow };
  }

  if (p.category === 'gas') {
    var headerRow = -1, totalRow = -1, lastEntryRow = -1;
    for (var i = 0; i < values.length; i++) {
      if (String(values[i][11]||'').trim() === 'Gas') {
        // Find header row (Date | Cost | Payment Method) right after Gas label
        for (var j = i + 1; j < Math.min(i + 5, values.length); j++) {
          if (String(values[j][11]||'').trim() === 'Date') {
            headerRow = j + 1; // 1-based row of header
            break;
          }
        }
        if (headerRow < 0) headerRow = i + 2; // fallback if no header found
        // Scan forward: track last real entry row, stop at United Total or Total
        for (var j = headerRow; j < Math.min(i + 50, values.length); j++) {
          var jl = String(values[j][11]||'').trim();
          if (jl === 'Total') { totalRow = j + 1; break; }
          // United Total (or any card name) marks the end of entries
          if (jl.match(/United|AMEX|Citi|Wells|Prime|Discover|Lowe/i)) { totalRow = j + 1; break; }
          // Real entry: has a date in col L
          var jIsDate = values[j][11] instanceof Date ||
            (typeof values[j][11] === 'number' && values[j][11] > 40000);
          if (jIsDate) lastEntryRow = j + 2; // insert AFTER (1-based)
        }
        break;
      }
    }
    if (headerRow < 0) return { error: 'Gas tracker header not found in ' + p.month };
    if (totalRow < 0)  return { error: 'Gas tracker Total row not found in ' + p.month };

    // Insert right after last entry; if no entries, insert right after header
    var insertRow = (lastEntryRow > 0 && lastEntryRow < totalRow)
      ? lastEntryRow
      : headerRow + 1;

    // If the target row is already blank, write directly without inserting a new row
    var gasTargetVals = sheet.getRange(insertRow, 12, 1, 3).getValues()[0];
    var gasTargetIsBlank = !gasTargetVals[0] && !gasTargetVals[1];
    if (!gasTargetIsBlank) {
      sheet.getRange(insertRow, 12, 1, 3).insertCells(SpreadsheetApp.Dimension.ROWS);
    }
    sheet.getRange(insertRow, 12).setValue(dateObj);
    sheet.getRange(insertRow, 13).setValue(amount);
    sheet.getRange(insertRow, 14).setValue(p.payment || '');

    // Fix SUMIF/SUM ranges only if we inserted a new row
    if (!gasTargetIsBlank) {
      var newTotalRow = totalRow + 1;
      for (var si = insertRow; si <= newTotalRow; si++) {
        var cellFormula = sheet.getRange(si, 13).getFormula();
        if (!cellFormula) continue;
        var extended = cellFormula.replace(/([LMN]\d+:[LMN])(\d+)/gi, function(m, prefix, end) {
          return parseInt(end) < insertRow ? prefix + insertRow : m;
        });
        if (extended !== cellFormula) sheet.getRange(si, 13).setFormula(extended);
      }
    }

    return { ok: true, category: 'gas', headerRow: headerRow, row: insertRow };
  }

  // Diagnostic: show what's in cols L-M for first 10 rows to help debug
  var diagnostic = [];
  for (var i = 0; i < Math.min(25, values.length); i++) {
    var l = String(values[i][11]||'').trim();
    var m = String(values[i][12]||'').trim();
    if (l || m) diagnostic.push('r'+(i+1)+': L='+l+' M='+m);
  }

  return { error: 'Unknown category: ' + p.category, diagnostic: diagnostic };
}

// -- POST: update a variable entry row -------------------------
function updateVariableEntry(p) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(p.month);
  if (!sheet) return { error: 'Sheet not found: ' + p.month };
  invalidateSheet(p.month);
  var row = parseInt(p.rowIndex);
  if (isNaN(row) || row < 1) return { error: 'Invalid rowIndex' };
  var dateObj   = p.date ? new Date(p.date + 'T12:00:00') : null;
  var newAmount = parseFloat(p.amount) || 0;
  var newPm     = (p.payment || '').trim();

  // Read old values to reverse old charge
  var oldVals = sheet.getRange(row, 12, 1, 5).getValues()[0];
  var oldPm, oldCost;
  if (p.category === 'groceries') {
    oldPm   = String(oldVals[3]||'').trim(); // col O (idx 3)
    oldCost = parseFloat(oldVals[2]);         // col N (idx 2)
    if (dateObj) sheet.getRange(row, 12).setValue(dateObj);
    sheet.getRange(row, 13).setValue(p.store || '');
    sheet.getRange(row, 14).setValue(newAmount);
    sheet.getRange(row, 15).setValue(newPm);
  } else if (p.category === 'gas') {
    oldPm   = String(oldVals[2]||'').trim(); // col N (idx 2)
    oldCost = parseFloat(oldVals[1]);         // col M (idx 1)
    if (dateObj) sheet.getRange(row, 12).setValue(dateObj);
    sheet.getRange(row, 13).setValue(newAmount);
    sheet.getRange(row, 14).setValue(newPm);
  } else {
    return { error: 'Unknown category: ' + p.category };
  }
  // Reverse old, apply new
  SpreadsheetApp.flush();
  return { ok: true };
}

// -- POST: delete a variable entry row -------------------------
function deleteVariableEntry(p) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(p.month);
  if (!sheet) return { error: 'Sheet not found: ' + p.month };
  invalidateSheet(p.month);
  var row = parseInt(p.rowIndex);
  if (isNaN(row) || row < 1) return { error: 'Invalid rowIndex' };
  // Read before deleting to reverse charge
  var oldVals = sheet.getRange(row, 12, 1, 5).getValues()[0];
  var oldPm, oldCost;
  if (p.category === 'groceries') {
    oldPm   = String(oldVals[3]||'').trim();
    oldCost = parseFloat(oldVals[2]);
  } else {
    oldPm   = String(oldVals[2]||'').trim();
    oldCost = parseFloat(oldVals[1]);
  }
  // Reverse the card charge before deleting
  // Delete cols L-P only (tracker columns), leaving A-K intact
  sheet.getRange(row, 12, 1, 5).deleteCells(SpreadsheetApp.Dimension.ROWS);
  SpreadsheetApp.flush();
  return { ok: true };
}


function updateFixedCost(p) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(p.month);
  if (!sheet) return { error: 'Sheet not found: ' + p.month };
  invalidateSheet(p.month);
  sheet.getRange(p.rowIndex, 3).setValue(p.cost);
  return { ok: true };
}

// -- POST: update fixed expense name --------------------------
function updateFixedName(p) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(p.month);
  if (!sheet) return { error: 'Sheet not found: ' + p.month };
  invalidateSheet(p.month);
  sheet.getRange(p.rowIndex, 2).setValue(p.name);
  return { ok: true };
}

// -- POST: toggle fixed expense paid status --------------------
function setFixedPaid(p) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(p.month);
  if (!sheet) return { error: 'Sheet not found: ' + p.month };
  invalidateSheet(p.month);
  sheet.getRange(p.rowIndex, 4).setValue(p.paid ? 'True' : '');
  if (p.paid && p.paidDate) {
    sheet.getRange(p.rowIndex, 5).setValue(new Date(p.paidDate + 'T12:00:00'));
  } else if (!p.paid) {
    sheet.getRange(p.rowIndex, 5).setValue('');
  }
  return { ok: true };
}

// -- POST: update transaction ---------------------------------
function updateTransaction(p) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(p.month);
  if (!sheet) return { error: 'Sheet not found: ' + p.month };
  invalidateSheet(p.month);
  var dateObj = (p.date && p.date.length >= 8) ? new Date(p.date + 'T12:00:00') : '';
  if (dateObj instanceof Date && isNaN(dateObj.getTime())) dateObj = '';
  sheet.getRange(p.rowIndex, 1, 1, 7).setValues([[
    dateObj, p.description || '', p.cost != null ? p.cost : '',
    p.paymentMethod || '',
    p.discretionary ? 'True' : 'False',
    p.ben   ? 'True' : 'False',
    p.jenna ? 'True' : 'False'
  ]]);
  return { ok: true };
}

// -- POST: add transaction (chronological insertion) ----------
function addTransaction(p) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(p.month);
  if (!sheet) return { error: 'Sheet not found: ' + p.month };
  invalidateSheet(p.month);
  var values = readSheet(sheet);
  var newDate = p.date ? new Date(p.date + 'T12:00:00') : null;

  // values[] is 0-based; sheet rows are 1-based (values[i] = sheet row i+1)
  var insertRow = 3; // default: first data row (after blank row 1 and headers row 2)
  for (var i = 2; i < values.length; i++) {
    var r    = values[i];
    var desc = String(r[1] || '').trim();
    if (desc === 'Recurring Fixed Expenses') break;
    if (!desc && !r[0] && (r[2] === null || r[2] === '')) break;

    var rowDate = null;
    if (r[0] instanceof Date) rowDate = r[0];
    else if (typeof r[0] === 'number' && r[0] > 40000) rowDate = new Date((r[0]-25569)*86400000);

    if (newDate && rowDate && rowDate > newDate) {
      // Insert BEFORE this row: sheet row = i+1
      insertRow = i + 1;
      break;
    }
    // This row's date <= new date: insert after it, so tentatively place after = i+2
    if (rowDate) insertRow = i + 2;
  }

  // Insert cells in cols A-I only (transaction area).
  // This shifts transaction data down without affecting the right-side
  // tracker columns (L+) which are now in separate sheets anyway.
  // Col J and K are empty buffers; cols A-I cover Date, Desc, Cost,
  // Payment, Disc, Ben, Jenna, and H/I auto-computed formula columns.
  sheet.getRange(insertRow, 1, 1, 9).insertCells(SpreadsheetApp.Dimension.ROWS);
  var dateObj = (p.date && p.date.length >= 8) ? new Date(p.date + 'T12:00:00') : '';
  if (dateObj instanceof Date && isNaN(dateObj.getTime())) dateObj = '';
  sheet.getRange(insertRow, 1, 1, 7).setValues([[
    dateObj, p.description || '', p.cost != null ? p.cost : '',
    p.paymentMethod || '',
    p.discretionary ? 'True' : 'False',
    p.ben   ? 'True' : 'False',
    p.jenna ? 'True' : 'False'
  ]]);
  // Clear H-I in the inserted row so they recalculate from F-G
  sheet.getRange(insertRow, 8, 1, 2).clearContent();
  // Inserted cells inherit no alignment; Ben column (F) is centered by convention
  sheet.getRange(insertRow, 6).setHorizontalAlignment('center');
  SpreadsheetApp.flush();
  return { ok: true, rowIndex: insertRow };
}

// -- Config sheet ----------------------------------------------
// Editable values live in the 'Config' sheet (key | value | notes) so
// they can change without redeploying. The hardcoded vars elsewhere in
// this file remain as DEFAULTS when the sheet or a key is missing.
// Parsed result is cached 5 minutes (edits take effect within that).
// The sheet is created by hand (key | value | notes header row).
var CONFIG_SHEET  = 'Config';
var CFG_CACHE_KEY = 'cfg_v11'; // v11: billDays (plan.gs). v10: checkingFloor/paychecks/plannerNetted/checkingHolds (plan.gs). v9: daycareClosedDays (single closed days move a payment day earlier). v8: rsuRefreshGrowth/rsuRefreshYears (RSU income projection). v7: checkingSeed/checkingSeedMonth (_ledgerCheckingSeed reads cfg). v6: added ledgerCutover (_ledgerCutoverOn reads cfg, not the sheet). v5: added sdgrVol/sdgrRiskFree/equityTaxRate/optionPteDays (equity section). v4: added hsaDeductible/hsaContribLimit/hsaDeductibleResetMonth (v3 hsaReceiptFolder, v2 hsaEstablished) -- bump on every shape change (lesson: stale-shape cache, see INDEX trap)
var _cfgMemo = null;

function cfg() {
  if (_cfgMemo) return _cfgMemo;
  var cache = CacheService.getScriptCache();
  try {
    var hit = cache.get(CFG_CACHE_KEY);
    if (hit) { _cfgMemo = JSON.parse(hit); return _cfgMemo; }
  } catch (e) {}
  var out = _configDefaults();
  var readOk = false;
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG_SHEET);
    if (sheet) {
      var rows = sheet.getDataRange().getValues();
      var raw = {};
      for (var i = 0; i < rows.length; i++) {
        var k = String(rows[i][0] || '').trim().toLowerCase();
        if (!k || k === 'key') continue;
        raw[k] = rows[i][1];
      }
      _applyRawConfig(out, raw);
      readOk = true;
    }
  } catch (e) {}
  _cfgMemo = out;
  // Cache ONLY a real read. A failed read returns the defaults for this request,
  // but caching them would pin ledgerCutover=false (legacy month-sheet reads)
  // and every other default for 5 minutes.
  if (readOk) { try { cache.put(CFG_CACHE_KEY, JSON.stringify(out), 300); } catch (e) {} }
  return out;
}

function _configDefaults() {
  return {
    budget:               BUDGET,
    daycareAmount:        DC_AMOUNT,
    daycareLastPaid:      DC_LAST_PAID,
    daycareClosedMondays: DC_CLOSED_MONDAYS,
    daycareClosedDays:    DC_CLOSED_DAYS,
    daycareFsaAnnual:     DAYCARE_FSA_ANNUAL,
    projectionTarget:     1000000,
    seedMonth:            SEED_MONTH_CONFIG,
    quarterlyExpenses:    QUARTERLY_EXPENSES,
    hsaEstablished:       null,
    hsaReceiptFolder:     null,
    hsaDeductible:        null,   // plan-year deductible $ (null -> tracker hidden)
    hsaContribLimit:      null,   // annual HSA contribution limit $ (null -> gauge hidden)
    hsaDeductibleResetMonth: 1,   // month the deductible resets (1 = Jan; calendar year)
    sdgrVol:              null,   // B-S volatility (fraction); null -> model values hidden, never guessed
    sdgrRiskFree:         0.04,   // B-S risk-free rate (fraction)
    equityTaxRate:        null,   // marginal rate on option spread / RSU income; null -> after-tax hidden
    optionPteDays:        90,     // post-termination exercise window for vested options
    rsuRefreshGrowth:     null,   // yearly growth of projected RSU refresh grants (fraction); null -> no projection, 0 -> flat
    rsuRefreshYears:      5,      // how many future refresh grants to project
    ledgerCutover:        false,  // Config 'ledger_cutover' = TRUE routes reads to the ledger tables
    checkingSeed:         null,   // Config 'checking_seed' ($) -- ledger checking balance anchor
    checkingSeedMonth:    '',     // Config 'checking_seed_month' (YYYY-MM)
    // Free to spend planner (plan.gs). Text keys stay raw here and are parsed there,
    // strictly: an unreadable one shows a setup message instead of a wrong number.
    checkingFloor:        null,   // Config 'checking_floor' ($); null -> planner shows no number
    paychecks:            '',     // Config 'paychecks'      'Name: 6,21; Other: every 14 days from YYYY-MM-DD'
    plannerNetted:        '',     // Config 'planner_netted' 'Student Loans' (paid with money moved in from savings)
    billDays:             '',     // Config 'bill_days'      'Cell Phone: 1' (day of month to pay it, instead of the usual day)
    checkingHolds:        '',     // Config 'checking_holds' 'Venue: 8000' (in checking, already promised)
  };
}

// Rate-like Config value: a fraction (0.6) or a percent (60) -- anything above
// maxFraction is read as a percent. Negative/garbage falls back; zero only
// when allowZero (a 0% tax rate is real, a 0% volatility is not).
function _cfgRate(v, d, maxFraction, allowZero) {
  var n = _cfgNum(v, null);
  if (n == null || n < 0 || (n === 0 && !allowZero)) return d;
  return n > maxFraction ? n / 100 : n;
}

function _cfgNum(v, d) {
  var n = typeof v === 'number' ? v : parseFloat(v);
  return isNaN(n) ? d : n;
}

function _cfgDateStr(v, d) {
  if (v instanceof Date && !isNaN(v.getTime()))
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var s = String(v || '').trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : d;
}

function _parseClosedMondays(v, d) {
  if (v == null || v === '') return d;
  if (v instanceof Date) { var one = _cfgDateStr(v, ''); return one ? [one] : d; }
  var parts = String(v).split(',').map(function(s){ return s.trim(); }).filter(String);
  var ok = parts.filter(function(s){ return /^\d{4}-\d{2}-\d{2}$/.test(s); });
  return ok.length ? ok : d;
}

// Format: 'Water:1,4,7,10; Sewer:2,5,8,11' (1 = January)
function _parseQuarterly(v, d) {
  if (v == null || String(v).trim() === '') return d;
  var entries = String(v).split(';').map(function(s){ return s.trim(); }).filter(String);
  var out = [];
  for (var i = 0; i < entries.length; i++) {
    var ix = entries[i].indexOf(':');
    if (ix < 1) continue;
    var name = entries[i].slice(0, ix).trim();
    var months = entries[i].slice(ix + 1).split(',')
      .map(function(s){ return parseInt(s.trim(), 10); })
      .filter(function(n){ return n >= 1 && n <= 12; });
    if (name && months.length) out.push({ name: name, months: months });
  }
  return out.length ? out : d;
}

function _applyRawConfig(out, raw) {
  if ('budget' in raw)                 out.budget               = _cfgNum(raw['budget'], out.budget);
  if ('daycare_amount' in raw)         out.daycareAmount        = _cfgNum(raw['daycare_amount'], out.daycareAmount);
  if ('daycare_last_paid' in raw)      out.daycareLastPaid      = _cfgDateStr(raw['daycare_last_paid'], out.daycareLastPaid);
  if ('daycare_closed_mondays' in raw) out.daycareClosedMondays = _parseClosedMondays(raw['daycare_closed_mondays'], out.daycareClosedMondays);
  if ('daycare_closed_days' in raw)    out.daycareClosedDays    = _parseClosedMondays(raw['daycare_closed_days'], out.daycareClosedDays); // same YYYY-MM-DD list format
  if ('daycare_fsa_annual' in raw)     out.daycareFsaAnnual     = _cfgNum(raw['daycare_fsa_annual'], out.daycareFsaAnnual);
  if ('projection_target' in raw)      out.projectionTarget     = _cfgNum(raw['projection_target'], out.projectionTarget);
  if ('quarterly_expenses' in raw)     out.quarterlyExpenses    = _parseQuarterly(raw['quarterly_expenses'], out.quarterlyExpenses);
  if ('hsa_established' in raw)         out.hsaEstablished       = _cfgDateStr(raw['hsa_established'], out.hsaEstablished);
  if ('hsa_receipt_folder' in raw)      out.hsaReceiptFolder     = String(raw['hsa_receipt_folder'] || '').trim() || null;
  if ('hsa_deductible' in raw)         out.hsaDeductible        = _cfgNum(raw['hsa_deductible'], out.hsaDeductible);
  if ('hsa_contrib_limit' in raw)      out.hsaContribLimit      = _cfgNum(raw['hsa_contrib_limit'], out.hsaContribLimit);
  if ('hsa_deductible_reset_month' in raw) {
    var rm = parseInt(raw['hsa_deductible_reset_month'], 10);
    if (rm >= 1 && rm <= 12) out.hsaDeductibleResetMonth = rm;
  }
  if ('sdgr_vol' in raw)               out.sdgrVol              = _cfgRate(raw['sdgr_vol'], out.sdgrVol, 3, false);
  if ('sdgr_risk_free' in raw)         out.sdgrRiskFree         = _cfgRate(raw['sdgr_risk_free'], out.sdgrRiskFree, 1, true);
  if ('equity_tax_rate' in raw)        out.equityTaxRate        = _cfgRate(raw['equity_tax_rate'], out.equityTaxRate, 1, true);
  if ('option_pte_days' in raw) {
    var pd = parseInt(raw['option_pte_days'], 10);
    if (pd > 0) out.optionPteDays = pd;
  }
  if ('rsu_refresh_growth' in raw)     out.rsuRefreshGrowth     = _cfgRate(raw['rsu_refresh_growth'], out.rsuRefreshGrowth, 1, true);
  if ('rsu_refresh_years' in raw) {
    var ry = parseInt(raw['rsu_refresh_years'], 10);
    if (ry >= 0 && ry <= 20) out.rsuRefreshYears = ry;
  }
  if ('checking_seed' in raw)          out.checkingSeed         = _ln(raw['checking_seed']);
  if ('checking_seed_month' in raw)    out.checkingSeedMonth    = _lmonth(raw['checking_seed_month']);
  if ('checking_floor' in raw)         out.checkingFloor        = _ln(raw['checking_floor']);
  if ('paychecks' in raw)              out.paychecks            = String(raw['paychecks']).trim();
  if ('planner_netted' in raw)         out.plannerNetted        = String(raw['planner_netted']).trim();
  if ('bill_days' in raw)              out.billDays             = String(raw['bill_days']).trim();
  if ('checking_holds' in raw)         out.checkingHolds        = String(raw['checking_holds']).trim();
  if ('ledger_cutover' in raw)         out.ledgerCutover        = String(raw['ledger_cutover']).trim().toUpperCase() === 'TRUE';
  if ('seed_month' in raw) {
    var sm = raw['seed_month'];
    if (sm instanceof Date && !isNaN(sm.getTime()))
      out.seedMonth = Utilities.formatDate(sm, Session.getScriptTimeZone(), 'MMMM yyyy');
    else if (String(sm).trim())
      out.seedMonth = String(sm).trim();
  }
}

function invalidateConfigCache() {
  _cfgMemo = null;
  try { CacheService.getScriptCache().remove(CFG_CACHE_KEY); } catch (e) {}
}

// -- GET: dashboard configuration ------------------------------
// Single source of truth for all values that would otherwise be
// hardcoded in both the dashboard and Apps Script.
// Add this to getAllData so the dashboard always has current config.
function getConfig() {
  var c = cfg();
  return {
    budget:           c.budget,
    daycareAmount:    c.daycareAmount,
    daycareLastPaid:  c.daycareLastPaid,
    daycareClosedMondays: c.daycareClosedMondays,
    daycareClosedDays: c.daycareClosedDays || [],
    daycareFsaAnnual: c.daycareFsaAnnual,
    projectionTarget: c.projectionTarget,
    cards: CARD_DEFS.map(function(d) {
      return {
        // sheetKey = name used in sheet (e.g. 'Citi', 'Wells Fargo')
        // displayName and pm are the same as sheetKey unless overridden here
        sheetKey:    d.name,
        pm:          CARD_PM_MAP[d.name] || d.name,
        displayName: CARD_DISPLAY_MAP[d.name] || d.name,
        limit:       d.limit,
        due:         d.due,
      };
    }),
    pmOptions: ['', 'AMEX', 'Costco', 'Wells Fargo', 'Prime', 'United', "Lowe's", 'Checking', 'Gift Card'],
    quarterlyExpenses: c.quarterlyExpenses,
  };
}

// Maps sheetKey -> payment method label (as it appears in transaction col D)
// Only needed when the PM label differs from the sheetKey
var CARD_PM_MAP = {
  'Citi':       'Costco',
  'Prime Visa': 'Prime',
};

// Maps sheetKey -> full display name shown in the dashboard UI
var CARD_DISPLAY_MAP = {
  'Wells Fargo': 'Wells Fargo Active Cash',
  'Citi':        'Citi Costco Visa',
  'AMEX':        'AMEX Blue Cash',
  'Prime Visa':  'Amazon Prime Visa',
  "Lowe's":      "Lowe's Advantage",
  'United':      'United Explorer',
};

// Daycare config -- update here when schedule changes, redeploy once
var DC_AMOUNT          = 2380;
var DC_LAST_PAID       = '2026-04-10';
var DC_CLOSED_MONDAYS  = ['2026-06-29', '2026-12-28'];
var DC_CLOSED_DAYS     = []; // single closed weekdays (holidays), YYYY-MM-DD


// Flat table layout -- one row per card, no scanning for section starts.
// Columns: A=Card, B=Limit, C=Balance, D=LastPaymentDate, E=LastPaymentAmt, F=Utilization%, G=Due
//
// Row 1: header
// Rows 2-8: one row per card (same order as CARD_DEFS)
// Row 10: total balance / total limit

// -- CARD TRACKERS CONSTANTS -----------------------------------
// Defined here (before the helper functions that use them)
var CT_HEADER_ROW  = 1;  // header row number
var CT_FIRST_ROW   = 2;  // first card row
var CT_COL_CARD    = 1;  // A: card name
var CT_COL_LIMIT   = 2;  // B: credit limit
var CT_COL_BALANCE = 3;  // C: computed balance (written by getCardBalances)
var CT_COL_DATE    = 4;  // D: last payment date
var CT_COL_PAYMENT = 5;  // E: last payment amount
var CT_COL_UTIL    = 6;  // F: utilization %
var CT_COL_DUE     = 7;  // G: payment due date
var CT_COL_SEED    = 8;  // H: seed balance at start of tracking period
// Statement closing DAY of month (1-31) = the issuer's 'statement date', entered
// by hand. Located by HEADER (row 1 cell exactly 'Statement Date', case-
// insensitive; currently col I), never by position: a positional read of the
// old 'Statement Balance' column (removed 2026-12) parsed a $12.40 balance as
// close day 12. No header => null.
// Values must be the CLOSING day, not the due day (col G) -- they differ by ~3 wks.
var CT_CLOSE_HEADER = /^\s*statement\s*date\s*$/i;

var CP_COL_DATE    = 1;  // A: payment date
var CP_COL_CARD    = 2;  // B: card name
var CP_COL_AMOUNT  = 3;  // C: payment amount (negative)
var CP_COL_MONTH   = 4;  // D: month sheet name

// -- CARD BALANCE HELPERS -------------------------------------

// Build reverse map: PM label -> sheetKey
// e.g. 'Costco' -> 'Citi', 'Prime' -> 'Prime Visa', 'AMEX' -> 'AMEX'
function _pmToSheetKey(pm) {
  if (!pm) return null;
  var pmTrimmed = pm.trim();
  var pmLower   = pmTrimmed.toLowerCase();
  // Check reverse of CARD_PM_MAP (case-insensitive)
  var keys = Object.keys(CARD_PM_MAP);
  for (var i = 0; i < keys.length; i++) {
    if (CARD_PM_MAP[keys[i]].toLowerCase() === pmLower) return keys[i];
  }
  // Direct match against CARD_DEFS names (case-insensitive)
  for (var i = 0; i < CARD_DEFS.length; i++) {
    if (CARD_DEFS[i].name.toLowerCase() === pmLower) return CARD_DEFS[i].name;
  }
  return null; // not a card (Checking, Gift Card, etc.)
}

// Expenses that only appear in certain months -- show no checkbox when not due
// Format: { name: 'Water', months: [1, 4, 7, 10] } (month numbers, 1=Jan)
var QUARTERLY_EXPENSES = [
  { name: 'Water', months: [1, 4, 7, 10] },
];
var CARD_TRACKERS_SHEET  = 'Card Trackers';
var CARD_PAYMENTS_SHEET  = 'Card Payments';

var CARD_DEFS = [
  { name: 'United',      limit: 14800,  due: '8th'  },
  { name: 'Prime Visa',  limit: 29800,  due: '12th' },
  { name: 'AMEX',        limit: 40700,  due: '19th' },
  { name: 'Citi',        limit: 14000,  due: '28th' },
  { name: 'Wells Fargo', limit: 18800,  due: '22nd' },
  { name: "Lowe's",      limit: 35000,  due: '5th'  },
];

var CT_TOTAL_ROW = CT_FIRST_ROW + CARD_DEFS.length + 1; // blank row then totals

// Append a single payment to the Card Payments history sheet
function _appendCardPayment(cardName, dateObj, amount, month) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cp = ss.getSheetByName(CARD_PAYMENTS_SHEET);
  if (!cp) return; // sheet not created yet -- silently skip
  invalidateSheet(CARD_PAYMENTS_SHEET);
  var lastRow = Math.max(cp.getLastRow(), 1);
  var newRow  = lastRow + 1;
  cp.getRange(newRow, CP_COL_DATE  ).setValue(dateObj);
  cp.getRange(newRow, CP_COL_CARD  ).setValue(cardName);
  cp.getRange(newRow, CP_COL_AMOUNT).setValue(amount);
  cp.getRange(newRow, CP_COL_MONTH ).setValue(month + ''); // force string
  cp.getRange(newRow, CP_COL_DATE,   1, 1).setNumberFormat('yyyy-mm-dd');
  cp.getRange(newRow, CP_COL_AMOUNT, 1, 1).setNumberFormat('$#,##0.00');
  cp.getRange(newRow, CP_COL_MONTH,  1, 1).setNumberFormat('@'); // plain text
}

// -- GET: card balances -- reads flat table from Card Trackers --
function getCardBalances() {
  // Try cache first (5-minute TTL)
  var cache = CacheService.getScriptCache();
  try {
    var cached = cache.get(CARD_CACHE_KEY);
    if (cached) return JSON.parse(cached);
  } catch(e) {}

  var result = _computeCardBalances();

  // Write to cache
  try { cache.put(CARD_CACHE_KEY, JSON.stringify(result), CARD_CACHE_TTL); } catch(e) {}
  if (_perfCardT) result._t = _perfCardT; // after the put: cached copies never carry stale timings
  return result;
}

function invalidateCardBalanceCache() {
  try { CacheService.getScriptCache().remove(CARD_CACHE_KEY); } catch(e) {}
}

function _computeCardBalances() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var _ct = _perfLaps(); // UX_SPEC 1B: where the post-save recompute spends its time

  // -- Step 1: Read Card Trackers for metadata and seed balances
  var ctSheet = ss.getSheetByName(CARD_TRACKERS_SHEET);
  var ctMeta  = {};
  if (ctSheet) {
    var ctVals = ctSheet.getDataRange().getValues();
    var closeCol = -1;   // 0-based; -1 => no 'Statement Date' header => all null
    (ctVals[0] || []).forEach(function(h, j) {
      if (closeCol < 0 && CT_CLOSE_HEADER.test(String(h || ''))) closeCol = j;
    });
    for (var i = 1; i < ctVals.length; i++) {
      var name = String(ctVals[i][CT_COL_CARD-1]||'').trim();
      if (!name || name === 'TOTAL') continue;
      var lastDate = ctVals[i][CT_COL_DATE-1];
      var seed     = ctVals[i][CT_COL_SEED-1];
      ctMeta[name] = {
        limit:             typeof ctVals[i][CT_COL_LIMIT-1]   === 'number' ? ctVals[i][CT_COL_LIMIT-1]   : null,
        due:               ctVals[i][CT_COL_DUE-1]            || null,
        lastPaymentDate:   lastDate instanceof Date ? lastDate : (lastDate ? new Date(lastDate) : null),
        lastPaymentAmount: typeof ctVals[i][CT_COL_PAYMENT-1] === 'number' ? Math.round(ctVals[i][CT_COL_PAYMENT-1]*100)/100 : null,
        seed:              typeof seed === 'number' ? seed : (parseFloat(seed) || 0),
        // Statement closing day of month. NOT derivable from the due date --
        // grace periods vary by issuer (and by card within an issuer), so a
        // guessed close date would produce a confidently wrong statement
        // balance. Blank 'Statement Date' cell => statement balance reported as null.
        // Strict: a whole number 1-31 only. parseInt would accept 12.4 or
        // '12th'; a Date-formatted cell (1/12/1900) is rejected, not coerced.
        closeDay:          closeCol < 0 ? null : (function(v){
          var d = (typeof v === 'number') ? v
                : (/^\s*\d{1,2}\s*$/.test(String(v)) ? Number(v) : NaN);
          return (Number.isInteger(d) && d >= 1 && d <= 31) ? d : null;
        })(ctVals[i][closeCol]),
      };
    }
  }

  _perfLap(_ct, 'trackers');

  // -- Step 2: Build PM -> sheetKey map
  var pmToKey = {};
  CARD_DEFS.forEach(function(def) {
    var pm = CARD_PM_MAP[def.name] || def.name;
    pmToKey[pm]       = def.name;
    pmToKey[def.name] = def.name;
  });

  // -- Step 3: Initialise balances from seed
  var balances = {};
  CARD_DEFS.forEach(function(def) {
    balances[def.name] = (ctMeta[def.name] ? ctMeta[def.name].seed : 0) || 0;
  });

  // -- Step 4: Add all transaction charges from Jan 2025 onwards
  // (December 2024 is excluded because the seed balance already includes those charges)
  var SEED_MONTH = cfg().seedMonth; // earliest month sheet to scan (Config sheet: seed_month)
  var useLedger = _ledgerCutoverOn();
  if (useLedger) {
    // Ledger path: steps 4-7 collapse into one pass over Txns + Fixed Log.
    // Transfers carry method 'Checking' (no card key) and skip naturally.
    var seedMk = _ledgerMonthKey(SEED_MONTH);
    var ltr = readSheet(LEDGER_TXNS) || [[]];
    for (var li = 1; li < ltr.length; li++) {
      var lmk = _lmonth(ltr[li][2]) || _lmonth(ltr[li][1]);
      if (!lmk || lmk === seedMk) continue;
      var lamt = _ln(ltr[li][4]);
      var lkey = pmToKey[String(ltr[li][5] || '').trim()];
      if (lamt === null || !lkey || balances[lkey] === undefined) continue;
      balances[lkey] += lamt;
    }
    var lfr = readSheet(LEDGER_FIXED) || [[]];
    for (li = 1; li < lfr.length; li++) {
      lmk = _lmonth(lfr[li][1]);
      if (!lmk || lmk === seedMk) continue;
      var lsrc = String(lfr[li][3] || '').trim();
      if (!lsrc || lsrc === 'Checking') continue;
      if (!_lb(lfr[li][5])) continue; // only paid rows have hit the card
      lamt = _ln(lfr[li][4]);
      lkey = pmToKey[lsrc];
      if (lamt === null || !lkey || balances[lkey] === undefined) continue;
      balances[lkey] += lamt;
    }
  }
  _perfLap(_ct, 'charges');
  var monthNames = useLedger ? [] : getMonthlySheetNames();
  monthNames.forEach(function(monthName) {
    if (monthName === SEED_MONTH) return; // skip -- already in seed
    var vals = readSheet(monthName);
    if (!vals) return;
    // Find end of transaction section (same logic as getTransactions)
    var txnEnd = vals.length;
    var SECT = ['Recurring Fixed Expenses','Actual Recurring Variable Expenses',
      'Total Expenses','Total One-time Expenses','Total Discretionary expenses',
      'Total Non-Descretionary One-time','Total Non-Discretionary One-time',
      'Budget','Deficit/Surplus','Income','Net for month','Discretionary',
      'Ben Discretionary','Jenna Discretionary','Estimated Recurring Variable Expenses',
      'Deposits/Withdrawals','Totals','Total Estimated Expenses','Total Recurring Fixed Expenses'];
    for (var si = 2; si < vals.length; si++) {
      var lbl = String(vals[si][1]||'').trim();
      if (SECT.indexOf(lbl) >= 0 || lbl === 'Activity 2' || lbl === 'Mileage Plus') {
        txnEnd = si;
        break;
      }
    }
    for (var i = 2; i < txnEnd; i++) {
      var dateVal = vals[i][0];
      var pm      = String(vals[i][3]||'').trim();
      var cost    = parseFloat(vals[i][2]);
      if (!dateVal || !pm || isNaN(cost)) continue;
      // Validate it's a real transaction row (disc col is a boolean-like value)
      var disc    = vals[i][4];
      var discStr = disc === true ? 'true' : disc === false ? 'false' : String(disc||'').toLowerCase();
      if (discStr !== 'true' && discStr !== 'false') continue;
      var key = pmToKey[pm];
      if (!key || balances[key] === undefined) continue;
      balances[key] += cost;
    }
  });
  monthNames.forEach(function(monthName) {
    if (monthName === SEED_MONTH) return; // skip -- already in seed
    var vals = readSheet(monthName);
    if (!vals) return;
    var inGroc = false;
    for (var i = 0; i < vals.length; i++) {
      var l = String(vals[i][11]||'').trim();
      var m = String(vals[i][12]||'').trim();
      if (l === 'Date' && (m === 'Store' || m === 'Grocery' || m === 'Groceries')) { inGroc = true; continue; }
      if (!inGroc) continue;
      if (m.match(/United|AMEX|Citi|Wells|Prime|Discover|Lowe/i) || m === 'Total') break;
      var isDate = vals[i][11] instanceof Date || (typeof vals[i][11] === 'number' && vals[i][11] > 40000);
      if (!isDate) continue;
      var grocCost = parseFloat(vals[i][13]);
      var grocPm   = String(vals[i][14]||'').trim();
      if (isNaN(grocCost) || !grocPm) continue;
      var grocKey = pmToKey[grocPm];
      if (!grocKey || balances[grocKey] === undefined) continue;
      balances[grocKey] += grocCost;
    }
  });

  // -- Step 6: Add gas tracker charges from Jan 2025 onwards
  monthNames.forEach(function(monthName) {
    if (monthName === SEED_MONTH) return; // skip -- already in seed
    var vals = readSheet(monthName);
    if (!vals) return;
    var inGas = false;
    for (var i = 0; i < vals.length; i++) {
      var l = String(vals[i][11]||'').trim();
      if (l === 'Gas') { inGas = true; continue; }
      if (!inGas) continue;
      if (l.match(/United|AMEX|Citi|Wells|Prime|Discover|Lowe/i) || l === 'Total') break;
      var isDate = vals[i][11] instanceof Date || (typeof vals[i][11] === 'number' && vals[i][11] > 40000);
      if (!isDate) continue;
      var gasCost = parseFloat(vals[i][12]);
      var gasPm   = String(vals[i][13]||'').trim();
      if (isNaN(gasCost) || !gasPm) continue;
      var gasKey = pmToKey[gasPm];
      if (!gasKey || balances[gasKey] === undefined) continue;
      balances[gasKey] += gasCost;
    }
  });

  // -- Step 7: Add fixed expense charges per card across all months
  monthNames.forEach(function(monthName) {
    if (monthName === SEED_MONTH) return;
    var vals = readSheet(monthName);
    if (!vals) return;
    // Find fixed expenses header: col A='Source', col B='Recurring Fixed Expenses'
    var fixedStart = -1;
    for (var i = 0; i < vals.length; i++) {
      if (String(vals[i][0]||'').trim() === 'Source' &&
          String(vals[i][1]||'').trim().indexOf('Recurring Fixed') >= 0) {
        fixedStart = i + 1; break;
      }
    }
    if (fixedStart < 0) return;
    var curSource = '';
    for (var i = fixedStart; i < Math.min(fixedStart + 60, vals.length); i++) {
      var colA = String(vals[i][0]||'').trim();
      var colB = String(vals[i][1]||'').trim();
      var colC = parseFloat(vals[i][2]);
      // New source group
      if (colA) curSource = colA;
      // Stop at section markers
      if (colB === 'Actual Recurring Variable Expenses' || colB === 'Totals' ||
          colB === 'Total Recurring Fixed Expenses' || colB === 'Total Estimated Expenses') break;
      // Skip non-card sources and rows without a cost
      if (!curSource || curSource === 'Checking' || isNaN(colC) || !colB) continue;
      var key = pmToKey[curSource];
      if (!key || balances[key] === undefined) continue;
      // Only count if actually paid (col D = 'True' or a date in col E)
      var paid = vals[i][3];
      var paidDate = vals[i][4];
      var isPaid = paid === true || String(paid||'').toLowerCase() === 'true' || paidDate instanceof Date;
      if (!isPaid) continue;
      balances[key] += colC;
    }
  });

  _perfLap(_ct, 'legacyMonths');

  // -- Step 8: Subtract all payments from Card Payments sheet
  var cp = ss.getSheetByName(CARD_PAYMENTS_SHEET);
  if (cp) {
    var cpVals = cp.getDataRange().getValues();
    var pmCounts = {}, pmTotals = {};
    for (var i = 1; i < cpVals.length; i++) {
      var cardName = String(cpVals[i][CP_COL_CARD-1]||'').trim();
      var amount   = typeof cpVals[i][CP_COL_AMOUNT-1] === 'number'
                     ? cpVals[i][CP_COL_AMOUNT-1] : parseFloat(cpVals[i][CP_COL_AMOUNT-1]);
      if (!cardName || isNaN(amount)) continue;
      var month = String(cpVals[i][CP_COL_MONTH-1]||'');
      if (month.indexOf('_TEST_') >= 0) continue;
      if (month === SEED_MONTH) continue;
      if (balances[cardName] === undefined) continue;
      pmCounts[cardName] = (pmCounts[cardName] || 0) + 1;
      pmTotals[cardName] = Math.round(((pmTotals[cardName] || 0) + amount) * 100) / 100;
      balances[cardName] += amount;
    }
  }

  _perfLap(_ct, 'payments');

  // -- Step 9: Write computed balances back to Card Trackers col C
  // Reuses the Step 1 read (nothing in this request has written the sheet
  // since), skips the write entirely when no balance changed, and writes a
  // contiguous run of card rows in ONE setValues. Rows outside the run (a
  // retired card's row, the TOTAL row and its formula) are never touched.
  if (ctSheet) {
    var ctVals2 = ctVals || ctSheet.getDataRange().getValues();
    var wb = [], wbChanged = false;
    for (var i = 1; i < ctVals2.length; i++) {
      var name = String(ctVals2[i][CT_COL_CARD-1]||'').trim();
      if (!name || name === 'TOTAL' || balances[name] === undefined) continue;
      var cur = ctVals2[i][CT_COL_BALANCE-1];
      if (typeof cur !== 'number' || Math.abs(cur - balances[name]) > 0.0049) wbChanged = true;
      wb.push({ row: i + 1, val: balances[name] });
    }
    if (wbChanged && wb.length) {
      var contiguous = (wb[wb.length - 1].row - wb[0].row) === (wb.length - 1);
      if (contiguous) {
        ctSheet.getRange(wb[0].row, CT_COL_BALANCE, wb.length, 1)
          .setValues(wb.map(function(w) { return [w.val]; }));
      } else {
        wb.forEach(function(w) { ctSheet.getRange(w.row, CT_COL_BALANCE).setValue(w.val); });
      }
    }
    invalidateSheet(CARD_TRACKERS_SHEET);
  }
  _perfLap(_ct, 'writeback');

  // -- Step 10: Build response
  // Statement balances: derived by rolling the CURRENT balance backwards over
  // everything dated after the last statement close, so the two figures are
  // consistent by construction and can never drift apart.
  var cardEvents = useLedger ? _cardDatedEvents(pmToKey) : null;
  var stmts = _cardStatementBalances(balances, ctMeta, pmToKey, cardEvents);
  // Total balance over time, computed from the ledger (replaces the
  // hand-logged Credit sheet for the Accounts chart/tile). Ledger only.
  var balHistory = useLedger ? _cardBalanceHistory(balances, cardEvents, SEED_MONTH) : null;
  _perfLap(_ct, 'statements');

  // Pending (review) flags from Txns col L, by payment method -> card key.
  var pendByKey = {}, checkingPending = { count: 0, total: 0 };
  if (useLedger) {
    var pbm = _ledgerPendingByMethod();
    for (var pmLabel in pbm) {
      if (pmLabel === 'Checking') { checkingPending = pbm[pmLabel]; continue; }
      var pk = pmToKey[pmLabel];
      if (!pk) continue;
      if (!pendByKey[pk]) pendByKey[pk] = { count: 0, total: 0 };
      pendByKey[pk].count += pbm[pmLabel].count;
      pendByKey[pk].total = Math.round((pendByKey[pk].total + pbm[pmLabel].total) * 100) / 100;
    }
  }

  _perfLap(_ct, 'pending');

  var cards = {};
  CARD_DEFS.forEach(function(def) {
    var meta = ctMeta[def.name] || {};
    var st   = stmts[def.name] || {};
    var pend = pendByKey[def.name] || { count: 0, total: 0 };
    cards[def.name] = {
      pendingCount: pend.count,
      pendingTotal: pend.total,
      balance:     Math.round((balances[def.name] || 0) * 100) / 100,
      limit:       meta.limit        || null,
      seed:        meta.seed         || 0,
      lastDate:    meta.lastPaymentDate
                   ? meta.lastPaymentDate.toISOString().split('T')[0] : null,
      lastPayment: meta.lastPaymentAmount || null,
      closeDay:        meta.closeDay != null ? meta.closeDay : null,
      statementDate:   st.closeDate || null,
      dueDate:         st.dueDate || null,     // '' when col G can't be parsed
      statementBalance: st.statement != null ? st.statement : null,
      remainingStatement: st.remaining != null ? st.remaining : null,
      paidSinceClose:  st.paidSinceClose != null ? st.paidSinceClose : null,
      sinceStatement:  st.sinceClose != null ? st.sinceClose : null,
      statementNote:   st.note || null,
    };
  });

  var totalBalance = 0, totalLimit = 0;
  Object.keys(cards).forEach(function(k) {
    totalBalance += cards[k].balance || 0;
    totalLimit   += cards[k].limit   || 0;
  });

  // Checking balance: ledger-computed post-cutover, month sheet before
  var checkingBalance = null, checkingBalanceAlt = null;
  var checkingSrc = monthNames.length ? monthNames[0] : null;
  if (_ledgerCutoverOn()) {
    var lcb = ledgerCheckingBalance();
    if (!lcb.error) { checkingBalance = lcb.balance; checkingSrc = 'Ledger (since ' + lcb.since + ')'; }
    else checkingSrc = lcb.error;
  } else if (monthNames.length) {
    var mSheet = ss.getSheetByName(monthNames[0]);
    var mVals  = mSheet ? readSheet(mSheet) : [];
    for (var i = 0; i < mVals.length; i++) {
      if (String(mVals[i][1]||'').trim() === 'Current Checking Account Balance') {
        var v1 = mVals[i][2], v2 = i+1 < mVals.length ? mVals[i+1][2] : null;
        checkingBalance    = typeof v1==='number' ? Math.round(v1*100)/100 : null;
        checkingBalanceAlt = typeof v2==='number' ? Math.round(v2*100)/100 : null;
        break;
      }
    }
  }

  _perfLap(_ct, 'checking');

  var out = {
    month:             CARD_TRACKERS_SHEET,
    usingCardTrackers: true,
    cards:             cards,
    totalBalance:      Math.round(totalBalance*100)/100,
    totalLimit:        totalLimit,
    checkingBalance:   checkingBalance,
    checkingBalanceAlt:checkingBalanceAlt,
    checkingSource:    checkingSrc,
    checkingPending:   checkingPending,
    history:           balHistory,       // {points:[{date,balance}], from, unplaced} or null
    daycare:           _daycareRows(readSheet(LEDGER_FIXED), cfg().daycareLastPaid), // {paid,open} or null
  };
  // Free to spend (plan.gs): built from this result, so it can't disagree with the
  // tiles and it rides on `all`, `cardBalances` and every `fresh` envelope.
  if (useLedger) out.plan = (typeof _planAttach === 'function')
    ? _planAttach(out, ctMeta, cardEvents)
    : { error: 'plan.gs is missing from the Apps Script project' };
  _perfLap(_ct, 'plan');
  _perfCardT = _perfLapsDone(_ct);
  return out;
}

// Daycare rows of the Fixed Log, for the Accounts tile: the ledger is the only
// record of what was paid, the Config schedule only says when payments fall due.
// Lives in this payload because every Fixed Log write already returns it fresh.
// Only months from the anchor (Config daycare_last_paid) on. Pure: takes values().
// Exact name match, so 'Daycare Reimbursement' is never counted as a payment.
function _daycareRows(rows, anchor) {
  if (!rows || !rows.length || !_ledgerCutoverOn()) return null;
  var from = String(anchor || '').slice(0, 7), paid = [], open = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i], mk = _lmonth(r[1]), amt = _ln(r[4]);
    if (String(r[2] || '').trim() !== 'Daycare' || !mk || mk < from || !(amt > 0)) continue;
    var row = { id: parseInt(r[0], 10), month: mk, amount: amt };
    if (_lb(r[5])) { row.date = _ldate(r[6]); paid.push(row); } else open.push(row);
  }
  var byMonth = function (a, b) { return a.month < b.month ? -1 : a.month > b.month ? 1 : a.id - b.id; };
  paid.sort(byMonth); open.sort(byMonth);
  return { paid: paid, open: open };
}

// -- POST: update seed balance for a card ---------------------
function setSeedBalance(p) {
  var ct = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CARD_TRACKERS_SHEET);
  if (!ct) return { error: 'Card Trackers not found' };
  var cardName = (p.cardName || '').trim();
  var seed     = parseFloat(p.seed);
  if (!cardName) return { error: 'cardName required' };
  if (isNaN(seed)) return { error: 'Invalid seed value' };
  var vals = ct.getDataRange().getValues();
  for (var i = 1; i < vals.length; i++) {
    if (String(vals[i][CT_COL_CARD-1]||'').trim() === cardName) {
      ct.getRange(i + 1, CT_COL_SEED).setValue(seed);
      invalidateSheet(CARD_TRACKERS_SHEET);
      SpreadsheetApp.flush();
      return { ok: true, cardName: cardName, seed: seed };
    }
  }
  return { error: 'Card not found: ' + cardName };
}

// -- POST: record a card payment -- updates flat row in Card Trackers --
function makeCardPayment(p) {
  var ss       = SpreadsheetApp.getActiveSpreadsheet();
  var cardName = (p.cardName || '').trim();
  var amount   = Math.abs(parseFloat(p.amount));
  var dateObj  = p.date ? new Date(p.date + 'T12:00:00') : new Date();
  if (isNaN(amount) || amount <= 0) return { error: 'Invalid payment amount' };

  var sheet = ss.getSheetByName(CARD_TRACKERS_SHEET);
  if (!sheet) {
    // Fall back to month sheet if Card Trackers not migrated yet
    return _makeCardPaymentLegacy(p);
  }
  invalidateSheet(CARD_TRACKERS_SHEET);

  // Find the card's row in the flat table
  var values = readSheet(sheet);
  var cardRow = -1;
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][CT_COL_CARD-1]||'').trim() === cardName) { cardRow = i+1; break; }
  }
  if (cardRow < 0) return { error: 'Card "' + cardName + '" not found in Card Trackers' };

  // Update balance: subtract payment from current balance
  var curBal = values[cardRow-1][CT_COL_BALANCE-1];
  curBal = typeof curBal === 'number' ? curBal : parseFloat(curBal) || 0;
  var newBal = Math.round((curBal - amount) * 100) / 100;

  sheet.getRange(cardRow, CT_COL_BALANCE).setValue(newBal);
  sheet.getRange(cardRow, CT_COL_DATE   ).setValue(dateObj);
  sheet.getRange(cardRow, CT_COL_PAYMENT).setValue(-amount);

  // Append to Card Payments history log
  _appendCardPayment(cardName, dateObj, -amount, p.month || '');

  return { ok: true, card: cardName, newBalance: newBal, row: cardRow };
}

// -- POST: void the most recent payment for a card -------------
// Finds the last row in Card Payments for this card, deletes it,
// and reverses the balance in Card Trackers.
function voidLastPayment(p) {
  var ss       = SpreadsheetApp.getActiveSpreadsheet();
  var cardName = (p.cardName || '').trim();
  if (!cardName) return { error: 'cardName required' };

  // Find the last payment row for this card in Card Payments
  var cp = ss.getSheetByName(CARD_PAYMENTS_SHEET);
  if (!cp) return { error: 'Card Payments sheet not found' };

  var cpVals  = cp.getDataRange().getValues();
  var lastRow = -1;
  var lastAmt = null;
  for (var i = cpVals.length - 1; i >= 1; i--) {
    if (String(cpVals[i][CP_COL_CARD-1]||'').trim() === cardName) {
      lastRow = i + 1; // 1-based sheet row
      lastAmt = typeof cpVals[i][CP_COL_AMOUNT-1] === 'number'
                ? cpVals[i][CP_COL_AMOUNT-1]
                : parseFloat(cpVals[i][CP_COL_AMOUNT-1]);
      break;
    }
  }
  if (lastRow < 0) return { error: 'No payments found for ' + cardName };
  if (isNaN(lastAmt)) return { error: 'Could not read payment amount from row ' + lastRow };

  // Delete that row from Card Payments
  cp.deleteRow(lastRow);
  invalidateSheet(CARD_PAYMENTS_SHEET);

  // Reverse the balance in Card Trackers (add back the absolute amount)
  var ct = ss.getSheetByName(CARD_TRACKERS_SHEET);
  if (!ct) return { error: 'Card Trackers sheet not found' };
  invalidateSheet(CARD_TRACKERS_SHEET);

  var ctVals = readSheet(ct);
  for (var i = 1; i < ctVals.length; i++) {
    if (String(ctVals[i][CT_COL_CARD-1]||'').trim() === cardName) {
      var cardRow = i + 1;
      var curBal  = typeof ctVals[i][CT_COL_BALANCE-1] === 'number'
                    ? ctVals[i][CT_COL_BALANCE-1]
                    : parseFloat(ctVals[i][CT_COL_BALANCE-1]) || 0;
      // lastAmt is negative (payment), so subtracting it adds back to balance
      var newBal = Math.round((curBal - lastAmt) * 100) / 100;
      ct.getRange(cardRow, CT_COL_BALANCE).setValue(newBal);

      // Find the new last payment for this card (to update cols D and E)
      var newLastRow = -1, newLastDate = null, newLastAmt = null;
      var cpVals2 = cp.getDataRange().getValues();
      for (var j = cpVals2.length - 1; j >= 1; j--) {
        if (String(cpVals2[j][CP_COL_CARD-1]||'').trim() === cardName) {
          newLastRow  = j + 1;
          newLastDate = cpVals2[j][CP_COL_DATE-1];
          newLastAmt  = cpVals2[j][CP_COL_AMOUNT-1];
          break;
        }
      }
      ct.getRange(cardRow, CT_COL_DATE   ).setValue(newLastDate || '');
      ct.getRange(cardRow, CT_COL_PAYMENT).setValue(newLastAmt  || '');

      SpreadsheetApp.flush();
      return { ok: true, card: cardName, voidedAmount: lastAmt, newBalance: newBal };
    }
  }
  return { error: 'Card "' + cardName + '" not found in Card Trackers' };
}


function _makeCardPaymentLegacy(p) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(p.month);
  if (!sheet) return { error: 'Sheet not found: ' + p.month };
  invalidateSheet(p.month);

  var values   = readSheet(sheet);
  var cardName = (p.cardName || '').trim();
  var amount   = Math.abs(parseFloat(p.amount));
  var dateObj  = p.date ? new Date(p.date + 'T12:00:00') : new Date();
  var KNOWN    = CARD_DEFS.map(function(d){ return d.name; });
  var inCard   = false, chargesRow = -1, totalRow = -1;

  for (var i = 0; i < values.length; i++) {
    var l = String(values[i][11]||'').trim();
    var n = String(values[i][13]||'').trim();
    if (!inCard && l===cardName && n==='Amounts') { inCard=true; continue; }
    if (inCard) {
      if (l==='Charges') { chargesRow=i+1; continue; }
      if (l==='Total')   { totalRow=i+1; break; }
      if (KNOWN.indexOf(l)>=0 && n==='Amounts') break;
    }
  }
  if (totalRow<0) return { error: 'Card section "'+cardName+'" not found in '+p.month };

  var insertRow = (chargesRow>0?chargesRow:totalRow-1)+1;
  for (var i=(chargesRow>0?chargesRow:0); i<totalRow-1; i++) {
    if (String(values[i][11]||'').trim()==='Payment') insertRow=i+2;
  }
  sheet.getRange(insertRow,12,1,5).insertCells(SpreadsheetApp.Dimension.ROWS);
  sheet.getRange(insertRow,12).setValue('Payment');
  sheet.getRange(insertRow,13).setValue(dateObj);
  sheet.getRange(insertRow,14).setValue(-amount);

  var newTotalRow = totalRow+1;
  var formula = sheet.getRange(newTotalRow,14).getFormula();
  var m = formula.match(/SUM\(N(\d+):N(\d+)\)/i);
  if (m && parseInt(m[2])<insertRow) {
    sheet.getRange(newTotalRow,14).setFormula(
      formula.replace(/SUM\(N\d+:N\d+\)/i,'SUM(N'+m[1]+':N'+insertRow+')')
    );
  }
  return { ok:true, card:cardName, amount:-amount, row:insertRow };
}


// -- POST: delete a transaction row ----------------------------
// Deletes the full row to keep H/I formulas and right-side tracker cols aligned.
function deleteTransaction(p) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(p.month);
  if (!sheet) return { error: 'Sheet not found: ' + p.month };
  invalidateSheet(p.month);
  var rowIndex = parseInt(p.rowIndex);
  if (isNaN(rowIndex) || rowIndex < 1) return { error: 'Invalid rowIndex: ' + p.rowIndex };
  // Read row before deleting so we can reverse its card charge
  var existing = sheet.getRange(rowIndex, 1, 1, 7).getValues()[0];
  var hasDate  = existing[0] instanceof Date || (typeof existing[0] === 'string' && existing[0].length > 0);
  var hasDesc  = String(existing[1]||'').trim().length > 0;
  if (!hasDate && !hasDesc) {
    return { error: 'Row ' + rowIndex + ' appears empty -- may be stale rowIndex. Reload and try again.' };
  }
  // Delete cols A-I only -- leaves right-side tracker columns (L+) intact
  sheet.getRange(rowIndex, 1, 1, 9).deleteCells(SpreadsheetApp.Dimension.ROWS);
  SpreadsheetApp.flush();
  return { ok: true, deletedRow: rowIndex };
}

// -- POST: split a transaction into multiple rows --------------
// Deletes the original row (cols A-I), then inserts the split
// lines in chronological order at the same position.
// p: { month, rowIndex, date, lines: [{description,cost,paymentMethod,discretionary,ben,jenna}] }
function splitTransaction(p) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(p.month);
  if (!sheet) return { error: 'Sheet not found: ' + p.month };
  invalidateSheet(p.month);

  var lines    = p.lines || [];
  if (lines.length < 2) return { error: 'Need at least 2 lines to split' };

  var rowIndex = parseInt(p.rowIndex);
  if (isNaN(rowIndex) || rowIndex < 1) return { error: 'Invalid rowIndex' };

  var dateObj = (p.date && p.date.length >= 8) ? new Date(p.date + 'T12:00:00') : new Date();
  if (dateObj instanceof Date && isNaN(dateObj.getTime())) dateObj = new Date();

  // Step 1: Delete original row cols A-I only
  sheet.getRange(rowIndex, 1, 1, 9).deleteCells(SpreadsheetApp.Dimension.ROWS);

  // Step 2: Insert cols A-I for remaining split lines (one slot freed by delete)
  for (var i = 0; i < lines.length - 1; i++) {
    sheet.getRange(rowIndex, 1, 1, 9).insertCells(SpreadsheetApp.Dimension.ROWS);
  }

  // Step 3: Write each split line; clear H-I so formulas recalculate cleanly
  for (var i = 0; i < lines.length; i++) {
    var r = rowIndex + i;
    var line = lines[i];
    sheet.getRange(r, 8, 1, 2).clearContent();
    sheet.getRange(r, 1, 1, 7).setValues([[
      dateObj,
      line.description || '',
      line.cost != null ? line.cost : '',
      line.paymentMethod || '',
      line.discretionary ? 'True' : 'False',
      line.ben   ? 'True' : 'False',
      line.jenna ? 'True' : 'False'
    ]]);
    sheet.getRange(r, 6).setHorizontalAlignment('center');
  }

  SpreadsheetApp.flush(); // ensure all writes are committed before dashboard reloads transactions
  return { ok: true, month: p.month, originalRow: rowIndex, linesInserted: lines.length };
}


function makeCheckingEntry(p) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(p.month);
  if (!sheet) return { error: 'Sheet not found: ' + p.month };

  var amount = parseFloat(p.amount);
  if (isNaN(amount)) return { error: 'Invalid amount' };
  var desc    = (p.description || '').trim() || (amount >= 0 ? 'Deposit' : 'Withdrawal');
  var dateObj = p.date ? new Date(p.date + 'T12:00:00') : new Date();
  invalidateSheet(p.month);
  var values  = readSheet(sheet);

  // Find Income header: B='Income', C='Cost'
  var incomeHeaderRow = -1;
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][1]||'').trim()==='Income' && String(values[i][2]||'').trim()==='Cost') {
      incomeHeaderRow = i + 1; break;
    }
  }
  if (incomeHeaderRow < 0) return { error: 'Income section not found' };

  // Find 'Net for month' row (end of income block)
  var netRow = -1;
  for (var i = incomeHeaderRow; i < values.length; i++) {
    if (String(values[i][1]||'').trim() === 'Net for month') { netRow = i + 1; break; }
  }
  if (netRow < 0) return { error: '"Net for month" row not found' };

  // Insert before the first blank buffer row inside the income block
  var insertRow = netRow - 1;
  for (var i = incomeHeaderRow; i < netRow - 1; i++) {
    if (!String(values[i][1]||'').trim() && (values[i][2]===null || values[i][2]==='')) {
      insertRow = i + 1; break;
    }
  }

  // Insert cells in cols A-E (shift entire income row including date col A and col E)
  sheet.getRange(insertRow, 1, 1, 5).insertCells(SpreadsheetApp.Dimension.ROWS);
  sheet.getRange(insertRow, 2).setValue(desc).setHorizontalAlignment('right');
  sheet.getRange(insertRow, 3).setValue(amount).setNumberFormat('$#,##0.00').setHorizontalAlignment('right');
  sheet.getRange(insertRow, 4).setValue(dateObj);

  // Net row shifted down -- verify SUM covers insertRow
  var newNetRow = netRow + 1;
  var netFormula = sheet.getRange(newNetRow, 3).getFormula();
  var sumMatch = netFormula.match(/SUM\(C(\d+):C(\d+)\)/i);
  if (sumMatch) {
    var sumStart = parseInt(sumMatch[1]);
    var sumEnd   = parseInt(sumMatch[2]);
    if (sumEnd < insertRow) {
      sheet.getRange(newNetRow, 3).setFormula(
        netFormula.replace(/SUM\(C\d+:C\d+\)/i, 'SUM(C'+sumStart+':C'+insertRow+')')
      );
    }
  }

  return { ok: true, month: p.month, description: desc, amount: amount, row: insertRow };
}

// addMonth (legacy 'copy Template into a new <Month YYYY> sheet') and its month-sheet
// helpers (shortLabel, findRowBy*, findColMTotal*) were removed 2026-12 together with
// migrate.gs/debug.gs. The '+ month' button uses ledgerSeedFixedMonth (ledger.gs).

// -- GET: card totals from transaction history -----------------
// Sums all transaction costs by payment method across every month sheet.
// -- Student-loan table: Loans!A1:J30 only --------------------
// getDataRange() on Loans also pulled the whole mortgage schedule (M:W to row
// ~400) on every `all` -- about 1 s of the cold open (UX_SPEC F11, measured
// 2026-11-11). The student-loan table is A4:J25 with totals on row 26, and
// these readers need nothing else. Per-request cached like readSheet.
var LOAN_TABLE_KEY = 'Loans!A1:J30';
function _loanTable() {
  if (_sheetCache[LOAN_TABLE_KEY]) return _sheetCache[LOAN_TABLE_KEY];
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Loans');
  if (!sheet) return null;
  return _sheetCache[LOAN_TABLE_KEY] = sheet.getRange(1, 1, 30, 10).getValues();
}

// -- GET: loan data from Loans sheet --------------------------
// Cached 5 min (perf.gs _perfCached): the first sheet read in a request costs
// ~0.6-0.9 s whatever is read, and this was the first read in every `all`.
// Cleared by updateLoanBalance and by onEdit on Loans.
function getLoanData() {
  return _perfCached(PERF_LOANS_KEY, function () { return _getLoanDataLive(); });
}
function _getLoanDataLive() {
  var values = _loanTable();
  if (!values) return { error: 'Loans sheet not found' };

  var loans = [];
  var totalBalance = 0, totalInterest = 0, totalPayment = 0, totalPrincipal = 0, activeCount = 0;

  // Rows 4-25 (index 3-24): A=origNum, B=renum, C=type, D=balance, E=rate, F=interest, G=principal, H=payment
  // Every TYPED row is returned -- including paid-off ($0) loans -- each tagged
  // with its 1-based sheet row, so the dashboard table is a faithful 1:1 mirror
  // of Loans!C4:H25 and every Balance cell maps to a known edit target (D{row}).
  // Only truly empty rows (no Type in col C) are skipped.
  for (var i = 3; i <= 24 && i < values.length; i++) {
    var r        = values[i];
    var type     = String(r[2] || '').trim();
    if (!type) continue;
    var num      = String(r[1] || r[0] || '').trim();
    var balance  = parseFloat(r[3]); if (isNaN(balance)) balance = 0;
    var rate     = parseFloat(r[4]);
    var interest = parseFloat(r[5]);
    var principal= parseFloat(r[6]);
    var payment  = parseFloat(r[7]);

    var loanObj = {
      row:       i + 1,           // 1-based sheet row; edit target is D{row}
      num:       num,
      type:      type,
      balance:   Math.round(balance  * 100) / 100,
      rate:      isNaN(rate)     ? null : Math.round(rate * 10000) / 100,
      interest:  isNaN(interest) ? null : Math.round(interest  * 100) / 100,
      principal: isNaN(principal)? null : Math.round(principal * 100) / 100,
      payment:   isNaN(payment)  ? 0    : Math.round(payment   * 100) / 100,
    };
    loans.push(loanObj);
    if (loanObj.balance > 0) activeCount++;
    totalBalance   += loanObj.balance;
    totalInterest  += loanObj.interest  || 0;
    totalPrincipal += loanObj.principal || 0;
    totalPayment   += loanObj.payment;
  }

  // Row 26 (index 25) = sheet totals (already evaluated)
  var totalRow   = values[25] || [];
  var sheetTotalBalance  = parseFloat(totalRow[3]);
  var sheetTotalInterest = parseFloat(totalRow[5]);
  var sheetTotalPayment  = parseFloat(totalRow[7]);

  return {
    loans:          loans,
    activeCount:    activeCount,                              // loans with balance > 0
    totalBalance:   Math.round(totalBalance   * 100) / 100,
    totalInterest:  Math.round(totalInterest  * 100) / 100,
    totalPrincipal: Math.round(totalPrincipal * 100) / 100,
    totalPayment:   Math.round(totalPayment   * 100) / 100,
    // Prefer sheet-evaluated totals if available (formulas already computed)
    sheetTotalBalance:  isNaN(sheetTotalBalance)  ? null : Math.round(sheetTotalBalance  * 100) / 100,
    sheetTotalInterest: isNaN(sheetTotalInterest) ? null : Math.round(sheetTotalInterest * 100) / 100,
    sheetTotalPayment:  isNaN(sheetTotalPayment)  ? null : Math.round(sheetTotalPayment  * 100) / 100,
  };
}

// -- POST: edit a single loan's outstanding balance ----------
// Writes Loans!D{row} only. Interest (F), Principal (G), New Balance (I),
// %-of-total (J) and the Total row (D26/F26/H26/I26) are all sheet formulas,
// so they recompute on flush. We read the recomputed values back and return
// them, so the dashboard updates FROM the sheet (single source of truth)
// rather than re-deriving interest/totals locally (which would drift from the
// sheet's exact day-count interest convention).
function updateLoanBalance(p) {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Loans');
  if (!sheet) return { error: 'Loans sheet not found' };

  var row = parseInt(p.row, 10);
  var bal = parseFloat(p.balance);
  // Guardrails -- fail loudly, never silently:
  //  - row must be inside the loan table (4-25); never the header (3) or Total (26)
  //  - balance must be a finite number >= 0
  //  - the target row must actually be a loan (Type present in col C)
  // The Type check defends against a stale/forged row index writing into the
  // wrong cell.
  if (isNaN(row) || row < 4 || row > 25)        return { error: 'Loan row out of range (4-25): ' + p.row };
  if (isNaN(bal) || !isFinite(bal) || bal < 0)  return { error: 'Invalid balance: ' + p.balance };

  var typeCell = sheet.getRange(row, 3).getValue(); // col C = Type
  if (!String(typeCell || '').trim())           return { error: 'Row ' + row + ' is not a loan (no Type) -- refusing to write' };

  bal = Math.round(bal * 100) / 100;
  sheet.getRange(row, 4).setValue(bal);  // col D = Balance (the only editable column)
  invalidateSheet('Loans');
  invalidateSheet(LOAN_TABLE_KEY);
  invalidateLoanAcctCache();             // cached loans + accounts payloads (perf.gs)
  invalidateNetWorthCache();             // Net Worth reads Loans!D26 -> studentLoans
  SpreadsheetApp.flush();                // force formula recompute before read-back

  // Authoritative recomputed values straight from the sheet
  var loanInterest  = parseFloat(sheet.getRange(row, 6).getValue());  // col F = Interest
  var totalBalance  = parseFloat(sheet.getRange(26, 4).getValue());   // D26 = SUM(D4:D25)
  var totalInterest = parseFloat(sheet.getRange(26, 6).getValue());   // F26
  var totalPayment  = parseFloat(sheet.getRange(26, 8).getValue());   // H26

  return {
    ok:            true,
    row:           row,
    balance:       bal,
    loanInterest:  isNaN(loanInterest)  ? null : Math.round(loanInterest  * 100) / 100,
    totalBalance:  isNaN(totalBalance)  ? null : Math.round(totalBalance  * 100) / 100,
    totalInterest: isNaN(totalInterest) ? null : Math.round(totalInterest * 100) / 100,
    totalPayment:  isNaN(totalPayment)  ? null : Math.round(totalPayment  * 100) / 100,
  };
}

// -- GET: mortgage amortization schedule (Loans sheet, columns M-W) ----------
// Layout (1-based): M=date, N=description/paid-flag(TRUE), O=principal balance,
// P=payment, Q=interest, R=mortgage insurance, S=property tax, T=principal,
// U=equity%. Header constants: N3=original rate, N4=valuation, N5=purchase.
// A 'Refinance' marker row (M='Refinance') is NOT a payment -- its O cell holds
// the new rate, and the schedule's interest switches to it on the next row.
// The schedule is a FULL amortization to payoff; rows with N=TRUE are logged
// actuals, the remainder is the sheet's own forward projection. We read it as
// the source of truth rather than re-deriving the schedule. Read-only.
// Single source of truth for the mortgage's CURRENT principal balance.
// Reads the Loans!M:W amortization block and returns the parsed ledger plus the
// "current" row = the last row flagged paid (N===TRUE), else the last row.
// BOTH getMortgageData (mortgage tab) and _computeNetWorth (net-worth liability)
// consume this, so the two views can never disagree. See INDEX: B8 and the ledger
// were previously two hand-maintained sources ~one month's principal apart; this
// collapses them to one definition.
function readMortgageLedger(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Loans');
  if (!sheet) return { error: 'Loans sheet not found' };
  // Bounded read (A1:W{<=500}) -- the schedule ends well before row 500 and
  // this avoids the sheet's stray far-down formatting cells.
  var lastRow = Math.min(sheet.getLastRow() || 500, 500);
  var v  = sheet.getRange(1, 1, lastRow, 23).getValues();   // 0-based; M-W = idx 12-22
  var tz = Session.getScriptTimeZone();
  function num(x){ var f = parseFloat(x); return isNaN(f) ? null : f; }
  function r2(x){ var f = parseFloat(x); return isNaN(f) ? null : Math.round(f * 100) / 100; }
  function pct(x){ return (typeof x === 'number') ? Math.round(x * 10000) / 100 : null; }
  function at(row1, col1){ var row = v[row1 - 1]; return row ? row[col1 - 1] : null; }

  var origRate  = num(at(3, 14));   // N3
  var valuation = num(at(4, 14));   // N4
  var purchase  = num(at(5, 14));   // N5

  var ledger = [], refiRate = null, refiAtIdx = null, lastPaidIdx = -1;
  for (var i = 7; i < v.length; i++) {                 // row 8 (idx 7) onward
    var mc = v[i][12];                                 // M
    if (typeof mc === 'string' && mc.toLowerCase().indexOf('refinance') === 0) {
      refiRate  = num(v[i][14]);                       // O on marker row = new rate
      refiAtIdx = ledger.length;                       // next pushed row is first post-refi month
      continue;
    }
    var bal = v[i][14];                                // O = balance
    if (typeof bal !== 'number') { if (ledger.length) break; else continue; }
    var paid = (v[i][13] === true);                    // N === TRUE => logged actual
    if (paid) lastPaidIdx = ledger.length;
    ledger.push({
      date:      (v[i][12] instanceof Date) ? Utilities.formatDate(v[i][12], tz, 'yyyy-MM-dd') : null,
      paid:      paid,
      balance:   Math.round(bal * 100) / 100,
      payment:   r2(v[i][15]),                          // P (total: P&I + escrow)
      interest:  r2(v[i][16]),                          // Q
      escrow:    Math.round(((num(v[i][17]) || 0) + (num(v[i][18]) || 0)) * 100) / 100, // R(PMI)+S(tax)
      principal: r2(v[i][19]),                          // T
      equityPct: pct(v[i][20])                          // U
    });
  }
  if (!ledger.length) return { error: 'No mortgage rows found in Loans!M:W' };

  // "current" = last logged-actual month; before any payment is logged, the first row.
  var curIdx = (lastPaidIdx >= 0) ? lastPaidIdx : ledger.length - 1;
  return {
    origRate:    origRate,
    valuation:   valuation,
    purchase:    purchase,
    ledger:      ledger,
    refiRate:    refiRate,
    refiAtIdx:   refiAtIdx,
    lastPaidIdx: lastPaidIdx,
    curIdx:      curIdx,
    curBalance:  ledger[curIdx].balance,   // <-- the ONE mortgage-balance definition
    costInitial:   r2(at(9, 23)),    // W9  initial projected total P&I
    costProjected: r2(at(10, 23)),   // W10 current projected total P&I
    costSavings:   r2(at(11, 23))    // W11 saved vs original via extra principal
  };
}

function getMortgageData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var m  = readMortgageLedger(ss);
  if (m.error) return m;
  function r2(x){ var f = parseFloat(x); return isNaN(f) ? null : Math.round(f * 100) / 100; }

  // B8 is now LEGACY: a hand-typed cell that net worth no longer reads. We still
  // surface it so the tab can flag if it has drifted from the schedule (a manual
  // cross-check), but it is NOT a source of truth.
  var pa = ss.getSheetByName('Physical Assets');
  var b8 = pa ? r2(pa.getRange(8, 2).getValue()) : null;

  var payoff  = m.ledger[m.ledger.length - 1];
  var cur     = m.ledger[m.curIdx];
  var effRate = (m.refiRate != null) ? m.refiRate : m.origRate;

  return {
    origRate:      m.origRate != null ? Math.round(m.origRate * 10000) / 100 : null, // %
    refiRate:      m.refiRate != null ? Math.round(m.refiRate * 10000) / 100 : null, // %
    rate:          effRate    != null ? Math.round(effRate    * 10000) / 100 : null, // % in effect
    valuation:     r2(m.valuation),
    purchasePrice: r2(m.purchase),
    currentBalance: cur.balance,
    currentDate:    cur.date,
    equity:        (m.valuation != null) ? Math.round((m.valuation - cur.balance) * 100) / 100 : null,
    equityPct:     cur.equityPct,
    payment:       cur.payment,
    principalAndInterest: (cur.interest != null && cur.principal != null) ? Math.round((cur.interest + cur.principal) * 100) / 100 : null,
    escrow:        cur.escrow,
    payoffDate:    payoff.date,
    refiAtIdx:     m.refiAtIdx,
    lastPaidIdx:   m.lastPaidIdx,
    costInitial:   m.costInitial,    // W9
    costProjected: m.costProjected,  // W10
    costSavings:   m.costSavings,    // W11
    physicalAssetsBalance: b8,       // legacy B8 -- informational cross-check only
    mortgageSource: 'ledger',        // net worth derives from this same ledger now
    ledger: m.ledger
  };
}

// -- GET: all transactions for a given payment method ---------
// Scans every month sheet, returns transactions where col D = pm.
// Also includes grocery/gas tracker entries attributed to that pm.
function getTransactionsByCard(pm, limitStr) {
  if (_ledgerCutoverOn()) return ledgerGetTransactionsByCard(pm, limitStr);
  if (!pm) return { error: 'pm required' };
  var limit   = parseInt(limitStr) || 500;
  var months  = getMonthlySheetNames();
  var results = [];

  months.forEach(function(name) {
    var values = readSheet(name);
    if (!values) return;

    function parseDate(v) {
      if (v instanceof Date) return v.toISOString().split('T')[0];
      if (typeof v === 'number' && v > 40000) return new Date((v-25569)*86400000).toISOString().split('T')[0];
      return String(v||'').split('T')[0];
    }

    // Transaction rows
    for (var i = 2; i < values.length; i++) {
      var r    = values[i];
      var desc = String(r[1]||'').trim();
      var rowPm = String(r[3]||'').trim();
      if (desc === 'Recurring Fixed Expenses') break;
      if (!desc && !r[0] && (r[2]===null||r[2]==='')) break;
      var cost = parseFloat(r[2]);
      if (isNaN(cost) || rowPm !== pm) continue;
      results.push({
        month:         name,
        date:          parseDate(r[0]),
        description:   desc,
        cost:          Math.round(cost*100)/100,
        paymentMethod: rowPm,
        discretionary: r[4] === true || String(r[4]||'').trim().toLowerCase() === 'true',
        ben:           r[5] === true || String(r[5]||'').trim().toLowerCase() === 'true',
        jenna:         r[6] === true || String(r[6]||'').trim().toLowerCase() === 'true',
        source:        'transaction',
      });
    }

    // Grocery tracker entries attributed to this pm (col O = payment)
    for (var i = 0; i < values.length; i++) {
      if (String(values[i][11]||'').trim()==='Date' && String(values[i][12]||'').trim()==='Store') {
        for (var j = i+1; j < Math.min(i+25, values.length); j++) {
          if (String(values[j][12]||'').trim()==='Total') break;
          var cost = parseFloat(values[j][13]);
          var epPm = String(values[j][14]||'').trim();
          if (!isNaN(cost) && epPm === pm) {
            results.push({
              month: name, date: parseDate(values[j][11]),
              description: String(values[j][12]||'Groceries').trim(),
              cost: Math.round(cost*100)/100,
              paymentMethod: pm, source: 'groceries',
              discretionary: false, ben: false, jenna: false,
            });
          }
        }
        break;
      }
    }

    // Gas tracker entries (col N = payment)
    for (var i = 0; i < values.length; i++) {
      if (String(values[i][11]||'').trim()==='Date' && String(values[i][12]||'').trim()==='Cost' &&
          String(values[i][13]||'').trim()==='Payment Method') {
        for (var j = i+1; j < Math.min(i+25, values.length); j++) {
          if (String(values[j][11]||'').trim()==='Total') break;
          var cost = parseFloat(values[j][12]);
          var epPm = String(values[j][13]||'').trim();
          if (!isNaN(cost) && epPm === pm) {
            results.push({
              month: name, date: parseDate(values[j][11]),
              description: 'Gas', cost: Math.round(cost*100)/100,
              paymentMethod: pm, source: 'gas',
              discretionary: false, ben: false, jenna: false,
            });
          }
        }
        break;
      }
    }
  });

  // Sort newest first
  results.sort(function(a,b){ return (b.date||'').localeCompare(a.date||''); });
  return { pm: pm, transactions: results.slice(0, limit), total: results.length };
}


// Single pass per sheet: collects transactions + grocery + gas in one loop.
function getCardTotals() {
  if (_ledgerCutoverOn()) return ledgerCardTotals(); // UX_SPEC 2A (perf.gs); legacy month-sheet scan below
  var monthNames = getMonthlySheetNames().slice(0, 12); // TTM
  var totals = {}, counts = {};

  monthNames.forEach(function(name) {
    var values = readSheet(name);
    if (!values) return;

    var txnDone = false;
    var grocHeaderIdx = -1, gasHeaderIdx = -1;

    for (var i = 0; i < values.length; i++) {
      var r   = values[i];
      var l11 = String(r[11] || '').trim(); // col L
      var l12 = String(r[12] || '').trim(); // col M
      var l13 = String(r[13] || '').trim(); // col N

      // -- Transactions (rows 2+, stop at fixed section) --
      if (!txnDone && i >= 2) {
        var desc = String(r[1] || '').trim();
        var pm   = String(r[3] || '').trim();
        if (desc === 'Recurring Fixed Expenses' || (!desc && !r[0] && (r[2] === null || r[2] === ''))) {
          txnDone = true;
        } else {
          var cost = parseFloat(r[2]);
          if (!isNaN(cost) && pm) { totals[pm]=(totals[pm]||0)+cost; counts[pm]=(counts[pm]||0)+1; }
        }
      }

      // -- Detect tracker headers --
      if (l11 === 'Date') {
        if (l12 === 'Store' && grocHeaderIdx < 0) grocHeaderIdx = i;
        else if (l12 === 'Cost' && l13 === 'Payment Method' && gasHeaderIdx < 0) gasHeaderIdx = i;
      }

      // -- Grocery entries --
      if (grocHeaderIdx >= 0 && i > grocHeaderIdx && i <= grocHeaderIdx + 20) {
        if (l12 === 'Total') { grocHeaderIdx = -2; }
        else {
          var cost = parseFloat(r[13]);            // col N
          var pm   = String(r[14] || '').trim();   // col O
          if (!isNaN(cost) && pm) { totals[pm]=(totals[pm]||0)+cost; counts[pm]=(counts[pm]||0)+1; }
        }
      }

      // -- Gas entries --
      if (gasHeaderIdx >= 0 && i > gasHeaderIdx && i <= gasHeaderIdx + 20) {
        if (l11 === 'Total') { gasHeaderIdx = -2; }
        else {
          var cost = parseFloat(r[12]);            // col M
          var pm   = String(r[13] || '').trim();   // col N
          if (!isNaN(cost) && pm) { totals[pm]=(totals[pm]||0)+cost; counts[pm]=(counts[pm]||0)+1; }
        }
      }
    }
  });

  Object.keys(totals).forEach(function(k) { totals[k] = Math.round(totals[k]*100)/100; });
  return { totals: totals, counts: counts, months: monthNames.length, label: 'TTM' };
}

// -- GET: accounts data (Credit history + Loans + Discover) ---
// Cached 5 min like getLoanData; cleared by logCreditSnapshot, updateLoanBalance
// and onEdit on Credit / Discover Savings / Loans.
function getAccountsData() {
  return _perfCached(PERF_ACCTS_KEY, function () { return _getAccountsDataLive(); });
}
function _getAccountsDataLive() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var result = {};

  // Credit sheet
  var creditSheet = ss.getSheetByName('Credit');
  if (creditSheet) {
    var cv = readSheet(creditSheet);
    var history = [];
    for (var i = 1; i < cv.length; i++) {
      var r = cv[i];
      var dateVal = r[0], bal = parseFloat(r[1]), lim = parseFloat(r[2]);
      if (!dateVal || isNaN(bal)) continue;
      var dateStr;
      if (dateVal instanceof Date) dateStr = dateVal.toISOString().split('T')[0];
      else if (typeof dateVal === 'number') dateStr = new Date((dateVal-25569)*86400000).toISOString().split('T')[0];
      else dateStr = String(dateVal).split('T')[0];
      history.push({ date: dateStr, balance: Math.round(bal*100)/100, limit: isNaN(lim)?null:lim });
    }
    result.creditHistory = history; // already newest-first
  }

  // Discover Savings -- col D = running balance (most recent row 0)
  var discSheet = ss.getSheetByName('Discover Savings');
  if (discSheet) {
    var dv = readSheet(discSheet);
    if (dv.length > 0) result.discoverBal = parseFloat(dv[0][3]) || null;
  }

  // Loans -- find Total row (bounded table read, see _loanTable)
  var lv = _loanTable();
  if (lv) {
    for (var i = 0; i < lv.length; i++) {
      if (String(lv[i][2]).trim() === 'Total') {
        result.loanTotal = parseFloat(lv[i][3]) || null;
        break;
      }
    }
  }

  return result;
}

// -- POST: log new credit snapshot row ------------------------
function logCreditSnapshot(p) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Credit');
  if (!sheet) return { error: 'Credit sheet not found' };
  invalidateSheet('Credit');
  var values = readSheet(sheet);
  // Get current limit from most recent row if not provided
  var prevLimit = p.limit || (values.length > 1 ? parseFloat(values[1][2]) : 0);
  var util = prevLimit > 0 ? p.balance / prevLimit : 0;
  // TTM average: average of last 11 entries + this one
  var recentBals = values.slice(1,12).map(function(r){ return parseFloat(r[1])||0; });
  recentBals.unshift(p.balance);
  var ttm = recentBals.slice(0,12).reduce(function(s,v){return s+v;},0) / Math.min(recentBals.length,12);
  // Insert at row 2 (after header), shifting existing rows down in cols A-E only
  sheet.getRange(2, 1, 1, 5).insertCells(SpreadsheetApp.Dimension.ROWS);
  var dateObj = new Date(p.date + 'T12:00:00');
  sheet.getRange(2, 1, 1, 5).setValues([[dateObj, p.balance, prevLimit, util, Math.round(ttm*100)/100]]);
  invalidateLoanAcctCache(); // accounts payload carries creditHistory
  return { ok: true };
}

// -- EQUITY: SDGR option / RSU grants ---------------------------
// Two hand-created sheets (no sheet-creation code -- see INDEX section 8):
//   'Equity Grants'  B1 = price (GOOGLEFINANCE), B2 = price_time, headers row 3, data row 4+
//   'Equity Vests'   headers row 1 (grant_id | vest_date | shares), data row 2+
// The SHEET owns the accounting: cols H-J formulas -> Portfolio Management
// 'SDGR Options' (=SUM of col J) -> net worth. This code recomputes the same
// quantities from the raw vest rows only to (a) cross-check the Sheet and
// (b) serve the client's model. Black-Scholes lives in the client and never
// enters net worth (employee options can't be sold or hedged, so B-S is an
// upper bound on their value to the holder).
var EQ_GRANTS_SHEET   = 'Equity Grants';
var EQ_VESTS_SHEET    = 'Equity Vests';
var EQ_GRANT_HDR_ROW  = 3;   // 1-indexed
var EQ_GRANT_DATA_ROW = 4;
var EQ_VEST_HDR_ROW   = 1;
var EQ_VEST_DATA_ROW  = 2;
var EQ_GRANT_COLS = ['id','type','grant_date','expiry_date','strike','granted','exercised','vested','exercisable','intrinsic','notes'];
var EQ_VEST_COLS  = ['grant_id','vest_date','shares'];
var EQ_TYPES      = ['NSO','ISO','RSU'];
var EQ_MAX_VESTS  = 600;

function _eqToday() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

// Header name -> 0-based column index. Locating by name (not position) is the
// lesson from the HSA contributions reader: a reordered sheet must not
// silently read the wrong column.
function _eqHeaderMap(row, required) {
  var map = {};
  for (var i = 0; i < (row || []).length; i++) {
    var h = String(row[i] == null ? '' : row[i]).trim().toLowerCase();
    if (h && !(h in map)) map[h] = i;
  }
  var missing = [];
  for (var j = 0; j < required.length; j++) if (!(required[j] in map)) missing.push(required[j]);
  return { map: map, missing: missing };
}

function _eqColLetter(idx0) {
  var n = idx0 + 1, s = '';
  while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function _eqNum(v) {
  if (typeof v === 'number') return isNaN(v) ? null : v;
  if (v == null) return null;
  var s = String(v).replace(/[$,\s]/g, '');
  if (s === '') return null;
  var n = parseFloat(s);
  return isNaN(n) ? null : n;
}

function _eqIsErr(v) { return typeof v === 'string' && /^#/.test(v.trim()); } // '#N/A', '#REF!', '#ERROR!'

// A formula cell as read: number, null (blank), or the error/other string.
function _eqCell(v) {
  if (typeof v === 'number') return v;
  if (v === '' || v == null) return null;
  return String(v).trim();
}

// Per-row formulas for cols H/I/J. Pure (unit-tested). Column letters come
// from the header maps so a reordered sheet still gets correct references.
//  vested:      vest rows dated before tomorrow. "<"&(TODAY()+1) rather than
//               "<="&TODAY() so a vest date carrying a time (the server writes
//               noon, like HSA dates, to survive timezone shifts) still counts
//               on its own day.
//  exercisable: options only; RSUs vest into ordinary shares already counted
//               in a brokerage account (or sold), so they must never count here.
//  intrinsic:   0 once expired.
function _eqGrantFormulas(r, gmap, vmap) {
  var L = function(k) { return _eqColLetter(gmap[k]); };
  var V = function(k) { return _eqColLetter(vmap[k]); };
  var vs = "'" + EQ_VESTS_SHEET + "'!";
  var A = L('id') + r, B = L('type') + r, D = L('expiry_date') + r, E = L('strike') + r,
      G = L('exercised') + r, H = L('vested') + r, I = L('exercisable') + r;
  return {
    vested: '=IF(' + A + '="","",SUMIFS(' + vs + V('shares') + ':' + V('shares') + ',' +
            vs + V('grant_id') + ':' + V('grant_id') + ',' + A + ',' +
            vs + V('vest_date') + ':' + V('vest_date') + ',"<"&(TODAY()+1)))',
    exercisable: '=IF(' + A + '="","",IF(' + B + '="RSU",0,MAX(0,' + H + '-' + G + ')))',
    intrinsic: '=IF(' + A + '="","",IF(AND(' + D + '<>"",' + D + '<TODAY()),0,' + I + '*MAX(0,$B$1-' + E + ')))'
  };
}

// Pure rollup -- no sheet access, so testEquity() can feed fixtures.
// grants: [{ id, type, grantDate, expiry, strike, granted, exercised, notes,
//            sheetVested, sheetIntrinsic }]   (sheet* = number | null | error string | undefined)
// vests:  [{ grantId, date ('YYYY-MM-DD' or '' if unparseable), shares, row }]
// price:  number or null.  today: 'YYYY-MM-DD'.
function _equityRollup(grants, vests, price, today) {
  var warnings = [], ids = {}, byId = {}, orphans = {}, badVest = [];
  for (var i = 0; i < grants.length; i++) ids[String(grants[i].id)] = true;
  for (var j = 0; j < vests.length; j++) {
    var v = vests[j], k = String(v.grantId);
    if (!ids[k]) { orphans[k] = (orphans[k] || 0) + 1; continue; }
    if (!v.date || !(v.shares > 0)) { badVest.push(v.row || '?'); continue; }
    (byId[k] = byId[k] || []).push(v);
  }
  var ok = Object.keys(orphans);
  if (ok.length) warnings.push('Equity Vests has rows for grant id ' + ok.join(', ') +
    ', which is not in Equity Grants -- those shares count nowhere.');
  if (badVest.length) warnings.push('Equity Vests row(s) ' + badVest.join(', ') +
    ' have a non-date vest_date or non-positive shares and were ignored (SUMIFS in col H ignores them too).');

  var vestedIntrinsic = 0;
  var out = grants.map(function(g) {
    var w = [], isRsu = g.type === 'RSU';
    var list = (byId[String(g.id)] || []).slice().sort(function(a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
    var total = 0, vested = 0, next = null;
    for (var q = 0; q < list.length; q++) {
      total += list[q].shares;
      if (list[q].date <= today) vested += list[q].shares;
      else if (!next) next = { date: list[q].date, shares: list[q].shares };
    }
    if (EQ_TYPES.indexOf(g.type) < 0) w.push('type "' + g.type + '" is not NSO, ISO or RSU.');
    if (!list.length) w.push('no vest rows in Equity Vests -- vested counts as 0.');
    else if (total !== g.granted) w.push('vest rows sum to ' + total + ' but granted = ' + g.granted + '.');
    if (!isRsu && !g.expiry) w.push('no expiry_date -- model value unavailable.');
    if (!isRsu && !(g.strike > 0)) w.push('no strike price.');
    var expired = !isRsu && !!g.expiry && g.expiry < today;
    var exercised = isRsu ? 0 : (g.exercised || 0);
    if (exercised > vested) w.push('exercised (' + exercised + ') exceeds vested (' + vested + ').');
    var exercisable = (isRsu || expired) ? 0 : Math.max(0, vested - exercised);
    var intrinsic = price == null ? null :
      Math.round(exercisable * Math.max(0, price - (g.strike || 0)) * 100) / 100;
    if (intrinsic) vestedIntrinsic += intrinsic;

    // Cross-check the Sheet's own formulas (they, not this, feed net worth).
    if (g.sheetVested !== undefined) {
      if (_eqIsErr(g.sheetVested)) w.push('Sheet col H shows ' + g.sheetVested + ' -- net worth is not counting this grant until it resolves.');
      else if (g.sheetVested == null) w.push('Sheet col H is blank -- copy the H:J formulas down to this row.');
      else if (typeof g.sheetVested === 'number' && g.sheetVested !== vested)
        w.push('Sheet col H = ' + g.sheetVested + ' but the vest rows give ' + vested + ' as of ' + today + '.');
      else if (_eqIsErr(g.sheetIntrinsic)) w.push('Sheet col J shows ' + g.sheetIntrinsic + '.');
      else if (typeof g.sheetIntrinsic === 'number' && intrinsic != null && Math.abs(g.sheetIntrinsic - intrinsic) > 1)
        w.push('Sheet col J = ' + g.sheetIntrinsic + ' but recomputed intrinsic = ' + intrinsic + '.');
    }
    return {
      id: String(g.id), row: g.row, type: g.type, grantDate: g.grantDate, expiry: g.expiry,
      strike: g.strike, granted: g.granted, exercised: exercised,
      vested: vested, unvested: Math.max(0, g.granted - vested), exercisable: exercisable,
      intrinsic: intrinsic, expired: expired, nextVest: next,
      vests: list.map(function(x) { return { date: x.date, shares: x.shares }; }),
      notes: g.notes || '', warnings: w
    };
  });
  return { grants: out, warnings: warnings, vestedIntrinsic: Math.round(vestedIntrinsic * 100) / 100 };
}

// Validate + normalize an addEquityGrant payload. Pure (unit-tested).
function _equityValidateGrant(p, today) {
  p = p || {};
  var type = String(p.type || '').trim().toUpperCase();
  if (EQ_TYPES.indexOf(type) < 0) return { error: 'Type must be NSO, ISO or RSU.' };
  var isRsu = type === 'RSU';
  var grantDate = String(p.grantDate || '').trim();
  if (!_isRealDate(grantDate)) return { error: 'Grant date must be a real YYYY-MM-DD date.' };
  var expiry = isRsu ? '' : String(p.expiry || '').trim();
  if (!isRsu) {
    if (!_isRealDate(expiry)) return { error: 'Expiration date must be a real YYYY-MM-DD date.' };
    if (expiry <= grantDate) return { error: 'Expiration must be after the grant date.' };
  }
  var strike = isRsu ? 0 : parseFloat(p.strike);
  if (!isRsu && !(strike > 0 && strike < 100000)) return { error: 'Strike must be a positive price.' };
  strike = Math.round(strike * 10000) / 10000;
  var granted = Number(p.granted);
  if (!(granted > 0) || Math.round(granted) !== granted) return { error: 'Shares granted must be a positive whole number.' };
  var exercised = isRsu ? 0 : Number(p.exercised || 0);
  if (!(exercised >= 0) || Math.round(exercised) !== exercised || exercised > granted)
    return { error: 'Exercised must be a whole number between 0 and shares granted.' };
  var raw = p.vests;
  if (!raw || !raw.length) return { error: 'Vest schedule is empty.' };
  if (raw.length > EQ_MAX_VESTS) return { error: 'Too many vest rows (' + raw.length + ').' };
  var vests = [], seen = {}, sum = 0, vestedNow = 0;
  for (var i = 0; i < raw.length; i++) {
    var d = String(raw[i] && raw[i].date || '').trim(), s = Number(raw[i] && raw[i].shares);
    if (!_isRealDate(d)) return { error: 'Vest row ' + (i + 1) + ': invalid date "' + d + '".' };
    if (!(s > 0) || Math.round(s) !== s) return { error: 'Vest row ' + (i + 1) + ': shares must be a positive whole number.' };
    if (seen[d]) return { error: 'Vest date ' + d + ' appears twice.' };
    if (!isRsu && d > expiry) return { error: 'Vest date ' + d + ' is after the expiration date.' };
    seen[d] = true; sum += s; if (d <= today) vestedNow += s;
    vests.push({ date: d, shares: s });
  }
  if (sum !== granted) return { error: 'Vest rows sum to ' + sum + ' but shares granted is ' + granted + '.' };
  if (exercised > vestedNow) return { error: 'Exercised (' + exercised + ') exceeds shares vested to date (' + vestedNow + ').' };
  vests.sort(function(a, b) { return a.date < b.date ? -1 : 1; });
  return {
    type: type, grantDate: grantDate, expiry: expiry, strike: strike, granted: granted,
    exercised: exercised, notes: String(p.notes || '').trim().slice(0, 500),
    vests: vests, vestedNow: vestedNow
  };
}

// Pure: would prep duplicate an existing grant? A placeholder row (blank
// type or grant date) with the same strike and size counts as a match --
// adding beside it would count the grant twice once its formulas resolve.
function _eqFindDupGrant(existing, prep) {
  for (var i = 0; i < existing.length; i++) {
    var g = existing[i];
    if (Math.abs((g.strike || 0) - prep.strike) > 0.005) continue;
    if (g.granted !== prep.granted) continue;
    if (g.type && g.type !== prep.type) continue;
    if (g.grantDate && g.grantDate !== prep.grantDate) continue;
    return g;
  }
  return null;
}

function _eqReadGrants(gv, gm) {
  var out = [];
  for (var i = EQ_GRANT_DATA_ROW - 1; i < gv.length; i++) {
    var r = gv[i], idRaw = r[gm.id];
    if (idRaw === '' || idRaw == null) continue;
    out.push({
      id: String(idRaw).trim(), row: i + 1,
      type: String(r[gm.type] == null ? '' : r[gm.type]).trim().toUpperCase(),
      grantDate: _hsaDateStr(r[gm.grant_date]),
      expiry: _hsaDateStr(r[gm.expiry_date]),
      strike: _eqNum(r[gm.strike]) || 0,
      granted: _eqNum(r[gm.granted]) || 0,
      exercised: _eqNum(r[gm.exercised]) || 0,
      notes: ('notes' in gm) ? String(r[gm.notes] == null ? '' : r[gm.notes]) : '',
      sheetVested: ('vested' in gm) ? _eqCell(r[gm.vested]) : undefined,
      sheetIntrinsic: ('intrinsic' in gm) ? _eqCell(r[gm.intrinsic]) : undefined
    });
  }
  return out;
}

function _eqReadVests(vv, vm) {
  var out = [];
  for (var i = EQ_VEST_DATA_ROW - 1; i < vv.length; i++) {
    var r = vv[i], gid = r[vm.grant_id];
    if (gid === '' || gid == null) continue;
    out.push({ grantId: String(gid).trim(), date: _hsaDateStr(r[vm.vest_date]), shares: _eqNum(r[vm.shares]) || 0, row: i + 1 });
  }
  return out;
}

// The net-worth side of the cross-check: Portfolio Management col C on the
// row labelled 'SDGR Options' (found by label, never by row number).
function _eqPortfolioSdgr() {
  var vals = readSheet(PORTFOLIO_SHEET);
  if (!vals) return { found: false };
  for (var i = 0; i < Math.min(vals.length, 30); i++) {
    if (String(vals[i][1] || '').trim() === 'SDGR Options') return { found: true, value: _eqCell(vals[i][2]) };
  }
  return { found: false };
}

// -- GET: equity ---------------------------------------------------
function getEquity() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var gs = ss.getSheetByName(EQ_GRANTS_SHEET), vs = ss.getSheetByName(EQ_VESTS_SHEET);
  if (!gs) return { error: 'Sheet not found: ' + EQ_GRANTS_SHEET + ' (create it by hand -- INDEX section 8)' };
  if (!vs) return { error: 'Sheet not found: ' + EQ_VESTS_SHEET + ' (create it by hand -- INDEX section 8)' };
  var gv = readSheet(gs), vv = readSheet(vs);
  var gh = _eqHeaderMap(gv[EQ_GRANT_HDR_ROW - 1], EQ_GRANT_COLS.slice(0, 7));
  if (gh.missing.length) return { error: EQ_GRANTS_SHEET + ' row ' + EQ_GRANT_HDR_ROW + ' is missing header(s): ' + gh.missing.join(', ') };
  var vh = _eqHeaderMap(vv[EQ_VEST_HDR_ROW - 1], EQ_VEST_COLS);
  if (vh.missing.length) return { error: EQ_VESTS_SHEET + ' row ' + EQ_VEST_HDR_ROW + ' is missing header(s): ' + vh.missing.join(', ') };

  var today = _eqToday(), tz = Session.getScriptTimeZone();
  var priceRaw = gv[0] ? gv[0][1] : null;
  var price = (typeof priceRaw === 'number' && priceRaw > 0) ? priceRaw : null;
  var timeRaw = gv[1] ? gv[1][1] : null;
  var priceTime = (timeRaw instanceof Date && !isNaN(timeRaw.getTime()))
    ? Utilities.formatDate(timeRaw, tz, 'yyyy-MM-dd HH:mm') : null;

  var roll = _equityRollup(_eqReadGrants(gv, gh.map), _eqReadVests(vv, vh.map), price, today);
  var warnings = roll.warnings.slice();
  if (price == null) warnings.unshift(EQ_GRANTS_SHEET + '!B1 price is unavailable (' + String(priceRaw) +
    ') -- GOOGLEFINANCE may be loading or erroring; values below are blank rather than guessed.');

  var pm = _eqPortfolioSdgr();
  if (!pm.found) warnings.push("Portfolio Management has no 'SDGR Options' row -- net worth is not counting SDGR.");
  else if (_eqIsErr(pm.value)) warnings.push("Portfolio Management 'SDGR Options' shows " + pm.value + ' -- net worth excludes SDGR until it resolves.');
  else if (typeof pm.value === 'number' && price != null && Math.abs(pm.value - roll.vestedIntrinsic) > 1)
    warnings.push("Portfolio Management 'SDGR Options' = " + pm.value + ' but these grants give ' + roll.vestedIntrinsic +
      ' -- check its formula is =SUM(\'' + EQ_GRANTS_SHEET + '\'!J4:J).');

  var c = cfg();
  return {
    price: price, priceTime: priceTime, asOf: today,
    model: { vol: c.sdgrVol, riskFree: c.sdgrRiskFree, taxRate: c.equityTaxRate, pteDays: c.optionPteDays,
             rsuGrowth: c.rsuRefreshGrowth, rsuYears: c.rsuRefreshYears },
    grants: roll.grants, vestedIntrinsic: roll.vestedIntrinsic,
    netWorthSdgr: (pm.found && typeof pm.value === 'number') ? pm.value : null,
    warnings: warnings
  };
}

// -- GET: income by year -------------------------------------------
// Yearly income for the Net Worth tab, one row per tax year, typed by hand in
// the 'Income by Year' sheet (IRS transcripts / returns). Read-only here.
// pay_status / tax_status say what each half of the row IS: actual, estimate
// or projected. Anything else (blank included) is reported and shown as an
// estimate -- a typo must never promote a guess to a fact. Blank money cells
// stay null, never 0. Uncached: one small tab.
var INCOME_YEAR_SHEET = 'Income by Year';
var INCOME_YEAR_COLS  = ['year', 'filing', 'pay_status', 'pay_gross', 'pay_taxable',
  'tax_status', 'agi', 'magi', 'taxable', 'magi_low', 'magi_high', 'roth_full', 'roth_none', 'notes'];

// Pure (unit-tested): 2-D values, header in row 1 -> { rows, warnings } or { error }.
function _incomeYearRows(values) {
  var h = _eqHeaderMap((values || [])[0], INCOME_YEAR_COLS);
  if (h.missing.length) return { error: INCOME_YEAR_SHEET + ' row 1 is missing header(s): ' + h.missing.join(', ') };
  var m = h.map, rows = [], warnings = [], seen = {};
  function status(v, what, year) {
    var t = String(v == null ? '' : v).trim().toLowerCase();
    if (t === 'actual' || t === 'estimate' || t === 'projected') return t;
    warnings.push(year + ': ' + what + ' is "' + t + '" -- expected actual, estimate or projected. Shown as an estimate.');
    return 'estimate';
  }
  function money(r, col, year) {
    var v = r[m[col]];
    if (v === '' || v == null) return null;
    var n = _eqIsErr(v) ? null : _eqNum(v);
    if (n === null) warnings.push(year + ': ' + col + ' is not a number (' + String(v) + ') -- left blank.');
    return n;
  }
  for (var i = 1; i < values.length; i++) {
    var r = values[i], yRaw = r[m.year];
    if (yRaw === '' || yRaw == null) {
      for (var c = 0, any = false; c < r.length; c++) if (r[c] !== '' && r[c] != null) any = true;
      if (any) warnings.push('Row ' + (i + 1) + ' has data but no year -- skipped.');
      continue;
    }
    var y = _eqNum(yRaw);
    if (y === null || y !== Math.floor(y) || y < 1990 || y > 2100) { warnings.push('Row ' + (i + 1) + ': year "' + String(yRaw) + '" is not a year -- skipped.'); continue; }
    if (seen[y]) { warnings.push(y + ' appears twice -- row ' + (i + 1) + ' skipped.'); continue; }
    seen[y] = true;
    var o = { year: y, filing: String(r[m.filing] == null ? '' : r[m.filing]).trim(),
      payGross: money(r, 'pay_gross', y), payTaxable: money(r, 'pay_taxable', y),
      agi: money(r, 'agi', y), magi: money(r, 'magi', y), taxable: money(r, 'taxable', y),
      magiLow: money(r, 'magi_low', y), magiHigh: money(r, 'magi_high', y),
      rothFull: money(r, 'roth_full', y), rothNone: money(r, 'roth_none', y),
      notes: String(r[m.notes] == null ? '' : r[m.notes]).trim() };
    o.payStatus = (o.payGross === null && o.payTaxable === null) ? null : status(r[m.pay_status], 'pay_status', y);
    o.taxStatus = (o.agi === null && o.magi === null && o.taxable === null) ? null : status(r[m.tax_status], 'tax_status', y);
    if (o.payGross !== null && o.payTaxable !== null && o.payTaxable > o.payGross + 1) warnings.push(y + ': pay_taxable is more than pay_gross.');
    if (o.agi !== null && o.taxable !== null && o.taxable > o.agi + 1) warnings.push(y + ': taxable is more than agi.');
    if (o.agi !== null && o.magi !== null && o.magi < o.agi - 1) warnings.push(y + ': magi is less than agi.');
    rows.push(o);
  }
  rows.sort(function (a, b) { return a.year - b.year; });
  return { rows: rows, warnings: warnings };
}

function getIncomeHistory() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(INCOME_YEAR_SHEET);
  if (!sh) return { error: 'Sheet not found: ' + INCOME_YEAR_SHEET + ' (create it by hand -- INDEX section 8)' };
  return _incomeYearRows(readSheet(sh));
}

// -- POST: addEquityGrant (_withIdem) ------------------------------
// Vest rows are written FIRST and the grant row LAST: the grant row is the
// commit marker. A failure between the two leaves orphan vest rows, which
// getEquity reports, and the next id skips past them (ids are taken as the max
// across BOTH sheets + 1, so a new grant can never inherit stray vest rows).
function addEquityGrant(p) {
  var today = _eqToday();
  var prep = _equityValidateGrant(p, today);
  if (prep.error) return prep;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var gs = ss.getSheetByName(EQ_GRANTS_SHEET), vs = ss.getSheetByName(EQ_VESTS_SHEET);
  if (!gs || !vs) return { error: 'Equity Grants / Equity Vests sheet missing (create them by hand -- INDEX section 8).' };

  var lock = LockService.getScriptLock();
  var gotLock = false;
  try { gotLock = lock.tryLock(5000); } catch (e) {}
  if (!gotLock) return { error: 'Could not acquire lock -- please try again.' };
  try {
    invalidateSheet(EQ_GRANTS_SHEET); invalidateSheet(EQ_VESTS_SHEET);
    var gv = readSheet(gs), vv = readSheet(vs);
    var gh = _eqHeaderMap(gv[EQ_GRANT_HDR_ROW - 1], EQ_GRANT_COLS.slice(0, 10));
    if (gh.missing.length) return { error: EQ_GRANTS_SHEET + ' row ' + EQ_GRANT_HDR_ROW + ' is missing header(s): ' + gh.missing.join(', ') };
    var vh = _eqHeaderMap(vv[EQ_VEST_HDR_ROW - 1], EQ_VEST_COLS);
    if (vh.missing.length) return { error: EQ_VESTS_SHEET + ' row ' + EQ_VEST_HDR_ROW + ' is missing header(s): ' + vh.missing.join(', ') };
    var gm = gh.map, vm = vh.map;

    var existing = _eqReadGrants(gv, gm);
    var dup = _eqFindDupGrant(existing, prep);
    if (dup) return { error: 'Matches grant #' + dup.id + ' (row ' + dup.row + ': same strike and size' +
      (dup.type && dup.grantDate ? ', type and grant date' : '; that row looks like a placeholder') +
      '). Delete that row in the Sheet first, or it would be counted twice.' };

    var maxId = 0, lastIdRow = EQ_GRANT_DATA_ROW - 1, i;
    for (i = EQ_GRANT_DATA_ROW - 1; i < gv.length; i++) {
      var gid = gv[i][gm.id];
      if (gid === '' || gid == null) continue;
      lastIdRow = i + 1;
      var n = Number(gid);
      if (Math.round(n) === n && n > maxId) maxId = n;
    }
    for (i = EQ_VEST_DATA_ROW - 1; i < vv.length; i++) {
      var vn = Number(vv[i][vm.grant_id]);
      if (Math.round(vn) === vn && vn > maxId) maxId = vn;
    }
    var newId = maxId + 1;
    var gRow = lastIdRow + 1;
    // The target row may hold filled-down formulas (fine -- overwritten) but
    // never hand-typed data without an id.
    if (gRow - 1 < gv.length) {
      var tr = gv[gRow - 1];
      var keys = ['type', 'grant_date', 'expiry_date', 'strike', 'granted', 'exercised'];
      for (i = 0; i < keys.length; i++) {
        var cv = tr[gm[keys[i]]];
        if (cv !== '' && cv != null) return { error: EQ_GRANTS_SHEET + ' row ' + gRow + ' has data but no id -- fix that row first.' };
      }
    }

    // 1) vest rows (noon dates: a timezone mismatch can't move them a day)
    var vWidth = Math.max(vm.grant_id, vm.vest_date, vm.shares) + 1;
    var vStart = Math.max(vs.getLastRow() + 1, EQ_VEST_DATA_ROW);
    var vRows = prep.vests.map(function(v) {
      var row = []; for (var c = 0; c < vWidth; c++) row.push('');
      row[vm.grant_id] = newId; row[vm.vest_date] = new Date(v.date + 'T12:00:00'); row[vm.shares] = v.shares;
      return row;
    });
    vs.getRange(vStart, 1, vRows.length, vWidth).setValues(vRows);
    vs.getRange(vStart, vm.vest_date + 1, vRows.length, 1).setNumberFormat('yyyy-mm-dd');

    // 2) grant row (commit marker): values, then the H/I/J formulas
    var gWidth = 0;
    for (var key in gm) if (gm[key] + 1 > gWidth && EQ_GRANT_COLS.indexOf(key) >= 0) gWidth = gm[key] + 1;
    var row = []; for (i = 0; i < gWidth; i++) row.push('');
    row[gm.id] = newId; row[gm.type] = prep.type;
    row[gm.grant_date] = new Date(prep.grantDate + 'T12:00:00');
    row[gm.expiry_date] = prep.expiry ? new Date(prep.expiry + 'T12:00:00') : '';
    row[gm.strike] = prep.strike; row[gm.granted] = prep.granted; row[gm.exercised] = prep.exercised;
    if ('notes' in gm) row[gm.notes] = prep.notes;
    gs.getRange(gRow, 1, 1, gWidth).setValues([row]);
    var f = _eqGrantFormulas(gRow, gm, vm);
    gs.getRange(gRow, gm.vested + 1).setFormula(f.vested);
    gs.getRange(gRow, gm.exercisable + 1).setFormula(f.exercisable);
    gs.getRange(gRow, gm.intrinsic + 1).setFormula(f.intrinsic);
    gs.getRange(gRow, gm.id + 1).setNumberFormat('0');
    gs.getRange(gRow, gm.grant_date + 1).setNumberFormat('yyyy-mm-dd');
    gs.getRange(gRow, gm.expiry_date + 1).setNumberFormat('yyyy-mm-dd');
    gs.getRange(gRow, gm.strike + 1).setNumberFormat('$#,##0.00');
    SpreadsheetApp.flush();
    invalidateSheet(EQ_GRANTS_SHEET); invalidateSheet(EQ_VESTS_SHEET);
    invalidateNetWorthCache(); // Portfolio Management 'SDGR Options' sums col J
    return { ok: true, id: newId, row: gRow, vestRows: vRows.length, vestedNow: prep.vestedNow };
  } finally {
    lock.releaseLock();
  }
}


// -- GET: net worth --------------------------------------------
var NET_WORTH_SHEET      = 'Net Worth';
var NW_CACHE_KEY         = 'nw_v4_data'; // v4: added investmentsSource/investmentsWarning (bump on every shape change)
var NW_CACHE_TTL         = 300; // 5 minutes

function getNetWorth() {
  var cache = CacheService.getScriptCache();
  try {
    var cached = cache.get(NW_CACHE_KEY);
    if (cached) {
      var parsed = JSON.parse(cached);
      // Sanity check: never serve a zeroed result. If a bad compute got
      // cached (flaky read mid-recalc), fall through and recompute fresh.
      if (_nwLooksValid(parsed)) return parsed;
      cache.remove(NW_CACHE_KEY);
    }
  } catch(e) {}
  var result = _computeNetWorth();
  // Trim before caching -- CacheService has 100KB limit per key
  // Keep last 260 history points (~5 years weekly) and thin projection points
  try {
    if (!_nwLooksValid(result)) return result; // never cache a bad result
    var cacheable = JSON.parse(JSON.stringify(result)); // deep copy
    if (cacheable.history && cacheable.history.length > 260) {
      cacheable.history = cacheable.history.slice(-260);
    }
    if (cacheable.projections) {
      cacheable.projections = cacheable.projections.map(function(p) {
        // Keep every other point to halve the size
        return {
          rate: p.rate, label: p.label, milestone: p.milestone,
          weeklyContrib: p.weeklyContrib,
          points: p.points.filter(function(_,i){ return i % 2 === 0; })
        };
      });
    }
    var json = JSON.stringify(cacheable);
    if (json.length < 90000) { // only cache if under 90KB
      cache.put(NW_CACHE_KEY, json, NW_CACHE_TTL);
    }
  } catch(e) {}
  return result;
}

// A net worth result is plausible only if investments came through and
// the weekly history was found. Zeros mean a failed/partial read.
function _nwLooksValid(r) {
  return r && !r.error &&
         typeof r.investments === 'number' && r.investments > 0 &&
         r.history && r.history.length > 0;
}

function invalidateNetWorthCache() {
  try { CacheService.getScriptCache().remove(NW_CACHE_KEY); } catch(e) {}
}

function _computeNetWorth() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pmSheet = ss.getSheetByName(PORTFOLIO_SHEET);
  if (!pmSheet) return { error: 'Portfolio Management sheet not found' };
  var values = readSheet(pmSheet);

  // -- Current investment accounts (rows 2-17, col B=label, C=value) --
  var accounts = {}, investments = 0, liquid = 0;
  var seenLabels = {};
  var badRows = [];
  // Account rows end where the weekly tracker begins -- found by label, not a
  // fixed 20-row window. The fixed window silently dropped whatever an
  // inserted row pushed past it ('Liquid' already fell out after the 'Max
  // Trump Account' insert; 'SDGR Options' was two inserts from the edge).
  var acctEnd = 20;
  for (var ae = 0; ae < Math.min(values.length, 40); ae++) {
    var a0 = String(values[ae][0]||'').trim(), a1 = String(values[ae][1]||'').trim();
    if (a0 === 'Net worth tracker' || a1 === 'Net worth tracker' || a1 === 'Date') { acctEnd = ae; break; }
  }
  values.slice(0, acctEnd).forEach(function(r) {
    var label = String(r[1]||'').trim(), val = parseFloat(r[2]);
    if (label === 'Net worth' || label === 'Net worth (ex SDGR)') return; // totals, not accounts
    if (label === 'Liquid' && isNaN(val)) return;                          // subtotal; a numeric one is read below
    if (isNaN(val)) {
      // An error value in a labelled row used to vanish silently -- e.g.
      // 'SDGR Options' showing #N/A dropped SDGR from net worth with no sign.
      if (label && typeof r[2] === 'string' && /^#/.test(r[2].trim())) badRows.push(label + ' = ' + r[2].trim());
      return;
    }
    if (label === 'Liquid') { liquid = val; return; }
    if (label && val > 0) {
      // Deduplicate: if label already seen, append a counter
      var key = label;
      if (seenLabels[label] !== undefined) {
        seenLabels[label]++;
        key = label + ' (' + seenLabels[label] + ')';
      } else {
        seenLabels[label] = 0;
      }
      accounts[key] = Math.round(val * 100) / 100;
    }
  });
  // Total investments. Was hardcoded to C18 (values[17][2]) -- a positional
  // read that silently returns 0 the moment a row is inserted or removed in
  // Portfolio Management, which is exactly what happened (accounts rendered
  // fine, the total showed $0). Now derived from the SAME account rows the
  // UI lists, so the total and its parts can never disagree, with a labelled
  // total used only as a cross-check.
  //
  // Cash-like accounts are excluded: Discover Savings is reported separately
  // as `cash`, so summing it here would double-count it in totalAssets.
  var investmentsDerived = 0, acctKey;
  for (acctKey in accounts) {
    if (/discover\s*savings/i.test(acctKey)) continue;
    investmentsDerived += accounts[acctKey];
  }
  investmentsDerived = Math.round(investmentsDerived * 100) / 100;

  // Cross-check against a labelled total row if one exists (searched by
  // label, never by row number).
  var investmentsStated = null;
  values.slice(0, 24).forEach(function(r) {
    var lbl = String(r[1]||'').trim();
    if (investmentsStated === null && /^total/i.test(lbl)) {
      var v = typeof r[2] === 'number' ? r[2] : parseFloat(r[2]);
      if (!isNaN(v)) investmentsStated = Math.round(v * 100) / 100;
    }
  });

  investments = investmentsDerived;
  var investmentsSource = 'derived from ' + Object.keys(accounts).length + ' account rows';
  var investmentsWarning = null;
  if (investmentsStated !== null && Math.abs(investmentsStated - investmentsDerived) > 1) {
    investmentsWarning = 'Portfolio Management total (' + investmentsStated +
      ') disagrees with the sum of its account rows (' + investmentsDerived +
      ') by ' + Math.round((investmentsStated - investmentsDerived) * 100) / 100 +
      '. Showing the summed rows; check for a stale total formula or a row outside its range.';
  }
  if (investmentsDerived <= 0) {
    investmentsWarning = 'No investment account rows were readable in Portfolio Management ' +
      '(expected labels in col B, values in col C, above the \'Net worth tracker\' header).';
  }
  if (badRows.length) {
    var badMsg = 'Portfolio Management col C shows an error for ' + badRows.join(', ') +
      ' -- excluded from investments until it resolves.';
    investmentsWarning = investmentsWarning ? (investmentsWarning + ' ' + badMsg) : badMsg;
  }

  // -- Weekly investment history (Portfolio Management rows 25+, cols B=date, C=value) --
  var history = [], inTracker = false;
  values.forEach(function(r) {
    if (String(r[0]||'').trim() === 'Net worth tracker' ||
        String(r[1]||'').trim() === 'Date') { inTracker = true; return; }
    if (!inTracker) return;
    var dateVal = r[1], worth = parseFloat(r[2]);
    if (!dateVal || isNaN(worth) || worth <= 0) return;
    var dateStr;
    if (dateVal instanceof Date) dateStr = dateVal.toISOString().split('T')[0];
    else if (typeof dateVal === 'number') dateStr = new Date((dateVal-25569)*86400*1000).toISOString().split('T')[0];
    else dateStr = String(dateVal).split('T')[0];
    if (dateStr) history.push({ date: dateStr, investments: Math.round(worth) });
  });

  // -- Cash: Discover Savings H4 = balance ex-NHSC (NHSC funds earmarked for student loans)
  // H4 is labeled 'ex. NHSC' -- this is the amount that's actually discretionary cash
  var cash = 0;
  var dsSheet = ss.getSheetByName('Discover Savings');
  if (dsSheet) {
    var dsVals = readSheet(dsSheet);
    // H4 = index 3 (row), col H = index 7 -- ex-NHSC balance
    if (dsVals.length > 3 && typeof dsVals[3][7] === 'number') {
      cash = dsVals[3][7];
    } else if (dsVals.length > 1 && typeof dsVals[1][3] === 'number') {
      // Fallback to D2 full balance if H4 not found
      cash = dsVals[1][3];
    }
  }

  // -- Physical assets: Physical Assets!E7 --
  var physicalAssets = 0;
  var paSheet = ss.getSheetByName('Physical Assets');
  if (paSheet) {
    var paVals = readSheet(paSheet);
    // E7 = index 6, col E = index 4
    if (paVals.length > 6 && typeof paVals[6][4] === 'number') physicalAssets = paVals[6][4];
  }

  // -- Liabilities --
  var mortgage = 0, studentLoans = 0;
  // Mortgage: the current principal balance is the SINGLE source of truth, held in
  // the Loans ledger (last row flagged paid) and read via readMortgageLedger(). The
  // mortgage tab reads the same value, so the two views can never disagree. We no
  // longer read the hand-typed Physical Assets!B8 (see INDEX: mortgage reconciliation).
  var mort = readMortgageLedger(ss);
  if (!mort.error && typeof mort.curBalance === 'number') {
    mortgage = mort.curBalance;
  } else {
    // Degrade gracefully, never silently: a failed ledger read must NOT book $0 of
    // mortgage debt (that overstates net worth by the full balance, and _nwLooksValid
    // does not check liabilities so it would cache the bad result). Fall back to the
    // legacy B8 cell and log loudly.
    if (paSheet) {
      var paVals2 = readSheet(paSheet);
      if (paVals2.length > 7 && typeof paVals2[7][1] === 'number') mortgage = paVals2[7][1];
    }
    Logger.log('netWorth: mortgage ledger unavailable (' + (mort.error || 'no curBalance') + '); fell back to Physical Assets!B8 = ' + mortgage);
  }
  // Student loans: Loans!D26 (index 25, col D = index 3)
  var loansVals = _loanTable();
  if (loansVals) {
    if (loansVals.length > 25 && typeof loansVals[25][3] === 'number') studentLoans = loansVals[25][3];
  }

  // -- Snapshots from Net Worth sheet --
  var snapshots = [];
  var nwSheet = ss.getSheetByName(NET_WORTH_SHEET);
  if (nwSheet) {
    var nwVals = readSheet(nwSheet);
    for (var i = 1; i < nwVals.length; i++) {
      var r = nwVals[i];
      var d = r[0];
      var dateStr;
      if (d instanceof Date) dateStr = d.toISOString().split('T')[0];
      else if (typeof d === 'number') dateStr = new Date((d-25569)*86400*1000).toISOString().split('T')[0];
      else dateStr = String(d||'').split('T')[0];
      if (!dateStr || dateStr.length < 8) continue;
      snapshots.push({
        date:           dateStr,
        investments:    typeof r[1]==='number' ? Math.round(r[1]) : null,
        cash:           typeof r[2]==='number' ? Math.round(r[2]) : null,
        physicalAssets: typeof r[3]==='number' ? Math.round(r[3]) : null,
        mortgage:       typeof r[4]==='number' ? Math.round(r[4]) : null,
        studentLoans:   typeof r[5]==='number' ? Math.round(r[5]) : null,
        carLoans:       typeof r[6]==='number' ? Math.round(r[6]) : null,
        fivetwonine:    typeof r[7]==='number' ? Math.round(r[7]) : null,
        netWorth:       typeof r[8]==='number' ? Math.round(r[8]) : null,
      });
    }
  }

  // -- Compute current net worth --
  var totalAssets     = investments + cash + physicalAssets;
  var totalLiabilities= mortgage + studentLoans;
  var netWorth        = Math.round((totalAssets - totalLiabilities) * 100) / 100;

  // -- 529 totals (separable accounts) --
  var fivetwonine = Math.round(((accounts['NY State 529 - Wesley']||0) + (accounts['NY State 529 - Maxwell']||0)) * 100) / 100;

  // -- $1M projections at 6%, 8%, 10% nominal annual return --
  var PROJECTION_TARGET = cfg().projectionTarget;
  var projections = [];
  if (history.length > 0) {
    var currentVal  = history[history.length - 1].investments || 0;
    var currentDate = new Date(history[history.length - 1].date);

    // TTM deposits: sum col D (index 3) from weekly tracker over past 52 weeks
    var ttmCutoff  = new Date(currentDate.getTime() - 365 * 24 * 60 * 60 * 1000);
    var ttmDeposits = 0;
    var inDep = false;
    for (var di = 0; di < values.length; di++) {
      var dr = values[di];
      if (!inDep) {
        if (String(dr[0]||'').trim() === 'Net worth tracker' ||
            String(dr[1]||'').trim() === 'Date') { inDep = true; }
        continue;
      }
      var depDate = dr[1], dep = parseFloat(dr[3]);
      if (!depDate || isNaN(dep) || dep <= 0) continue;
      var depD = depDate instanceof Date ? depDate : new Date((depDate - 25569) * 86400 * 1000);
      if (depD >= ttmCutoff) ttmDeposits += dep;
    }
    var weeklyContrib = ttmDeposits / 52;

    [0.06, 0.08, 0.10].forEach(function(rate) {
      var weeklyRate = Math.pow(1 + rate, 1/52) - 1;
      var val = currentVal;
      var weeks = 0;
      var points = [{ date: currentDate.toISOString().split('T')[0], value: Math.round(val) }];
      while (val < PROJECTION_TARGET && weeks < 52 * 15) {
        val = val * (1 + weeklyRate) + weeklyContrib;
        weeks++;
        if (weeks % 4 === 0) {
          var pd = new Date(currentDate.getTime() + weeks * 7 * 24 * 60 * 60 * 1000);
          points.push({ date: pd.toISOString().split('T')[0], value: Math.round(val) });
        }
      }
      var milestoneDate = null;
      if (val >= PROJECTION_TARGET) {
        var md = new Date(currentDate.getTime() + weeks * 7 * 24 * 60 * 60 * 1000);
        milestoneDate = md.toISOString().split('T')[0];
      }
      projections.push({
        rate:          rate,
        label:         Math.round(rate * 100) + '%',
        points:        points,
        milestone:     milestoneDate,
        weeklyContrib: Math.round(weeklyContrib),
      });
    });
  }

  return {
    investments:     Math.round(investments * 100) / 100,
    investmentsSource:  investmentsSource,
    investmentsWarning: investmentsWarning,
    cash:            Math.round(cash * 100) / 100,
    physicalAssets:  Math.round(physicalAssets * 100) / 100,
    mortgage:        Math.round(mortgage * 100) / 100,
    studentLoans:    Math.round(studentLoans * 100) / 100,
    carLoans:        0, // not tracked in sheet yet
    fivetwonine:     fivetwonine,
    liquid:          Math.round(liquid * 100) / 100,
    totalAssets:     Math.round(totalAssets * 100) / 100,
    totalLiabilities:Math.round(totalLiabilities * 100) / 100,
    netWorth:        netWorth,
    accounts:        accounts,
    history:         history,
    snapshots:       snapshots,
    projections:     projections,
    snapshotExists:  !!nwSheet,
    codeVersion:     'nw-2026-06-16-mortgage-ledger',
  };
}

// Create the Net Worth snapshot sheet if it doesn't exist
function ensureNetWorthSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(NET_WORTH_SHEET);
  if (sheet) return sheet;
  sheet = ss.insertSheet(NET_WORTH_SHEET);
  var headers = ['Date','Investments','Cash','Physical Assets','Mortgage','Student Loans','Car Loans','529 Balance','Net Worth'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#1a3a5c').setFontColor('#ffffff').setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 110);
  for (var i = 2; i <= headers.length; i++) sheet.setColumnWidth(i, 120);
  sheet.getRange(1, 1, 1, headers.length).setNumberFormat('@');
  SpreadsheetApp.flush();
  return sheet;
}

// Save a net worth snapshot row
function saveNetWorthSnapshot(p) {
  var sheet = ensureNetWorthSheet();
  var investments  = parseFloat(p.investments)  || 0;
  var cash         = parseFloat(p.cash)         || 0;
  var physical     = parseFloat(p.physicalAssets)|| 0;
  var mortgage     = parseFloat(p.mortgage)     || 0;
  var studentLoans = parseFloat(p.studentLoans) || 0;
  var carLoans     = parseFloat(p.carLoans)     || 0;
  var fivetwonine  = parseFloat(p.fivetwonine)  || 0;
  var netWorth     = investments + cash + physical - mortgage - studentLoans - carLoans;
  var dateObj      = p.date ? new Date(p.date + 'T12:00:00') : new Date();
  var row = [dateObj, investments, cash, physical, mortgage, studentLoans, carLoans, fivetwonine || '', Math.round(netWorth * 100) / 100];
  var lastRow = sheet.getLastRow();
  sheet.getRange(lastRow + 1, 1, 1, row.length).setValues([row]);
  sheet.getRange(lastRow + 1, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(lastRow + 1, 2, 1, row.length - 1).setNumberFormat('$#,##0');
  SpreadsheetApp.flush();
  return { ok: true, netWorth: Math.round(netWorth * 100) / 100, row: lastRow + 1 };
}


// ============================================================
// HSA RECEIPTS -- reimbursement-entitlement ledger
// The 'HSA Receipts' sheet holds one row per qualified medical expense. An
// out-of-pocket (funding=OOP) expense that has not been reimbursed is a
// tax-free withdrawal claim on the HSA; the receipt is its substantiation.
// Two jobs: total the outstanding claims (the unreimbursed pool) and make each
// claim reimbursable EXACTLY once (idempotency + the reimburse guards).
// Sheet layout (see INDEX section 8): B1 = current HSA balance (manual, blank
// if unknown), B2 = balance as-of date, header row 3, data rows 4+. Columns
// A..N: id, date_incurred, amount, provider, description, category, funding,
// receipt_link, reimbursed_amount, reimbursed_date, notes, source_file_id,
// needs_review, deleted (tombstone -- see deleteHsaReceipt).
// ============================================================
var HSA_SHEET         = 'HSA Receipts';
var HSA_CONTRIB_SHEET = 'HSA Contributions'; // date | amount | type(employee|employer|interest) | notes; header row 1, data row 2+
var HSA_CONTRIB_DATA_ROW = 2;
var HSA_DATA_ROW      = 4;          // 1-indexed first data row (headers on row 3)
var HSA_CACHE_VERSION = 'hsa_v6';   // v6: rows carry notes; tombstoned (col N) rows excluded. v5: date-aware balance (inflowsSince/outflowsSince; computedBalance now projects B1 forward) -- bump on getHsa response-shape change
var HSA_CACHE_KEY     = HSA_CACHE_VERSION + '_data';

function _hsaR2(x) { var f = parseFloat(x); return isNaN(f) ? 0 : Math.round(f * 100) / 100; }

function _hsaDateStr(v) {
  if (v instanceof Date && !isNaN(v.getTime()))
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var s = String(v == null ? '' : v).trim();
  return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : '';
}

// Pure rollup -- no sheet access, so testHsa() can call it with a fixture.
// rows: [{ id, dateIncurred, amount, provider, description, category, funding,
//          receiptLink, reimbursedAmount, reimbursedDate }]
// established: 'YYYY-MM-DD' or null (gate OFF when null -- cannot disqualify what
//   we cannot compare; the response flags established:null so the UI warns).
// hsaBalance: number or null (dependent metrics null when balance unknown).
function _hsaRollups(rows, established, hsaBalance) {
  var unreimbursed = 0, totalSubstantiated = 0;
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r        = rows[i];
    var amount   = _hsaR2(r.amount);
    var reimb    = _hsaR2(r.reimbursedAmount);
    var funding  = (String(r.funding || 'OOP').toUpperCase() === 'HSA') ? 'HSA' : 'OOP';
    var needsRev = !!r.needsReview;
    var qualified = true;
    if (established && r.dateIncurred) qualified = (String(r.dateIncurred) >= String(established));
    var status;
    if (needsRev)               status = 'needs_review';   // unverified import -- excluded from totals
    else if (funding === 'HSA') status = 'paid_direct';
    else if (reimb <= 0)        status = 'open';
    else if (reimb < amount)    status = 'partial';
    else                        status = 'reimbursed';
    // A draft (needs_review) is not yet trustworthy data, so it does not count
    // toward any total until you confirm it via the edit modal.
    if (qualified && !needsRev) {
      totalSubstantiated += amount;
      if (funding === 'OOP') unreimbursed += (amount - reimb);
    }
    out.push({
      id:               r.id,
      dateIncurred:     r.dateIncurred || '',
      amount:           amount,
      provider:         r.provider || '',
      description:      r.description || '',
      category:         r.category || '',
      funding:          funding,
      receiptLink:      r.receiptLink || '',
      notes:            r.notes || '',
      reimbursedAmount: reimb,
      reimbursedDate:   r.reimbursedDate || '',
      status:           status,
      qualified:        qualified,
      needsReview:      needsRev
    });
  }
  unreimbursed       = _hsaR2(unreimbursed);
  totalSubstantiated = _hsaR2(totalSubstantiated);
  var reimbursableNow = (hsaBalance == null) ? null : _hsaR2(Math.min(unreimbursed, hsaBalance));
  var stranded        = (hsaBalance == null) ? null : _hsaR2(Math.max(unreimbursed - hsaBalance, 0));
  return {
    rows:                out,
    unreimbursed:        unreimbursed,
    totalSubstantiated:  totalSubstantiated,
    reimbursableNow:     reimbursableNow,
    strandedEntitlement: stranded
  };
}

// Reimburse guards -- pure, returns an error string or null. Tested directly.
// row must carry { amount (number), funding, qualified }.
function _reimburseGuard(row, reimbursedAmount) {
  if (!row) return 'Receipt not found.';
  if (String(row.funding).toUpperCase() === 'HSA')
    return 'This expense was paid with the HSA card; it is not reimbursable.';
  if (!row.qualified)
    return 'This expense predates the HSA establishment date and does not qualify.';
  var a = parseFloat(reimbursedAmount);
  if (isNaN(a) || a < 0) return 'Reimbursement amount must be zero or more.';
  if (a > _hsaR2(row.amount) + 0.005) return 'Reimbursement exceeds the expense amount.';
  return null;
}

// Read the HSA Receipts data rows (row 4+) into parsed objects. Empty table
// (lastRow < 4) returns [] without ever calling getRange with 0 rows.
function _hsaReadRows(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < HSA_DATA_ROW) return [];
  var n      = lastRow - (HSA_DATA_ROW - 1);
  var values = sheet.getRange(HSA_DATA_ROW, 1, n, 14).getValues(); // A..N (M = needs_review, N = deleted)
  var rows   = [];
  for (var i = 0; i < values.length; i++) {
    var v  = values[i];
    var id = v[0];
    if ((id === '' || id == null) && (v[2] === '' || v[2] == null)) continue; // blank spacer
    rows.push({
      id:               (typeof id === 'number') ? id : String(id),
      dateIncurred:     _hsaDateStr(v[1]),
      amount:           v[2],
      provider:         v[3],
      description:      v[4],
      category:         v[5],
      funding:          v[6],
      receiptLink:      (v[7] == null) ? '' : String(v[7]),
      reimbursedAmount: v[8],
      reimbursedDate:   _hsaDateStr(v[9]),
      notes:            (v[10] == null) ? '' : String(v[10]),
      sourceFileId:     (v[11] == null) ? '' : String(v[11]),
      needsReview:      (v[12] === true || String(v[12]).toUpperCase() === 'TRUE'),
      deleted:          (v[13] === true || String(v[13]).toUpperCase() === 'TRUE'),
      rowNum:           HSA_DATA_ROW + i
    });
  }
  return rows;
}

// Reads the optional HSA Contributions sheet -> [{date, amount, type}].
// Returns [] when the sheet is absent (plan-year balance/contrib gauges then
// hide; the deductible tracker still works off receipts alone).
function _hsaReadContributions(ss) {
  var sheet = ss.getSheetByName(HSA_CONTRIB_SHEET);
  if (!sheet) return null; // null => sheet not present (distinct from empty)
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return [];
  var lastCol = Math.max(sheet.getLastColumn(), 3);
  var all = sheet.getRange(1, 1, lastRow, lastCol).getValues();

  // Locate columns by header NAME (robust to reordering); fall back to fixed
  // positions date|amount|type if no header row is present.
  var hdr = [];
  for (var h = 0; h < all[0].length; h++) hdr.push(String(all[0][h] || '').trim().toLowerCase());
  var ai = hdr.indexOf('amount'), di = hdr.indexOf('date'), ti = hdr.indexOf('type');
  var hasHeader = (ai >= 0 || di >= 0);
  if (ai < 0) ai = 1;
  if (di < 0) di = 0;
  if (ti < 0) ti = 2;

  var out = [];
  for (var i = (hasHeader ? 1 : 0); i < all.length; i++) {
    // Strip $/commas/spaces so text-formatted amounts still parse.
    var amt = parseFloat(String(all[i][ai]).replace(/[$,\s]/g, ''));
    if (isNaN(amt) || amt === 0) continue; // blank/zero/unparseable spacer rows
    out.push({
      date:   _hsaDateStr(all[i][di]),
      amount: _hsaR2(amt),
      type:   String(all[i][ti] || 'employee').trim().toLowerCase()
    });
  }
  return out;
}

// Pure plan-year metrics -- no sheet access, so testHsaPlanYear() can fixture it.
//   rolled:   _hsaRollups output rows (have dateIncurred, amount, funding,
//             reimbursedAmount, qualified, needsReview).
//   contribs: [{date, amount, type}] or null (sheet absent).
//   hsaBalance: B1 number or null.  balanceAsOf: B2 'YYYY-MM-DD' or null.
//   cfg fields: deductible (num|null), contribLimit (num|null), resetMonth (1-12).
//   nowStr: 'YYYY-MM-DD' today (injected for testability).
// Balance reconciliation is done AS OF the B1 anchor date (balanceAsOf): the
// reconstruction through B2 is compared to B1 (drift should be ~unlogged
// interest), and the displayed balance projects B1 forward by activity logged
// since B2 -- so a stale B1 doesn't masquerade as drift. Card spend leaves cash
// regardless of qualification, so ALL funding=HSA rows count as outflow (incl.
// needs_review); the deductible total, by contrast, excludes unverified drafts.
// Interest is an inflow (type='interest') but is NOT a contribution toward the
// IRS limit, so the limit gauge counts employee+employer only.
function _hsaPlanYear(rolled, contribs, hsaBalance, balanceAsOf, deductible, contribLimit, resetMonth, nowStr) {
  resetMonth = (resetMonth >= 1 && resetMonth <= 12) ? resetMonth : 1;
  var y = parseInt(nowStr.slice(0, 4), 10);
  var m = parseInt(nowStr.slice(5, 7), 10);
  function pad2(x) { return (x < 10 ? '0' : '') + x; }
  var startYear = (m >= resetMonth) ? y : (y - 1);
  var planYearStart = startYear + '-' + pad2(resetMonth) + '-01'; // deductible window
  var calYearStart  = y + '-01-01';                               // contribution-limit window (always calendar)

  // Deductible: qualified incurred expenses (any funding) this plan year, drafts excluded
  var deductibleYtd = 0;
  for (var i = 0; i < rolled.length; i++) {
    var r = rolled[i];
    if (r.needsReview || !r.qualified) continue;
    if (r.dateIncurred && String(r.dateIncurred) >= planYearStart) deductibleYtd += _hsaR2(r.amount);
  }
  deductibleYtd = _hsaR2(deductibleYtd);

  // --- Balance: reconcile AS OF B2, then project B1 forward to now ---
  var asOf = balanceAsOf || null;
  var hasContrib = (contribs != null);

  // Inflows split by whether they predate the B1 anchor date
  var inThru = 0, inAfter = 0, contribYtd = 0;
  if (hasContrib) {
    for (var k = 0; k < contribs.length; k++) {
      var c = contribs[k];
      if (!asOf || (c.date && c.date <= asOf)) inThru += c.amount; else inAfter += c.amount;
      if ((c.type === 'employee' || c.type === 'employer') && c.date && c.date >= calYearStart)
        contribYtd += c.amount;                              // interest does NOT count toward the limit
    }
  }
  // Outflows: card spend (dated at dateIncurred) + reimbursements (at reimbursedDate)
  var outThru = 0, outAfter = 0;
  for (var j = 0; j < rolled.length; j++) {
    var rr = rolled[j];
    if (String(rr.funding).toUpperCase() === 'HSA') {
      var dd = rr.dateIncurred || '';
      if (!asOf || (dd && dd <= asOf)) outThru += _hsaR2(rr.amount); else outAfter += _hsaR2(rr.amount);
    }
    var rb = _hsaR2(rr.reimbursedAmount);
    if (rb > 0) {
      var rdd = rr.reimbursedDate || rr.dateIncurred || '';
      if (!asOf || (rdd && rdd <= asOf)) outThru += rb; else outAfter += rb;
    }
  }
  inThru = _hsaR2(inThru); inAfter = _hsaR2(inAfter);
  outThru = _hsaR2(outThru); outAfter = _hsaR2(outAfter);
  contribYtd = _hsaR2(contribYtd);

  var computedThruB2 = _hsaR2(inThru - outThru);          // reconstruction at the B1 date
  // Displayed balance: project the authoritative B1 forward by since-B2 activity.
  // No B1 -> show the from-scratch reconstruction. No B2 -> can't project, so
  // also show the reconstruction (drift then compares against all-time).
  var computedBalance;
  if (!hasContrib) computedBalance = null;
  else if (hsaBalance == null || !asOf) computedBalance = computedThruB2;
  else computedBalance = _hsaR2(hsaBalance + inAfter - outAfter);
  // Drift = anchor minus the as-of-B2 reconstruction (~unlogged interest); like-for-like dates.
  var drift = (!hasContrib || hsaBalance == null) ? null : _hsaR2(hsaBalance - computedThruB2);

  return {
    planYearStart:       planYearStart,
    planYearLabel:       (resetMonth === 1) ? String(startYear) : (planYearStart + ' \u2192 ' + (startYear + 1) + '-' + pad2(resetMonth) + '-01'),
    deductibleResetMonth: resetMonth,
    deductible:          (deductible == null) ? null : _hsaR2(deductible),
    deductibleYtd:       deductibleYtd,
    deductibleRemaining: (deductible == null) ? null : _hsaR2(Math.max(deductible - deductibleYtd, 0)),
    deductiblePct:       (deductible == null || deductible <= 0) ? null : Math.round(Math.min(deductibleYtd / deductible, 1) * 100),
    contribYtd:          hasContrib ? contribYtd : null,
    contribLimit:        (contribLimit == null) ? null : _hsaR2(contribLimit),
    contribRoom:         (!hasContrib || contribLimit == null) ? null : _hsaR2(Math.max(contribLimit - contribYtd, 0)),
    computedBalance:     computedBalance,
    balanceInflows:      hasContrib ? _hsaR2(inThru + inAfter) : null,
    balanceOutflows:     _hsaR2(outThru + outAfter),
    inflowsSince:        hasContrib ? inAfter : null,
    outflowsSince:       outAfter,
    drift:               drift,
    contribLogged:       hasContrib,
    contribRows:         hasContrib ? contribs.length : 0
  };
}

// -- GET: HSA receipts + rollups -------------------------------
function getHsa() {
  var cache = CacheService.getScriptCache();
  try { var hit = cache.get(HSA_CACHE_KEY); if (hit) return JSON.parse(hit); } catch (e) {}

  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(HSA_SHEET);
  if (!sheet) return { error: 'Sheet not found: ' + HSA_SHEET };

  // B1 = balance (blank => unknown => null, NEVER 0); B2 = as-of date.
  var b1          = sheet.getRange(1, 2).getValue();
  var hsaBalance  = (b1 === '' || b1 == null || isNaN(parseFloat(b1))) ? null : _hsaR2(b1);
  var balanceAsOf = _hsaDateStr(sheet.getRange(2, 2).getValue()) || null;

  var c = cfg();
  var established = c.hsaEstablished || null;
  var live = _hsaReadRows(sheet).filter(function (r) { return !r.deleted; }); // col N tombstones excluded everywhere
  var roll = _hsaRollups(live, established, hsaBalance);

  var contribs = _hsaReadContributions(ss);
  var nowStr   = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var plan = _hsaPlanYear(roll.rows, contribs, hsaBalance, balanceAsOf,
    c.hsaDeductible, c.hsaContribLimit, c.hsaDeductibleResetMonth, nowStr);

  var result = {
    established:         established,
    hsaBalance:         hsaBalance,
    balanceAsOf:        balanceAsOf,
    unreimbursed:       roll.unreimbursed,
    reimbursableNow:    roll.reimbursableNow,
    totalSubstantiated: roll.totalSubstantiated,
    strandedEntitlement: roll.strandedEntitlement,
    planYear:           plan,
    rows:               roll.rows
  };
  try { cache.put(HSA_CACHE_KEY, JSON.stringify(result), 300); } catch (e) {}
  return result;
}

function invalidateHsaCache() {
  try { CacheService.getScriptCache().remove(HSA_CACHE_KEY); } catch (e) {}
}

// -- POST: reimburse a receipt (absolute reimbursed_amount) ----
// Sets reimbursed_amount to an ABSOLUTE value (idempotent-friendly: a retry
// writes the same number). Locates the row BY id (linear scan), never by
// position, and only updates cells in place -- so it cannot hit the stale-row
// -index bug class. Wrapped in _withIdem in both routers.
function reimburseReceipt(p) {
  var id = (p.id == null) ? '' : String(p.id);
  if (!id) return { error: 'Missing receipt id.' };

  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(HSA_SHEET);
  if (!sheet) return { error: 'Sheet not found: ' + HSA_SHEET };

  invalidateSheet(HSA_SHEET);
  var values = readSheet(sheet);
  var rowNum = -1, amount = 0, funding = 'OOP', dateIncurred = '';
  for (var i = HSA_DATA_ROW - 1; i < values.length; i++) {
    if (String(values[i][0]) === id) {
      if (values[i][13] === true || String(values[i][13]).toUpperCase() === 'TRUE') return { error: 'Receipt ' + id + ' is deleted.' };
      rowNum       = i + 1;
      amount       = _hsaR2(values[i][2]);
      funding      = String(values[i][6] || 'OOP');
      dateIncurred = _hsaDateStr(values[i][1]);
      break;
    }
  }
  if (rowNum < 0) return { error: 'Receipt not found: ' + id };

  var established = cfg().hsaEstablished || null;
  var qualified   = !(established && dateIncurred) || (String(dateIncurred) >= String(established));
  var guard = _reimburseGuard({ amount: amount, funding: funding, qualified: qualified }, p.reimbursedAmount);
  if (guard) return { error: guard };

  var amt  = _hsaR2(p.reimbursedAmount);
  var dStr = _hsaDateStr(p.reimbursedDate) || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  sheet.getRange(rowNum, 9).setValue(amt).setNumberFormat('$#,##0.00');
  if (amt > 0) sheet.getRange(rowNum, 10).setValue(new Date(dStr + 'T12:00:00')).setNumberFormat('yyyy-mm-dd');
  else         sheet.getRange(rowNum, 10).clearContent(); // un-reimburse -> clear the date
  SpreadsheetApp.flush();
  invalidateHsaCache();
  return { ok: true, id: id, reimbursedAmount: amt, reimbursedDate: (amt > 0 ? dStr : '') };
}

// -- POST: add a new receipt row -------------------------------
// Plain append -- HSA Receipts has no formulas or sections below the data
// block, so this is a single setValues call. LockService guards id
// assignment: two near-simultaneous adds must never compute the same
// "next id" (a duplicate id corrupts every by-id lookup). Wrapped in
// _withIdem in both routers for retry-safety.
// Split into _hsaPrepRow (validate, pure) + _hsaAppendRow (write, assumes the
// caller holds the script lock) so scanHsaFolder can append under ITS lock.
// Previously the scan called addHsaReceipt, whose releaseLock() released the
// scan's own (reentrant) lock after the first file.
// Dedup (2026-10): a txn-originated draft (needsReview, no sourceFileId) is
// checked against existing rows -- exact date+amount match => no new row
// (returns duplicateOf); same amount within HSA_DUP_WINDOW_DAYS => created but
// noted "possible duplicate of #id" so both are visible and one can be deleted.
function addHsaReceipt(p, sheetNameOverride) {
  var prep = _hsaPrepRow(p);
  if (prep.error) return prep;

  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetNameOverride || HSA_SHEET);
  if (!sheet) return { error: 'Sheet not found: ' + (sheetNameOverride || HSA_SHEET) };

  var lock = LockService.getScriptLock();
  var gotLock = false;
  try { gotLock = lock.tryLock(5000); } catch (e) {}
  if (!gotLock) return { error: 'Could not acquire lock -- please try again.' };

  try {
    if (prep.draft && !prep.sourceFileId && prep.amount > 0) {
      var dup = _hsaFindDup(_hsaReadRows(sheet),
        { dateIncurred: prep.dateStr, amount: prep.amount }, { requireUnlinked: false });
      if (dup && dup.kind === 'exact')
        return { ok: true, id: dup.id, duplicateOf: dup.id, created: false };
      if (dup && dup.kind === 'near')
        prep.notes = _hsaJoinNote(prep.notes, 'Possible duplicate of #' + dup.id + ' (same amount, date within ' + HSA_DUP_WINDOW_DAYS + 'd)');
    }
    var res = _hsaAppendRow(sheet, prep);
    invalidateSheet(sheetNameOverride || HSA_SHEET);
    invalidateHsaCache();
    return res;
  } finally {
    lock.releaseLock();
  }
}

// Validate + normalize an add payload. Pure. Draft (needsReview) tolerates a
// missing date/amount so a malformed import can be stored for review.
function _hsaPrepRow(p) {
  var draft = !!p.needsReview;
  var amount = parseFloat(p.amount);
  if (draft) { if (isNaN(amount) || amount < 0) amount = 0; }
  else       { if (isNaN(amount) || amount <= 0) return { error: 'Amount must be a positive number.' }; }
  var dateStr = String(p.dateIncurred || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
    if (draft) dateStr = '';
    else return { error: 'Invalid or missing date incurred.' };
  }
  var receiptLink = String(p.receiptLink || '').trim();
  if (receiptLink && !/^https?:\/\//i.test(receiptLink))
    return { error: 'Receipt link must start with http:// or https://' };
  return {
    draft: draft, amount: _hsaR2(amount), dateStr: dateStr,
    funding: (String(p.funding || 'OOP').toUpperCase() === 'HSA') ? 'HSA' : 'OOP',
    provider: String(p.provider || '').trim(), description: String(p.description || '').trim(),
    category: String(p.category || '').trim(), receiptLink: receiptLink,
    notes: String(p.notes || '').trim(), sourceFileId: String(p.sourceFileId || '')
  };
}

// Append one prepared row. CALLER MUST HOLD the script lock. id = max id in
// col A + 1; deleted rows are tombstoned (col N), never removed, so the max
// never decreases and ids are never reused.
function _hsaAppendRow(sheet, prep) {
  var lastRow = sheet.getLastRow();
  var maxId = 0;
  if (lastRow >= HSA_DATA_ROW) {
    var ids = sheet.getRange(HSA_DATA_ROW, 1, lastRow - HSA_DATA_ROW + 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      var n = parseInt(ids[i][0], 10);
      if (!isNaN(n) && n > maxId) maxId = n;
    }
  }
  var newId = maxId + 1;
  var insertRow = Math.max(lastRow + 1, HSA_DATA_ROW);
  // A..N: id, date, amount, provider, description, category, funding, link,
  // reimbursed_amount, reimbursed_date, notes, source_file_id, needs_review, deleted
  var row = [
    newId, (prep.dateStr ? new Date(prep.dateStr + 'T12:00:00') : ''), prep.amount,
    prep.provider, prep.description, prep.category, prep.funding, prep.receiptLink, '', '',
    prep.notes, prep.sourceFileId, (prep.draft ? 'TRUE' : ''), ''
  ];
  sheet.getRange(insertRow, 1, 1, row.length).setValues([row]);
  sheet.getRange(insertRow, 1).setNumberFormat('0');
  if (prep.dateStr) sheet.getRange(insertRow, 2).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(insertRow, 3).setNumberFormat('$#,##0.00');
  SpreadsheetApp.flush();
  return { ok: true, id: newId, row: insertRow, needsReview: prep.draft, created: true };
}

function _hsaJoinNote(a, b) { return a ? (a + ' | ' + b) : b; }

// -- Duplicate detection (pure; unit-tested by testHsaDedup) ---------------
var HSA_DUP_WINDOW_DAYS = 7;

// Drive file id from a Drive URL (/d/<id>/... or ?id=<id>); '' if none.
function _hsaDriveId(link) {
  var s = String(link || '');
  var m = /\/d\/([A-Za-z0-9_-]{20,})/.exec(s) || /[?&]id=([A-Za-z0-9_-]{20,})/.exec(s);
  return m ? m[1] : '';
}

function _hsaDayNum(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  return m ? Date.UTC(+m[1], +m[2] - 1, +m[3]) / 86400000 : null;
}

// rows: _hsaReadRows output (needs id, dateIncurred, amount, sourceFileId,
//   receiptLink, deleted). cand: { fileId?, dateIncurred, amount }.
// opts.requireUnlinked: true for the folder scan -- an existing row already
//   tied to a DIFFERENT file is a different receipt, never a content match.
// Returns null or { kind, id, row } with kind in priority order:
//   'file'  -- row's col L or its receipt link points at this exact Drive file
//              (checked across deleted rows too: a deleted receipt stays deleted)
//   'exact' -- same date AND same amount (to the cent)
//   'near'  -- same amount, dates within HSA_DUP_WINDOW_DAYS (or a date missing)
function _hsaFindDup(rows, cand, opts) {
  var requireUnlinked = !!(opts && opts.requireUnlinked);
  var i, r;
  if (cand.fileId) {
    for (i = 0; i < rows.length; i++) {
      r = rows[i];
      if (String(r.sourceFileId || '') === cand.fileId || _hsaDriveId(r.receiptLink) === cand.fileId)
        return { kind: 'file', id: r.id, row: r };
    }
  }
  var amt = _hsaR2(cand.amount);
  if (!(amt > 0)) return null;
  var cDay = _hsaDayNum(cand.dateIncurred);
  var near = null;
  for (i = 0; i < rows.length; i++) {
    r = rows[i];
    if (r.deleted) continue;
    if (requireUnlinked && (r.sourceFileId || _hsaDriveId(r.receiptLink))) continue;
    if (Math.abs(_hsaR2(r.amount) - amt) >= 0.005) continue;
    var rDay = _hsaDayNum(r.dateIncurred);
    if (cDay != null && rDay != null && cDay === rDay) return { kind: 'exact', id: r.id, row: r };
    if (!near && (cDay == null || rDay == null || Math.abs(cDay - rDay) <= HSA_DUP_WINDOW_DAYS))
      near = { kind: 'near', id: r.id, row: r };
  }
  return near;
}

function _hsaFindById(sheet, id) {
  var rows = _hsaReadRows(sheet);
  for (var i = 0; i < rows.length; i++) if (String(rows[i].id) === String(id)) return rows[i];
  return null;
}

// Parse a receipt filename of the form  DATE~provider~amount.pdf  into fields.
// Pure -- unit-tested by testParseReceiptName. Delimiter is '~' (NOT '_' or
// '-') so provider may contain spaces, underscores, and hyphens. Strict:
// returns { error } on anything that doesn't match exactly, so the scan SKIPS
// (and reports) a malformed name rather than guessing a wrong date/amount.
function _parseReceiptName(fname) {
  var base = String(fname || '').replace(/\.pdf$/i, '');
  var parts = base.split('~');
  if (parts.length !== 3) return { error: 'name must be DATE~provider~amount.pdf' };
  var date     = parts[0].trim();
  var provider = parts[1].trim();
  var amtStr   = parts[2].trim().replace(/[$,]/g, '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { error: 'bad date (need YYYY-MM-DD)' };
  if (!provider) return { error: 'missing provider' };
  var amount = parseFloat(amtStr);
  if (isNaN(amount) || amount <= 0) return { error: 'bad amount' };
  return { date: date, provider: provider, amount: amount };
}

// True only for a calendar-valid YYYY-MM-DD (rejects 2026-13-99 etc.).
function _isRealDate(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s));
  if (!m) return false;
  var y = +m[1], mo = +m[2], d = +m[3];
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return false;
  var dt = new Date(y, mo - 1, d);
  return dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d;
}

// Best-effort field extraction for a filename that FAILED strict parsing.
// Tolerates '~' or '_' delimiters; pulls a valid date and a positive amount
// from whatever chunks it can, the rest becomes the provider. Used by the scan
// to import a "slightly wrong" name as an editable draft rather than skipping
// it. Returns {date, amount, provider} with empties where nothing was found;
// the caller skips only when BOTH date and amount are empty (likely not a
// receipt at all). Pure -- unit-tested.
function _bestEffortReceipt(fname) {
  var base  = String(fname || '').replace(/\.pdf$/i, '');
  var parts = base.split(/[~_]/);
  var date = '', amount = 0, prov = [];
  for (var i = 0; i < parts.length; i++) {
    var p = parts[i].trim();
    if (!p) continue;
    if (!date && _isRealDate(p)) { date = p; continue; }
    if (!amount && /^\$?[\d,]+(\.\d{1,2})?$/.test(p)) {
      var n = parseFloat(p.replace(/[$,]/g, ''));
      if (!isNaN(n) && n > 0) { amount = n; continue; }
    }
    prov.push(p);
  }
  return { date: date, amount: amount, provider: prov.join(' ').trim() };
}

// -- POST: edit an existing receipt (and clear needs_review) ----------------
// The general correction path -- fixes a malformed-import draft OR any row with
// a wrong field, in the dashboard rather than the Sheet. Locates by id (never
// position). Validates strictly (a correction must be valid), writes the
// editable fields, and clears col M so the row starts counting toward totals.
// Reimbursed amount/date are NOT editable here -- that stays on reimburseReceipt
// so its guards/idempotency remain the single path that moves money.
function updateHsaReceipt(p, sheetNameOverride) {
  var id = (p.id == null) ? '' : String(p.id);
  if (!id) return { error: 'Missing receipt id.' };
  var amount = parseFloat(p.amount);
  if (isNaN(amount) || amount <= 0) return { error: 'Amount must be a positive number.' };
  var dateStr = String(p.dateIncurred || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) return { error: 'Invalid or missing date incurred.' };
  var funding = (String(p.funding || 'OOP').toUpperCase() === 'HSA') ? 'HSA' : 'OOP';
  var receiptLink = String(p.receiptLink || '').trim();
  if (receiptLink && !/^https?:\/\//i.test(receiptLink))
    return { error: 'Receipt link must start with http:// or https://' };

  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetNameOverride || HSA_SHEET);
  if (!sheet) return { error: 'Sheet not found: ' + (sheetNameOverride || HSA_SHEET) };

  invalidateSheet(sheetNameOverride || HSA_SHEET);
  var values = readSheet(sheet);
  var rowNum = -1;
  for (var i = HSA_DATA_ROW - 1; i < values.length; i++) {
    if (String(values[i][0]) === id) {
      if (values[i][13] === true || String(values[i][13]).toUpperCase() === 'TRUE') return { error: 'Receipt ' + id + ' is deleted.' };
      rowNum = i + 1; break;
    }
  }
  if (rowNum < 0) return { error: 'Receipt not found: ' + id };

  // Cols B..H = date, amount, provider, description, category, funding, link
  sheet.getRange(rowNum, 2).setValue(new Date(dateStr + 'T12:00:00')).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(rowNum, 3).setValue(_hsaR2(amount)).setNumberFormat('$#,##0.00');
  sheet.getRange(rowNum, 4).setValue(String(p.provider || '').trim());
  sheet.getRange(rowNum, 5).setValue(String(p.description || '').trim());
  sheet.getRange(rowNum, 6).setValue(String(p.category || '').trim());
  sheet.getRange(rowNum, 7).setValue(funding);
  sheet.getRange(rowNum, 8).setValue(receiptLink);
  sheet.getRange(rowNum, 13).setValue(''); // clear needs_review -- row is now confirmed
  SpreadsheetApp.flush();
  invalidateHsaCache();
  return { ok: true, id: id, row: rowNum };
}

// -- POST: approve a needs_review draft as-is ------------------------------
// "The stored fields are right" -- clears col M without rewriting anything else
// (Edit is the path for changing fields). Refuses a draft that is still missing
// a valid date or a positive amount: approving it would put an undatable or
// $0 row into the totals. Idempotent by construction; also _withIdem-wrapped.
function approveHsaReceipt(p, sheetNameOverride) {
  var id = (p.id == null) ? '' : String(p.id);
  if (!id) return { error: 'Missing receipt id.' };
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetNameOverride || HSA_SHEET);
  if (!sheet) return { error: 'Sheet not found: ' + (sheetNameOverride || HSA_SHEET) };
  var r = _hsaFindById(sheet, id);
  if (!r || r.deleted) return { error: 'Receipt not found: ' + id };
  if (!r.needsReview) return { ok: true, id: id, already: true };
  if (!_isRealDate(r.dateIncurred) || !(_hsaR2(r.amount) > 0))
    return { error: 'Receipt ' + id + ' is missing a valid date or amount -- use Edit to fill it in.' };
  sheet.getRange(r.rowNum, 13).setValue('');
  SpreadsheetApp.flush();
  invalidateSheet(sheetNameOverride || HSA_SHEET);
  invalidateHsaCache();
  return { ok: true, id: id };
}

// -- POST: delete a receipt (tombstone, col N = TRUE) ----------------------
// Soft delete on purpose: (1) a hard-deleted scanned row loses its col-L fileId
// and the next folder scan would re-import the file; (2) the row's id stays
// occupied, so max+1 id assignment never reuses it; (3) undo = clear N in the
// Sheet. Every reader skips tombstones. Refuses a row with a recorded
// reimbursement: that is the record of a real withdrawal -- zero it via
// Reimburse first so dropping it is deliberate.
function deleteHsaReceipt(p, sheetNameOverride) {
  var id = (p.id == null) ? '' : String(p.id);
  if (!id) return { error: 'Missing receipt id.' };
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetNameOverride || HSA_SHEET);
  if (!sheet) return { error: 'Sheet not found: ' + (sheetNameOverride || HSA_SHEET) };
  var r = _hsaFindById(sheet, id);
  if (!r) return { error: 'Receipt not found: ' + id };
  if (r.deleted) return { ok: true, id: id, already: true };
  if (_hsaR2(r.reimbursedAmount) > 0)
    return { error: 'Receipt ' + id + ' has a recorded reimbursement of $' + _hsaR2(r.reimbursedAmount).toFixed(2) +
      '. Set its reimbursement to 0 first, then delete.' };
  sheet.getRange(r.rowNum, 14).setValue('TRUE');
  SpreadsheetApp.flush();
  invalidateSheet(sheetNameOverride || HSA_SHEET);
  invalidateHsaCache();
  return { ok: true, id: id };
}

// Place one Drive file onto the sheet given its already-derived fields.
// CALLER MUST HOLD the script lock. Shared by scanHsaFolder and
// uploadHsaReceipt so both paths apply identical content dedup (the 'file'
// fast path is the scan's own concern -- an upload's file is always new).
// Mutates rows (the caller's in-memory view) so later placements see it.
// Returns one of:
//   { kind:'linked',  id, row }                -- exact date+amount match on an
//                                                 unlinked row; file attached to it
//   { kind:'created', id, needsReview, dupOf }  -- new row (dupOf set => near-dup draft)
//   { kind:'skipped', reason }                 -- fields failed validation
function _hsaPlaceReceipt(sheet, rows, addArgs, fileId) {
  var dup = _hsaFindDup(rows, { dateIncurred: addArgs.dateIncurred, amount: addArgs.amount }, { requireUnlinked: true });
  if (dup && dup.kind === 'exact') {
    sheet.getRange(dup.row.rowNum, 12).setValue(fileId);
    if (!dup.row.receiptLink) { sheet.getRange(dup.row.rowNum, 8).setValue(addArgs.receiptLink); dup.row.receiptLink = addArgs.receiptLink; }
    dup.row.sourceFileId = fileId;
    return { kind: 'linked', id: dup.id, row: dup.row };
  }
  var dupOf = null;
  if (dup && dup.kind === 'near') {
    addArgs.needsReview = true;
    addArgs.notes = _hsaJoinNote(addArgs.notes, 'Possible duplicate of #' + dup.id + ' (same amount, date within ' + HSA_DUP_WINDOW_DAYS + 'd)');
    dupOf = dup.id;
  }
  var prep = _hsaPrepRow(addArgs);
  if (prep.error) return { kind: 'skipped', reason: prep.error };
  var res = _hsaAppendRow(sheet, prep);
  rows.push({ id: res.id, rowNum: res.row, dateIncurred: prep.dateStr, amount: prep.amount,
              provider: prep.provider, description: prep.description, category: prep.category,
              receiptLink: prep.receiptLink, sourceFileId: fileId, needsReview: prep.draft, deleted: false });
  return { kind: 'created', id: res.id, needsReview: !!res.needsReview, dupOf: dupOf };
}

// -- POST: upload a receipt photo (client-built PDF) into the receipt folder --
// The client photographs the receipt, re-encodes it as JPEG and wraps it in a
// one-page PDF, so no server-side image conversion is involved. This saves it
// to Config!hsa_receipt_folder under the scan's naming convention, then places
// it via _hsaPlaceReceipt -- the scan's own logic -- so the two paths cannot
// disagree. The next folder scan sees the file's id in col L and skips it.
// _withIdem-wrapped in both routers: a retried request must NOT create a
// second file (two files = two fileIds = two rows the scan cannot dedup).
// On any placement failure the new file is trashed, so a user retry after an
// error never leaves a stray copy for the scan to import.
var HSA_UPLOAD_MAX_BYTES = 10 * 1024 * 1024;

// Provider text made filename-safe: '~' is the field delimiter, the rest are
// path/Drive-hostile. Pure.
function _hsaSafeProvider(s) {
  return String(s || '').replace(/[~\/\\:*?"<>|\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80);
}

// Fields -> conventional filename DATE~provider~amount.pdf, verified by
// round-tripping through the scan's own parser (one parser, two writers).
// Pure -- unit-tested by testHsaReceiptFileName. Returns {name, provider,
// amount} or {error}.
function _hsaReceiptFileName(dateStr, provider, amount) {
  var prov = _hsaSafeProvider(provider);
  if (!prov) return { error: 'Provider is required -- it is part of the receipt filename.' };
  if (!_isRealDate(dateStr)) return { error: 'Invalid or missing date incurred.' };
  var amt = _hsaR2(amount);
  if (!(amt > 0)) return { error: 'Amount must be a positive number.' };
  var name = dateStr + '~' + prov + '~' + amt.toFixed(2) + '.pdf';
  var back = _parseReceiptName(name);
  if (back.error || back.date !== dateStr || back.provider !== prov || Math.abs(back.amount - amt) >= 0.005)
    return { error: 'Filename round-trip failed for "' + name + '"' + (back.error ? ': ' + back.error : '') };
  return { name: name, provider: prov, amount: amt };
}

function uploadHsaReceipt(p) {
  var dateStr = String(p.dateIncurred || '').trim();
  var fn = _hsaReceiptFileName(dateStr, p.provider, p.amount);
  if (fn.error) return fn;

  var b64 = String(p.pdfBase64 || '');
  if (!b64) return { error: 'No receipt image received.' };
  var bytes;
  try { bytes = Utilities.base64Decode(b64); }
  catch (e) { return { error: 'Receipt data is not valid base64.' }; }
  if (bytes.length > HSA_UPLOAD_MAX_BYTES)
    return { error: 'Receipt file too large (' + Math.round(bytes.length / 1024) + ' KB; max ' + Math.round(HSA_UPLOAD_MAX_BYTES / 1024) + ' KB).' };
  // '%PDF-' magic (37 80 68 70 45; all < 128 so Java's signed bytes compare directly)
  if (bytes.length < 5 || bytes[0] !== 37 || bytes[1] !== 80 || bytes[2] !== 68 || bytes[3] !== 70 || bytes[4] !== 45)
    return { error: 'Upload is not a PDF.' };

  var folderId = cfg().hsaReceiptFolder;
  if (!folderId) return { error: 'Set hsa_receipt_folder in Config (the Drive folder ID).' };
  var folder;
  try { folder = DriveApp.getFolderById(folderId); }
  catch (e) { return { error: 'Cannot open Drive folder (check the ID and that the script can access it): ' + e.message }; }

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HSA_SHEET);
  if (!sheet) return { error: 'Sheet not found: ' + HSA_SHEET };

  var lock = LockService.getScriptLock();
  var gotLock = false;
  try { gotLock = lock.tryLock(20000); } catch (e) {}
  if (!gotLock) return { error: 'Receipts are busy (a scan may be running) -- try again in a moment.' };

  try {
    var rows = _hsaReadRows(sheet);
    var file;
    try { file = folder.createFile(Utilities.newBlob(bytes, 'application/pdf', fn.name)); }
    catch (e) { return { error: 'Could not save to Drive: ' + e.message + ' (if this is a permission error, run testHsaDriveWrite once from the Apps Script editor to re-authorize)' }; }
    var fileId = file.getId(), fileUrl = file.getUrl();
    var placed, filled = [];
    try {
      placed = _hsaPlaceReceipt(sheet, rows, {
        dateIncurred: dateStr, amount: fn.amount, provider: fn.provider,
        description: String(p.description || '').trim(), category: String(p.category || '').trim(),
        funding: p.funding, receiptLink: fileUrl, sourceFileId: fileId
      }, fileId);
      if (placed.kind === 'skipped') throw new Error(placed.reason);
      // Linked to an existing row (typically the needs-review draft made by a
      // txn's HSA-eligible box): fill ONLY its blank provider/description/
      // category from what was typed here. Never overwrite, never clear
      // needs_review -- confirming the row stays a deliberate Approve/Edit.
      if (placed.kind === 'linked') {
        var fill = [[4, 'provider', fn.provider], [5, 'description', String(p.description || '').trim()], [6, 'category', String(p.category || '').trim()]];
        for (var i = 0; i < fill.length; i++) {
          var cur = placed.row[fill[i][1]];
          if ((cur === '' || cur == null) && fill[i][2]) { sheet.getRange(placed.row.rowNum, fill[i][0]).setValue(fill[i][2]); filled.push(fill[i][1]); }
        }
      }
    } catch (e) {
      try { file.setTrashed(true); } catch (e2) {}
      return { error: 'Receipt not saved (file removed): ' + e.message };
    }
    SpreadsheetApp.flush();
    invalidateSheet(HSA_SHEET);
    invalidateHsaCache();
    return { ok: true, kind: placed.kind, id: placed.id, fileName: fn.name, fileUrl: fileUrl, fileId: fileId,
             bytes: bytes.length, needsReview: (placed.kind === 'linked') ? !!placed.row.needsReview : !!placed.needsReview,
             dupOf: placed.dupOf || null, filled: filled };
  } finally {
    lock.releaseLock();
  }
}

// -- POST / trigger: import new receipt PDFs from the Drive folder ----------
// Takes no args so a future time-based trigger can call it directly. Holds the
// script lock for the whole scan and appends via _hsaAppendRow (no nested lock).
// Per file, in order (_hsaFindDup):
//   'file'  match (col L fileId, OR an existing row's receipt link points at this
//           Drive file) -> already on the sheet. Backfill col L if it was only
//           linked, so later scans hit the fast path. Deleted rows count: a
//           deleted receipt is never resurrected.
//   'exact' match (same date + amount, existing row not tied to another file)
//           -> attach the file to that row (col L, and col H if blank); no new row.
//   'near'  match (same amount, within 7d) -> import as a needs_review draft
//           noted "possible duplicate of #id" -- visible, excluded from totals.
//   none    -> import as before (strict name -> confirmed row; malformed name ->
//           best-effort draft; nothing receipt-like -> skipped + reported).
function scanHsaFolder() {
  var folderId = cfg().hsaReceiptFolder;
  if (!folderId) return { error: 'Set hsa_receipt_folder in Config (the Drive folder ID).' };

  var folder;
  try { folder = DriveApp.getFolderById(folderId); }
  catch (e) { return { error: 'Cannot open Drive folder (check the ID and that the script can access it): ' + e.message }; }

  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(HSA_SHEET);
  if (!sheet) return { error: 'Sheet not found: ' + HSA_SHEET };

  var lock = LockService.getScriptLock();
  var gotLock = false;
  try { gotLock = lock.tryLock(20000); } catch (e) {}
  if (!gotLock) return { error: 'A scan is already running -- try again in a moment.' };

  try {
    var rows = _hsaReadRows(sheet);
    var created = [], linked = [], skipped = [], dupFlagged = 0;
    var it = folder.getFilesByType('application/pdf');
    while (it.hasNext()) {
      var file  = it.next();
      var theId = file.getId();
      var fname = file.getName();

      var hit = _hsaFindDup(rows, { fileId: theId }, null);
      if (hit) {
        if (!hit.row.sourceFileId) {
          sheet.getRange(hit.row.rowNum, 12).setValue(theId);
          hit.row.sourceFileId = theId;
          linked.push({ name: fname, id: hit.id, how: 'link' });
        }
        continue; // already on the sheet -- silent unless we just backfilled
      }

      var parsed = _parseReceiptName(fname);
      var addArgs;
      if (parsed.error) {
        var be = _bestEffortReceipt(fname);
        if (!be.date && !be.amount) { skipped.push({ name: fname, reason: parsed.error + ' (no date or amount found)' }); continue; }
        addArgs = {
          dateIncurred: be.date, amount: be.amount, provider: be.provider,
          funding: 'OOP', receiptLink: file.getUrl(), sourceFileId: theId,
          needsReview: true, notes: 'Imported from "' + fname + '" -- needs review'
        };
      } else {
        addArgs = {
          dateIncurred: parsed.date, amount: parsed.amount, provider: parsed.provider,
          funding: 'OOP', receiptLink: file.getUrl(), sourceFileId: theId
        };
      }

      var placed = _hsaPlaceReceipt(sheet, rows, addArgs, theId);
      if (placed.kind === 'linked')  { linked.push({ name: fname, id: placed.id, how: 'match' }); continue; }
      if (placed.kind === 'skipped') { skipped.push({ name: fname, reason: placed.reason }); continue; }
      if (placed.dupOf) dupFlagged++;
      created.push({ name: fname, id: placed.id, needsReview: !!placed.needsReview });
    }

    SpreadsheetApp.flush();
    invalidateSheet(HSA_SHEET);
    invalidateHsaCache();
    var draftCount = 0;
    for (var k = 0; k < created.length; k++) if (created[k].needsReview) draftCount++;
    return { ok: true, created: created, createdCount: created.length, draftCount: draftCount,
             linked: linked, linkedCount: linked.length, dupFlagged: dupFlagged,
             skipped: skipped, skippedCount: skipped.length };
  } finally {
    lock.releaseLock();
  }
}
