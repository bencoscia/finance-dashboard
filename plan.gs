// ============================================================
// plan.gs -- paycheck planner ("Free to spend"). See PLANNER_SPEC.md.
// ES5 + ASCII only, like every other .gs file.
//
// WHAT IT ANSWERS: how much can be spent today without checking dropping under
// the floor before the next paychecks arrive.
//   free = (lowest projected balance from today to today + PLAN_DAYS) - floor
// after taking off money already promised (Config checking_holds), counting
// REQUIRED bills only, and normal card spending. Spending $X today lowers every
// later balance by $X, so the lowest point AHEAD is the limit, not today's balance.
//
// STRUCTURE (one place per rule):
//   _planTimeline(inp, today)  pure: every rule lives below it. No sheet, no
//                              cfg(), no argument-less new Date().
//   _planInputs(cb, ...)       the only impure part: gathers rows and config.
//   setCheckingHolds(p)        the one write: the tile's set-aside editor -> Config.
//   _planAttach(cb, ...)       try/catch wrapper used by _computeCardBalances. A
//                              planner failure becomes plan:{error}; it can never
//                              blank the card tiles.
// NOTHING IS RECOMPUTED HERE: the start balance is ledgerCheckingBalance(), card
// amounts and due dates are the cards object just built, daycare is Config.
// Dates inside are 'YYYY-MM-DD' strings; arithmetic goes through noon so DST can
// not move a day.
// ============================================================

var PLAN_DAYS          = 45;  // window
var PLAN_PAY_MATCH     = 4;   // a logged deposit this many days from the expected date IS that paycheck
var PLAN_PAY_LOOKBACK  = 13;  // how long a missing paycheck keeps being reported (< one 14-day cycle)
var PLAN_SNAP          = 3;   // a bill whose usual day is 0-3 days before a paycheck is paid on payday
var PLAN_HISTORY       = 6;   // deposits / payments / card cycles that set an estimate
// Optional = the ones you choose to make. Listed under the headline, never inside it.
var PLAN_OPTIONAL_RE   = /emergency fund|\bira\b|529|extra loan/i;

// -- date + number helpers ----------------------------------------------------
function _plD(s)       { return new Date(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10), 12); }
function _plAdd(s, n)  { var d = _plD(s); d.setDate(d.getDate() + n); return _ldate(d); }
function _plGap(a, b)  { return Math.round((_plD(b) - _plD(a)) / 86400000); } // days from a to b
function _plDayIn(mk, day) { // day of month, clamped (31 in Feb -> 28/29)
  var y = +mk.slice(0, 4), m = +mk.slice(5, 7);
  return _ldate(new Date(y, m - 1, Math.min(day, new Date(y, m, 0).getDate()), 12));
}
function _plR(x)       { return Math.round(x * 100) / 100; }
function _plMedian(a) {
  if (!a.length) return null;
  var s = a.slice().sort(function (x, y) { return x - y; }), n = s.length;
  return n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2;
}
function _plKey(s)     { return String(s || '').toLowerCase().replace(/[^a-z]/g, ''); } // St. Joe's = St Joes
function _plMonthWord(mk) { return LEDGER_MONTH_NAMES[parseInt(mk.slice(5, 7), 10) - 1]; }

// Pay dates move to the previous business day. Holidays = the ones payroll has
// actually moved for, plus Jan 1 / Jul 4 / Thanksgiving. The +/-4 day match
// absorbs a one-off that isn't listed.
function _planPayDate(s) {
  function closed(x) {
    var dow = _plD(x).getDay(), md = x.slice(5), day = +x.slice(8, 10);
    if (dow === 0 || dow === 6) return true;
    if (md === '01-01' || md === '06-19' || md === '07-04' || md === '12-25') return true;
    return x.slice(5, 7) === '11' && dow === 4 && day >= 22 && day <= 28; // Thanksgiving
  }
  while (closed(s)) s = _plAdd(s, -1);
  return s;
}

// -- Config parsing. Strict: anything unreadable is an error, never a guess ----
// 'Name: 6,21; Other: every 14 days from 2026-12-11'
function _planParsePaychecks(v) {
  var streams = [], bad = '';
  String(v == null ? '' : v).split(';').forEach(function (part) {
    part = part.trim();
    if (!part || bad) return;
    var k = part.indexOf(':'), name = part.slice(0, k).trim(), rule = part.slice(k + 1).trim(), m;
    var key = _plKey(name);
    if (k > 0 && key && /^\d{1,2}(\s*,\s*\d{1,2})*$/.test(rule)) {
      var days = rule.split(',').map(Number);
      if (days.every(function (d) { return d >= 1 && d <= 31; })) { streams.push({ name: name, key: key, days: days }); return; }
    }
    m = /^every\s+(\d{1,3})\s+days?\s+from\s+(\d{4}-\d{2}-\d{2})$/i.exec(rule);
    if (k > 0 && key && m && +m[1] > 0 && _plAdd(m[2], 0) === m[2]) { streams.push({ name: name, key: key, every: +m[1], from: m[2] }); return; }
    bad = part;
  });
  if (bad) return { error: 'Config paychecks: can\'t read "' + bad + '"' };
  if (!streams.length) return { error: 'Add a paychecks row to Config' };
  return { streams: streams };
}
// 'Venue: 8000; Other: $1,250.50'
function _planParseHolds(v) {
  var holds = [], bad = '';
  String(v == null ? '' : v).split(';').forEach(function (part) {
    part = part.trim();
    if (!part || bad) return;
    var k = part.lastIndexOf(':'), name = part.slice(0, k).trim(), amt = part.slice(k + 1).trim();
    if (k > 0 && name && /^\$?\d[\d,]*(\.\d{1,2})?$/.test(amt)) holds.push({ name: name, amount: _ln(amt) });
    else bad = part;
  });
  return bad ? { error: 'Config checking_holds: can\'t read "' + bad + '"' } : { holds: holds };
}
// The list -> the one-cell text above. Round-tripped through the parser, so the tile
// can never store something the planner would reject or read differently.
function _planFormatHolds(list) {
  if (!Array.isArray(list)) return { error: 'No set-aside list received.' };
  var bad = '', holds = list.map(function (h) {
    var name = String((h && h.name) || '').trim(), amt = _plR(_ln(h && h.amount) || 0);
    if (bad) return null;
    if (!name) bad = 'Each set-aside needs a name.';
    else if (name.length > 60 || /[;\r\n]/.test(name) || /^[=+\-@']/.test(name)) bad = 'Use a shorter, plain name (no semicolon) for "' + name.slice(0, 60) + '".';
    else if (!(amt > 0)) bad = 'Enter an amount above $0 for "' + name + '", or remove it.';
    return { name: name, amount: amt };
  });
  if (bad) return { error: bad };
  var text = holds.map(function (h) { return h.name + ': ' + (h.amount % 1 ? h.amount.toFixed(2) : String(h.amount)); }).join('; ');
  var back = _planParseHolds(text);
  if (back.error || _planHoldsKey(back.holds) !== _planHoldsKey(holds)) return { error: 'Could not store that set-aside. Try a simpler name.' };
  return { text: text, holds: holds };
}
function _planHoldsKey(list) { // for "is this the same list?"
  return JSON.stringify((list || []).map(function (h) { return [String((h && h.name) || '').trim(), _plR(_ln(h && h.amount) || 0)]; }));
}
// 'Cell Phone: 1; Other bill: 15' -> { 'Cell Phone': 1, ... } (day of month)
function _planParseBillDays(v) {
  var days = {}, bad = '';
  String(v == null ? '' : v).split(';').forEach(function (part) {
    part = part.trim();
    if (!part || bad) return;
    var m = /^(.+):\s*(\d{1,2})$/.exec(part);
    if (m && +m[2] >= 1 && +m[2] <= 31) days[m[1].trim()] = +m[2];
    else bad = part;
  });
  return bad ? { error: 'Config bill_days: can\'t read "' + bad + '"' } : { days: days };
}
function _planParseNames(v) {
  return String(v == null ? '' : v).split(';').map(function (s) { return s.trim(); }).filter(String);
}

// -- Paychecks ------------------------------------------------------------------
// Lowest of the last 6 deposits, ignoring any more than 10% under their median
// (the short check before a bonus would otherwise hold the estimate down for months).
// Bonuses need no flag: a high one is never the lowest.
function _planPayEstimate(amounts) {
  var a = amounts.slice(-PLAN_HISTORY), m = _plMedian(a);
  if (m === null) return null;
  return Math.min.apply(null, a.filter(function (x) { return x >= 0.9 * m; }));
}
function _planPaychecks(inp, streams, today, end) {
  var out = { events: [], warnings: [] };
  var first = _plAdd(today, -PLAN_PAY_LOOKBACK), last = _plAdd(end, 7); // a date up to a week out can shift back in
  streams.forEach(function (st) {
    var got = inp.income.filter(function (r) { return r.date && r.date <= end && _plKey(r.source).indexOf(st.key) === 0 && r.amount > 0; })
      .sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
    var est = _planPayEstimate(got.map(function (r) { return r.amount; }));
    var dates = [], s, mk;
    if (st.days) {
      for (mk = first.slice(0, 7); mk <= last.slice(0, 7); mk = _perfMkAdd(mk, 1))
        st.days.forEach(function (d) { dates.push(_plDayIn(mk, d)); });
    } else {
      s = _plAdd(st.from, Math.ceil(_plGap(st.from, first) / st.every) * st.every);
      for (; s <= last; s = _plAdd(s, st.every)) dates.push(s);
    }
    if (est === null) { out.warnings.push('No past deposits found for ' + st.name + ', so its paychecks are not counted'); return; }
    dates.forEach(function (nominal) {
      var d = _planPayDate(nominal);
      if (d < first || d > end) return;
      if (got.some(function (r) { return Math.abs(_plGap(d, r.date)) <= PLAN_PAY_MATCH; })) return; // already in the balance
      if (d <= today) { out.warnings.push(st.name + ' pay expected ' + d + ' is not logged, so it is not counted'); return; }
      out.events.push({ date: d, kind: 'pay', label: st.name + ' pay', amount: _plR(est), est: true, rank: 1 });
    });
  });
  return out;
}

// -- Fixed bills ------------------------------------------------------------------
// Checking-source rows only: a card-paid bill reaches checking through the card's
// statement. Daycare comes from its own schedule. Negative rows (FSA) never count.
function _planBills(inp, today, end, payDates, fixedDays) {
  var out = { events: [], warnings: [] };
  var cur = today.slice(0, 7), prev = _perfMkAdd(cur, -1), endMk = end.slice(0, 7), opened = {};
  inp.fixed.forEach(function (r) { if (r.month) opened[r.month] = true; });
  var rows = inp.fixed.filter(function (r) { return r.month && r.source === 'Checking' && r.name && !/^daycare/i.test(r.name); });
  var netted = {}; inp.netted.forEach(function (n) { netted[n] = true; });
  var quarterly = {}; (inp.quarterly || []).forEach(function (q) { quarterly[q.name] = q.months; });

  // A misspelled name in bill_days would do nothing, silently: say so.
  Object.keys(fixedDays).forEach(function (n) {
    if (!rows.some(function (r) { return r.name === n; })) out.warnings.push('Config bill_days: no Checking bill is named "' + n + '"');
  });

  // Usual day, as an offset from the 1st of the row's OWN month, so a bill paid
  // outside its month can't scramble the median.
  function usual(name) {
    var h = rows.filter(function (r) { return r.name === name && r.paid && r.paidDate && r.amount; })
      .sort(function (a, b) { return a.paidDate < b.paidDate ? -1 : a.paidDate > b.paidDate ? 1 : 0; }).slice(-PLAN_HISTORY)
      .map(function (r) { return _plGap(r.month + '-01', r.paidDate); });
    return h.length < 2 ? null : Math.round(_plMedian(h));
  }
  function recentAmount(name, before) {
    var h = rows.filter(function (r) { return r.name === name && r.month < before && r.amount > 0; })
      .sort(function (a, b) { return a.month < b.month ? -1 : a.month > b.month ? 1 : 0; }).slice(-3);
    return _plMedian(h.map(function (r) { return r.amount; }));
  }
  // Money for a netted bill lands as a deposit of about the same size, in or just
  // before the bill's month. 10% slack errs toward "landed", the safe side.
  function landed(amount, mk) {
    var a = _plAdd(mk + '-01', -5), b = _plDayIn(mk, 31);
    return inp.deposits.some(function (x) { return x.date >= a && x.date <= b && Math.abs(x.amount - amount) <= 0.1 * amount; });
  }
  function place(name, amount, mk, est, note) {
    // A day set in Config bill_days wins over the usual day and never waits for payday.
    var set = fixedDays[name], u = set ? set - 1 : usual(name), d = _plDayIn(mk, u === null ? 1 : Math.max(0, u) + 1), rank = 0;
    if (u === null) note = (note ? note + '; ' : '') + 'usual day unknown';
    var p = set ? null : payDates.filter(function (x) { var g = _plGap(d, x); return g >= 0 && g <= PLAN_SNAP; }).sort()[0];
    if (p) { d = p; rank = 2; }                    // paid when the check lands, so after it
    else if (d < today) d = today;
    if (d > end) return;
    out.events.push({ date: d, kind: 'bill', label: name, amount: -_plR(amount), est: !!est, note: note || '', rank: rank,
                      optional: PLAN_OPTIONAL_RE.test(name) });
  }
  function one(r, mk, amount, est) { // a bill that is still to be paid in month mk
    if (!(amount > 0)) return;
    if (netted[r.name]) {
      if (landed(amount, mk)) place(r.name, amount, mk, est, 'its transfer already landed');
      return;
    }
    place(r.name, amount, mk, est, '');
  }

  // Last month's unpaid rows are still owed: carried to today. Older ones are
  // bookkeeping leftovers and are ignored.
  rows.forEach(function (r) {
    if (r.month !== prev || r.paid || !(r.amount > 0)) return;
    if (netted[r.name] && !landed(r.amount, prev)) return;
    out.events.push({ date: today, kind: 'bill', label: r.name, amount: -_plR(r.amount), est: false,
                      note: 'still unpaid from ' + _plMonthWord(prev), rank: 0, optional: PLAN_OPTIONAL_RE.test(r.name) });
  });

  for (var mk = cur; mk <= endMk; mk = _perfMkAdd(mk, 1)) {
    if (opened[mk]) {
      rows.forEach(function (r) {
        if (r.month !== mk) return;
        if (!r.paid) one(r, mk, r.amount, false);
        else if (mk === cur && netted[r.name] && r.amount > 0 && !landed(r.amount, mk))
          out.warnings.push(r.name + ' is paid but its matching transfer into checking is not logged');
      });
      continue;
    }
    // Month not opened yet: the latest opened month's bills at their recent amounts.
    var src = '';
    Object.keys(opened).forEach(function (m) { if (m < mk && m > src) src = m; });
    if (!src) continue;
    if (mk === cur) out.warnings.push(_plMonthWord(mk) + ' is not opened yet, so its bills are estimated from ' + _plMonthWord(src));
    rows.forEach(function (r) {
      if (r.month === src && r.amount > 0 && !quarterly[r.name]) one(r, mk, recentAmount(r.name, mk), true);
    });
    Object.keys(quarterly).forEach(function (name) { // due months only, at the last amount
      if (quarterly[name].indexOf(+mk.slice(5, 7)) < 0) return;
      var lastRow = null;
      rows.forEach(function (r) { if (r.name === name && r.month < mk && (!lastRow || r.month > lastRow.month)) lastRow = r; });
      if (lastRow) one(lastRow, mk, lastRow.amount, true);
    });
  }
  return out;
}

// -- Cards ------------------------------------------------------------------------
// Closed statement: what is left to pay, on its due date. Next statement, if due in
// the window: max(charges so far, median of the last 6 cycles). Charges so far alone
// is a floor on the bill and would make the headline too high.
function _planCards(inp, today, end) {
  var out = [];
  inp.cards.forEach(function (c) {
    if (!c.statementDate || !c.dueDay || c.remaining == null) {
      if (c.balance > 0) out.push({ date: today, kind: 'card', label: c.name + ' balance', amount: -_plR(c.balance), est: true,
        note: 'no closing or due day in Card Trackers, so all of it is counted today', rank: 0 });
      return;
    }
    var due = c.dueDate || _dueAfterClose(c.statementDate, c.dueDay);
    if (c.remaining > 0 && due <= end)
      out.push({ date: due < today ? today : due, kind: 'card', label: c.name + ' statement', amount: -_plR(c.remaining),
                 est: false, note: due < today ? 'past due, was due ' + due : '', rank: 0 });
    var mk = c.statementDate.slice(0, 7), nextDue = _dueAfterClose(_plDayIn(_perfMkAdd(mk, 1), c.closeDay), c.dueDay);
    if (nextDue > end) return;
    var closes = [c.statementDate], cycles = [], i;
    for (i = 1; i <= PLAN_HISTORY; i++) closes.push(_plDayIn(_perfMkAdd(mk, -i), c.closeDay));
    for (i = 0; i < PLAN_HISTORY; i++) cycles.push(0);
    inp.charges.forEach(function (e) { // a purchase dated ON a close belongs to the next cycle
      if (e.key !== c.name || !e.date) return;
      for (var j = 0; j < PLAN_HISTORY; j++) if (e.date >= closes[j + 1] && e.date < closes[j]) { cycles[j] += e.amount; return; }
    });
    var soFar = Math.max(0, _plR(c.balance - c.remaining)), typical = Math.max(0, _plR(_plMedian(cycles)));
    var amt = Math.max(soFar, typical);
    if (amt > 0) out.push({ date: nextDue, kind: 'card', label: c.name + ' next statement', amount: -amt, est: true,
      note: typical > soFar ? 'not closed yet; typical statement' : 'not closed yet; charges so far', rank: 0 });
  });
  return out;
}

// -- Daycare ------------------------------------------------------------------------
// Same schedule and same oldest-first settling as the Daycare tile (index.html
// daycareSchedule / _dcClosedOn / dcSettle; checked equal over 40 payments under node,
// 2026-12-27). Change one, change both.
function _planDaycareClosed(dc, s) {
  var dow = _plD(s).getDay();
  if (dow === 0 || dow === 6) return true;
  return dc.closedMondays.indexOf(_plAdd(s, -((dow + 6) % 7))) >= 0 || dc.closedDays.indexOf(s) >= 0;
}
function _planDaycareDates(dc, n) { // first n pay days; [0] is the anchor dc.lastPaid
  var out = [], friday = dc.lastPaid;
  function closedWeek(monday) { return dc.closedMondays.indexOf(monday) >= 0; }
  while (out.length < n) {
    var monday = _plAdd(friday, 3), guard = 0, open = 1;
    while (closedWeek(monday) && guard++ < 52) monday = _plAdd(monday, 7);
    var pay = _plAdd(monday, -3);
    for (guard = 0; _planDaycareClosed(dc, pay) && guard < 21; guard++) pay = _plAdd(pay, -1);
    out.push(pay);
    for (guard = 0; open < 4 && guard < 60; guard++) { monday = _plAdd(monday, 7); if (!closedWeek(monday)) open++; }
    friday = _plAdd(monday, 4); // the Friday before the next uncovered Monday
  }
  return out;
}
function _planDaycareSettled(dc) { // how many of those dates are already paid (the anchor counts as one)
  var cut = _plAdd(dc.lastPaid, 14), n = 1;
  dc.paid.forEach(function (p) {
    if (p.date ? p.date <= cut : p.month <= dc.lastPaid.slice(0, 7)) return;
    n += Math.max(1, Math.round(p.amount / dc.amount)); // one row can hold two payments
  });
  return n;
}
function _planDaycare(inp, today, end) {
  var dc = inp.daycare, out = [];
  if (!dc || !(dc.amount > 0) || !dc.lastPaid) return out;
  var settled = _planDaycareSettled(dc);
  _planDaycareDates(dc, settled + 4).slice(settled).forEach(function (d) {
    if (d > end) return;
    out.push({ date: d < today ? today : d, kind: 'daycare', label: 'Daycare', amount: -_plR(dc.amount), est: false,
               note: d < today ? 'was due ' + d : '', rank: 0 });
  });
  return out;
}

// How much of the next daycare payment must already be sitting in checking (#33).
//   hold(day) = amount - (paychecks - other required bills) still to land before it,
//   kept between 0 and the full amount. req = required events in timeline order.
// Example: due Jan 29; after Jan 6 the other paychecks (8,408) and bills (8,338)
// leave 70 toward 2,380, so 2,310 has to come from what is in checking on Jan 6.
// from = first day at least HALF is held and stays held until the due date. Half, not
// all: a small bill can open a gap under the full amount for a few days, and waiting
// for the last dollar would turn the tile yellow too late.
// steps = the days the hold changes. null when nothing is due in the window or the
// payment is already late (the tile says overdue by itself).
function _planDaycareHold(req, today) {
  var di = -1, i, d, prev = null, steps = [], from = null;
  for (i = 0; i < req.length && di < 0; i++) if (req[i].kind === 'daycare') di = i;
  if (di < 0 || req[di].note) return null;
  var due = req[di].date, amount = -req[di].amount;
  for (d = today; d <= due; d = _plAdd(d, 1)) {
    var net = 0;
    for (i = 0; i < di; i++) if (req[i].date > d) net += req[i].amount;
    var hold = _plR(Math.min(amount, Math.max(0, amount - net)));
    if (hold !== prev) { steps.push({ date: d, hold: hold }); prev = hold; }
    if (hold < amount / 2) from = null; else if (!from) from = d;
  }
  return { due: due, amount: amount, from: from, steps: steps };
}

// -- The timeline --------------------------------------------------------------------
// inp: { balance, floor, paychecks, holds, netted[], quarterly[], income[{date,source,amount}],
//        deposits[{date,amount}], fixed[{month,name,source,amount,paid,paidDate}],
//        billDays, cards[{name,balance,remaining,statementDate,dueDate,closeDay,dueDay}],
//        charges[{key,date,amount}], daycare{amount,lastPaid,closedMondays[],closedDays[],paid[]}, days }
function _planTimeline(inp, today) {
  // A missing or unreadable setting would move the number silently: show no number.
  if (inp.floor == null) return { setup: 'Add a checking_floor row to Config' };
  var pc = _planParsePaychecks(inp.paychecks), ho = _planParseHolds(inp.holds);
  if (pc.error) return { setup: pc.error };
  var bd = _planParseBillDays(inp.billDays);
  if (ho.error) return { setup: ho.error };
  if (bd.error) return { setup: bd.error };
  if (inp.balance == null) return { error: 'no checking balance' };

  var end = _plAdd(today, inp.days || PLAN_DAYS);
  var pays = _planPaychecks(inp, pc.streams, today, end);
  var bills = _planBills(inp, today, end, pays.events.map(function (e) { return e.date; }), bd.days);
  var all = pays.events.concat(bills.events, _planCards(inp, today, end), _planDaycare(inp, today, end));
  // Within a day: dated bills, then the deposit, then the bills paid out of it.
  all.forEach(function (e, i) { e.i = i; });
  all.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (a.rank - b.rank) || (a.i - b.i); });

  var available = _plR(ho.holds.reduce(function (s, h) { return s - h.amount; }, inp.balance));
  function walk(list) { // balance after each event + the lowest point, today included
    var b = available, low = { date: today, balance: b }, after = [];
    list.forEach(function (e) { b = _plR(b + e.amount); after.push(b); if (b < low.balance) low = { date: e.date, balance: b }; });
    return { after: after, low: low };
  }
  var req = all.filter(function (e) { return !e.optional; }), opt = all.filter(function (e) { return e.optional; });
  var r = walk(req), a = walk(all);

  // Free after the next paycheck = lowest point from that deposit on.
  var next = null, k, j;
  for (k = 0; k < req.length && req[k].kind !== 'pay'; k++) {}
  if (k < req.length) {
    var payDay = req[k].date, names = [], lo = null;
    for (j = k; j < req.length && req[j].date === payDay; j++) if (req[j].kind === 'pay') { k = j; names.push(req[j].label); }
    for (j = k; j < req.length; j++) if (!lo || r.after[j] < lo.balance) lo = { date: req[j].date, balance: r.after[j] };
    next = { date: payDay, label: names.join(' + '), free: _plR(lo.balance - inp.floor), low: lo };
  }

  var warnings = pays.warnings.concat(bills.warnings);
  // The likely cause is a set-aside whose payment is already logged: subtracted twice.
  if (ho.holds.length && available < 0) warnings.unshift('Money set aside is more than what is in checking. If one of these is already paid, delete it from Config checking_holds');

  return {
    asOf: today, end: end, floor: inp.floor, start: _plR(inp.balance), holds: ho.holds, available: available,
    free: _plR(r.low.balance - inp.floor), low: r.low, next: next,
    // short = required bills break the floor; optional = only the optional ones do.
    state: r.low.balance < inp.floor ? 'short' : a.low.balance < inp.floor ? 'optional' : 'clear',
    events: req.map(function (e, i) {
      return { date: e.date, kind: e.kind, label: e.label, amount: e.amount, balance: r.after[i], est: !!e.est, note: e.note || '' };
    }),
    optional: {
      total: _plR(opt.reduce(function (s, e) { return s - e.amount; }, 0)), low: a.low,
      items: opt.map(function (e) { return { date: e.date, label: e.label, amount: e.amount, est: !!e.est, note: e.note || '' }; })
    },
    daycare: _planDaycareHold(req, today), // {due, amount, from, steps[{date,hold}]} or null
    warnings: warnings
  };
}

// -- Inputs from the Sheet (every tab here was already read by _computeCardBalances) --
function _planInputs(cb, ctMeta, cardEvents) {
  var c = cfg(), i, income = [], deposits = [], fixed = [], rows;
  var pc = _planParsePaychecks(c.paychecks), keys = (pc.streams || []).map(function (s) { return s.key; });
  rows = readSheet(LEDGER_INCOME) || [[]];
  for (i = 1; i < rows.length; i++) {
    var inc = { date: _ldate(rows[i][2]), source: String(rows[i][3] || ''), amount: _ln(rows[i][4]) };
    if (!inc.date || inc.amount === null) continue;
    income.push(inc);
    if (!keys.some(function (k) { return _plKey(inc.source).indexOf(k) === 0; })) deposits.push({ date: inc.date, amount: inc.amount });
  }
  rows = readSheet(LEDGER_TXNS) || [[]];
  for (i = 1; i < rows.length; i++) {
    if (String(rows[i][5]) !== 'Checking' || String(rows[i][6]) !== 'transfer') continue;
    var amt = _ln(rows[i][4]), dt = _ldate(rows[i][1]);
    if (dt && amt !== null && amt < 0) deposits.push({ date: dt, amount: -amt }); // money in is stored negative
  }
  rows = readSheet(LEDGER_FIXED) || [[]];
  for (i = 1; i < rows.length; i++) fixed.push({ month: _lmonth(rows[i][1]), name: String(rows[i][2] || '').trim(),
    source: String(rows[i][3] || '').trim(), amount: _ln(rows[i][4]) || 0, paid: _lb(rows[i][5]), paidDate: _ldate(rows[i][6]) });
  return {
    balance: cb.checkingBalance, floor: c.checkingFloor, paychecks: c.paychecks, holds: c.checkingHolds, billDays: c.billDays,
    netted: _planParseNames(c.plannerNetted), quarterly: c.quarterlyExpenses,
    income: income, deposits: deposits, fixed: fixed,
    cards: Object.keys(cb.cards).map(function (k) {
      var x = cb.cards[k];
      return { name: k, balance: x.balance, remaining: x.remainingStatement, statementDate: x.statementDate, dueDate: x.dueDate,
               closeDay: x.closeDay, dueDay: _dueDay(ctMeta[k] && ctMeta[k].due) };
    }),
    charges: (cardEvents || []).filter(function (e) { return !e.payment; })
      .map(function (e) { return { key: e.key, date: e.date, amount: e.amt }; }),
    daycare: cb.daycare ? { amount: c.daycareAmount, lastPaid: c.daycareLastPaid, closedMondays: c.daycareClosedMondays || [],
                            closedDays: c.daycareClosedDays || [], paid: cb.daycare.paid } : null
  };
}

function _planAttach(cb, ctMeta, cardEvents) {
  try { return _planTimeline(_planInputs(cb, ctMeta, cardEvents), _ledgerToday()); }
  catch (e) { return { error: String((e && e.message) || e) }; }
}

// -- WRITE: setCheckingHolds -- the set-aside editor on the tile ----------------------
// Rewrites Config checking_holds with the whole list (p.holds). p.was = the list the
// editor opened with: if the cell no longer matches it (another device, a hand edit),
// refuse instead of overwriting. Absolute value, so a retry can't apply twice.
function setCheckingHolds(p) {
  var next = _planFormatHolds(p.holds);
  if (next.error) return next;
  return _ledgerWithLock(function () {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG_SHEET);
    if (!sheet) return { error: 'Sheet not found: ' + CONFIG_SHEET };
    var rows = sheet.getDataRange().getValues(), row = 0, cell = '';
    for (var i = 0; i < rows.length; i++) // a repeated key: the last one wins, as in cfg()
      if (String(rows[i][0] || '').trim().toLowerCase() === 'checking_holds') { row = i + 1; cell = rows[i][1]; }
    var cur = _planParseHolds(cell);
    if (cur.error) return { error: cur.error + '. Fix it in the Sheet first.' };
    if (_planHoldsKey(cur.holds) !== _planHoldsKey(next.holds)) {
      if (_planHoldsKey(cur.holds) !== _planHoldsKey(p.was))
        return { error: 'The set-asides changed somewhere else since this page loaded. Refresh, then edit again.' };
      if (!row) { row = sheet.getLastRow() + 1; sheet.getRange(row, 1).setValue('checking_holds'); }
      sheet.getRange(row, 2).setNumberFormat('@').setValue(next.text); // plain text: never a date or formula
      SpreadsheetApp.flush();
    }
    invalidateConfigCache();
    return { ok: true, holds: next.holds };
  });
}

// -- Tests (fast suite; pure, also run under node) ------------------------------------
function _planTestInput(over) { // smallest valid input; tests override what they need
  var o = { balance: 3000, floor: 1000, paychecks: 'Acme: 6,21', holds: '', netted: [], quarterly: [], income: [], deposits: [],
            fixed: [], cards: [], charges: [], daycare: null };
  for (var k in over) o[k] = over[k];
  return o;
}
function _planTestHistory(name, amount, day, months) { // paid rows on the same day of each month
  return months.map(function (m) { return { month: m, name: name, source: 'Checking', amount: amount, paid: true, paidDate: _plDayIn(m, day) }; });
}
function testPlan() {
  section('Paycheck planner');
  var T = _planTimeline, I = _planTestInput, H = _planTestHistory;
  var M = ['2026-08', '2026-09', '2026-10', '2026-11'];
  function pick(p, label) { return p.events.filter(function (e) { return e.label === label; }); }

  // dates
  assertEqual(_planPayDate('2026-12-06'), '2026-12-04', 'Sunday pay moves to Friday');
  assertEqual(_planPayDate('2026-06-19'), '2026-06-18', 'Juneteenth moves back a day');
  assertEqual(_planPayDate('2026-12-25'), '2026-12-24', 'Christmas moves back a day');
  assertEqual(_planPayDate('2026-11-26'), '2026-11-25', 'Thanksgiving moves back a day');
  assertEqual(_plDayIn('2027-02', 31), '2027-02-28', 'day 31 clamps in February');
  assertEqual(_plGap('2026-10-30', '2026-11-03'), 4, 'day gap survives the DST change');

  // config
  assertEqual(_planParsePaychecks("Schrodinger: 6,21; St. Joe's: every 14 days from 2026-12-11").streams.length, 2, 'both rule types parse');
  assert(!!_planParsePaychecks('Acme: sometimes').error, 'unreadable rule is an error');
  assert(!!_planParsePaychecks('Acme: 6,41').error, 'day 41 is an error');
  assert(!!_planParsePaychecks('').error, 'blank paychecks is an error');
  assertEqual(_plKey("St. Joe's"), _plKey('St Joes'), 'spelling variants are one source');
  assertEqual(_planParseHolds('Venue: $8,000; Other: 12.50').holds, [{ name: 'Venue', amount: 8000 }, { name: 'Other', amount: 12.5 }], 'holds parse');
  assert(!!T(I({ holds: 'Venue 8000' }), '2026-12-27').setup, 'an unreadable hold shows no number');
  // set-aside editor: what it writes is what the planner reads
  assertEqual(_planFormatHolds([{ name: ' Venue ', amount: 8000 }, { name: 'Tires: rear', amount: 12.5 }]).text, 'Venue: 8000; Tires: rear: 12.50', 'holds written as one cell');
  assertEqual(_planParseHolds('Venue: 8000; Tires: rear: 12.50').holds[1], { name: 'Tires: rear', amount: 12.5 }, 'a colon in a name survives');
  assertEqual(_planFormatHolds([]).text, '', 'an empty list clears the cell');
  assert(!!_planFormatHolds([{ name: 'A; B', amount: 5 }]).error, 'a semicolon in a name is refused');
  assert(!!_planFormatHolds([{ name: '=SUM(A1)', amount: 5 }]).error, 'a formula as a name is refused');
  assert(!!_planFormatHolds([{ name: 'Venue', amount: 0 }]).error && !!_planFormatHolds([{ name: 'Venue', amount: -5 }]).error, 'zero and negative amounts are refused');
  assert(!!_planFormatHolds([{ name: '', amount: 5 }]).error && !!_planFormatHolds(undefined).error, 'a missing name or list is refused');
  assert(!!T(I({ floor: null }), '2026-12-27').setup, 'a missing floor shows no number');
  assert(T(I({ paychecks: '' }), '2026-12-27').free === undefined, 'no paychecks -> no free figure');

  // paycheck estimate
  assertEqual(_planPayEstimate([4237, 4176, 4239, 4565]), 4176, 'lowest recent deposit');
  assertEqual(_planPayEstimate([4096, 4157, 3206, 11636, 4186, 4206]), 4096, 'the short pre-bonus check is ignored');
  assertEqual(_planPayEstimate([]), null, 'no history -> no estimate');

  // forecast, match, overdue
  var inc = [{ date: '2026-11-06', source: 'Acme', amount: 2000 }, { date: '2026-11-20', source: 'ACME', amount: 2000 }, { date: '2026-12-04', source: 'Acme', amount: 2000 }];
  var p = T(I({ income: inc }), '2026-12-20');
  assertEqual(p.events.map(function (e) { return e.date; }), ['2026-12-21', '2027-01-06', '2027-01-21'], 'forecast dates in the window');
  p = T(I({ income: inc.concat([{ date: '2026-12-19', source: 'Acme', amount: 2000 }]) }), '2026-12-20');
  assertEqual(p.events[0].date, '2027-01-06', 'a deposit two days early is that paycheck');
  p = T(I({ income: inc }), '2026-12-23');
  assertEqual([p.events[0].date, p.warnings.length], ['2027-01-06', 1], 'a missing paycheck is reported, not counted');

  // bills: payday rule, optional split, card-paid rows, usual day, carry-over
  var fx = H('Rent', 1500, 20, M).concat(H('Ben IRA', 500, 20, M), H('Phone', 90, 5, M),
    [{ month: '2026-12', name: 'Rent', source: 'Checking', amount: 1500 }, { month: '2026-12', name: 'Ben IRA', source: 'Checking', amount: 500 },
     { month: '2026-12', name: 'Netflix', source: 'AMEX', amount: 20 }, { month: '2026-11', name: 'Old bill', source: 'Checking', amount: 70 },
     { month: '2026-08', name: 'Ancient bill', source: 'Checking', amount: 999 }]);
  p = T(I({ income: inc, fixed: fx, days: 20 }), '2026-12-16');
  assertEqual(p.events.map(function (e) { return e.label; }), ['Old bill', 'Acme pay', 'Rent'], 'last month carried, older ignored, card rows out, rent after the paycheck');
  assertEqual([p.events[2].date, p.free], ['2026-12-21', 1930], 'rent on payday makes no false dip');
  assertEqual([p.optional.total, p.optional.items[0].label], [500, 'Ben IRA'], 'IRA is optional, outside the headline');
  p = T(I({ income: inc, fixed: fx, paychecks: 'Acme: 25', days: 4 }), '2026-12-16');
  assertEqual(p.events[1].date, '2026-12-20', 'no paycheck within 3 days -> the usual day');
  p = T(I({ income: inc, fixed: fx, days: 30 }), '2026-12-24');
  assertEqual(pick(p, 'Rent').map(function (e) { return [e.date, e.est]; }), [['2026-12-24', false], ['2027-01-21', true]], 'past usual day -> today; unopened month estimated');

  // bill_days: a set day beats both the usual day and payday
  var phone = H('Phone', 90, 5, M).concat([{ month: '2026-12', name: 'Phone', source: 'Checking', amount: 90, paid: true, paidDate: '2026-12-06' }]);
  p = T(I({ income: inc, fixed: phone, days: 14 }), '2026-12-27');
  assertEqual([pick(p, 'Phone')[0].date, p.free], ['2027-01-06', 2000], 'without a set day the phone bill waits for payday');
  p = T(I({ income: inc, fixed: phone, days: 14, billDays: 'Phone: 1' }), '2026-12-27');
  assertEqual([pick(p, 'Phone')[0].date, p.free], ['2027-01-01', 1910], 'a set day is used as is, ahead of the paycheck');
  assertEqual(T(I({ income: inc, fixed: phone, billDays: 'Fone: 1' }), '2026-12-27').warnings.filter(function (w) { return /Fone/.test(w); }).length, 1, 'a name that matches no bill is reported');
  assert(!!T(I({ billDays: 'Phone: soon' }), '2026-12-27').setup, 'an unreadable bill_days shows no number');
  var cfgT = _configDefaults(); _applyRawConfig(cfgT, { 'bill_days': ' Phone: 1 ' });
  assertEqual([_configDefaults().billDays, cfgT.billDays], ['', 'Phone: 1'], 'bill_days read from Config');

  // netted bill: out both ways, except between its transfer and its payment
  var net = H('Student Loans', 1000, 12, M);
  var dec = [{ month: '2026-12', name: 'Student Loans', source: 'Checking', amount: 1000 }], dep = [{ date: '2026-12-08', amount: 1000 }];
  assertEqual(T(I({ netted: ['Student Loans'], fixed: net.concat(dec), days: 10 }), '2026-12-09').free, 2000, 'transfer not in -> left out');
  assertEqual(T(I({ netted: ['Student Loans'], fixed: net.concat(dec), deposits: dep, days: 10 }), '2026-12-09').free, 1000, 'transfer landed, bill unpaid -> counted');
  dec = [{ month: '2026-12', name: 'Student Loans', source: 'Checking', amount: 1000, paid: true, paidDate: '2026-12-09' }];
  assertEqual(T(I({ netted: ['Student Loans'], fixed: net.concat(dec), deposits: dep, days: 10, income: inc }), '2026-12-10').warnings.length, 0, 'paid and landed -> quiet');
  assertEqual(T(I({ netted: ['Student Loans'], fixed: net.concat(dec), days: 10, income: inc }), '2026-12-10').warnings.length, 1, 'paid without its transfer -> warning');

  // quarterly bill only in its months
  p = T(I({ income: inc, fixed: H('Water', 160, 18, ['2026-07', '2026-10']).concat(H('Phone', 90, 5, M)), quarterly: [{ name: 'Water', months: [1, 4, 7, 10] }], days: 60 }), '2026-12-20');
  assertEqual(pick(p, 'Water').map(function (e) { return e.date.slice(0, 7); }), ['2027-01'], 'quarterly bill lands in January only');
  p = T(I({ income: inc, fixed: H('Water', 160, 18, ['2026-07', '2026-10']), quarterly: [{ name: 'Water', months: [1, 4, 7, 10] }], days: 30 }), '2026-10-25');
  assertEqual(pick(p, 'Water').length, 0, 'a paid October quarterly bill is not copied into November');

  // cards
  function card(o) { var c = { name: 'Citi', balance: 700, remaining: 300, statementDate: '2026-12-02', dueDate: '2026-12-28', closeDay: 2, dueDay: 28 }; for (var k in o) c[k] = o[k]; return c; }
  var ch = ['2026-06-10', '2026-07-10', '2026-08-10', '2026-09-10', '2026-10-10', '2026-11-10'].map(function (d) { return { key: 'Citi', date: d, amount: 900 }; });
  p = T(I({ cards: [card()], charges: ch }), '2026-12-20');
  assertEqual(p.events.map(function (e) { return [e.date, e.amount, e.est]; }), [['2026-12-28', -300, false], ['2027-01-28', -900, true]], 'left to pay, then a typical statement');
  p = T(I({ cards: [card({ balance: 1500 })], charges: ch }), '2026-12-20');
  assertEqual(p.events[1].amount, -1200, 'charges so far win once they pass typical');
  p = T(I({ cards: [card()], charges: ch, days: 5 }), '2026-12-30');
  assertEqual([p.events[0].date, /past due/.test(p.events[0].note)], ['2026-12-30', true], 'past-due statement counts today');
  p = T(I({ cards: [card({ statementDate: null, remaining: null })] }), '2026-12-20');
  assertEqual(p.events[0].amount, -700, 'card without a closing day counts in full today');

  // daycare: closed week + holiday move the payment; one row can settle two
  var dc = { amount: 1000, lastPaid: '2026-04-10', closedMondays: ['2026-06-29', '2026-12-28'], closedDays: ['2026-12-25'], paid: [] };
  assertEqual(_planDaycareDates(dc, 11).slice(-2), ['2026-12-24', '2027-01-29'], 'Jan 1 payment moves to Dec 24; next is Jan 29');
  dc.paid = [{ month: '2026-10', amount: 2000, date: '2026-10-04' }, { month: '2026-04', amount: 1000, date: '2026-04-12' }];
  assertEqual(_planDaycareSettled(dc), 3, 'anchor + a double payment = 3 settled');

  // daycare hold: how much must be in checking already, day by day
  function ev(date, amount, kind, note) { return { date: date, amount: amount, kind: kind || 'bill', note: note || '' }; }
  var hd = _planDaycareHold([ev('2027-01-06', 3000, 'pay'), ev('2027-01-08', 2000, 'pay'), ev('2027-01-20', -1900), ev('2027-01-29', -1000, 'daycare'), ev('2027-02-05', 9000, 'pay')], '2027-01-01');
  assertEqual(hd, { due: '2027-01-29', amount: 1000, from: '2027-01-06', steps: [{ date: '2027-01-01', hold: 0 }, { date: '2027-01-06', hold: 900 }, { date: '2027-01-08', hold: 1000 }] }, 'covered, then 900 of 1000 held, then all; pay after the due date ignored');
  hd = _planDaycareHold([ev('2027-01-06', 3000, 'pay'), ev('2027-01-10', -100), ev('2027-01-12', 100, 'pay'), ev('2027-01-29', -1000, 'daycare')], '2027-01-06');
  assertEqual([hd.from, hd.steps.length], ['2027-01-06', 3], 'a small gap under the full amount does not delay the hold');
  assertEqual(_planDaycareHold([ev('2027-01-06', 50, 'pay'), ev('2027-01-29', -1000, 'daycare')], '2027-01-01').steps[0].hold, 950, 'partly covered');
  assertEqual(_planDaycareHold([ev('2027-01-29', -1000, 'daycare')], '2027-01-29').from, '2027-01-29', 'due today');
  assertEqual([_planDaycareHold([], '2027-01-01'), _planDaycareHold([ev('2027-01-01', -1000, 'daycare', 'was due 2026-12-24')], '2027-01-01')], [null, null], 'nothing due, or already late -> null');

  // holds, same-day order, identities
  p = T(I({ balance: 10000, holds: 'Venue: 8000', income: inc, cards: [card({ remaining: 1500, balance: 1500, dueDate: '2026-12-21', dueDay: 21 })], days: 20 }), '2026-12-20');
  assertEqual([p.available, p.free, p.low.date], [2000, -500, '2026-12-21'], 'hold comes off now; a bill due on payday goes first');
  assertEqual(p.state, 'short', 'required bills under the floor -> short');
  assertEqual(T(I({ balance: 2000, holds: 'Venue: 8000', income: inc }), '2026-12-20').warnings.length, 1, 'a hold bigger than checking is called out');
  assertEqual(p.free, _plR(p.low.balance - p.floor), 'free = low - floor');
  assertEqual(p.events[p.events.length - 1].balance, _plR(p.available + p.events.reduce(function (s, e) { return s + e.amount; }, 0)), 'last balance = available + events');

  // Backlog #11: the Dec 4, 2026 hand plan. Bills are merged and relabelled (public
  // repo); dates and totals are the plan's. Above the floor it read 519.06, 1201.49
  // and 486.84 in turn; free now is the smallest of them.
  p = T(I({ balance: 1609.06, days: 30, paychecks: 'Weekly: 11,24; Main: 18',
    income: [{ date: '2026-11-27', source: 'Weekly', amount: 2120 }, { date: '2026-11-18', source: 'Main', amount: 4177 }],
    fixed: H('Phone', 90, 4, M).concat(H('Small bills', 637.57, 11, M), H('Big bills', 4631.65, 18, M),
      [['Phone', 90], ['Small bills', 637.57], ['Big bills', 4631.65]].map(function (x) {
        return { month: '2026-12', name: x[0], source: 'Checking', amount: x[1] }; })),
    cards: [card({ balance: 800, remaining: 800, dueDate: '2026-12-12' }), card({ name: 'Other', balance: 2380, remaining: 2380, dueDate: '2026-12-31' })] }), '2026-12-04');
  function above(date) { var b = null; p.events.forEach(function (e) { if (e.date <= date) b = e.balance; }); return _plR(b - 1000); }
  assertEqual([above('2026-12-04'), above('2026-12-12'), above('2026-12-31'), p.free], [519.06, 1201.49, 486.84, 486.84], 'Dec 4 plan reproduced');

  // Dec 12 plan's shape: daycare due the day the paycheck lands
  p = T(I({ balance: 1100.03, days: 15, paychecks: 'Main: 21; Weekly: 25',
    income: [{ date: '2026-11-20', source: 'Main', amount: 4176.65 }, { date: '2026-11-25', source: 'Weekly', amount: 2115.52 }],
    fixed: H('Mortgage', 3000, 20, M).concat(H('Emergency Fund', 500, 20, M),
      [{ month: '2026-12', name: 'Mortgage', source: 'Checking', amount: 3000 }, { month: '2026-12', name: 'Emergency Fund', source: 'Checking', amount: 500 }]),
    daycare: { amount: 2380, lastPaid: '2026-11-27', closedMondays: ['2026-12-28'], closedDays: ['2026-12-25'], paid: [] } }), '2026-12-12');
  assertEqual([p.low, p.optional.low], [{ date: '2026-12-24', balance: -103.32 }, { date: '2026-12-24', balance: -603.32 }], 'Dec 24 dip reproduced, with and without the optional transfer');
}
