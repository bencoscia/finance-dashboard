# Paycheck planner -- phased spec (backlog #4)

Written 2026-12-13. Status: spec agreed in principle; Phase 1 not started.
Read INDEX.md first; this file assumes its invariants.

## 1. What it answers

"How much can I spend today without checking dropping under the floor before the
money arrives to cover what's due?" Plus: the dated sequence of paychecks and
bills behind that number, so a tight day (e.g. daycare due the same day a
paycheck posts) is visible in advance.

## 2. The split (decided 2026-12-13)

| Piece | Lives in | Why |
|---|---|---|
| Mechanical timeline: events, running balance, lowest point, free-to-spend | `plan.gs` (backend, pure ES5), served by read action `plan`, shown on the Accounts tab | Arithmetic over Sheet data; one implementation |
| Judgment: which optional transfer to defer, how far to flex the floor, IRA prior-year coding, the 529 vs NY $10k cap, EF while drawing | `cash-runway` skill | Not mechanical; awkward as UI |

**Single-implementation rule.** The skill must not re-implement the timeline. It
runs `plan.gs` (+ `ledger.gs`, `apps_script.gs`, `perf.gs`) under node with
`SpreadsheetApp` stubbed by the Sheet grid it already pulls, and calls the same
`ledgerPlan()`. Its Python port of the balance/projection math is retired in
Phase 1b. Backlog #10 (optional-items panel) therefore stays in the skill; it is
not a dashboard feature.

## 3. Core invariants

1. **No recomputation of existing numbers.** Start balance = `ledgerCheckingBalance()`.
   Card amounts = `_cardStatementBalances` (`remaining`, `dueDate`). Daycare
   amount = Config `daycare_amount`. The planner adds dates and a running sum,
   nothing else.
2. **One pure core.** `_planTimeline(inputs, today)` takes plain arrays/objects
   (no `SpreadsheetApp`, no `cfg()`, no `new Date()` without `today`) and returns
   the result object (section 6). `ledgerPlan()` is the only impure wrapper.
3. **Conservative by construction.** Same-day order is outflows before inflows.
   Paycheck amount = minimum of that stream's last 4 regular deposits. An
   expected paycheck whose date has passed without a logged deposit is NOT
   counted (flagged instead). Unknowns are labelled, never silently zero.
4. **Estimates look like estimates.** Every forecast row carries
   `status: 'est'` and renders with `~`, an `est.` tag and a dashed edge. Never
   hue alone (Invariant 5).
5. **Only checking moves.** Fixed Log rows whose `source` is a card hit that
   card, not checking; they reach checking only through the card's statement.
   The planner includes Fixed Log rows with `source = Checking` only.

## 4. Events (inputs -> timeline rows)

Window: today .. today + `plan_days` (Config, default 45).

### 4a. Start
`{date: today, kind: 'start', amount: balance}` from `ledgerCheckingBalance()`.
Note: that balance already includes future-dated logged rows (same as the tile).

### 4b. Paychecks (#8)
Defined explicitly in Config `paychecks` (one cell, same style as
`quarterly_expenses`), not inferred:

    Schrodinger: 6,21; St. Joe's: every 14 days from 2026-12-11

- Source match: normalise to `[a-z]` only, so `St. Joe's` / `St Joe's` / `St Joes`
  all match (all three spellings exist in Income Log).
- Shift: a date on a weekend or holiday moves to the previous business day.
  Built-in holidays: Jan 1, Jun 19, Jul 4, Thanksgiving, Dec 25; Config
  `pay_holidays` adds dates. Evidence: Schrodinger paid Thu 2026-06-18 (Jun 19)
  and Fri 2026-12-04 (Dec 6 = Sun); St. Joe's Fri 2026-12-25 -> Thu 12-24.
- Amount: min of the stream's last 4 deposits (today: Schrodinger 4,176.65,
  St. Joe's 2,115.52). Min ignores bonuses (Schrodinger Feb 27 2026 11,636.60;
  St. Joe's Oct 30 2026 5,263.42) without needing a flag.
- Confirmed: an Income Log row from the stream within +/-4 days of the expected
  date means the money is already in the balance -> drop the forecast. (Real
  misses: Schrodinger paid 2026-07-03 for an expected Jul 6.)
- Overdue: expected date <= today, no row -> not counted, warning
  "St. Joe's pay expected Dec 24, not logged".
- Not streams: STAR Credit, NHSC, The Hartford, FSA reimbursement. Anything not
  listed in `paychecks` is never forecast. This covers the planner half of old
  #17; the TTM-average half stays a small known error (~$47/mo to Sep 2027).

### 4c. Fixed bills (#6)
- Unpaid Fixed Log rows, `source = Checking`, for the current month and every
  opened month inside the window.
- Due date = median day-of-month of that name's last 6 `paid_date`s, clamped to
  the month; < 2 history points -> placed on the 1st of its month, tagged
  "due day unknown".
- Months inside the window that aren't opened yet: project from the latest
  opened month's Checking rows (same names/amounts), tagged `est.`.
  Quarterly items follow `quarterly_expenses` (never projected in other months).
- Excluded here: `Daycare` (4e) and anything in `planner_netted` (4f).

### 4d. Cards
- Closed statement: `remaining > 0` and `dueDate` in window -> outflow on
  `dueDate`, label "Prime -- statement", amount = `remaining`. Never
  `statementBalance` (a partial payment would double-count).
- Next statement, if its due date falls in the window but it hasn't closed:
  amount = balance - remaining (charges since the close), tagged
  "so far -- grows with spending". This is a LOWER bound; say so.

### 4e. Daycare
- Dates from the daycare schedule (4-open-weeks chain, closed weeks/days). Port
  `daycareSchedule` / `_dcClosedOn` into `plan.gs`; the client keeps its copy for
  the tile until consolidated. Guard: a node parity test runs both on the same
  Config and asserts the next 12 dates match.
- Amount = Config `daycare_amount`. Known mismatch to resolve first: Config says
  2,400, Fixed Log says 2,380.
- Settled: a payment is already in the balance if a paid `Daycare` Fixed Log
  row has `paid_date` within 7 days before its date.
- `Daycare Reimbursement` (FSA, negative) is never counted: timing unknown.

### 4f. Netted items (#7)
Config `planner_netted` = names whose cash passes through checking and nets to
zero (Jenna's loans, funded by the NHSC/HYSA transfer). Excluded both ways.
Not a Fixed Log `source` value: the money really does pass through Checking, and
`source` drives the checking balance.

### 4g. Scheduled (#9, Phase 2)
Fixed Log col H `scheduled` (date, header-located, added by hand): bank will take
it on that date. Planner uses it as the row's date, tagged "scheduled". Balance
math is unchanged until it's marked paid.

### 4h. Optional (soft) items
Config `planner_soft` (default `Emergency Fund, IRA, 529, Extra loan`). Rows
are tagged `optional` and stay in the timeline. The result carries two
headlines (section 6); the skill decides what to defer.

## 5. Running balance and free-to-spend

- Sort by date, then outflows before inflows within a day.
- `B(t)` = running balance after each event.
- Headroom `h(t) = min over s >= t of B(s) - floor`. Spending x today lowers
  every later balance by x, so the binding constraint is the lowest point AHEAD,
  not today's balance.
- `freeNow = h(today)`; also `h` just after each paycheck ("free after Dec 21").
- `freeNowHard` = same with optional rows removed.
- `low = {balance, date}` of the minimum. Below floor -> warning with the date
  and the shortfall; below 0 -> "would overdraw" warning.
- Same-day hazard: if an outflow and an inflow share a date and the
  outflow-first balance is < 0, add a row warning
  "if it goes before pay posts: -$603".

Floor = Config `checking_floor` (exists in the Sheet; `cfg()` does not read it
yet -> new key, `CFG_CACHE_KEY` bump).

## 6. API

Read action `plan` (both routers, Invariant 3), cached 5 min under `plan_v1`,
cleared wherever `invalidateLedgerCache` / card-balance invalidation runs.

    { asOf, days, floor,
      start: { balance, since },
      events: [ { date, kind: 'paycheck'|'bill'|'card'|'daycare'|'scheduled',
                  label, amount, balance, status: 'confirmed'|'est'|'scheduled',
                  optional, note, ref: { sheet, id } } ],
      low: { balance, date }, freeNow, freeNowHard,
      freeAfter: [ { date, label, free } ],
      warnings: [ string ] }

Later: attach to the `fresh` envelope so the tile updates on every write
(Invariant 8). Phase 1 refetches `plan` in `afterWrite` instead.

## 7. UI (Accounts tab)

- Tile `#acct-plan-tile`, "Free to spend now" + the amount, sub-line
  "lowest point ahead $X on <date> - floor $1,000", next paycheck with `est.`.
  Sorted with the other tiles (urgency = days to the low point when below floor).
- "Timeline v" expands inside the tile (like the daycare schedule): step chart
  (balance solid 2px, floor dashed, est. paychecks hollow circles, today and low
  labelled) + the event list (date | label | amount | balance after).
- Estimates: `~` + `est.` tag + dashed left edge. Optional: `optional` tag.
  Warnings: glyph + words. Nothing by hue alone.
- Phone first (390px). Mockup: chat 2026-12-13.
- Demo mode: `demoPlan()`.

## 8. Tests

- `testPlan` (fast suite, pure, node-runnable): weekend/holiday shift (Dec 6
  2026 -> Dec 4; Jun 19 2026 -> Jun 18; Dec 25 2026 -> Dec 24); source
  normalisation; min-of-last-4; +/-4-day confirmation; overdue paycheck not
  counted; Checking-only fixed rows; median due day; card `remaining` vs
  `statementBalance`; daycare settled-by-paid-row; netted exclusion; same-day
  ordering; `h(t)` = min ahead (a dip 3 weeks out limits today).
- Daycare parity test (client vs `plan.gs`), node only.
- Acceptance #11 -- reproduce the Dec 4 plan: `today = 2026-12-04`, start
  balance 1,609.06, bills as they stood that morning. Expect ~$519 free that day,
  ~$680 after Dec 11, ~$485 at the end of December (tolerance about +/-$50;
  paycheck amounts are estimates). Before building it, re-read the Dec 4 chat to
  pin exactly what "after 12/11" measured (free-after-paycheck vs cumulative).
  A mismatch means the planner or the plan is wrong -- find out which first.
- Cross-check: the Dec 12 skill run (balance 2,316.21; daycare Dec 24 risk
  -$603) should reproduce from the same inputs.

## 9. Phases

| Phase | Scope | Backlog | Deploy |
|---|---|---|---|
| 0 | Data fixes: Income Log id 37 date `5025-05-23` -> 2025-05-23; ids 80/81 blank dates (Mar 2026); daycare 2,400 vs 2,380; add Config `paychecks`, `planner_netted` | new rows | Sheet only |
| 1 | `plan.gs` core + `ledgerPlan` + `plan` action + `checking_floor` in cfg + Accounts tile/timeline + `testPlan` + acceptance | #5 #6 #8 #11 | backend + frontend |
| 1b | Skill runs `plan.gs` under node; Python projection removed; judgment steps unchanged | skill | skill file |
| 2 | Netted items, Fixed Log `scheduled` column, unopened-month projection polish, `fresh` envelope | #7 #9 | backend + frontend |
| -- | Optional-items panel stays in the skill | #10 | -- |

## 10. Failure modes (and what catches them)

- Pay date moved by payroll for a reason not in the holiday list -> estimate
  wrong by days. Caught by: `est.` styling, +/-4-day confirmation, overdue
  warning.
- Unlogged spending (Venmo, cash) -> balance too high. Mitigation: the floor.
- Card statement not yet closed -> amount is a lower bound. Labelled.
- A card-source fixed bill counted against checking -> double count. Caught by:
  Checking-only rule + test.
- Daycare counted twice (schedule + Fixed Log) -> caught by: Daycare excluded
  from 4c + settled rule + test.
- Skill and dashboard disagree -> impossible by construction once Phase 1b
  lands (same code); until then the skill's hash warning stands.
