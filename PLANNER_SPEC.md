# Paycheck planner -- spec v2 (backlog #5)

**Status: approved and built 2026-12-27** (`plan.gs` + Accounts tile). Replaces the
2026-12-13 version (in git history). Read INDEX.md first; its invariants apply.
Live balances are left out because the repo is public; they are in the Backlog tab, #5.

## 1. What it answers

"How much can I spend today without checking dropping under the floor before the
next paychecks arrive?" plus the dated list of paychecks and bills behind that
number.

**Definition.** Free to spend = (lowest projected balance from today to the end
of the window) - floor, after setting aside money already promised, counting
required bills only and normal card spending. Spending $X today lowers every later
balance by $X, so the lowest point AHEAD is the limit, not today's balance.

## 2. What approving this decides

| # | Decision | Why |
|---|---|---|
| A | Headline counts **required bills only**. Optional transfers (IRA, 529, emergency fund, extra loan) are listed below it with what happens if you make them all. | With them included the number is usually far below zero: true, but useless, because you choose which ones to make. |
| B | Money set aside is its own Config line (`checking_holds`) and comes off **immediately**. | The Dec 13 design had no way to know about a promised payment still sitting in checking, and would overstate free cash by exactly that amount. |
| C | A card statement that hasn't closed counts as **max(charges so far, typical statement)**. | Charges so far is a floor on the bill, so it makes the headline too high. See 5d. |
| D | No new endpoint. The plan ships inside `cardBalances`. | See 3. |
| E | #6, #7, #8 and #11 are built as part of #5. #9, #23 and #33 stay separate. | #5 gives wrong answers without them. |

## 3. Architecture (changed)

The Dec 13 spec had a new read action `plan`, its own cache, and a refetch after
every write. Instead: `_computeCardBalances()` attaches `plan` to its result, the
same way `daycare` was added on 12/24.

- That function has already read Txns, Fixed Log, Income Log, Card Payments and
  Card Trackers, so the planner adds **no sheet reads and no request**.
- `all`, `cardBalances` and the `fresh` envelope all carry it, so the tile is
  right after every save with no refetch (Invariant 8 holds as is).
- One cache and one invalidation path, not two that can disagree.

New file `plan.gs` (ES5, ASCII):

- `_planTimeline(inputs, today)` -- **pure**: no SpreadsheetApp, no `cfg()`, no
  argument-less `new Date()`. All rules live here.
- `_planInputs(cb, today)` -- the only impure part: gathers rows and config.
- `_planAttach(cb)` -- try/catch wrapper. A planner failure becomes
  `plan: {error}`. It can never blank the card tiles.
- `testPlan()` -- pure, runs in the editor and under node.

**Reuse, never recompute:** start = `ledgerCheckingBalance()`; card amounts and due
dates = the `cards` object just built; daycare amount = Config.

## 4. Config (Sheet)

| Key | Value | Notes |
|---|---|---|
| `checking_floor` | 1000 | exists; `cfg()` doesn't read it yet |
| `paychecks` | `Schrodinger: 6,21; St. Joe's: every 14 days from 2026-12-11` | new, required |
| `planner_netted` | `Student Loans` | new; paid from NHSC/HYSA money |
| `checking_holds` | `Venue: 8000` | new; edit it from the tile, and remove the line once the payment is logged |

Unreadable or missing `paychecks` or `checking_floor` -> the tile says which key to
fix and shows **no number**. Window (45 days), holidays and the optional-item names
are constants in `plan.gs`, not Config keys, until one needs changing.

## 5. Rules

**5a. Paychecks.** Dates from `paychecks`; a weekend or holiday (Jan 1, Jun 19,
Jul 4, Thanksgiving, Dec 25) moves to the previous business day. Source names match
on letters only, so St. Joe's / St Joe's / St Joes are one stream.
- Amount = lowest of the last 6 deposits, ignoring any more than 10% below their
  median. (Dec 13: lowest of last 4. After the Feb 2026 bonus cycle, one short
  check would have dragged the estimate about $950 low through April.)
- A logged deposit within 4 days of the expected date = already in the balance.
- Expected date passed, nothing logged -> not counted, and the tile says so.
- Anything not in `paychecks` (STAR, NHSC, refunds, FSA) is never forecast.

**5b. Fixed bills.** Fixed Log rows with source `Checking` only; card-paid rows
arrive through the card's statement. Zero amounts skipped.
- Current month, and any later month already opened: unpaid rows. Previous month: still-unpaid rows are carried to
  today and labelled. Older unpaid rows are ignored (35 exist, back to 2024; they
  look like bookkeeping leftovers).
- Months not opened yet: same bills, amount = median of the last 3 months, marked
  estimated. **Needed on day one:** January isn't open and holds most of the window.
- Usual day = median of the last 6 payments, measured from the 1st of the row's
  month (a bill paid outside its month can't scramble it).
- **Payday rule (new).** If a forecast paycheck lands 0-3 days after a bill's usual
  day, the bill goes on that payday, after the deposit. You pay the mortgage when
  the check lands (18 of 24 on the day of the latest deposit; car 16 of 23).
  Without this rule the plan shows dips that never happen.
- Config `bill_days` (`Cell Phone: 1`) sets a bill's day outright: no usual day, no
  payday rule. An early day lowers free-now until the next paycheck.
- A usual or set day already past this month -> today.

**5c. Netted bills (#7).** A `planner_netted` bill is left out both ways, **except**
while its transfer has landed and the bill is unpaid: then the money isn't yours to
spend, so the bill counts. (In September 2026 that lasted 14 days.) Bill
paid but no matching deposit logged -> warning.

**5d. Cards.** Closed statement: `remainingStatement` on `dueDate`; past due and
unpaid -> today, flagged (the Dec 13 rule silently dropped it). Next statement, if
due inside the window: max(charges so far, median of the last 6 cycles).

Tested on 36 past statements, 20 days before each closed:

| Estimate | Average miss | Worst underestimate |
|---|---|---|
| charges so far (Dec 13) | $577 low | $3,141 |
| max(so far, typical) | $109 low | $1,731 |

Across all cards, charges so far missed $2,100-4,300 per cycle. So "free" means free
**beyond normal card spending**.

**5e. Daycare.** Port `daycareSchedule`, `_dcClosedOn` and `dcSettle` to `plan.gs`.
Paid state = oldest-first, exactly as the tile does since 12/24. (The Dec 13 "paid
within 7 days" rule fails on the October row that covered two payments.) The client
keeps its copy; the two were checked equal over 40 payments (change one, change both). The FSA
reimbursement is never counted.

**5f. Order within a day.** Hard-dated outflows (cards, daycare), then deposits,
then payday bills. This keeps the Dec 24 kind of risk visible.

**5g. Holds.** Subtracted from the start balance at once, whatever the due date. If
you log the payment and forget to delete the hold, it is subtracted twice: the
number goes far too low, the tile lists the hold, and it warns outright when holds
exceed what's in checking. Removing the hold without logging the payment is the worse
mistake: the number goes too high and nothing warns. Edited from the tile since
2026-12-27 (`setCheckingHolds`; it refuses if the Sheet changed since the page loaded).

## 6. Payload

    cardBalances.plan = {
      asOf, end, floor, start,
      holds: [{name, amount}], available,          // start - holds
      free, low: {date, balance},                  // required only
      next: {date, label, free, low},              // free after the next paycheck
      state,                                       // short | optional | clear
      events: [{date, kind, label, amount, balance, est, note}],
      optional: {total, items: [{date, label, amount}], low: {date, balance}},
      warnings: [string]
    }   |   {setup: string}   |   {error: string}

Version bumps: `CARD_CACHE_VERSION` cards_v4, `CFG_CACHE_KEY` cfg_v11, client
`SNAP_VERSION` 4. `ledgerEnsureQuarterly` now also clears the card cache when it
adds a row (it didn't, because rows landing unpaid moved nothing).

## 7. Tile (Accounts tab)

Fixed position: second, right after Checking.

    Free to spend                  [optional won't all fit]
    FREE NOW            AFTER JAN 6 PAY
    $400                ~$900
    low $1,400 today    low ~$1,900 on Feb 5
    <> Set aside: Venue $8,000
    ! All $3,000 of optional transfers would put checking at ($1,100) on Feb 5
    [ Timeline v ]

- Expanded: small step line (inline SVG, not another Chart.js instance) with the
  floor marked, then the dated list with balance after each row, then optional
  transfers as a separate block. The balance column always matches the headline.
- Estimates: `~` plus `est.`. State is always in the chip's words; the tile
  is outlined (red) only when required bills break the floor, because the other tiles'
  outline colours mean days to due. No dashed outlines.
- Saved snapshot from an earlier day: number muted, "as of Dec 24", no outline.
- Backend without `plan`: no tile. Push and redeploy work in either order.
- `demoPlan()` for demo mode.

## 8. Tests -- what correct looks like

**Live Sheet, 2026-12-27.** Five figures (checking, after the hold, free now, free after
the next paycheck, low with every optional transfer made) were fixed by a prototype
before the build, and `plan.gs` reproduced all five to the cent. The same day's
post-daycare balance also agreed within $10 with a plan worked out by hand on Dec 24.

**Dec 4 plan (#11) -- the old target was misread.** "~$680 after 12/11" was what was
left of that one paycheck, not free cash. Fed the plan's own inputs, checking stands
**$519.06, then $1,201.49, then $486.84** above the floor. The headline is the smallest
of the three, $486.84, because money spent on Dec 4 is also missing at month's end.

**Dec 12 plan:** daycare before pay on Dec 24 = **($603.32)** with that plan's emergency
fund transfer, ($103.32) without it.

**Not used:** replaying past daily balances. The ledger closes below zero every day
from Oct 15 to Oct 29, which suggests some dates or entries
there are off, so it can't be the answer key.

Unit tests: weekend/holiday shift (2026-12-06 -> 12-04, 06-19 -> 06-18, 12-25 ->
12-24); name matching; low-check exclusion; 4-day match; overdue paycheck not
counted; payday rule; netted bill in all three states; past-due card; double daycare
row; hold; bad Config -> setup message. Identity on every run: `free = low - floor`
and last balance = available + sum of events. Breaking any of 14 rules on purpose fails
the suite.

## 9. Ship

Paste + redeploy: `plan.gs` (new file in the editor), `apps_script.gs` (editor name
`dashboard.gs`), `ledger.gs`, `tests.gs`. Then run `runTests()`. Frontend ships by push;
either order works.

**#33, built 2026-12-27:** `plan.daycare` gives the day the next daycare payment must be
held in checking, and how much. Live check: due Jan 29 -> $0 until Jan 6, then $2,309.60,
$2,380 from Jan 8. Rule and reason are in `_planDaycareHold`.

**Later:** #23 cash-runway runs this code (already shown to work under node), #9 scheduled
payments. #10 stays in the skill.

## 10. Known limits

- Cash and Venmo not logged yet are invisible. The floor is the buffer.
- The paycheck just before the February bonus ran about $890 under the estimate in 2026.
  Expect the same around Feb 19, 2027.
- A bigger-than-usual card month beats "typical" until the charges are logged.
- Nothing past 45 days is counted. A crunch at day 50 won't show yet.
