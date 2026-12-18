# AAG Real Time Billing: one-click monthly tab

This adds an **AAG Billing** menu to *Fred Anderson AAG Real Time Billing*. Each month you
click **Build billing month…**, enter `2026-12`, and it creates a **December 26** tab at the
front of the workbook. The tab uses the same layout as the tabs you build by hand.

## What it does, in order

1. **Pulls in accruals first.** It bills every line on the **Accrual Queue** tab that is due
   this month *or any earlier month*. It also lists anything on the old **Accruals** tab tagged
   with this month (e.g. `DEC`) at the top of the new tab, for you to place by hand.
   - If Asana now sets a later **Billing Month** for a job on the old Accruals tab (e.g. Jan in
     *2027 - TV Projects*), that job is moved to the Accrual Queue for that month instead of being
     billed now. A TV/Radio request moved this way always gets a Shipping row, at $0 if it had none.
     When that month is built, the job is billed from the queue and not priced again from Asana.
2. **Adds recurring charges** from **RTB Recurring**: AutoFlyte and Mystery Shops. COL website hosting ended after November 2026 (billed separately); a store with nothing to bill and no budget gets no block on the tab.
3. **TV and Radio from Asana.** It takes every task in *{year} - TV Projects* / *Radio Projects*
   whose **Billing Month** is the month you're building, and keeps only AAG store codes.
   FOB, WORLD, ZTOY and so on are skipped.
   - It reads spot lengths from the ISCI code (`NAS 2589-30-26`). For ranges like `TRA 2556-2557`,
     it reads them from the spot subtasks (`TRA 2556-15-26 - …:`).
   - Prices come from the 2026 rate card. TV: New, Donut (if "Donut" is in the name), Rev
     ("Revised" or "Charge as Revision"), Vertical $500. Radio: :60 $295, :30 $290, :15/:10/:05 $235.
   - **Shipping = deliveries × $85 (TV) or $20 (radio).** See "Deliveries" below.
   - **Translation = $130 per script** on Hispanic/Spanish spots (vertical versions aren't counted).
   - **Spots on one request are listed together** under one header with one shipping line. Carried-over
     spots are paired using the Asana task's job range (e.g. TCC 2501-2504).
4. **Art from Toggl.** It totals hours logged from the 24th of last month to the 23rd of this
   month (the same window as your Rules tab), rounds to the nearest quarter hour, and bills at $80/hr.
   It matches time to a job by the job number in the Toggl description or project name
   (e.g. `TRA 7567`).
   - Each client (job prefix: BGMC, CHEV and CGR count separately) gets one free deployment a
     month, on its own first EB project with deployments (never a shared AAG job), labelled "1 Free EB Deployment". Deployments
     on any other project (WB, ART, a second EB) are $175 each.
   - Each client gets one WM discount a month, on its own highest WB project (the one with the most hours; shared AAG jobs never get it): .25 hr off at
     2 hrs or less, .50 hr off over 2 hrs. If none of its WB projects has hours yet, the first one
     is marked "(WM Discount)" with a note to take it off when pricing.
   - Art tasks set to this Billing Month that have no Toggl time are listed at $0 and highlighted.
5. **Shared AAG jobs are split across stores.** The **RTB Splits** tab comes first: list a job
   (`AAG 7612`) and the stores that pay (`CADI`, or `KRA, KGR, KGV`, a group name, `ALL` or `AAG`).
   Otherwise it reads a list of store codes in the name (`… - AFM, AGV`), or it reads `(Split between KRA, NRA, TRA)` or
   "all locations" from the name, or group words like *Upstate*, *RDU*, *AVL*, *Fort Myers*
   (set on **RTB Groups**). `BILL TO AAG` jobs go in the AAG block. An AAG job with no split
   noted goes in the AAG block, highlighted with "confirm with Jess".
6. **Keeps each store within its budget.** If a store is over, it splits jobs rather than moving them:
   - First, it splits one of this month's jobs over 2 months (the smallest job that is enough).
   - If no job is big enough for that, it splits one over 3 months.
   - If it's still over, it splits the largest job over 3 months and checks again with the next job.

### Broken-out charges (TCC shoot and talent usage)
For stores listed in the **SEPARATE_SHOOT_STORES** setting (default **TCC**), shoot installments don't count toward the
monthly budget. RTB Recurring rows whose Section is **Separate** (such as the TCC talent usage) don't count either.
The store block shows a **COST** line (the monthly production bill, used for the total sheet), then the broken-out
lines, then **TOTAL COST**. The summary's Billed and Owed columns show production only.


   A TV or Radio job's shipping line is always split the same way as the job. Jobs are never spread over more than 3
   months, and shared, recurring and already-scheduled lines are never split again. Every later
   installment goes on the **Accrual Queue** with its month, so it is pulled in automatically
   when you build that month. Stores that were adjusted, or are still over, are marked
   "notify Jess" (per the Rules tab).

The new tab has a **Budget / Billed / Over-under / Status** summary in columns H–L.
**Yellow** rows need your input: a missing price, a missing delivery count, or a split to confirm.

To move or spread any single line by hand, click the line, then use
**AAG Billing → Defer / split selected line…**.

## One-time setup (about 10 minutes)

1. Open the billing sheet and go to **Extensions → Apps Script**.
2. Create four script files named `Logic`, `Config`, `Sources` and `Code`, and paste in the
   matching `.gs` file from this folder. Save, then reload the spreadsheet.
3. Go to **AAG Billing → Create / refresh config tabs**. This creates:
   - **RTB Stores**: codes, names and budgets, read from your November tab. *Check the budgets.*
   - **RTB Recurring**: AutoFlyte and Mystery Shops, read from November.
   - **RTB Groups**: Upstate / RDU / AVL / Fort Myers members. *Check these.*
   - **RTB Splits**: AAG jobs that only some stores pay for (job number → store codes).
   - **RTB Budget Changes**: a store's new monthly budget from a given month on (e.g. LFM $5,000
     from 2027-01). Earlier months keep the RTB Stores budget.
   - **RTB Adjustments**: one-off changes to single jobs. Column B moves a job to a later month
     (YYYY-MM): old Accruals tab rows and Open Accrual Queue lines for it are queued for that month.
     Column C splits a job into that many installments (shipping too), whether or not the store is
     over budget. Rebuild the month after editing it.
   - **RTB Config**: settings and rates. *Fill in `TOGGL_WORKSPACE_ID`* (the number in your
     Toggl reports URL).
   - **Accrual Queue**: the running list of everything moved to a later month.
4. Go to **AAG Billing → Set API tokens…** and paste:
   - an Asana personal access token (Asana → My Settings → Apps → Developer apps)
   - a Toggl API token (Toggl → Profile settings → API token)

   The tokens are stored with the script, not in the sheet.
5. The first build also copies every open `1 of 2 installs` / `5 of 6` line from your November
   tab into the Accrual Queue, so December picks up all the second and third installments.
   This happens only once.

## Rates and the rate check

Rates come from the AAG rate card in Drive (*RateCard_AAG_2026_20260227_0924.xlsx*, "2026 AAG Rate"
column; linked from the **AAG RTB Rules** tab). They are stored on **RTB Config**, and the build reads
them from there, so change a rate on that tab and the next build uses it.

Every build runs a **rate check** and writes the **Rate Check** tab (also: **AAG Billing → Check rates
vs last month**). It shows:
- **Rates on RTB Config**, compared with the rate card and with last month's build. A changed rate is
  marked *Changed*, with the % difference. Each build saves its rates on the **Rate History** tab for this.
- **Billed rates by type**: what every TV spot, radio spot, shipping and translation line on last
  month's tab and this month's tab works out to (installments are multiplied back to the full cost;
  shared AAG jobs use the full cost in the AAG block).
- **Lines priced differently from the rate card**: *Out of line* (no rate matches) or *Check type*
  (matches a different rate for that length, e.g. a "New" spot billed at the Donut rate).

The 2027 rate card takes effect April 1, 2027. When it does, update the rates on RTB Config; that
month's rate check will list every change.

## Things to know

- **Deliveries.** Asana has no delivery count today, so shipping lines come out blank and
  yellow. Add a **Number** custom field called `Deliveries` to the TV and Radio projects, and
  shipping will price itself.
- **January.** The script looks for *2027 - TV Projects* and so on automatically. In January
  and February it also checks the 2026 projects, so jobs set up late in the year aren't missed.
- **Re-running a month** is safe. It reopens that month's accruals, deletes the deferrals it
  made, and builds the tab again.
- **Budgets change?** Edit **RTB Stores**. **Rates change?** Edit the rate rows on **RTB Config**.
