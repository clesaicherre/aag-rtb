# Agency Real Time Dashboard

One page that shows, for every client, what this month's billing looks like right now: TV,
Radio and Digital/Art from Asana, priced at the rate card, against the client's monthly budget.
It uses the same sources and pricing rules as *Fred Anderson AAG Real Time Billing*. It does
**not** build billing tabs or move anything to later months; it only shows where each client stands.

It starts with the three Fred Haas stores: **WORLD**, **COUN** and **FHN** (Nissan).

## What you see

![Dashboard preview (test data)](preview.png)

*Preview made from test data: real Fred Haas job names, made-up amounts.*

**Dashboard** tab: one row per client, grouped (Fred Haas), with a group total and an agency total.

| Column | Meaning |
|---|---|
| TV / Radio / Digital / Art | This month's priced jobs, by section |
| Total this month | Sum of the above |
| Budget left, % of budget | Against the budget on **Dash Clients** |
| Of which shared jobs | This client's share of FHT / HAAS jobs |
| Marked Billed in Asana | Total of jobs whose Asana *Billing* field is already "Billed" |
| Lines to check | Lines with no price, or a price that needs confirming |
| Status | **On track**, **Near budget** (90%+, yellow), **OVER by $…** (red), or **No budget set** |
| Jobs set for next month | Asana jobs already set to next month's Billing Month |

Below the table, **Lines to check** lists every line to look at, with its Asana link.

**Dashboard Detail** tab: every priced line (client, section, Asana job, line, amount, full cost of
shared jobs, Asana Billing status, how it was priced, what to check, link).

## Where the numbers come from

- **Jobs**: Asana tasks in *{year} - TV Projects*, *Radio Projects* and *Art Projects* whose **Billing
  Month** is the month on the dashboard (the current month unless `DASHBOARD_MONTH` is set). Tasks
  marked Canceled, Internal, Meeting Material or Copy Points are left off. In January and February
  last year's projects are read too.
- **Which client**: the code at the start of the task name (`WORLD 2568-2575 | Toyotathon TV`).
  - **Shared codes** are split evenly: **FHT** (Fred Haas Toyota) between WORLD and COUN, and **HAAS**
    between WORLD, COUN and FHN. The split follows the client projects the Asana task is in
    (*WORLD Project*, *COUN Project*, *FHN Project*). `HAAS 7739` sits in WORLD and COUN, so it is
    split two ways. If the task is in none of them, the **Dash Shared Codes** list is used.
  - A task named for one client but sitting only in another client's project (e.g. `WORLD 7534` in
    *COUN Project*) is still that client's, highlighted to confirm.
- **TV and Radio** are priced exactly like AAG billing. Spots come from the request form or the
  spot subtasks, priced by length and type. Translation is $130 per Hispanic script. Shipping is
  deliveries × $85 (TV) or $20 (radio), from the form's DISTRIBUTION count or the Asana `Deliveries`
  field. If neither has a count, shipping is left blank and listed to check.
- **Art**: hours on the request form × the hourly rate, plus EB deployments and animated banners.
  If the form has no hours, Toggl time logged against the job number is used (24th of last month
  to the 23rd, or today).
  The AAG-only rules (first-WB-of-the-month discount, one free EB) are not applied. A client's free
  EB deployments can be set on **Dash Clients**.

## Setup (about 10 minutes)

1. Create a new Google Sheet, e.g. *Moran Agency Real Time Dashboard*.
2. **Extensions → Apps Script.** Add four script files and paste in:
   - `Logic` ← `Logic.gs` from the main folder of this repo (unchanged)
   - `Sources` ← `Sources.gs` from the main folder (unchanged)
   - `DashLogic` ← `agency-dashboard/DashLogic.gs`
   - `Dashboard` ← `agency-dashboard/Dashboard.gs`

   Save, then reload the sheet. An **Agency Dashboard** menu appears.
3. **Agency Dashboard → Create / refresh setup tabs.** This makes:
   - **Dash Clients**: code, name, group, **monthly budget**, Asana client project, free EB
     deployments a month, and whether to show it. *Fill in the Fred Haas budgets.*
   - **Dash Shared Codes**: FHT and HAAS and who shares them.
   - **Dash Rates**: the agency rates (copied from the 2026 AAG rate card) in **Default**, plus one
     column per client. *Put a client's own rate in its column wherever the Fred Haas rate card
     differs*; blank cells use Default.
   - **Dash Config**: Asana field ids, project names, Toggl window, and `DASHBOARD_MONTH`.
4. **Agency Dashboard → Set API tokens…**: the same Asana personal access token and Toggl API token
   used for AAG billing. They are stored with the script, not in the sheet.
5. **Agency Dashboard → Refresh now.** Then **Turn on hourly refresh** to keep it current.

## Adding more clients

Add a row to **Dash Clients**: the code their Asana jobs start with, their name, a group (e.g.
*Fred Anderson*), budget and Asana client project. If they have shared job codes (like AAG for
Anderson), add those to **Dash Shared Codes**, and add a rate column on **Dash Rates** if their
rates differ. Nothing in the code changes.

Each refresh opens the request form on every job, so a large client list takes longer. Apps Script
stops a run at 6 minutes, so add clients a few at a time and check how long **Refresh now** takes.

## Testing

`node agency-dashboard/test/dashlogic.test.js` checks the registry, who-pays rules, rate overrides,
shares and the budget summary against real Fred Haas job names.
