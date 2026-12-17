# Production Master ← Asana sync

Fills four columns on the **VIDEO** and **AUDIO** tabs of the *2026 MPG Production Master* and
*2027 MPG Production Master* from the TV and Radio requests in Asana
(*2026 - TV Projects*, *2027 - TV Projects*, *2026 - Radio Projects*, *2027 - Radio Projects*).

| Column | Filled with | When |
|---|---|---|
| **COMPLETE** (TV) | the date the spot's **Edit - &lt;ISCI&gt;** subtask was checked off; until then, that subtask's **due date** | per spot, so a 3-spot request fills each row as each edit is done |
| **COMPLETE** (Radio) | the date **Upload to FTP**, **Upload to Amplifi** or **Upload to Dropbox** (On Hold messages) was checked off (whichever came first); until then, the upload's due date | |
| **WRITTEN** | ● | when the request's **Copywriting** subtask is checked off |
| **APPROVED** | ● | when the request's **Script Approval** subtask is checked off |
| **TALENT** | the talent from the spot's script, e.g. `Ben & Randi` | as soon as the script is attached; kept up to date until Script Approval is checked off |
| **SENT** | ● | when **Send script to talent** (radio) / **Send script to audio talent** (TV) is checked off |
| **RECEIVED** | ● | when **Receive audio from talent** / **Receive audio track from talent** is checked off |
| **SHIPPED?** (TV) | ● | when the spot's **Send Links - Broadcast** subtask is checked off |
| **SHIPPED?** (Radio) | ● | when all of the request's Upload subtasks (FTP, Amplifi, Dropbox) are checked off |
| **Preview Links** (TV) | ● | when the spot's **Send Links - Preview** subtask is checked off |

**SHIPPED? works both ways too.** Put ● in SHIPPED? and the next sync checks off, in Asana:
- TV: that spot's *Send Links - Broadcast* (each spot has its own, like Send Links - Preview).
- Radio: the request's open *Upload* subtasks (FTP, Amplifi, Dropbox), but only once **every** spot of
  that request on the sheet has ● in SHIPPED?, since the uploads cover the whole request.

**SENT works both ways too.** Put ● in SENT and the next sync checks off *Send script to talent*
(radio) / *Send script to audio talent* (TV), once **every** spot of that request on the sheet has ●
in SENT (the script goes out once per request).

**RECEIVED works both ways too.** Put ● in RECEIVED and the next sync checks off *Receive audio
(track) from talent*, the same way: once **every** spot of that request on the sheet has ● in RECEIVED.

**Preview Links works both ways.** Put ● in Preview Links on the sheet and the next sync checks off
that spot's *Send Links - Preview* subtask in Asana. Each spot has its own subtask, under the spot's
heading on the request (`TCH 1032-05-27 - …:`), so only that spot's subtask is checked off.

**Unchecking works both ways too** (Preview Links, SHIPPED?, SENT, RECEIVED):
- Clear the ● on the sheet and the next sync unchecks the step in Asana. For SENT, RECEIVED and radio
  SHIPPED?, clearing it on any one spot of a request unchecks the step, and the ● is cleared on the
  request's other spots too (radio SHIPPED? unchecks every Upload step).
- Uncheck the step in Asana and the next sync clears the ● on the sheet.

To tell which side changed, the sync remembers the last value both sides agreed on, on a hidden tab
called **Sync Memory** in the 2027 Production Master. Don't edit it. If it is deleted, nothing breaks:
the sync starts remembering again, and until a cell has been seen checked on both sides it is never
unchecked (a check always wins). Only a cell holding just ● is cleared; anything else typed there is left.
WRITTEN, APPROVED, COMPLETE and TALENT still only fill from Asana.

**Talent** is read from the Google Doc scripts attached to the request. It uses the doc named with
the spot's job number (e.g. `WORLD 3838-30-27 - Q1 Q2 Branding`), then the Spanish `SSP_` copy,
then the request doc. TV scripts give it as `TALENT: BEN AND RANDI`; radio scripts as `ANNCR: JOHN`.
`AND` becomes `&` and names are written in the same style as the sheet. `TBD` is skipped, and the
spot is checked again on the next run.

## Safe by design

- **It only fills blank cells**, with two exceptions:
  - A **date** in COMPLETE follows Asana: it shows the Edit (TV) or Upload (radio) subtask's due date,
    and becomes the real date once that subtask is checked off. If the subtask has no due date, a date
    typed in stays until then. Text in COMPLETE (`na`, `N/A`) is never changed.
  - **Talent the sync wrote** (the cell has a note "Talent from the Asana script: …") is updated if the
    script changes, until Script Approval is checked off. Type over it and the sync leaves it alone.
  Each cell is checked again just before it's written.
- Talent initials stay in capitals (`TALENT: EE` → `EE`); names are written like the sheet (`Ben & Randi`, `N/A, No Audio`).
- **Columns A–B are never touched.** They come from IMPORTRANGE.
- Rows are matched by the ISCI on the row (`COUN 1012-30-27`) to the Asana request covering that
  job number (`COUN 1012-1013 - …`), so the row's position doesn't matter. When the same job number
  exists in two years, the year in the ISCI picks the right request. That includes 2026 jobs
  that live in the 2027 project, like `TCH 2469-15-26`.
- Normal runs only look at open requests and ones finished in the last 30 days, so they stay fast.
  **Full resync** looks at every request. It is for filling in older rows, and it carries on where
  it stopped if it runs out of time.

## Sync Report tab: "why didn't this row fill?"

Every run rewrites a **Sync Report** tab on the 2027 Production Master. It lists each row that's still
missing something and why, for example:
- `COMPLETE (has a planned date): "Edit - TRA 1028-15-27 - …" not checked off yet`
- `COMPLETE shows the due date (12/18) until "Edit - TCH 1031-05-27 - …" is checked off`
- `TALENT: script has no "TALENT:" or "ANNCR:" line`
- `No Asana TV request named with PEDEN 1002`: the request's name doesn't start with the job number.

## One-time setup (about 5 minutes)

1. Open the **2027 MPG Production Master** and go to **Extensions → Apps Script**.
   The script updates *both* sheets from there; you don't need it in the 2026 one.
2. Create two script files named `PmLogic` and `PmSync`, and paste in `PmLogic.gs` and `PmSync.gs`
   from this folder. Save.
   - If the project already has a function called `onOpen`, delete the one-line
     `function onOpen() { pmAddMenu(); }` from `PmSync` and add `pmAddMenu();` inside the existing `onOpen`.
3. Reload the spreadsheet. A **Production Sync** menu appears.
4. **Production Sync → Set Asana token…** Paste an Asana personal access token
   (Asana → My Settings → Apps → Developer apps). You can reuse the billing script's token.
5. **Production Sync → Sync from Asana now.** Google asks for permission the first time
   (Sheets, Docs, and outside connections for Asana). A note at the bottom right says how many cells it filled.
6. **Production Sync → Turn on auto-sync (every 30 min)**. From then on it runs on its own,
   even with the sheet closed.
7. Optional: **Full resync** once, to fill in blanks on older rows (e.g. the 2026 AUDIO tab).

## Settings

At the top of `PmSync.gs`, in `PM`:
- `PROJECTS`: Asana project ids. Add the 2028 projects and Production Master next December.
- `RECENT_DAYS` (30): how far back a normal run looks at finished requests.
- `TALENT_AFTER_APPROVAL` (false): set to true to fill talent only once Script Approval is checked off.
- `DOC_CACHE_MINUTES` (120): a script doc is re-read at most this often, which keeps runs fast.
  A talent change in a script shows up on the sheet within this time.
- `FETCH_BATCH` (25): how many Asana requests are read at once.

Each VIDEO and AUDIO tab shows **Last Asana sync: 12/16/2026 10:24 AM** in row 1, above the last
header column (M on VIDEO, L on AUDIO). It adds "(more on the next run)" if the run ran out of time, or
the number of problems if any. The sync writes it only into an empty cell or over its own earlier stamp.

A run that runs out of time (4½ minutes) picks up where it stopped on the next run. The Executions
log shows how long each part of a run took.

## Tests

`node production-master/test/pm-logic.test.js` checks the parsing against real request names,
scripts and sheet rows.

## Row colors (TV and radio)

**Production Sync → Set up row colors (TV + Radio)** (run once) colors each row on both sheets'
VIDEO and AUDIO tabs:

| Color | When | Wins over |
|---|---|---|
| grey | SHIPPED? has ● | green, blue |
| green | TV: **Sent For Approval** has ●. Radio: **RECEIVED** has ● (audio received) | blue |
| blue | COMPLETE is today | |

These are ordinary conditional-formatting rules, so colors change the moment a cell changes, not at the
next sync. The tabs' old whole-row rules for these columns are replaced; every other rule, such as Canceled, is kept. Running it again is safe.
