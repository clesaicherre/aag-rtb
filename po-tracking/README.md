# TMG PO Tracking: status, entry form and reminders

Adds a **PO Tracking** menu to the PO sheet. The AAG billing script in the parent folder is separate.

## Setup

1. Open the sheet and go to **Extensions → Apps Script**.
2. If there is already code there, check it for a function named `onOpen` before going on. A project can only have one.
3. Add a script file named `PoTracking` and paste in `PoTracking.gs`.
4. Add an HTML file named `PoForm` and replace its contents with `PoForm.html`.
5. Save, then reload the sheet. The **PO Tracking** menu appears after a few seconds. Google asks each person to
   approve the script the first time they use it.

The sheet also needs the columns and tabs below. They are already on the test copy.

## Status columns (year tabs, R to U)

| Column | Filled by | Meaning |
|---|---|---|
| Waiting on | Person | `Quote` or `Actuals`. Clear it when the final cost is in. |
| Status | Formula | Waiting on quote, Waiting on actuals, Missing info or Complete |
| What's missing | Formula | The blank fields |
| Days open | Formula | Days since Date Issued, until the PO is Complete |

- A PO always needs a date, purchaser, vendor, client, bill month and description.
- Vendor cost and a card or check are also needed, unless the PO is waiting on the vendor.
- Client quote is needed only when Dealership Materials is checked, unless the PO is waiting on the vendor.
- `Quote` stops counting once a vendor cost is entered. `Actuals` has to be cleared by hand.

For a new year, duplicate the latest year tab so the formulas come with it.

## Entry form

**PO Tracking → New PO…** fills the next empty numbered rows and shows the PO numbers. Choices come from **PO Lists**.
The year tab is chosen from the bill month, so January 2027 goes on the 2027 tab even if it is entered in December.

With more than one client, choose one PO listing all of them, or a separate PO for each. Separate POs can use the same
amount for each client or split a total evenly.

## Reminders

Options are on **PO Settings**.

- **Preview reminders** shows every email without sending.
- **Email me a test copy** sends one email to you with every reminder in it.
- **Start weekly schedule…** asks to confirm, then emails purchasers their own open POs each week, from the account of
  the person who started it. The manager gets POs open longer than the overdue limit, and POs whose purchaser is not an
  active person on **QB Employees**.
- **Stop weekly schedule** turns it off. It must be used by the person who started it to remove the schedule, but
  setting **Reminders on** to `No` stops the emails for everyone.
