# TMG PO Tracking: status, entry form, locked rows and reminders

POs are created only through a form. Employees can edit a few columns once the PO exists. The AAG billing script in the
parent folder is separate.

There are two Apps Script projects:

| Project | Files | Who can open it |
|---|---|---|
| Attached to the sheet | `PoMenu.gs` | Anyone who can edit the sheet |
| On its own, in the admin's My Drive | `PoTracking.gs`, `PoForm.html`, `PoAdmin.html` | Only the admin. Do not share it. |

The form saves with the admin's access, because the rows are locked for everyone else. It is separate because anyone who
can edit a sheet can also edit the script attached to it, and could make it do something else as the admin.

## Setup

**The form project**

1. Go to script.google.com, choose **New project** and name it `PO Tracking form`.
2. Replace the contents of `Code.gs` with `PoTracking.gs`. Check that `PO_SHEET_ID` near the top is the right sheet.
3. Add HTML files named `PoForm` and `PoAdmin`, and replace their contents with the matching files. Save.
4. Choose **Deploy → New deployment → Web app**. Set **Execute as** to `Me` and **Who has access** to anyone within the
   company. Deploy, approve access, and copy the link ending in `/exec`.
5. Paste the link next to **Form link** on the **PO Settings** tab.

**The sheet**

6. In the sheet, go to **Extensions → Apps Script**. Delete any earlier `PoTracking` and `PoForm` files, add a script file
   named `PoMenu`, and paste in `PoMenu.gs`. Save and reload the sheet.
7. Choose **PO Tracking → Admin…**, then **Lock the sheet**.
8. Test with someone who is not an admin: they should be unable to type in a blank row, and able to create a PO.

After changing the form project, use **Deploy → Manage deployments → Edit → New version**. The link stays the same.

The sheet also needs the columns and tabs below. They are already on the test copy.

## Who can edit what

| Cells | Employees | Admins |
|---|---|---|
| Blank rows, PO number, date, purchaser, vendor, client, description | Locked | Yes |
| Bill Month, Vendor quote, Client quote, Dealership Materials, Billed to client | Once the PO exists | Yes |
| Invoice/check, Invoice/AMEX, Waiting on | Once the PO exists | Yes |
| PO Lists, PO Settings | Locked | Yes |

- Admins are the person who deployed the form, plus anyone under **Admins** on **PO Settings**. The spreadsheet's owner,
  or the managers of its shared drive, may also be able to remove a lock.
- Year tabs without the status columns (2025 and older) are not locked by this.
- Sorting is blocked for employees. For filtering, they may need **Data → Create filter view**.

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

For a new year, duplicate the latest year tab so the formulas come with it, then use **Lock the sheet** again.

## Entry form

**PO Tracking → New PO…** opens the form in a popup, with a link to open it in a tab instead. It fills the next empty numbered rows, unlocks their
editable columns and shows the PO numbers. Choices come from **PO Lists**. The year tab is chosen from the bill month, so
January 2027 goes on the 2027 tab even if it is entered in December.

- The purchaser is whoever is signed in to Google. It cannot be changed on the form.
- Every required field has to be filled in. Only the amounts and payment can be blank, and only when the PO is waiting on
  a quote or actuals.
- With more than one client, choose one PO listing all of them, or a separate PO for each. Separate POs can use the same
  amount for each client or split a total evenly.

## Reminders

Options are on **PO Settings**. The buttons are on **PO Tracking → Admin…**.

- **Preview** shows every email without sending.
- **Email me a test copy** sends one email to you with every reminder in it.
- **Start weekly schedule** asks to confirm, then emails purchasers their own open POs each week, from the account that
  deployed the form. The manager gets POs open longer than the overdue limit, and POs whose purchaser is not an active
  person on **QB Employees**.
- **Stop weekly schedule** turns it off. Setting **Reminders on** to `No` also stops the emails.
