# Credit Log

Credit Log is an original, local-first ledger for keeping track of money given to and received from customers, suppliers, and other contacts.

## Run

Serve this folder over localhost or HTTPS to enable installation and offline support. For local testing, run `python3 -m http.server 8000` from this folder, then open `http://localhost:8000`. In a supported browser, use its Install app or Add to Home Screen option. After the first online load, the app shell is cached for offline use.

No account or build step is required. Records are stored in that browser's local storage on the current device. Clearing browser data removes the local copy, so export a workbook regularly for backup.

Browser storage is origin-specific. To move records from a copy opened as a local file, export its workbook and import it after opening the app over localhost or HTTPS.

## Use

- Add a person, then record money you gave or received.
- A positive balance means the person owes you; a negative balance means you owe them.
- Click a person to open their details, add in/out entries, and review their current balance. Use **Back to people** to return to the dashboard. Dashboard totals show all people; incorrect entries can be removed from the person's details.
- Use **Import / Export** in the header to import Excel or CSV, export an Excel workbook as `credit-log.xlsx`, export entries as CSV, or choose an Excel workbook for automatic updates. In supported Chromium browsers on localhost or HTTPS, the selected workbook updates whenever you add, edit, or delete records; selecting it replaces its contents with your Credit Log data.
- Edit or remove an entry from the person's details page. Browser data continues to save locally even when Excel auto-save is not enabled.
- Excel imports accept workbooks saved or edited in Excel. Records are merged; matching record IDs are not imported twice.

The workbook columns are:

- `Parties`: Party ID, Name, Phone, Type, Notes
- `Entries`: Entry ID, Party ID, Party Name, Date, Direction, Amount (INR), Note

For CSV import, keep a header row and include `Party Name` (or `Party ID`), `Date`, `Direction`, and `Amount`. `Direction` is `given` or `received`. Excel workbook import supports standard `.xlsx` files; legacy `.xls` files are not supported.

All records stay in the browser. The app does not upload ledger data to a service.
