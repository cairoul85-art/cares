CARE.M HT VERSION - FINAL INTERFACE

WHAT CHANGED:
- Apps Script URL is hidden from HT interface.
- Backend URL is locked inside app.js.
- HT enters HT Code to load HT-level RC Summary.
- Customer search shows Payment Status only, not Actual RC.
- Actual RC and Forecast RC appear only at HT Summary level.
- Customers with Raw Balance = 0 / Fully Paid do not show follow-up form.
- Follow-up form appears only for customers with outstanding balance.

DEPLOY STEPS:
1. Replace Netlify files with this folder content.
2. Make sure Google Sheet tabs exist:
   - RAW_RC_CURRENT_MONTH
   - FOLLOW_UP_HISTORY
3. Replace Apps Script Code.gs with apps_script/Code.gs if you have not applied v2 patch yet.
4. Deploy Apps Script as new version.
5. Deploy this HT version folder to Netlify.

FOLLOW_UP_HISTORY HEADER:
Copy the header from FOLLOW_UP_HISTORY_HEADERS.txt into row 1 if needed.
