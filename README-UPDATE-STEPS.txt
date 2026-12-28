EXCELLENT BLINDS APP UPDATE

CONTENTS
- index.html: upload this file to the ROOT of the GitHub Pages repository, replacing the existing index.html.
- AppsScript/Code.gs: copy this complete file into the existing Google Apps Script project's Code.gs editor.

IMPORTANT SAFETY NOTES
- This update adds persistent Measurement completion status to the existing Appointments sheet using two new columns: Completed and Completed At. Existing columns and rows are retained.
- It does not run setupReminderSystem() or setupAutomaticBackup(). Do NOT run either setup function as part of this update.
- Existing daily 9am sendTomorrowReminders trigger is not changed by the code update.
- Existing email confirmation behavior is retained. If a measurement booking has no email, it saves without sending an email or SMS.
- Phone values for new/updated measurement appointments are written as text to preserve the leading zero.
- SMS buttons open the phone's messaging app with a prepared message. The user still presses Send on the phone.

DEPLOYMENT ORDER
1. Make a backup copy of the current GitHub repository and the current Apps Script Code.gs before changing anything.
2. In the GitHub repository, replace the root index.html with this package's index.html and commit the change.
3. In the existing Google Apps Script project, replace the Code.gs contents with AppsScript/Code.gs and save.
4. Deploy > Manage deployments > Edit the existing Web app deployment > select New version > Deploy. Do not create a new project and do not run setup functions.
5. Test with one deliberate test Measurement appointment: book it, confirm the email (if an email was entered), mark it Complete, refresh, and confirm it remains in Completed Measurements and no longer appears in Pending. Then test Edit and Create quotation / invoice.
6. Test a UK phone number beginning 07: tap Call and confirm the dialler shows the full number. Test each Message option and confirm the correct prefilled SMS opens. Press Send only if it is a deliberate test to a number you control.

If any step behaves differently, stop and do not delete or reset customer records. Restore the backup copies first.
