EXCELLENT BLINDS APP - SMALL DISPLAY UPDATE

Files in this folder:
- index.html: changes the browser/app title to Excellent Blinds and adds Deposit and Balance highlights to Pending Fittings and Completed Jobs cards.
- manifest.webmanifest: changes the installed app name to Excellent Blinds.

SAFE DEPLOYMENT
1. Keep a backup copy of your current GitHub files first.
2. In the GitHub repository, replace only index.html and manifest.webmanifest with these two files.
3. Do not change Code.gs, Google Sheets, service-worker.js, or any other files.
4. Commit the two file changes.
5. Open the app and press Ctrl+F5. If the installed app icon/name still shows the old label, remove the old home-screen shortcut and add it again after the browser refreshes the manifest.

No customer records or localStorage keys are changed by this update. The quotation-to-invoice workflow and PDF generation code are left untouched.
