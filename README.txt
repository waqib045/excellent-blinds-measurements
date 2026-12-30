EXCELLENT BLINDS APP - PDF LAYOUT UPDATE

This update changes only the generated quotation/invoice PDF layout.

What changed:
- A4 portrait layout instead of landscape.
- Wider specification/notes column so descriptions wrap naturally across the page rather than becoming a narrow vertical strip.
- Clear customer details, document details, itemised blind information, deposit, balance and warranty sections.
- Longer jobs can continue onto additional pages; ordinary jobs are designed to fit on one page where the content allows.

What was not changed:
- Customer records, local storage, backup, reminders, appointments, fitting workflow, quotation-to-invoice workflow, email/WhatsApp sending logic and Apps Script are not intentionally changed.
- No Apps Script / Code.gs update is required for this PDF-only change.

SAFE UPDATE STEPS:
1. Download a backup copy of your current GitHub index.html before replacing anything.
2. In the existing GitHub repository, replace ONLY the existing index.html with the index.html in this package.
3. Do not replace Code.gs, service-worker.js, manifest files, logo files or any other project files.
4. Commit the index.html change.
5. Open the app and hard-refresh it (Ctrl + F5). If the old PDF still appears, close the app tab completely and reopen it.
6. Test with a sample/customer record before sending a real invoice.

Important: The app's existing saved records remain in the browser and this PDF layout change does not intentionally alter them. Keep your usual backup before deployment.
