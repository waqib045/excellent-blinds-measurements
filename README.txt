Excellent Blinds GitHub update

Upload/replace these four files in the ROOT of the existing GitHub repository:
- index.html
- logo.png
- manifest.webmanifest
- service-worker.js

Only index.html contains a code change: it now requests the appointment status using the action name handled by the existing Code.gs (appointmentStatus). The other three files are copied unchanged from the supplied GitHub ZIP.

Do not upload Code.gs in this GitHub ZIP. Do not change Google Apps Script yet. Do not delete any existing files or clear browser data.
