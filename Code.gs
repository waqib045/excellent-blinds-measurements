const CONFIG = {
  TIME_ZONE: "Europe/London",
  SECRET: "EB_REMINDER_CHANGE_THIS_SECRET",
  SHEET_NAME: "Fitting Reminders"
};

// Set up the existing spreadsheet and daily trigger.
function setupReminderSystem() {
  const props = PropertiesService.getScriptProperties();
  let spreadsheetId = props.getProperty("SPREADSHEET_ID");

  if (!spreadsheetId) {
    const ss = SpreadsheetApp.create("Excellent Blinds Customer Reminders");
    spreadsheetId = ss.getId();
    props.setProperty("SPREADSHEET_ID", spreadsheetId);
  }

  const ss = SpreadsheetApp.openById(spreadsheetId);
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      "Customer ID",
      "Customer Name",
      "Email",
      "Fitting Date",
      "Fitting Time",
      "Reminder Sent",
      "Same-day Email Sent"
    ]);
  } else {
    let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn())
      .getDisplayValues()[0];

    if (!headers.includes("Fitting Time")) {
      const reminderIndex = headers.indexOf("Reminder Sent");
      if (reminderIndex >= 0) {
        sheet.insertColumnBefore(reminderIndex + 1);
        sheet.getRange(1, reminderIndex + 1).setValue("Fitting Time");
      } else {
        sheet.getRange(1, sheet.getLastColumn() + 1).setValue("Fitting Time");
      }
    }

    headers = sheet.getRange(1, 1, 1, sheet.getLastColumn())
      .getDisplayValues()[0];

    if (!headers.includes("Reminder Sent")) {
      sheet.getRange(1, sheet.getLastColumn() + 1).setValue("Reminder Sent");
    }

    headers = sheet.getRange(1, 1, 1, sheet.getLastColumn())
      .getDisplayValues()[0];

    if (!headers.includes("Same-day Email Sent")) {
      sheet.getRange(1, sheet.getLastColumn() + 1)
        .setValue("Same-day Email Sent");
    }
  }

  // Separate appointment bookings tab. Existing fitting reminder data is left untouched.
  let appointmentSheet = ss.getSheetByName("Appointments");
  if (!appointmentSheet) appointmentSheet = ss.insertSheet("Appointments");
  if (appointmentSheet.getLastRow() === 0) {
    appointmentSheet.appendRow([
      "Appointment ID", "Customer Name", "Email", "Phone", "Postcode",
      "Address", "Appointment Type", "Appointment Date", "Appointment Time",
      "Reminder Sent", "Updated At"
    ]);
  }

  // Keep the existing daily 9am reminder trigger.
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === "sendTomorrowReminders")
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger("sendTomorrowReminders")
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .create();

  Logger.log("Reminder system setup complete.");
  Logger.log("Spreadsheet: " + spreadsheetId);
}

// Run this function manually once from the Apps Script editor and approve Gmail access.
// Do not run setupReminderSystem() for email authorisation.
function authorizeEmailService() {
  const remaining = GmailApp.getRemainingDailyQuota();
  Logger.log("Gmail email service authorised. Remaining daily recipients: " + remaining);
  return remaining;
}

// Receive customer information and document-email requests from the app.
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return output({ success: false, message: "Missing request data" });
    }

    const data = JSON.parse(e.postData.contents);

    if (data.token !== CONFIG.SECRET) {
      return output({ success: false, message: "Unauthorised" });
    }

    // Store the latest complete browser-app snapshot for the daily Drive backup.
    if (data.action === "saveBackupSnapshot") {
      return saveBackupSnapshot_(data.snapshot, !!data.manual);
    }

    if (data.action === "appointmentUpsert") {
      return handleAppointmentUpsert_(data);
    }

    // Update an existing customer's fitting date/time without sending a quotation or invoice.
    if (data.action === "updateFittingAppointment") {
      return handleFittingAppointmentUpdate_(data);
    }

    if (data.action === "confirmOrder") {
      return handleConfirmedOrder_(data);
    }

    // Existing Save & Send Quotation / Invoice action.
    if (data.action === "sendDocumentEmail") {
      return handleDocumentEmail_(data);
    }

    if (data.action !== "upsert" || !data.customer) {
      return output({ success: false, message: "Invalid request" });
    }

    const c = data.customer;

    if (!c.id || !c.name || !c.fittingDate) {
      return output({ success: false, message: "Missing customer details" });
    }

    const spreadsheetId =
      PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");

    if (!spreadsheetId) {
      return output({ success: false, message: "Reminder system is not set up" });
    }

    const sheet = SpreadsheetApp.openById(spreadsheetId)
      .getSheetByName(CONFIG.SHEET_NAME);

    if (!sheet) {
      return output({ success: false, message: "Reminder sheet not found" });
    }

    let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn())
      .getDisplayValues()[0];

    const requiredHeaders = [
      "Customer ID", "Customer Name", "Email", "Fitting Date",
      "Fitting Time", "Reminder Sent", "Same-day Email Sent"
    ];

    requiredHeaders.forEach(header => {
      if (!headers.includes(header)) {
        sheet.getRange(1, sheet.getLastColumn() + 1).setValue(header);
        headers.push(header);
      }
    });

    const col = name => headers.indexOf(name) + 1;
    const rows = sheet.getDataRange().getValues();
    let rowNumber = 0;

    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][col("Customer ID") - 1]) === String(c.id)) {
        rowNumber = i + 1;
        break;
      }
    }

    if (!rowNumber) rowNumber = sheet.getLastRow() + 1;

    const oldSent = sheet.getRange(rowNumber, col("Reminder Sent")).getValue();
    const oldSameDaySent = sheet.getRange(rowNumber, col("Same-day Email Sent")).getValue();

    sheet.getRange(rowNumber, col("Customer ID")).setValue(c.id);
    sheet.getRange(rowNumber, col("Customer Name")).setValue(c.name);
    sheet.getRange(rowNumber, col("Email")).setValue(c.email || "");
    sheet.getRange(rowNumber, col("Fitting Date")).setValue(c.fittingDate);
    sheet.getRange(rowNumber, col("Fitting Time")).setValue(c.fittingTime || "");
    sheet.getRange(rowNumber, col("Reminder Sent")).setValue(oldSent);
    sheet.getRange(rowNumber, col("Same-day Email Sent")).setValue(oldSameDaySent);

    let sameDayEmailSent = false;
    const shouldSend = data.sendSameDayInvoiceEmail === true &&
      String(c.docType || "").toLowerCase() === "invoice";

    if (shouldSend) {
      const today = Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, "yyyy-MM-dd");
      const fittingDateText = String(c.fittingDate).slice(0, 10);
      const email = String(c.email || "").trim();

      if (fittingDateText === today && email && !oldSameDaySent) {
        const timeText = String(c.fittingTime || "To be confirmed");
        const address = String(c.address || "").trim();
        const total = c.total !== undefined && c.total !== ""
          ? "£" + Number(c.total).toFixed(2)
          : "To be confirmed";
        const invoiceNumber = String(c.docNumber || "").trim();

        const body =
          "Dear " + c.name + ",\n\n" +
          "This is to confirm that your blinds fitting appointment with " +
          "Excellent Blinds Ltd is scheduled for today.\n\n" +
          "Fitting time: " + timeText + "\n" +
          (address ? "Address: " + address + "\n" : "") +
          (invoiceNumber ? "Invoice number: " + invoiceNumber + "\n" : "") +
          "Total: " + total + "\n\n" +
          "Our colleague will contact you before arrival. Please keep your phone available.\n\n" +
          "If you have any questions, please contact us:\n" +
          "Business phone: 0800 368 0277\n" +
          "WhatsApp: 07453 882 877\n\n" +
          "Thank you,\nExcellent Blinds Ltd\nwww.excellentblinds.uk";

        GmailApp.sendEmail(
          email,
          "Confirmation: Your blinds fitting is scheduled for today",
          body,
          {
            name: "Excellent Blinds Ltd",
            from: "excellentblinds1@gmail.com"
          }
        );

        sheet.getRange(rowNumber, col("Same-day Email Sent")).setValue(
          Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, "yyyy-MM-dd HH:mm")
        );
        sameDayEmailSent = true;
      }
    }

    return output({ success: true, sameDayEmailSent: sameDayEmailSent });

  } catch (err) {
    return output({ success: false, message: err.message });
  }
}

// Update an existing fitting appointment and email the customer about the change.
function handleFittingAppointmentUpdate_(data) {
  const c = data.customer || {};

  if (!c.id || !c.newFittingDate || !String(c.newFittingTime || "").trim()) {
    return output({
      success: false,
      message: "Customer ID, new fitting date and new fitting time are required."
    });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const spreadsheetId =
      PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");

    if (!spreadsheetId) {
      return output({ success: false, message: "Reminder system is not set up." });
    }

    const sheet = SpreadsheetApp.openById(spreadsheetId)
      .getSheetByName(CONFIG.SHEET_NAME);

    if (!sheet) {
      return output({ success: false, message: "Fitting Reminders sheet not found." });
    }

    let headers = sheet.getLastColumn() > 0
      ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]
      : [];

    if (!headers.length) {
      headers = [
        "Customer ID", "Customer Name", "Email", "Fitting Date",
        "Fitting Time", "Reminder Sent", "Same-day Email Sent"
      ];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }

    const required = [
      "Customer ID",
      "Customer Name",
      "Email",
      "Fitting Date",
      "Fitting Time",
      "Reminder Sent",
      "Same-day Email Sent",
      "Previous Fitting Date",
      "Previous Fitting Time",
      "Fitting Change History",
      "Last Fitting Update Email Sent"
    ];

    required.forEach(h => {
      if (headers.indexOf(h) === -1) {
        const next = sheet.getLastColumn() + 1;
        sheet.getRange(1, next).setValue(h);
        headers.push(h);
      }
    });

    const col = h => headers.indexOf(h) + 1;
    const lastRow = sheet.getLastRow();

    const rows = lastRow > 1
      ? sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues()
      : [];

    let rowNumber = 0;

    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][col("Customer ID") - 1]) === String(c.id)) {
        rowNumber = i + 2;
        break;
      }
    }

    // Fallback for older records that may not have a matching ID in the sheet.
    if (!rowNumber && c.email) {
      const targetEmail = String(c.email).trim().toLowerCase();

      for (let i = 0; i < rows.length; i++) {
        const rowEmail = String(rows[i][col("Email") - 1] || "")
          .trim()
          .toLowerCase();

        if (rowEmail && rowEmail === targetEmail) {
          rowNumber = i + 2;
          break;
        }
      }
    }

    if (!rowNumber) {
      return output({
        success: false,
        message: "Customer record was not found in the Fitting Reminders sheet. Save the customer record first."
      });
    }

    const oldDateValue = sheet.getRange(rowNumber, col("Fitting Date")).getValue();
    const oldTimeValue = sheet.getRange(rowNumber, col("Fitting Time")).getDisplayValue();

    const oldDate = fittingDateKey_(oldDateValue || c.originalFittingDate || "");
    const newDate = fittingDateKey_(c.newFittingDate);

    const oldTime = String(oldTimeValue || c.originalFittingTime || "").trim();
    const newTime = String(c.newFittingTime).trim();

    const dateChanged = oldDate !== newDate;
    const timeChanged = oldTime !== newTime;

    const email = String(
      c.email || sheet.getRange(rowNumber, col("Email")).getValue() || ""
    ).trim();

    const customerName = String(
      c.name || sheet.getRange(rowNumber, col("Customer Name")).getValue() || "Customer"
    ).trim();

    // Save the previous values and append a simple audit trail before updating.
    sheet.getRange(rowNumber, col("Previous Fitting Date")).setValue(oldDate);
    sheet.getRange(rowNumber, col("Previous Fitting Time")).setValue(oldTime);

    const historyCell = sheet.getRange(rowNumber, col("Fitting Change History"));
    const stamp = Utilities.formatDate(
      new Date(),
      CONFIG.TIME_ZONE,
      "yyyy-MM-dd HH:mm"
    );

    const historyLine =
      stamp + " | " +
      (oldDate || "Not set") + " " +
      (oldTime || "Not set") + " -> " +
      newDate + " " + newTime;

    const oldHistory = String(historyCell.getValue() || "");

    historyCell.setValue(
      oldHistory ? oldHistory + "\n" + historyLine : historyLine
    );

    sheet.getRange(rowNumber, col("Customer ID")).setValue(c.id);
    sheet.getRange(rowNumber, col("Customer Name")).setValue(customerName);

    if (email) {
      sheet.getRange(rowNumber, col("Email")).setValue(email);
    }

    sheet.getRange(rowNumber, col("Fitting Date")).setValue(newDate);
    sheet.getRange(rowNumber, col("Fitting Time")).setValue(newTime);

    // A changed date must be eligible for the existing 9am next-day reminder.
    if (dateChanged) {
      sheet.getRange(rowNumber, col("Reminder Sent")).clearContent();
    }

    let emailSent = false;

    if (email && (dateChanged || timeChanged)) {
      const oldDateLabel = oldDate ||
        String(c.originalFittingDate || "Previous date not recorded");

      const newDateLabel = newDate;

      let subject;
      let body;

      if (dateChanged && oldDate && newDate < oldDate) {
        subject = "Good news: Your blinds fitting has been brought forward";

        body =
          "Dear " + customerName + ",\n\n" +
          "Good news! We have been able to bring your blinds fitting appointment forward.\n\n" +
          "Previous appointment: " + oldDateLabel + " at " +
          (oldTime || "the previously agreed time") + "\n" +
          "New appointment: " + newDateLabel + " at " + newTime + "\n\n" +
          "We look forward to seeing you. If you have any questions, please contact us.\n\n" +
          "Kind regards,\nExcellent Blinds Ltd\n" +
          "Info@excellentblinds.uk\n" +
          "0800 368 0277 / 07453 882 877\n" +
          "www.excellentblinds.uk";

      } else if (dateChanged) {
        subject = "Update to your blinds fitting appointment";

        body =
          "Dear " + customerName + ",\n\n" +
          "We are sorry, but we need to move your blinds fitting appointment to a later date. We apologise for any inconvenience this may cause.\n\n" +
          "Previous appointment: " + oldDateLabel + " at " +
          (oldTime || "the previously agreed time") + "\n" +
          "New appointment: " + newDateLabel + " at " + newTime + "\n\n" +
          "Thank you for your understanding. If the new appointment causes any difficulty, please contact us.\n\n" +
          "Kind regards,\nExcellent Blinds Ltd\n" +
          "Info@excellentblinds.uk\n" +
          "0800 368 0277 / 07453 882 877\n" +
          "www.excellentblinds.uk";

      } else {
        subject = "Change to your blinds fitting time";

        body =
          "Dear " + customerName + ",\n\n" +
          "This is to let you know that the time of your blinds fitting appointment has changed.\n\n" +
          "Appointment date: " + newDateLabel + "\n" +
          "Previous time: " + (oldTime || "Not recorded") + "\n" +
          "New time: " + newTime + "\n\n" +
          "Thank you for your understanding.\n\n" +
          "Kind regards,\nExcellent Blinds Ltd\n" +
          "Info@excellentblinds.uk\n" +
          "0800 368 0277 / 07453 882 877\n" +
          "www.excellentblinds.uk";
      }

      GmailApp.sendEmail(
        email,
        subject,
        body,
        { name: "Excellent Blinds Ltd" }
      );

      sheet.getRange(rowNumber, col("Last Fitting Update Email Sent")).setValue(
        Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, "yyyy-MM-dd HH:mm")
      );

      emailSent = true;
    }

    return output({
      success: true,
      updated: true,
      emailSent: emailSent,
      dateChanged: dateChanged,
      timeChanged: timeChanged
    });

  } catch (err) {
    return output({ success: false, message: err.message });
  } finally {
    lock.releaseLock();
  }
}

// Convert a sheet date or app date string to yyyy-MM-dd for safe comparison.
function fittingDateKey_(value) {
  if (!value) return "";

  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, CONFIG.TIME_ZONE, "yyyy-MM-dd");
  }

  const text = String(value).trim();

  const iso = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);

  if (iso) {
    return iso[1] + "-" +
      ("0" + iso[2]).slice(-2) + "-" +
      ("0" + iso[3]).slice(-2);
  }

  const uk = text.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);

  if (uk) {
    return uk[3] + "-" +
      ("0" + uk[2]).slice(-2) + "-" +
      ("0" + uk[1]).slice(-2);
  }

  return text.slice(0, 10);
}

// Save a separate phone-booked measurement/fitting appointment and reset its reminder if date changes.
function handleAppointmentUpsert_(data) {
  const a = data.appointment || {};

  if (!a.id || !String(a.name || "").trim() || !a.date || !String(a.time || "").trim()) {
    return output({
      success: false,
      message: "Customer name, date and custom time are required."
    });
  }

  const ssId = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");

  if (!ssId) {
    return output({ success: false, message: "Reminder system is not set up." });
  }

  const ss = SpreadsheetApp.openById(ssId);
  let sheet = ss.getSheetByName("Appointments");

  if (!sheet) {
    sheet = ss.insertSheet("Appointments");
    sheet.appendRow([
      "Appointment ID", "Customer Name", "Email", "Phone", "Postcode",
      "Address", "Appointment Type", "Appointment Date", "Appointment Time",
      "Reminder Sent", "Updated At"
    ]);
  }

  let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn())
    .getDisplayValues()[0];

  // Add a separate confirmation tracking column without changing existing columns.
  if (!headers.includes("Confirmation Email Sent")) {
    const newCol = sheet.getLastColumn() + 1;
    sheet.getRange(1, newCol).setValue("Confirmation Email Sent");
    headers.push("Confirmation Email Sent");
  }
  if (!headers.includes("Confirmation Email Error")) {
    const newCol = sheet.getLastColumn() + 1;
    sheet.getRange(1, newCol).setValue("Confirmation Email Error");
    headers.push("Confirmation Email Error");
  }

  const col = name => headers.indexOf(name) + 1;
  const rows = sheet.getDataRange().getValues();

  let rowNumber = 0;

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][col("Appointment ID") - 1]) === String(a.id)) {
      rowNumber = i + 1;
      break;
    }
  }

  if (!rowNumber) {
    rowNumber = sheet.getLastRow() + 1;
  }

  const oldDate = rowNumber <= rows.length
    ? String(rows[rowNumber - 1][col("Appointment Date") - 1] || "").slice(0, 10)
    : "";

  const oldReminder = rowNumber <= rows.length
    ? rows[rowNumber - 1][col("Reminder Sent") - 1]
    : "";

  const reminderSent = oldDate === String(a.date).slice(0, 10)
    ? oldReminder
    : "";

  const values = [
    a.id,
    a.name,
    a.email || "",
    a.phone || "",
    a.postcode || "",
    a.address || "",
    a.type || "Measurement & Quotation",
    String(a.date).slice(0, 10),
    a.time,
    reminderSent,
    new Date()
  ];

  sheet.getRange(rowNumber, 1, 1, values.length).setValues([values]);

  // Send the immediate confirmation once for this appointment record.
  // Existing bookings with a sent timestamp are not emailed again on edit/save.
  let emailSent = false;
  let emailError = "";
  const customerEmail = String(a.email || "").trim();
  const confirmationCell = sheet.getRange(rowNumber, col("Confirmation Email Sent"));
  const alreadySent = confirmationCell.getValue();

  if (customerEmail && !alreadySent) {
    try {
      const customerName = String(a.name || "Customer").trim();
      const appointmentDate = String(a.date).slice(0, 10);
      const appointmentTime = String(a.time || "To be confirmed").trim();
      const address = String(a.address || "").trim();
      const postcode = String(a.postcode || "").trim();

      const body =
        "Dear " + customerName + ",\n\n" +
        "Thank you for choosing Excellent Blinds Ltd.\n\n" +
        "We are pleased to confirm that your free home measurement appointment has been successfully booked.\n\n" +
        "Appointment Details\n\n" +
        "Date: " + appointmentDate + "\n" +
        "Time: " + appointmentTime + "\n" +
        "Blind type: " + String(a.type || "Not decided yet") + "\n" +
        (address ? "Property Address: " + address + "\n" : "") +
        (postcode ? "Postcode: " + postcode + "\n" : "") +
        "\nOur representative will visit your property to measure your windows and discuss the available blinds, styles and fabric options.\n\n" +
        "Following the measurements and your selection, we will provide you with a quotation.\n\n" +
        "If you need to change or cancel your appointment, please contact us.\n\n" +
        "Thank you for choosing Excellent Blinds Ltd.\n\n" +
        "Kind regards,\nExcellent Blinds Ltd\n" +
        "Info@excellentblinds.uk\n" +
        "0800 368 0277 / 07453 882 877\n" +
        "www.excellentblinds.uk";

      GmailApp.sendEmail(
        customerEmail,
        "Your Measurement Appointment Is Confirmed - Excellent Blinds Ltd",
        body,
        { name: "Excellent Blinds Ltd" }
      );

      confirmationCell.setValue(
        Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, "yyyy-MM-dd HH:mm")
      );
      sheet.getRange(rowNumber, col("Confirmation Email Error")).clearContent();
      emailSent = true;
    } catch (mailErr) {
      emailError = mailErr.message || String(mailErr);
      sheet.getRange(rowNumber, col("Confirmation Email Error")).setValue(emailError);
    }
  }

  return output({
    success: true,
    appointmentId: a.id,
    emailSent: emailSent,
    emailError: emailError
  });
}

// Send a customer-copy quotation or invoice PDF from the app.
function handleDocumentEmail_(data) {
  const c = data.customer || {};
  const type = String(data.documentType || "").toLowerCase();

  if (type !== "quotation" && type !== "invoice") {
    return output({ success: false, message: "Invalid document type" });
  }

  if (!c.id || !c.name || !c.email || !data.pdfBase64) {
    return output({
      success: false,
      message: "Missing customer, email or invoice PDF"
    });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const spreadsheetId =
      PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");

    if (!spreadsheetId) {
      return output({ success: false, message: "Reminder system is not set up" });
    }

    const sheet = SpreadsheetApp.openById(spreadsheetId)
      .getSheetByName(CONFIG.SHEET_NAME);

    if (!sheet) {
      return output({ success: false, message: "Reminder sheet not found" });
    }

    let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn())
      .getDisplayValues()[0];

    const sentHeader = type === "invoice"
      ? "Invoice Email Sent"
      : "Quotation Email Sent";

    const requiredHeaders = [
      "Customer ID", "Customer Name", "Email", "Fitting Date",
      "Fitting Time", "Reminder Sent", "Same-day Email Sent", sentHeader
    ];

    requiredHeaders.forEach(header => {
      if (!headers.includes(header)) {
        sheet.getRange(1, sheet.getLastColumn() + 1).setValue(header);
        headers.push(header);
      }
    });

    const col = name => headers.indexOf(name) + 1;
    const rows = sheet.getDataRange().getValues();

    let rowNumber = 0;

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][col("Customer ID") - 1]) === String(c.id)) {
        rowNumber = i + 1;
        break;
      }
    }

    if (!rowNumber) {
      rowNumber = sheet.getLastRow() + 1;
    }

    const alreadySent = sheet.getRange(rowNumber, col(sentHeader)).getValue();

    if (alreadySent) {
      return output({ success: true, alreadySent: true });
    }

    const bytes = Utilities.base64Decode(data.pdfBase64);

    const attachment = Utilities.newBlob(
      bytes,
      "application/pdf",
      data.pdfFileName ||
        (type === "invoice"
          ? "Excellent-Blinds-Invoice.pdf"
          : "Excellent-Blinds-Quotation.pdf")
    );

    const total = c.total !== undefined && c.total !== ""
      ? String(c.total)
      : "0.00";

    const deposit = c.deposit !== undefined && c.deposit !== ""
      ? String(c.deposit)
      : "0.00";

    const balance = c.balance !== undefined && c.balance !== ""
      ? String(c.balance)
      : "0.00";

    const documentName = type === "invoice" ? "invoice" : "quotation";

    const body =
      "Dear " + c.name + ",\n\n" +
      "Please find your " + documentName + " from Excellent Blinds Ltd attached.\n\n" +
      "Total: £" + total + "\n" +
      "Deposit: £" + deposit + "\n" +
      "Balance due: £" + balance + "\n\n" +
      "Thank you for choosing Excellent Blinds Ltd.\n\n" +
      "Kind regards,\nExcellent Blinds Ltd\n" +
      "Info@excellentblinds.uk\n" +
      "0800 368 0277 / 07453 882 877\n" +
      "www.excellentblinds.uk";

    GmailApp.sendEmail(
      String(c.email).trim(),
      (type === "invoice" ? "Invoice" : "Quotation") +
        " from Excellent Blinds Ltd",
      body,
      {
        name: "Excellent Blinds Ltd",
        attachments: [attachment]
      }
    );

    sheet.getRange(rowNumber, col("Customer ID")).setValue(c.id);
    sheet.getRange(rowNumber, col("Customer Name")).setValue(c.name);
    sheet.getRange(rowNumber, col("Email")).setValue(c.email);
    sheet.getRange(rowNumber, col("Fitting Date")).setValue(c.fittingDate || "");
    sheet.getRange(rowNumber, col("Fitting Time")).setValue(c.fittingTime || "");

    sheet.getRange(rowNumber, col(sentHeader)).setValue(
      Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, "yyyy-MM-dd HH:mm")
    );

    return output({ success: true, alreadySent: false });

  } finally {
    lock.releaseLock();
  }
}

// Send the confirmed order email with a customer-copy PDF attachment.
function handleConfirmedOrder_(data) {
  const c = data.customer || {};

  if (!c.id || !c.name || !c.email || !data.pdfBase64) {
    return output({
      success: false,
      message: "Missing customer, email or invoice PDF."
    });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const props = PropertiesService.getScriptProperties();
    const spreadsheetId = props.getProperty("SPREADSHEET_ID");

    if (!spreadsheetId) {
      return output({
        success: false,
        message: "Reminder sheet is not configured."
      });
    }

    const sheet = SpreadsheetApp.openById(spreadsheetId)
      .getSheetByName(CONFIG.SHEET_NAME);

    if (!sheet) {
      return output({ success: false, message: "Reminder sheet not found." });
    }

    let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn())
      .getDisplayValues()[0];

    [
      "Customer ID",
      "Customer Name",
      "Email",
      "Fitting Date",
      "Fitting Time",
      "Reminder Sent",
      "Same-day Email Sent",
      "Confirmed Order Email Sent"
    ].forEach(h => {
      if (!headers.includes(h)) {
        sheet.getRange(1, sheet.getLastColumn() + 1).setValue(h);
        headers.push(h);
      }
    });

    const col = h => headers.indexOf(h) + 1;
    const values = sheet.getDataRange().getValues();

    let row = 0;

    for (let i = 1; i < values.length; i++) {
      if (String(values[i][col("Customer ID") - 1]) === String(c.id)) {
        row = i + 1;
        break;
      }
    }

    if (!row) {
      row = sheet.getLastRow() + 1;
    }

    const already = sheet.getRange(row, col("Confirmed Order Email Sent")).getValue();

    if (already) {
      return output({ success: true, alreadySent: true });
    }

    const bytes = Utilities.base64Decode(data.pdfBase64);

    const attachment = Utilities.newBlob(
      bytes,
      "application/pdf",
      data.pdfFileName || "Excellent-Blinds-Invoice.pdf"
    );

    const body =
      "Dear " + c.name + ",\n\n" +
      "Thank you for your order. We are pleased to confirm that your order has been placed and is now being processed.\n\n" +
      "Please note that once your made-to-measure blinds have been ordered for production, cancellation may not be possible and your deposit may be non-refundable, subject to your statutory rights.\n\n" +
      "Please find your invoice attached.\n\n" +
      "Kind regards,\nExcellent Blinds Ltd\n" +
      "Info@excellentblinds.uk\n0800 368 0277 / 07453 882 877\n" +
      "www.excellentblinds.uk";

    GmailApp.sendEmail(
      String(c.email).trim(),
      "Order Confirmation and Invoice - Excellent Blinds Ltd",
      body,
      {
        name: "Excellent Blinds Ltd",
        attachments: [attachment]
      }
    );

    sheet.getRange(row, col("Customer ID")).setValue(c.id);
    sheet.getRange(row, col("Customer Name")).setValue(c.name);
    sheet.getRange(row, col("Email")).setValue(c.email);
    sheet.getRange(row, col("Fitting Date")).setValue(c.fittingDate || "");
    sheet.getRange(row, col("Fitting Time")).setValue(c.fittingTime || "");

    sheet.getRange(row, col("Confirmed Order Email Sent")).setValue(
      Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, "yyyy-MM-dd HH:mm")
    );

    return output({ success: true, alreadySent: false });

  } finally {
    lock.releaseLock();
  }
}

// Send tomorrow's fitting reminders at the daily trigger time.
function sendTomorrowReminders() {
  const spreadsheetId =
    PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");

  if (!spreadsheetId) {
    throw new Error("Run setupReminderSystem first.");
  }

  const sheet = SpreadsheetApp.openById(spreadsheetId)
    .getSheetByName(CONFIG.SHEET_NAME);

  const rows = sheet.getDataRange().getValues();

  const tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);

  const target = Utilities.formatDate(
    tomorrow,
    CONFIG.TIME_ZONE,
    "yyyy-MM-dd"
  );

  const headers = rows[0].map(String);

  const idCol = headers.indexOf("Customer ID");
  const nameCol = headers.indexOf("Customer Name");
  const emailCol = headers.indexOf("Email");
  const dateCol = headers.indexOf("Fitting Date");
  const timeCol = headers.indexOf("Fitting Time");
  const sentCol = headers.indexOf("Reminder Sent");

  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const customerId = idCol >= 0 ? String(row[idCol] || "").trim() : "";
    // If old duplicate rows exist, only the latest row for this customer can trigger a reminder.
    if (customerId) {
      let hasNewerRow = false;
      for (let j = i + 1; j < rows.length; j++) {
        if (String(rows[j][idCol] || "").trim() === customerId) { hasNewerRow = true; break; }
      }
      if (hasNewerRow) continue;
    }

    const name = row[nameCol] || "Customer";
    const email = String(row[emailCol] || "").trim();
    const fittingDate = row[dateCol];
    const fittingTime = String(row[timeCol] || "").trim();
    const sent = row[sentCol];

    if (!email || !fittingDate || sent) continue;

    const dateText = fittingDateKey_(fittingDate);

    if (dateText !== target) continue;

    const timeText = fittingTime || "To be confirmed";

    const body =
      "Dear " + name + ",\n\n" +
      "This is a friendly reminder that your blinds fitting appointment " +
      "with Excellent Blinds Ltd is scheduled for tomorrow.\n\n" +
      "Your fitting appointment time: " + timeText + "\n\n" +
      "Our colleague will try to call or message you approximately 30 minutes " +
      "before arrival. Please try to keep your phone available so we can " +
      "contact you.\n\n" +
      "Please note that unexpected traffic or road accidents may cause a delay. " +
      "If this happens, our colleague will keep you updated.\n\n" +
      "If you have any questions, please contact us:\n" +
      "Business phone: 0800 368 0277\n" +
      "WhatsApp: 07453 882 877\n\n" +
      "Thank you,\nExcellent Blinds Ltd\nwww.excellentblinds.uk";

    GmailApp.sendEmail(
      email,
      "Reminder: Your blinds fitting is tomorrow",
      body,
      {
        name: "Excellent Blinds Ltd",
        from: "excellentblinds1@gmail.com"
      }
    );

    sheet.getRange(i + 1, sentCol + 1).setValue(
      Utilities.formatDate(
        new Date(),
        CONFIG.TIME_ZONE,
        "yyyy-MM-dd HH:mm"
      )
    );
  }

  // Independent one-day-ahead reminders for phone-booked appointments.
  const appointmentSheet = SpreadsheetApp.openById(spreadsheetId)
    .getSheetByName("Appointments");

  if (appointmentSheet && appointmentSheet.getLastRow() > 1) {
    const appointmentRows = appointmentSheet.getDataRange().getValues();
    const ah = appointmentRows[0].map(String);
    const ac = name => ah.indexOf(name);

    const appointmentIdCol = ac("Appointment ID");
    for (let i = 1; i < appointmentRows.length; i++) {
      const row = appointmentRows[i];
      const appointmentId = appointmentIdCol >= 0 ? String(row[appointmentIdCol] || "").trim() : "";
      if (appointmentId) {
        let hasNewerRow = false;
        for (let j = i + 1; j < appointmentRows.length; j++) {
          if (String(appointmentRows[j][appointmentIdCol] || "").trim() === appointmentId) { hasNewerRow = true; break; }
        }
        if (hasNewerRow) continue;
      }

      const email = String(row[ac("Email")] || "").trim();
      const dateValue = row[ac("Appointment Date")];
      const sent = row[ac("Reminder Sent")];

      if (!email || !dateValue || sent) continue;

      const dateText = fittingDateKey_(dateValue);

      if (dateText !== target) continue;

      const name = String(row[ac("Customer Name")] || "Customer");
      const time = String(row[ac("Appointment Time")] || "To be confirmed");
      const type = String(row[ac("Appointment Type")] || "Appointment");
      const address = String(row[ac("Address")] || "");
      const postcode = String(row[ac("Postcode")] || "");

      const body =
        "Dear " + name + ",\n\n" +
        "This is a friendly reminder from Excellent Blinds Ltd that your " +
        type.toLowerCase() + " appointment is tomorrow.\n\n" +
        "Date: " + dateText + "\nTime: " + time + "\n" +
        (address ? "Address: " + address + "\n" : "") +
        (postcode ? "Postcode: " + postcode + "\n" : "") +
        "\nIf you need to change the appointment, please call 0800 368 0277 or WhatsApp 07453 882 877.\n\n" +
        "Thank you,\nExcellent Blinds Ltd\nwww.excellentblinds.uk";

      GmailApp.sendEmail(
        email,
        "Reminder: Your Excellent Blinds appointment is tomorrow",
        body,
        {
          name: "Excellent Blinds Ltd",
          from: "excellentblinds1@gmail.com"
        }
      );

      appointmentSheet.getRange(i + 1, ac("Reminder Sent") + 1).setValue(
        Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, "yyyy-MM-dd HH:mm")
      );
    }
  }
}

// -----------------------------------------------------------------------------
// Excellent Blinds automatic cloud backup and restore
// Run setupAutomaticBackup() once after deploying this updated script.
// -----------------------------------------------------------------------------
const BACKUP_CONFIG = {
  FOLDER_NAME: "Excellent Blinds App Backups",
  LATEST_FILE_NAME: "excellent-blinds-latest-snapshot.json",
  VERSION_PREFIX: "Excellent-Blinds-Snapshot-"
};

// Do not run setupAutomaticBackup during this repair. Existing reminder triggers and
// Script Properties are intentionally left untouched.
function setupAutomaticBackup() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty("BACKUP_FOLDER_ID");
  let folder = null;
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); } catch (err) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder(BACKUP_CONFIG.FOLDER_NAME);
    props.setProperty("BACKUP_FOLDER_ID", folder.getId());
  }
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === "createDailyDriveBackup")
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("createDailyDriveBackup")
    .timeBased().everyDays(1).atHour(0).nearMinute(15).create();
  Logger.log("Automatic backup is set up. Drive folder: " + folder.getUrl());
  return "Automatic backup is set up. Daily backup runs shortly after midnight.";
}

function backupRecordCount_(snapshot) {
  if (!snapshot || !Array.isArray(snapshot.records) ||
      !Array.isArray(snapshot.measurementAppointments)) return -1;
  return snapshot.records.length + snapshot.measurementAppointments.length;
}

function readBestBackup_() {
  const folder = getBackupFolder_();
  const files = folder.getFiles();
  let best = null;
  while (files.hasNext()) {
    const file = files.next();
    const name = file.getName();
    if (name !== BACKUP_CONFIG.LATEST_FILE_NAME &&
        name.indexOf("Excellent-Blinds-Backup-") !== 0 &&
        name.indexOf(BACKUP_CONFIG.VERSION_PREFIX) !== 0) continue;
    try {
      const snapshot = JSON.parse(file.getBlob().getDataAsString("UTF-8"));
      const count = backupRecordCount_(snapshot);
      if (count < 0) continue;
      const candidate = {file:file, snapshot:snapshot, count:count, updated:file.getLastUpdated().getTime()};
      // Prefer the most complete backup. If counts tie, prefer the newest file.
      if (!best || candidate.count > best.count ||
          (candidate.count === best.count && candidate.updated > best.updated)) best = candidate;
    } catch (err) {
      Logger.log("Skipping unreadable backup file " + name + ": " + err.message);
    }
  }
  return best;
}

function saveBackupSnapshot_(snapshot, manual) {
  try {
    const incomingCount = backupRecordCount_(snapshot);
    if (incomingCount < 0) return output({success:false,message:"Invalid backup snapshot"});
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const previous = readBestBackup_();
      // Empty devices must never overwrite an existing populated backup.
      if (incomingCount === 0 && previous && previous.count > 0) {
        return output({success:false,message:"Empty backup rejected. Existing populated backup was protected."});
      }
      // A smaller device snapshot may be stale or incomplete. Keep the fuller backup.
      if (previous && incomingCount < previous.count) {
        return output({success:false,message:"Smaller backup rejected. Existing fuller backup was protected."});
      }
      const folder = getBackupFolder_();
      const content = JSON.stringify(snapshot);
      // Create the replacement first. Only after successful creation do we update latest.
      const tempName = "Excellent-Blinds-Latest-New-" + new Date().getTime() + ".json";
      const newFile = folder.createFile(tempName, content, MimeType.PLAIN_TEXT);
      const latestFiles = folder.getFilesByName(BACKUP_CONFIG.LATEST_FILE_NAME);
      while (latestFiles.hasNext()) latestFiles.next().setTrashed(true);
      newFile.setName(BACKUP_CONFIG.LATEST_FILE_NAME);
      if (manual) {
        const stamp = Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, "yyyy-MM-dd_HHmmss");
        folder.createFile(BACKUP_CONFIG.VERSION_PREFIX + stamp + ".json", content, MimeType.PLAIN_TEXT);
      }
      PropertiesService.getScriptProperties().setProperty("BACKUP_LAST_SYNC", new Date().toISOString());
    } finally {
      lock.releaseLock();
    }
    return output({success:true,message:"Latest backup snapshot saved",recordCount:snapshot.records.length,measurementCount:snapshot.measurementAppointments.length});
  } catch (err) {
    return output({success:false,message:err.message});
  }
}

function createDailyDriveBackup() {
  const best = readBestBackup_();
  if (!best) {
    Logger.log("No valid app snapshot is available. Daily backup skipped.");
    return;
  }
  if (best.count === 0) {
    Logger.log("Empty snapshot skipped to protect existing customer data.");
    return;
  }
  const stamp = Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, "yyyy-MM-dd_HHmm");
  const dailyName = "Excellent-Blinds-Backup-" + stamp + ".json";
  const folder = getBackupFolder_();
  if (!folder.getFilesByName(dailyName).hasNext()) {
    folder.createFile(dailyName, JSON.stringify(best.snapshot), MimeType.PLAIN_TEXT);
  }
  Logger.log("Created daily backup: " + dailyName + " (" + best.count + " records/appointments)");
}

function getBackupFolder_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty("BACKUP_FOLDER_ID");
  if (folderId) {
    try { return DriveApp.getFolderById(folderId); } catch (err) {}
  }
  const folder = DriveApp.createFolder(BACKUP_CONFIG.FOLDER_NAME);
  props.setProperty("BACKUP_FOLDER_ID", folder.getId());
  return folder;
}

// JSONP read endpoint. It selects the fullest valid snapshot so an empty device
// cannot make a previously populated backup unrecoverable.
function doGet(e) {
  const params = (e && e.parameter) || {};
  const callback = String(params.callback || "");
  if (params.token !== CONFIG.SECRET ||
      !/^[A-Za-z_$][A-Za-z0-9_$]{0,80}$/.test(callback)) {
    return ContentService.createTextOutput("/* unauthorised request */")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  // Read-only status check for a measurement appointment. This does not send email.
  if (params.action === "appointmentStatus") {
    try {
      const appointmentId = String(params.appointmentId || "");
      const spreadsheetId = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
      if (!appointmentId || !spreadsheetId) {
        return ContentService.createTextOutput(callback + "(" + JSON.stringify({success:false,message:"Appointment or spreadsheet ID is missing."}) + ");")
          .setMimeType(ContentService.MimeType.JAVASCRIPT);
      }
      const ss = SpreadsheetApp.openById(spreadsheetId);
      const sheet = ss.getSheetByName("Appointments");
      if (!sheet || sheet.getLastRow() < 2) {
        return ContentService.createTextOutput(callback + "(" + JSON.stringify({success:true,found:false}) + ");")
          .setMimeType(ContentService.MimeType.JAVASCRIPT);
      }
      const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
      const idCol = headers.indexOf("Appointment ID");
      const sentCol = headers.indexOf("Confirmation Email Sent");
      const errorCol = headers.indexOf("Confirmation Email Error");
      if (idCol < 0) throw new Error("Appointment ID column was not found.");
      const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getDisplayValues();
      for (let i = 0; i < rows.length; i++) {
        if (String(rows[i][idCol]) === appointmentId) {
          const result = {success:true,found:true, emailSent: sentCol >= 0 && !!rows[i][sentCol], emailSentAt: sentCol >= 0 ? rows[i][sentCol] : "", emailError: errorCol >= 0 ? rows[i][errorCol] : ""};
          return ContentService.createTextOutput(callback + "(" + JSON.stringify(result) + ");")
            .setMimeType(ContentService.MimeType.JAVASCRIPT);
        }
      }
      return ContentService.createTextOutput(callback + "(" + JSON.stringify({success:true,found:false}) + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    } catch (err) {
      return ContentService.createTextOutput(callback + "(" + JSON.stringify({success:false,message:err.message || String(err)}) + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
  }

  if (params.action !== "getLatestBackup") {
    return ContentService.createTextOutput(callback + "(" + JSON.stringify({success:false,message:"Invalid action"}) + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  try {
    const best = readBestBackup_();
    if (!best) {
      return ContentService.createTextOutput(callback + "(" + JSON.stringify({success:false,message:"No valid backup found"}) + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    const snapshot = best.snapshot;
    const result = {
      success:true,
      snapshot:snapshot,
      recordCount:snapshot.records.length,
      measurementCount:snapshot.measurementAppointments.length,
      sourceFileName:best.file.getName(),
      backupUpdatedAt:best.file.getLastUpdated().toISOString()
    };
    return ContentService.createTextOutput(callback + "(" + JSON.stringify(result) + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  } catch (err) {
    return ContentService.createTextOutput(callback + "(" + JSON.stringify({success:false,message:err.message}) + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
}

// Return JSON response.
function output(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
