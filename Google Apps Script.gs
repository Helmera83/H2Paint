var NOTIFICATION_EMAIL = "h2paint.durant@gmail.com";
var SHEET_NAME = "Quote Requests";
var HEADERS = ["Submitted", "Name", "Phone", "Email", "Town", "Project", "Details"];
var SERVICES = [
  "Interior painting",
  "Exterior painting",
  "Small commercial painting",
  "Repair & prep work",
  "Not sure yet"
];
var TOWNS = [
  "Durant, OK",
  "Sherman, TX",
  "Denison, TX",
  "Elsewhere in Texoma"
];

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("Missing request data");
    }

    var data = JSON.parse(e.postData.contents);
    var submission = {
      name: requiredText(data.name, "Name", 120),
      phone: requiredText(data.phone, "Phone", 40),
      email: requiredText(data.email, "Email", 254),
      town: allowedValue(data.town, TOWNS, "Town"),
      service: allowedValue(data.service, SERVICES, "Project"),
      details: optionalText(data.details, 3000)
    };
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(submission.email)) {
      throw new Error("Invalid email");
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
      if (!spreadsheet) throw new Error("Script must be bound to a spreadsheet");
      var sheet = spreadsheet.getSheetByName(SHEET_NAME) || spreadsheet.insertSheet(SHEET_NAME);
      if (sheet.getLastRow() === 0) {
        sheet.appendRow(HEADERS);
        sheet.setFrozenRows(1);
      }
      sheet.appendRow([
        new Date(),
        safeCell(submission.name),
        safeCell(submission.phone),
        safeCell(submission.email),
        safeCell(submission.town),
        safeCell(submission.service),
        safeCell(submission.details)
      ]);
    } finally {
      lock.releaseLock();
    }

    var subject = "New painting quote request — " + submission.service + " in " + submission.town;
    var body = [
      "A new quote request was submitted through the H² Paint Services website.",
      "",
      "Name: " + submission.name,
      "Phone: " + submission.phone,
      "Email: " + submission.email,
      "Town: " + submission.town,
      "Project: " + submission.service,
      "",
      "Details: " + (submission.details || "(none provided)")
    ].join("\n");
    MailApp.sendEmail(NOTIFICATION_EMAIL, subject, body);

    return response({ ok: true });
  } catch (error) {
    return response({ ok: false, error: "Unable to process quote request" });
  }
}

function requiredText(value, label, maxLength) {
  var text = String(value || "").trim();
  if (!text || text.length > maxLength) throw new Error("Invalid " + label);
  return text;
}

function optionalText(value, maxLength) {
  var text = String(value || "").trim();
  if (text.length > maxLength) throw new Error("Details are too long");
  return text;
}

function allowedValue(value, values, label) {
  var text = String(value || "");
  if (values.indexOf(text) === -1) throw new Error("Invalid " + label);
  return text;
}

function safeCell(value) {
  var text = String(value);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function response(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
