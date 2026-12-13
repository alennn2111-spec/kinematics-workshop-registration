const SHEET_NAME = "Registrations";
const FOLDER_ID  = "1OGfY7F5olWJok1kCq6G2kIJcMXfd-5Og";
const EMAIL_COL  = 5; // Email is column E

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000); // stops two people submitting at the same moment

  try {
    const data = JSON.parse(e.postData.contents);
    const email = String(data.email || "").trim().toLowerCase();
    if (!email) return json({ ok: false, error: "Email is required." });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["Timestamp", "Name", "Branch", "Year", "Email", "Member", "Laptop", "Payment Proof"]);
    }

    // Check whether this email is already in the sheet
    const rows = sheet.getLastRow() - 1;
    if (rows > 0) {
      const emails = sheet.getRange(2, EMAIL_COL, rows, 1).getValues()
        .map(r => String(r[0]).trim().toLowerCase());
      if (emails.includes(email)) {
        return json({ ok: false, error: "This email is already registered." });
      }
    }

    // Save the screenshot only after the email check passes
    let proofUrl = "";
    if (data.proof) {
      const folder = DriveApp.getFolderById(FOLDER_ID);
      const blob = Utilities.newBlob(
        Utilities.base64Decode(data.proof.data),
        data.proof.type,
        data.name + "_" + data.proof.name
      );
      proofUrl = folder.createFile(blob).getUrl();
    }

    sheet.appendRow([
      new Date(), data.name, data.department, data.year,
      data.email, data.member, data.laptop, proofUrl
    ]);

    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
