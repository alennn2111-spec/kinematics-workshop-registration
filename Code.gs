// ===== GBOT registration backend (Google Apps Script) =====
// Paste this into Extensions > Apps Script of your Google Sheet.

const SHEET_NAME = "Registrations";          // name of the tab in your sheet
const FOLDER_ID  = "PASTE_DRIVE_FOLDER_ID";  // Drive folder where screenshots are saved

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);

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
      data.email, data.member, proofUrl
    ]);

    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: err.message });
  }
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
