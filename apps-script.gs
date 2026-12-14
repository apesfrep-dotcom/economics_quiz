// Economics Quiz -> Google Sheet receiver
// Paste into Extensions > Apps Script on the Sheet that should hold scores,
// then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).

const QUESTION_COUNT = 23;

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);               // a whole class submitting at once won't collide
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(data.quiz) || ss.insertSheet(data.quiz);

    if (sheet.getLastRow() === 0) {
      const header = ["Timestamp", "Name", "Score", "Total", "Percent"];
      for (let n = 1; n <= QUESTION_COUNT; n++) header.push("Q" + n);
      sheet.appendRow(header);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, header.length).setFontWeight("bold");
    }

    const pct = data.total ? data.score / data.total : 0;
    sheet.appendRow([new Date(), data.name, data.score, data.total, pct].concat(data.answers));
    sheet.getRange(sheet.getLastRow(), 5).setNumberFormat("0%");
    return ContentService.createTextOutput("ok");
  } finally {
    lock.releaseLock();
  }
}
