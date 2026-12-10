const SHEET_NAME = 'Submissions';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const payload = JSON.parse(e.postData.contents);
    const submittedAt = new Date().toISOString();
    const submissionId = Utilities.getUuid().slice(0, 8);

    const rows = payload.entries.map(item => [
      submissionId,
      submittedAt,
      payload.name,
      payload.email,
      payload.category,
      payload.activityName,
      item.date || '',
      item.primaryDetail || '',
      item.subOption || '',
      item.electionType || '',
      item.votingMethod || '',
      item.numericDetail !== undefined && item.numericDetail !== '' ? Number(item.numericDetail) : '',
      item.bonusCount !== undefined && item.bonusCount !== '' ? item.bonusCount : '',
      Number(item.points)
    ]);

    if (rows.length > 0) {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'success', rowsAdded: rows.length }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}