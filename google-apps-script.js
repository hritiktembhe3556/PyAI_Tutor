// oxlint-disable-next-line no-unused-vars
function doPost(request) {
  try {
    const data = JSON.parse(request.postData.contents);
    const sheetName = data.sheetName || 'LearnerProgress';
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = spreadsheet.getSheetByName(sheetName);

    if (!sheet) {
      sheet = spreadsheet.insertSheet(sheetName);
      sheet.appendRow([
        'Updated At',
        'Name',
        'Level',
        'Topic',
        'Attempted',
        'Correct',
        'Accuracy',
        'Completed Lessons',
      ]);
    }

    sheet.appendRow([
      data.updatedAt,
      data.profile.name,
      data.profile.level,
      data.profile.topic,
      data.stats.attempted,
      data.stats.correct,
      data.accuracy,
      data.completed.join(', '),
    ]);

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: error.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
