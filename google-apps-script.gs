

function doPost(e) {
  try {
    const sheetName = 'Leads';
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.appendRow(['Date', 'Nom', 'Téléphone', 'Type de commerce', 'Ville', 'Page (angle)']);
      sheet.getRange(1, 1, 1, 6).setFontWeight('bold');
    }

    const params = e.parameter || {};
    const name = params.name || params.nom || params.fullName || '';
    const phone = params.phone || params.telephone || params.tel || '';
    const biz = params.biz || params.business || '';
    const city = params.city || params.ville || '';
    const page = params.page || '';

    sheet.appendRow([
      new Date(),
      name,
      phone,
      biz,
      city,
      page
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ result: 'success' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ result: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Optionnel : permet de tester rapidement que le script répond bien
// en ouvrant l'URL du Web App directement dans un navigateur.
function doGet(e) {
  return ContentService.createTextOutput('SmartPOS lead receiver: OK ✅');
}
