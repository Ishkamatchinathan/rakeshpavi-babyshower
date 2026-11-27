function doPost(e) {
  const reply = status => ContentService.createTextOutput(JSON.stringify({status})).setMimeType(ContentService.MimeType.JSON);
  const name = String(e.parameter.name || '').trim();
  const wishes = String(e.parameter.wishes || '').trim();
  const prediction = String(e.parameter.prediction || '').trim();
  if (!name || name.length > 100 || wishes.length > 500 || !['','Boy','Girl'].includes(prediction)) return reply('error');
  const safe = s => /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheet = SpreadsheetApp.openById('1e5nUPv1sF1LFRNacXrfdD4zhPgA634tY7iXL2JlKnjc').getSheetByName('Sheet1');
    if (!sheet) throw new Error('Sheet1 missing');
    if (!sheet.getLastRow()) sheet.appendRow(['Date & Time','Name','Wishes','Prediction']);
    else if (!sheet.getRange('D1').getValue()) sheet.getRange('D1').setValue('Prediction');
    sheet.appendRow([new Date(),safe(name),safe(wishes),prediction]);
    SpreadsheetApp.flush();
    return reply('success');
  } catch (err) { console.error(err); return reply('error'); }
  finally { if (lock.hasLock()) lock.releaseLock(); }
}
