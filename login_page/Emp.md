bhai ye Appscript ka code hai.



// ----------------------------------------------------
// BACKEND: Checks both Phone and WhatsApp columns
// ----------------------------------------------------

var DATA_SHEET_ID = "1_NFyk8QrKiMYEZ9I3fKtYvUMOQGnIXB3N3-PF2wPvJQ"; 
var SHEET_TAB_NAME = "Inquiries"; 

function doGet(e) {
  try {
    var doc = SpreadsheetApp.openById(DATA_SHEET_ID);
    var sheet = doc.getSheetByName(SHEET_TAB_NAME);
    var rows = sheet.getDataRange().getValues();
    var data = rows.slice(1); 
    
    return ContentService.createTextOutput(JSON.stringify({ data: data, status: 'success' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    var doc = SpreadsheetApp.openById(DATA_SHEET_ID);
    var sheet = doc.getSheetByName(SHEET_TAB_NAME);
    var params = JSON.parse(e.postData.contents);

    if (params.action === 'update') {
      var data = sheet.getDataRange().getValues();
      
      // Loop: Find student by Phone OR WhatsApp
      for (var i = 1; i < data.length; i++) {
        
        // Check Column C (Index 2) OR Column D (Index 3)
        var sheetPhone = String(data[i][2]);
        var sheetWhatsapp = String(data[i][3]);
        var targetPhone = String(params.phone);

        if (sheetPhone == targetPhone || sheetWhatsapp == targetPhone) { 
          
          var currentCount = parseInt(data[i][14]); 
          if(isNaN(currentCount)) currentCount = 0; 
          
          // Update Remark (Column N -> 14th Col)
          sheet.getRange(i + 1, 14).setValue(params.remark);
          
          // Update Call Count (Column O -> 15th Col)
          sheet.getRange(i + 1, 15).setValue(currentCount + 1);
          
          return jsonResponse({ result: 'success', message: 'Updated Successfully' });
        }
      }
      return jsonResponse({ result: 'error', message: 'Number not found in Phone or WhatsApp column!' });
    }
    
  } catch (e) {
    return jsonResponse({ result: 'error', error: e.toString() });
  } finally {
    lock.releaseLock();
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}