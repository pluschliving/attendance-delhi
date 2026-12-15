function formatDate2(date){
  return (Utilities.formatDate(date, "GMT+5:30", "dd-MM-yyyy"))
}

function sendReminderCheckIn() {
  SpreadsheetApp.flush();
  if(new Date().getDay()!=0){
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var rs = ss.getSheetByName("Reminders");
    var data = rs.getRange(2,1,rs.getLastRow(),6).getValues();
    var template = Notifications.getColumnNamedValues(ss.getSheetByName("Settings").getDataRange().getValues());
    if(template["reminder_notification"] == true){
      for(i=0;i<data.length;i++){
      var message = template["check in message"].replace('{Name}',data[i][0]);
        if(data[i][0]!="" && data[i][4]==false ){
          Notifications.sendWhatsApp(template["WA_User_Id"],template["WA_Password"],data[i][1],message,"");
        }
      }    
    }
  }
}

function sendReminderCheckOut() {
  SpreadsheetApp.flush();
  if(new Date().getDay()!=0){
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var rs = ss.getSheetByName("Reminders");
    var data = rs.getRange(2,1,rs.getLastRow(),6).getValues();
    var template = Notifications.getColumnNamedValues(ss.getSheetByName("Settings").getDataRange().getValues());
    if(template["reminder_notification"] == true){
      for(i=0;i<data.length;i++){
      var message = template["check out message"].replace('{Name}',data[i][0]);
        if(data[i][0]!="" && data[i][4]==true && data[i][5]==false ){
          Notifications.sendWhatsApp(template["WA_User_Id"],template["WA_Password"],data[i][1],message,"");
        }
      }    
    }
  }
}

function sendAttendanceCard(){
  getTimes();
  if(new Date().getDay()!=0){
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var template = Notifications.getColumnNamedValues(ss.getSheetByName("Settings").getDataRange().getValues());
    var sheet = ss.getSheetByName("Day Wise");
    var gid = sheet.getSheetId().toString();
    var date = formatDate2(new Date());
    SpreadsheetApp.flush();
    var url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/pdf?id=' + ss.getId() + '&esid=579ed6f3665425f9&a=false&pc=%5Bnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2C0%2C%5B%5B%22'+gid+'%22%5D%5D%2C10000000%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2C45663.43991483796%2Cnull%2Cnull%2C%5B0%2Cnull%2C0%2C0%2C0%2C0%2C0%2C0%2C1%2C1%2C2%2C1%2Cnull%2Cnull%2C2%2C1%5D%2C%5B%22A4%22%2C1%2C1%2C1%2C%5B0.75%2C0.75%2C0.25%2C0.25%5D%5D%2Cnull%2C0%5D&gf=%5B%5D&lds=%5B%5D';
    var response = UrlFetchApp.fetch(url, {
      headers: {
        'Authorization': 'Bearer ' + ScriptApp.getOAuthToken()
      }
    });
    //Logger.log(response.getResponseCode());
    if (response.getResponseCode() == 200) {
      var pdfblob = response.getBlob().setName("Attendance - Delhi "+date+ ".pdf");
      var file = DriveApp.getFolderById(Notifications.getIdFromUrl(template.report_folder)).createFile(pdfblob);
      /*if(template["daily_report"] == true){
        var resp = Notifications.sendWhatsApp(template["WA_User_Id"],template["WA_Password"],"7597497622",template["message"].replace('{Customer Name}',name),file.getUrl());
        Logger.log(resp);
      }*/
      //Logger.log(file);
      //Logger.log(file.getId())
      Utilities.sleep(2000)
      if(template["daily_report"] == true){
        var resp = Notifications.sendWhatsAppGroup(template["WA_User_Id"],
        template["WA_Password"],
        template["report_to"],
        template["report_message"],
        anyFileToPng(file.getId(),template.report_folder));
        //Logger.log(resp);
      }
    }
    else {
      showAlert("Failed: " + response.getResponseCode())
      sheet.getRange(i+2,6).setValue("Failed").setBackground("red");
      return;
    }
  }
}

function anyFileToPng(fileId, folder) {
  var thumbnailBlob = null;
  var maxAttempts = 6;
  var waitMs = 3000;

  for (var i = 0; i < maxAttempts; i++) {
    var thumb = DriveApp.getFileById(fileId).getThumbnail();
    if (thumb != null) {
      thumbnailBlob = thumb.copyBlob();
      break;
    }
    Logger.log("Thumbnail not ready yet, attempt " + (i + 1) + "/" + maxAttempts);
    Utilities.sleep(waitMs);
  }

  if (thumbnailBlob == null) {
    throw new Error("Could not generate thumbnail for file: " + fileId + " (PDF may still be processing, or is too large/corrupted)");
  }

  var fileName = DriveApp.getFileById(fileId).getName();
  var destinationFolder = DriveApp.getFolderById(Notifications.getIdFromUrl(folder));
  var file = destinationFolder.createFile(thumbnailBlob).setName(fileName + '.png');
  return file.getUrl();
}

/*function archiveOlderData() {
  // Access the spreadsheet and sheets
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var attendanceSheet = ss.getSheetByName("Attendance");
  var archiveSheet = ss.getSheetByName("Archive");
  
  // Get all data from Attendance sheet
  var attendanceData = attendanceSheet.getDataRange().getValues();
  var headers = attendanceData[0];
  
  // Calculate date cutoff (yesterday's start)
  var today = new Date();
  var yesterday = new Date(today);
  yesterday.setDate(today.getDate() - 1);
  yesterday.setHours(0, 0, 0, 0); // Start of yesterday
  
  Logger.log("Archive cutoff date: " + yesterday + " (anything before this date will be archived)");
  
  // Arrays to store rows to archive and their indices
  var rowsToArchive = [];
  var indicesToDelete = [];
  
  // Check each row (skip header row)
  for (var i = 1; i < attendanceData.length; i++) {
    var row = attendanceData[i];
    var dateValue = row[1]; // Column B (index 1)
    
    // Check if it's a valid date
    if (dateValue instanceof Date && !isNaN(dateValue)) {
      // Check if date is BEFORE yesterday
      if (dateValue < yesterday) {
        rowsToArchive.push(row);
        indicesToDelete.push(i + 1); // +1 because array is 0-based but sheet rows are 1-based
      }
    }
  }
  
  // If we found rows to archive
  if (rowsToArchive.length > 0) {
    // Append rows to Archive sheet
    archiveSheet.getRange(archiveSheet.getLastRow() + 1, 1, rowsToArchive.length, headers.length)
               .setValues(rowsToArchive);
    
    // Delete rows from Attendance sheet (starting from bottom to avoid shifting issues)
    for (var j = indicesToDelete.length - 1; j >= 0; j--) {
      attendanceSheet.deleteRow(indicesToDelete[j]);
    }
    
    Logger.log("Archived " + rowsToArchive.length + " rows older than yesterday.");
  } else {
    Logger.log("No data older than yesterday found to archive.");
  }
}*/



function archiveOlderData() {
  // Access the spreadsheet and sheets
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var attendanceSheet = ss.getSheetByName("Attendance");
  var archiveSheet = ss.getSheetByName("Archive");
  
  // Get all data from Attendance sheet
  var attendanceData = attendanceSheet.getDataRange().getValues();
  var headers = attendanceData[0];
  
  // Calculate date cutoff (yesterday's start)
  var today = new Date();
  var yesterday = new Date(today);
  yesterday.setDate(today.getDate() - 1);
  yesterday.setHours(0, 0, 0, 0); // Start of yesterday
  
  Logger.log("Archive cutoff date: " + yesterday + " (anything before this date will be archived)");
  
  // Find the last row index that needs to be archived
  var lastArchiveRowIndex = -1;
  
  // Check each row (skip header row) to find last row with old data
  for (var i = 1; i < attendanceData.length; i++) {
    var row = attendanceData[i];
    var dateValue = row[1]; // Column B (index 1)
    
    // Check if it's a valid date and is BEFORE yesterday
    if (dateValue instanceof Date && !isNaN(dateValue) && dateValue < yesterday) {
      lastArchiveRowIndex = i;
    }
  }
  
  // If we found rows to archive
  if (lastArchiveRowIndex >= 1) {
    var numRowsToArchive = lastArchiveRowIndex; // Number of rows from row 2 to lastArchiveRowIndex
    
    // Get the range of data to archive (from row 2 to lastArchiveRowIndex + 1)
    var rangeToArchive = attendanceSheet.getRange(2, 1, numRowsToArchive, headers.length);
    var dataToArchive = rangeToArchive.getValues();
    
    // Append data to Archive sheet
    if (dataToArchive.length > 0) {
      archiveSheet.getRange(archiveSheet.getLastRow() + 1, 1, dataToArchive.length, headers.length)
                 .setValues(dataToArchive);
      
      // Delete the archived rows from Attendance sheet (delete the entire range at once)
      attendanceSheet.deleteRows(2, numRowsToArchive);
      
      Logger.log("Archived " + numRowsToArchive + " rows (from row 2 to row " + (lastArchiveRowIndex + 1) + ") older than yesterday.");
    }
  } else {
    Logger.log("No data older than yesterday found to archive.");
  }
}

// Create a trigger to run this function automatically every day
function createDailyTrigger() {
  // Delete existing triggers to avoid duplicates
  var existingTriggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < existingTriggers.length; i++) {
    if (existingTriggers[i].getHandlerFunction() === "archiveOlderData") {
      ScriptApp.deleteTrigger(existingTriggers[i]);
    }
  }
  
  // Create a new trigger to run every day at 1:00 AM
  ScriptApp.newTrigger("archiveOlderData")
    .timeBased()
    .everyDays(1)
    .atHour(1)
    .create();
    
  Logger.log("Daily archive trigger set for 1:00 AM");
}