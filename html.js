function doGet() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master");
  var range = sheet.getRange("A2:A"); // Change "A2:A" to the range that contains your employee names
  var values = range.getValues();
  var names = [];
  for (var i = 0; i < values.length; i++) {
    if (values[i][0]) {
      names.push(values[i][0]);
    }
  }
  var template = HtmlService.createTemplateFromFile('Index');
  template.names = names;
  template.date = new Date().toLocaleDateString();
  template.time = new Date().toLocaleTimeString();
  return template.evaluate().setTitle("Attendance Form");
}

function processForm(form) {
  var name = form.name;
  var type = form.type;

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var template = Notifications.getColumnNamedValues(ss.getSheetByName("Settings").getDataRange().getValues());
  if (name == "starter" || !type) {
    return "Error: Please select a name and choose Check-In or Check-Out.";
  }

  var lat = form.latitude;
  var lng = form.longitude;

  if (lat == "" || lng == "") {
    return "Error: Please Turn ON your Location";
  }

  var timestamp = new Date();
  var address = Maps.newGeocoder().reverseGeocode(lat, lng).results[0].formatted_address;

  var sheet = ss.getSheetByName('Attendance');
  var values = sheet.getRange(2, 1, sheet.getLastRow(), 12).getValues();
  var names = values.map(function(item) {
    return item[0];
  });
  var ms = ss.getSheetByName("Master");
  var mv = ms.getRange(2,1,ms.getLastRow()-1,ms.getLastColumn()).getValues();
  var masterNames = mv.map(function(x){return x[0]});
  var condition = mv[masterNames.indexOf(name)][5];
  var index = names.lastIndexOf(name);
  var folder = DriveApp.getFolderById(Notifications.getIdFromUrl(template["folder"]));
  if (type == "Check-In") {
    if (index == -1 || values[index][6] != "") {
      var blob = Utilities.newBlob(Utilities.base64Decode(form.imageData.split(",")[1]), "image/jpeg", "image.jpg");
      var file = folder.createFile(blob).setName(name+"_"+formatDate(timestamp)+"_In");
      sheet.appendRow([name, timestamp, lat, lng, address, file.getUrl()]);
      if(template["enable_whatsapp"]==true && condition == "TRUE"){
        Notifications.sendWhatsAppGroup(template["WA_User_Id"],template["WA_Password"],template["wa_to"],Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy hh:mm:ss")+"\n"+"Check-In"+"\n"+name+"\n"+address,file.getUrl())
      }
      return "Check In successful";
    } else {
      return "Error: Please Check-Out First";
    }
  } else if (type == "Check-Out") {
    if (index == -1 || values[index][6] != "") {
      return "Error: Please Check In first";
    } else {
      var blob = Utilities.newBlob(Utilities.base64Decode(form.imageData.split(",")[1]), "image/jpeg", "image.jpg");
      var file = folder.createFile(blob).setName(name+"_"+formatDate(timestamp)+"_Out");
      sheet.getRange(index + 2, 7, 1, 6).setValues([[name, timestamp, lat, lng, address, file.getUrl()]]);
      if(template["enable_whatsapp"]==true && condition == "TRUE"){
        Notifications.sendWhatsAppGroup(template["WA_User_Id"],template["WA_Password"],template["wa_to"],Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy hh:mm:ss")+"\n"+"Check-Out"+"\n"+name+"\n"+address,file.getUrl())
      }
      return "Check Out successful";
    }
  }
}

function formatDate(date){
  return (Utilities.formatDate(date, "GMT+5:30", "yyyy-MM-dd"))
}