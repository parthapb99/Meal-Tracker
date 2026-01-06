# Meal-Tracker

Backend--------------------------------------------------------------------------------------------------------------------------

var ss = SpreadsheetApp.getActiveSpreadsheet();
var usersSheet = ss.getSheetByName("Users");
var attSheet = ss.getSheetByName("Attendance");
var paySheet = ss.getSheetByName("Payments");

// ⚠️⚠️ Sheet ID
var historySSId = "###"; 

function doGet(e) {
  return HtmlService.createTemplateFromFile('index').evaluate()
    .setTitle('Meal Tracker Pro').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  var data = JSON.parse(e.postData.contents);
  var result = {};

  if (data.action == "register") result = doRegister(data);
  else if (data.action == "login") result = doLogin(data);
  else if (data.action == "update") result = updateAttendance(data);
  else if (data.action == "getPayment") result = getMyPayment(data.username);
  else if (data.action == "getList") result = getAllAttendance();
  else if (data.action == "changePass") result = changePassword(data);
  else if (data.action == "adminGetUserList") result = adminGetUserList();
  else if (data.action == "adminUpdatePay") result = adminUpdatePay(data);
  else if (data.action == "adminUpdateAtt") result = adminUpdateAtt(data);

  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

// --- AUTOMATION (SAVE TO HISTORY SHEET) ---

function autoSaveMorning() { saveToExternalSheet("Morning (Lunch)"); }
function autoSaveEvening() { saveToExternalSheet("Evening (Dinner)"); }

function saveToExternalSheet(mealType) {
  var targetSS = SpreadsheetApp.openById(historySSId);
  var targetSheet = targetSS.getSheets()[0]; // Frist TAB
  
  var rows = attSheet.getDataRange().getValues();
  var timestamp = new Date(); // Date and Time
  
  // LOOP
  for (var i = 1; i < rows.length; i++) {
    // Attendance Sheet Column: A=User(0), B=Name(1), C=Status(2), D=Time(3), E=Comment(4)
    var name = rows[i][1];
    var status = rows[i][2]; 
    var comment = rows[i][4]; 
    
    // History 5 Column: Date | Meal | Name | Status | Comment
    targetSheet.appendRow([timestamp, mealType, name, status, comment]);
  }
}

// --- BAKI SOB CODE SAME ---

function getNiceTime(dateObj) {
  if (!dateObj) return "";
  if (Object.prototype.toString.call(dateObj) === '[object Date]') {
    return Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "dd MMM, h:mm a");
  }
  return dateObj;
}

function getNameFromUsers(username) {
  var rows = usersSheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() == String(username).trim().toLowerCase()) return rows[i][2];
  }
  return null;
}

function doRegister(data) {
  var rows = usersSheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() == String(data.username).trim().toLowerCase()) return { msg: "Username exists!", type: "error" };
  }
  usersSheet.appendRow([data.username, data.password, data.fullname]);
  attSheet.appendRow([data.username, data.fullname, "Not Set", "", ""]);
  paySheet.appendRow([data.username, "Unpaid", "0", "0", "0"]); 
  return { msg: "Registered! Please Login.", type: "success" };
}

function doLogin(data) {
  if(data.loginUsername === 'admin' && data.loginPassword === 'admin123') {
    return { status: "Success", username: "admin", name: "ADMIN", role: "admin" };
  }
  var rows = usersSheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() == data.loginUsername && String(rows[i][1]) == data.loginPassword) {
      return { status: "Success", username: data.loginUsername, name: rows[i][2], role: "user" };
    }
  }
  return { status: "Error" };
}

function updateAttendance(data) {
  var rows = attSheet.getDataRange().getValues();
  var timestamp = new Date();
  var userFound = false;
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() == data.username) {
      attSheet.getRange(i + 1, 3).setValue(data.status); 
      attSheet.getRange(i + 1, 4).setValue(timestamp);   
      attSheet.getRange(i + 1, 5).setValue(data.comment); 
      userFound = true; break;
    }
  }
  if (!userFound) {
    var fullName = getNameFromUsers(data.username);
    if(fullName) {
      attSheet.appendRow([data.username, fullName, data.status, timestamp, data.comment]);
      return { msg: "Data restored & updated!", type: "success" };
    }
  }
  return { msg: "Status Updated!", type: "success" };
}

function getMyPayment(username) {
  var rows = paySheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() == username) {
      return { found: true, status: rows[i][1], due1: rows[i][2], due2: rows[i][3], total: rows[i][4] };
    }
  }
  return { found: false };
}

function getAllAttendance() {
  var rows = attSheet.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    list.push({ name: rows[i][1], status: rows[i][2], time: getNiceTime(rows[i][3]), comment: rows[i][4] });
  }
  return list;
}

function changePassword(data) {
  var rows = usersSheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() == data.username) {
      if(String(rows[i][1]) !== data.oldPass) return { msg: "Old password wrong!", type: "error" };
      usersSheet.getRange(i + 1, 2).setValue(data.newPass);
      return { msg: "Password Changed!", type: "success" };
    }
  }
  return { msg: "User error.", type: "error" };
}

function adminGetUserList() {
  var rows = usersSheet.getDataRange().getValues();
  var users = [];
  for(var i=1; i<rows.length; i++) { users.push({ username: rows[i][0], name: rows[i][2] }); }
  return users;
}

function adminUpdatePay(data) {
  var rows = paySheet.getDataRange().getValues();
  var total = parseInt(data.due1) + parseInt(data.due2);
  for(var i=1; i<rows.length; i++) {
    if(String(rows[i][0]).trim() == data.targetUser) {
      paySheet.getRange(i+1, 2).setValue(data.status); 
      paySheet.getRange(i+1, 3).setValue(data.due1);   
      paySheet.getRange(i+1, 4).setValue(data.due2);   
      paySheet.getRange(i+1, 5).setValue(total);       
      return { msg: "Payment Updated!", type: "success" };
    }
  }
  paySheet.appendRow([data.targetUser, data.status, data.due1, data.due2, total]);
  return { msg: "Payment Record Created!", type: "success" };
}

function adminUpdateAtt(data) {
  var rows = attSheet.getDataRange().getValues();
  var timestamp = new Date();
  for(var i=1; i<rows.length; i++) {
    if(String(rows[i][0]).trim() == data.targetUser) {
      attSheet.getRange(i+1, 3).setValue(data.status); 
      attSheet.getRange(i+1, 4).setValue(timestamp);
      return { msg: "Attendance Forced Update!", type: "success" };
    }
  }
  return { msg: "User not found!", type: "error" };
}
