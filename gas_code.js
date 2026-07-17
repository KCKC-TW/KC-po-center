/**
 * Google Apps Script Backend for "Kathy +1 Collection Center"
 * Secures resource links and stores them in Google Sheets.
 * Handles automatic database creation and verification requests.
 */

function getSpreadsheet() {
  var properties = PropertiesService.getScriptProperties();
  var sheetId = properties.getProperty("SPREADSHEET_ID");
  
  if (sheetId) {
    try {
      return SpreadsheetApp.openById(sheetId);
    } catch (e) {
      properties.deleteProperty("SPREADSHEET_ID");
    }
  }
  
  // Search for existing database
  var files = DriveApp.getFilesByName("Kathy +1 Center Database");
  if (files.hasNext()) {
    var file = files.next();
    properties.setProperty("SPREADSHEET_ID", file.getId());
    return SpreadsheetApp.openById(file.getId());
  }
  
  // Create a new database spreadsheet
  var newSS = SpreadsheetApp.create("Kathy +1 Center Database");
  var sheet = newSS.getSheets()[0];
  sheet.setName("Database");
  
  // Setup headers
  var headers = ["Code", "Link", "Remark"];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
  sheet.setFrozenRows(1);
  
  // Populate with default test values matching the frontend card codes
  var initialData = [
    ["FREE", "https://notion.so/kathy-free-guide-demo", "AI 寫作超級指令包 (直接解鎖)"],
    ["IP2026", "https://notion.so/kathy-personal-ip-mindmap-demo", "個人品牌定位心智圖 (密語：IP2026)"],
    ["HOOK100", "https://notion.so/kathy-short-video-hooks-demo", "短影音 3 秒勾子庫 (100+爆款文案) (密語：HOOK100)"],
    ["MJSTYLE", "https://notion.so/kathy-midjourney-styles-demo", "Midjourney 畫風指令大全 (密語：MJSTYLE)"],
    ["KATHY88", "https://notion.so/kathy-business-guide-reels-demo", "【限時】自媒體商業變現指南 (密語：KATHY88)"]
  ];
  sheet.getRange(2, 1, initialData.length, headers.length).setValues(initialData);
  
  properties.setProperty("SPREADSHEET_ID", newSS.getId());
  return newSS;
}

function getDatabaseSheet() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName("Database");
  if (!sheet) {
    sheet = ss.insertSheet("Database");
    var headers = ["Code", "Link", "Remark"];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// Map database to an object { [code]: link }
function getCodesMap() {
  var sheet = getDatabaseSheet();
  var data = sheet.getDataRange().getValues();
  var map = {};
  
  for (var i = 1; i < data.length; i++) {
    var code = String(data[i][0]).trim().toUpperCase();
    var link = String(data[i][1]).trim();
    if (code) {
      map[code] = link;
    }
  }
  return map;
}

function doGet(e) {
  try {
    var ss = getSpreadsheet();
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: "Kathy +1 Center API is running",
      spreadsheetUrl: ss.getUrl()
    }))
    .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      error: error.toString()
    }))
    .setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    var requestData = JSON.parse(e.postData.contents);
    var action = requestData.action;
    var codesMap = getCodesMap();
    
    if (action === "verify") {
      var rawCode = requestData.code || "";
      var searchCode = rawCode.trim().toUpperCase();
      
      if (codesMap.hasOwnProperty(searchCode)) {
        return ContentService.createTextOutput(JSON.stringify({
          success: true,
          link: codesMap[searchCode]
        }))
        .setMimeType(ContentService.MimeType.JSON);
      } else {
        return ContentService.createTextOutput(JSON.stringify({
          success: false,
          error: "Code incorrect or not found"
        }))
        .setMimeType(ContentService.MimeType.JSON);
      }
    }
    
    if (action === "batch_verify") {
      var requestedCodes = requestData.codes || [];
      var results = {};
      
      requestedCodes.forEach(function(code) {
        var cleanCode = String(code).trim().toUpperCase();
        if (codesMap.hasOwnProperty(cleanCode)) {
          results[cleanCode] = codesMap[cleanCode];
        }
      });
      
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        links: results
      }))
      .setMimeType(ContentService.MimeType.JSON);
    }
    
    throw new Error("Invalid action: " + action);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      error: error.toString()
    }))
    .setMimeType(ContentService.MimeType.JSON);
  }
}

// Helper to manually run once for permissions authorization
function getSheet() {
  var sheet = getDatabaseSheet();
  Logger.log("Database Spreadsheet URL: " + getSpreadsheet().getUrl());
}
