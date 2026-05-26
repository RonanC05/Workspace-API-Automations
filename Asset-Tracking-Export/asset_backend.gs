var PC_TAB      = "PCs";
var PRINTER_TAB = "Printers";
var ARCHIVE_TAB = "ArchivedDevices";
var SECRET      = "<YOUR_SECRET_TOKEN>";

var VIRTUAL_PRINTERS = [
  "microsoft print to pdf", "microsoft xps document writer",
  "onenote", "fax", "adobe pdf", "cutepdf", "dopdf",
  "bullzip", "foxit", "nitro", "print to pdf", "send to onenote"
];

function isVirtualPrinter(name) {
  var lower = name.toLowerCase();
  for (var i = 0; i < VIRTUAL_PRINTERS.length; i++) {
    if (lower.indexOf(VIRTUAL_PRINTERS[i]) !== -1) return true;
  }
  return false;
}

function isRealIP(str) {
  return /^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}$/.test(str);
}

// --- 1. BI-DIRECTIONAL ARCHIVE TRIGGER ---
function onEdit(e) {
  var range = e.range;
  var sheet = range.getSheet();
  var value = range.getValue();
  var ss    = SpreadsheetApp.getActiveSpreadsheet();

  if (sheet.getName() == PC_TAB && range.getColumn() == 2 && value == "Archived") {
    var archiveSheet = ss.getSheetByName(ARCHIVE_TAB);
    var row     = range.getRow();
    var rowData = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getValues();
    archiveSheet.appendRow(rowData[0]);
    sheet.deleteRow(row);
  }

  if (sheet.getName() == ARCHIVE_TAB && range.getColumn() == 2 && value == "Active") {
    var pcSheet = ss.getSheetByName(PC_TAB);
    var row     = range.getRow();
    var rowData = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getValues();
    pcSheet.appendRow(rowData[0]);
    sheet.deleteRow(row);
  }
}

// --- 2. POST HANDLER ---
function doPost(e) {
  var ss           = SpreadsheetApp.getActiveSpreadsheet();
  var pcSheet      = ss.getSheetByName(PC_TAB);
  var printerSheet = ss.getSheetByName(PRINTER_TAB);
  var printerTabId = printerSheet.getSheetId();

  try {
    var data = JSON.parse(e.postData.contents);

    if (data.Token !== SECRET) {
      return ContentService.createTextOutput("Unauthorized").setMimeType(ContentService.MimeType.TEXT);
    }

    var pcName   = data.ComputerName;
    var assetTag = data.AssetTagID;

    // --------------------------------------------------------
    // PC SHEET
    // --------------------------------------------------------
    var lastRow  = pcSheet.getLastRow();
    var pcValues = lastRow > 1 ? pcSheet.getRange(2, 1, lastRow - 1, pcSheet.getLastColumn()).getValues() : [];

    var pcRowIndex  = -1;
    var isDuplicate = false;

    for (var i = 0; i < pcValues.length; i++) {
      if (pcValues[i][4] == pcName) {
        if (pcValues[i][3] == "" || pcValues[i][3] == assetTag) {
          pcRowIndex  = i + 2;
          isDuplicate = false;
        } else {
          isDuplicate = true;
          pcRowIndex  = -1;
        }
        break;
      }
    }

    if (pcRowIndex == -1) {
      pcRowIndex = lastRow + 1;
      if (pcRowIndex < 2) pcRowIndex = 2;
    }

    var rawDate   = new Date(data.Timestamp);
    var day       = String(rawDate.getDate()).padStart(2, '0');
    var month     = String(rawDate.getMonth() + 1).padStart(2, '0');
    var year      = rawDate.getFullYear();
    var formatted = day + "/" + month + "/" + year;

    var printerLink = '=HYPERLINK("#gid=' + printerTabId + '", "View Printers")';
    var status      = isDuplicate ? "DUPLICATE TAG" : "Active";

    var rowData = [
      data.Store, status, formatted, assetTag, pcName,
      data.Manufacturer, data.Model, data.SerialNumber, data.BIOSVersion,
      data.OSName, data.ProcessorName, data.DiskTotalGB,
      data.IPAddress, data.MACAddress, data.DefaultGateway, data.DNSServers,
      data.BitLockerStatus, printerLink
    ];

    var targetRange = pcSheet.getRange(pcRowIndex, 1, 1, rowData.length);
    targetRange.setValues([rowData]);
    targetRange.setBackground(isDuplicate ? "#FF9999" : null);

    if (data.PrinterData && printerSheet) {
      updatePrinterSheet(data, printerSheet, pcName);
    }

    var responseMsg = isDuplicate ? "Sync Complete - DUPLICATE TAG flagged" : "Sync Complete";
    return ContentService.createTextOutput(responseMsg).setMimeType(ContentService.MimeType.TEXT);

  } catch (err) {
    return ContentService.createTextOutput("Error: " + err.message).setMimeType(ContentService.MimeType.TEXT);
  }
}

// --------------------------------------------------------
// PRINTER SHEET LOGIC
// --------------------------------------------------------
function updatePrinterSheet(data, sheet, pcName) {
  var printers = Array.isArray(data.PrinterData) ? data.PrinterData : [data.PrinterData];

  printers = printers.filter(function(p) {
    return !isVirtualPrinter(p.Name);
  });

  if (printers.length === 0) return;

  var lastRow = sheet.getLastRow();
  var pValues = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 8).getValues() : [];

  printers.forEach(function(p) {
    var isNetworkConn = isRealIP(p.IPPort);
    var isUSBShared   = (p.Type === "USB (Shared)");
    var foundRow      = -1;

    if (isNetworkConn) {
      for (var k = 0; k < pValues.length; k++) {
        var rowConn   = pValues[k][3]; 
        var rowHostIP = pValues[k][5]; 
        var rowIP     = pValues[k][4]; 

        if ((rowConn === "USB (Shared)") && rowHostIP === p.IPPort) {
          foundRow = k + 2;
          break;
        }
        if (isRealIP(rowIP) && rowIP === p.IPPort) {
          foundRow = k + 2;
          break;
        }
      }

      if (foundRow === -1) {
        var newRow = lastRow + 1;
        sheet.getRange(newRow, 1, 1, 8).setValues([[
          data.Store, p.Name, p.Model, "Network", p.IPPort, "", pcName, ""
        ]]);
        lastRow++;
      } else {
        var existingPCs = pValues[foundRow - 2][6].toString();
        var pcList      = existingPCs ? existingPCs.split(", ") : [];
        if (pcList.indexOf(pcName) === -1) pcList.push(pcName);
        sheet.getRange(foundRow, 7, 1, 1).setValue(pcList.join(", "));
        sheet.getRange(foundRow, 1, 1, 1).setValue(data.Store);
      }

    } else {
      for (var k = 0; k < pValues.length; k++) {
        if (pValues[k][2] === p.Model && pValues[k][6] === pcName) {
          foundRow = k + 2;
          break;
        }
      }

      var connLabel = isUSBShared ? "USB (Shared)" : "USB";
      var hostIP    = isUSBShared ? (p.HostIP || "") : "";
      var notes     = isUSBShared ? ("Shared as: " + (p.ShareName || p.Name)) : "";

      if (foundRow === -1) {
        var newRow = lastRow + 1;
        sheet.getRange(newRow, 1, 1, 8).setValues([[
          data.Store, p.Name, p.Model, connLabel, p.IPPort, hostIP, pcName, notes
        ]]);
        lastRow++;
      } else {
        sheet.getRange(foundRow, 1, 1, 8).setValues([[
          data.Store, p.Name, p.Model, connLabel, p.IPPort, hostIP, pcName, notes
        ]]);
      }
    }

    pValues = sheet.getLastRow() > 1
      ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues()
      : [];
    lastRow = sheet.getLastRow();
  });

  var allRows = sheet.getLastRow() > 1
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues()
    : [];

  for (var r = 0; r < allRows.length; r++) {
    var sheetRow = r + 2;
    var connType = allRows[r][3];
    var pcs      = allRows[r][6].toString();
    var pcCount  = pcs ? pcs.split(", ").length : 0;

    if (connType === "Network" && pcCount > 1) {
      sheet.getRange(sheetRow, 8).setValue("Shared network (" + pcCount + " PCs)");
      sheet.getRange(sheetRow, 1, 1, 8).setBackground("#FFF2CC");
    } else if (connType === "USB (Shared)" ) {
      sheet.getRange(sheetRow, 1, 1, 8).setBackground("#E8F0FE");
    } else {
      if (allRows[r][7] === "" || allRows[r][7].indexOf("Shared") === -1) {
        sheet.getRange(sheetRow, 8).setValue("");
      }
      if (connType !== "USB (Shared)") {
        sheet.getRange(sheetRow, 1, 1, 8).setBackground(null);
      }
    }
  }
}