/**
 * Automated ERP Email Parser & Inventory Tracker
 * * Monitors designated Workspace inboxes for automated inventory discrepancy reports,
 * parses the raw HTML attachments via Regex, and populates a dynamic tracking dashboard.
 * Includes bi-directional state tracking via Google Sheets Data Validation.
 */

// --- CONFIGURATION ---
const SHEET_NAME = "Inventory Discrepancy Tracking";
const SEARCH_QUERY = 'subject:("Stock Take Discrepancy Report") has:attachment is:unread';
const STATUS_OPTIONS = ["UNCHECKED", "CHECKED", "PENDING"];

/**
 * MAIN FUNCTION: Processes unread ERP reports and appends structured data to the tracking sheet.
 */
function processInventoryReports() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const maxCols = sheet.getMaxColumns();

  // Define the dropdown status rule for tracking
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(STATUS_OPTIONS)
    .setAllowInvalid(true)
    .build();

  const threads = GmailApp.search(SEARCH_QUERY);

  for (let i = 0; i < threads.length; i++) {
    let messages = threads[i].getMessages();
    
    for (let j = 0; j < messages.length; j++) {
      let msg = messages[j];
      let body = msg.getPlainBody();
      let emailDate = Utilities.formatDate(msg.getDate(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
      
      // Parse high-level metrics from email body
      let bodyQty = body.match(/Total Diff Qty:\s*(-?[\d,.]+)/) ? body.match(/Total Diff Qty:\s*(-?[\d,.]+)/)[1] : "0";
      let bodyCost = body.match(/Total Diff Cost:\s*\$?(-?[\d,.]+)/) ? body.match(/Total Diff Cost:\s*\$?(-?[\d,.]+)/)[1] : "0";

      let attachments = msg.getAttachments();
      
      for (let k = 0; k < attachments.length; k++) {
        if (attachments[k].getName().toLowerCase().indexOf(".htm") > -1) {
          try {
            let htmlContent = attachments[k].getDataAsString();
            
            // Parse metadata from HTML attachment
            let rstRef = htmlContent.match(/RST Ref No:\s*([\d#]+)/) ? htmlContent.match(/RST Ref No:\s*([\d#]+)/)[1] : "N/A";
            let branch = htmlContent.match(/Branch (\d+ - .*?) -/) ? htmlContent.match(/Branch (\d+ - .*?) -/)[1] : "N/A";
            let user   = htmlContent.match(/Saved By:\s*([^<]+)/) ? htmlContent.match(/Saved By:\s*([^<]+)/)[1].trim() : "N/A";

            // --- 1. SUMMARY ROW GENERATION ---
            sheet.appendRow([emailDate, rstRef, branch, user, "---", "REPORT TOTAL", bodyQty, bodyCost, "---", "UNCHECKED"]);
            let lastRowSummary = sheet.getLastRow();
            
            // Format Summary Row (Default: Red/Action Required)
            sheet.getRange(lastRowSummary, 1, 1, maxCols)
                 .setBackground("#ff4c4c")
                 .setFontWeight("bold")
                 .setFontColor("black")
                 .setHorizontalAlignment("left");
            
            sheet.getRange(lastRowSummary, 6).setHorizontalAlignment("center");
            sheet.getRange(lastRowSummary, 10).setDataValidation(statusRule);

            // --- 2. PRODUCT ROWS EXTRACION ---
            let allRows = htmlContent.match(/<TR[\s\S]*?>([\s\S]*?)<\/TR>/gi);
            if (!allRows) continue;

            for (let r = 0; r < allRows.length; r++) {
              let rowHtml = allRows[r];
              let cells = rowHtml.match(/<TD[\s\S]*?>([\s\S]*?)<\/TD>/gi);
              
              if (cells && cells.length > 10) {
                let data = cells.map(cell => cell.replace(/<[^>]*>/g, '').replace(/&nbsp;/g, '').trim());
                let tagNo = data[1];
                
                // Filter out table headers and invalid rows
                if (tagNo && !isNaN(tagNo) && tagNo !== "GP / Tag No") {
                  sheet.appendRow([emailDate, rstRef, branch, user, "'" + tagNo, data[3], data[7], data[8], data[15], ""]);
                  let curr = sheet.getLastRow();
                  
                  // Format Product Rows (Default: White)
                  sheet.getRange(curr, 1, 1, maxCols)
                       .setBackground("white")
                       .setFontWeight("normal")
                       .setFontColor("black");
                  
                  // Hide relational sorting data for clean UI
                  sheet.getRange(curr, 1, 1, 4).setFontColor("white"); 
                  sheet.getRange(curr, 10).setDataValidation(null);
                }
              }
            }
          } catch (error) {
            console.error(`Failed to parse attachment for message ID: ${msg.getId()} - Error: ${error.message}`);
          }
        }
      }
    }
    // Mark processed threads as read to prevent duplicate parsing
    threads[i].markRead();
  }
}

/**
 * UI TRIGGER: Dynamically updates the parent row color based on action status dropdown.
 */
function onEdit(e) {
  if (!e || !e.range) return;
  
  const range = e.range;
  const sheet = range.getSheet();
  const row = range.getRow();
  const col = range.getColumn();
  const newValue = e.value;

  // Execute only if Column J (Status) was edited on a Summary Row
  if (col === 10 && row > 1) {
    let checkTotal = sheet.getRange(row, 6).getValue();
    if (checkTotal === "REPORT TOTAL") {
      let color = "#ffffff"; // Default
      if (newValue === "UNCHECKED") color = "#ff4c4c"; // Red
      if (newValue === "PENDING")   color = "#fbbc04"; // Orange
      if (newValue === "CHECKED")   color = "#34a853"; // Green
      
      sheet.getRange(row, 1, 1, sheet.getMaxColumns()).setBackground(color);
    }
  }
}