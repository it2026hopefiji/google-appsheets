
// ------------------------------------------------------------
//
//  When users delete records directly in an AppSheet-driven Google Sheet
//  (or if an action clears out a row's contents without physically removing
//  the row), it leaves behind empty or "gapped" rows.
//
//  Should These Empty Rows Be Removed?
//
//    Yes, absolutely. Leaving blank rows scattered in the middle of
//    your sheet creates several operational and performance problem.
//

function remove_empty_rows_from_sheet(spreadsheet_id, sheet_name) {

  const lock = LockService.getScriptLock();

  // Wait up to 30 seconds (30,000 ms) for another run to finish
  if (!lock.tryLock(30000)) {
    Logger.log("Another process is already running -- exiting.");
    return;
  }
  
  try {
	  
    var spreadsheet = SpreadsheetApp.openById(spreadsheet_id);
    var sheet = spreadsheet.getSheetByName(sheet_name);
    var range = sheet.getDataRange();
    var rows = range.getValues();
    var rows_removed = 0;

    // Loop backwards from the bottom to avoid row-shifting index errors when deleting
    for (var i = rows.length - 1; i >= 0; i--) {
      // Check if the row is completely empty.
      // 'i > 0' ensures your header row (row 1) is never accidentally deleted.
      if (i > 0) {
        var isEmpty = rows[i].every(function (cell) {
          return cell === "" || cell === null;
        });

        if (isEmpty) {
          sheet.deleteRow(i + 1); // Apps Script rows are 1-indexed (+1)
          rows_removed++;
        }
      }
    }

    SpreadsheetApp.flush(); // Push pending edits before releasing the lock
    
  } finally {
    lock.releaseLock();
  }   

  Logger.log("Removed " + rows_removed + " rows from " + sheet_name);
}

// ------------------------------------------------------------
