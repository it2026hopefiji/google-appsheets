
// ------------------------------------------------------------
//  
//  Date Created.   2026-12-03
//  Author.         K.Gulden
//
//  Preamble:
//
//  "App Scripts" is the working title given to any
//  Google App Scripts which are available to any
//  Google App Sheet app by merely referencing it.
//

// ------------------------------------------------------------
//
function remove_empty_rows_from_sheet(spreadsheet_id, sheet_name) {
//
//
//   When users delete records directly in an AppSheet-driven Google Sheet
//   (or if an action clears out a row's contents without physically removing
//   the row), it leaves behind empty or "gapped" rows.
//
//
//   Should These Empty Rows Be Removed?
//
//   Yes, absolutely. Leaving blank rows scattered in the middle of
//   your sheet creates several operational and performance problem.
//
// ------------------------------------------------------------

  const lock = LockService.getScriptLock();

  // Wait up to 30 seconds (30,000 ms) for another run to finish
  if (!lock.tryLock(30000)) {
    Logger.log("Another process is already running -- exiting.");
    return;
  }
  
  try {
	  
    const result_by_id = open_target_spreadsheet_by_id(spreadsheet_id);
    if (!result_by_id.ok) {
      throw new Error(result_by_id.error);
    }
    else {
      const result_sheet = get_target_sheet(result_by_id.spreadsheet, sheet_name);
      if (!result_sheet.ok) {
        throw new Error(result_sheet.error);
      }
      else {
        var range = result_sheet.sheet.getDataRange();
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

        Logger.log("Removed " + rows_removed + " rows from " + sheet_name + " in " + result_by_id.name );
      }
    }

    SpreadsheetApp.flush(); // Push pending edits before releasing the lock

  } finally {
    lock.releaseLock();
  }   
}

// ------------------------------------------------------------
//
function open_target_spreadsheet_by_id(sheet_id) {
//
//
//  Verify this spreadhsheet exists by the id given.
//
// ------------------------------------------------------------

  try {
    const ss = SpreadsheetApp.openById(sheet_id);
    return {
      ok: true,
      name: ss.getName(),
      spreadsheet: ss
    };
  } catch (err) {
    return {
      ok: false,
      error: `open_target_spreadsheet_by_id: openById failed for ID "${sheet_id}": ${err.message}`
    };
  }
}

// ------------------------------------------------------------
//
function get_target_sheet(spreadsheet, sheet_name) {
//
//
//  Verify a worksheet nae (tab) exists within a spreadsheet.
//
// ------------------------------------------------------------
  
  if (!spreadsheet) {
    return {
      ok: false,
      error: `get_target_sheet: Spreadsheet object is missing or null.`
    };
  }

  if (!sheet_name || typeof sheet_name !== 'string') {
    return {
      ok: false,
      error: `get_target_sheet: Sheet name is empty or invalid.`
    };
  }

  const sheet = spreadsheet.getSheetByName(sheet_name);

  if (!sheet) {
    return {
      ok: false,
      error: `get_target_sheet: getSheetByName returned null for Sheet name "${sheet_name}" in "${spreadsheet.getName()}`
    };
  }

  return {
    ok: true,
    sheet: sheet
  };
}
