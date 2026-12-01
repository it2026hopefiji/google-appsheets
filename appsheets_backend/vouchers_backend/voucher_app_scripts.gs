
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

function removeEmptyAppSheetRows(activeSpreadsheetId, activeSheetname) {

  const lock = LockService.getScriptLock();

  // Wait up to 30 seconds (30,000 ms) for another run to finish
  if (!lock.tryLock(30000)) {
    Logger.log("Another process is already running. Exiting.");
    return;
  }
  
  try {
	  
    var spreadsheet = SpreadsheetApp.openById(activeSpreadsheetId);
    var sheet = spreadsheet.getSheetByName(activeSheetname);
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

  Logger.log("Removed " + rows_removed + " rows from " + activeSheetname);
}

// ------------------------------------------------------------
//
//  When archiving voucher-items, it is critical to updated the
//  paid_active, paid_archive, and paid physical-columns on the
//  proposals.
//
//  MOTIVIATION: This functionality is necessary as a proper
//  database to store data is not available and thus forces the
//  use of archiving to another set of spreadsheets to keep the
//  apps responsive.
//
//

function archiveCompletedRows(activeSpreadsheetId, archiveSpreadsheetId, proposalSpreadsheetId) {

  const lock = LockService.getScriptLock();

  // Wait up to 30 seconds (30,000 ms) for another run to finish
  if (!lock.tryLock(30000)) {
    Logger.log("Another process is already running. Exiting.");
    return;
  }
  
  try {

    var activeSS = SpreadsheetApp.openById(activeSpreadsheetId);
    var archiveSS = SpreadsheetApp.openById(archiveSpreadsheetId);
    var propsalSS = SpreadsheetApp.openById(proposalSpreadsheetId);

    var voucher_sheet = activeSS.getSheetByName("vouchers");
    var voucher_item_sheet = activeSS.getSheetByName("voucher_items");
    var voucher_status_sheet = activeSS.getSheetByName("voucher_statuses");
    var proposal_sheet = propsalSS.getSheetByName("proposals");

    var archive_voucher_sheet = archiveSS.getSheetByName("vouchers");
    var archive_voucher_item_sheet = archiveSS.getSheetByName("voucher_items");
    var archive_voucher_status_sheet = archiveSS.getSheetByName("voucher_statuses");

    var voucher_data = voucher_sheet.getDataRange().getValues();
    var voucher_item_data = voucher_item_sheet.getDataRange().getValues();
    var voucher_status_data = voucher_status_sheet.getDataRange().getValues();
    var proposal_data = proposal_sheet.getDataRange().getValues();

    if (voucher_data.length <= 1) {
      Logger.log("vouchers not found.");
      return;
    }

    if (proposal_data.length <= 1) {
      Logger.log("proposals not found.");
      return;
    }

    // Build the list of proposals which may be affected by an archiving of voucher_items

    var proposal_headers = proposal_data[0];
    var proposal_id_column_index = proposal_headers.indexOf("proposal_id");

    var proposal_row_map = new Map();
    for (var i = 1; i < proposal_data.length; i++) {
      var row = proposal_data[i];
      var raw_proposal_id = row[proposal_id_column_index];
      var proposal_id = String(raw_proposal_id || "").trim();
      if (proposal_id) {
        proposal_row_map.set(proposal_id, i);
      }
    }

    // Find the column index for "Status" (assuming headers are at 0-indexed, adjust based on your header row)

    var voucher_data_headers = voucher_data[0];
    var status_column_index = voucher_data_headers.indexOf("status");
    var voucher_id_column_index = voucher_data_headers.indexOf("voucher_id");
    var changed_timestamp_column_index = voucher_data_headers.indexOf("changed_timestamp");

    if (status_column_index === -1 || voucher_id_column_index === -1 || changed_timestamp_column_index === -1) {
      Logger.log("status or voucher_id or changed_timestamp not found.");
      return;
    }

    var vouchers_to_move = [];
    var vouchers_rows_to_delete = [];
    var vouchers_rows_to_archive = [];

    var now = new Date();
    var days_old = 8; // archive after 8 day(s)
    var archive_days_in_ms = days_old * 24 * 60 * 60 * 1000; // in milliseconds

    // 1. Identify "Completed" vouchers older than archive days old

    for (var i = voucher_data.length - 1; i >= 1; i--) {
      var row = voucher_data[i];
      var status = row[status_column_index];
      var changed_timestamp_val = row[changed_timestamp_column_index];

      if (status && status.toString().trim().toLowerCase() === "completed" && changed_timestamp_val) {
        var changed_timestamp = new Date(changed_timestamp_val);

        // Ensure it's a valid date
        if (!isNaN(changed_timestamp.getTime())) {
          var timeDifference = now - changed_timestamp;
          if (timeDifference > archive_days_in_ms) {
            vouchers_to_move.push(row);
            vouchers_rows_to_delete.push(i + 1); // 1-indexed row number
            vouchers_rows_to_archive.push(row[voucher_id_column_index]);
          }
        }
      }
    }

    if (vouchers_to_move.length === 0) {
      Logger.log("No completed vouchers to archive.");
      return;
    }

    // 2. Identify associated child rows (assuming child sheet has a foreign key column matching parent ID)

    var voucher_item_data_headers = voucher_item_data[0];
    var voucher_items_voucher_id_column_index = voucher_item_data_headers.indexOf("voucher_id");
    var voucher_items_proposal_id_column_index = voucher_item_data_headers.indexOf("proposal_id");
    var voucher_items_no_vat_column_index = voucher_item_data_headers.indexOf("no_vat");
    var voucher_items_vip_column_index = voucher_item_data_headers.indexOf("vip");
    var voucher_items_vep_column_index = voucher_item_data_headers.indexOf("vep");

    var voucher_items_to_move = [];
    var voucher_items_to_delete = [];
    var paid_by_proposal = new Map();

    if (voucher_items_voucher_id_column_index !== -1) {
      for (var j = voucher_item_data.length - 1; j >= 1; j--) {

        var voucher_items_row = voucher_item_data[j];
        var voucher_items_voucher_id = voucher_items_row[voucher_items_voucher_id_column_index];

        var raw_voucher_items_no_vat = voucher_items_row[voucher_items_no_vat_column_index];
        var voucher_items_no_vat = Number(raw_voucher_items_no_vat || 0);

        var raw_voucher_items_vip = voucher_items_row[voucher_items_vip_column_index];
        var voucher_items_vip = Number(raw_voucher_items_vip || 0);

        var raw_voucher_items_vep = voucher_items_row[voucher_items_vep_column_index];
        var voucher_items_vep = Number(raw_voucher_items_vep || 0);

        if (vouchers_rows_to_archive.includes(voucher_items_voucher_id)) {
          voucher_items_to_move.push(voucher_items_row);
          voucher_items_to_delete.push(j + 1);

          var raw_voucher_items_proposal_id = voucher_items_row[voucher_items_proposal_id_column_index];
          var voucher_items_proposal_id = String(raw_voucher_items_proposal_id || "").trim();

          if (voucher_items_proposal_id) {
            var subtotal = (voucher_items_no_vat + voucher_items_vip + voucher_items_vep);
            paid_by_proposal.set(voucher_items_proposal_id,
              roundCurrency((paid_by_proposal.get(voucher_items_proposal_id) || 0) + subtotal));
          }
        }

      }
    }

    // 3. Update the physically-stored proposal paid_active and paid_archive columns

    var paid_active_column_index = proposal_headers.indexOf("paid_active");
    var paid_archive_column_index = proposal_headers.indexOf("paid_archive");

    paid_by_proposal.forEach((archived_subtotal, proposal_id) => {
      const prm_index = proposal_row_map.get(proposal_id);
      if (prm_index !== undefined) {
        var row = proposal_data[prm_index];

        var raw_paid_active = row[paid_active_column_index];
        var paid_active = Number(raw_paid_active || 0);

        var raw_paid_archive = row[paid_archive_column_index];
        var paid_archive = Number(raw_paid_archive || 0);

        var new_paid_active = roundCurrency(paid_active - archived_subtotal);
        var new_paid_archive = roundCurrency(paid_archive + archived_subtotal);

        proposal_sheet.getRange(prm_index + 1, paid_active_column_index + 1).setValue(new_paid_active);
        proposal_sheet.getRange(prm_index + 1, paid_archive_column_index + 1).setValue(new_paid_archive);
      }
    });

    // 4. Identify another associated child set of rows (assuming child sheet has a foreign key column matching parent ID)

    var voucher_statuses_headers = voucher_status_data[0];
    var voucher_statuses_voucher_id_column_index = voucher_statuses_headers.indexOf("voucher_id");

    var voucher_statuses_to_move = [];
    var voucher_statuses_rowsToDelete = [];

    if (voucher_statuses_voucher_id_column_index !== -1) {
      for (var j = voucher_status_data.length - 1; j >= 1; j--) {

        var voucher_statuses_row = voucher_status_data[j];
        var voucher_statuses_voucher_id = voucher_statuses_row[voucher_statuses_voucher_id_column_index];

        if (vouchers_rows_to_archive.includes(voucher_statuses_voucher_id)) {
          voucher_statuses_to_move.push(voucher_statuses_row);
          voucher_statuses_rowsToDelete.push(j + 1);
        }
      }
    }

    // 5. Append to Archive Sheets

    vouchers_to_move.forEach(function (row) {
      archive_voucher_sheet.appendRow(row);
    });

    if (voucher_items_to_move.length > 0) {
      voucher_items_to_move.forEach(function (row) {
        archive_voucher_item_sheet.appendRow(row);
      });
    }

    if (voucher_statuses_to_move.length > 0) {
      voucher_statuses_to_move.forEach(function (row) {
        archive_voucher_status_sheet.appendRow(row);
      });
    }

    // 6. Delete from Active Sheets (Delete from bottom up to avoid shifting index issues)

    voucher_statuses_rowsToDelete.sort(function (a, b) {
      return b - a;
    }).forEach(function (rowNum) {
      voucher_status_sheet.deleteRow(rowNum);
    });

    voucher_items_to_delete.sort(function (a, b) {
      return b - a;
    }).forEach(function (rowNum) {
      voucher_item_sheet.deleteRow(rowNum);
    });

    vouchers_rows_to_delete.sort(function (a, b) {
      return b - a;
    }).forEach(function (rowNum) {
      voucher_sheet.deleteRow(rowNum);
    });

    Logger.log(
      `Successfully archived ${vouchers_to_move.length} vouchers, ` + 
      `${voucher_items_to_move.length} voucher_items, and ` + 
      `${voucher_statuses_to_move.length} voucher_statuses`);

    SpreadsheetApp.flush(); // Push pending edits before releasing the lock
    
  } finally {
    lock.releaseLock();
  }   

}

// ------------------------------------------------------------
//
//  Utility function for rouding "Price" columms to 2 decimals
//

function roundCurrency(value) {
  const num = Number(value);
  if (!Number.isFinite(num))
    return 0;
  return Math.round((num + Number.EPSILON) * 100) / 100;
}


// ------------------------------------------------------------
//
//  Recalculate (physical) columns for active proposals only:
//
//    paid
//    paid_active
//    paid_archive
//
//
//  MOTIVIATION: This functionality is provided in case there
//  are discrepancies in the physical-columns due to a bug,
//  or the google sheets environment general issues, as it
//  re-calculates (resets) all the paid amounts.
//
//
//  WARNING: This is an extremely circumstance to execute 
//           this script.  It can take a long time to complete.
//
//

function full_paid_reconciliation(activeSpreadsheetId, archiveSpreadsheetId, proposalSpreadsheetId) {

  const lock = LockService.getScriptLock();

  // Wait up to 30 seconds (30,000 ms) for another run to finish
  if (!lock.tryLock(30000)) {
    Logger.log("Another process is already running. Exiting.");
    return;
  }
  
  try {

    var activeSS = SpreadsheetApp.openById(activeSpreadsheetId);
    var archiveSS = SpreadsheetApp.openById(archiveSpreadsheetId);
    var proposalSS = SpreadsheetApp.openById(proposalSpreadsheetId);

    var active_voucher_item_sheet = activeSS.getSheetByName("voucher_items");
    var archive_voucher_item_sheet = archiveSS.getSheetByName("voucher_items");
    var proposal_sheet = proposalSS.getSheetByName("proposals");

    var active_voucher_item_data = active_voucher_item_sheet.getDataRange().getValues();
    var archive_voucher_item_data = archive_voucher_item_sheet.getDataRange().getValues();
    var proposal_data = proposal_sheet.getDataRange().getValues();

    if (proposal_data.length <= 1) {
      Logger.log("proposals not found.");
      return;
    }

    // 1. Build the list of active proposals

    var proposal_headers = proposal_data[0];
    var proposal_id_column_index = proposal_headers.indexOf("proposal_id");

    var unique_proposals = new Map();
    for (var i = 1; i < proposal_data.length; i++) {
      var row = proposal_data[i];
      var raw_proposal_id = row[proposal_id_column_index];
      var proposal_id = String(raw_proposal_id || "").trim();
      if (proposal_id) {
        unique_proposals.set(proposal_id, 
          { index: i, paid: 0.00, paid_active: 0.00, paid_archive: 0.00 }
        );
      }
    }

    // 2. Identify the active voucher_items

    var voucher_item_data_headers = active_voucher_item_data[0];
    var voucher_items_proposal_id_column_index = voucher_item_data_headers.indexOf("proposal_id");
    var voucher_items_no_vat_column_index = voucher_item_data_headers.indexOf("no_vat");
    var voucher_items_vip_column_index = voucher_item_data_headers.indexOf("vip");
    var voucher_items_vep_column_index = voucher_item_data_headers.indexOf("vep");

    if (voucher_items_proposal_id_column_index !== -1) {
      for (var j = active_voucher_item_data.length - 1; j >= 1; j--) {

        var active_voucher_items_row = active_voucher_item_data[j];
        var raw_voucher_items_proposal_id = active_voucher_items_row[voucher_items_proposal_id_column_index];
        var voucher_items_proposal_id = String(raw_voucher_items_proposal_id || "").trim();
        
        if (voucher_items_proposal_id) {
          
          var raw_voucher_items_no_vat = active_voucher_items_row[voucher_items_no_vat_column_index];
          var voucher_items_no_vat = Number(raw_voucher_items_no_vat || 0);

          var raw_voucher_items_vip = active_voucher_items_row[voucher_items_vip_column_index];
          var voucher_items_vip = Number(raw_voucher_items_vip || 0);

          var raw_voucher_items_vep = active_voucher_items_row[voucher_items_vep_column_index];
          var voucher_items_vep = Number(raw_voucher_items_vep || 0);

          var subtotal = (voucher_items_no_vat + voucher_items_vip + voucher_items_vep);
          
          var proposal = unique_proposals.get(voucher_items_proposal_id);
          if (proposal) {
            proposal.paid        = roundCurrency((proposal.paid        || 0) + subtotal);
            proposal.paid_active = roundCurrency((proposal.paid_active || 0) + subtotal);
            
            //Logger.log(`${proposal} running total paid: ${proposal.paid} `);
          }
        }

      }
    }

    // 3. Identify the archive voucher_items

    var voucher_item_data_headers = archive_voucher_item_data[0];
    var voucher_items_proposal_id_column_index = voucher_item_data_headers.indexOf("proposal_id");
    var voucher_items_no_vat_column_index = voucher_item_data_headers.indexOf("no_vat");
    var voucher_items_vip_column_index = voucher_item_data_headers.indexOf("vip");
    var voucher_items_vep_column_index = voucher_item_data_headers.indexOf("vep");

    if (voucher_items_proposal_id_column_index !== -1) {
      for (var j = archive_voucher_item_data.length - 1; j >= 1; j--) {

        var archive_voucher_items_row = archive_voucher_item_data[j];
        var raw_voucher_items_proposal_id = archive_voucher_items_row[voucher_items_proposal_id_column_index];
        var voucher_items_proposal_id = String(raw_voucher_items_proposal_id || "").trim();
        
        if (voucher_items_proposal_id) {
          
          var raw_voucher_items_no_vat = archive_voucher_items_row[voucher_items_no_vat_column_index];
          var voucher_items_no_vat = Number(raw_voucher_items_no_vat || 0);

          var raw_voucher_items_vip = archive_voucher_items_row[voucher_items_vip_column_index];
          var voucher_items_vip = Number(raw_voucher_items_vip || 0);

          var raw_voucher_items_vep = archive_voucher_items_row[voucher_items_vep_column_index];
          var voucher_items_vep = Number(raw_voucher_items_vep || 0);

          var subtotal = (voucher_items_no_vat + voucher_items_vip + voucher_items_vep);
          
          var proposal = unique_proposals.get(voucher_items_proposal_id);
          if (proposal) {
            proposal.paid         = roundCurrency((proposal.paid         || 0) + subtotal);
            proposal.paid_archive = roundCurrency((proposal.paid_archive || 0) + subtotal);
            
            //Logger.log(`${proposal} running total paid: ${proposal.paid} `);
          }
        }

      }
    }

    // 4. Update the physically-stored proposal paid_active and paid_archive columns

    var paid_column_index = proposal_headers.indexOf("paid");
    var paid_active_column_index = proposal_headers.indexOf("paid_active");
    var paid_archive_column_index = proposal_headers.indexOf("paid_archive");

    unique_proposals.forEach((proposal, proposal_id) => {
      var proposal = unique_proposals.get(proposal_id);
      if (proposal.index !== undefined) {
        proposal_sheet.getRange(proposal.index + 1, paid_column_index         + 1).setValue(proposal.paid);
        proposal_sheet.getRange(proposal.index + 1, paid_active_column_index  + 1).setValue(proposal.paid_active);
        proposal_sheet.getRange(proposal.index + 1, paid_archive_column_index + 1).setValue(proposal.paid_archive);
      }
    });    
    
    Logger.log(`Successfully recalculated the paid amounts for ${unique_proposals.size} proposals.`);

    SpreadsheetApp.flush(); // Push pending edits before releasing the lock
    
  } finally {
    lock.releaseLock();
  }   

}

