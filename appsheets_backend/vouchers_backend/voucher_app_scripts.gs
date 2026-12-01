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
//
function removeEmptyAppSheetRows(activeSpreadsheetId, activeSheetname) {

  var spreadsheet = SpreadsheetApp.openById(activeSpreadsheetId);
 
  // Optional: If you have multiple tabs, specify your exact table name:
  var sheet = spreadsheet.getSheetByName(activeSheetname);
  //var sheet = spreadsheet.getActiveSheet();

  var range = sheet.getDataRange();
  var rows = range.getValues();

  // Loop backwards from the bottom to avoid row-shifting index errors when deleting
  for (var i = rows.length - 1; i >= 0; i--) {
    // Check if the row is completely empty. 
    // 'i > 0' ensures your header row (row 1) is never accidentally deleted.
    if (i > 0) {
      var isEmpty = rows[i].every(function(cell) { 
        return cell === "" || cell === null; 
      });

      if (isEmpty) {
        sheet.deleteRow(i + 1); // Apps Script rows are 1-indexed (+1)
      }
    }
  }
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

  var activeSS = SpreadsheetApp.openById(activeSpreadsheetId);
  var archiveSS = SpreadsheetApp.openById(archiveSpreadsheetId);
  var propsalSS = SpreadsheetApp.openById(proposalSpreadsheetId);

  var parent_sheet = activeSS.getSheetByName("vouchers");
  var child_items_sheet = activeSS.getSheetByName("voucher_items");
  var child_statuses_sheet = activeSS.getSheetByName("voucher_statuses");
  var proposal_sheet = propsalSS.getSheetByName("proposals");

  var archive_parent_sheet = archiveSS.getSheetByName("vouchers");
  var archive_child_items_sheet = archiveSS.getSheetByName("voucher_items");
  var archive_child_statuses_sheet = archiveSS.getSheetByName("voucher_statuses");

  var parent_data = parent_sheet.getDataRange().getValues();
  var child_items_data = child_items_sheet.getDataRange().getValues();
  var child_statuses_data = child_statuses_sheet.getDataRange().getValues();
  var proposal_data = proposal_sheet.getDataRange().getValues();

  if (parent_data.length <= 1) {
    Logger.log("no vouchers found to process.");
    return;
  }

  if (proposal_data.length <= 1) {
    Logger.log("no proposals found to process.");
    return;
  }

  // Build a list of active proposals

  var proposal_headers = proposal_data[0];
  var proposal_id_column_index = proposal_headers.indexOf("proposal_id");
  //var paid_column_index = proposal_headers.indexOf("paid");
  var paid_active_column_index = proposal_headers.indexOf("paid_active");
  var paid_archive_column_index = proposal_headers.indexOf("paid_archive");

  var proposal_row_map = new Map();
  for (var i = 1; i < proposal_data.length; i++) {
    var row = proposal_data[i];
    var raw_proposal_id = row[proposal_id_column_index];
    var proposal_id = String(raw_proposal_id || "").trim();
    if (proposal_id) {
      proposal_row_map.set(proposal_id, i);
    }
  }

  //Logger.log("nbr of proposals " + proposal_row_map.size);


  // Find the column index for "Status" (assuming headers are at 0-indexed, adjust based on your header row)

  var parent_headers = parent_data[0];
  var status_column_index = parent_headers.indexOf("status"); // Change to your exact status column name
  var voucher_id_column_index = parent_headers.indexOf("voucher_id"); // Change to your parent ID column name
  var changed_timestamp_column_index = parent_headers.indexOf("changed_timestamp");

  if (status_column_index === -1 || voucher_id_column_index === -1 || changed_timestamp_column_index === -1) {
    Logger.log("status or voucher_id or changed_timestamp not found.");
    return;
  }

  var parents_to_move = [];
  var parent_rows_to_delete = [];
  var parent_rows_to_archive = [];

  var now = new Date();
  var days_old = 1; // archive after 1 day(s)
  var archive_days_in_ms = days_old * 24 * 60 * 60 * 1000; // in milliseconds

  // 1. Identify completed parents older than archive days old

  for (var i = parent_data.length - 1; i >= 1; i--) {
    var row = parent_data[i];
    var status = row[status_column_index];
    var changed_timestamp_val = row[changed_timestamp_column_index];

    if (status && status.toString().trim().toLowerCase() === "completed" && changed_timestamp_val) {
      var compDate = new Date(changed_timestamp_val);

      // Ensure it's a valid date
      if (!isNaN(compDate.getTime())) {
        var timeDifference = now - compDate;
        if (timeDifference > archive_days_in_ms) {
          parents_to_move.push(row);
          parent_rows_to_delete.push(i + 1); // 1-indexed row number
          parent_rows_to_archive.push(row[voucher_id_column_index]);
        }
      }
    }
  }

  if (parents_to_move.length === 0) {
    Logger.log("No completed vouchers to archive.");
    return;
  }

  // 2. Identify associated child rows (assuming child sheet has a foreign key column matching parent ID)

  var child_item_headers = child_items_data[0];
  var child_items_voucher_id_column_index = child_item_headers.indexOf("voucher_id");
  var child_items_proposal_id_column_index = child_item_headers.indexOf("proposal_id");
  var child_items_no_vat_column_index = child_item_headers.indexOf("no_vat");
  var child_items_vip_column_index = child_item_headers.indexOf("vip");
  var child_items_vep_column_index = child_item_headers.indexOf("vep");

  var child_items_to_move = [];
  var child_items_to_delete = [];
  var totals_by_proposal = new Map();

  if (child_items_voucher_id_column_index !== -1) {
    for (var j = child_items_data.length - 1; j >= 1; j--) {

      var child_items_row = child_items_data[j];
      var child_items_voucher_id = child_items_row[child_items_voucher_id_column_index];

      var raw_child_items_no_vat = child_items_row[child_items_no_vat_column_index];
      var child_items_no_vat = Number(raw_child_items_no_vat || 0);

      var raw_child_items_vip = child_items_row[child_items_vip_column_index];
      var child_items_vip = Number(raw_child_items_vip || 0);

      var raw_child_items_vep = child_items_row[child_items_vep_column_index];
      var child_items_vep = Number(raw_child_items_vep || 0);

      if (parent_rows_to_archive.includes(child_items_voucher_id)) {
        child_items_to_move.push(child_items_row);
        child_items_to_delete.push(j + 1);

        var raw_child_items_proposal_id = child_items_row[child_items_proposal_id_column_index];
        var child_items_proposal_id = String(raw_child_items_proposal_id || "").trim();

        if (child_items_proposal_id) {
    	  var subtotal = (child_items_no_vat + child_items_vip + child_items_vep);
          totals_by_proposal.set(child_items_proposal_id,
            roundCurrency((totals_by_proposal.get(child_items_proposal_id) || 0) + subtotal));
        }
      }

    }
  }

  // 3. Update the physically stored Proposal paid values

  totals_by_proposal.forEach((archived_subtotal, proposal_id) => {
    const prm_index = proposal_row_map.get(proposal_id);
    if (prm_index !== undefined) {
      var row = proposal_data[prm_index];

      //var raw_paid = row[paid_column_index];
      //var paid = Number(raw_paid || 0);

      var raw_paid_active = row[paid_active_column_index];
      var paid_active = Number(raw_paid_active || 0);

      var raw_paid_archive = row[paid_archive_column_index];
      var paid_archive = Number(raw_paid_archive || 0);

	  var new_paid_active  = roundCurrency(paid_active  - archived_subtotal);
      var new_paid_archive = roundCurrency(paid_archive + archived_subtotal);
      //var new_paid         = roundCurrency(paid - archived_subtotal);

      proposal_sheet.getRange(prm_index + 1, paid_active_column_index + 1).setValue(new_paid_active);
      proposal_sheet.getRange(prm_index + 1, paid_archive_column_index + 1).setValue(new_paid_archive);
    }
  });

  // 4. Identify another associated child set of rows (assuming child sheet has a foreign key column matching parent ID)

  //var child_statuses_headers = child_statuses_data[0];
  //var child_statuses_voucher_id_column_index = child_statuses_headers.indexOf("voucher_id");

  //var child_statuses_to_move = [];
  //var child_statuses_rowsToDelete = [];

  //if (child_statuses_voucher_id_column_index !== -1) {
  //  for (var j = child_statuses_data.length - 1; j >= 1; j--) {

  //    var child_statuses_row = child_statuses_data[j];
  //   var child_statuses_voucher_id = child_statuses_row[child_statuses_voucher_id_column_index];

  //    if (parent_rows_to_archive.includes(child_statuses_voucher_id)) {
  //     child_statuses_to_move.push(child_statuses_row);
  //      child_statuses_rowsToDelete.push(j + 1);
  //    }
  //  }
  //}

  // 5. Append to Archive Sheets

  //parents_to_move.forEach(function(row) {
  //  archive_parent_sheet.appendRow(row);
  //});

  //if (child_items_to_move.length > 0) {
  //  child_items_to_move.forEach(function(row) {
  //    archive_child_items_sheet.appendRow(row);
  //  });
  //}

  //if (child_statuses_to_move.length > 0) {
  //  child_statuses_to_move.forEach(function(row) {
  //    archive_child_statuses_sheet.appendRow(row);
  //  });
  //}

  // 6. Delete from Active Sheets (Delete from bottom up to avoid shifting index issues)

  //child_statuses_rowsToDelete.sort(function(a, b) { return b - a; }).forEach(function(rowNum) {
  //  child_statuses_sheet.deleteRow(rowNum);
  //});

  //child_items_to_delete.sort(function(a, b) { return b - a; }).forEach(function(rowNum) {
  //  child_items_sheet.deleteRow(rowNum);
  //});

  //parent_rows_to_delete.sort(function(a, b) { return b - a; }).forEach(function(rowNum) {
  //  parent_sheet.deleteRow(rowNum);
  //});

  //Logger.log("Successfully archived " + parents_to_move.length + " vouchers, " + child_items_to_move.length + " voucher_items, and " + child_statuses_to_move.length + " voucher_statuses");
}


function roundCurrency(value) {
  const num = Number(value);
  if (!Number.isFinite(num)) return 0;
  return Math.round((num + Number.EPSILON) * 100) / 100;
}
