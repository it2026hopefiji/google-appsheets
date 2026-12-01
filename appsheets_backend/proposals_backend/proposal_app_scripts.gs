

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
//  MOTIVIATION: This functionality is necessary as a proper
//  database to store data is not available and thus forces the
//  use of archiving to another set of spreadsheets to keep the
//  apps responsive.
//
//

function archiveCompletedRows(activeSpreadsheetId, archiveSpreadsheetId) {

  const lock = LockService.getScriptLock();

  // Wait up to 30 seconds (30,000 ms) for another run to finish
  if (!lock.tryLock(30000)) {
    Logger.log("Another process is already running. Exiting.");
    return;
  }
  
  try {
    
    var activeSS = SpreadsheetApp.openById(activeSpreadsheetId);
    var archiveSS = SpreadsheetApp.openById(archiveSpreadsheetId);

    var parent_sheet = activeSS.getSheetByName("proposals");
    var child_attachments_sheet = activeSS.getSheetByName("proposal_attachments");
    var child_statuses_sheet = activeSS.getSheetByName("proposal_statuses");

    var archive_parent_sheet = archiveSS.getSheetByName("proposals");
    var archive_child_attachments_sheet = archiveSS.getSheetByName("proposal_attachments");
    var archive_child_statuses_sheet = archiveSS.getSheetByName("proposal_statuses");

    var parent_data = parent_sheet.getDataRange().getValues();
    var child_attachments_data = child_attachments_sheet.getDataRange().getValues();
    var child_statuses_data = child_statuses_sheet.getDataRange().getValues();

    // Find the column index for "Status" (assuming headers are at 0-indexed, adjust based on your header row)

    var parent_headers = parent_data[0];
    var status_column_index = parent_headers.indexOf("status");
    var proposal_id_column_index = parent_headers.indexOf("proposal_id");
    var changed_timestamp_column_index = parent_headers.indexOf("changed_timestamp");

    if (status_column_index === -1 || proposal_id_column_index === -1 || changed_timestamp_column_index === -1) {
      Logger.log("status or proposal_id or changed_timestamp column not found.");
      return;
    }

    var parents_to_move = [];
    var parent_rows_to_delete = [];
    var parent_rows_to_archive = [];

    var now = new Date();
    var days_old = 8; // archive after 8 day(s)
    var archive_days_in_ms = days_old * 24 * 60 * 60 * 1000; // in milliseconds

    // 1. Identify completed parents older than archive days old

    for (var i = parent_data.length - 1; i >= 1; i--) {
      var row = parent_data[i];
      var status = row[status_column_index];
      var changed_timestamp_val = row[changed_timestamp_column_index];

      if (status && status.toString().trim().toLowerCase() === "completed" && changed_timestamp_val) {
        var changed_timestamp = new Date(changed_timestamp_val);

        // Ensure it's a valid date
        if (!isNaN(changed_timestamp.getTime())) {
          var timeDifference = now - changed_timestamp;
          if (timeDifference > archive_days_in_ms) {
            parents_to_move.push(row);
            parent_rows_to_delete.push(i + 1); // 1-indexed row number
            parent_rows_to_archive.push(row[proposal_id_column_index]);
          }
        }
      }
    }

    if (parents_to_move.length === 0) {
      Logger.log("No completed propsals to archive.");
      return;
    }

    // 2. Identify associated child rows (assuming child sheet has a foreign key column matching parent ID)

    var child_attachments_headers = child_attachments_data[0];
    var child_attachments_proposal_id_column_index = child_attachments_headers.indexOf("proposal_id");

    var child_attachments_to_move = [];
    var child_attachments_to_delete = [];

    if (child_attachments_proposal_id_column_index !== -1) {
      for (var j = child_attachments_data.length - 1; j >= 1; j--) {
        var child_attachments_row = child_attachments_data[j];
        var child_attachments_proposal_id = child_attachments_row[child_attachments_proposal_id_column_index];

        if (parent_rows_to_archive.includes(child_attachments_proposal_id)) {
          child_attachments_to_move.push(child_attachments_row);
          child_attachments_to_delete.push(j + 1);
        }
      }
    }

    // 3. Identify another associated child set of rows (assuming child sheet has a foreign key column matching parent ID)

    var child_statuses_headers = child_statuses_data[0];
    var child_statuses_proposal_id_column_index = child_statuses_headers.indexOf("proposal_id");

    var child_statuses_to_move = [];
    var child_statuses_rowsToDelete = [];

    if (child_statuses_proposal_id_column_index !== -1) {
      for (var j = child_statuses_data.length - 1; j >= 1; j--) {
        var child_statuses_row = child_statuses_data[j];
        var child_statuses_proposal_id = child_statuses_row[child_statuses_proposal_id_column_index];

        if (parent_rows_to_archive.includes(child_statuses_proposal_id)) {
          child_statuses_to_move.push(child_statuses_row);
          child_statuses_rowsToDelete.push(j + 1);
        }
      }
    }

    // 4. Append to Archive Sheets

    parents_to_move.forEach(function (row) {
      archive_parent_sheet.appendRow(row);
    });

    if (child_attachments_to_move.length > 0) {
      child_attachments_to_move.forEach(function (row) {
        archive_child_attachments_sheet.appendRow(row);
      });
    }

    if (child_statuses_to_move.length > 0) {
      child_statuses_to_move.forEach(function (row) {
        archive_child_statuses_sheet.appendRow(row);
      });
    }

    // 5. Delete from Active Sheets (Delete from bottom up to avoid shifting index issues)

    child_statuses_rowsToDelete.sort(function (a, b) {
      return b - a;
    }).forEach(function (rowNum) {
      child_statuses_sheet.deleteRow(rowNum);
    });

    child_attachments_to_delete.sort(function (a, b) {
      return b - a;
    }).forEach(function (rowNum) {
      child_attachments_sheet.deleteRow(rowNum);
    });

    parent_rows_to_delete.sort(function (a, b) {
      return b - a;
    }).forEach(function (rowNum) {
      parent_sheet.deleteRow(rowNum);
    });

    Logger.log(
      `Successfully archived ${parents_to_move.length} proposals, ` + 
      `${child_attachments_to_move.length} proposal_attachments, and ` + 
      `${child_statuses_to_move.length} proposal_statuses`);

    SpreadsheetApp.flush(); // Push pending edits before releasing the lock
    
  } finally {
    lock.releaseLock();
  }   

}


// ------------------------------------------------------------
//
// Create a new Google Doc and return its URL to be used to
// store and edit a proposals' details.
//

function createDocFromTemplate(proposal_id, templateDocId, targetFolderId) {

  // 1. Make a copy of the template document into a subfolder and determine which subfolder to target
  var templateFile = DriveApp.getFileById(templateDocId);
  const today = new Date();
  const year = today.getFullYear();
  const month = String(today.getMonth() + 1).padStart(2, '0');
  const folderName = `${year}-${month}`;
  const folder = createSubfolderIfNotExists(folderName, targetFolderId)
    var newDocFile = templateFile.makeCopy(proposal_id, folder);

  // 2. Open the new document
  var doc = DocumentApp.openById(newDocFile.getId());
  var body = doc.getBody();
  body.replaceText("proposal_id", proposal_id);
  doc.saveAndClose();

  // 3. Return the editable URL of the newly created document
  return newDocFile.getUrl();
}


// ------------------------------------------------------------
//
// Destroy a Google Doc by its URL.
//

function deleteDocByUrl(docUrl) {
  if (!docUrl)
    return;

  // Extract the file ID from the Google Doc URL
  var match = docUrl.match(/[-\w]{25,}/);
  if (match && match[0]) {
    var fileId = match[0];
    try {
      var file = DriveApp.getFileById(fileId);
      file.setTrashed(true); // Moves the file to Google Drive Trash
    } catch (e) {
      Logger.log("Error deleting file: " + e.toString());
    }
  }
}


// ------------------------------------------------------------
//
// Utility function to create a folder, if necessary
//

function createSubfolderIfNotExists(folderName, parentFolderId) {

  const parentFolder = DriveApp.getFolderById(parentFolderId);
  const folders = parentFolder.getFoldersByName(folderName);

  // Uses a ternary operator to return the existing folder or create a new one
  return folders.hasNext() ? folders.next() : parentFolder.createFolder(folderName);
}


// ------------------------------------------------------------
//
// Utility function to delete a file by path rather than URL
//

function deleteFileByPath(filePath) {
  if (!filePath || typeof filePath !== 'string' || filePath.trim() === "") {
    Logger.log("Invalid or empty file path provided.");
    return;
  }

  // Clean leading/trailing slashes
  filePath = filePath.replace(/^\/+|\/+$/g, '');
  var pathParts = filePath.split('/');
  var fileName = pathParts.pop(); // The final part is the file name

  // Start searching from the root Drive folder
  // (If your app folder is nested, you can replace getRootFolder() with getFoldersByName('appsheet').next()...)
  //var currentFolder = DriveApp.getRootFolder();
  var currentFolder = DriveApp.getFoldersByName("appsheets_backend").next().getFoldersByName("proposals_backend").next();

  // Navigate down the folder hierarchy
  for (var i = 0; i < pathParts.length; i++) {
    var folderName = pathParts[i];
    var subFolders = currentFolder.getFoldersByName(folderName);

    if (subFolders.hasNext()) {
      currentFolder = subFolders.next();
    } else {
      Logger.log("Folder not found in path: " + folderName);
      return; // Exit if the folder path doesn't exist
    }
  }

  // Find and trash the file inside the target folder
  var files = currentFolder.getFilesByName(fileName);
  var deletedCount = 0;

  while (files.hasNext()) {
    var file = files.next();
    file.setTrashed(true);
    deletedCount++;
    Logger.log("Successfully moved file to trash: " + filePath);
  }

  if (deletedCount === 0) {
    Logger.log("File not found: " + fileName);
  }
}


// ------------------------------------------------------------
//
// Create a PDF file from a Google Doc
//

function convertDocUrlToPdf(docUrl) {

  if (!docUrl)
    return '';

  // Extract the Google Doc ID from the URL
  const idMatch = docUrl.toString().match(/[-\w]{25,}/);
  if (!idMatch) {
    throw new Error('Invalid Google Doc URL: ' + docUrl);
  }

  const docFile = DriveApp.getFileById(idMatch);

  // Find the folder(s) containing the Google Doc
  const parents = docFile.getParents();
  const destinationFolder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();

  // Render as PDF and save to that same folder
  const pdfBlob = docFile.getAs('application/pdf');
  pdfBlob.setName(docFile.getName() + '.pdf');
  const savedPdf = destinationFolder.createFile(pdfBlob);

  // Return the new PDF URL directly to AppSheet
  return savedPdf.getUrl();
}
