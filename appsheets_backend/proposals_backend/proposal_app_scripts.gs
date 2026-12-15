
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
function archive_completed_proposals(activeSpreadsheetId, archiveSpreadsheetId) {
//
//
//  MOTIVIATION: This functionality is necessary as a proper
//  database to store data is not available and thus forces the
//  use of archiving to another set of spreadsheets to keep the
//  apps responsive.
//
// ------------------------------------------------------------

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
function create_google_doc_from_template(proposal_id, templateDocId, targetFolderId) {
//
//
//   Create a new Google Doc and return its URL to be used to
//   store and edit a proposals' details.
//
// ------------------------------------------------------------

  // 1. Make a copy of the template document into a subfolder and determine which subfolder to target

  var templateFile = DriveApp.getFileById(templateDocId);
  const today = new Date();
  const year = today.getFullYear();
  const month = String(today.getMonth() + 1).padStart(2, '0');
  const folderName = `${year}-${month}`;
  const folder = create_google_drive_folder_if_not_exists(folderName, targetFolderId)
  var newDocFile = templateFile.makeCopy(proposal_id, folder);

  // 2. Set permissions

  newDocFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT)

  // 3. Open the new document

  var doc = DocumentApp.openById(newDocFile.getId());
  var body = doc.getBody();
  body.replaceText("proposal_id", proposal_id);
  doc.saveAndClose();

  // 4. Return the editable URL of the newly created document

  return newDocFile.getUrl();
}

// ------------------------------------------------------------
//
function delete_google_doc_by_url(docUrl) {
//
//
//   Destroy a Google Doc by its URL.
//
// ------------------------------------------------------------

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
function create_google_drive_folder_if_not_exists(folderName, parentFolderId) {
//
//
//   This is a utility which creates a folder, if necessary.
//
// ------------------------------------------------------------

  const parentFolder = DriveApp.getFolderById(parentFolderId);
  const folders = parentFolder.getFoldersByName(folderName);

  // Uses a ternary operator to return the existing folder or create a new one
  return folders.hasNext() ? folders.next() : parentFolder.createFolder(folderName);
}

// ------------------------------------------------------------
//
function delete_file_by_path(filePath, fileFolder) {
//
//
//   This is a utility which deletes a file by path rather than URL
//
// ------------------------------------------------------------

if (!filePath || typeof filePath !== 'string' || filePath.trim() === "") {
    Logger.log("Invalid or empty filePath provided.");
    return;
  }

  if (!fileFolder || typeof fileFolder !== 'string' || fileFolder.trim() === "") {
    Logger.log("Invalid or empty fileFolder provided.");
    return;
  }

  // Clean leading/trailing slashes
  filePath = filePath.replace(/^\/+|\/+$/g, '');
  var pathParts = filePath.split('/');
  var fileName = pathParts.pop(); // The final part is the file name

  // Navigate down the folder hierarchy
  const currentFolder = get_folder_by_path(fileFolder);

  for (var i = 0; i < pathParts.length; i++) {
    var folderName = pathParts[i];
    var subFolders = currentFolder.getFoldersByName(folderName);

    if (subFolders.hasNext()) {
      currentFolder = subFolders.next();
    } else {
      Logger.log("Folder not found in path: " + folderName);
      return;
    }
  }

  // Find and delete the file inside the target folder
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
function get_folder_by_path(pathStr, startFolder = DriveApp.getRootFolder()) {
//
//  Attempt to traverse a path from the root of a Google Drive
//  and return the folder-name.
//
// ------------------------------------------------------------

  if (typeof pathStr !== 'string' || !pathStr.trim()) {
    throw new Error('Folder path must be a non-empty string.');
  }

  const segments = pathStr
    .split('/')
    .map(segment => segment.trim())
    .filter(segment => segment.length > 0);

  let currentFolder = startFolder;

  for (const folderName of segments) {
    const folders = currentFolder.getFoldersByName(folderName);
    if (!folders.hasNext()) {
      throw new Error(`Folder "${folderName}" not found while traversing path "${pathStr}".`);
    }

    currentFolder = folders.next();
  }

  return currentFolder;
}

// ------------------------------------------------------------
//
function create_pdf_file_from_google_doc(docUrl) {
//
//  Create an (Adobe) .PDF file from a Google Doc
//
// ------------------------------------------------------------

  if (!docUrl)
    return '';

  // 1. Extract the Google Doc ID from the URL

  const idMatch = docUrl.toString().match(/[-\w]{25,}/);
  if (!idMatch) {
    throw new Error('Invalid Google Doc URL: ' + docUrl);
  }

  const docFile = DriveApp.getFileById(idMatch);

  // 2. Find the folder(s) containing the Google Doc

  const parents = docFile.getParents();
  const destinationFolder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();

  // 3. Render as PDF and save to that same folder

  const pdfBlob = docFile.getAs('application/pdf');
  pdfBlob.setName(docFile.getName() + '.pdf');
  const savedPdf = destinationFolder.createFile(pdfBlob);

  // 4. Set permissions

  savedPdf.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT)

  // 5. Return the new PDF URL directly to AppSheet

  return savedPdf.getUrl();
}
