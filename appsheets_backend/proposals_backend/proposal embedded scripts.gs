
// ------------------------------------------------------------
//
//  Embedded Scripts is the working title given to any
//  Google App Scripts which are full integrated into 
//  the spreadsheet itself.  As Google does not have a 
//  naming-convention, one was invented.
//

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Test Tools')
    .addItem('1. Backup to Temp Tabs', 'backup_to_temp_tabs')
    .addItem('2. Restore from to Temp Tabs', 'restore_from_temp_tabs')
    .addItem('3. Generate 5 Rows Test Data', 'generate_test_data')
    .addToUi();
}

const TEST_TABS = ['proposals', 'proposal_statuses', 'proposal_attachments'];
const BACKUP_PREFIX = '_TestBackup_';

function backup_to_temp_tabs() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  TEST_TABS.forEach((name) => {
    const source = ss.getSheetByName(name);
    if (!source) throw new Error(`Missing sheet: ${name}`);

    const backupName = `${BACKUP_PREFIX}${name}`;
    const existing = ss.getSheetByName(backupName);
    if (existing) ss.deleteSheet(existing);

    const copy = source.copyTo(ss);
    copy.setName(backupName);
    //copy.hideSheet();
  });

  ss.toast('Created temporary backup tabs.');
}

function restore_from_temp_tabs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  TEST_TABS.forEach((name) => {
    const target = ss.getSheetByName(name);
    const backup = ss.getSheetByName(`${BACKUP_PREFIX}${name}`);
    if (!target || !backup) {
      throw new Error(`Missing target or backup tab for: ${name}`);
    }

    target.clearContents();
    const lastRow = backup.getLastRow();
    const lastCol = backup.getLastColumn();
    if (lastRow > 0 && lastCol > 0) {
      const data = backup.getRange(1, 1, lastRow, lastCol).getValues();
      target.getRange(1, 1, data.length, data[0].length).setValues(data);
    }
  });

  ss.toast('Restored sheets from temporary backup tabs.');
}

function generate_test_data() {
  const statuses = ['Draft', 'Rejected', 'In Progress', 'Completed', 'Pending Approval', 'Pending Completion'];
  const departments = ['Finance', 'Operations/Support'];
  const types = ['Fund Request', 'Reimbursement'];
  const emails = [ 'user1@gmail.com', 'leader1@gmail.com', 'admin1@gmail.com'];

  const numRows = 5;
  const rows = [];
  const rows_status = [];
  for (let i = 0; i < numRows; i++) {

    // proposals
    //

    // Generate an 8-character alphanumeric ID matching AppSheet's UNIQUEID() style
    const proposal_id = Math.random().toString(36).substring(2, 10).toUpperCase();
    const title = `Test Item ${i + 1}`;
    const status = statuses[Math.floor(Math.random() * statuses.length)];
    const cost = Math.floor(Math.random() * 500) + 10;
    const department = departments[Math.floor(Math.random() * departments.length)];
    const type = types[Math.floor(Math.random() * types.length)];
    const details = '';
    const details_view = '';
    const created_by = emails[Math.floor(Math.random() * emails.length)];
    const paid_active = 0.00
    const paid_archive = 0.00
    const gl_budget_code = `gl budget code ${i + 1}`;
    const bwp_output_code = ''
    const _input_status_comments = ''
    
    // Random date within the last 10 days
    const now = new Date().getTime();
    const ninetyDaysAgo = now - (10 * 24 * 60 * 60 * 1000);
    const created_timestamp = new Date(Math.floor(Math.random() * (now - ninetyDaysAgo + 1)) + ninetyDaysAgo);
    const changed_timestamp = new Date(Math.floor(Math.random() * (now - ninetyDaysAgo + 1)) + ninetyDaysAgo);

    rows.push([proposal_id, title, status, cost, paid_active, paid_archive, department, type, gl_budget_code, bwp_output_code, _input_status_comments, details, details_view, created_timestamp, created_by, changed_timestamp]);

    // proposal_statuses
    //

    const status_id = Math.random().toString(36).substring(2, 10).toUpperCase();
    let from_status = ''
    switch (status) {
      case 'Draft':
      from_status = 'In Progress'
      break;
      case 'Rejected':
      from_status = 'Pending Approval'
      break;
      case 'Pending Approval':
      from_status = 'In Progress'
      break;
      case 'In Progress':
      from_status = 'Pending Completion'
      break;
      case 'Pending Completion':
      from_status = 'Completed'
      break;
      case 'Completed':
      from_status = 'In Progress'
      break;
    }

    rows_status.push([status_id, proposal_id, from_status, status, created_by, created_timestamp ]);
  }

  // Batch write rows at once (fast)
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('proposals');
  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);

  const sheet_statuses = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('proposal_statuses');
  const startRow_statuses = sheet_statuses.getLastRow() + 1;
  sheet_statuses.getRange(startRow_statuses, 1, rows_status.length, rows_status[0].length).setValues(rows_status);
}
