
// ------------------------------------------------------------
//
//  Embedded Scripts is the working title given to any
//  Google App Scripts which are full integrated into 
//  the spreadsheet itself.  As Google does not have a 
//  naming-convention, one was invented.
//

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Generate Test Data')
    .addItem('1. Backup to Temp Tabs', 'backup_to_temp_tabs')
    .addItem('2. Restore from to Temp Tabs', 'restore_from_temp_tabs')
    .addItem('3. Generate 10 Rows', 'generate_test_data')
    .addToUi();
}

const TEST_TABS = ['vouchers', 'voucher_items', 'voucher_statuses'];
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
  const statuses = ['Draft', 'Rejected', 'Pending Approval', 'Pending Authorization', 'Completed'];
  const emails = [ 'admin1@gmail.com', 'admin2@gmail.com'];
  const proposals = [ 'EF3AAEE5', 'EF3AAEE3', '8A8C7FCC'];

  const numRows = 5;
  const rows = [];
  const rows_items = [];
  const rows_status = [];
  for (let i = 0; i < numRows; i++) {

    // Generate an 8-character alphanumeric ID matching AppSheet's UNIQUEID() style
    const voucher_id = Math.random().toString(36).substring(2, 10).toUpperCase();
    const title = `Test Item ${i + 1}`;
    const status = statuses[Math.floor(Math.random() * statuses.length)];
    const created_by = emails[Math.floor(Math.random() * emails.length)];
    
    // Random date within the last 10 days
    const now = new Date().getTime();
    const ninetyDaysAgo = now - (10 * 24 * 60 * 60 * 1000);
    const created_timestamp = new Date(Math.floor(Math.random() * (now - ninetyDaysAgo + 1)) + ninetyDaysAgo);
    const changed_timestamp = new Date(Math.floor(Math.random() * (now - ninetyDaysAgo + 1)) + ninetyDaysAgo);

    rows.push([voucher_id, title, status, created_by, created_timestamp, changed_timestamp]);

    // Generate an 8-character alphanumeric ID matching AppSheet's UNIQUEID() style
    const voucher_item_id = Math.random().toString(36).substring(2, 10).toUpperCase();
    const proposal_id = proposals[Math.floor(Math.random() * proposals.length)];
    const no_vat = Math.floor(Math.random() * 100001) / 100
    const vip = Math.floor(Math.random() * 100001) / 100
    const vep = Math.floor(Math.random() * 100001) / 100

    rows_items.push([voucher_item_id, voucher_id, proposal_id, no_vat, vip, vep, created_timestamp, changed_timestamp]);

    // voucher_statuses
    //

    const status_id = Math.random().toString(36).substring(2, 10).toUpperCase();
    let from_status = ''
    switch (status) {
      case 'Draft':
      from_status = 'Completed'
      break;
      case 'Rejected':
      from_status = 'Pending Approval'
      break;
      case 'Pending Approval':
      from_status = 'Draft'
      break;
      case 'Pending Authorization':
      from_status = 'Pending Approval'
      break;
      case 'Completed':
      from_status = 'Pending Authorization'
      break;
    }

    rows_status.push([status_id, voucher_id, from_status, status, created_by, created_timestamp ]);
  }

  // Batch write rows at once (fast)
  let sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('vouchers');
  let startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);

  if (rows_items.length > 0) {
    sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('voucher_items');
    startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rows_items.length, rows_items[0].length).setValues(rows_items);
  }

  if (rows_status.length > 0) {
    sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('voucher_statuses');
    startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rows_status.length, rows_status[0].length).setValues(rows_status);
  }

}
