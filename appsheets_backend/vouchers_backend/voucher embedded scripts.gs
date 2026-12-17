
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
    .addItem('3. Generate 5 Rows', 'generate_test_data')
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
  const statuses = ['Draft', 'Rejected', 'Pending Approval', 'Pending Authorization', 'Authorized', 'Paid'];
  const emails = [ 'admin1@gmail.com', 'admin2@gmail.com'];
  const proposals = [ 'P2612-EF3AAEE5', 'P2612-EF3AAEE3', 'P2612-3C9C9AE8'];
  const gl_codes = [ 'gl code 123', 'gl code ABC', 'gl code DEF-789'];
  const bank_account_ids = [ 'FFAD5B88', 'AB34FGE8', 'DF22FBAC'];
  const payment_method_ids = [ '1B34FGE8', 'C7549A4', 'F11EA0A', 'DF289B4'];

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
    const gl_code = gl_codes[Math.floor(Math.random() * gl_codes.length)];
    const bank_account_id = bank_account_ids[Math.floor(Math.random() * bank_account_ids.length)];
    const payee = `Payee Name ${i + 1}`;
    const payment_method_id = payment_method_ids[Math.floor(Math.random() * payment_method_ids.length)];
    const payment_reference = `pay-ref ${i + 1}`;
    const _input_status_comments = ''
    
    // Random date within the last 10 days
    const now = new Date().getTime();
    const ninetyDaysAgo = now - (10 * 24 * 60 * 60 * 1000);
    const created_timestamp = new Date(Math.floor(Math.random() * (now - ninetyDaysAgo + 1)) + ninetyDaysAgo);
    const changed_timestamp = new Date(Math.floor(Math.random() * (now - ninetyDaysAgo + 1)) + ninetyDaysAgo);

    rows.push([voucher_id, title, status, bank_account_id, payee, payment_method_id, payment_reference, _input_status_comments, created_by, created_timestamp, changed_timestamp]);


    // voucher_items (expenditures)
    //
    
    const voucher_item_id = Math.random().toString(36).substring(2, 10).toUpperCase();
    const proposal_id = proposals[Math.floor(Math.random() * proposals.length)];
    const no_vat = Math.floor(Math.random() * 100001) / 100
    const vip = Math.floor(Math.random() * 100001) / 100
    const vep = Math.floor(Math.random() * 100001) / 100

    rows_items.push([voucher_item_id, voucher_id, proposal_id, no_vat, vip, vep, gl_code, created_timestamp, changed_timestamp]);

    // voucher_statuses
    //

    const status_id = Math.random().toString(36).substring(2, 10).toUpperCase();
    let from_status = ''
    switch (status) {
      case 'Draft':
      from_status = 'Paid'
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
      case 'Authorized':
      from_status = 'Pending Authorization'
      break;
      case 'Paid':
      from_status = 'Authorized'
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
