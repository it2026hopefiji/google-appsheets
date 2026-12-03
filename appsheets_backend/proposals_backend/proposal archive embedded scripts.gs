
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
