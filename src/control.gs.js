// Runs when a checkbox is ticked on the CONTROL tab.
// Labels:
//   contains "no import"  -> runAllNoImport
//   contains "manual"     -> runManualUpdate
//   contains "gemini"     -> runAll
function onControlEdit(e) {
  if (!e || !e.range) return;

  var sheet = e.range.getSheet();
  if (sheet.getName() !== CONTROL_SHEET) return;
  if (e.range.getNumRows() !== 1 || e.range.getNumColumns() !== 1) return;

  var checked = false;
  try {
    checked = typeof e.range.isChecked === 'function' ? e.range.isChecked() : e.range.getValue() === true;
  } catch (ignore) {
    checked = e.range.getValue() === true || String(e.value || '').toUpperCase() === 'TRUE';
  }
  var rowNo = e.range.getRow();
  var labelForStop = String(sheet.getRange(rowNo, 1).getValue() || '').trim().toLowerCase();
  if (e.range.getColumn() === 2 && labelForStop === 'stop scanning') {
    var stopProps = PropertiesService.getScriptProperties();
    if (checked) {
      var stopMessage = stopScanningNow_();
      sheet.getRange(rowNo, 3).setValue(stopMessage);
    } else {
      stopProps.deleteProperty('SFA_STOP_SCAN_REQUESTED');
      sheet.getRange(rowNo, 3).setValue('Scanning enabled');
    }
    SpreadsheetApp.flush();
    return;
  }
  if (!checked) return;

  
  var lastCol = Math.max(sheet.getLastColumn(), 3);
  var row = sheet.getRange(rowNo, 1, 1, lastCol).getValues()[0];
  var label = String(row[0] || '').trim().toLowerCase();
  var statusCell = sheet.getRange(rowNo, 3);

  // CONTROL actions are checkbox-driven from column B only.
  if (e.range.getColumn() !== 2) return;

  var fn = null;
  if (/no ?import|without import/.test(label)) fn = runAllNoImport;
  else if (/build.*final.*point table|final.*point table/.test(label)) fn = runManualUpdate;
  else if (label.indexOf('manual') !== -1) fn = runManualUpdate;
  else if (label.indexOf('gemini') !== -1) fn = runAll;
  else if (/run match 1.*(drive|screenshot)|match 1.*scan/.test(label)) fn = runMatch1;
  else if (/run match 2.*(drive|screenshot)|match 2.*scan/.test(label)) fn = runMatch2;
  else if (/install.*drive.*auto.?scan/.test(label)) fn = installDriveWatchTrigger;
  else if (/scan new.*drive.*screenshot/.test(label)) fn = scanNewMatchScreenshots;

  if (!fn) {
    // Ignore decorative headings or legacy checkboxes; never write an error
    // into the user's CONTROL sheet for a row that is not an action.
    e.range.setValue(false);
    return;
  }

  var props = PropertiesService.getScriptProperties();
  props.setProperty('SFA_STATUS_CELL', JSON.stringify({
    sheet: sheet.getName(),
    row: rowNo,
    col: 3,
    t: new Date().getTime()
  }));

  function setStatus(t) {
    statusCell.setValue(String(t).slice(0, 200));
    SpreadsheetApp.flush();
  }

  setStatus('Running...');
  try {
    var msg = fn();
    setStatus(msg ? msg : 'Done');
  } catch (err) {
    setStatus('Error: ' + String(err.message || err).slice(0, 180));
  } finally {
    e.range.setValue(false);
  }
}

// Adds a NO IMPORT row directly under the Gemini workflow row.
function addNoImportRow() {
  var ss = SpreadsheetApp.openById(NEW_ID);
  var sheet = ss.getSheetByName(CONTROL_SHEET);
  if (!sheet) throw new Error('CONTROL tab not found.');

  var data = sheet.getDataRange().getValues();
  var srcRow = -1;
  var labelCol = -1;

  for (var r = 0; r < data.length; r++) {
    for (var c = 0; c < data[r].length; c++) {
      var v = data[r][c];
      if (typeof v === 'string' && /no ?import|without import/i.test(v)) {
        Logger.log('The NO IMPORT row already exists (row ' + (r + 1) + ').');
        return;
      }
      if (srcRow === -1 && typeof v === 'string' && /gemini/i.test(v)) {
        srcRow = r + 1;
        labelCol = c + 1;
      }
    }
  }

  if (srcRow === -1) {
    throw new Error('Could not find the "Gemini workflow" row on the CONTROL tab.');
  }

  var lastCol = sheet.getLastColumn();
  sheet.insertRowAfter(srcRow);
  sheet.getRange(srcRow, 1, 1, lastCol).copyTo(
    sheet.getRange(srcRow + 1, 1, 1, lastCol)
  );
  sheet.getRange(srcRow + 1, labelCol).setValue('Gemini workflow NO IMPORT');

  var newVals = sheet.getRange(srcRow + 1, 1, 1, lastCol).getValues()[0];
  for (var k = 0; k < newVals.length; k++) {
    var col = k + 1;
    var value = newVals[k];
    if (typeof value === 'boolean') {
      sheet.getRange(srcRow + 1, col).setValue(false);
    } else if (col !== labelCol && String(value || '').trim() !== '') {
      sheet.getRange(srcRow + 1, col).setValue('Ready');
    }
  }
  Logger.log('NO IMPORT row added under row ' + srcRow + '.');
}

// Run once to connect the CONTROL checkboxes to this script.
function installControlTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'onControlEdit') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('onControlEdit')
    .forSpreadsheet(NEW_ID)
    .onEdit()
    .create();
  Logger.log('Trigger installed.');
}


// Creates the CONTROL tab if it does not exist, then connects its checkboxes.
// Safe to run more than once: an existing CONTROL tab is never cleared or overwritten.
function setupControlSheet() {
  var ss = SpreadsheetApp.openById(NEW_ID);
  var sheet = ss.getSheetByName(CONTROL_SHEET);
  var created = false;

  if (!sheet) {
    sheet = ss.insertSheet(CONTROL_SHEET);
    created = true;
    var rows = [
      ['WORKFLOW', 'RUN', 'STATUS'],
      ['Gemini workflow', false, 'Ready'],
      ['Gemini workflow NO IMPORT', false, 'Ready'],
      ['Manual update', false, 'Ready']
    ];
    sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    sheet.getRange(2, 2, 3, 1).insertCheckboxes();
    sheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#202124').setFontColor('#ffffff');
    sheet.getRange(2, 1, 3, 3).setVerticalAlignment('middle');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 260);
    sheet.setColumnWidth(2, 80);
    sheet.setColumnWidth(3, 360);
    sheet.getRange(2, 2, 3, 1).setHorizontalAlignment('center');
    sheet.getRange(1, 1, 4, 3).setWrap(true);
  }

  ensureMatchScanControls_(sheet);
  installControlTrigger();
  var message = created
    ? 'CONTROL tab created and checkbox trigger installed.'
    : 'CONTROL tab already exists; its contents were left unchanged. Checkbox trigger installed.';
  Logger.log(message);
  try { ss.toast(message, 'SF ESPORTS ARENA', 8); } catch (e) {}
  return message;
}

// ----------------------------------------------------

// Adds separate Drive screenshot controls without disturbing existing rows.
function ensureMatchScanControls_(sheet) {
  // Remove the retired direct-upload section from the CONTROL tab.
  sheet.getRange('A6:C7').breakApart();
  sheet.getRange('A6:C7').clearContent().clearFormat();

  // Dedicated emergency stop checkbox. It stays checked until manually unticked.
  sheet.getRange('A8').setValue('STOP SCANNING');
  sheet.getRange('B8').insertCheckboxes();
  if (sheet.getRange('B8').getValue() !== true) sheet.getRange('B8').setValue(false);
  if (!String(sheet.getRange('C8').getValue() || '').trim()) sheet.getRange('C8').setValue('Scanning enabled');
  sheet.getRange('A8:C8').setVerticalAlignment('middle').setWrap(true);
  sheet.getRange('A8').setFontWeight('bold').setFontColor('#b00020');
  sheet.getRange('B8').setHorizontalAlignment('center');
  sheet.setRowHeight(8, 32);

  // Clear the stale message produced by the older handler in the user's sheet.
  var lastRow = sheet.getLastRow();
  if (lastRow > 0) {
    var statusValues = sheet.getRange(1, 3, lastRow, 1).getValues();
    statusValues.forEach(function(row, index) {
      if (String(row[0] || '').trim() === 'Unknown CONTROL row') {
        sheet.getRange(index + 1, 3).setValue('Ready');
      }
    });
  }

  var existing = sheet.getDataRange().getValues().map(function(row) {
    return String(row[0] || '').trim().toLowerCase();
  });
  var actions = [
    'Run Match 1 - Drive screenshots',
    'Run Match 2 - Drive screenshots',
    'Build final point table from MATCH INPUT',
    'Install 1-minute Drive auto-scan',
    'Scan new Drive screenshots now'
  ];
  var missing = actions.filter(function(label) {
    return existing.indexOf(label.toLowerCase()) === -1;
  });
  if (!missing.length) return;

  var start = Math.max(sheet.getLastRow() + 2, 17);
  sheet.getRange(start, 1, 1, 3).merge();
  sheet.getRange(start, 1).setValue('5. SEPARATE MATCH SCREENSHOT SCANNING');
  sheet.getRange(start, 1, 1, 3)
    .setFontWeight('bold').setBackground('#202124').setFontColor('#ffffff');

  var rows = missing.map(function(label) { return [label, false, 'Ready']; });
  sheet.getRange(start + 1, 1, rows.length, 3).setValues(rows);
  sheet.getRange(start + 1, 2, rows.length, 1).insertCheckboxes();
  sheet.getRange(start + 1, 1, rows.length, 3).setVerticalAlignment('middle').setWrap(true);
  sheet.getRange(start + 1, 2, rows.length, 1).setHorizontalAlignment('center');
  sheet.setColumnWidth(1, Math.max(sheet.getColumnWidth(1), 300));
  sheet.setColumnWidth(2, Math.max(sheet.getColumnWidth(2), 80));
  sheet.setColumnWidth(3, Math.max(sheet.getColumnWidth(3), 360));
}

// DRIVE AUTO-SCAN
// Polls Match 1 / Match 2 folders once per minute.
// AI reads the screenshots; MATCH INPUT and the sheet
// continue to own all team matching and point calculation.
// ----------------------------------------------------
var DRIVE_FILE_PREFIX_ = 'SFA_DRIVE_FILE_';

// Run this ONCE from the spreadsheet menu or Apps Script editor.
// Existing images are baselined so installation does not unexpectedly
// reprocess old tournament screenshots. Future uploads/edits are detected.
function installDriveWatchTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'scanNewMatchScreenshots') {
      ScriptApp.deleteTrigger(t);
    }
  });

  var props = PropertiesService.getScriptProperties();
  MATCH_FOLDER_IDS.forEach(function(folderId) {
    getScreenshotFiles(folderId).forEach(function(file) {
      var fileKey = DRIVE_FILE_PREFIX_ + file.getId();
      if (!props.getProperty(fileKey)) props.setProperty(fileKey, String(file.getLastUpdated().getTime()));
    });
  });

  props.setProperty('SFA_DRIVE_WATCH_INSTALLED', 'true');

  ScriptApp.newTrigger('scanNewMatchScreenshots')
    .timeBased()
    .everyMinutes(1)
    .create();

  var msg = 'Drive auto-scan installed (checks Match 1 / Match 2 every minute). Existing images were baselined; new or edited images will be processed automatically.';
  Logger.log(msg);
  try { SpreadsheetApp.getActiveSpreadsheet().toast(msg, 'SF ESPORTS ARENA', 8); } catch (e) {}
  return msg;
}

// Called by the one-minute trigger. If any image in a match folder is new
// or edited, the complete folder is re-read so overlapping screenshots are
// merged together instead of replacing one another with partial results.
function scanNewMatchScreenshots() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return 'Skipped: another script run is active.';

  try {
    var props = PropertiesService.getScriptProperties();
    if (props.getProperty('SFA_DRIVE_WATCH_INSTALLED') !== 'true') return 'Install the 1-minute Drive auto-scan first.';
    if (props.getProperty(JOB_KEY)) return 'Skipped: a screenshot job is already running.';

    var changedMatches = [];
    var currentIds = {};

    MATCH_FOLDER_IDS.forEach(function(folderId, index) {
      var changed = false;
      getScreenshotFiles(folderId).forEach(function(file) {
        var id = file.getId();
        var stamp = file.getLastUpdated().getTime();
        currentIds[id] = true;
        var saved = Number(props.getProperty(DRIVE_FILE_PREFIX_ + id) || 0);
        if (stamp > saved) changed = true;
      });
      if (changed) changedMatches.push(index + 1);
    });

    // Remove stale checkpoints for files no longer in either match folder.
    var allProps = props.getProperties();
    Object.keys(allProps).forEach(function(key) {
      if (key.indexOf(DRIVE_FILE_PREFIX_) === 0) {
        var id = key.substring(DRIVE_FILE_PREFIX_.length);
        if (!currentIds[id]) props.deleteProperty(key);
      }
    });

    if (!changedMatches.length) return 'No new or edited match screenshots.';

    var msg = startJob_(changedMatches, false, false);
    Logger.log('Automatic Drive scan started for match(es): ' + changedMatches.join(', '));
    return msg;
  } finally {
    lock.releaseLock();
  }
}

// Called only after the extracted rows have been saved into MATCH INPUT.
// Store the timestamp captured when the job started, not the current time;
// an upload made while the AI job is running will therefore be detected
// by the next poll.
function markDriveTasksProcessed_(tasks) {
  if (!tasks || !tasks.length) return;
  var props = PropertiesService.getScriptProperties();
  tasks.forEach(function(task) {
    if (!task || !task.id) return;
    var stamp = Number(task.updated || 0);
    if (!stamp) {
      try { stamp = DriveApp.getFileById(task.id).getLastUpdated().getTime(); } catch (e) {}
    }
    if (stamp) props.setProperty(DRIVE_FILE_PREFIX_ + task.id, String(stamp));
  });
}
