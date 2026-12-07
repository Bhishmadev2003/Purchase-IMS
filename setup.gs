/**
 * ONE-CLICK SETUP + SYNC for the IMS Purchase Approval Tracker.
 *
 * After pasting Approval_Code.gs, ApprovalIndex.html, and this file into your
 * Apps Script project:
 *   1. Open the bound Google Sheet.
 *   2. Refresh the page — a new menu "IMS Approval Tracker" appears.
 *   3. Click "IMS Approval Tracker" -> "Run Setup".
 *   4. Go to the "People" tab and fill in the Email column (names pre-filled).
 *   5. Go to the "Material Quantity Master" tab and paste in your BOQ/quantity data
 *      (Material Status, Construction Type, Block, LOT, Material Name,
 *      Total Qty (Fixed), Remaining, Project).
 *   6. Deploy -> New deployment -> Web app, and share the URL.
 *
 * LATER, whenever you edit Approval_Code.gs (new stage, new project, new extra
 * field): just click "IMS Approval Tracker" -> "Sync Sheet Structure" again.
 * It only APPENDS whatever is new — existing columns, rows, and data are never
 * touched, moved, or overwritten. Safe to click as many times as you like.
 *
 * If you want the Approval Tracker sheet's COLUMN ORDER to actually match the
 * app's field order (not just have new columns appended at the right edge),
 * run "IMS Approval Tracker" -> "Reorder Tracker Columns to Match App Order".
 * This physically rearranges every column by matching header name, then copies
 * all your data across — nothing is lost, but any external formula/reference
 * that points at a specific column LETTER (e.g. ='Approval Tracker'!CL2) will
 * break and need updating, since the letters themselves change. References by
 * header name (e.g. via this app's own code) are unaffected.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('IMS Approval Tracker')
    .addItem('Run Setup', 'imsApprovalRunSetup')
    .addItem('Sync Sheet Structure (adds only what\'s new)', 'imsApprovalSyncStructure')
    .addItem('Reorder Tracker Columns to Match App Order', 'imsApprovalReorderTrackerColumnsMenu')
    .addSeparator()
    .addItem('Read Me / Setup Instructions', 'imsApprovalShowReadMe')
    .addToUi();
}

function imsApprovalRunSetup() {
  imsApprovalSyncStructure_(true);
}

/** Menu-bound wrapper that always shows the confirmation alert. */
function imsApprovalSyncStructure() {
  imsApprovalSyncStructure_(false);
}

/**
 * Does the actual work for both "Run Setup" (first time) and "Sync Sheet Structure"
 * (every time after). Both call the exact same additive-only sync — there is no
 * separate destructive path, so it's always safe to re-run.
 */
function imsApprovalSyncStructure_(isFirstRun) {
  var ss = imsApprovalGetSs_();

  var configSheet = imsApprovalEnsureConfigSheet_(); // creates + syncs Stage Config
  imsApprovalFormatConfigSheet_(configSheet);

  var accessSheet = imsApprovalEnsureAccessSheet_(); // creates + syncs shared access permissions
  imsApprovalFormatAccessSheet_(accessSheet);

  var peopleSheet = imsApprovalEnsurePeopleSheet_(); // creates + syncs People
  imsApprovalFormatPeopleSheet_(peopleSheet);

  var vendorSheet = imsApprovalEnsureVendorSheet_();
  var materialSheet = imsApprovalEnsureMaterialSheet_();

  var qtySheet = imsApprovalEnsureQtyMasterSheet_(); // creates Material Quantity Master (empty — you paste your data in)
  imsApprovalFormatQtyMasterSheet_(qtySheet);

  var trackerSheet = imsApprovalEnsureTrackerSheet_();
  imsApprovalGetColumnMap_(trackerSheet); // appends any missing columns by header name, in IMSAPPROVAL_BASE_HEADERS / stage order
  imsApprovalFormatTrackerSheet_(trackerSheet);

  imsApprovalEnsureReadMeSheet_(ss);

  if (isFirstRun) {
    ss.setActiveSheet(ss.getSheetByName('Read Me'));
    ss.moveActiveSheet(1);
    ss.setActiveSheet(configSheet);
    ss.moveActiveSheet(2);
    ss.setActiveSheet(accessSheet);
    ss.moveActiveSheet(3);
    ss.setActiveSheet(peopleSheet);
    ss.moveActiveSheet(4);
    ss.setActiveSheet(qtySheet);
    ss.moveActiveSheet(5);
    ss.setActiveSheet(trackerSheet);
    ss.moveActiveSheet(6);

    SpreadsheetApp.getUi().alert(
      'Setup complete.\n\n' +
      '1. Open the "People" tab and fill in the Email column for every name (pre-filled from your approval grid).\n' +
      '2. Check the "Stage Config" tab — approvers are pre-filled per project. Edit any cell to reassign the shown approver.\n' +
      '3. Check the "Access Control" tab — Access Type, Project, and Names / Emails can all hold comma-separated values. ' +
      'Stage Key is only for Backup Approver rows; leave it blank for New Entry / Cancel.\n' +
      '4. Open the "Material Quantity Master" tab and paste in your BOQ/quantity data (Material Status, ' +
      'Construction Type, Block, LOT, Material Name, Total Qty (Fixed), Remaining, Project). New Entry ' +
      'submissions match against this by Project + Construction Type + Block + LOT + Material Name and ' +
      'subtract the submitted quantity from Remaining right away.\n' +
      '5. Deploy this script as a Web App (Deploy > New deployment > Web app), execute as "User accessing the web app" ' +
      'or "Me" per your existing deployment, access within your domain.\n' +
      '6. Share the deployed URL.\n\n' +
      'Later, after editing the code (new stage/project/field), just run "Sync Sheet Structure" again — it only adds what\'s new.'
    );
  } else {
    SpreadsheetApp.getUi().alert(
      'Sync complete. Any new stages, projects, or fields defined in the code have been added as new rows/columns. ' +
      'Nothing that already existed was changed.'
    );
  }
}

function imsApprovalFormatConfigSheet_(sheet) {
  var lastCol = sheet.getLastColumn();
  sheet.setColumnWidth(1, 90);
  sheet.setColumnWidth(2, 130);
  sheet.setColumnWidth(3, 190);
  for (var c = 4; c <= lastCol; c++) {
    sheet.setColumnWidth(c, 170);
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return;

  sheet.getRange(1, 1, 1, lastCol).setBackground('#1e3f73').setFontColor('#ffffff').setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(3);

  if (lastRow > 1 && lastCol > 0) {
    sheet.getRange(2, 1, lastRow - 1, lastCol)
      .setBorder(true, true, true, true, true, true, '#e0e4e9', SpreadsheetApp.BorderStyle.SOLID);
  }
}

function imsApprovalFormatAccessSheet_(sheet) {
  var lastRow = Math.max(sheet.getLastRow(), 2);
  var width = IMSAPPROVAL_ACCESS_HEADERS.length;

  sheet.setColumnWidth(1, 240);
  sheet.setColumnWidth(2, 360);
  sheet.setColumnWidth(3, 240);
  sheet.setColumnWidth(4, 190);
  sheet.setColumnWidth(5, 340);

  sheet.getRange(1, 1, 1, width).setBackground('#1e3f73').setFontColor('#ffffff').setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);

  // This sheet intentionally uses comma-separated free text instead of dropdowns.
  // Clearing validations removes old dropdown arrows if the sheet was created by
  // an earlier version.
  sheet.getRange(2, 1, Math.max(sheet.getMaxRows() - 1, 1), width).clearDataValidations();
  sheet.getRange(2, 5, lastRow - 1, 1).setBackground('#fffde7');
  sheet.getRange(1, 1, lastRow, width)
    .setBorder(true, true, true, true, true, true, '#e0e4e9', SpreadsheetApp.BorderStyle.SOLID);
}

function imsApprovalFormatPeopleSheet_(sheet) {
  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(2, 260);
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return;
  sheet.getRange(1, 1, 1, 2).setBackground('#1e3f73').setFontColor('#ffffff').setFontWeight('bold');
  sheet.setFrozenRows(1);
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 2).setBorder(true, true, true, true, true, true, '#e0e4e9', SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange(2, 2, lastRow - 1, 1).setBackground('#fffde7'); // Email is the editable column
  }
}

/**
 * Formats the Material Quantity Master tab. This sheet is intentionally left
 * data-empty by setup — you paste/import your own BOQ data into it. Columns:
 * Material Status, Construction Type, Block, LOT, Material Name,
 * Total Qty (Fixed), Remaining, Project.
 */
function imsApprovalFormatQtyMasterSheet_(sheet) {
  sheet.setColumnWidth(1, 120); // Material Status
  sheet.setColumnWidth(2, 200); // Construction Type
  sheet.setColumnWidth(3, 110); // Block
  sheet.setColumnWidth(4, 130); // LOT
  sheet.setColumnWidth(5, 240); // Material Name
  sheet.setColumnWidth(6, 130); // Total Qty (Fixed)
  sheet.setColumnWidth(7, 110); // Remaining
  sheet.setColumnWidth(8, 170); // Project

  sheet.getRange(1, 1, 1, IMSAPPROVAL_QTY_HEADERS.length).setBackground('#1e3f73').setFontColor('#ffffff').setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(5);

  var maxDataRows = 20000; // this tab tends to hold large BOQ imports
  sheet.getRange(2, 6, maxDataRows, 1).setNumberFormat('#,##0.###'); // Total Qty (Fixed)
  sheet.getRange(2, 7, maxDataRows, 1).setNumberFormat('#,##0.###'); // Remaining

  var projectRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(IMSAPPROVAL_PROJECTS, true).setAllowInvalid(true).build();
  sheet.getRange(2, 8, maxDataRows, 1).setDataValidation(projectRule);
}

function imsApprovalFormatTrackerSheet_(sheet) {
  var colMap = imsApprovalGetColumnMap_(sheet);
  var headerRange = sheet.getRange(1, 1, 1, colMap.totalCols);
  headerRange.setBackground('#1e3f73').setFontColor('#ffffff').setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(14); // all base request-entry columns stay visible while scrolling through stages

  // Color each stage's header columns differently (base/request-entry columns stay navy)
  // so it's obvious at a glance where one stage's columns end and the next begins while
  // scrolling through a wide sheet. One color per stage, cycling through the palette below;
  // written as a single setBackgrounds() call to keep this fast.
  var STAGE_HEADER_COLORS = [
    '#2563eb', '#7c3aed', '#059669', '#d97706', '#dc2626', '#0891b2',
    '#4338ca', '#be185d', '#65a30d', '#ea580c', '#0d9488', '#7e22ce'
  ];
  var headerColors = new Array(colMap.totalCols).fill('#1e3f73');
  IMSAPPROVAL_STAGE_DEFS.forEach(function (stage, idx) {
    var color = STAGE_HEADER_COLORS[idx % STAGE_HEADER_COLORS.length];
    var cols = colMap.stages[stage.key];
    if (!cols) return;
    IMSAPPROVAL_STAGE_SUBCOLS.forEach(function (sub) {
      var key = sub === 'Approver' ? 'approver' : sub === 'Approved By' ? 'approvedBy' : sub.split(' ')[0].toLowerCase();
      if (cols[key]) headerColors[cols[key] - 1] = color;
    });
    (stage.extra || []).forEach(function (ex) {
      if (cols[ex.key]) headerColors[cols[ex.key] - 1] = color;
    });
  });
  sheet.getRange(1, 1, 1, colMap.totalCols).setBackgrounds([headerColors]);

  sheet.setColumnWidth(colMap.base['Sr No'], 60);
  sheet.setColumnWidth(colMap.base['Project'], 160);
  sheet.setColumnWidth(colMap.base['Planned'], 100);
  sheet.setColumnWidth(colMap.base['Construction Type'], 170);
  sheet.setColumnWidth(colMap.base['Block'], 110);
  sheet.setColumnWidth(colMap.base['LOT'], 110);
  sheet.setColumnWidth(colMap.base['Material Name'], 160);
  sheet.setColumnWidth(colMap.base['Material Type'], 110);
  sheet.setColumnWidth(colMap.base['Quantity'], 100);
  sheet.setColumnWidth(colMap.base['Estimated Delivery Date'], 130);
  sheet.setColumnWidth(colMap.base['Status'], 90);
  sheet.setColumnWidth(colMap.base['Entry Status'], 100);
  sheet.setColumnWidth(colMap.base['Cancelled'], 90);
  sheet.setColumnWidth(colMap.base['Cancelled By'], 170);
  sheet.setColumnWidth(colMap.base['Cancelled At'], 140);
  sheet.setColumnWidth(colMap.base['Cancel Reason'], 220);
  sheet.setColumnWidth(colMap.base['UserEmail'], 170);
  sheet.setColumnWidth(colMap.base['Remarks'], 160);
  sheet.setColumnWidth(colMap.base['Entry Timestamp'], 140);

  var maxDataRows = 500;

  sheet.getRange(2, colMap.base['Estimated Delivery Date'], maxDataRows, 1).setNumberFormat('dd-mmm-yyyy');
  sheet.getRange(2, colMap.base['Quantity'], maxDataRows, 1).setNumberFormat('#,##0.###');
  sheet.getRange(2, colMap.base['Cancelled At'], maxDataRows, 1).setNumberFormat('dd-mmm-yyyy hh:mm AM/PM');

  var overallStatusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Not Done', 'Done'], true).setAllowInvalid(false).build();
  sheet.getRange(2, colMap.base['Status'], maxDataRows, 1).setDataValidation(overallStatusRule);
  sheet.getRange(2, colMap.base['Entry Status'], maxDataRows, 1).setDataValidation(overallStatusRule);

  var cancelledRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Yes', 'No'], true).setAllowInvalid(true).build();
  sheet.getRange(2, colMap.base['Cancelled'], maxDataRows, 1).setDataValidation(cancelledRule);

  var materialTypeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(IMSAPPROVAL_MATERIAL_TYPES, true).setAllowInvalid(false).build();
  sheet.getRange(2, colMap.base['Material Type'], maxDataRows, 1).setDataValidation(materialTypeRule);

  var plannedRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Planned', 'Non Planned'], true).setAllowInvalid(true).build();
  sheet.getRange(2, colMap.base['Planned'], maxDataRows, 1).setDataValidation(plannedRule);

  var projectRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(IMSAPPROVAL_PROJECTS, true).setAllowInvalid(false).build();
  sheet.getRange(2, colMap.base['Project'], maxDataRows, 1).setDataValidation(projectRule);

  var yesNoRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Yes', 'No'], true).setAllowInvalid(false).build();

  IMSAPPROVAL_STAGE_DEFS.forEach(function (stage) {
    var cols = colMap.stages[stage.key];
    var sv = imsApprovalStatusValues_(stage.key);
    var statusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList([sv.pending, sv.done], true).setAllowInvalid(false).build();
    sheet.setColumnWidth(cols.approver, 160);
    sheet.getRange(2, cols.status, maxDataRows, 1).setDataValidation(statusRule);
    sheet.getRange(2, cols.planned, maxDataRows, 1).setNumberFormat('dd-mmm-yyyy hh:mm AM/PM');
    sheet.getRange(2, cols.actual, maxDataRows, 1).setNumberFormat('dd-mmm-yyyy hh:mm AM/PM');
    if (stage.extra) {
      stage.extra.forEach(function (ex) {
        if (ex.key === 'advancePaymentRequired') {
          sheet.getRange(2, cols[ex.key], maxDataRows, 1).setDataValidation(yesNoRule);
        }
      });
    }
  });

  var lastRow = Math.max(sheet.getLastRow(), 2);
  sheet.getRange(1, 1, lastRow, colMap.totalCols)
    .setBorder(true, true, true, true, true, true, '#e0e4e9', SpreadsheetApp.BorderStyle.SOLID);
}

function imsApprovalEnsureReadMeSheet_(ss) {
  var sheet = ss.getSheetByName('Read Me');
  if (sheet) return sheet;
  sheet = ss.insertSheet('Read Me');
  sheet.setColumnWidth(1, 700);
  var lines = [
    ['IMS Purchase Approval Tracker — Setup Guide'],
    [''],
    ['1. Open the "People" tab. Fill in the Email column for every name — names are pre-filled from your approval grid.'],
    ['2. Open the "Stage Config" tab. Approvers are pre-filled per project for each stage — edit any cell to reassign someone.'],
    ['3. Open the "Material Quantity Master" tab. This is left empty by setup — paste/import your own BOQ data here:'],
    ['     Material Status | Construction Type | Block | LOT | Material Name | Total Qty (Fixed) | Remaining | Project'],
    ['   When someone submits a New Entry request, the app looks up a row here by'],
    ['   Project + Construction Type + Block + LOT + Material Name and subtracts the submitted Quantity from Remaining'],
    ['   immediately (right when the request is submitted, not at a later approval stage). If no matching row is'],
    ['   found, the request is still saved — it just isn\u2019t synced against this tab.'],
    ['4. Rate Approval Stage is NOT project-based. It is computed from Material Type + PO Amount (entered at PO Entry Stage):'],
    ['     SITE MATERIAL, PO Amount <= 50,000   -> Atanu Jana'],
    ['     SITE MATERIAL, PO Amount <= 100,000  -> Bikash Haldar'],
    ['     SITE MATERIAL, PO Amount > 100,000   -> Managing Director'],
    ['     HO, PO Amount <= 100,000             -> Amar Sharma'],
    ['     HO, PO Amount > 100,000              -> Managing Director'],
    ['   To change these rules, edit IMSAPPROVAL_RATE_APPROVAL_RULES in Approval_Code.gs.'],
    ['5. In Apps Script, click Deploy > New deployment > Web app.'],
    ['   - Execute as: Me (the script owner) \u2014 NOT "User accessing the web app". Users don\u2019t have direct'],
    ['     access to this Sheet, so the script must run with YOUR permissions to read/write it for everyone.'],
    ['     Each person\u2019s identity (for approver matching, admin access, restricted visibility) still works'],
    ['     correctly under this setting, as long as everyone is in the same Google Workspace domain.'],
    ['   - Who has access: Anyone within your organization'],
    ['6. Share the deployed web app URL.'],
    ['7. Each requester opens the URL, goes to "New Entry" to log requests (Project, Construction Type, Block, LOT,'],
    ['   Material Name, Material Type, Quantity, EDD, Remarks) — in that same order on both the form and the sheet.'],
    ['7b. New Entry checks whether "Material Quantity Master" has ANY rows for the selected project. If it does,'],
    ['    a "Planned / Non Planned" choice appears (default Planned): Planned keeps the full Construction Type ->'],
    ['    Block -> LOT -> Material Name cascade with Quantity auto-filled from Remaining and deducted on submit,'],
    ['    same as always. Non Planned skips all of that — Construction Type/Block/LOT become optional free-text'],
    ['    fields, Material Name is a plain dropdown from "Material Master", and Quantity is typed in manually with'],
    ['    no Material Quantity Master sync at all. If the project has NO rows in "Material Quantity Master" yet,'],
    ['    the toggle doesn\'t appear and the form goes straight to that same manual/Non Planned behavior — so once'],
    ['    you paste in data for another project, this switches on for it automatically, no code change needed.'],
    ['8. Each approver opens the URL, goes to "Purchase Request" / "Approval Flow", and only sees "Mark Done/Approved"'],
    ['   buttons on stages assigned to them for that specific request\u2019s project (or, for Rate Approval, its Material'],
    ['   Type + PO Amount).'],
    ['9. A stage only becomes actionable once the previous stage is completed — enforced on the server, not just hidden in the UI.'],
    ['10. Advance Payment Stage only appears if "Advance Payment Required" = Yes on PO making Stage.'],
    ['11. Delivery Stage\'s planned date is always PO making Stage\'s planned date + 15 days.'],
    ['11b. Each stage\'s columns on "Approval Tracker" have their own header color (cycling through a'],
    ['     12-color palette) so it\'s easy to tell where one stage\'s columns end and the next begins while'],
    ['     scrolling — the Sr No/Project/etc. request-entry columns stay navy. Reapplied whenever you run'],
    ['     "Sync Sheet Structure" or "Reorder Tracker Columns to Match App Order".'],
    ['12. "Cancel Entry" in the app lists every request (active and cancelled). Cancelling asks the cancelling'],
    ['    user for a Cancel Reason (required) and a Cancel Date (defaults to today, editable) before it goes'],
    ['    through. It then adds the request\'s Quantity back onto Remaining in "Material Quantity Master" (if'],
    ['    that combo was found there), and sets Cancelled = Yes / Cancelled By / Cancelled At / Cancel Reason on'],
    ['    the "Approval Tracker" row. Cancelled requests disappear from Dashboard, Purchase Request, and'],
    ['    Approval Flow. A cancelled request cannot be un-cancelled from the app, cannot be cancelled twice, and'],
    ['    no further stage actions or "Start Approval Flow" are allowed on it.'],
    ['13. Access Control is where shared permissions live. It is not a workflow stage sheet.'],
    ['    Setup creates starter rows only when the sheet is empty. After that, it will not auto-add more access rows.'],
    ['    Access Type, Project, and Names / Emails are free-text comma-separated fields.'],
    ['    Stage Key is only for Backup Approver. For New Entry Permission and Cancel Permission, leave'],
    ['    Stage Key blank; the app treats that as all stages because no stage is needed.'],
    ['    Example: Access Type = "Backup Approver", Project = "Orchard Amritaya, HO", Stage Key ='],
    ['    "delivery, grn", Names / Emails = "Tulika Saha, person@example.com". Use ALL for every'],
    ['    project or every stage. No dropdown selection is required.'],
    ['14. New Entry Permission: users listed here can raise purchase requests for the listed project(s).'],
    ['    Admins can always raise requests. Everyone else keeps full VIEW access but can only submit'],
    ['    for projects where they are granted this permission. The New Entry form only shows project'],
    ['    chips the current user may submit for. Leave the Names / Emails cell blank and only admins'],
    ['    can raise requests for that project.'],
    ['15. Cancel Permission: users listed here can cancel requests for the listed project(s), in addition to'],
    ['    the original requester and admins.'],
    ['16. Backup Approver: users listed here can approve stages for the listed project(s) without becoming'],
    ['    the shown approver. The visible approver still comes from Stage Config; Approved By records'],
    ['    the actual user who acted. Stage Key = ALL means all stages; otherwise use one or more'],
    ['    stage keys or stage names, comma-separated.'],
    [''],
    ['MAKING CHANGES LATER: add a new stage, project, or extra field directly in Approval_Code.gs, then run'],
    ['"IMS Approval Tracker > Sync Sheet Structure" from this menu. It only ADDS the new rows/columns —'],
    ['existing data, formulas, and manual edits are never touched. Safe to run any time, as often as you like.'],
    ['New columns are always appended in IMSAPPROVAL_BASE_HEADERS / stage order, so a brand-new sheet\'s column'],
    ['order will match the app\'s field order — but columns that already exist on your sheet are never moved by'],
    ['a sync. To actually rearrange an existing sheet\'s columns into app order, run "IMS Approval Tracker" ->'],
    ['"Reorder Tracker Columns to Match App Order" from the menu. It matches by header name and copies all data'],
    ['across (nothing is lost), then reapplies formatting. Note: any external formula referencing a column by'],
    ['LETTER (not header) on this sheet will need updating afterward, since the letters change.'],
    [''],
    ['Reassigning an approver: edit their name directly in "Stage Config" (project-based stages), or their email in "People". Takes effect on all NEW actions immediately — already-completed stages keep their historical Approver/Approved By values.']
  ];
  lines.forEach(function (line, i) {
    var cell = sheet.getRange(i + 1, 1);
    cell.setValue(line[0]);
    if (i === 0) cell.setFontWeight('bold').setFontSize(14);
  });
  sheet.setTabColor('#2c5aa0');
  return sheet;
}

function imsApprovalShowReadMe() {
  var ss = imsApprovalGetSs_();
  var sheet = imsApprovalEnsureReadMeSheet_(ss);
  ss.setActiveSheet(sheet);
}

/**
 * Menu-bound wrapper: confirms, then physically reorders every column on the
 * Approval Tracker sheet to match IMSAPPROVAL_BASE_HEADERS / stage order (the
 * same order the New Entry form and every other list in the app use).
 */
function imsApprovalReorderTrackerColumnsMenu() {
  var ui = SpreadsheetApp.getUi();
  var resp = ui.alert(
    'Reorder Tracker Columns',
    'This will rearrange every column on "Approval Tracker" to match the app\u2019s field order, ' +
    'by matching header names and copying all data across. No data is lost. However, any external ' +
    'formula or reference that points at a specific column LETTER (not header name) on this sheet ' +
    'will break and need to be updated, since the letters themselves will change.\n\nContinue?',
    ui.ButtonSet.YES_NO
  );
  if (resp !== ui.Button.YES) return;

  var result = imsApprovalReorderTrackerColumns_();
  ui.alert('Done. ' + result.totalCols + ' columns reordered across ' + result.totalRows + ' data row(s).' +
    (result.leftoverCount ? (' ' + result.leftoverCount + ' unrecognized column(s) were kept, moved to the far right.') : ''));
}

/**
 * Does the actual reorder. Reads the sheet's full header + data by VALUE, computes
 * the canonical (app) column order via imsApprovalCanonicalFields_(), re-maps every
 * row's values into that order, clears the sheet, writes the reordered data back,
 * then reapplies all formatting/validation via imsApprovalFormatTrackerSheet_.
 * Any header on the sheet that isn't part of the canonical set (e.g. something added
 * by hand outside the code) is preserved, just pushed to the far right, so nothing
 * is ever silently dropped.
 */
function imsApprovalReorderTrackerColumns_() {
  var sheet = imsApprovalEnsureTrackerSheet_();
  imsApprovalGetColumnMap_(sheet); // make sure every canonical column already exists (appends any missing ones first)

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastCol === 0) return { totalCols: 0, totalRows: 0, leftoverCount: 0 };

  var headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var headerToOldCol = {};
  headerRow.forEach(function (h, i) { if (h) headerToOldCol[h] = i + 1; });

  var canonicalHeaders = imsApprovalCanonicalFields_().map(function (f) { return f.header; });
  var canonicalSet = {};
  canonicalHeaders.forEach(function (h) { canonicalSet[h] = true; });

  // Anything on the sheet that isn't in the canonical list (manual/unexpected column) is kept, appended after.
  var leftover = headerRow.filter(function (h) { return h && !canonicalSet[h]; });
  var newHeaderOrder = canonicalHeaders.filter(function (h) { return headerToOldCol[h]; }).concat(leftover);
  // (filtering canonicalHeaders by headerToOldCol guards against any canonical header that somehow
  // still doesn't exist — shouldn't happen since imsApprovalGetColumnMap_ just ensured it does.)

  var numDataRows = Math.max(lastRow - 1, 0);
  var oldValues = numDataRows > 0 ? sheet.getRange(2, 1, numDataRows, lastCol).getValues() : [];

  var newData = [];
  for (var r = 0; r < oldValues.length; r++) {
    var newRow = [];
    for (var c = 0; c < newHeaderOrder.length; c++) {
      var oldCol = headerToOldCol[newHeaderOrder[c]];
      newRow.push(oldCol ? oldValues[r][oldCol - 1] : '');
    }
    newData.push(newRow);
  }

  // sheet.clear() clears content/formatting but NOT data validation rules — those stay
  // pinned to their old column positions (e.g. the old Material Type dropdown would still
  // sit on whatever column used to be D). Explicitly wipe validations across the sheet's
  // full extent first, or the old rules block writing the reordered values and then linger
  // on the wrong columns afterward.
  var maxR = Math.max(sheet.getMaxRows(), lastRow, numDataRows + 1);
  var maxC = Math.max(sheet.getMaxColumns(), lastCol, newHeaderOrder.length);
  sheet.getRange(1, 1, maxR, maxC).clearDataValidations();

  sheet.clear();
  sheet.getRange(1, 1, 1, newHeaderOrder.length).setValues([newHeaderOrder]);
  if (newData.length) {
    sheet.getRange(2, 1, newData.length, newHeaderOrder.length).setValues(newData);
  }

  imsApprovalFormatTrackerSheet_(sheet);

  return { totalCols: newHeaderOrder.length, totalRows: newData.length, leftoverCount: leftover.length };
}
