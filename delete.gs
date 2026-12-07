/**
 * ImsSupabaseSyncDelete.gs
 *
 * Menu action "IMS Sync > Delete selected requests (Supabase + sheet)".
 * Deletes the requests of the selected tracker rows from Supabase (quantity of active
 * Planned requests is given back to Remaining), then removes exactly those rows from
 * the tracker tab. Rows whose Sr No was not deleted in Supabase are left untouched.
 *
 * Requires schema_delete.sql to be run once in the Supabase SQL Editor.
 *
 * This file has its own menu ("IMS Delete") and does not change ImsSupabaseSyncLive.gs.
 * Run ImsSupabaseSyncDelete_install() once to create the menu trigger, then reload the sheet.
 * It uses helper functions that already exist in ImsSupabaseSyncLive.gs.
 */

/** Run once: installs the trigger that adds the "IMS Delete" menu whenever the sheet opens. */
function ImsSupabaseSyncDelete_install() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'ImsSupabaseSyncDelete_onOpen') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('ImsSupabaseSyncDelete_onOpen').forSpreadsheet(ss).onOpen().create();
  ImsSupabaseSyncDelete_onOpen();
  ss.toast('The "IMS Delete" menu is ready. Reload the sheet if it does not show up.', 'IMS Delete', 8);
}

function ImsSupabaseSyncDelete_onOpen() {
  SpreadsheetApp.getUi().createMenu('IMS Delete')
    .addItem('Delete selected requests (Supabase + sheet)', 'ImsSupabaseSync_deleteSelectedRequests')
    .addItem('Delete requests missing from sheet (mirror sheet to Supabase)', 'ImsSupabaseSync_mirrorSheetDeletes')
    .addToUi();
}

var ImsSupabaseSync_DELETE_MAX = 50;

function ImsSupabaseSync_deleteSelectedRequests() {
  var ui = SpreadsheetApp.getUi();
  var sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== ImsSupabaseSync_trackerName_()) {
    ui.alert('Select the rows on the "' + ImsSupabaseSync_trackerName_() + '" tab first.');
    return;
  }
  var info = ImsSupabaseSync_readMap_(sheet);
  if (!info.srCol) {
    ui.alert('SYNC_MAP has no usable Sr No column.');
    return;
  }

  var sel = sheet.getActiveRange();
  var r1 = Math.max(sel.getRow(), 2), r2 = sel.getLastRow();
  if (r2 < 2) return;

  var vals = sheet.getRange(r1, info.srCol, r2 - r1 + 1, 1).getValues();
  var rowBySr = {}, srNos = [];
  vals.forEach(function (v, i) {
    var sr = Number(v[0]);
    if (sr && !(sr in rowBySr)) { rowBySr[sr] = r1 + i; srNos.push(sr); }
  });
  if (!srNos.length) {
    ui.alert('No request (Sr No) found in the selected rows.');
    return;
  }
  if (srNos.length > ImsSupabaseSync_DELETE_MAX) {
    ui.alert('Select at most ' + ImsSupabaseSync_DELETE_MAX + ' requests at a time. You selected ' + srNos.length + '.');
    return;
  }

  var answer = ui.prompt(
    'Delete ' + srNos.length + ' request(s) permanently?',
    'Sr No: ' + srNos.join(', ') + '\n\n' +
    'They will be removed from Supabase and from this sheet. This cannot be undone.\n' +
    'The quantity of active Planned requests is given back to Remaining.\n\n' +
    'Type DELETE to confirm:',
    ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK || String(answer.getResponseText()).trim() !== 'DELETE') {
    SpreadsheetApp.getActiveSpreadsheet().toast('Delete cancelled.', 'IMS Sync', 4);
    return;
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    ui.alert('A sync is running right now. Try again in a minute.');
    return;
  }
  try {
    var res = ImsSupabaseSync_rpc_('ims_delete_requests', { p_sr_nos: srNos });
    var deleted = (res && res.deleted) || [];
    var missing = (res && res.missing) || [];

    // Remove from the sheet only the rows whose request was really deleted in Supabase.
    // Missing ones (already gone in Supabase) are also removed, they are stale rows.
    var rowsToRemove = deleted.concat(missing)
      .map(function (sr) { return rowBySr[sr]; })
      .filter(function (r) { return !!r; })
      .sort(function (a, b) { return b - a; });
    rowsToRemove.forEach(function (r) { sheet.deleteRow(r); });

    // Drop any queued push for deleted requests.
    srNos.forEach(function (sr) { ImsSupabaseSync_removePending_(sr); });

    ImsSupabaseSync_log_('INFO', 'Deleted requests: ' + deleted.join(', ') +
      (missing.length ? ' (not found in Supabase, row removed from sheet: ' + missing.join(', ') + ')' : ''));
    SpreadsheetApp.getActiveSpreadsheet().toast('Deleted ' + deleted.length + ' request(s). Remaining quantity updated.', 'IMS Sync', 8);
  } catch (err) {
    ImsSupabaseSync_log_('ERROR', 'Delete failed: ' + err.message);
    ui.alert('Delete failed, nothing was removed from the sheet.\n\n' + err.message);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Makes Supabase match the tracker tab: every request in Supabase whose Sr No is not
 * present in the sheet is deleted. Use it after you removed rows in the sheet (or
 * cleared the whole sheet) and want Supabase to follow. Shows a preview first and asks
 * for a typed confirmation. If the sheet has no request at all, ALL requests are deleted
 * and the Sr No counter restarts at 1.
 */
function ImsSupabaseSync_mirrorSheetDeletes() {
  var ui = SpreadsheetApp.getUi();
  var sheet = ImsSupabaseSync_trackerSheet_(false);
  if (!sheet) {
    ui.alert('Tab "' + ImsSupabaseSync_trackerName_() + '" was not found.');
    return;
  }
  var info = ImsSupabaseSync_readMap_(sheet);
  if (!info.srCol) {
    ui.alert('SYNC_MAP has no usable Sr No column.');
    return;
  }

  var last = sheet.getLastRow();
  var keep = [];
  if (last >= 2) {
    sheet.getRange(2, info.srCol, last - 1, 1).getValues().forEach(function (v) {
      var sr = Number(v[0]);
      if (sr && keep.indexOf(sr) < 0) keep.push(sr);
    });
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    ui.alert('A sync is running right now. Try again in a minute.');
    return;
  }
  try {
    var missing = ImsSupabaseSync_rpc_('ims_missing_sr_nos', { p_keep: keep }) || [];
    if (!missing.length) {
      SpreadsheetApp.getActiveSpreadsheet().toast('Supabase already matches the sheet. Nothing to delete.', 'IMS Sync', 6);
      return;
    }

    var allGone = keep.length === 0;
    var preview = missing.length > 30 ? missing.slice(0, 30).join(', ') + ' ... (+' + (missing.length - 30) + ' more)' : missing.join(', ');
    var phrase = allGone ? 'DELETE ALL' : 'DELETE ' + missing.length;
    var answer = ui.prompt(
      allGone ? 'The sheet has NO requests. Delete ALL ' + missing.length + ' requests from Supabase?'
              : 'Delete ' + missing.length + ' request(s) from Supabase that are not in the sheet?',
      'Sr No to be deleted: ' + preview + '\n\n' +
      'This cannot be undone. The quantity of active Planned requests is given back to Remaining.\n' +
      (allGone ? 'The Sr No counter will restart at 1.\n' : '') +
      '\nType ' + phrase + ' to confirm:',
      ui.ButtonSet.OK_CANCEL);
    if (answer.getSelectedButton() !== ui.Button.OK || String(answer.getResponseText()).trim() !== phrase) {
      SpreadsheetApp.getActiveSpreadsheet().toast('Cancelled. Nothing was deleted.', 'IMS Sync', 5);
      return;
    }

    var res = ImsSupabaseSync_rpc_('ims_delete_missing', { p_keep: keep });
    PropertiesService.getScriptProperties().deleteProperty('IMS_SYNC_PENDING');
    var deleted = (res && res.deleted) || [];
    ImsSupabaseSync_log_('INFO', 'Mirror delete: removed ' + deleted.length + ' request(s) from Supabase: ' + deleted.join(', ') +
      (res && res.counter_reset ? ' (Sr No counter restarted at 1)' : ''));
    SpreadsheetApp.getActiveSpreadsheet().toast('Deleted ' + deleted.length + ' request(s) from Supabase. Remaining quantity updated.', 'IMS Sync', 8);
  } catch (err) {
    ImsSupabaseSync_log_('ERROR', 'Mirror delete failed: ' + err.message);
    ui.alert('Mirror delete failed, nothing was changed.\n\n' + err.message);
  } finally {
    lock.releaseLock();
  }
}
