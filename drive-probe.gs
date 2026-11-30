// ============================================================
// drive-probe.gs — T0 spike (missing-exam tracker): can the script owner's
// DriveApp read a given Drive file? Editor-run, read-only, logs only.
// Not wired into doGet/doPost. Gates the T3 drive-proxy design.
// How to run: set PROBE_DRIVE_IDS_ below (1 SAMO file id + 1 link-shared file id),
// pick `probeDriveAccessRun` in the editor function dropdown, Run, read Execution log.
// ============================================================
var PROBE_DRIVE_IDS_ = []; // e.g. ['<samoFileId>', '<linkSharedFileId>']
var PROBE_MAX_READ_BYTES_ = 20 * 1024 * 1024; // skip getBlob above this

function probeDriveAccessRun() {
  return probeDriveAccess_(PROBE_DRIVE_IDS_);
}

// ids: array of Drive file ids. Returns array of result rows (also logged one JSON line each).
function probeDriveAccess_(ids) {
  var out = [];
  (ids || []).forEach(function (id) {
    var row = { id: id };
    try {
      var f = DriveApp.getFileById(id);
      row.name = f.getName();
      row.size = f.getSize();
      row.mime = f.getMimeType();
      try { row.sharingAccess = String(f.getSharingAccess()); } catch (e1) { row.sharingAccess = 'ERR ' + e1.message; }
      try { row.sharingPermission = String(f.getSharingPermission()); } catch (e2) { row.sharingPermission = 'ERR ' + e2.message; }
      if (row.size > PROBE_MAX_READ_BYTES_) {
        row.blobRead = 'skipped_over_cap';
      } else {
        try { row.blobRead = 'ok_' + f.getBlob().getBytes().length + '_bytes'; } catch (e3) { row.blobRead = 'FAIL ' + e3.message; }
      }
    } catch (e) {
      row.error = 'getFileById FAIL ' + e.message;
    }
    Logger.log(JSON.stringify(row));
    out.push(row);
  });
  if (!out.length) Logger.log('probeDriveAccess_: no ids given (fill PROBE_DRIVE_IDS_)');
  return out;
}
