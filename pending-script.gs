// 1) Create a new Google Sheet (leave it empty).
// 2) Extensions > Apps Script. Delete everything there and paste this whole file.
// 3) Change SECRET below to a long password only you know.
// 4) Deploy > New deployment > type "Web app" > Execute as: Me > Who has access: Anyone > Deploy.
// 5) Copy the Web app URL (ends with /exec) and paste it in the site: Settings > Pending submissions.
// Submissions arrive as rows in the sheet and in the site's Review tab.

var SECRET = 'change-this-secret';
var MAX_ROWS = 500;

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function sheet() { return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0]; }
function clean(v, n) { return String(v == null ? '' : v).replace(/[\r\n]+/g, ' ').trim().slice(0, n); }

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents), sh = sheet();
    if (d.action === 'submit') {
      var video = clean(d.video, 300);
      if (!/^https:\/\//i.test(video)) return out({ ok: false, error: 'Invalid video link' });
      if (!clean(d.player, 60) || !clean(d.level, 100) || !/^\d{1,12}$/.test(clean(d.levelId, 12)))
        return out({ ok: false, error: 'Missing fields' });
      if (sh.getLastRow() >= MAX_ROWS) return out({ ok: false, error: 'Too many pending submissions' });
      sh.appendRow([
        Utilities.getUuid(), new Date().toISOString(), clean(d.player, 60),
        /challenge/i.test(d.list) ? 'Challenge list' : 'Demon list',
        clean(d.level, 100), "'" + clean(d.levelId, 12), video, d.mobile ? 'yes' : ''
      ]);
      return out({ ok: true });
    }
    if (d.key !== SECRET) return out({ ok: false, error: 'denied' });
    if (d.action === 'delete') {
      var rows = sh.getDataRange().getValues();
      for (var i = rows.length - 1; i >= 0; i--) {
        if (rows[i][0] === d.id) { sh.deleteRow(i + 1); break; }
      }
      return out({ ok: true });
    }
    return out({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return out({ ok: false, error: 'Bad request' });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  if (!e || !e.parameter || e.parameter.key !== SECRET) return out({ ok: false, error: 'denied' });
  var rows = sheet().getDataRange().getValues(), items = [];
  rows.forEach(function (r) {
    if (r[0]) items.push({ id: r[0], time: r[1], player: r[2], list: r[3], level: r[4], levelId: String(r[5]), video: r[6], mobile: r[7] === 'yes' });
  });
  return out({ ok: true, items: items });
}
