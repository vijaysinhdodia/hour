// Extensions > Apps Script > paste this > Deploy > Web app
// Execute as: Me   |   Who has access: Anyone
// After changing this code: Deploy > Manage deployments > pencil > Version: New version > Deploy (link stays the same)
var ORDER = ["08:00","09:00","10:00","11:00","12:00","13:00","14:00","15:00","16:00","17:00","18:00","19:00","20:00","21:00","22:00","23:00","00:00","01:00","02:00"];
var HEAD_H = ["Key","Date","Store","Time","Entry","Till Bills","Bills","CC","S/P","Biz","Entered by","Updated"];
var HEAD_D = ["Key","Date","Store","Entry start","Total Entry","Total Bills","CC With Packer","DM"];

function sh_(n, head) {
  var ss = SpreadsheetApp.getActive(), s = ss.getSheetByName(n);
  if (!s) { s = ss.insertSheet(n); s.appendRow(head); s.setFrozenRows(1); }
  return s;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function dayRows_(h, key) {
  var v = h.getDataRange().getValues(), r = [];
  for (var i = 1; i < v.length; i++) if (String(v[i][0]) === key)
    r.push({ i: i + 1, t: String(v[i][3]), e: +v[i][4], b: +v[i][5], cc: +v[i][7], biz: +v[i][9], by: String(v[i][10]) });
  r.sort(function (a, b) { return ORDER.indexOf(a.t) - ORDER.indexOf(b.t); });
  return r;
}
function dailyRow_(d, key) {
  var v = d.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (String(v[i][0]) === key) return i + 1;
  return 0;
}
function daily_(key, p, upd) {
  var d = sh_("Daily", HEAD_D), row = dailyRow_(d, key);
  if (!row) {
    row = d.getLastRow() + 1;
    d.getRange(row, 1, 1, 4).setNumberFormat("@");
    d.getRange(row, 1, 1, 8).setValues([[key, p.date || "", p.store || "", p.start || "", 0, 0, "", ""]]);
  }
  var col = { te: 5, tb: 6, packer: 7, dm: 8 };
  for (var k in upd) d.getRange(row, col[k]).setValue(upd[k]);
}
function recalc_(key, p) {
  var h = sh_("Hourly", HEAD_H), rows = dayRows_(h, key), done = 0, te = 0;
  rows.forEach(function (r) {
    var hb = Math.max(0, r.b - done);          // typed total minus total of previous hours' bills
    done += hb; te += r.e;
    h.getRange(r.i, 7, 1, 3).setValues([[hb, r.cc, r.cc > 0 ? Math.floor(hb * 10 / r.cc) : 0]]);
  });
  daily_(key, p, { te: te, tb: rows.length ? rows[rows.length - 1].b : 0 });
}
function snap_(key, extra) {
  var h = sh_("Hourly", HEAD_H), d = sh_("Daily", HEAD_D), dm = "", packer = "";
  var v = d.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (String(v[i][0]) === key) { packer = v[i][6]; dm = v[i][7]; }
  var o = { ok: true, dm: dm, packer: packer,
    rows: dayRows_(h, key).map(function (r) { return { t: r.t, e: r.e, b: r.b, cc: r.cc, biz: r.biz, by: r.by }; }) };
  for (var k in extra) o[k] = extra[k];
  return o;
}
function doGet(e) {
  return out_(snap_(String(e.parameter.key || ""), {}));
}
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var p = JSON.parse(e.postData.contents), key = p.key, h = sh_("Hourly", HEAD_H);
    if (p.action === "save") {
      var r = p.row, ex = null;
      dayRows_(h, key).forEach(function (x) { if (x.t === r[0]) ex = x; });
      if (ex && p.mode !== "edit") return out_(snap_(key, { exists: true }));   // already entered: do not overwrite
      var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM HH:mm");
      var vals = [key, p.date, p.store, r[0], r[1], r[2], 0, r[3], 0, r[4], p.by || "", stamp];
      if (ex) h.getRange(ex.i, 1, 1, 12).setValues([vals]);
      else {
        var n = h.getLastRow() + 1;
        h.getRange(n, 1, 1, 4).setNumberFormat("@");
        h.getRange(n, 1, 1, 12).setValues([vals]);
      }
      daily_(key, p, {});
      recalc_(key, p);
    } else if (p.action === "delete") {
      dayRows_(h, key).forEach(function (x) { if (x.t === p.time) h.deleteRow(x.i); });
      recalc_(key, p);
    } else if (p.action === "meta") {
      daily_(key, p, { dm: p.dm, packer: p.packer });
    }
    return out_(snap_(key, {}));
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
