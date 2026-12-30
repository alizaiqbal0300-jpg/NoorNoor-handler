// Noor Noor Stock - Google Sheet backend. Paste this whole file into Extensions > Apps Script.
var PASSCODE = "change-me-to-your-secret";
var CHUNK = 40000;

function doPost(e) {
  var b = JSON.parse(e.postData.contents);
  if (b.key !== PASSCODE) return out({ error: "bad passcode" });
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (b.action === "get") return out({ data: readData(ss) });
    if (b.action === "set") { writeData(ss, b.data); writeTabs(ss, b.data); return out({ ok: true }); }
    return out({ error: "unknown action" });
  } finally { lock.releaseLock(); }
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function tab(ss, n) { return ss.getSheetByName(n) || ss.insertSheet(n); }
function readData(ss) {
  var sh = tab(ss, "Backup"), n = sh.getLastRow();
  if (n < 1) return null;
  var s = sh.getRange(1, 1, n, 1).getValues().map(function (r) { return r[0]; }).join("");
  return s ? JSON.parse(s) : null;
}
function writeData(ss, d) {
  var sh = tab(ss, "Backup"), s = JSON.stringify(d), rows = [];
  for (var i = 0; i < s.length; i += CHUNK) rows.push([s.substr(i, CHUNK)]);
  sh.clearContents();
  if (rows.length) sh.getRange(1, 1, rows.length, 1).setNumberFormat("@").setValues(rows);
}
function writeTabs(ss, d) {
  put(tab(ss, "Stock"), ["Name", "Sizes", "Cost", "Price", "Total pieces", "Status"], (d.items || []).map(function (i) {
    var z = [], t = 0; for (var k in i.s) { z.push(k + ": " + i.s[k]); t += i.s[k]; }
    return [i.n, z.join(", "), i.c, i.p, t, i.fin ? "Finished" : "In stock"];
  }));
  put(tab(ss, "Sales"), ["Date", "Name", "Size", "Qty", "Cost", "Price", "Total"], (d.sales || []).map(function (s) { return [s.d, s.n, s.z, s.q, s.c, s.p, s.q * s.p]; }));
  put(tab(ss, "Spending"), ["Date", "Note", "Amount"], (d.spend || []).map(function (s) { return [s.d, s.t, s.a]; }));
}
function put(sh, head, rows) {
  sh.clearContents();
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold");
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
}
