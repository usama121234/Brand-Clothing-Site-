// Google Sheet > Extensions > Apps Script mein paste karein
function tab(name, head) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); }
  return sh;
}
function out(x) {
  return ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON);
}
function safe(t) {
  t = String(t || "");
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}
function doGet(e) {
  if (e.parameter.type === "stock") {
    var s = tab("Stock", ["product", "size", "qty", "date"]).getDataRange().getValues().slice(1);
    return out(s.map(function (r) { return { product: r[0], size: r[1], qty: r[2] }; }));
  }
  var v = tab("Reviews", ["product", "name", "stars", "text"]).getDataRange().getValues().slice(1);
  return out(v.map(function (r) { return { product: r[0], name: r[1], stars: r[2], text: r[3] }; }));
}
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    if (d.type === "stock") {
      var sh = tab("Stock", ["product", "size", "qty", "date"]);
      d.items.forEach(function (x) { sh.appendRow([safe(x.product), safe(x.size), Number(x.qty) || 0, new Date()]); });
    } else {
      tab("Reviews", ["product", "name", "stars", "text"]).appendRow([safe(d.product), safe(d.name), Number(d.stars) || 1, safe(d.text)]);
    }
    return out({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
