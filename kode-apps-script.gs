// Kata sandi TIDAK ditulis di sini. Simpan di:
// Setelan Proyek > Properti Skrip > ADMIN_PASSWORD (minimal 12 karakter).
function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (e.postData.contents.length > 200000) return reply({ok: false, error: "Data terlalu besar."});
    var d = JSON.parse(e.postData.contents);
    return d.action === "admin" ? admin(d) : save(d);
  } finally {
    lock.releaseLock();
  }
}

function admin(d) {
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get("fails") || 0);
  if (fails >= 5) return reply({ok: false, error: "Terlalu banyak percobaan. Tunggu 15 menit."});
  var pw = PropertiesService.getScriptProperties().getProperty("ADMIN_PASSWORD");
  if (!pw || pw.length < 12) return reply({ok: false, error: "ADMIN_PASSWORD belum diatur (minimal 12 karakter)."});
  if (d.password !== pw) {
    cache.put("fails", String(fails + 1), 900);
    return reply({ok: false, error: "Kata sandi salah."});
  }
  cache.remove("fails");
  return reply({ok: true, angket1: read("angket1"), angket2: read("angket2")});
}

function read(tab) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tab);
  if (!sh || sh.getLastRow() < 2) return [];
  var v = sh.getDataRange().getDisplayValues(), head = v.shift();
  return v.map(function (row) {
    var o = {};
    head.forEach(function (k, i) { o[k] = row[i]; });
    return o;
  });
}

function save(d) {
  if ((d.instrumen !== "angket1" && d.instrumen !== "angket2") || !d.A1) return reply({ok: false});
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(d.instrumen) || ss.insertSheet(d.instrumen);
  var head = sh.getLastRow() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
  Object.keys(d).forEach(function (k) {
    if (head.indexOf(k) < 0 && /^[A-Za-z0-9_]{1,20}$/.test(k)) head.push(k);
  });
  sh.getRange(1, 1, 1, head.length).setValues([head]);
  sh.appendRow(head.map(function (k) {
    var v = d[k] === undefined ? "" : String(d[k]);
    return /^[=+\-@]/.test(v) ? "'" + v : v;   // cegah teks dibaca sebagai rumus
  }));
  return reply({ok: true});
}
