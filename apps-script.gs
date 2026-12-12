// Secret Santa คุณครู: บันทึกผลลง Google Sheet
// วิธีใช้: เปิด Google Sheet ใหม่ > Extensions (ส่วนขยาย) > Apps Script > ลบโค้ดเดิม วางโค้ดนี้
// แล้ว Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone
// คัดลอกลิงก์ Web app ไปใส่ใน SHEET_URL ใน index.html

function doGet(e) {
  var p = (e && e.parameter) || {};
  var sh = getSheet_();
  if (p.action === 'log' && p.santa) {
    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      var rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues() : [];
      var n = rows.filter(function (r) { return r[1] === p.santa; }).length + 1;
      sh.appendRow([new Date(), String(p.santa).slice(0, 40), String(p.to || '').slice(0, 40), n]);
    } finally {
      lock.releaseLock();
    }
  }
  var all = sh.getLastRow() > 1 ? sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues() : [];
  var done = {};
  all.forEach(function (r) { if (r[0]) done[r[0]] = true; });
  return ContentService.createTextOutput(JSON.stringify({ done: Object.keys(done) }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('ผลจับฉลาก') || ss.insertSheet('ผลจับฉลาก');
  if (sh.getLastRow() === 0) {
    sh.appendRow(['เวลา', 'ซานต้า', 'ผู้รับของขวัญ', 'ครั้งที่กด']);
    sh.setFrozenRows(1);
  }
  return sh;
}
