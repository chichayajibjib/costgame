/**
 * รับข้อมูลจากเกมร้านน้ำยาสมุนไพร แล้วบันทึกลง Google Sheet
 * 1 แถว = ผู้เล่น 1 ครั้ง (อัปเดตแถวเดิมตาม session_id เมื่อผู้เล่นทำแต่ละขั้นเสร็จ)
 */
const SHEET_NAME = 'data';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const rec = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

    // หัวตาราง: เพิ่มคอลัมน์ใหม่อัตโนมัติถ้ายังไม่มี
    let headers = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
    const missing = Object.keys(rec).filter(k => headers.indexOf(k) === -1);
    if (missing.length) {
      sh.getRange(1, headers.length + 1, 1, missing.length).setValues([missing]);
      headers = headers.concat(missing);
      sh.setFrozenRows(1);
    }

    // หาแถวเดิมของ session นี้
    let rowNo = -1;
    const last = sh.getLastRow();
    if (last > 1) {
      const ids = sh.getRange(2, headers.indexOf('session_id') + 1, last - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) if (ids[i][0] === rec.session_id) { rowNo = i + 2; break; }
    }
    const values = headers.map(h => (h in rec ? rec[h] : ''));
    if (rowNo === -1) sh.appendRow(values);
    else sh.getRange(rowNo, 1, 1, values.length).setValues([values]);

    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('เกมร้านน้ำยาสมุนไพร: ระบบรับข้อมูลพร้อมใช้งาน');
}
