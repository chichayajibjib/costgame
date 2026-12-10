/**
 * รับข้อมูลจากเกมร้านน้ำยาสมุนไพร แล้วบันทึกลง Google Sheet
 * 1 แถว = ผู้เล่น 1 ครั้ง (อัปเดตแถวเดิมตาม session_id เมื่อผู้เล่นทำแต่ละขั้นเสร็จ)
 *
 * ใช้ได้ทั้งแบบสร้างจากเมนู ส่วนขยาย › Apps Script ในชีต
 * และแบบสร้างที่ script.google.com โดยตรง (จะสร้างชีตชื่อ "ข้อมูลเกมต้นทุน" ให้เอง)
 *
 * ตรวจระบบ: เปิดลิงก์ /exec?test=1 ในเบราว์เซอร์ จะเขียนแถวทดสอบ และบอกลิงก์ชีต
 */
const SHEET_NAME = 'data';

function getBook_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create('ข้อมูลเกมต้นทุน');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function writeRecord_(rec) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = getBook_();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    let headers = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
    if (headers.indexOf('session_id') === -1) {
      headers = ['session_id'].concat(headers.filter(String));
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
    const missing = Object.keys(rec).filter(k => headers.indexOf(k) === -1);
    if (missing.length) {
      sh.getRange(1, headers.length + 1, 1, missing.length).setValues([missing]);
      headers = headers.concat(missing);
    }
    sh.setFrozenRows(1);
    let rowNo = -1;
    const last = sh.getLastRow();
    if (last > 1) {
      const col = headers.indexOf('session_id') + 1;
      const ids = sh.getRange(2, col, last - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(rec.session_id)) { rowNo = i + 2; break; }
    }
    const values = headers.map(h => (h in rec ? rec[h] : ''));
    if (rowNo === -1) sh.appendRow(values);
    else sh.getRange(rowNo, 1, 1, values.length).setValues([values]);
    return ss.getUrl();
  } finally {
    lock.releaseLock();
  }
}

function doPost(e) {
  try {
    writeRecord_(JSON.parse(e.postData.contents));
    return ContentService.createTextOutput('ok');
  } catch (err) {
    return ContentService.createTextOutput('error: ' + err);
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.d) { writeRecord_(JSON.parse(p.d)); return ContentService.createTextOutput('ok'); }
    if (p.test) {
      const url = writeRecord_({ session_id: 'test-' + Date.now(), saved_at: new Date().toISOString(), player_code: 'ทดสอบระบบ', phase: 'test' });
      return HtmlService.createHtmlOutput('<h2 style="font-family:sans-serif">✅ ระบบบันทึกข้อมูลใช้งานได้</h2><p style="font-family:sans-serif;font-size:18px">เขียนแถวทดสอบลงแท็บ data แล้ว<br>เปิดชีตได้ที่: <a target="_blank" href="' + url + '">' + url + '</a></p>');
    }
    return ContentService.createTextOutput('ระบบรับข้อมูลพร้อมใช้งาน (เปิดลิงก์นี้ต่อท้ายด้วย ?test=1 เพื่อทดสอบเขียนข้อมูล)');
  } catch (err) {
    return ContentService.createTextOutput('❌ เกิดข้อผิดพลาด: ' + err);
  }
}
