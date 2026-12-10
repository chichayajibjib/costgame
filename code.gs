// รับคำตอบจากเกมคิดต้นทุน แล้วเขียนลงชีตนี้ (1 แถว = ผู้เล่น 1 คน)
const HEADERS = ['เวลา', 'รหัสผู้เล่น', 'อายุ', 'เพศ', 'คะแนนก่อนเล่น', 'คะแนนหลังเล่น', 'รายละเอียด'];

function doGet(e) {
  const p = e.parameter;
  if (p.test) {
    saveRow({code: 'ทดสอบ', age: '-', sex: '-', pre: '-', post: '-', detail: 'ทดสอบระบบ'});
    return ContentService.createTextOutput('ใช้งานได้แล้ว ไปดูแถว "ทดสอบ" ในชีตได้เลย');
  }
  saveRow(p);
  return ContentService.createTextOutput('ok');
}

function saveRow(p) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
  sheet.appendRow([new Date(), p.code, p.age, p.sex, p.pre, p.post, p.detail]);
}

function testRun() {
  saveRow({code: 'ทดสอบ', age: '-', sex: '-', pre: '-', post: '-', detail: 'กดปุ่มเรียกใช้ใน Apps Script'});
}
