/**
 * Google Apps Script สำหรับเกม SCIENCE LEGENDS AR PRO
 * ฐานข้อมูล: Google Sheets
 *
 * วิธีใช้:
 * 1) เปิด Google Sheet ที่ต้องการเก็บคะแนน
 * 2) Extensions > Apps Script
 * 3) ลบโค้ดเดิม แล้ววางโค้ดนี้
 * 4) Deploy > New deployment > Web app
 * 5) Execute as: Me
 * 6) Who has access: Anyone
 * 7) Copy Web app URL ไปใส่ในตัวแปร GOOGLE_APPS_SCRIPT_URL ใน HTML
 */

const SHEET_NAME = 'คะแนนเกม';
const HEADERS = [
  'วันที่/เวลา', 'ชื่อ-นามสกุล', 'ชั้น', 'ห้อง', 'คะแนน',
  'ตอบถูก', 'จำนวนข้อ', 'ความแม่นยำ', 'เวลาที่ใช้ (วินาที)', 'ผ่านเกณฑ์'
];

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sheet;
}

function doGet(e) {
  const action = e && e.parameter ? e.parameter.action : '';
  if (action === 'getScores') {
    return json_(getScores_());
  }
  return json_({ ok: true, message: 'SCIENCE LEGENDS AR PRO Google Sheets API is ready.' });
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents || '{}');
    if (data.action === 'saveScore') {
      saveScore_(data);
      return json_({ ok: true });
    }
    return json_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function saveScore_(d) {
  const sheet = getSheet_();
  const now = new Date();
  const timestamp = d.timestamp ? new Date(d.timestamp) : now;
  const row = [
    timestamp,
    String(d.name || 'Anonymous'),
    String(d.classStr || '-'),
    String(d.room || '-'),
    Number(d.score || 0),
    Number(d.correctCount || 0),
    Number(d.maxRounds || 12),
    Number(d.accuracy || 0) + '%',
    Number(d.timeSec || 0),
    d.passed ? 'ผ่าน' : 'ไม่ผ่าน'
  ];
  sheet.appendRow(row);
}

function getScores_() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  return values.map(r => ({
    timestamp: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
    name: r[1],
    classStr: r[2],
    room: r[3],
    score: Number(r[4]) || 0,
    correctCount: Number(r[5]) || 0,
    maxRounds: Number(r[6]) || 12,
    accuracy: parseFloat(String(r[7]).replace('%','')) || 0,
    timeSec: Number(r[8]) || 0,
    passed: String(r[9]) === 'ผ่าน'
  }));
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
