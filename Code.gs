/**
 * ฟอร์มแจ้งทะเบียนรถพนักงาน — โครงการบ้านข้างวัด
 * วางโค้ดนี้ใน Extensions > Apps Script ของ Google Sheet
 */

const SHEET_NAME = 'ทะเบียนรถ';
const HEADERS = ['เวลาที่กรอก', 'ชื่อ-นามสกุล', 'ชื่อเล่น', 'สาขา/แผนก', 'เบอร์โทร', 'ประเภทรถ', 'เลขทะเบียน', 'จังหวัด', 'ยี่ห้อ/สี', 'หมายเหตุ'];

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** สำหรับหน้าเว็บที่อยู่บน Vercel: ส่งข้อมูลเข้ามาแบบ POST */
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    return json_(submitForm(data));
  } catch (err) {
    return json_({ error: err.message });
  }
}

function doGet(e) {
  // ?action=list → ส่งรายชื่อเป็น JSON (ให้หน้า Vercel ใช้)
  if (e && e.parameter && e.parameter.action === 'list') return json_(getEntries());
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('แจ้งทะเบียนรถ | บ้านข้างวัด')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#f3ead8');
    sh.setFrozenRows(1);
    sh.getRange('G:G').setNumberFormat('@'); // เก็บเลขทะเบียนเป็นข้อความ
  }
  return sh;
}

function normPlate_(s) {
  return String(s || '').replace(/[\s\-]/g, '').toUpperCase();
}

/** บันทึกข้อมูล 1 คน (มีได้หลายคัน) */
function submitForm(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const name = String(data.name || '').trim();
    if (!name) throw new Error('กรุณากรอกชื่อ');
    const vehicles = (data.vehicles || []).filter(v => normPlate_(v.plate));
    if (!vehicles.length) throw new Error('กรุณากรอกเลขทะเบียนอย่างน้อย 1 คัน');

    const sh = getSheet_();
    const last = sh.getLastRow();
    const existing = last > 1
      ? sh.getRange(2, 7, last - 1, 2).getValues().map(r => normPlate_(r[0]) + '|' + String(r[1]).trim())
      : [];

    const now = new Date();
    const rows = [];
    const dup = [];
    vehicles.forEach(v => {
      const key = normPlate_(v.plate) + '|' + String(v.province || '').trim();
      if (existing.includes(key)) { dup.push(v.plate + ' ' + (v.province || '')); return; }
      existing.push(key);
      rows.push([now, name, String(data.nick || '').trim(), String(data.dept || '').trim(),
        "'" + String(data.phone || '').trim(), v.type, String(v.plate).trim(),
        String(v.province || '').trim(), String(v.detail || '').trim(), String(data.note || '').trim()]);
    });

    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
    return { saved: rows.length, duplicates: dup };
  } finally {
    lock.releaseLock();
  }
}

/** รายการที่กรอกแล้ว (แสดงต่อท้ายหน้าเว็บ) */
function getEntries() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS.length).getValues().map(r => ({
    name: r[1], nick: r[2], dept: r[3], type: r[5], plate: r[6], province: r[7]
  }));
}
