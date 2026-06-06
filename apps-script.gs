// ============================================================
// Google Apps Script — ระบบนัดหมาย API
// วิธีใช้:
//   1. เปิด Google Sheets ที่เชื่อมกับ Google Form ของคุณ
//   2. ไปที่ Extensions > Apps Script
//   3. วางโค้ดนี้ทั้งหมด แล้ว Save
//   4. คลิก Deploy > New deployment > Web app
//      - Execute as: Me
//      - Who has access: Anyone
//   5. คัดลอก Web App URL ไปวางใน queue.html (หน้าตั้งค่า)
// ============================================================

// ชื่อคอลัมน์ใน Google Sheet (ต้องตรงกับ Google Form ของคุณ)
// แถวแรกของ Sheet ต้องเป็น Header เหล่านี้:
//   Timestamp | ชื่อ-นามสกุล | เบอร์โทรศัพท์ | วันที่นัดหมาย | เวลา | บริการ | หมายเหตุ | สถานะ
// หากใช้ Google Form จะมี Timestamp อัตโนมัติ

const SHEET_NAME = 'การตอบกลับของแบบฟอร์ม 1'; // เปลี่ยนถ้าชื่อ sheet ต่างกัน
const COL = {
  TIMESTAMP : 0,
  NAME      : 1,
  PHONE     : 2,
  DATE      : 3,
  TIME      : 4,
  SERVICE   : 5,
  NOTES     : 6,
  STATUS    : 7,  // คอลัมน์นี้เพิ่มเองใน sheet (ไม่ได้มาจาก Form)
};

// ---- GET: ดึงรายการนัดหมาย ----
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'list';

    if (action === 'list') {
      const rows = getAppointments(e && e.parameter && e.parameter.date);
      return jsonResponse({ success: true, count: rows.length, data: rows });
    }

    if (action === 'stats') {
      return jsonResponse({ success: true, data: getStats() });
    }

    return jsonResponse({ success: false, message: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ success: false, message: err.toString() });
  }
}

// ---- POST: เพิ่ม/อัปเดตนัดหมาย ----
// (Apps Script Web App ส่ง CORS header อัตโนมัติเมื่อ Deploy เป็น "Anyone")
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action || 'add';

    if (action === 'add') {
      addAppointment(body);
      return jsonResponse({ success: true, message: 'เพิ่มนัดหมายแล้ว' });
    }

    if (action === 'update_status') {
      updateStatus(body.rowIndex, body.status);
      return jsonResponse({ success: true, message: 'อัปเดตสถานะแล้ว' });
    }

    return jsonResponse({ success: false, message: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ success: false, message: err.toString() });
  }
}

// ---- ทดสอบ Script ใน Apps Script Editor ----
// กด Run ฟังก์ชันนี้เพื่อตรวจสอบว่าอ่าน Sheet ได้หรือไม่
function testScript() {
  const rows = getAppointments();
  Logger.log('พบข้อมูล ' + rows.length + ' แถว');
  Logger.log(JSON.stringify(rows.slice(0, 3)));
}

// ---- ฟังก์ชันหลัก ----
function getAppointments(filterDate) {
  const sheet = getSheet();
  const data  = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];

  const rows = [];
  for (let i = 1; i < data.length; i++) {
    const row  = data[i];
    const name = String(row[COL.NAME] || '').trim();
    if (!name) continue;

    const rawDate = row[COL.DATE];
    let dateStr   = '';
    if (rawDate instanceof Date) {
      dateStr = Utilities.formatDate(rawDate, 'Asia/Bangkok', 'yyyy-MM-dd');
    } else {
      dateStr = String(rawDate).trim();
      // แปลง dd/mm/yyyy → yyyy-mm-dd
      if (dateStr.match(/^\d{1,2}\/\d{1,2}\/\d{4}$/)) {
        const parts = dateStr.split('/');
        dateStr = `${parts[2]}-${parts[1].padStart(2,'0')}-${parts[0].padStart(2,'0')}`;
      }
    }

    if (filterDate && dateStr !== filterDate) continue;

    let timeStr = String(row[COL.TIME] || '').trim();
    if (!timeStr.match(/^\d{2}:\d{2}/)) timeStr = '00:00';

    rows.push({
      rowIndex  : i + 1,
      name      : name,
      phone     : String(row[COL.PHONE] || '').trim(),
      date      : dateStr,
      time      : timeStr.slice(0, 5),
      service   : String(row[COL.SERVICE] || '').trim(),
      notes     : String(row[COL.NOTES] || '').trim(),
      status    : String(row[COL.STATUS] || 'scheduled').trim() || 'scheduled',
      source    : 'google_sheets',
      timestamp : row[COL.TIMESTAMP] ? row[COL.TIMESTAMP].toString() : '',
    });
  }

  return rows.sort((a, b) => a.date.localeCompare(b.date) || a.time.localeCompare(b.time));
}

function addAppointment(data) {
  const sheet = getSheet();
  // ตรวจสอบ header ว่ามีครบไหม
  ensureHeaders(sheet);
  sheet.appendRow([
    new Date(),
    data.name    || '',
    data.phone   || '',
    data.date    || '',
    data.time    || '',
    data.service || '',
    data.notes   || '',
    data.status  || 'scheduled',
  ]);
}

function updateStatus(rowIndex, status) {
  const sheet = getSheet();
  ensureHeaders(sheet);
  // STATUS column = index 8 (1-based)
  sheet.getRange(rowIndex, COL.STATUS + 1).setValue(status);
}

function getStats() {
  const sheet = getSheet();
  const data  = sheet.getDataRange().getValues();
  const today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  let total = 0, todayCount = 0, confirmed = 0;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!String(row[COL.NAME] || '').trim()) continue;
    total++;
    const rawDate = row[COL.DATE];
    const dateStr = rawDate instanceof Date
      ? Utilities.formatDate(rawDate, 'Asia/Bangkok', 'yyyy-MM-dd')
      : String(rawDate).trim();
    if (dateStr === today) todayCount++;
    if (String(row[COL.STATUS] || '') === 'confirmed') confirmed++;
  }
  return { total, today: todayCount, confirmed };
}

// ---- Helpers ----
function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
}

function ensureHeaders(sheet) {
  const firstRow = sheet.getRange(1, 1, 1, 8).getValues()[0];
  if (!firstRow[0]) {
    sheet.getRange(1, 1, 1, 8).setValues([[
      'Timestamp','ชื่อ-นามสกุล','เบอร์โทรศัพท์','วันที่นัดหมาย','เวลา','บริการ','หมายเหตุ','สถานะ'
    ]]);
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---- Trigger: แจ้งเตือนเมื่อมีนัดใหม่จาก Form ----
// ตั้งค่า: Triggers > Add Trigger > onFormSubmit > From spreadsheet > On form submit
function onFormSubmit(e) {
  const values = e.values; // [Timestamp, ชื่อ, เบอร์, วันที่, เวลา, บริการ, หมายเหตุ]
  const name   = values[1] || '';
  const date   = values[3] || '';
  const time   = values[4] || '';

  // ส่งอีเมลแจ้งเตือนเจ้าของร้าน (เปลี่ยน email ด้านล่าง)
  const ownerEmail = 'your-email@gmail.com'; // ← เปลี่ยนเป็นอีเมลของคุณ
  MailApp.sendEmail({
    to      : ownerEmail,
    subject : `🔔 นัดหมายใหม่: ${name}`,
    body    : `มีการนัดหมายใหม่\n\nชื่อ: ${name}\nวันที่: ${date}\nเวลา: ${time}\n\nกรุณาตรวจสอบระบบนัดหมาย`,
  });
}
