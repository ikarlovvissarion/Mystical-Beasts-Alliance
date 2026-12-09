const SPREADSHEET_ID = '1pjxixoLuVNNbbQMaUMoPj2_nF1K0Ebibg3-MyrikeO0';
const MUGGLE_TIME_ZONE = 'Asia/Bangkok';

const WIZARD_DAYS = [
  'วันที่ 1 ผู้วิเศษ | 02.00 - 05.59 น.',
  'วันที่ 2 ผู้วิเศษ | 06.00 - 09.59 น.',
  'วันที่ 3 ผู้วิเศษ | 10.00 - 13.59 น.',
  'วันที่ 4 ผู้วิเศษ | 14.00 - 17.59 น.',
  'วันที่ 5 ผู้วิเศษ | 18.00 - 21.59 น.',
  'วันที่ 6 ผู้วิเศษ | 22.00 - 01.59 น.'
];

const WORK_RULES_V4 = {
 'ให้อาหารสัตว์วิเศษ': {target:'BEASTS',items:'used'},
 'แปรงขนสัตว์วิเศษ': {target:'BEASTS',items:'used'},
 'เก็บผลผลิตสัตว์วิเศษ': {target:'BEASTS',items:'received'},
 'ทำความสะอาดคอก': {},
 'รดน้ำพืชผัก': {target:'PLANTS'},
 'เก็บเกี่ยวพืชผัก': {target:'PLANTS',items:'received'}
};
const WORK_OPTIONS_DEFAULT_V4 = {
  "ให้อาหารสัตว์วิเศษ": [
    "อาหารแปรรูปสัตว์ขนาดเล็ก",
    "อาหารแปรรูปสัตว์ขนาดกลาง",
    "อาหารแปรรูปสัตว์ขนาดใหญ่"
  ],
  "แปรงขนสัตว์วิเศษ": [
    "แปรงขนอ่อนเก่า",
    "แปรงขนแข็งเก่า",
    "แปรงขนอ่อนชั้นยอด",
    "แปรงขนแข็งชั้นยอด"
  ],
  "เก็บผลผลิตสัตว์วิเศษ": [
    "ขนมูนคาล์ฟ",
    "ขนดิริคอว์ล",
    "อึมูนคาล์ฟ"
  ],
  "เก็บเกี่ยวพืชผัก": [
    "แครอท",
    "แอปเปิ้ล",
    "ฟักทอง"
  ]
};
const WORK_HEADERS_V4 = ['Category','Work ID','วันที่ (มักเกิ้ล)','วันผู้วิเศษ','เวลา (IC)','ประเภทการทำงาน','Target ID','Target Name','ผู้ลงบันทึก','Client Request ID','รูปการทำงาน','Work Log Version','Batch Size','Batch Position','ของที่ใช้','จำนวนของที่ใช้','ของที่ได้รับ','จำนวนของที่ได้รับ'];
function setupWorkLogV4(){
 const lock=LockService.getScriptLock();lock.waitLock(30000);
 try{const ss=SpreadsheetApp.openById(SPREADSHEET_ID);const ws=getOrCreateSheet_(ss,'WORK LOG');ensureWorkHeadersV4_(ws);ensureWorkOptionsV4_(ss);SpreadsheetApp.flush();return {ok:true,optionsSheet:'WORK LOG OPTIONS',version:4};}finally{lock.releaseLock();}
}
function ensureWorkOptionsV4_(ss){
 // Seed only when the tab does not exist. An intentionally emptied catalog stays empty.
 let sheet=ss.getSheetByName('WORK LOG OPTIONS');if(sheet)return sheet;
 sheet=ss.insertSheet('WORK LOG OPTIONS');const rows=[['ประเภทการทำงาน','รายการ']];Object.keys(WORK_OPTIONS_DEFAULT_V4).forEach(type=>WORK_OPTIONS_DEFAULT_V4[type].forEach(name=>rows.push([type,name])));sheet.getRange(1,1,rows.length,2).setValues(rows);sheet.setFrozenRows(1);return sheet;
}
function ensureGridV4_(sheet,rows,cols){
 if(rows>sheet.getMaxRows())sheet.insertRowsAfter(sheet.getMaxRows(),rows-sheet.getMaxRows());
 if(cols>sheet.getMaxColumns())sheet.insertColumnsAfter(sheet.getMaxColumns(),cols-sheet.getMaxColumns());
}
function ensureWorkHeadersV4_(sheet,expected=WORK_HEADERS_V4){
 const headers=sheet.getLastRow()?sheet.getRange(1,1,1,Math.max(1,sheet.getLastColumn())).getValues()[0].map(x=>String(x||'').trim()):[];
 expected.forEach(name=>{if(name&&!headers.includes(name))headers.push(name);});ensureGridV4_(sheet,1,headers.length);sheet.getRange(1,1,1,headers.length).setValues([headers]);return headers;
}

function doGet(e) {
  try {
    const action = e && e.parameter && e.parameter.action;
    if (action === 'health') return json_(healthCheck_());
    return json_({ ok: true, service: 'MYSTICAL BEASTS ALLIANCE WORK LOG API' });
  } catch (err) {
    return json_({ ok:false, error:String(err.message || err) });
  }
}

// รันฟังก์ชันนี้ 1 ครั้งจาก Apps Script Editor ด้วยบัญชีเจ้าของระบบ
// เพื่อบังคับให้ Google ขอสิทธิ์ Sheets + Drive ก่อนใช้งาน Web App
// ฟังก์ชันนี้จะตรวจทั้ง Spreadsheet และโฟลเดอร์รูป
function testMBASetup() {
  return healthCheck_();
}

function setupMBA() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const folder = DriveApp.getFolderById('1vUYwKD8Ka-sh8yo93qpr5AiKW9MHwDse');
  ensureWorkHeadersV4_(getOrCreateSheet_(ss, 'WORK LOG'));
  ensureWorkOptionsV4_(ss);
  getOrCreateSheet_(ss, 'INVENTORY');
  getOrCreateSheet_(ss, 'INVENTORY LOG');
  getOrCreateSheet_(ss, 'DELETED WORK LOG');
  getOrCreateSheet_(ss, 'DELETE REQUESTS');
  getOrCreateSheet_(ss, 'DELETED INVENTORY HISTORY');
  getOrCreateSheet_(ss, 'FERMENTATION');
  getOrCreateSheet_(ss, 'FERMENTATION HISTORY');
  try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return {ok:true, spreadsheet:ss.getName(), folder:folder.getName(), folderId:folder.getId()};
}

function healthCheck_() {
  const result = {ok:true, spreadsheet:false, driveFolder:false, folderName:'', folderId:'1vUYwKD8Ka-sh8yo93qpr5AiKW9MHwDse'};
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    result.spreadsheet = true;
    result.spreadsheetName = ss.getName();
    result.workLog = !!ss.getSheetByName('WORK LOG');
    result.workLogVersion = 4;
    result.workLogOptions = !!ss.getSheetByName('WORK LOG OPTIONS');
    result.inventory = !!ss.getSheetByName('INVENTORY');
    result.fermentation = !!ss.getSheetByName('FERMENTATION');
    result.fermentationHistory = !!ss.getSheetByName('FERMENTATION HISTORY');
  } catch (e) { result.ok=false; result.spreadsheetError=String(e.message||e); }
  try {
    const folder = DriveApp.getFolderById(result.folderId);
    result.driveFolder = true;
    result.folderName = folder.getName();
  } catch (e) { result.ok=false; result.driveError=String(e.message||e); }
  return result;
}

function doPost(e) {
  try {
    // รองรับทั้ง payload แบบ form parameter และ raw JSON body
    let payloadText = e && e.parameter && e.parameter.payload;
    if (!payloadText && e && e.postData && e.postData.contents) {
      payloadText = e.postData.contents;
    }
    if (!payloadText) throw new Error('ไม่พบ payload');

    const data = typeof payloadText === 'string'
      ? JSON.parse(payloadText)
      : payloadText;
    if (data.action === 'saveFermentationBatch') {
      return json_(saveFermentationBatch_(data));
    }
    if (data.action === 'saveFermentation') {
      return json_(saveFermentation_(data));
    }
    if (data.action === 'testPhoto') {
      return json_({ok:true, service:'photo-ready', spreadsheetId:SPREADSHEET_ID});
    }
    if (data.action === 'cancelWork') {
      const result = cancelWorkLog_(data);
      return json_(result);
    }
    if (data.action === 'deleteInventoryHistory') {
      return json_(deleteInventoryHistory_(data));
    }
    if (data.action === 'deleteFermentationHistory') return json_(deleteFermentationHistory_(data));
    if (data.action === 'requestDelete') return json_(requestDeleteWork_(data));
    if (data.action === 'approveDeleteRequest') return json_(approveDeleteRequest_(data));
    if (data.action === 'rejectDeleteRequest') return json_(rejectDeleteRequest_(data));
    if(data.action==='saveWorkBatch') return json_(saveWorkBatchV4_(data));
    throw new Error('กรุณาอัปเดตเว็บไซต์เป็น WORK LOG V4 ก่อนบันทึก');
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}


function normalizeFermentationWeekDay_(value) {
  const raw = String(value ?? '').trim().replace(/\s+/g, ' ');
  const m = raw.match(/^Week\s*(\d+)\s*(?:—|-|–|\/|:)?\s*วันที่\s*(\d+)$/i);
  if (!m) return '';
  const week = Number(m[1]);
  const day = Number(m[2]);
  if (!Number.isInteger(week) || week < 1 || !Number.isInteger(day) || day < 1 || day > 31) return '';
  return `Week ${week} — วันที่ ${day}`;
}

function normalizeFermentationWeek_(value) {
  const raw = String(value ?? '').trim();
  if (!/^\d+$/.test(raw)) return '';
  const week = Number(raw);
  return Number.isInteger(week) && week >= 1 ? String(week) : '';
}

function normalizeFermentationDay_(value) {
  const raw = String(value ?? '').trim();
  if (!/^\d{1,2}$/.test(raw)) return '';
  const day = Number(raw);
  return Number.isInteger(day) && day >= 1 && day <= 31 ? String(day) : '';
}

function migrateFermentationWeekDayColumns_(sheet, headers) {
  const combinedCol = headers.indexOf('Week / วันที่ (มักเกิ้ล)');
  const weekCol = headers.indexOf('Week');
  const dayCol = headers.indexOf('วันที่ (มักเกิ้ล)');
  if (sheet.getLastRow() < 2) return;
  if (combinedCol < 0 && (weekCol < 0 || dayCol < 0)) return;

  const rows = sheet.getLastRow() - 1;
  const width = sheet.getLastColumn();
  const values = sheet.getRange(2, 1, rows, width).getValues();
  let changed = false;

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    let week = weekCol >= 0 ? normalizeFermentationWeek_(row[weekCol]) : '';
    let day = dayCol >= 0 ? normalizeFermentationDay_(row[dayCol]) : '';
    const combined = combinedCol >= 0 ? normalizeFermentationWeekDay_(row[combinedCol]) : '';

    // ข้อมูลเก่า: Week / วันที่ (มักเกิ้ล) -> แยกกลับเป็น Week + วันที่
    if ((!week || !day) && combined) {
      const m = combined.match(/^Week\s+(\d+)\s+—\s+วันที่\s+(\d+)$/i);
      if (m) {
        week = m[1];
        day = m[2];
        if (weekCol >= 0) { row[weekCol] = week; changed = true; }
        if (dayCol >= 0) { row[dayCol] = day; changed = true; }
      }
    }

    // ข้อมูลใหม่: Week + วันที่ -> สร้างค่า combined ไว้รองรับข้อมูลเดิม/ระบบอื่น
    if (week && day && combinedCol >= 0) {
      const normalized = `Week ${week} — วันที่ ${day}`;
      if (String(row[combinedCol] ?? '').trim() !== normalized) {
        row[combinedCol] = normalized;
        changed = true;
      }
    }
  }

  if (changed) {
    sheet.getRange(2, 1, rows, width).setValues(values);
  }
}

function saveFermentationBatch_(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = getOrCreateSheet_(ss, 'FERMENTATION');
    const headers = ensureHeaders_(sheet, [
      'ถังใบที่', 'Week / วันที่ (มักเกิ้ล)', 'Week', 'วันที่ (มักเกิ้ล)',
      'วันเดือนปี', 'เวลา (น.)', 'สถานะ', 'ปริมาณ', 'หน่วย', 'อัปเดตเมื่อ', 'รูปการทำงาน', 'รูปการทำงาน 2', 'รูปการทำงาน 3', 'รูปการทำงาน 4', 'รูปการทำงาน 5'
    ]);
    migrateFermentationWeekDayColumns_(sheet, headers);

    const recordDate = String(data.recordDate || '').trim();
    const recordTime = String(data.recordTime || '').trim();
    const updatedAt = String(data.updatedAt || '');
    const batchId = String(data.batchId || ('FER-' + Utilities.getUuid().slice(0,8).toUpperCase())).trim();
    const barrels = Array.isArray(data.barrels) ? data.barrels : [];
    const photos = Array.isArray(data.photos) ? data.photos : (data.photo ? [data.photo] : []);
    const allowedStatuses = [
      'พร้อมใช้ปรุงอาหาร', 'ยังไม่ได้ตักฟอง', 'ตักฟองออกหมดแล้ว', 'ยังไม่กรอง',
      'รสชาติตรงตามสูตรแล้ว', 'รสชาติยังไม่ตรงตามสูตร', 'ต้องกรองใหม่อีกครั้ง'
    ];

    if (!/^\d{4}-\d{2}-\d{2}$/.test(recordDate)) throw new Error('วันเดือนปีไม่ถูกต้อง');
    if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(recordTime)) throw new Error('เวลาต้องเป็นรูปแบบ 24 ชั่วโมง เช่น 14:30');
    if (barrels.length !== 8) throw new Error('ต้องส่งข้อมูลถังหมักครบทั้ง 8 ถัง');
    if (photos.length > 5) throw new Error('รูปภาพการตรวจสอบเลือกได้สูงสุด 5 รูป');

    const seen = new Set();
    barrels.forEach((item, index) => {
      const barrelNo = Number(item.barrelNo);
      const week = normalizeFermentationWeek_(item.week);
      const muggleDate = normalizeFermentationDay_(item.muggleDate);
      const status = String(item.status || '').trim();
      const quantity = Number(item.quantity);
      if (!(barrelNo >= 1 && barrelNo <= 8 && Number.isInteger(barrelNo))) throw new Error(`ถังรายการที่ ${index + 1} ไม่ถูกต้อง`);
      if (seen.has(barrelNo)) throw new Error(`ถังใบที่ ${barrelNo} ซ้ำกัน`);
      seen.add(barrelNo);
      if (!week) throw new Error(`ถังใบที่ ${barrelNo}: Week ไม่ถูกต้อง`);
      if (!muggleDate) throw new Error(`ถังใบที่ ${barrelNo}: วันที่ต้องเป็นเลข 1–31`);
      if (!allowedStatuses.includes(status)) throw new Error(`ถังใบที่ ${barrelNo}: สถานะไม่ถูกต้อง`);
      if (!(Number.isFinite(quantity) && quantity >= 0 && quantity <= 3000)) throw new Error(`ถังใบที่ ${barrelNo}: ปริมาณต้องอยู่ระหว่าง 0–3000 G`);
    });
    for (let n = 1; n <= 8; n++) if (!seen.has(n)) throw new Error(`ไม่มีข้อมูลถังใบที่ ${n}`);

    // ถ้ามีรูป ให้ อัปโหลด 1–5 รูป แล้วใช้ชุดรูปเดียวกันกับทั้ง 8 แถว; ถ้าไม่มีรูปให้บันทึกได้ตามปกติ
    const photoUrls = photos.map((photo, index) => {
      const url = saveWorkPhoto_(photo, 'FERMENTATION-' + recordDate.replace(/-/g, '') + '-' + recordTime.replace(':', '') + '-' + (index + 1));
      if (!url) throw new Error(`อัปโหลดรูปการตรวจสอบรูปที่ ${index + 1} ไม่สำเร็จ`);
      return url;
    });

    const values = sheet.getLastRow() > 1
      ? sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues()
      : [];
    const barrelCol = headers.indexOf('ถังใบที่');
    const rowMap = new Map();
    values.forEach((row, i) => { const n = Number(row[barrelCol]); if (n >= 1 && n <= 8 && !rowMap.has(n)) rowMap.set(n, i + 2); });

    barrels.forEach(item => {
      const barrelNo = Number(item.barrelNo);
      const week = normalizeFermentationWeek_(item.week);
      const muggleDate = normalizeFermentationDay_(item.muggleDate);
      const status = String(item.status).trim();
      const quantity = Number(item.quantity);
      const out = Array(headers.length).fill('');
      const put = (header, value) => { const col = headers.indexOf(header); if (col >= 0) out[col] = value; };
      put('ถังใบที่', barrelNo);
      put('Week / วันที่ (มักเกิ้ล)', `Week ${week} — วันที่ ${muggleDate}`);
      put('Week', week); put('วันที่ (มักเกิ้ล)', muggleDate);
      put('วันเดือนปี', recordDate); put('เวลา (น.)', recordTime);
      put('สถานะ', status); put('ปริมาณ', quantity); put('หน่วย', 'G');
      put('อัปเดตเมื่อ', updatedAt || Utilities.formatDate(new Date(), Session.getScriptTimeZone() || MUGGLE_TIME_ZONE, 'dd/MM/yyyy HH:mm') + ' น.');
      put('รูปการทำงาน', photoUrls[0] || '');
      for (let i = 1; i < 5; i++) put('รูปการทำงาน ' + (i + 1), photoUrls[i] || '');
      const row = rowMap.get(barrelNo);
      const range = row ? sheet.getRange(row, 1, 1, headers.length) : sheet.getRange(sheet.getLastRow() + 1, 1, 1, headers.length);
      range.setNumberFormat('@'); range.setValues([out]);
    });

    // เก็บประวัติแยกจาก FERMENTATION เพื่อไม่ให้การอัปเดตสถานะล่าสุดทับประวัติเดิม
    const historySheet = getOrCreateSheet_(ss, 'FERMENTATION HISTORY');
    const historyHeaders = ensureHeaders_(historySheet, [
      'Batch ID','วันเดือนปี','เวลา (น.)','ถังใบที่','Week','วันที่ (มักเกิ้ล)',
      'สถานะ','ปริมาณ','หน่วย','รูปการทำงาน','รูปการทำงาน 2','รูปการทำงาน 3','รูปการทำงาน 4','รูปการทำงาน 5','บันทึกเมื่อ','เหตุผลการลบ'
    ]);
    const historyValues = barrels.map(item => {
      const row = Array(historyHeaders.length).fill('');
      const putH = (header, value) => { const col = historyHeaders.indexOf(header); if (col >= 0) row[col] = value; };
      const barrelNo = Number(item.barrelNo);
      const week = normalizeFermentationWeek_(item.week);
      const muggleDate = normalizeFermentationDay_(item.muggleDate);
      const status = String(item.status).trim();
      const quantity = Number(item.quantity);
      putH('Batch ID', batchId);
      putH('วันเดือนปี', recordDate);
      putH('เวลา (น.)', recordTime);
      putH('ถังใบที่', barrelNo);
      putH('Week', week);
      putH('วันที่ (มักเกิ้ล)', muggleDate);
      putH('สถานะ', status);
      putH('ปริมาณ', quantity);
      putH('หน่วย', 'G');
      putH('รูปการทำงาน', photoUrls[0] || '');
      for (let i = 1; i < 5; i++) putH('รูปการทำงาน ' + (i + 1), photoUrls[i] || '');
      putH('บันทึกเมื่อ', updatedAt || Utilities.formatDate(new Date(), Session.getScriptTimeZone() || MUGGLE_TIME_ZONE, 'dd/MM/yyyy HH:mm') + ' น.');
      return row;
    });
    if (historyValues.length) historySheet.getRange(historySheet.getLastRow()+1,1,historyValues.length,historyHeaders.length).setValues(historyValues);
    SpreadsheetApp.flush();
    return {ok:true, saved:8, recordDate, recordTime, photoUrls, batchId};
  } finally {
    lock.releaseLock();
  }
}


function deleteFermentationHistory_(data) {
  if (String(data.password || '') !== ADMIN_PASSWORD) throw new Error('Password ไม่ถูกต้อง');
  const batchId = String(data.batchId || '').trim();
  const reason = String(data.reason || '').trim();
  if (!batchId) throw new Error('ไม่พบรหัสชุดประวัติ');
  if (!reason) throw new Error('กรุณาระบุเหตุผลการลบ');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('FERMENTATION HISTORY');
    if (!sheet) throw new Error('ไม่พบแท็บ FERMENTATION HISTORY');
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) throw new Error('ยังไม่มีประวัติการตรวจสอบ');
    const headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(String);
    const batchCol = headers.indexOf('Batch ID');
    const reasonCol = headers.indexOf('เหตุผลการลบ');
    if (batchCol < 0) throw new Error('ไม่พบคอลัมน์ Batch ID');
    const values = sheet.getRange(2,1,lastRow-1,sheet.getLastColumn()).getValues();
    const keep = [];
    let deleted = 0;
    values.forEach(row => {
      if (String(row[batchCol] || '').trim() === batchId) {
        deleted++;
      } else {
        keep.push(row);
      }
    });
    if (!deleted) throw new Error('ไม่พบประวัติชุดที่ต้องการลบ');
    if (lastRow > 1) sheet.getRange(2,1,lastRow-1,sheet.getLastColumn()).clearContent();
    if (keep.length) sheet.getRange(2,1,keep.length,sheet.getLastColumn()).setValues(keep);
    SpreadsheetApp.flush();
    return {ok:true, batchId, deletedRows:deleted, reason};
  } finally {
    lock.releaseLock();
  }
}

function saveFermentation_(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = getOrCreateSheet_(ss, 'FERMENTATION');
    const headers = ensureHeaders_(sheet, [
      'ถังใบที่', 'Week / วันที่ (มักเกิ้ล)', 'Week', 'วันที่ (มักเกิ้ล)',
      'วันเดือนปี', 'เวลา (น.)', 'สถานะ', 'ปริมาณ', 'หน่วย', 'อัปเดตเมื่อ'
    ]);

    // แปลงข้อมูลเก่าให้เข้ากับโครงสร้างใหม่ โดยไม่ลบข้อมูลเดิม
    migrateFermentationWeekDayColumns_(sheet, headers);

    const barrelNo = Number(data.barrelNo);
    const week = normalizeFermentationWeek_(data.week);
    const muggleDate = normalizeFermentationDay_(data.muggleDate);
    const recordDate = String(data.recordDate || '').trim();
    const recordTime = String(data.recordTime || '').trim();
    const status = String(data.status || '').trim();
    const quantity = Number(data.quantity);
    const allowedStatuses = [
      'พร้อมใช้ปรุงอาหาร',
      'ยังไม่ได้ตักฟอง',
      'ตักฟองออกหมดแล้ว',
      'ยังไม่กรอง',
      'รสชาติตรงตามสูตรแล้ว',
      'รสชาติยังไม่ตรงตามสูตร',
      'ต้องกรองใหม่อีกครั้ง'
    ];

    if (!(barrelNo >= 1 && barrelNo <= 8 && Number.isInteger(barrelNo))) {
      throw new Error('ถังหมักต้องอยู่ระหว่างถังใบที่ 1–8');
    }
    if (!week) throw new Error('Week ต้องเป็นจำนวนเต็มตั้งแต่ 1 ขึ้นไป');
    if (!muggleDate) throw new Error('วันที่ต้องเป็นเลข 1–31 เช่น 1, 2, 3, 4');
    if (!recordDate) throw new Error('กรุณากรอกวันเดือนปี');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(recordDate)) throw new Error('วันเดือนปีไม่ถูกต้อง');
    if (!recordTime) throw new Error('กรุณากรอกเวลา');
    if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(recordTime)) throw new Error('เวลาต้องเป็นรูปแบบ 24 ชั่วโมง เช่น 14:30');
    if (!allowedStatuses.includes(status)) throw new Error('สถานะถังหมักไม่ถูกต้อง');
    if (!(Number.isFinite(quantity) && quantity >= 0 && quantity <= 3000)) {
      throw new Error('ปริมาณต้องอยู่ระหว่าง 0–3000 G');
    }

    const tz = Session.getScriptTimeZone() || MUGGLE_TIME_ZONE;
    const updatedAt = String(data.updatedAt || Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm') + ' น.');
    const weekDay = `Week ${week} — วันที่ ${muggleDate}`;

    const lastRow = sheet.getLastRow();
    let targetRow = -1;
    if (lastRow > 1) {
      const values = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
      const barrelCol = headers.indexOf('ถังใบที่');
      for (let i = 0; i < values.length; i++) {
        if (Number(values[i][barrelCol]) === barrelNo) {
          targetRow = i + 2;
          break;
        }
      }
    }

    const out = Array(headers.length).fill('');
    const put = (header, value) => {
      const col = headers.indexOf(header);
      if (col >= 0) out[col] = value;
    };
    put('ถังใบที่', barrelNo);
    put('Week / วันที่ (มักเกิ้ล)', weekDay);
    put('Week', week);
    put('วันที่ (มักเกิ้ล)', muggleDate);
    put('วันเดือนปี', recordDate);
    put('เวลา (น.)', recordTime);
    put('สถานะ', status);
    put('ปริมาณ', quantity);
    put('หน่วย', 'G');
    put('อัปเดตเมื่อ', updatedAt);

    const range = targetRow > 0
      ? sheet.getRange(targetRow, 1, 1, headers.length)
      : sheet.getRange(sheet.getLastRow() + 1, 1, 1, headers.length);
    range.setNumberFormat('@');
    range.setValues([out]);
    SpreadsheetApp.flush();

    return {
      ok: true,
      barrelNo,
      week: Number(week),
      muggleDate: Number(muggleDate),
      recordDate,
      recordTime,
      weekDay,
      status,
      quantity,
      unit: 'G',
      updatedAt
    };
  } finally {
    lock.releaseLock();
  }
}

function saveWorkBatchV4_(data){
 const lock=LockService.getScriptLock();lock.waitLock(30000);let writeAttempted=false;
 try{
   const ss=SpreadsheetApp.openById(SPREADSHEET_ID),ws=getOrCreateSheet_(ss,'WORK LOG');
   const requestId=String(data.clientRequestId||'').trim();if(!/^[A-Za-z0-9-]{8,120}$/.test(requestId))throw new Error('Client Request ID ไม่ถูกต้อง');
   if(!Array.isArray(data.tasks)||!data.tasks.length||data.tasks.length>20)throw new Error('ต้องมี 1–20 การทำงาน');
   const headers=ensureWorkHeadersV4_(ws);
   // Search both live and archived rows so a retry cannot resurrect deleted tasks.
   const seen=[];[ws,ss.getSheetByName('DELETED WORK LOG')].forEach(s=>{if(!s||s.getLastRow()<2)return;const h=s.getRange(1,1,1,s.getLastColumn()).getValues()[0].map(String);s.getRange(2,1,s.getLastRow()-1,h.length).getValues().forEach(r=>{if(String(valueByHeader_(r,h,'Client Request ID'))===requestId)seen.push({id:String(valueByHeader_(r,h,'Work ID')),size:Number(valueByHeader_(r,h,'Batch Size'))});});});
   const unique=[...new Set(seen.map(x=>x.id).filter(Boolean))];if(seen.length){if(unique.length===data.tasks.length&&seen.every(x=>x.size===data.tasks.length))return {ok:true,count:unique.length,workIds:unique,clientRequestId:requestId,duplicate:true,stockChanged:false};return {ok:false,retryUnsafe:true,error:'พบคำขอเดิมที่ไม่สมบูรณ์ กรุณาตรวจประวัติก่อนส่งใหม่'};}
   const date=normalizeMuggleDateText_(data.muggleDate);if(!WIZARD_DAYS.includes(data.magicalDay))throw new Error('วันผู้วิเศษไม่ถูกต้อง');if(!/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(String(data.icTime)))throw new Error('เวลา IC ไม่ถูกต้อง');
   const recorder=String(data.recorder||'').trim();const mem=ss.getSheetByName('MEMBER');if(!mem||mem.getLastRow()<2||mem.getLastColumn()<3||!mem.getRange(2,3,mem.getLastRow()-1,1).getDisplayValues().some(r=>String(r[0]).trim()===recorder))throw new Error('ไม่พบชื่อผู้ลงบันทึกใน MEMBER');
   const cat=ensureWorkOptionsV4_(ss);const raw=cat.getDataRange().getDisplayValues();const th=raw[0].indexOf('ประเภทการทำงาน'),nh=raw[0].indexOf('รายการ');if(th<0||nh<0)throw new Error('หัวตาราง WORK LOG OPTIONS ไม่ถูกต้อง');
   const catalogs={};raw.slice(1).forEach(r=>{const type=String(r[th]).trim(),name=String(r[nh]).trim();if(WORK_RULES_V4[type]?.items&&name&&!name.includes('|'))(catalogs[type]||(catalogs[type]=new Set())).add(name);});
   const targetsBySheet={};
   const valid=data.tasks.map((task,i)=>{
     const type=String(task.workType||'').trim(),rule=Object.prototype.hasOwnProperty.call(WORK_RULES_V4,type)?WORK_RULES_V4[type]:null;if(!rule)throw new Error('ประเภทงานไม่ถูกต้อง: '+(i+1));
     let ids=[],names=[];if(rule.target){
       if(!targetsBySheet[rule.target]){const s=ss.getSheetByName(rule.target);if(!s)throw new Error('ไม่พบแท็บ '+rule.target);const rows=s.getDataRange().getDisplayValues(),h=rows[0];const idCol=h.indexOf('ID');const nameCol=(rule.target==='BEASTS'?['Name','Target Name','รายการ']:['พืช/ผัก','Name','Target Name','รายการ']).map(n=>h.indexOf(n)).find(n=>n>=0);if(idCol<0||nameCol===undefined)throw new Error('หัวตารางเป้าหมายไม่ถูกต้อง');targetsBySheet[rule.target]=new Map(rows.slice(1).map(r=>[String(r[idCol]).trim(),String(r[nameCol]).trim()]).filter(r=>r[0]&&r[1]));}
       ids=[...new Set((Array.isArray(task.targetIds)?task.targetIds:[]).map(x=>String(x).trim()).filter(Boolean))];const map=targetsBySheet[rule.target];if(!ids.length||ids.some(id=>!map.has(id)))throw new Error('งานที่ '+(i+1)+': เป้าหมายไม่ถูกต้อง');names=ids.map(id=>map.get(id));
     }
     let items=[];if(rule.items){if(!Array.isArray(task.items)||!task.items.length||task.items.length>20)throw new Error('งานที่ '+(i+1)+': ต้องมี 1–20 รายการ');items=task.items.map(x=>{const name=String(x.name||'').trim(),qty=Number(x.qty);if(!catalogs[type]?.has(name)||!Number.isFinite(qty)||qty<=0)throw new Error('งานที่ '+(i+1)+': รายการหรือจำนวนไม่ถูกต้อง (ตรวจ WORK LOG OPTIONS)');return {name,qty};});}
     return {type,rule,ids,names,items};
   });
   const photos=Array.isArray(data.photos)?data.photos:[];if(!photos.length||photos.length>5||photos.some(p=>!p||!p.data))throw new Error('ต้องแนบรูป 1–5 รูป');
   const first=Number(nextWorkId_(ss,ws).slice(1)),workIds=valid.map((_,i)=>'W'+String(first+i).padStart(4,'0'));
   // Shared photos uploaded only once. No inventory reads or writes in this path.
   const urls=saveWorkPhotos_(photos,workIds[0]);
   const rows=valid.map((t,i)=>{const row=blankRow_(headers.length);const put=(k,v)=>setCell_(row,headers,k,v);
     put('Category','บันทึกการทำงาน');put('Work ID',workIds[i]);put('วันที่ (มักเกิ้ล)',date);put('วันผู้วิเศษ',data.magicalDay);put('เวลา (IC)',data.icTime);put('ประเภทการทำงาน',t.type);put('Target ID',t.ids.join(' | '));put('Target Name',t.names.join(' | '));put('ผู้ลงบันทึก',recorder);put('Client Request ID',requestId);put('รูปการทำงาน',urls.join(' | '));put('Work Log Version','4');put('Batch Size',valid.length);put('Batch Position',i+1);
     if(t.rule.items){put(t.rule.items==='used'?'ของที่ใช้':'ของที่ได้รับ',t.items.map(x=>x.name).join(' | '));put(t.rule.items==='used'?'จำนวนของที่ใช้':'จำนวนของที่ได้รับ',t.items.map(x=>x.qty).join(' | '));}return row;});
   const start=ws.getLastRow()+1;ensureGridV4_(ws,start+rows.length-1,headers.length);const dateCol=headers.indexOf('วันที่ (มักเกิ้ล)')+1;ws.getRange(start,dateCol,rows.length,1).setNumberFormat('@');ws.getRange(start,headers.indexOf('เวลา (IC)')+1,rows.length,1).setNumberFormat('@');writeAttempted=true;ws.getRange(start,1,rows.length,headers.length).setValues(rows);SpreadsheetApp.flush();
   return {ok:true,count:rows.length,workIds,clientRequestId:requestId,stockChanged:false};
 }catch(err){if(writeAttempted)return {ok:false,retryUnsafe:true,error:'ยังยืนยันผลการบันทึกไม่ได้: '+String(err.message||err)};throw err;}finally{lock.releaseLock();}
}

function normalizeTargets_(data) {
  const ids = Array.isArray(data && data.targetIds)
    ? data.targetIds.map(x => String(x || '').trim()).filter(Boolean)
    : (data && data.targetId ? String(data.targetId).split('|').map(x => x.trim()).filter(Boolean) : []);
  const names = Array.isArray(data && data.targetNames)
    ? data.targetNames.map(x => String(x || '').trim()).filter(Boolean)
    : (data && data.targetName ? String(data.targetName).split('|').map(x => x.trim()).filter(Boolean) : []);
  return { ids, names };
}

function saveWorkPhotos_(photos, workId) {
  if (!Array.isArray(photos)) photos = photos ? [photos] : [];
  photos = photos.filter(Boolean);
  if (photos.length > 5) throw new Error('รูปการทำงานเลือกได้สูงสุด 5 รูป');
  const urls = [];
  photos.forEach((photo, index) => {
    const url = saveWorkPhoto_(photo, workId + '-' + (index + 1));
    if (!url) throw new Error('อัปโหลดรูปการทำงานรูปที่ ' + (index + 1) + ' ไม่สำเร็จ');
    urls.push(url);
  });
  return urls;
}

function saveWorkPhoto_(photo, workId) {
  photo = photo || {};

  // รองรับทั้ง {data: "..."} และ {base64: "..."} จากหน้าเว็บ
  let base64 = String(photo.data || photo.base64 || '').trim();
  if (!base64) return '';

  const mimeType = String(photo.mimeType || photo.type || 'image/jpeg').trim() || 'image/jpeg';
  if (!/^image\/(jpeg|jpg|png|webp)$/i.test(mimeType)) {
    throw new Error('รองรับเฉพาะ JPG, PNG หรือ WEBP');
  }

  // รองรับ Data URL เช่น data:image/jpeg;base64,xxxx
  if (base64.indexOf(',') >= 0 && /^data:/i.test(base64)) {
    base64 = base64.substring(base64.indexOf(',') + 1);
  }
  base64 = base64.replace(/\s/g, '');

  if (base64.length < 100) {
    throw new Error('ข้อมูลรูปภาพไม่สมบูรณ์');
  }
  if (base64.length > 12 * 1024 * 1024) {
    throw new Error('รูปภาพมีขนาดใหญ่เกินไป กรุณาเลือกรูปที่เล็กลง');
  }

  const WORK_PHOTOS_FOLDER_ID = '1vUYwKD8Ka-sh8yo93qpr5AiKW9MHwDse';

  let folder;
  try {
    folder = DriveApp.getFolderById(WORK_PHOTOS_FOLDER_ID);
  } catch (e) {
    throw new Error(
      'Apps Script เข้าถึงโฟลเดอร์ Google Drive ไม่ได้: ' +
      String(e.message || e)
    );
  }

  try {
    folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (sharingError) {
    console.warn('Folder sharing skipped: ' + sharingError.message);
  }

  let bytes;
  try {
    bytes = Utilities.base64Decode(base64);
  } catch (e) {
    throw new Error('ถอดรหัสรูปภาพไม่สำเร็จ กรุณาลองเลือกรูปใหม่');
  }

  const extension =
    /png/i.test(mimeType) ? 'png' :
    /webp/i.test(mimeType) ? 'webp' : 'jpg';

  const originalName = String(
    photo.name || ('WORK-' + workId + '.' + extension)
  ).trim();

  const safeName = originalName
    .replace(/[^a-zA-Z0-9._-]+/g, '_')
    .replace(/^_+|_+$/g, '') ||
    ('WORK-' + workId + '.' + extension);

  const blob = Utilities.newBlob(
    bytes,
    mimeType === 'image/jpg' ? 'image/jpeg' : mimeType,
    workId + '-' + safeName
  );

  let file;
  try {
    file = folder.createFile(blob);
  } catch (e) {
    throw new Error(
      'สร้างไฟล์รูปใน Google Drive ไม่สำเร็จ: ' +
      String(e.message || e)
    );
  }

  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (sharingError) {
    console.warn('File sharing skipped: ' + sharingError.message);
  }

  const fileId = file.getId();

  return 'https://drive.google.com/thumbnail?id=' +
    encodeURIComponent(fileId) + '&sz=w1200';
}

function normalizeMuggleDateText_(value){
 const raw=String(value??'').trim(),m=raw.match(/^(\d{4})-(\d{2})-(\d{2})$/);if(!m)throw new Error('วันที่ (มักเกิ้ล) ต้องเป็นวัน/เดือน/ปีที่ถูกต้อง');const y=Number(m[1]),mo=Number(m[2]),d=Number(m[3]),check=new Date(Date.UTC(y,mo-1,d));if(check.getUTCFullYear()!==y||check.getUTCMonth()!==mo-1||check.getUTCDate()!==d)throw new Error('วันที่ (มักเกิ้ล) ไม่ถูกต้อง');return raw;
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
function ensureHeaders_(sheet, expected) {
  // รักษาคอลัมน์เดิมทั้งหมด และเติมคอลัมน์ที่ระบบต้องใช้ซึ่งยังไม่มีจริง
  // สำคัญ: ถ้า WORK LOG มีหัวตารางเดิมครบอยู่แล้ว แต่ไม่มี "รูปการทำงาน"
  // ต้องเพิ่มหัวข้อนี้ต่อท้าย ไม่เช่นนั้น setCell_ จะหาไม่เจอและ URL จะหายไป
  if (!sheet.getLastRow()) {
    sheet.getRange(1, 1, 1, expected.length).setValues([expected]);
    return expected.slice();
  }

  const currentLastCol = Math.max(sheet.getLastColumn(), 1);
  const existing = sheet.getRange(1, 1, 1, currentLastCol).getValues()[0].map(v => String(v || '').trim());
  const headers = existing.slice();

  // เติมช่องว่างที่อยู่ในตำแหน่งเดิมก่อน เพื่อไม่ย้าย schema เดิม
  expected.forEach((h, i) => {
    if (!headers[i]) headers[i] = h;
  });

  // ถ้าหัวข้อที่ต้องการยังไม่มีทุกตำแหน่ง ให้ append ต่อท้าย
  for (const h of expected) {
    if (headers.indexOf(h) < 0) headers.push(h);
  }

  if (headers.length > currentLastCol) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return headers;
}
function blankRow_(length) { return Array.from({ length }, () => ''); }
function setCell_(row, headers, name, value) { const i = headers.indexOf(name); if (i >= 0) row[i] = value; }
function findHeader_(headers, names) { for (const n of names) { const i = headers.indexOf(n); if (i >= 0) return i; } return -1; }

function findInventoryItem_(sheet, headers, id, name) {
  const idCol = findHeader_(headers, ['ID', 'Item ID']);
  const nameCol = findHeader_(headers, ['รายการ', 'Name', 'Item']);
  const qtyCol = findHeader_(headers, ['จำนวน', 'Quantity']);
  const unitCol = findHeader_(headers, ['หน่วย', 'Unit']);
  if (nameCol < 0 || qtyCol < 0) return null;
  const count = Math.max(sheet.getLastRow() - 1, 0);
  const values = count ? sheet.getRange(2, 1, count, headers.length).getValues() : [];
  for (let r = 0; r < values.length; r++) {
    const row = values[r];
    const rowId = idCol >= 0 ? String(row[idCol] || '').trim() : '';
    const rowName = String(row[nameCol] || '').trim();
    if ((id && rowId === String(id).trim()) || (name && rowName === String(name).trim())) {
      return { row: r + 2, id: rowId, name: rowName, quantity: row[qtyCol], unit: unitCol >= 0 ? String(row[unitCol] || '') : '', quantityCol: qtyCol + 1 };
    }
  }
  return null;
}
function getOutstandingWithdrawn_(sheet, headers, itemId, itemName) {
  const count = Math.max(sheet.getLastRow() - 1, 0);
  if (!count) return 0;
  const values = sheet.getRange(2, 1, count, headers.length).getValues();
  let withdrawn = 0, returned = 0;
  for (const row of values) {
    const id = String(valueByHeader_(row, headers, 'Item ID') || '').trim();
    const name = String(valueByHeader_(row, headers, 'รายการ') || '').trim();
    if (!((itemId && id === String(itemId).trim()) || (itemName && name === String(itemName).trim()))) continue;
    const type = String(valueByHeader_(row, headers, 'ประเภท') || '').trim();
    const qty = toNumber_(valueByHeader_(row, headers, 'จำนวน'));
    if (type === 'เบิก') withdrawn += qty;
    if (type === 'คืน') returned += qty;
    if (type === 'ปรับเพิ่ม' && String(valueByHeader_(row, headers, 'หมายเหตุ') || '').includes('ย้อนรายการ: เบิก')) withdrawn -= qty;
    if (type === 'ปรับลด' && String(valueByHeader_(row, headers, 'หมายเหตุ') || '').includes('ย้อนรายการ: คืน')) returned -= qty;
  }
  return Math.max(0, withdrawn - returned);
}
function buildWorkInventoryMap_(row, headers, nameHeader, qtyHeader) {
  const names=String(valueByHeader_(row,headers,nameHeader)||'').split(' | ').map(x=>x.trim()).filter(Boolean);
  const qtys=String(valueByHeader_(row,headers,qtyHeader)||'').split(' | ').map(x=>toNumber_(x));
  const map={};
  names.forEach((name,i)=>{
    const qty=qtys[i]||0;
    if(qty>0) map[name]=toNumber_(map[name])+qty;
  });
  return map;
}
function appendInventoryLog_(sheet, headers, tx) {
  const row = blankRow_(headers.length);
  setCell_(row, headers, 'Transaction ID', tx.txId); setCell_(row, headers, 'วันที่ (มักเกิ้ล)', tx.dateValue);
  setCell_(row, headers, 'เวลา (IC)', tx.time); setCell_(row, headers, 'ประเภท', tx.type); setCell_(row, headers, 'Item ID', tx.itemId);
  setCell_(row, headers, 'รายการ', tx.name); setCell_(row, headers, 'จำนวน', tx.qty); setCell_(row, headers, 'หน่วย', tx.unit);
  setCell_(row, headers, 'Work ID', tx.workId); setCell_(row, headers, 'ผู้ลงบันทึก', tx.recorder); setCell_(row, headers, 'หมายเหตุ', tx.note || '');
  sheet.appendRow(row);
  const dateCol = headers.indexOf('วันที่ (มักเกิ้ล)') + 1;
  if (dateCol > 0) sheet.getRange(sheet.getLastRow(), dateCol).setNumberFormat('@');
}
function nextWorkId_(ss, workSheet) {
  const values = [];
  const collect = (sheet) => {
    if (!sheet || sheet.getLastRow() < 2) return;
    const headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0].map(String);
    const col = headers.indexOf('Work ID');
    if (col < 0) return;
    const rows = sheet.getRange(2, col + 1, sheet.getLastRow() - 1, 1).getValues().flat();
    rows.forEach(v => {
      const m = String(v || '').match(/(\d+)$/);
      if (m) values.push(Number(m[1]));
    });
  };
  collect(workSheet);
  collect(ss.getSheetByName('DELETED WORK LOG'));
  return 'W' + String((values.length ? Math.max.apply(null, values) : 0) + 1).padStart(4, '0');
}

function nextId_(sheet, headerName, prefix, width) {
  const headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0].map(String);
  const col = headers.indexOf(headerName);
  if (col < 0 || sheet.getLastRow() < 2) return prefix + String(1).padStart(width, '0');
  const values = sheet.getRange(2, col + 1, sheet.getLastRow() - 1, 1).getValues().flat();
  let max = 0; values.forEach(v => { const m = String(v || '').match(/(\d+)$/); if (m) max = Math.max(max, Number(m[1])); });
  return prefix + String(max + 1).padStart(width, '0');
}
function toNumber_(v) { if (typeof v === 'number') return v; const n = Number(String(v || '').replace(/,/g, '').trim()); return Number.isFinite(n) ? n : 0; }
function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }

// ============================================================
// ADMIN: Password permission + Work Log cancellation
// ============================================================
const ADMIN_PASSWORD = 'Meduza2014';
function adminStatus_() { return {ok:true,isAdmin:false,auth:'password'}; }
function ensureColumn_(sheet, headers, name) { let i=headers.indexOf(name); if(i>=0)return i+1; const c=sheet.getLastColumn()+1; sheet.getRange(1,c).setValue(name); return c; }
function valueByHeader_(row, headers, name) { const i=headers.indexOf(name); return i>=0?row[i]:''; }
function deleteInventoryHistory_(data) {
  if (String(data.password || '') !== ADMIN_PASSWORD) throw new Error('Password ไม่ถูกต้อง');
  const workId = String(data.workId || '').trim();
  const reason = String(data.reason || '').trim();
  if (!workId) throw new Error('ไม่พบ Work ID');
  if (!reason) throw new Error('กรุณาระบุเหตุผลการลบประวัติ');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let row=null,wh=[];
    for(const name of ['WORK LOG','DELETED WORK LOG']){
      const sheet=ss.getSheetByName(name);if(!sheet||sheet.getLastRow()<2)continue;
      const h=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(String);
      const found=sheet.getRange(2,1,sheet.getLastRow()-1,h.length).getValues().find(r=>String(valueByHeader_(r,h,'Work ID')).trim()===workId && String(valueByHeader_(r,h,'Work Log Version'))!=='4' && (name==='WORK LOG'||String(valueByHeader_(r,h,'Delete Without Stock'))==='YES'));
      if(found){row=found;wh=h;break;}
    }
    if(!row)throw new Error('ไม่พบประวัติคลังรุ่นเดิม: '+workId);
    const category=String(valueByHeader_(row,wh,'Category')||'').trim();
    const action = category === 'งานทั่วไป' ? 'เบิก' : category === 'เก็บผลผลิต' ? 'รับ' : '';
    if (!action) throw new Error('WORK LOG นี้ไม่มีประวัติการเบิก/รับที่สามารถลบได้');

    const ds = getOrCreateSheet_(ss, 'DELETED INVENTORY HISTORY');
    const dh = ensureHeaders_(ds, [
      'History ID', 'Deleted At', 'Deleted By', 'Work ID', 'ประเภท', 'เหตุผล'
    ]);
    const existing = ds.getLastRow() > 1
      ? ds.getRange(2, 1, ds.getLastRow() - 1, ds.getLastColumn()).getValues()
      : [];
    const existingRow = existing.find(r => String(valueByHeader_(r, dh, 'Work ID') || '').trim() === workId);
    if (existingRow) throw new Error('ประวัติรายการนี้ถูกลบออกจากหน้า Inventory ไปแล้ว');

    const out = blankRow_(dh.length);
    setCell_(out, dh, 'History ID', nextId_(ds, 'History ID', 'IH', 5));
    setCell_(out, dh, 'Deleted At', new Date());
    setCell_(out, dh, 'Deleted By', 'Password Admin');
    setCell_(out, dh, 'Work ID', workId);
    setCell_(out, dh, 'ประเภท', action);
    setCell_(out, dh, 'เหตุผล', reason);
    ds.appendRow(out);
    SpreadsheetApp.flush();

    // ลบเฉพาะ "การแสดงผล" ของประวัติ Inventory โดยไม่แตะ Stock และไม่แตะ WORK LOG
    return { ok: true, workId, action, deleted: true, stockChanged: false, workLogChanged: false };
  } finally {
    lock.releaseLock();
  }
}

function requestDeleteWork_(data) {
  const workId=String(data.workId||'').trim(), requester=String(data.requester||'').trim(), reason=String(data.reason||'').trim();
  if(!workId) throw new Error('ไม่พบ Work ID');
  if(!requester) throw new Error('กรุณาระบุชื่อผู้ขอลบ');
  if(!reason) throw new Error('กรุณาระบุเหตุผลการขอลบ');
  const lock=LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss=SpreadsheetApp.openById(SPREADSHEET_ID), ws=ss.getSheetByName('WORK LOG');
    const rs=getOrCreateSheet_(ss,'DELETE REQUESTS');
    const rh=ensureHeaders_(rs,['Request ID','Requested At','Work ID','ผู้ขอลบ','เหตุผล','Status','Reviewed At','Reviewed By','Admin Reason']);
    const wh=ws.getRange(1,1,1,Math.max(ws.getLastColumn(),1)).getValues()[0].map(String);
    const rows=ws.getLastRow()>1?ws.getRange(2,1,ws.getLastRow()-1,ws.getLastColumn()).getValues():[];
    const widCol=wh.indexOf('Work ID'), statusCol=wh.indexOf('Status');
    const row=rows.find(r=>String(r[widCol]||'').trim()===workId);
    if(!row) throw new Error('ไม่พบ WORK ID: '+workId);
    if(statusCol>=0 && String(row[statusCol]||'').toLowerCase()==='cancelled') throw new Error('รายการนี้ถูกยกเลิกแล้ว');
    const reqRows=rs.getLastRow()>1?rs.getRange(2,1,rs.getLastRow()-1,rs.getLastColumn()).getValues():[];
    const existing=reqRows.find(r=>String(valueByHeader_(r,rh,'Work ID')||'').trim()===workId && String(valueByHeader_(r,rh,'Status')||'').trim()==='PENDING');
    if(existing) throw new Error('รายการนี้มีคำขอลบที่รอแอดมินอยู่แล้ว');
    const reqId=nextId_(rs,'Request ID','D',5), out=blankRow_(rh.length);
    setCell_(out,rh,'Request ID',reqId); setCell_(out,rh,'Requested At',new Date()); setCell_(out,rh,'Work ID',workId); setCell_(out,rh,'ผู้ขอลบ',requester); setCell_(out,rh,'เหตุผล',reason); setCell_(out,rh,'Status','PENDING');
    rs.appendRow(out); SpreadsheetApp.flush(); return {ok:true,requestId:reqId};
  } finally { lock.releaseLock(); }
}
function approveDeleteRequest_(data) {
  if(String(data.password||'')!==ADMIN_PASSWORD) throw new Error('Password ไม่ถูกต้อง');
  const requestId=String(data.requestId||'').trim(), reason=String(data.reason||'').trim();
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID), rs=ss.getSheetByName('DELETE REQUESTS');
  if(!rs) throw new Error('ไม่พบแท็บ DELETE REQUESTS');
  const rh=rs.getRange(1,1,1,Math.max(rs.getLastColumn(),1)).getValues()[0].map(String);
  const rows=rs.getLastRow()>1?rs.getRange(2,1,rs.getLastRow()-1,rs.getLastColumn()).getValues():[];
  const idCol=rh.indexOf('Request ID'), statusCol=rh.indexOf('Status');
  let rowNo=-1,row=null; for(let i=0;i<rows.length;i++){if(String(rows[i][idCol]||'').trim()===requestId){rowNo=i+2;row=rows[i];break;}}
  if(rowNo<0) throw new Error('ไม่พบคำขอ: '+requestId);
  if(String(row[statusCol]||'')!=='PENDING') throw new Error('คำขอนี้ถูกดำเนินการแล้ว');
  const workId=String(valueByHeader_(row,rh,'Work ID')||'').trim();
  const result=cancelWorkLog_({workId,password:ADMIN_PASSWORD,reason:reason||String(valueByHeader_(row,rh,'เหตุผล')||'ลบตามคำขอ'),skipRequest:true,deleteSource:'DELETE REQUEST',requestId});
  setCell_(row,rh,'Status','APPROVED'); setCell_(row,rh,'Reviewed At',new Date()); setCell_(row,rh,'Reviewed By','Admin'); setCell_(row,rh,'Admin Reason',reason||'อนุมัติคำขอลบ');
  rs.getRange(rowNo,1,1,rh.length).setValues([row]); SpreadsheetApp.flush(); return {ok:true,requestId,workId,result};
}
function rejectDeleteRequest_(data) {
  if(String(data.password||'')!==ADMIN_PASSWORD) throw new Error('Password ไม่ถูกต้อง');
  const requestId=String(data.requestId||'').trim(), reason=String(data.reason||'').trim()||'ไม่อนุมัติ';
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID), rs=ss.getSheetByName('DELETE REQUESTS');
  if(!rs) throw new Error('ไม่พบแท็บ DELETE REQUESTS');
  const rh=rs.getRange(1,1,1,Math.max(rs.getLastColumn(),1)).getValues()[0].map(String), rows=rs.getLastRow()>1?rs.getRange(2,1,rs.getLastRow()-1,rs.getLastColumn()).getValues():[];
  const idCol=rh.indexOf('Request ID'), statusCol=rh.indexOf('Status'); let rowNo=-1,row=null;
  for(let i=0;i<rows.length;i++){if(String(rows[i][idCol]||'').trim()===requestId){rowNo=i+2;row=rows[i];break;}}
  if(rowNo<0) throw new Error('ไม่พบคำขอ: '+requestId);
  if(String(row[statusCol]||'')!=='PENDING') throw new Error('คำขอนี้ถูกดำเนินการแล้ว');
  setCell_(row,rh,'Status','REJECTED'); setCell_(row,rh,'Reviewed At',new Date()); setCell_(row,rh,'Reviewed By','Admin'); setCell_(row,rh,'Admin Reason',reason);
  rs.getRange(rowNo,1,1,rh.length).setValues([row]); SpreadsheetApp.flush(); return {ok:true,requestId};
}
function cancelWorkLog_(data) {
 if(String(data.password||'')!==ADMIN_PASSWORD)throw new Error('Password ไม่ถูกต้อง');
 const workId=String(data.workId||'').trim(),reason=String(data.reason||'').trim();if(!workId||!reason)throw new Error('กรุณาระบุ Work ID และเหตุผล');
 const lock=LockService.getScriptLock();lock.waitLock(30000);
 try{const ss=SpreadsheetApp.openById(SPREADSHEET_ID),ws=ss.getSheetByName('WORK LOG');if(!ws||ws.getLastRow()<2)throw new Error('ไม่พบ WORK LOG');
 const headers=ws.getRange(1,1,1,ws.getLastColumn()).getValues()[0].map(String),rows=ws.getRange(2,1,ws.getLastRow()-1,headers.length).getValues();const index=rows.findIndex(r=>String(valueByHeader_(r,headers,'Work ID')).trim()===workId);if(index<0)throw new Error('ไม่พบ WORK ID: '+workId);
 const row=rows[index],ds=getOrCreateSheet_(ss,'DELETED WORK LOG'),dh=ensureWorkHeadersV4_(ds,headers.concat(['Deleted At','Deleted By','Delete Reason','Delete Source','Delete Request ID','Delete Without Stock']));
 const already=ds.getLastRow()>1&&ds.getRange(2,1,ds.getLastRow()-1,dh.length).getValues().some(r=>String(valueByHeader_(r,dh,'Work ID')).trim()===workId);
 if(!already){const out=blankRow_(dh.length);headers.forEach((k,i)=>setCell_(out,dh,k,row[i]));setCell_(out,dh,'Deleted At',new Date());setCell_(out,dh,'Deleted By','Password Admin');setCell_(out,dh,'Delete Reason',reason);setCell_(out,dh,'Delete Source',data.deleteSource||'ADMIN DIRECT');setCell_(out,dh,'Delete Request ID',data.requestId||'');setCell_(out,dh,'Delete Without Stock','YES');ensureGridV4_(ds,ds.getLastRow()+1,dh.length);ds.appendRow(out);SpreadsheetApp.flush();}
 ws.deleteRow(index+2);SpreadsheetApp.flush();return {ok:true,workId,deleted:true,stockChanged:false,reverted:[]};
 }finally{lock.releaseLock();}

}
