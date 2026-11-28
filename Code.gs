/**
 * ศูนย์กลางเอกสาร กำหนดการ และปฏิทินการศึกษา
 * โรงเรียนวัดเชิงท่า — Google Apps Script Web App
 *
 * โครงสร้าง: หน้าเว็บ (index.html) อยู่บน GitHub Pages  ↔  ไฟล์นี้เป็น API หลังบ้าน
 *            ฐานข้อมูล + ไฟล์ทั้งหมดเก็บในโฟลเดอร์ Drive ROOT_FOLDER_ID
 *
 * วิธีติดตั้ง (ครั้งแรก):
 *  1) สร้างโปรเจกต์ใหม่ที่ script.google.com แล้ววางโค้ดนี้ใน Code.gs (ไม่ต้องมีไฟล์ HTML)
 *  2) เลือกฟังก์ชัน setup แล้วกด "เรียกใช้" (อนุญาตสิทธิ์) → สร้าง Sheet + โฟลเดอร์ย่อยในโฟลเดอร์หลักให้อัตโนมัติ
 *  3) ทำให้ใช้งานได้ > การทำให้ใช้งานได้รายการใหม่ > เว็บแอป
 *     - เรียกใช้ในฐานะ: ฉัน
 *     - ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน
 *  4) คัดลอก URL ที่ลงท้ายด้วย /exec ไปใส่ใน API_URL ในไฟล์ index.html บน GitHub
 *  รหัสผ่านผู้ดูแลเริ่มต้น: admin1234 (เปลี่ยนได้ในเมนูผู้ดูแล)
 */

const APP_NAME = 'ศูนย์กลางเอกสารและปฏิทิน โรงเรียนวัดเชิงท่า';
const SHEET_NAMES = { files: 'Files', announcements: 'Announcements', calendar: 'Calendar' };
const HEADERS = {
  files: ['id', 'name', 'category', 'description', 'fileId', 'url', 'mimeType', 'size', 'uploader', 'createdAt'],
  announcements: ['id', 'title', 'detail', 'date', 'time', 'location', 'type', 'pinned', 'createdAt'],
  calendar: ['id', 'title', 'startDate', 'endDate', 'type', 'detail', 'createdAt']
};
const TZ = 'Asia/Bangkok';

// โฟลเดอร์ Google Drive หลักที่ใช้เก็บฐานข้อมูลและไฟล์ทั้งหมด
const ROOT_FOLDER_ID = '1aflu82b2Sk3fP7aYwD_uQ7bqfThMUq1h';

/* ---------------- API สำหรับหน้าเว็บบน GitHub Pages ---------------- */
// ฟังก์ชันที่หน้าเว็บเรียกได้
const API = {
  getInitialData: getInitialData, login: login, logout: logout, changePassword: changePassword,
  uploadFile: uploadFile, updateFileInfo: updateFileInfo, deleteFile: deleteFile,
  saveAnnouncement: saveAnnouncement, deleteAnnouncement: deleteAnnouncement,
  saveEvent: saveEvent, deleteEvent: deleteEvent
};

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function runApi_(action, args) {
  try {
    if (!API[action]) throw new Error('ไม่พบคำสั่ง: ' + action);
    return json_({ ok: true, data: API[action].apply(null, args || []) });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}
// GET: ใช้อ่านข้อมูล / ทดสอบว่า API ทำงาน  เช่น .../exec?action=getInitialData
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'ping';
  if (action === 'ping') return json_({ ok: true, data: APP_NAME + ' API พร้อมใช้งาน' });
  return runApi_(action, []);
}
// POST: body = {"action":"...", "args":[...]}  (ส่งแบบ text/plain เพื่อเลี่ยง CORS preflight)
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'รูปแบบข้อมูลไม่ถูกต้อง' }); }
  return runApi_(body.action, body.args);
}

/* ---------------- ติดตั้งครั้งแรก ---------------- */
function setup() {
  const props = PropertiesService.getScriptProperties();

  // Spreadsheet
  let ss = null;
  const ssId = props.getProperty('SHEET_ID');
  if (ssId) { try { ss = SpreadsheetApp.openById(ssId); } catch (e) { ss = null; } }
  const root = DriveApp.getFolderById(ROOT_FOLDER_ID);
  if (!ss) {
    ss = SpreadsheetApp.create('ฐานข้อมูล ศูนย์กลางเอกสารและปฏิทิน');
    DriveApp.getFileById(ss.getId()).moveTo(root); // ย้ายฐานข้อมูลเข้าโฟลเดอร์หลัก
    props.setProperty('SHEET_ID', ss.getId());
  }
  Object.keys(HEADERS).forEach(function (key) {
    let sh = ss.getSheetByName(SHEET_NAMES[key]);
    if (!sh) sh = ss.insertSheet(SHEET_NAMES[key]);
    sh.getRange('A:Z').setNumberFormat('@'); // เก็บเป็นข้อความ กันวันที่เพี้ยน
    sh.getRange(1, 1, 1, HEADERS[key].length).setValues([HEADERS[key]])
      .setFontWeight('bold').setBackground('#dbeafe');
    sh.setFrozenRows(1);
  });
  ['Sheet1', 'แผ่น1', 'ชีต1'].forEach(function (n) {
    const s = ss.getSheetByName(n);
    if (s && ss.getSheets().length > 1) ss.deleteSheet(s);
  });

  // Drive folder: เก็บไฟล์แชร์ในโฟลเดอร์ย่อย "ไฟล์เอกสาร" ภายในโฟลเดอร์หลัก (แยกตามหมวดหมู่อัตโนมัติ)
  let folder = null;
  const folderId = props.getProperty('FOLDER_ID');
  if (folderId) { try { folder = DriveApp.getFolderById(folderId); } catch (e) { folder = null; } }
  if (!folder) {
    const it = root.getFoldersByName('ไฟล์เอกสาร');
    folder = it.hasNext() ? it.next() : root.createFolder('ไฟล์เอกสาร');
    props.setProperty('FOLDER_ID', folder.getId());
  }

  if (!props.getProperty('ADMIN_PASS')) props.setProperty('ADMIN_PASS', 'admin1234');

  Logger.log('ติดตั้งเรียบร้อย');
  Logger.log('Sheet: ' + ss.getUrl());
  Logger.log('Folder: ' + folder.getUrl());
}

/* ---------------- Helpers ---------------- */
function getSS_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) { setup(); return getSS_(); }
  return SpreadsheetApp.openById(id);
}
function getSheet_(key) { return getSS_().getSheetByName(SHEET_NAMES[key]); }
function getFolder_() {
  const id = PropertiesService.getScriptProperties().getProperty('FOLDER_ID');
  if (!id) { setup(); return getFolder_(); }
  return DriveApp.getFolderById(id);
}
function getSubFolder_(name) {
  const parent = getFolder_();
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function uid_() { return Utilities.getUuid().slice(0, 8); }

function readAll_(key) {
  const sh = getSheet_(key);
  const values = sh.getDataRange().getValues();
  const head = values.shift() || [];
  return values.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    const o = {};
    head.forEach(function (h, i) { o[h] = cell_(r[i]); });
    return o;
  });
}

// แปลงค่าจากชีตเป็นข้อความ (Sheets อาจแปลงข้อความวันที่เป็น Date อัตโนมัติ)
function cell_(v) {
  if (v === null || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    const t = Utilities.formatDate(v, TZ, 'HH:mm:ss');
    return Utilities.formatDate(v, TZ, 'yyyy-MM-dd') + (t === '00:00:00' ? '' : ' ' + t);
  }
  return String(v);
}

function findRow_(sh, id) {
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 1;
  return -1;
}

function saveRecord_(key, obj) {
  const sh = getSheet_(key);
  const head = HEADERS[key];
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    let row = obj.id ? findRow_(sh, obj.id) : -1;
    if (row === -1) {
      obj.id = obj.id || uid_();
      obj.createdAt = now_();
      sh.appendRow(head.map(function (h) { return obj[h] === undefined ? '' : String(obj[h]); }));
    } else {
      const old = sh.getRange(row, 1, 1, head.length).getValues()[0];
      const vals = head.map(function (h, i) { return obj[h] === undefined ? cell_(old[i]) : String(obj[h]); });
      sh.getRange(row, 1, 1, head.length).setValues([vals]);
    }
    return obj;
  } finally { lock.releaseLock(); }
}

function deleteRecord_(key, id) {
  const sh = getSheet_(key);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const row = findRow_(sh, id);
    if (row > 0) sh.deleteRow(row);
    return true;
  } finally { lock.releaseLock(); }
}

/* ---------------- สิทธิ์ผู้ดูแล ---------------- */
function login(pass) {
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASS') || 'admin1234';
  if (String(pass) !== real) throw new Error('รหัสผ่านไม่ถูกต้อง');
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('tk_' + token, '1', 21600); // 6 ชั่วโมง
  return token;
}
function logout(token) { CacheService.getScriptCache().remove('tk_' + token); return true; }
function checkToken_(token) {
  if (!token || !CacheService.getScriptCache().get('tk_' + token)) {
    throw new Error('หมดเวลาการเข้าสู่ระบบ กรุณาเข้าสู่ระบบผู้ดูแลอีกครั้ง');
  }
}
function changePassword(token, newPass) {
  checkToken_(token);
  if (!newPass || String(newPass).length < 4) throw new Error('รหัสผ่านต้องยาวอย่างน้อย 4 ตัวอักษร');
  PropertiesService.getScriptProperties().setProperty('ADMIN_PASS', String(newPass));
  return true;
}

/* ---------------- อ่านข้อมูลทั้งหมด ---------------- */
function getInitialData() {
  return {
    appName: APP_NAME,
    files: readAll_('files'),
    announcements: readAll_('announcements'),
    calendar: readAll_('calendar')
  };
}

/* ---------------- คลังเอกสาร ---------------- */
// obj: {name, mimeType, base64, category, description, uploader}  หรือ  {name, url, category, description, uploader} สำหรับลิงก์
function uploadFile(token, obj) {
  checkToken_(token);
  const rec = {
    name: obj.name, category: obj.category || 'อื่นๆ', description: obj.description || '',
    uploader: obj.uploader || '', fileId: '', url: '', mimeType: '', size: ''
  };
  if (obj.base64) {
    const blob = Utilities.newBlob(Utilities.base64Decode(obj.base64), obj.mimeType || 'application/octet-stream', obj.name);
    const file = getSubFolder_(rec.category).createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { /* โดเมนอาจไม่อนุญาต */ }
    if (rec.description) file.setDescription(rec.description);
    rec.fileId = file.getId();
    rec.url = file.getUrl();
    rec.mimeType = file.getMimeType();
    rec.size = String(file.getSize());
  } else if (obj.url) {
    rec.url = obj.url;
    rec.mimeType = 'link';
  } else {
    throw new Error('ไม่พบไฟล์หรือลิงก์');
  }
  return saveRecord_('files', rec);
}

function updateFileInfo(token, obj) {
  checkToken_(token);
  return saveRecord_('files', { id: obj.id, name: obj.name, category: obj.category, description: obj.description, uploader: obj.uploader });
}

function deleteFile(token, id) {
  checkToken_(token);
  const rec = readAll_('files').filter(function (f) { return f.id === id; })[0];
  if (rec && rec.fileId) { try { DriveApp.getFileById(rec.fileId).setTrashed(true); } catch (e) { } }
  return deleteRecord_('files', id);
}

/* ---------------- กำหนดการ / ประกาศ ---------------- */
function saveAnnouncement(token, obj) { checkToken_(token); return saveRecord_('announcements', obj); }
function deleteAnnouncement(token, id) { checkToken_(token); return deleteRecord_('announcements', id); }

/* ---------------- ปฏิทินการศึกษา ---------------- */
function saveEvent(token, obj) {
  checkToken_(token);
  if (!obj.endDate || obj.endDate < obj.startDate) obj.endDate = obj.startDate;
  return saveRecord_('calendar', obj);
}
function deleteEvent(token, id) { checkToken_(token); return deleteRecord_('calendar', id); }

/* ---------------- นำเข้าตารางเรียน ป.โท (M.Ed.) 2/2569 — รันครั้งเดียว ---------------- */
function importStudySchedule() {
  const g1 = { name: 'กลุ่ม 69GB (ทุน)', day: 'วันเสาร์',
    am: 'ED511 หลักการและทฤษฎีการบริหารการศึกษา — ดร.สุรพล ทับทิมหิน',
    pm: 'ED534 การบริหารงานวิชาการ — ดร.ชุติภา บุตรดีวงษ์',
    dates: ['2026-11-28','2026-12-05','2026-12-12','2026-12-19','2027-01-09','2027-01-16','2027-01-23','2027-01-30','2027-02-06','2027-02-13','2027-02-20'],
    exam: '2027-02-27' };
  const g2 = { name: 'กลุ่ม 69GB',
    am: 'ED513 นโยบายและการวางแผนการศึกษา — ดร.ธีร์ ภวังคนันท์',
    pm: 'ED512 ภาวะผู้นำกับการบริหารจัดการการศึกษา — ดร.บุญจักรวาล รอดบำเรอ',
    dates: ['2026-11-29','2026-12-06','2026-12-13','2026-12-20','2027-01-10','2027-01-17','2027-01-24','2027-01-31','2027-02-07','2027-02-14','2027-02-21'],
    exam: '2027-02-28' };
  const existing = readAll_('calendar').map(function (e) { return e.startDate + '|' + e.title; });
  let n = 0;
  [g1, g2].forEach(function (g) {
    const detail = 'ป.โท M.Ed. บริหารการศึกษา สถาบันรัชต์ภาคย์ (' + g.name + ')\n08.00–12.00 น.  ' + g.am + '\n13.00–17.00 น.  ' + g.pm;
    g.dates.forEach(function (d, i) {
      const title = 'เรียน ป.โท ครั้งที่ ' + (i + 1) + ' (' + g.am.slice(0, 5) + ' / ' + g.pm.slice(0, 5) + ')';
      if (existing.indexOf(d + '|' + title) < 0) { saveRecord_('calendar', { title: title, startDate: d, endDate: d, type: 'เรียน ป.โท', detail: detail }); n++; }
    });
    const et = 'สอบ ป.โท ' + g.am.slice(0, 5) + ' / ' + g.pm.slice(0, 5);
    if (existing.indexOf(g.exam + '|' + et) < 0) { saveRecord_('calendar', { title: et, startDate: g.exam, endDate: g.exam, type: 'สอบ', detail: detail }); n++; }
  });
  Logger.log('เพิ่มรายการตารางเรียน ' + n + ' รายการ');
}
