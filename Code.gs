/**
 * ศูนย์กลางเอกสาร กำหนดการ และปฏิทินการศึกษา (สรภ.)
 * Google Apps Script (API หลังบ้าน)
 *
 * โครงสร้าง: หน้าเว็บ (index.html) อยู่บน GitHub Pages  ↔  ไฟล์นี้เป็น API
 *            ฐานข้อมูล + ไฟล์ทั้งหมดเก็บในโฟลเดอร์ Drive ROOT_FOLDER_ID
 *
 * ผู้ใช้:  ลงทะเบียน (ชื่อ นามสกุล โรงเรียน เบอร์โทร อีเมล ไลน์ รหัสผ่าน)
 *         → ยืนยัน OTP ที่ส่งไปทางอีเมล → ใช้งานได้ (เข้าสู่ระบบด้วยอีเมล)
 *   - admin   : ทำได้ทุกอย่าง จัดการผู้ใช้ ดูบันทึกการใช้งาน ตั้งค่าระบบ
 *   - teacher : เพิ่มข้อมูลได้ แก้ไข/ลบ ได้เฉพาะรายการของตัวเอง
 * บันทึกการใช้งานทุกครั้งเก็บในชีต Logs
 *
 * หลังแก้โค้ด: รัน setup 1 ครั้ง (เพิ่มชีต/คอลัมน์ที่ขาด) แล้ว
 *   ทำให้ใช้งานได้ > จัดการการทำให้ใช้งานได้ > แก้ไข > เวอร์ชันใหม่
 */

const APP_NAME = 'ศูนย์กลางเอกสารและปฏิทิน';
const TZ = 'Asia/Bangkok';
const ROOT_FOLDER_ID = '1aflu82b2Sk3fP7aYwD_uQ7bqfThMUq1h';
const SESSION_SECONDS = 21600; // 6 ชั่วโมง

const SHEET_NAMES = { files: 'Files', announcements: 'Announcements', calendar: 'Calendar', users: 'Users', logs: 'Logs', lineGroups: 'LineGroups' };
const HEADERS = {
  files: ['id', 'name', 'category', 'description', 'fileId', 'url', 'mimeType', 'size', 'uploader', 'createdAt', 'createdBy', 'subject'],
  announcements: ['id', 'title', 'detail', 'date', 'time', 'location', 'type', 'pinned', 'createdAt', 'createdBy'],
  calendar: ['id', 'title', 'startDate', 'endDate', 'type', 'detail', 'createdAt', 'createdBy'],
  users: ['id', 'email', 'passHash', 'salt', 'firstName', 'lastName', 'fullName', 'school', 'phone', 'line', 'role', 'status', 'createdAt', 'verifiedAt', 'lastLogin'],
  logs: ['time', 'username', 'fullName', 'action', 'detail', 'device'],
  lineGroups: ['id', 'name', 'subject', 'url', 'note', 'order', 'createdAt', 'createdBy']
};

/* ================= API ================= */
const API = {
  getInitialData: getInitialData, register: register, verifyOtp: verifyOtp, resendOtp: resendOtp,
  requestReset: requestReset, resetPassword: resetPassword, login: login, logout: logout, me: me,
  updateProfile: updateProfile, changePassword: changePassword, logView: logView,
  uploadFile: uploadFile, updateFileInfo: updateFileInfo, deleteFile: deleteFile,
  saveAnnouncement: saveAnnouncement, deleteAnnouncement: deleteAnnouncement,
  saveEvent: saveEvent, deleteEvent: deleteEvent,
  saveLineGroup: saveLineGroup, deleteLineGroup: deleteLineGroup,
  listUsers: listUsers, updateUser: updateUser, getLogs: getLogs, saveSettings: saveSettings
};

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function runApi_(action, args, device) {
  try {
    if (!API[action]) throw new Error('ไม่พบคำสั่ง: ' + action);
    DEVICE_ = String(device || '').slice(0, 120);
    return json_({ ok: true, data: API[action].apply(null, args || []) });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}
let DEVICE_ = '';
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'ping';
  if (action === 'ping') return json_({ ok: true, data: APP_NAME + ' API พร้อมใช้งาน' });
  return json_({ ok: false, error: 'ใช้ POST' });
}
// POST body: {"action":"...", "args":[...], "device":"..."}
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'รูปแบบข้อมูลไม่ถูกต้อง' }); }
  return runApi_(body.action, body.args, body.device);
}

/* ================= ติดตั้ง / อัปเกรด ================= */
function setup() {
  const props = PropertiesService.getScriptProperties();
  const root = DriveApp.getFolderById(ROOT_FOLDER_ID);

  let ss = null;
  const ssId = props.getProperty('SHEET_ID');
  if (ssId) { try { ss = SpreadsheetApp.openById(ssId); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('ฐานข้อมูล ศูนย์กลางเอกสารและปฏิทิน');
    DriveApp.getFileById(ss.getId()).moveTo(root);
    props.setProperty('SHEET_ID', ss.getId());
  }
  Object.keys(HEADERS).forEach(function (key) {
    let sh = ss.getSheetByName(SHEET_NAMES[key]);
    if (!sh) sh = ss.insertSheet(SHEET_NAMES[key]);
    sh.getRange('A:Z').setNumberFormat('@');
    // เพิ่มคอลัมน์ที่ยังไม่มี (ไม่ลบของเดิม)
    const lastCol = Math.max(sh.getLastColumn(), 1);
    const cur = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String).filter(String);
    const merged = cur.slice();
    HEADERS[key].forEach(function (h) { if (merged.indexOf(h) < 0) merged.push(h); });
    sh.getRange(1, 1, 1, merged.length).setValues([merged]).setFontWeight('bold').setBackground('#dbeafe');
    sh.setFrozenRows(1);
  });
  ['Sheet1', 'แผ่น1', 'ชีต1'].forEach(function (n) {
    const s = ss.getSheetByName(n);
    if (s && ss.getSheets().length > 1) ss.deleteSheet(s);
  });

  let folder = null;
  const folderId = props.getProperty('FOLDER_ID');
  if (folderId) { try { folder = DriveApp.getFolderById(folderId); } catch (e) { folder = null; } }
  if (!folder) {
    const it = root.getFoldersByName('ไฟล์เอกสาร');
    folder = it.hasNext() ? it.next() : root.createFolder('ไฟล์เอกสาร');
    props.setProperty('FOLDER_ID', folder.getId());
  }

  // ผู้ดูแลคนแรก: อีเมลเจ้าของสคริปต์, รหัสผ่านเริ่มต้น admin1234 (เปลี่ยนได้ในเมนูบัญชี)
  if (readAll_('users').length === 0) {
    const salt = Utilities.getUuid();
    saveRecord_('users', {
      email: normEmail_(Session.getEffectiveUser().getEmail()), salt: salt, passHash: hash_(props.getProperty('ADMIN_PASS') || 'admin1234', salt),
      firstName: 'ผู้ดูแล', lastName: 'ระบบ', fullName: 'ผู้ดูแลระบบ', school: 'โรงเรียนวัดเชิงท่า', phone: '', line: '',
      role: 'admin', status: 'active', verifiedAt: now_(), lastLogin: ''
    });
  }
  if (props.getProperty('REQUIRE_LOGIN') === null) props.setProperty('REQUIRE_LOGIN', 'false');

  bustCache_('files');
  Logger.log('ติดตั้ง/อัปเกรดเรียบร้อย');
  Logger.log('Sheet: ' + ss.getUrl());
  Logger.log('Folder: ' + folder.getUrl());
}

/* ================= Helpers ================= */
let SS_ = null;
function getSS_() {
  if (SS_) return SS_;
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) { setup(); return getSS_(); }
  SS_ = SpreadsheetApp.openById(id);
  return SS_;
}

/* ---------- แคชข้อมูลสาธารณะ (เอกสาร/กำหนดการ/ปฏิทิน) เพื่อให้โหลดเร็ว ---------- */
const CACHE_KEYS = ['files', 'announcements', 'calendar', 'lineGroups'];
const CACHE_TTL = 21600; // 6 ชม. (ล้างทันทีเมื่อมีการเปลี่ยนแปลงข้อมูล)
function getPublicData_() {
  const c = CacheService.getScriptCache();
  const n = Number(c.get('pd_n') || 0);
  if (n > 0) {
    const keys = []; for (let i = 0; i < n; i++) keys.push('pd_' + i);
    const got = c.getAll(keys);
    if (keys.every(function (k) { return got[k] !== undefined && got[k] !== null; })) {
      try { return JSON.parse(keys.map(function (k) { return got[k]; }).join('')); } catch (e) { }
    }
  }
  const data = {}; CACHE_KEYS.forEach(function (k) { try { data[k] = readAll_(k); } catch (e) { data[k] = []; } });
  try {
    const str = JSON.stringify(data), size = 25000, parts = {}; let i = 0;
    for (let p = 0; p < str.length; p += size) parts['pd_' + (i++)] = str.slice(p, p + size);
    if (i <= 200) { c.putAll(parts, CACHE_TTL); c.put('pd_n', String(i), CACHE_TTL); }
  } catch (e) { }
  return data;
}
function bustCache_(key) { if (CACHE_KEYS.indexOf(key) >= 0) CacheService.getScriptCache().remove('pd_n'); }
function getSheet_(key) { return getSS_().getSheetByName(SHEET_NAMES[key]); }
function getFolder_() {
  const id = PropertiesService.getScriptProperties().getProperty('FOLDER_ID');
  if (!id) { setup(); return getFolder_(); }
  return DriveApp.getFolderById(id);
}
function getSubFolder_(name, parent) {
  parent = parent || getFolder_();
  name = String(name || 'อื่นๆ').replace(/[\/\\]/g, '-').trim() || 'อื่นๆ';
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function uid_() { return Utilities.getUuid().slice(0, 8); }
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function hash_(pass, salt) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pass, Utilities.Charset.UTF_8);
  return raw.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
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
function headOf_(sh) { return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String); }

function readAll_(key) {
  const sh = getSheet_(key);
  const values = sh.getDataRange().getValues();
  const head = (values.shift() || []).map(String);
  return values.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    const o = {};
    head.forEach(function (h, i) { if (h) o[h] = cell_(r[i]); });
    return o;
  });
}
function findRow_(sh, id, col) {
  col = col || 1;
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, col, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(cell_(ids[i][0])) === String(id)) return i + 2;
  return -1;
}
function saveRecord_(key, obj) {
  const sh = getSheet_(key);
  const head = headOf_(sh);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const row = obj.id ? findRow_(sh, obj.id) : -1;
    if (row === -1) {
      obj.id = obj.id || uid_();
      obj.createdAt = now_();
      sh.appendRow(head.map(function (h) { return obj[h] === undefined ? '' : String(obj[h]); }));
    } else {
      const old = sh.getRange(row, 1, 1, head.length).getValues()[0];
      const vals = head.map(function (h, i) { return obj[h] === undefined ? cell_(old[i]) : String(obj[h]); });
      sh.getRange(row, 1, 1, head.length).setValues([vals]);
    }
    bustCache_(key);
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
    bustCache_(key);
    return true;
  } finally { lock.releaseLock(); }
}
function getById_(key, id) { return readAll_(key).filter(function (r) { return r.id === id; })[0]; }

/* ================= บันทึกการใช้งาน ================= */
function log_(user, action, detail) {
  try {
    getSheet_('logs').appendRow([now_(), user ? user.username : '-', user ? user.fullName : 'ผู้เยี่ยมชม', action, String(detail || '').slice(0, 300), DEVICE_]);
  } catch (e) { }
}

/* ================= ผู้ใช้ / เซสชัน ================= */
const OTP_MINUTES = 10;
function publicUser_(u) {
  return { id: u.id, email: u.email, firstName: u.firstName, lastName: u.lastName, fullName: u.fullName,
    school: u.school, phone: u.phone, line: u.line, role: u.role, status: u.status,
    createdAt: u.createdAt, verifiedAt: u.verifiedAt, lastLogin: u.lastLogin };
}
function normEmail_(e) { return String(e || '').trim().toLowerCase(); }
function findUser_(email) {
  email = normEmail_(email);
  return readAll_('users').filter(function (u) { return normEmail_(u.email) === email; })[0];
}
function session_(token) {
  if (!token) return null;
  const v = CacheService.getScriptCache().get('tk_' + token);
  return v ? JSON.parse(v) : null;
}
function newSession_(u) {
  const token = Utilities.getUuid();
  const s = { username: u.email, email: u.email, fullName: u.fullName, role: u.role };
  CacheService.getScriptCache().put('tk_' + token, JSON.stringify(s), SESSION_SECONDS);
  saveRecord_('users', { id: u.id, lastLogin: now_() });
  return { token: token, user: publicUser_(u) };
}
function requireUser_(token) {
  const u = session_(token);
  if (!u) throw new Error('หมดเวลาการเข้าสู่ระบบ กรุณาเข้าสู่ระบบอีกครั้ง');
  return u;
}
function requireAdmin_(token) {
  const u = requireUser_(token);
  if (u.role !== 'admin') throw new Error('เฉพาะผู้ดูแลระบบเท่านั้น');
  return u;
}
function canEdit_(u, rec) { return u.role === 'admin' || (rec && normEmail_(rec.createdBy) === normEmail_(u.username)); }

/* ---------- OTP ทางอีเมล ---------- */
function sendOtp_(u, purpose) {
  const cache = CacheService.getScriptCache();
  const key = 'otp_' + purpose + '_' + normEmail_(u.email);
  const last = cache.get(key + '_t');
  if (last) throw new Error('ส่งรหัสไปแล้ว กรุณารอ 1 นาทีก่อนขอใหม่');
  const code = String(Math.floor(100000 + Math.random() * 900000));
  cache.put(key, JSON.stringify({ code: code, tries: 0 }), OTP_MINUTES * 60);
  cache.put(key + '_t', '1', 60);
  const title = purpose === 'reset' ? 'รหัส OTP สำหรับตั้งรหัสผ่านใหม่' : 'รหัส OTP ยืนยันการลงทะเบียน';
  const html =
    '<div style="font-family:Tahoma,sans-serif;max-width:480px;margin:auto;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden">' +
    '<div style="background:#1d4ed8;color:#fff;padding:16px 20px;font-size:18px">' + APP_NAME + '</div>' +
    '<div style="padding:20px;color:#1e293b">เรียน ' + u.fullName + '<br><br>' + title + ' ของคุณคือ' +
    '<div style="font-size:34px;letter-spacing:8px;font-weight:bold;color:#1d4ed8;text-align:center;margin:18px 0">' + code + '</div>' +
    'รหัสนี้ใช้ได้ภายใน ' + OTP_MINUTES + ' นาที<br><span style="color:#64748b;font-size:13px">หากคุณไม่ได้ทำรายการนี้ โปรดเพิกเฉยต่ออีเมลฉบับนี้</span></div></div>';
  MailApp.sendEmail({ to: u.email, subject: '[' + code + '] ' + title + ' - ศูนย์กลางเอกสาร', htmlBody: html, name: 'ศูนย์กลางเอกสารและปฏิทิน' });
}
function checkOtp_(email, purpose, code) {
  const cache = CacheService.getScriptCache();
  const key = 'otp_' + purpose + '_' + normEmail_(email);
  const v = cache.get(key);
  if (!v) throw new Error('รหัส OTP หมดอายุ กรุณากดขอรหัสใหม่');
  const o = JSON.parse(v);
  if (o.tries >= 5) { cache.remove(key); throw new Error('กรอกผิดเกิน 5 ครั้ง กรุณาขอรหัสใหม่'); }
  if (String(code).trim() !== o.code) {
    o.tries++; cache.put(key, JSON.stringify(o), OTP_MINUTES * 60);
    throw new Error('รหัส OTP ไม่ถูกต้อง (เหลือ ' + (5 - o.tries) + ' ครั้ง)');
  }
  cache.remove(key);
}

/* ---------- ลงทะเบียน → ยืนยัน OTP → ใช้งาน ---------- */
// obj: {firstName, lastName, school, phone, email, line, password}
function register(obj) {
  const email = normEmail_(obj.email);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('รูปแบบอีเมลไม่ถูกต้อง');
  ['firstName', 'lastName', 'school', 'phone'].forEach(function (k) {
    if (!obj[k] || !String(obj[k]).trim()) throw new Error('กรุณากรอกข้อมูลให้ครบ');
  });
  if (!obj.password || String(obj.password).length < 6) throw new Error('รหัสผ่านต้องยาวอย่างน้อย 6 ตัวอักษร');
  let u = findUser_(email);
  if (u && u.status !== 'unverified') throw new Error('อีเมลนี้ลงทะเบียนแล้ว กรุณาเข้าสู่ระบบ');
  const salt = Utilities.getUuid();
  const rec = {
    email: email, salt: salt, passHash: hash_(String(obj.password), salt),
    firstName: String(obj.firstName).trim(), lastName: String(obj.lastName).trim(),
    fullName: String(obj.firstName).trim() + ' ' + String(obj.lastName).trim(),
    school: String(obj.school).trim(), phone: String(obj.phone).trim(), line: String(obj.line || '').trim(),
    role: 'teacher', status: 'unverified', lastLogin: '', verifiedAt: ''
  };
  if (u) rec.id = u.id; // สมัครซ้ำก่อนยืนยัน = อัปเดตข้อมูลเดิม
  u = saveRecord_('users', rec);
  log_({ username: email, fullName: rec.fullName }, 'ลงทะเบียน', rec.school + ' / ' + rec.phone);
  sendOtp_(rec, 'verify');
  return { email: email };
}
function resendOtp(email, purpose) {
  const u = findUser_(email);
  if (!u) throw new Error('ไม่พบอีเมลนี้ในระบบ');
  if (purpose !== 'reset' && u.status !== 'unverified') throw new Error('บัญชีนี้ยืนยันแล้ว');
  sendOtp_(u, purpose === 'reset' ? 'reset' : 'verify');
  return true;
}
function verifyOtp(email, code) {
  const u = findUser_(email);
  if (!u) throw new Error('ไม่พบอีเมลนี้ในระบบ');
  if (u.status !== 'unverified') throw new Error('บัญชีนี้ยืนยันแล้ว กรุณาเข้าสู่ระบบ');
  checkOtp_(email, 'verify', code);
  saveRecord_('users', { id: u.id, status: 'active', verifiedAt: now_() });
  u.status = 'active';
  log_({ username: u.email, fullName: u.fullName }, 'ยืนยัน OTP สำเร็จ', '');
  return newSession_(u);
}
function requestReset(email) {
  const u = findUser_(email);
  if (!u || u.status === 'unverified') throw new Error('ไม่พบบัญชีที่ยืนยันแล้วของอีเมลนี้');
  sendOtp_(u, 'reset');
  log_({ username: u.email, fullName: u.fullName }, 'ขอรีเซ็ตรหัสผ่าน', '');
  return true;
}
function resetPassword(email, code, newPass) {
  const u = findUser_(email);
  if (!u) throw new Error('ไม่พบอีเมลนี้ในระบบ');
  if (!newPass || String(newPass).length < 6) throw new Error('รหัสผ่านใหม่ต้องยาวอย่างน้อย 6 ตัวอักษร');
  checkOtp_(email, 'reset', code);
  const salt = Utilities.getUuid();
  saveRecord_('users', { id: u.id, salt: salt, passHash: hash_(String(newPass), salt) });
  log_({ username: u.email, fullName: u.fullName }, 'ตั้งรหัสผ่านใหม่ (OTP)', '');
  return true;
}

function login(email, pass) {
  // พิมพ์ "admin" แทนอีเมลได้ = บัญชีผู้ดูแลหลัก
  const u = normEmail_(email) === 'admin'
    ? readAll_('users').filter(function (x) { return x.role === 'admin' && x.status === 'active'; })[0]
    : findUser_(email);
  if (!u || hash_(String(pass), u.salt) !== u.passHash) {
    log_({ username: String(email || '').slice(0, 60), fullName: '-' }, 'เข้าสู่ระบบไม่สำเร็จ', 'อีเมลหรือรหัสผ่านไม่ถูกต้อง');
    throw new Error('อีเมลหรือรหัสผ่านไม่ถูกต้อง');
  }
  if (u.status === 'unverified') throw new Error('UNVERIFIED: บัญชียังไม่ได้ยืนยัน OTP ทางอีเมล');
  if (u.status !== 'active') throw new Error('บัญชีนี้ถูกระงับการใช้งาน กรุณาติดต่อผู้ดูแล');
  log_({ username: u.email, fullName: u.fullName }, 'เข้าสู่ระบบ', '');
  return newSession_(u);
}
function logout(token) {
  const u = session_(token);
  if (u) log_(u, 'ออกจากระบบ', '');
  CacheService.getScriptCache().remove('tk_' + token);
  return true;
}
function me(token) {
  const s = requireUser_(token);
  return publicUser_(findUser_(s.email));
}
function updateProfile(token, obj) {
  const s = requireUser_(token);
  const u = findUser_(s.email);
  const upd = { id: u.id };
  ['firstName', 'lastName', 'school', 'phone', 'line'].forEach(function (k) { if (obj[k] !== undefined) upd[k] = String(obj[k]).trim(); });
  upd.fullName = (upd.firstName || u.firstName) + ' ' + (upd.lastName || u.lastName);
  saveRecord_('users', upd);
  log_(s, 'แก้ไขข้อมูลส่วนตัว', '');
  return true;
}
function changePassword(token, oldPass, newPass) {
  const s = requireUser_(token);
  const u = findUser_(s.email);
  if (hash_(String(oldPass), u.salt) !== u.passHash) throw new Error('รหัสผ่านเดิมไม่ถูกต้อง');
  if (!newPass || String(newPass).length < 6) throw new Error('รหัสผ่านใหม่ต้องยาวอย่างน้อย 6 ตัวอักษร');
  const salt = Utilities.getUuid();
  saveRecord_('users', { id: u.id, salt: salt, passHash: hash_(String(newPass), salt) });
  log_(s, 'เปลี่ยนรหัสผ่าน', '');
  return true;
}

/* ---------- ผู้ดูแล: จัดการผู้ใช้ / Log / ตั้งค่า ---------- */
function listUsers(token) {
  requireAdmin_(token);
  return readAll_('users').map(publicUser_);
}
// obj: {id, role?, status?, newPassword?, firstName?, lastName?, school?, phone?, line?}  หรือ {id, remove:true}
function updateUser(token, obj) {
  const a = requireAdmin_(token);
  const u = getById_('users', obj.id);
  if (!u) throw new Error('ไม่พบผู้ใช้');
  if (normEmail_(u.email) === normEmail_(a.email) && (obj.remove || (obj.role && obj.role !== 'admin') || (obj.status && obj.status !== 'active'))) {
    throw new Error('ไม่สามารถลด/ระงับสิทธิ์บัญชีของตัวเองได้');
  }
  if (obj.remove) { deleteRecord_('users', u.id); log_(a, 'ลบผู้ใช้', u.email); return true; }
  const upd = { id: u.id };
  ['role', 'status', 'firstName', 'lastName', 'school', 'phone', 'line'].forEach(function (k) { if (obj[k] !== undefined) upd[k] = obj[k]; });
  if (obj.newPassword) {
    if (String(obj.newPassword).length < 6) throw new Error('รหัสผ่านต้องยาวอย่างน้อย 6 ตัวอักษร');
    upd.salt = Utilities.getUuid(); upd.passHash = hash_(String(obj.newPassword), upd.salt);
  }
  if (upd.firstName || upd.lastName) upd.fullName = (upd.firstName || u.firstName) + ' ' + (upd.lastName || u.lastName);
  saveRecord_('users', upd);
  const what = [];
  if (obj.status && obj.status !== u.status) what.push(obj.status === 'active' ? 'เปิดใช้งาน' : 'ระงับ');
  if (obj.role && obj.role !== u.role) what.push('สิทธิ์ → ' + obj.role);
  if (obj.newPassword) what.push('ตั้งรหัสผ่านใหม่');
  log_(a, 'จัดการผู้ใช้', u.email + (what.length ? ': ' + what.join(', ') : ': แก้ไขข้อมูล'));
  return true;
}
function getLogs(token, limit) {
  requireAdmin_(token);
  const sh = getSheet_('logs');
  const last = sh.getLastRow();
  if (last < 2) return [];
  const n = Math.min(Number(limit) || 500, last - 1);
  const head = headOf_(sh);
  return sh.getRange(last - n + 1, 1, n, head.length).getValues().reverse().map(function (r) {
    const o = {}; head.forEach(function (h, i) { o[h] = cell_(r[i]); }); return o;
  });
}
function saveSettings(token, s) {
  const a = requireAdmin_(token);
  const p = PropertiesService.getScriptProperties();
  if (s.requireLogin !== undefined) p.setProperty('REQUIRE_LOGIN', s.requireLogin ? 'true' : 'false');
  log_(a, 'ตั้งค่าระบบ', 'ต้องเข้าสู่ระบบก่อนดู=' + prop_('REQUIRE_LOGIN'));
  return true;
}

/* ================= อ่านข้อมูลทั้งหมด ================= */
function getInitialData(token) {
  const u = session_(token);
  const settings = { requireLogin: prop_('REQUIRE_LOGIN') === 'true' };
  if (settings.requireLogin && !u) {
    return { appName: APP_NAME, settings: settings, user: null, locked: true, files: [], announcements: [], calendar: [] };
  }
  const d = getPublicData_();
  return {
    appName: APP_NAME, settings: settings, user: u, locked: false,
    files: d.files, announcements: d.announcements, calendar: d.calendar,
    // ลิงก์กลุ่มไลน์ให้เฉพาะผู้ที่เข้าสู่ระบบแล้ว
    lineGroups: (d.lineGroups || []).map(function (g) {
      return { id: g.id, name: g.name, subject: g.subject, note: g.note, order: g.order, url: u ? g.url : '', createdBy: u ? g.createdBy : '' };
    })
  };
}
// บันทึกเมื่อมีการเปิด/ดาวน์โหลดไฟล์
function logView(token, kind, name) {
  log_(session_(token), kind === 'download' ? 'ดาวน์โหลดไฟล์' : kind === 'line' ? 'เข้ากลุ่มไลน์' : 'เปิดเอกสาร', name);
  return true;
}

/* ================= คลังเอกสาร ================= */
function uploadFile(token, obj) {
  const u = requireUser_(token);
  const rec = {
    name: obj.name, category: obj.category || 'อื่นๆ', description: obj.description || '',
    uploader: obj.uploader || u.fullName, fileId: '', url: '', mimeType: '', size: '', createdBy: u.email,
    subject: String(obj.subject || '').trim()
  };
  if (obj.base64) {
    const blob = Utilities.newBlob(Utilities.base64Decode(obj.base64), obj.mimeType || 'application/octet-stream', obj.name);
    const file = getSubFolder_(rec.category, getSubFolder_(rec.subject || 'ทั่วไป (ไม่ระบุวิชา)')).createFile(blob); // ไฟล์เอกสาร/วิชา/หมวด
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { }
    if (rec.description) file.setDescription(rec.description);
    rec.fileId = file.getId(); rec.url = file.getUrl(); rec.mimeType = file.getMimeType(); rec.size = String(file.getSize());
  } else if (obj.url) {
    rec.url = obj.url; rec.mimeType = 'link';
  } else {
    throw new Error('ไม่พบไฟล์หรือลิงก์');
  }
  saveRecord_('files', rec);
  log_(u, obj.base64 ? 'อัปโหลดไฟล์' : 'เพิ่มลิงก์เอกสาร', (rec.subject ? rec.subject + ' / ' : '') + rec.category + ' / ' + rec.name);
  return rec;
}
function updateFileInfo(token, obj) {
  const u = requireUser_(token);
  const rec = getById_('files', obj.id);
  if (!canEdit_(u, rec)) throw new Error('แก้ไขได้เฉพาะเอกสารที่ตนเองเพิ่ม');
  saveRecord_('files', { id: obj.id, name: obj.name, category: obj.category, description: obj.description, uploader: obj.uploader, subject: String(obj.subject || '').trim() });
  log_(u, 'แก้ไขเอกสาร', obj.name);
  return true;
}
function deleteFile(token, id) {
  const u = requireUser_(token);
  const rec = getById_('files', id);
  if (!canEdit_(u, rec)) throw new Error('ลบได้เฉพาะเอกสารที่ตนเองเพิ่ม');
  if (rec && rec.fileId) { try { DriveApp.getFileById(rec.fileId).setTrashed(true); } catch (e) { } }
  deleteRecord_('files', id);
  log_(u, 'ลบเอกสาร', rec ? rec.name : id);
  return true;
}

/* ================= กำหนดการ / ประกาศ ================= */
function saveAnnouncement(token, obj) {
  const u = requireUser_(token);
  if (obj.id) {
    const rec = getById_('announcements', obj.id);
    if (!canEdit_(u, rec)) throw new Error('แก้ไขได้เฉพาะกำหนดการที่ตนเองเพิ่ม');
    delete obj.createdBy;
  } else { obj.createdBy = u.email; }
  if (u.role !== 'admin') obj.pinned = obj.id ? undefined : 'false'; // ปักหมุดได้เฉพาะผู้ดูแล
  saveRecord_('announcements', obj);
  log_(u, obj.createdAt ? 'เพิ่มกำหนดการ' : 'แก้ไขกำหนดการ', obj.date + ' ' + obj.title);
  return obj;
}
function deleteAnnouncement(token, id) {
  const u = requireUser_(token);
  const rec = getById_('announcements', id);
  if (!canEdit_(u, rec)) throw new Error('ลบได้เฉพาะกำหนดการที่ตนเองเพิ่ม');
  deleteRecord_('announcements', id);
  log_(u, 'ลบกำหนดการ', rec ? rec.title : id);
  return true;
}

/* ================= กลุ่มไลน์วิชาเรียน (สมาชิกทุกคนเพิ่มได้ / แก้-ลบได้เฉพาะของตัวเอง ผู้ดูแลได้ทั้งหมด) ================= */
function saveLineGroup(token, obj) {
  const a = requireUser_(token);
  if (obj.id && !canEdit_(a, getById_('lineGroups', obj.id))) throw new Error('แก้ไขได้เฉพาะกลุ่มที่ตนเองเพิ่ม');
  if (!obj.name || !String(obj.name).trim()) throw new Error('กรุณาใส่ชื่อกลุ่ม');
  if (!/^https:\/\/\S+$/.test(String(obj.url || '').trim())) throw new Error('ลิงก์ต้องขึ้นต้นด้วย https:// (เช่น https://line.me/R/ti/g/...)');
  const rec = { id: obj.id || undefined, name: String(obj.name).trim(), subject: String(obj.subject || '').trim(),
    url: String(obj.url).trim(), note: String(obj.note || '').trim(), order: String(obj.order || '') };
  if (!rec.id) rec.createdBy = a.email;
  saveRecord_('lineGroups', rec);
  log_(a, rec.createdAt ? 'เพิ่มกลุ่มไลน์' : 'แก้ไขกลุ่มไลน์', rec.name);
  return rec;
}
function deleteLineGroup(token, id) {
  const a = requireUser_(token);
  const rec = getById_('lineGroups', id);
  if (!canEdit_(a, rec)) throw new Error('ลบได้เฉพาะกลุ่มที่ตนเองเพิ่ม');
  deleteRecord_('lineGroups', id);
  log_(a, 'ลบกลุ่มไลน์', rec ? rec.name : id);
  return true;
}

/* ================= ปฏิทินการศึกษา ================= */
function saveEvent(token, obj) {
  const u = requireUser_(token);
  if (!obj.endDate || obj.endDate < obj.startDate) obj.endDate = obj.startDate;
  if (obj.id) {
    const rec = getById_('calendar', obj.id);
    if (!canEdit_(u, rec)) throw new Error('แก้ไขได้เฉพาะกิจกรรมที่ตนเองเพิ่ม');
    delete obj.createdBy;
  } else { obj.createdBy = u.email; }
  saveRecord_('calendar', obj);
  log_(u, obj.createdAt ? 'เพิ่มกิจกรรมปฏิทิน' : 'แก้ไขกิจกรรมปฏิทิน', obj.startDate + ' ' + obj.title);
  return obj;
}
function deleteEvent(token, id) {
  const u = requireUser_(token);
  const rec = getById_('calendar', id);
  if (!canEdit_(u, rec)) throw new Error('ลบได้เฉพาะกิจกรรมที่ตนเองเพิ่ม');
  deleteRecord_('calendar', id);
  log_(u, 'ลบกิจกรรมปฏิทิน', rec ? rec.title : id);
  return true;
}

/* ================= ตารางเรียน ป.โท (M.Ed.) 2/2569 (ฉบับปรับปรุง 28 พ.ย. 69) =================
 * rebuildStudySchedule: ลบรายการ ป.โท เดิม แล้วสร้างใหม่แยกเช้า/บ่าย พร้อมชื่อวิชาและผู้สอน (รันซ้ำได้)
 */
function rebuildStudySchedule() {
  const groups = [
    { name: 'กลุ่ม 69GB (ทุน)',
      subjects: [
        { time: '08.00–12.00', start: '08.00', code: 'ED511', title: 'หลักการและทฤษฎีการบริหารการศึกษา', teacher: 'ดร.สุรพล ทับทิมหิน' },
        { time: '13.00–17.00', start: '13.00', code: 'ED534', title: 'การบริหารงานวิชาการ', teacher: 'ดร.ชุติภา บุตรดีวงษ์' }],
      dates: ['2026-11-28','2026-12-12','2026-12-19','2027-01-09','2027-01-16','2027-01-23','2027-01-30','2027-02-06','2027-02-13','2027-02-20','2027-02-27'],
      exam: '2027-03-06' },
    { name: 'กลุ่ม 69GB (ทุน)',
      subjects: [
        { time: '08.00–12.00', start: '08.00', code: 'ED513', title: 'นโยบายและการวางแผนการศึกษา', teacher: 'ดร.ธีร์ ภวังคนันท์' },
        { time: '13.00–17.00', start: '13.00', code: 'ED512', title: 'ภาวะผู้นำกับการบริหารจัดการการศึกษา', teacher: 'ดร.บุญจักรวาล รอดบำเรอ' }],
      dates: ['2026-11-29','2026-12-13','2026-12-20','2027-01-10','2027-01-17','2027-01-24','2027-01-31','2027-02-07','2027-02-14','2027-02-21','2027-02-28'],
      exam: '2027-03-07' }
  ];
  // ลบของเดิม
  const sh = getSheet_('calendar');
  const head = headOf_(sh);
  const iType = head.indexOf('type'), iTitle = head.indexOf('title');
  const vals = sh.getDataRange().getValues();
  for (let r = vals.length - 1; r >= 1; r--) {
    const t = String(vals[r][iType]), ti = String(vals[r][iTitle]);
    if (t === 'เรียน ป.โท' || ti.indexOf('สอบ ป.โท') === 0 || / ED5\d\d /.test(' ' + ti + ' ') && (t === 'สอบ' || t === 'เรียน ป.โท')) sh.deleteRow(r + 1);
  }
  // สร้างใหม่
  let n = 0;
  groups.forEach(function (g) {
    g.dates.forEach(function (d, i) {
      g.subjects.forEach(function (s) {
        saveRecord_('calendar', { title: s.start + ' ' + s.code + ' ' + s.title, startDate: d, endDate: d, type: 'เรียน ป.โท',
          detail: 'ครั้งที่ ' + (i + 1) + ' • เวลา ' + s.time + ' น.\nผู้สอน: ' + s.teacher + '\nป.โท M.Ed. บริหารการศึกษา สถาบันรัชต์ภาคย์ (' + g.name + ')', createdBy: '' });
        n++;
      });
    });
    g.subjects.forEach(function (s) {
      saveRecord_('calendar', { title: s.start + ' สอบ ' + s.code + ' ' + s.title, startDate: g.exam, endDate: g.exam, type: 'สอบ',
        detail: 'สอบปลายภาค • เวลา ' + s.time + ' น.\nผู้สอน: ' + s.teacher + '\nป.โท M.Ed. บริหารการศึกษา สถาบันรัชต์ภาคย์ (' + g.name + ')', createdBy: '' });
      n++;
    });
  });
  bustCache_('calendar');
  Logger.log('สร้างตารางเรียนใหม่ ' + n + ' รายการ');
}
