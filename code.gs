// ============================================================
//  GOOGLE APPS SCRIPT — REST API Backend
//  ISUZU TANG SIA HUAT NAKHON PATHOM
//  Developed by Sathaporn Marketing
//  วิธีใช้: Deploy > New deployment > Web App
//           Execute as: Me | Who has access: Anyone
// ============================================================

function doGet(e) {
  // ป้องกันกรณีเผลอกดปุ่ม "เรียกใช้" (Run) จากตัวแก้ไขสคริปต์ตรงๆ
  if (!e || !e.parameter) {
    return ContentService
      .createTextOutput(JSON.stringify({ 
        status: 'OK', 
        message: 'Google Apps Script API พร้อมทำงาน (Web App ทำงานปกติ)' 
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const action = e.parameter.action;
  let result;

  if (action === 'getConfig') {
    result = getConfig();
  } else if (action === 'getKnownFaces') {
    result = getKnownFaces();
  } else {
    result = { error: 'Unknown action: ' + action };
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  if (!e || !e.postData || !e.postData.contents) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: 'No post data' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  let data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: 'Invalid JSON body' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // ใช้ LockService เพื่อป้องกันพนักงานสแกนพร้อมกันแล้วข้อมูลชนกัน
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000); // รอคิวล็อกสูงสุด 10 วินาที
  } catch (lockErr) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: 'Server busy, please try again' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  let result;
  try {
    const action = data.action;

    if (action === 'registerUser') {
      result = registerUser(data.name, data.faceDescriptor, data.password);
    } else if (action === 'registerUserBatch') {
      result = registerUserBatch(data.name, data.faceDescriptors, data.password);
    } else if (action === 'logAttendance') {
      result = logAttendance(data.name, data.lat, data.lng, data.type);
    } else if (action === 'saveConfig') {
      result = saveConfig(data.lat, data.lng, data.radius, data.password, data.requireAdminForRegister);
    } else if (action === 'verifyAdmin') {
      result = verifyAdmin(data.password);
    } else if (action === 'listUsers') {
      result = listUsers(data.password);
    } else if (action === 'deleteUser') {
      result = deleteUser(data.name, data.password);
    } else {
      result = { success: false, error: 'Unknown action: ' + action };
    }
  } catch (processErr) {
    result = { success: false, error: processErr.message };
  } finally {
    lock.releaseLock();
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// --- ส่วนจัดการใบหน้า (Users) ---
const KNOWN_FACES_CACHE_KEY = 'KNOWN_FACES_V1';
const KNOWN_FACES_CACHE_TTL = 300; // 5 นาที

function clearKnownFacesCache_() {
  try {
    CacheService.getScriptCache().remove(KNOWN_FACES_CACHE_KEY);
  } catch (e) {}
}

function isValidDescriptor_(desc) {
  return Array.isArray(desc) &&
    desc.length === 128 &&
    desc.every(v => typeof v === 'number' && isFinite(v));
}

function compactDescriptor_(desc) {
  return desc.map(v => Math.round(v * 100000) / 100000);
}

function registerUserBatch(name, faceDescriptors, password) {
  const cfg = getConfig();
  if (cfg.requireAdminForRegister && password !== getAdminPassword_()) {
    return { success: false, error: 'ต้องยืนยันสิทธิ์ผู้ดูแลระบบก่อนลงทะเบียนพนักงาน' };
  }

  if (!name || !Array.isArray(faceDescriptors)) {
    return { success: false, error: 'Missing required fields' };
  }

  name = String(name).trim();
  if (!name) {
    return { success: false, error: 'ชื่อพนักงานต้องไม่เป็นค่าว่าง' };
  }
  if (/^[=+\-@]/.test(name)) {
    return { success: false, error: 'ชื่อพนักงานห้ามขึ้นต้นด้วยอักขระพิเศษ (=, +, -, @)' };
  }
  if (faceDescriptors.length !== 3) {
    return { success: false, error: 'ต้องส่งข้อมูลใบหน้าครบทั้ง 3 มุม' };
  }
  for (let i = 0; i < faceDescriptors.length; i++) {
    if (!isValidDescriptor_(faceDescriptors[i])) {
      return { success: false, error: 'ข้อมูลโครงสร้างใบหน้ามุมที่ ' + (i + 1) + ' ไม่สมบูรณ์' };
    }
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Users');
  if (!sheet) {
    sheet = ss.insertSheet('Users');
    sheet.appendRow(['Name', 'Descriptor', 'CreatedAt']);
  }

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === name.toLowerCase()) {
      return { success: false, error: 'ชื่อพนักงานนี้ถูกลงทะเบียนไว้แล้ว' };
    }
  }

  const now = new Date();
  const rows = faceDescriptors.map(desc => [name, JSON.stringify(compactDescriptor_(desc)), now]);
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
  clearKnownFacesCache_();
  return { success: true, message: 'บันทึกข้อมูลใบหน้าครบทั้ง 3 มุมเรียบร้อย' };
}

function registerUser(name, faceDescriptor, password) {
  const cfg = getConfig();
  if (cfg.requireAdminForRegister && password !== getAdminPassword_()) {
    return { success: false, error: 'ต้องยืนยันสิทธิ์ผู้ดูแลระบบก่อนลงทะเบียนพนักงาน' };
  }

  if (!name || !faceDescriptor) {
    return { success: false, error: 'Missing required fields' };
  }

  name = String(name).trim();
  if (!name) {
    return { success: false, error: 'ชื่อพนักงานต้องไม่เป็นค่าว่าง' };
  }
  if (/^[=+\-@]/.test(name)) {
    return { success: false, error: 'ชื่อพนักงานห้ามขึ้นต้นด้วยอักขระพิเศษ (=, +, -, @)' };
  }

  if (!isValidDescriptor_(faceDescriptor)) {
    return { success: false, error: 'ข้อมูลโครงสร้างใบหน้าไม่สมบูรณ์ (ต้องมี 128 ค่า)' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Users');
  if (!sheet) {
    sheet = ss.insertSheet('Users');
    sheet.appendRow(['Name', 'Descriptor', 'CreatedAt']);
  }

  const data = sheet.getDataRange().getValues();
  let count = 0;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === name.toLowerCase()) {
      count++;
    }
  }

  if (count >= 3) {
    return { success: false, error: 'ชื่อพนักงานนี้ได้ลงทะเบียนครบ 3 มุมแล้ว' };
  }

  sheet.appendRow([name, JSON.stringify(compactDescriptor_(faceDescriptor)), new Date()]);
  clearKnownFacesCache_();
  return { success: true, message: 'บันทึกข้อมูลหน้าเรียบร้อย' };
}

function getKnownFaces() {
  try {
    const cached = CacheService.getScriptCache().get(KNOWN_FACES_CACHE_KEY);
    if (cached) {
      return JSON.parse(cached);
    }
  } catch (e) {}

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Users');
  if (!sheet) return [];

  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];

  let users = [];
  for (let i = 1; i < data.length; i++) {
    const name = String(data[i][0] || '').trim();
    const jsonStr = data[i][1];
    if (name && jsonStr) {
      try {
        const parsed = JSON.parse(jsonStr);
        if (isValidDescriptor_(parsed)) {
          users.push({ label: name, descriptor: compactDescriptor_(parsed) });
        }
      } catch (e) {}
    }
  }

  try {
    const serialized = JSON.stringify(users);
    if (serialized.length < 95000) {
      CacheService.getScriptCache().put(KNOWN_FACES_CACHE_KEY, serialized, KNOWN_FACES_CACHE_TTL);
    }
  } catch (e) {}

  return users;
}

function listUsers(password) {
  if (password !== getAdminPassword_()) {
    return { success: false, error: 'ไม่มีสิทธิ์เข้าถึงข้อมูลพนักงาน' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Users');
  if (!sheet) return { success: true, users: [] };

  const data = sheet.getDataRange().getValues();
  const tz = Session.getScriptTimeZone();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    const name = String(data[i][0] || '').trim();
    if (!name) continue;
    const key = name.toLowerCase();
    if (!map[key]) {
      const rawCreated = data[i][2];
      const createdAt = (rawCreated instanceof Date)
        ? Utilities.formatDate(rawCreated, tz, 'd/M/yyyy HH:mm')
        : String(rawCreated || '');
      map[key] = { name, count: 0, createdAt };
    }
    map[key].count++;
  }

  const users = Object.keys(map)
    .map(k => map[k])
    .sort((a, b) => a.name.localeCompare(b.name, 'th'));

  return { success: true, users };
}

function deleteUser(name, password) {
  if (password !== getAdminPassword_()) {
    return { success: false, error: 'ไม่มีสิทธิ์ลบข้อมูลพนักงาน' };
  }
  const cleanTarget = String(name || '').trim().toLowerCase();
  if (!cleanTarget) {
    return { success: false, error: 'กรุณาระบุชื่อพนักงานที่ต้องการลบ' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Users');
  if (!sheet) {
    return { success: false, error: 'ไม่พบชีต Users' };
  }

  const data = sheet.getDataRange().getValues();
  let deletedCount = 0;
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0] || '').trim().toLowerCase() === cleanTarget) {
      sheet.deleteRow(i + 1);
      deletedCount++;
    }
  }

  if (deletedCount === 0) {
    return { success: false, error: 'ไม่พบรายชื่อพนักงานนี้ในระบบ' };
  }

  clearKnownFacesCache_();
  return { success: true, deletedCount, message: 'ลบข้อมูลพนักงานเรียบร้อยแล้ว (' + deletedCount + ' มุม)' };
}

function isRegisteredUser_(ss, cleanName) {
  const usersSheet = ss.getSheetByName('Users');
  if (!usersSheet) return false;
  const data = usersSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0] || '').trim().toLowerCase() === cleanName) {
      return true;
    }
  }
  return false;
}

// --- ส่วนบันทึกเวลา (Attendance) ---
const SAME_ACTION_COOLDOWN_MIN  = 5;  // ห้ามสแกนประเภทเดิมซ้ำ (เข้า→เข้า / ออก→ออก) ภายในกี่นาที
const CROSS_ACTION_COOLDOWN_MIN = 30; // ห้ามสแกนเข้า-ออกใกล้กัน (เข้า→ออก / ออก→เข้า) ภายในกี่นาที

function findLatestLogRecent_(sheet, cleanName, dateStr, yesterdayStr, now, tz) {
  if (!sheet) return null;
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;

  const checkCount = Math.min(lastRow - 1, 300);
  const startRow = lastRow - checkCount + 1;
  const recentRows = sheet.getRange(startRow, 1, checkCount, 3).getValues();

  const nowParts = Utilities.formatDate(now, tz, 'HH:mm:ss').split(':');
  const nowSec = (parseInt(nowParts[0], 10) || 0) * 3600 +
                 (parseInt(nowParts[1], 10) || 0) * 60 +
                 (parseInt(nowParts[2], 10) || 0);

  for (let i = recentRows.length - 1; i >= 0; i--) {
    const rowName = String(recentRows[i][0]).trim().toLowerCase();
    if (rowName !== cleanName) continue;

    const rawDate = recentRows[i][2];
    const rowDateStr = (rawDate instanceof Date)
      ? Utilities.formatDate(rawDate, tz, 'd/M/yyyy')
      : String(rawDate).trim();

    const isToday = rowDateStr === dateStr;
    const isYesterday = rowDateStr === yesterdayStr;
    if (!isToday && !isYesterday) break;

    const rawTime = recentRows[i][1];
    const rowTimeStr = (rawTime instanceof Date)
      ? Utilities.formatDate(rawTime, tz, 'HH:mm:ss')
      : String(rawTime).trim();

    const parts = rowTimeStr.split(':');
    if (parts.length >= 2) {
      const hh = parseInt(parts[0], 10) || 0;
      const mm = parseInt(parts[1], 10) || 0;
      const ssSec = parseInt(parts[2], 10) || 0;
      const prevSec = hh * 3600 + mm * 60 + ssSec;
      const diffSec = isToday ? (nowSec - prevSec) : (nowSec + (86400 - prevSec));
      const diffMinutes = diffSec / 60;
      const timeText = String(hh).padStart(2, '0') + ':' + String(mm).padStart(2, '0');
      return { diffMinutes, timeText };
    }
    break;
  }
  return null;
}

function haversineKm_(lat1, lon1, lat2, lon2) {
  const R = 6371;
  const toRad = d => d * Math.PI / 180;
  const dLat = toRad(lat2 - lat1);
  const dLon = toRad(lon2 - lon1);
  const a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
            Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) *
            Math.sin(dLon / 2) * Math.sin(dLon / 2);
  return R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}

function logAttendance(name, lat, lng, type) {
  name = String(name || '').trim();
  if (!name) {
    return { success: false, error: 'Missing required fields' };
  }
  if (/^[=+\-@]/.test(name)) {
    return { success: false, error: 'ชื่อพนักงานไม่ถูกต้อง' };
  }

  // ตรวจสอบพิกัด GPS ฝั่ง Server ป้องกันการเลี่ยงตรวจสอบจากหน้าเว็บ
  const config = getConfig();
  if (config.lat && config.lng && config.radius > 0) {
    const pLat = parseFloat(lat);
    const pLng = parseFloat(lng);
    if (isNaN(pLat) || isNaN(pLng)) {
      return { success: false, error: 'ไม่พบพิกัด GPS กรุณาเปิดตำแหน่งแล้วลองใหม่' };
    }
    const distKm = haversineKm_(pLat, pLng, config.lat, config.lng);
    if (distKm > config.radius) {
      return { success: false, error: 'อยู่นอกพื้นที่ที่กำหนด ไม่อนุญาตให้บันทึกเวลา' };
    }
  }

  const isOut = type === 'out';
  const sheetName = isOut ? 'Attendance_Out' : 'Attendance';
  const otherSheetName = isOut ? 'Attendance' : 'Attendance_Out';
  const currentLabel = isOut ? 'ออกงาน' : 'เข้างาน';
  const otherLabel = isOut ? 'เข้างาน' : 'ออกงาน';
  const successMessage = isOut ? 'บันทึกเวลาออกงานสำเร็จ' : 'บันทึกเวลาเข้างานสำเร็จ';

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cleanName = String(name).trim().toLowerCase();
  if (!isRegisteredUser_(ss, cleanName)) {
    return { success: false, error: 'ไม่พบรายชื่อพนักงานนี้ในระบบ กรุณาลงทะเบียนใบหน้าก่อน' };
  }

  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(['Name', 'Time', 'Date', 'Latitude', 'Longitude', 'Google Map Link']);
  }

  const now = new Date();
  const yesterday = new Date(now.getTime() - 86400000);
  const tz = Session.getScriptTimeZone();
  const hasCoords = lat !== null && lat !== undefined && lat !== '' && lng !== null && lng !== undefined && lng !== '';
  const mapLink = hasCoords ? `https://www.google.com/maps?q=${lat},${lng}` : '';
  const dateStr = Utilities.formatDate(now, tz, 'd/M/yyyy');
  const yesterdayStr = Utilities.formatDate(yesterday, tz, 'd/M/yyyy');
  const timeStr = Utilities.formatDate(now, tz, 'HH:mm:ss');

  // 1. ป้องกันการสแกนประเภทเดิมซ้ำ (เข้า→เข้า หรือ ออก→ออก) รองรับข้ามเที่ยงคืน
  const latestSame = findLatestLogRecent_(sheet, cleanName, dateStr, yesterdayStr, now, tz);
  if (latestSame && latestSame.diffMinutes >= 0 && latestSame.diffMinutes < SAME_ACTION_COOLDOWN_MIN) {
    return {
      success: false,
      error: `คุณได้สแกน${currentLabel}ไปแล้วเมื่อ ${latestSame.timeText} น. (กรุณารอ ${SAME_ACTION_COOLDOWN_MIN} นาทีหากต้องการสแกนใหม่)`
    };
  }

  // 2. ป้องกันการสแกนเข้าและออกในเวลาที่ใกล้กัน (เข้า→ออก หรือ ออก→เข้า) รองรับข้ามเที่ยงคืน
  const otherSheet = ss.getSheetByName(otherSheetName);
  const latestOther = findLatestLogRecent_(otherSheet, cleanName, dateStr, yesterdayStr, now, tz);
  if (latestOther && latestOther.diffMinutes >= 0 && latestOther.diffMinutes < CROSS_ACTION_COOLDOWN_MIN) {
    const remainMin = Math.ceil(CROSS_ACTION_COOLDOWN_MIN - latestOther.diffMinutes);
    return {
      success: false,
      error: `คุณเพิ่งสแกน${otherLabel}ไปเมื่อ ${latestOther.timeText} น. ไม่สามารถสแกน${currentLabel}ในเวลาใกล้กันได้ (ต้องห่างอย่างน้อย ${CROSS_ACTION_COOLDOWN_MIN} นาที / รออีก ${remainMin} นาที)`
    };
  }

  sheet.appendRow([
    String(name).trim(),
    timeStr,
    "'" + dateStr,
    hasCoords ? lat : '-',
    hasCoords ? lng : '-',
    mapLink
  ]);
  return { success: true, message: successMessage };
}

// --- ส่วนจัดการ Config (GPS) & Admin ---
const DEFAULT_ADMIN_PASSWORD = 'TSHMKT2535';

function getAdminPassword_() {
  try {
    const prop = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
    if (prop && prop.trim()) return prop.trim();
  } catch (e) {}
  return DEFAULT_ADMIN_PASSWORD;
}

function verifyAdmin(password) {
  if (password === getAdminPassword_()) {
    return { success: true };
  }
  return { success: false, error: 'รหัสผ่านผู้ดูแลระบบไม่ถูกต้อง' };
}

function saveConfig(lat, lng, radius, password, requireAdminForRegister) {
  if (password !== getAdminPassword_()) {
    return { success: false, error: 'ไม่มีสิทธิ์แก้ไขการตั้งค่า (รหัสผ่านผู้ดูแลระบบไม่ถูกต้อง)' };
  }

  const parsedLat = parseFloat(lat);
  const parsedLng = parseFloat(lng);
  const parsedRadius = parseFloat(radius);

  if (isNaN(parsedLat) || isNaN(parsedLng) || isNaN(parsedRadius) || parsedRadius < 0) {
    return { success: false, error: 'Invalid coordinate or radius format' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Config');

  if (!sheet) {
    sheet = ss.insertSheet('Config');
    sheet.getRange('A1:B1').setValues([['Parameter', 'Value']]);
    sheet.getRange('A2').setValue('Target Latitude');
    sheet.getRange('A3').setValue('Target Longitude');
    sheet.getRange('A4').setValue('Allowed Radius (KM)');
    sheet.getRange('A5').setValue('Require Admin For Register');
    sheet.setColumnWidth(1, 180);
  }

  sheet.getRange('B2').setValue(parsedLat);
  sheet.getRange('B3').setValue(parsedLng);
  sheet.getRange('B4').setValue(parsedRadius);
  if (typeof requireAdminForRegister === 'boolean') {
    sheet.getRange('A5').setValue('Require Admin For Register');
    sheet.getRange('B5').setValue(requireAdminForRegister ? 'true' : 'false');
  }

  return { success: true, message: 'บันทึกการตั้งค่าลง Google Sheets เรียบร้อย' };
}

function getConfig() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Config');

  let config = { lat: 0, lng: 0, radius: 0.02, requireAdminForRegister: false };

  if (sheet) {
    const latVal = sheet.getRange('B2').getValue();
    const lngVal = sheet.getRange('B3').getValue();
    const radiusVal = sheet.getRange('B4').getValue();
    const regLockVal = sheet.getRange('B5').getValue();

    if (latVal !== '') config.lat = parseFloat(latVal);
    if (lngVal !== '') config.lng = parseFloat(lngVal);
    if (radiusVal !== '') config.radius = parseFloat(radiusVal);
    if (regLockVal === true || String(regLockVal).trim().toLowerCase() === 'true') {
      config.requireAdminForRegister = true;
    }
  }

  return config;
}

// ฟังก์ชันสำหรับทดสอบขอสิทธิ์เข้าถึง Google Sheets ครั้งแรก
function testSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Logger.log('เชื่อมต่อ Google Sheets สำเร็จ: ' + ss.getName());
}
