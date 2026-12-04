/**
 * ============================================================================
 * ระบบบันทึกและอนุมัติวันลางานออนไลน์ (Thai Government Leave Management System)
 * Version: 3.0.0 (Open-Source Public Release)
 * 
 * Developed by: Jakkrapong Srisuwan (GISTDA)
 * Co-developed with: Gemini Neon
 * License: MIT
 * 
 * วิธีติดตั้งครั้งแรก:
 * 1. นำไฟล์ Code.gs และ Index.html ไปวางใน Google Apps Script ที่ผูกกับ Google Sheets
 * 2. เลือกฟังก์ชัน setupDatabase() แล้วกด Run 1 ครั้ง เพื่อสร้างฐานข้อมูล 5 แท็บและโฟลเดอร์ Drive อัตโนมัติ
 * 3. กด Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone)
 * ============================================================================
 */

const APP_TITLE = 'ระบบวันลาพนักงาน_ปีงบ2570';
// สามารถเปลี่ยนเป็นลิงก์รูปโลโก้ของหน่วยงาน (เช่น https://lh3.googleusercontent.com/d/<FILE_ID>)
const LOGO_URL = '';
const CACHE_TTL_SECONDS = 300; // แคชข้อมูลพื้นฐาน 5 นาที เพื่อเพิ่มความเร็วในการโหลด

const SHEETS = {
  USERS: 'Users',
  HOLIDAYS: 'Holidays',
  REQUESTS: 'LeaveRequests',
  LOGS: 'AuditLogs',
  SETTINGS: 'Settings'
};

// =========================================================================
// 1. ฟังก์ชันติดตั้งฐานข้อมูลอัตโนมัติ (กดรัน 1 ครั้งตอนเริ่มสร้างโปรเจกต์)
// =========================================================================
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // สร้างโฟลเดอร์เก็บไฟล์แนบ (ใบรับรองแพทย์/เอกสารประกอบ) ใน Google Drive
  let folderId = '';
  const folders = DriveApp.getFoldersByName('LeaveSystem_Attachments_FY2570');
  if (folders.hasNext()) {
    folderId = folders.next().getId();
  } else {
    folderId = DriveApp.createFolder('LeaveSystem_Attachments_FY2570').getId();
  }

  // 1. แท็บ Settings
  let shSet = ss.getSheetByName(SHEETS.SETTINGS) || ss.insertSheet(SHEETS.SETTINGS);
  if (shSet.getLastRow() === 0) {
    shSet.appendRow(['Key', 'Value', 'Description']);
    shSet.getRange('B:B').setNumberFormat('@');
    shSet.getRange(2, 1, 11, 3).setValues([
      ['FISCAL_YEAR', '2570', 'ปีงบประมาณ (พ.ศ.)'],
      ['START_DATE', '2026-12-01', 'วันที่เริ่มเก็บข้อมูลในระบบ (YYYY-MM-DD ค.ศ.)'],
      ['END_DATE', '2027-09-30', 'วันสิ้นสุดปีงบประมาณ (YYYY-MM-DD ค.ศ.)'],
      ['MAX_SICK_DAYS', 60, 'สิทธิ์ลาป่วยสูงสุด (วันทำการ)'],
      ['MAX_PERSONAL_DAYS', 30, 'สิทธิ์ลากิจสูงสุด (วันทำการ)'],
      ['WARN_SICK_DAYS', 20, 'เกณฑ์แนะนำลาป่วยไม่ควรเกิน (วันทำการ)'],
      ['WARN_PERSONAL_DAYS', 10, 'เกณฑ์แนะนำลากิจไม่ควรเกิน (วันทำการ)'],
      ['MAX_TOTAL_SLIPS', 20, 'จำนวนใบลารวมสูงสุด (ใบ)'],
      ['WARN_TOTAL_SLIPS', 10, 'เกณฑ์แนะนำจำนวนใบลารวมไม่ควรเกิน (ใบ)'],
      ['MAX_CONTINUOUS_LEAVES', 2, 'สิทธิ์ลาต่อเนื่องติดวันหยุดนักขัตฤกษ์สูงสุด (ครั้ง)'],
      ['DRIVE_FOLDER_ID', folderId, 'ID โฟลเดอร์เก็บไฟล์แนบใน Google Drive']
    ]);
    shSet.getRange('A1:C1').setFontWeight('bold').setBackground('#e8f0fe');
    shSet.setFrozenRows(1);
  }

  // 2. แท็บ Users (ข้อมูลจำลองตัวอย่าง — แก้ไขเป็นรายชื่อจริงของทีมได้ทันที)
  let shUser = ss.getSheetByName(SHEETS.USERS) || ss.insertSheet(SHEETS.USERS);
  if (shUser.getLastRow() === 0) {
    shUser.appendRow(['UserID', 'NameTH', 'NameEN', 'PIN', 'Position', 'Role', 'Active']);
    shUser.getRange('D:D').setNumberFormat('@'); // บังคับเก็บ PIN เป็นข้อความ ป้องกันเลข 0 นำหน้าหาย
    const mockUsers = [
      ['ADM01', 'ผู้ดูแลระบบ', 'admin', '123456', 'ผู้ดูแลระบบ', 'ADMIN', 'TRUE'],
      ['EMP01', 'นายสมชาย ใจดี', 'somchai', '111111', 'พนักงานโครงการ', 'USER', 'TRUE'],
      ['EMP02', 'นางสาวสมหญิง รักงาน', 'somying', '222222', 'พนักงานโครงการ', 'USER', 'TRUE'],
      ['EMP03', 'นายวิชัย มุ่งมั่น', 'wichai', '333333', 'พนักงานโครงการ', 'USER', 'TRUE'],
      ['EMP04', 'นางสาวมานี มีสุข', 'manee', '444444', 'พนักงานโครงการ', 'USER', 'TRUE'],
      ['EMP05', 'นายปิติ ยินดี', 'piti', '555555', 'พนักงานโครงการ', 'USER', 'TRUE']
    ];
    shUser.getRange(2, 1, mockUsers.length, 7).setValues(mockUsers);
    shUser.getRange('A1:G1').setFontWeight('bold').setBackground('#e8f0fe');
    shUser.setFrozenRows(1);
  }

  // 3. แท็บ Holidays (วันหยุดราชการไทย ปีงบประมาณ 2570)
  let shHol = ss.getSheetByName(SHEETS.HOLIDAYS) || ss.insertSheet(SHEETS.HOLIDAYS);
  if (shHol.getLastRow() === 0) {
    shHol.appendRow(['Date', 'HolidayName', 'FiscalYear']);
    shHol.getRange('A:A').setNumberFormat('@');
    const holidays = [
      ['2026-12-05', 'วันคล้ายวันพระบรมราชสมภพ ร.9 / วันพ่อแห่งชาติ', '2570'],
      ['2026-12-07', 'วันหยุดชดเชยวันพ่อแห่งชาติ', '2570'],
      ['2026-12-10', 'วันรัฐธรรมนูญ', '2570'],
      ['2026-12-31', 'วันสิ้นปี', '2570'],
      ['2027-01-01', 'วันขึ้นปีใหม่', '2570'],
      ['2027-02-22', 'วันหยุดชดเชยวันมาฆบูชา (โปรดตรวจสอบประกาศ ครม.)', '2570'],
      ['2027-04-06', 'วันจักรี', '2570'],
      ['2027-04-13', 'วันสงกรานต์', '2570'],
      ['2027-04-14', 'วันสงกรานต์', '2570'],
      ['2027-04-15', 'วันสงกรานต์', '2570'],
      ['2027-05-04', 'วันฉัตรมงคล', '2570'],
      ['2027-05-20', 'วันวิสาขบูชา (โปรดตรวจสอบประกาศ ครม.)', '2570'],
      ['2027-06-03', 'วันเฉลิมพระชนมพรรษาพระราชินี', '2570'],
      ['2027-07-19', 'วันอาสาฬหบูชา (โปรดตรวจสอบประกาศ ครม.)', '2570'],
      ['2027-07-20', 'วันเข้าพรรษา (โปรดตรวจสอบประกาศ ครม.)', '2570'],
      ['2027-07-28', 'วันเฉลิมพระชนมพรรษา ร.10', '2570'],
      ['2027-08-12', 'วันแม่แห่งชาติ', '2570']
    ];
    shHol.getRange(2, 1, holidays.length, 3).setValues(holidays);
    shHol.getRange('A1:C1').setFontWeight('bold').setBackground('#e8f0fe');
    shHol.setFrozenRows(1);
  }

  // 4. แท็บ LeaveRequests (ตารางหลักเก็บใบลาถาวร รองรับการทำ Dashboard / Looker Studio)
  let shReq = ss.getSheetByName(SHEETS.REQUESTS) || ss.insertSheet(SHEETS.REQUESTS);
  if (shReq.getLastRow() === 0) {
    shReq.appendRow([
      'RequestID', 'SubmittedAt', 'FiscalYear', 'UserID', 'UserName',
      'LeaveType', 'Reason', 'StartDate', 'EndDate',
      'StartHalfAfternoon', 'EndHalfMorning', 'WorkingDays',
      'SlipCount', 'ChainGroupID', 'ChainedTotalDays',
      'IsContinuousHoliday', 'ContinuousDetail',
      'ContactInfo', 'SubstituteName', 'AttachmentURL', 'AttachmentName',
      'WarningFlags', 'Status', 'ApproverName', 'ApprovedAt', 'AdminNote'
    ]);
    shReq.getRange('H:I').setNumberFormat('@');
    shReq.getRange('A1:Z1').setFontWeight('bold').setBackground('#e8f0fe');
    shReq.setFrozenRows(1);
  }

  // 5. แท็บ AuditLogs (เก็บ Log ถาวรทุก Event ไม่มีการลบ)
  let shLog = ss.getSheetByName(SHEETS.LOGS) || ss.insertSheet(SHEETS.LOGS);
  if (shLog.getLastRow() === 0) {
    shLog.appendRow(['Timestamp', 'ActorID', 'ActorName', 'Action', 'TargetID', 'OldStatus', 'NewStatus', 'Detail']);
    shLog.getRange('A1:H1').setFontWeight('bold').setBackground('#fce8e6');
    shLog.setFrozenRows(1);
  }

  clearSystemCache();
  Logger.log('ติดตั้งฐานข้อมูลสำเร็จ! โฟลเดอร์ Drive ID: ' + folderId);
}

// =========================================================================
// 2. Web App Entry Point
// =========================================================================
function doGet() {
  const output = HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(APP_TITLE)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');

  if (LOGO_URL) {
    try {
      output.setFaviconUrl(LOGO_URL + '=s64#.png');
    } catch (e) {}
  }
  return output;
}

// =========================================================================
// 3. Cache & Helper Functions (ลดเวลาโหลดข้อมูลจาก Google Sheets)
// =========================================================================
function clearSystemCache() {
  const cache = CacheService.getScriptCache();
  cache.removeAll(['SETTINGS_MAP', 'HOLIDAYS_MAP', 'ALL_USERS']);
}

function getCachedOrFetch(key, fetcher, forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get(key);
    if (cached) {
      try { return JSON.parse(cached); } catch (e) {}
    }
  }
  const fresh = fetcher();
  try {
    cache.put(key, JSON.stringify(fresh), CACHE_TTL_SECONDS);
  } catch (e) {}
  return fresh;
}

function getSettingsMap(forceRefresh) {
  return getCachedOrFetch('SETTINGS_MAP', function() {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.SETTINGS);
    const data = sh.getDataRange().getValues();
    const map = {
      WARN_SICK_DAYS: 20,
      WARN_PERSONAL_DAYS: 10,
      WARN_TOTAL_SLIPS: 10
    };
    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      const key = String(data[i][0]).trim();
      const val = data[i][1];
      map[key] = (val instanceof Date)
        ? Utilities.formatDate(val, 'Asia/Bangkok', 'yyyy-MM-dd')
        : val;
    }
    return map;
  }, forceRefresh);
}

function getHolidaysMap(forceRefresh) {
  return getCachedOrFetch('HOLIDAYS_MAP', function() {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.HOLIDAYS);
    const data = sh.getDataRange().getValues();
    const map = {};
    for (let i = 1; i < data.length; i++) {
      let raw = data[i][0];
      if (!raw) continue;
      let dStr = (raw instanceof Date)
        ? Utilities.formatDate(raw, 'Asia/Bangkok', 'yyyy-MM-dd')
        : String(raw).trim();
      map[dStr] = String(data[i][1] || 'วันหยุดราชการ');
    }
    return map;
  }, forceRefresh);
}

function getAllUsers(forceRefresh) {
  return getCachedOrFetch('ALL_USERS', function() {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.USERS);
    const data = sh.getDataRange().getValues();
    const users = [];
    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      if (String(data[i][6]).toUpperCase() === 'FALSE') continue;
      users.push({
        userId: String(data[i][0]).trim(),
        nameTH: String(data[i][1]).trim(),
        nameEN: String(data[i][2]).trim(),
        pin: String(data[i][3]).trim(),
        position: String(data[i][4]).trim(),
        role: String(data[i][5]).trim().toUpperCase()
      });
    }
    return users;
  }, forceRefresh);
}

function getAllRequestsRaw() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.REQUESTS);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const data = sh.getRange(2, 1, lastRow - 1, 26).getValues();
  return data.map((r, idx) => ({
    rowIndex: idx + 2,
    requestId: String(r[0]),
    submittedAt: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Bangkok', 'dd/MM/yyyy HH:mm') : String(r[1]),
    fiscalYear: String(r[2]),
    userId: String(r[3]),
    userName: String(r[4]),
    leaveType: String(r[5]),
    reason: String(r[6]),
    startDate: r[7] instanceof Date ? Utilities.formatDate(r[7], 'Asia/Bangkok', 'yyyy-MM-dd') : String(r[7]),
    endDate: r[8] instanceof Date ? Utilities.formatDate(r[8], 'Asia/Bangkok', 'yyyy-MM-dd') : String(r[8]),
    startHalfAfternoon: r[9] === true || String(r[9]).toUpperCase() === 'TRUE',
    endHalfMorning: r[10] === true || String(r[10]).toUpperCase() === 'TRUE',
    workingDays: Number(r[11]) || 0,
    slipCount: Number(r[12]) || 0,
    chainGroupId: String(r[13] || ''),
    chainedTotalDays: Number(r[14]) || 0,
    isContinuousHoliday: r[15] === true || String(r[15]).toUpperCase() === 'TRUE',
    continuousDetail: String(r[16] || ''),
    contactInfo: String(r[17] || ''),
    substituteName: String(r[18] || ''),
    attachmentUrl: String(r[19] || ''),
    attachmentName: String(r[20] || ''),
    warningFlags: String(r[21] || ''),
    status: String(r[22] || 'รออนุมัติ'),
    approverName: String(r[23] || ''),
    approvedAt: r[24] instanceof Date ? Utilities.formatDate(r[24], 'Asia/Bangkok', 'dd/MM/yyyy HH:mm') : String(r[24] || ''),
    adminNote: String(r[25] || '')
  }));
}

function writeAuditLog(actorId, actorName, action, targetId, oldStatus, newStatus, detailObj) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.LOGS);
  sh.appendRow([
    new Date(),
    actorId,
    actorName,
    action,
    targetId,
    oldStatus || '-',
    newStatus || '-',
    typeof detailObj === 'string' ? detailObj : JSON.stringify(detailObj || {})
  ]);
}

// =========================================================================
// 4. Date & Business Rules Engine
// =========================================================================
function parseYMD(str) { const p = str.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); }
function formatYMD(d) { return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; }
function addDays(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }
function isWeekend(d) { const day = d.getDay(); return day === 0 || day === 6; }
function isWorkingDay(d, holidaysMap) { return !isWeekend(d) && !holidaysMap[formatYMD(d)]; }

function getPrevWorkingDay(dateStr, holidaysMap) {
  let d = addDays(parseYMD(dateStr), -1);
  for (let i = 0; i < 30; i++) {
    if (isWorkingDay(d, holidaysMap)) return formatYMD(d);
    d = addDays(d, -1);
  }
  return '';
}

function getNextWorkingDay(dateStr, holidaysMap) {
  let d = addDays(parseYMD(dateStr), 1);
  for (let i = 0; i < 30; i++) {
    if (isWorkingDay(d, holidaysMap)) return formatYMD(d);
    d = addDays(d, 1);
  }
  return '';
}

function calculateWorkingDays(startStr, endStr, startHalfPM, endHalfAM, holidaysMap) {
  const start = parseYMD(startStr);
  const end = parseYMD(endStr);
  if (end < start) return 0;

  let count = 0;
  let cur = new Date(start);
  while (cur <= end) {
    if (isWorkingDay(cur, holidaysMap)) count++;
    cur = addDays(cur, 1);
  }
  if (count === 0) return 0;

  if (startStr === endStr) {
    return (startHalfPM || endHalfAM) ? 0.5 : 1;
  } else {
    if (startHalfPM && isWorkingDay(start, holidaysMap)) count -= 0.5;
    if (endHalfAM && isWorkingDay(end, holidaysMap)) count -= 0.5;
    return Math.max(0, count);
  }
}

function checkContinuousHoliday(startStr, endStr, holidaysMap) {
  const start = parseYMD(startStr);
  const end = parseYMD(endStr);
  const matched = [];

  let cur = new Date(start);
  while (cur <= end) {
    const key = formatYMD(cur);
    if (holidaysMap[key]) matched.push(`${key} (${holidaysMap[key]})`);
    cur = addDays(cur, 1);
  }

  let back = addDays(start, -1);
  for (let i = 0; i < 15; i++) {
    const key = formatYMD(back);
    if (holidaysMap[key]) { matched.push(`${key} (${holidaysMap[key]})`); break; }
    if (isWeekend(back)) { back = addDays(back, -1); continue; }
    break;
  }

  let fwd = addDays(end, 1);
  for (let i = 0; i < 15; i++) {
    const key = formatYMD(fwd);
    if (holidaysMap[key]) { matched.push(`${key} (${holidaysMap[key]})`); break; }
    if (isWeekend(fwd)) { fwd = addDays(fwd, 1); continue; }
    break;
  }

  const unique = [...new Set(matched)];
  return { isContinuous: unique.length > 0, detail: unique.join(', ') };
}

function computeUserStats(userId, allRequests, settings) {
  const fy = String(settings.FISCAL_YEAR || '2570');
  const maxSick = Number(settings.MAX_SICK_DAYS || 60);
  const maxPersonal = Number(settings.MAX_PERSONAL_DAYS || 30);
  const warnSick = Number(settings.WARN_SICK_DAYS || 20);
  const warnPersonal = Number(settings.WARN_PERSONAL_DAYS || 10);
  const maxSlips = Number(settings.MAX_TOTAL_SLIPS || 20);
  const warnSlips = Number(settings.WARN_TOTAL_SLIPS || 10);
  const maxCont = Number(settings.MAX_CONTINUOUS_LEAVES || 2);

  const userReqs = allRequests.filter(r => r.userId === userId && r.fiscalYear === fy);

  const stats = {
    sick: { quota: maxSick, warnLimit: warnSick, approved: 0, pending: 0, remaining: maxSick },
    personal: { quota: maxPersonal, warnLimit: warnPersonal, approved: 0, pending: 0, remaining: maxPersonal },
    continuous: { quota: maxCont, approved: 0, pending: 0, remaining: maxCont },
    slips: { quota: maxSlips, warnLimit: warnSlips, approved: 0, pending: 0, remaining: maxSlips }
  };

  userReqs.forEach(r => {
    if (r.status === 'อนุมัติแล้ว' || r.status === 'ขอยกเลิก (รออนุมัติ)') {
      if (r.leaveType === 'ลาป่วย') stats.sick.approved += r.workingDays;
      if (r.leaveType === 'ลากิจ') stats.personal.approved += r.workingDays;
      if (r.isContinuousHoliday && r.slipCount > 0) stats.continuous.approved += 1;
      stats.slips.approved += r.slipCount;
    } else if (r.status === 'รออนุมัติ') {
      if (r.leaveType === 'ลาป่วย') stats.sick.pending += r.workingDays;
      if (r.leaveType === 'ลากิจ') stats.personal.pending += r.workingDays;
      if (r.isContinuousHoliday && r.slipCount > 0) stats.continuous.pending += 1;
      stats.slips.pending += r.slipCount;
    }
  });

  stats.sick.remaining = Math.max(0, maxSick - stats.sick.approved);
  stats.personal.remaining = Math.max(0, maxPersonal - stats.personal.approved);
  stats.continuous.remaining = Math.max(0, maxCont - stats.continuous.approved);
  stats.slips.remaining = Math.max(0, maxSlips - stats.slips.approved);

  return stats;
}

// =========================================================================
// 5. API Endpoints
// =========================================================================
function loginUser(identifier, pin) {
  const idClean = String(identifier || '').trim().toLowerCase();
  const pinClean = String(pin || '').trim();
  if (!idClean || !pinClean) return { success: false, message: 'กรุณากรอกชื่อและรหัส PIN ให้ครบถ้วน' };

  const users = getAllUsers(false);
  const matched = users.find(u =>
    (u.nameTH.toLowerCase() === idClean || u.nameEN.toLowerCase() === idClean || u.userId.toLowerCase() === idClean)
    && u.pin === pinClean
  );

  if (!matched) return { success: false, message: 'ชื่อผู้ใช้หรือรหัส PIN ไม่ถูกต้อง' };

  writeAuditLog(matched.userId, matched.nameTH, 'LOGIN', '-', '-', '-', 'เข้าสู่ระบบสำเร็จ');
  return getAppData(matched.userId, false);
}

function getAppData(userId, forceRefresh) {
  if (forceRefresh) clearSystemCache();

  const users = getAllUsers(!!forceRefresh);
  const currentUser = users.find(u => u.userId === userId);
  if (!currentUser) return { success: false, message: 'ไม่พบข้อมูลผู้ใช้งาน' };

  const settings = getSettingsMap(!!forceRefresh);
  const holidays = getHolidaysMap(!!forceRefresh);
  const allRequests = getAllRequestsRaw();

  const employeesOnly = users.filter(u => u.role !== 'ADMIN');
  const colleagues = employeesOnly.map(u => ({ userId: u.userId, nameTH: u.nameTH, position: u.position }));

  let myStats = null;
  let myRequests = [];
  if (currentUser.role !== 'ADMIN') {
    myStats = computeUserStats(currentUser.userId, allRequests, settings);
    myRequests = allRequests.filter(r => r.userId === currentUser.userId).reverse();
  }

  let adminData = null;
  if (currentUser.role === 'ADMIN') {
    const overview = employeesOnly.map(u => ({
      userId: u.userId,
      nameTH: u.nameTH,
      position: u.position,
      role: u.role,
      stats: computeUserStats(u.userId, allRequests, settings)
    }));
    const pendingRequests = allRequests
      .filter(r => r.status === 'รออนุมัติ' || r.status === 'ขอยกเลิก (รออนุมัติ)')
      .reverse();
    const recentAll = allRequests.slice().reverse();
    adminData = { overview, pendingRequests, recentAll };
  }

  return {
    success: true,
    user: {
      userId: currentUser.userId,
      nameTH: currentUser.nameTH,
      nameEN: currentUser.nameEN,
      position: currentUser.position,
      role: currentUser.role
    },
    settings,
    holidays,
    colleagues,
    myStats,
    myRequests,
    adminData
  };
}

function submitLeaveRequest(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (e) {
    return { success: false, message: 'ระบบกำลังบันทึกข้อมูลของผู้อื่น กรุณากดส่งใหม่อีกครั้ง' };
  }

  try {
    const users = getAllUsers(false);
    const user = users.find(u => u.userId === payload.userId);
    if (!user) return { success: false, message: 'ไม่พบข้อมูลพนักงาน' };
    if (user.role === 'ADMIN') return { success: false, message: 'บัญชีผู้ดูแลระบบ (Admin) ไม่สามารถยื่นใบลาได้' };

    const settings = getSettingsMap(false);
    const holidays = getHolidaysMap(false);
    const allRequests = getAllRequestsRaw();
    const fy = String(settings.FISCAL_YEAR || '2570');

    const { leaveType, reason, startDate, endDate, startHalfAfternoon, endHalfMorning, contactInfo, substituteName, fileData } = payload;

    if (!leaveType || !reason || !startDate || !endDate || !contactInfo) {
      return { success: false, message: 'กรุณากรอกข้อมูลที่มีเครื่องหมาย * ให้ครบถ้วน' };
    }
    if (leaveType === 'ลากิจ' && !substituteName) {
      return { success: false, message: 'การลากิจจำเป็นต้องระบุผู้ปฏิบัติงานแทน' };
    }
    if (startDate < String(settings.START_DATE) || endDate > String(settings.END_DATE)) {
      return { success: false, message: `วันที่ลาต้องอยู่ในช่วงปีงบประมาณ ${fy}` };
    }

    const workingDays = calculateWorkingDays(startDate, endDate, startHalfAfternoon, endHalfMorning, holidays);
    if (workingDays <= 0) {
      return { success: false, message: 'ช่วงวันที่เลือกไม่มีวันทำการ (ตรงกับวันหยุดทั้งหมด)' };
    }

    const activeStatuses = ['รออนุมัติ', 'อนุมัติแล้ว', 'ขอยกเลิก (รออนุมัติ)'];
    const activeUserReqs = allRequests.filter(r =>
      r.userId === user.userId && r.fiscalYear === fy && activeStatuses.includes(r.status)
    );
    const overlap = activeUserReqs.find(r => !(endDate < r.startDate || startDate > r.endDate));
    if (overlap) {
      return { success: false, message: `ช่วงวันที่เลือกซ้ำซ้อนกับใบลาเลขที่ ${overlap.requestId}` };
    }

    // รวบใบลาป่วยติดวันทำการอัตโนมัติ (ข้ามเสาร์-อาทิตย์และวันหยุดราชการ)
    let slipCount = 1;
    let reqId = 'LV-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyMMdd-HHmmss');
    let chainGroupId = reqId;
    let chainedTotalDays = workingDays;
    let chainHasCert = false;

    if (leaveType === 'ลาป่วย') {
      const prevWD = getPrevWorkingDay(startDate, holidays);
      const nextWD = getNextWorkingDay(endDate, holidays);
      const adjacentSick = activeUserReqs.filter(r =>
        r.leaveType === 'ลาป่วย' && (r.endDate === prevWD || r.startDate === nextWD)
      );
      if (adjacentSick.length > 0) {
        slipCount = 0;
        chainGroupId = adjacentSick[0].chainGroupId || adjacentSick[0].requestId;
        const sameGroup = activeUserReqs.filter(r => r.chainGroupId === chainGroupId);
        const existingDays = sameGroup.reduce((sum, r) => sum + r.workingDays, 0);
        chainedTotalDays = existingDays + workingDays;
        chainHasCert = sameGroup.some(r => r.attachmentUrl !== '');
      }
    }

    if (leaveType === 'ลาป่วย' && chainedTotalDays >= 3 && !fileData && !chainHasCert) {
      return { success: false, message: `ลาป่วยติดต่อกัน ${chainedTotalDays} วันทำการ จำเป็นต้องแนบใบรับรองแพทย์` };
    }

    const contCheck = checkContinuousHoliday(startDate, endDate, holidays);
    const stats = computeUserStats(user.userId, allRequests, settings);

    // ================= HARD LIMIT BLOCK =================
    const totalSlipsAfter = stats.slips.approved + stats.slips.pending + slipCount;
    const totalContAfter = stats.continuous.approved + stats.continuous.pending + ((contCheck.isContinuous && slipCount > 0) ? 1 : 0);
    const totalSickAfter = stats.sick.approved + stats.sick.pending + (leaveType === 'ลาป่วย' ? workingDays : 0);
    const totalPersonalAfter = stats.personal.approved + stats.personal.pending + (leaveType === 'ลากิจ' ? workingDays : 0);

    if (totalSlipsAfter > stats.slips.quota) {
      return { success: false, message: `ไม่สามารถยื่นลาได้: จำนวนใบลารวมครบโควตาสูงสุด (${stats.slips.quota} ใบ) แล้ว` };
    }
    if (contCheck.isContinuous && totalContAfter > stats.continuous.quota) {
      return { success: false, message: `ไม่สามารถยื่นลาได้: สิทธิ์ลาต่อเนื่องติดวันหยุดครบโควตาสูงสุด (${stats.continuous.quota} ครั้ง) แล้ว` };
    }
    if (leaveType === 'ลาป่วย' && totalSickAfter > stats.sick.quota) {
      return { success: false, message: `ไม่สามารถยื่นลาได้: วันลาป่วยเกินสิทธิ์สูงสุด (${stats.sick.quota} วัน)` };
    }
    if (leaveType === 'ลากิจ' && totalPersonalAfter > stats.personal.quota) {
      return { success: false, message: `ไม่สามารถยื่นลาได้: วันลากิจเกินสิทธิ์สูงสุด (${stats.personal.quota} วัน)` };
    }

    // ================= SOFT WARNING FLAGS (ป่วย > 20 / กิจ > 10 / ใบลา > 10) =================
    const warnings = [];
    if (leaveType === 'ลาป่วย' && totalSickAfter > stats.sick.warnLimit) {
      warnings.push(`ลาป่วยเกินเกณฑ์แนะนำ (${totalSickAfter}/${stats.sick.warnLimit} วัน)`);
    }
    if (leaveType === 'ลากิจ' && totalPersonalAfter > stats.personal.warnLimit) {
      warnings.push(`ลากิจเกินเกณฑ์แนะนำ (${totalPersonalAfter}/${stats.personal.warnLimit} วัน)`);
    }
    if (totalSlipsAfter > stats.slips.warnLimit) {
      warnings.push(`รวมใบลาเกินเกณฑ์แนะนำ (${totalSlipsAfter}/${stats.slips.warnLimit} ใบ)`);
    }
    if (slipCount === 0) {
      warnings.push(`รวบใบลาป่วยติดวันทำการร่วมกับกลุ่ม ${chainGroupId} (รวม ${chainedTotalDays} วัน)`);
    }

    let attachmentUrl = '';
    let attachmentName = '';
    if (fileData && fileData.base64) {
      const folder = DriveApp.getFolderById(settings.DRIVE_FOLDER_ID);
      const bytes = Utilities.base64Decode(fileData.base64);
      const blob = Utilities.newBlob(bytes, fileData.mimeType, `${reqId}_${user.userId}_${fileData.name}`);
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      attachmentUrl = file.getUrl();
      attachmentName = fileData.name;
    }

    const finalSub = (leaveType === 'ลาป่วย') ? '-' : (substituteName || '-');

    const shReq = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.REQUESTS);
    shReq.appendRow([
      reqId, new Date(), fy, user.userId, user.nameTH,
      leaveType, reason, startDate, endDate,
      !!startHalfAfternoon, !!endHalfMorning, workingDays,
      slipCount, chainGroupId, chainedTotalDays,
      contCheck.isContinuous, contCheck.detail,
      contactInfo, finalSub, attachmentUrl, attachmentName,
      warnings.join(' | '), 'รออนุมัติ', '', '', ''
    ]);

    writeAuditLog(user.userId, user.nameTH, 'SUBMIT_LEAVE', reqId, '-', 'รออนุมัติ', {
      leaveType, startDate, endDate, workingDays, slipCount, isContinuous: contCheck.isContinuous, warnings
    });

    const refreshed = getAppData(user.userId, false);
    refreshed.message = 'ส่งใบลาเรียบร้อยแล้ว (สถานะ: รออนุมัติ)';
    return refreshed;

  } catch (err) {
    return { success: false, message: 'เกิดข้อผิดพลาด: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function cancelLeaveByEmployee(userId, requestId, cancelReason) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (e) {
    return { success: false, message: 'ระบบไม่ว่าง กรุณาลองใหม่อีกครั้ง' };
  }

  try {
    const users = getAllUsers(false);
    const user = users.find(u => u.userId === userId);
    if (!user) return { success: false, message: 'ไม่พบข้อมูลพนักงาน' };

    const shReq = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.REQUESTS);
    const allReqs = getAllRequestsRaw();
    const target = allReqs.find(r => r.requestId === requestId && r.userId === userId);
    if (!target) return { success: false, message: 'ไม่พบใบลาที่ต้องการยกเลิก' };

    const reasonClean = String(cancelReason || '').trim();
    const oldStatus = target.status;

    if (oldStatus === 'รออนุมัติ') {
      const noteText = `พนักงานยกเลิกเอง${reasonClean ? ': ' + reasonClean : ''}`;
      shReq.getRange(target.rowIndex, 23, 1, 4).setValues([[
        'ยกเลิกแล้ว', user.nameTH + ' (ยกเลิกเอง)', new Date(), noteText
      ]]);
      writeAuditLog(user.userId, user.nameTH, 'USER_CANCEL_PENDING', requestId, oldStatus, 'ยกเลิกแล้ว', { reason: reasonClean });

      const refreshed = getAppData(user.userId, false);
      refreshed.message = `ยกเลิกใบลา ${requestId} และคืนสิทธิ์เรียบร้อยแล้ว`;
      return refreshed;

    } else if (oldStatus === 'อนุมัติแล้ว') {
      if (!reasonClean) return { success: false, message: 'กรุณาระบุเหตุผลการขอยกเลิกใบลา' };
      const combinedNote = target.adminNote
        ? `${target.adminNote} | [พนักงานขอยกเลิก: ${reasonClean}]`
        : `[พนักงานขอยกเลิก: ${reasonClean}]`;

      shReq.getRange(target.rowIndex, 23).setValue('ขอยกเลิก (รออนุมัติ)');
      shReq.getRange(target.rowIndex, 26).setValue(combinedNote);
      writeAuditLog(user.userId, user.nameTH, 'USER_REQUEST_CANCEL', requestId, oldStatus, 'ขอยกเลิก (รออนุมัติ)', { reason: reasonClean });

      const refreshed = getAppData(user.userId, false);
      refreshed.message = `ส่งคำขอยกเลิกใบลา ${requestId} ไปยังแอดมินเรียบร้อยแล้ว`;
      return refreshed;

    } else {
      return { success: false, message: `ไม่สามารถยกเลิกใบลาที่มีสถานะ "${oldStatus}" ได้` };
    }
  } catch (err) {
    return { success: false, message: 'เกิดข้อผิดพลาด: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function processApproval(adminUserId, requestId, decision, adminNote) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (e) {
    return { success: false, message: 'ระบบไม่ว่าง กรุณาลองใหม่อีกครั้ง' };
  }

  try {
    const users = getAllUsers(false);
    const admin = users.find(u => u.userId === adminUserId && u.role === 'ADMIN');
    if (!admin) return { success: false, message: 'ไม่มีสิทธิ์ดำเนินการ' };

    const shReq = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.REQUESTS);
    const allReqs = getAllRequestsRaw();
    const target = allReqs.find(r => r.requestId === requestId);
    if (!target) return { success: false, message: 'ไม่พบใบลาที่ระบุ' };

    const oldStatus = target.status;
    const noteClean = String(adminNote || '').trim();
    let newStatus = oldStatus;
    let actionMsg = '';

    if (decision === 'APPROVE') {
      newStatus = 'อนุมัติแล้ว';
      actionMsg = `อนุมัติใบลา ${requestId} เรียบร้อยแล้ว`;
    } else if (decision === 'REJECT') {
      newStatus = 'ไม่อนุมัติ';
      actionMsg = `บันทึกไม่อนุมัติใบลา ${requestId} เรียบร้อยแล้ว`;
    } else if (decision === 'APPROVE_CANCEL') {
      newStatus = 'ยกเลิกแล้ว';
      actionMsg = `อนุมัติการยกเลิกใบลา ${requestId} และคืนสิทธิ์เรียบร้อยแล้ว`;
    } else if (decision === 'REJECT_CANCEL') {
      newStatus = 'อนุมัติแล้ว';
      actionMsg = `ไม่อนุมัติการยกเลิก (คงสถานะอนุมัติเดิม) สำหรับ ${requestId}`;
    } else if (decision === 'ADMIN_FORCE_CANCEL') {
      newStatus = 'ยกเลิกแล้ว';
      actionMsg = `แอดมินยกเลิกใบลา ${requestId} และคืนสิทธิ์เรียบร้อยแล้ว`;
    } else {
      return { success: false, message: 'คำสั่งไม่ถูกต้อง' };
    }

    const finalNote = noteClean
      ? (target.adminNote ? `${target.adminNote} | [แอดมิน: ${noteClean}]` : noteClean)
      : target.adminNote;

    shReq.getRange(target.rowIndex, 23, 1, 4).setValues([[
      newStatus, admin.nameTH, new Date(), finalNote
    ]]);

    writeAuditLog(admin.userId, admin.nameTH, 'ADMIN_' + decision, requestId, oldStatus, newStatus, {
      employee: target.userName, adminNote: noteClean
    });

    const refreshed = getAppData(admin.userId, false);
    refreshed.message = actionMsg;
    return refreshed;

  } catch (err) {
    return { success: false, message: 'เกิดข้อผิดพลาด: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function getUserNamesForLogin() {
  return getAllUsers(false).map(u => ({ nameTH: u.nameTH, nameEN: u.nameEN }));
}
