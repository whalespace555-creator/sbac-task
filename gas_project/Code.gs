/**
 * ============================================================================
 * ระบบบันทึกและติดตามการมอบหมายงานอาคารสถานที่ (SBAC Task Assignment System)
 * Backend: Google Apps Script + Google Sheets + Google Drive + Email/Telegram
 * ============================================================================
 */

const SHEETS = {
  MAIN_TASKS: 'MainTasks',
  SUB_TASKS: 'SubTasks',
  TASK_LOGS: 'TaskLogs',
  STAFF: 'Staff',
  SETTINGS: 'Settings',
  ATTENDANCE: 'Attendance',
  TEAMS: 'Teams',
  ROUTINE_TEMPLATES: 'RoutineTemplates',
  ROUTINE_LOGS: 'RoutineLogs'
};

const APP_VERSION = 'v5.2.1';
const ROOT_FOLDER_NAME = 'SBAC_งานอาคารสถานที่_รูปภาพ';
const _REQ_MEMO_ = {};
const SESSION_TTL_SECONDS = 21600; // 6 ชั่วโมง (พร้อมต่ออายุอัตโนมัติขณะใช้งาน)
const WARM_CACHE_TTL_SECONDS = 1200; // 20 นาที: ต้องนานกว่ารอบ Trigger 15 นาที แคชจึงไม่ว่างระหว่างรอบ
const LOGIN_MAX_ATTEMPTS = 5;
const LOGIN_LOCK_SECONDS = 900; // ล็อก 15 นาทีเมื่อเดาผิด 5 ครั้ง
const LOGIN_OTP_TTL_SECONDS = 180; // รหัส LINE OTP อายุ 3 นาที
const PRESET_LOCATIONS = [
  'อาคาร 1',
  'อาคาร 2',
  'อาคาร 3',
  'อาคารปิยะ',
  'ห้อง พมจ',
  'โรงอาหาร',
  'สนามบาส',
  'โรงจอดรถ',
  'หน้าโรงเรียน/ป้อมยาม',
  'แนวรั้ว/บ่อน้ำวัด'
];

// ============================================================================
// SHARED LOCK & LARGE CACHE HELPERS
// ============================================================================
const _LOCK_STATE_ = { depth: 0, lock: null, dirty: false, afterUnlock: [] };

/**
 * ขอล็อกกลางก่อนเขียนชีต (เรียกซ้อนกันได้ในคำขอเดียวกัน) — ต้องคู่กับ releaseScriptLock_() ใน finally เสมอ
 * ห้ามอัปโหลดรูปหรือส่ง LINE ระหว่างถือล็อก ให้ทำก่อนขอล็อก หรือส่งผ่าน runAfterUnlock_()
 */
function acquireScriptLock_(waitMs) {
  if (_LOCK_STATE_.depth === 0) {
    const lock = LockService.getScriptLock();
    lock.waitLock(waitMs || 20000);
    _LOCK_STATE_.lock = lock;
    _LOCK_STATE_.dirty = false;
    // ข้อมูลที่อ่านไว้ก่อนได้ล็อกอาจเก่าแล้ว ให้อ่านใหม่จากชีต
    clearSheetMemo_();
  }
  _LOCK_STATE_.depth++;
}

/** ขอล็อกหลังอัปโหลดรูปแล้ว: ถ้ารอล็อกไม่ไหว ให้ทิ้งรูปที่เพิ่งอัปโหลด จะได้ไม่มีรูปซ้ำเมื่อกดส่งใหม่ */
function acquireLockOrDiscardFiles_(waitMs, files) {
  try {
    acquireScriptLock_(waitMs);
  } catch (err) {
    discardDriveFiles_(files);
    throw err;
  }
}

function discardDriveFiles_(files) {
  (files || []).filter(Boolean).forEach(f => {
    try { f.setTrashed(true); } catch (e) {}
  });
}

function releaseScriptLock_() {
  _LOCK_STATE_.depth--;
  if (_LOCK_STATE_.depth > 0) return;
  const lock = _LOCK_STATE_.lock;
  const jobs = _LOCK_STATE_.afterUnlock;
  _LOCK_STATE_.lock = null;
  _LOCK_STATE_.afterUnlock = [];
  try {
    // เขียนลงชีตให้เสร็จจริงก่อนปล่อยล็อก แล้วล้างแคชซ้ำ เผื่อมีคนอ่านข้อมูลเก่าไปเก็บระหว่างนั้น
    if (typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.flush === 'function') {
      SpreadsheetApp.flush();
    }
    if (_LOCK_STATE_.dirty) invalidateStaffWorkloadCache_();
  } finally {
    _LOCK_STATE_.dirty = false;
    clearSheetMemo_();
    lock.releaseLock();
  }
  jobs.forEach(job => {
    try { job(); } catch (e) { Logger.log('runAfterUnlock_ warn: ' + e.message); }
  });
}

/** งานช้า (เช่น ส่ง LINE) ที่เกิดระหว่างถือล็อก: รอทำหลังปล่อยล็อก / ถ้าไม่ได้ถือล็อกอยู่ให้ทำทันที */
function runAfterUnlock_(job) {
  if (_LOCK_STATE_.depth > 0) _LOCK_STATE_.afterUnlock.push(job);
  else job();
}

function clearSheetMemo_() {
  Object.keys(_REQ_MEMO_).forEach(k => {
    if (k.indexOf('SH_') === 0 || k.indexOf('RAW_') === 0) delete _REQ_MEMO_[k];
  });
}

/** หาแถวจากรหัสในคอลัมน์ A โดยอ่านเฉพาะคอลัมน์รหัสและแถวที่พบ (ไม่ต้องอ่านทั้งชีต) */
function findRowById_(sheet, id) {
  const lastRow = sheet ? sheet.getLastRow() : 0;
  if (lastRow <= 1) return null;
  const target = String(id);
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === target) {
      const rowIdx = i + 2;
      return { rowIdx: rowIdx, row: sheet.getRange(rowIdx, 1, 1, sheet.getLastColumn()).getValues()[0] };
    }
  }
  return null;
}

/** อ่านค่าดิบทั้งชีตครั้งเดียวต่อคำขอ (ใช้เฉพาะงานอ่านอย่างเดียว) */
function getSheetValues_(sheetName) {
  const key = 'RAW_' + sheetName;
  if (_REQ_MEMO_[key]) return _REQ_MEMO_[key];
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  _REQ_MEMO_[key] = (sheet && sheet.getLastRow() > 1) ? sheet.getDataRange().getValues() : [];
  return _REQ_MEMO_[key];
}

const CACHE_CHUNK_CHARS_ = 90000;

/**
 * เก็บข้อมูลใหญ่ลง CacheService ซึ่งจำกัด 100KB ต่อคีย์: บีบอัดแล้วแบ่งเป็นหลายก้อน
 * คีย์หลักเก็บแค่รหัสชุดกับจำนวนก้อน ดังนั้นลบคีย์หลักคีย์เดียวก็ถือว่าล้างทั้งชุด
 */
function putLargeCache_(key, value, ttlSec) {
  try {
    const zipped = Utilities.gzip(Utilities.newBlob(JSON.stringify(value), 'application/json'));
    const packed = Utilities.base64Encode(zipped.getBytes());
    const setId = Utilities.getUuid().slice(0, 8);
    const parts = {};
    let count = 0;
    for (let i = 0; i < packed.length; i += CACHE_CHUNK_CHARS_) {
      parts[key + '_' + setId + '_' + count] = packed.slice(i, i + CACHE_CHUNK_CHARS_);
      count++;
    }
    const cache = CacheService.getScriptCache();
    cache.putAll(parts, ttlSec);
    cache.put(key, JSON.stringify({ setId: setId, count: count }), ttlSec);
  } catch (e) {
    Logger.log('putLargeCache_ warn (' + key + '): ' + e.message);
  }
}

function getLargeCache_(key) {
  try {
    const cache = CacheService.getScriptCache();
    const meta = JSON.parse(cache.get(key) || 'null');
    if (!meta || !meta.setId || !meta.count) return null;
    const keys = [];
    for (let i = 0; i < meta.count; i++) keys.push(key + '_' + meta.setId + '_' + i);
    const parts = cache.getAll(keys);
    let packed = '';
    for (let i = 0; i < keys.length; i++) {
      if (!parts[keys[i]]) return null;
      packed += parts[keys[i]];
    }
    const blob = Utilities.newBlob(Utilities.base64Decode(packed), 'application/x-gzip');
    return JSON.parse(Utilities.ungzip(blob).getDataAsString('UTF-8'));
  } catch (e) {
    return null;
  }
}

// ============================================================================
// 1. WEB APP ENTRY POINT (รองรับทั้ง Web App ปกติ และ LINE LIFF Picker)
// ============================================================================
function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  if (String(params.health || '') === '1') {
    return ContentService.createTextOutput(JSON.stringify({
      ok: true,
      version: APP_VERSION,
      service: 'sbac-photo-stamp',
      serverTime: psFormatIso_(new Date())
    })).setMimeType(ContentService.MimeType.JSON);
  }
  let draftId = String(params.draftId || '').trim();
  let swapToken = String(params.swapToken || '').trim();
  let planToken = String(params.planToken || '').trim();
  let planEditToken = String(params.planEditToken || '').trim();
  let mode = String(params.mode || '').trim().toLowerCase();
  const weeklyToken = String(params.wt || '').trim();
  const mobileTaskToken = String(params.mt || '').trim();
  const mobileTaskId = String(params.tid || '').trim();

  if (mode === 'weekly') {
    return renderWeeklyInfographicPage_(weeklyToken);
  }
  if (mode === 'taskview') {
    return renderMobileTaskViewPage_(mobileTaskToken, mobileTaskId);
  }

  // กรณีเปิดผ่าน https://liff.line.me/<LIFF_ID>?draftId=... LINE อาจส่งพารามิเตอร์มาใน liff.state
  const liffState = String(params['liff.state'] || '').trim();
  if (liffState) {
    const qStr = liffState.replace(/^\?/, '');
    qStr.split('&').forEach(pair => {
      const idx = pair.indexOf('=');
      if (idx > -1) {
        const k = decodeURIComponent(pair.slice(0, idx));
        const v = decodeURIComponent(pair.slice(idx + 1));
        if (k === 'draftId' && !draftId) draftId = v;
        if (k === 'swapToken' && !swapToken) swapToken = v;
        if (k === 'planToken' && !planToken) planToken = v;
        if (k === 'planEditToken' && !planEditToken) planEditToken = v;
        if (k === 'mode' && !mode) mode = v.toLowerCase();
      }
    });
  }

  const isLiff = (mode === 'liff') || Boolean(draftId) || Boolean(swapToken) || Boolean(planToken) || Boolean(planEditToken) || Boolean(liffState);
  if (isLiff) {
    const settings = getSettingsMap_();
    let preloadedData = null;
    if (draftId || swapToken || planToken || planEditToken) {
      try {
        preloadedData = getLiffPickerData({
          draftId: draftId,
          swapToken: swapToken,
          planToken: planToken,
          planEditToken: planEditToken
        });
      } catch (e) {
        preloadedData = null;
      }
    }
    const tpl = HtmlService.createTemplateFromFile('LiffPicker');
    tpl.initJson = JSON.stringify({
      liffId: String(settings['LINE_LIFF_ID'] || '').trim(),
      orgName: String(settings['ORG_NAME'] || 'งานอาคารสถานที่'),
      draftId: draftId,
      swapToken: swapToken,
      planToken: planToken,
      planEditToken: planEditToken,
      initialData: preloadedData
    }).replace(/<\//g, '<\\/');
    return tpl.evaluate()
      .setTitle('เลือกทีมช่าง / แผนงาน — ' + (settings['ORG_NAME'] || 'งานอาคารสถานที่'))
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  const settings = getSettingsMap_();
  const appTitle = String(settings['ORG_NAME'] || 'ระบบบันทึกและติดตามงาน').trim() || 'ระบบบันทึกและติดตามงาน';
  const indexTpl = HtmlService.createTemplateFromFile('Index');
  indexTpl.projectUiHtml = renderOptionalProjectUiHtml_(settings);
  try {
    indexTpl.publicInitJson = JSON.stringify(getPublicInitInfo()).replace(/<\//g, '<\\/');
  } catch (e) {
    indexTpl.publicInitJson = 'null';
  }
  return indexTpl.evaluate()
    .setTitle(appTitle)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** โหลด ProjectUi.html แบบปลั๊กอิน (เฉพาะเมื่อเปิด ENABLE_PROJECTS และมีไฟล์ติดตั้งอยู่เท่านั้น) */
function renderOptionalProjectUiHtml_(settings) {
  try {
    const enabled = String((settings || {})['ENABLE_PROJECTS'] || 'FALSE').trim().toUpperCase() === 'TRUE';
    if (!enabled || typeof ProjectService_isInstalled_ !== 'function') return '';
    return HtmlService.createHtmlOutputFromFile('ProjectUi').getContent();
  } catch (e) {
    return '';
  }
}

/** จุดเชื่อมกลางไปยังปลั๊กอินโครงการ (ปลอดภัย 100% แม้ไม่ได้ติดตั้ง ProjectService.gs) */
function notifyProjectSubTaskHook_(taskId, newStatus, actorName) {
  try {
    if (typeof ProjectService_onSubTaskStatusHook_ === 'function') {
      return ProjectService_onSubTaskStatusHook_(taskId, newStatus, actorName);
    }
  } catch (e) {
    Logger.log('notifyProjectSubTaskHook_ warn: ' + e.message);
  }
  return { handled: false };
}

// ============================================================================
// 2. INITIAL DATABASE SETUP & SEED DATA (รันครั้งแรกครั้งเดียว)
// ============================================================================
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 2.1 สร้างชีตทั้งหมดพร้อมหัวตาราง
  ensureSheet_(ss, SHEETS.MAIN_TASKS, [
    'main_task_id', 'seq_no', 'title', 'department',
    'drive_folder_id', 'drive_folder_url', 'is_active', 'created_at'
  ], '#1e3a8a');

  ensureSheet_(ss, SHEETS.SUB_TASKS, [
    'task_id', 'main_task_id', 'sub_no', 'description', 'assignee',
    'priority', 'status', 'progress', 'due_date', 'remarks',
    'created_at', 'updated_at', 'scheduled_at', 'notify_lead_type',
    'notified_prejob', 'notified_delay', 'notified_completion',
    'rework_count', 'initial_photo_url', 'location', 'is_hidden',
    'job_code', 'plan_submitted_by', 'plan_cutoff_at', 'assigned_by'
  ], '#0f766e');

  ensureSheet_(ss, SHEETS.TASK_LOGS, [
    'log_id', 'task_id', 'main_task_id', 'step_type', 'status_after',
    'note', 'updated_by', 'image_file_ids', 'image_urls', 'timestamp'
  ], '#4338ca');

  ensureSheet_(ss, SHEETS.STAFF, [
    'staff_id', 'name', 'role', 'pin', 'department', 'email', 'is_active', 'line_user_id'
  ], '#334155');

  ensureSheet_(ss, SHEETS.SETTINGS, [
    'key', 'value', 'description'
  ], '#475569');

  ensureAttendanceExtraColumns_();

  ensureSheet_(ss, SHEETS.TEAMS, [
    'team_id', 'name', 'members', 'is_active', 'created_at'
  ], '#0f766e');

  ensureRoutineSheets_();

  // 2.2 สร้างโฟลเดอร์หลักบน Google Drive (หากยังไม่มี)
  const settingsMap = getSettingsMap_();
  let rootFolderId = settingsMap['ROOT_FOLDER_ID'];
  let rootFolder = null;

  if (rootFolderId) {
    try {
      rootFolder = DriveApp.getFolderById(rootFolderId);
    } catch (err) {
      rootFolder = null;
    }
  }
  if (!rootFolder) {
    const existing = DriveApp.getFoldersByName(ROOT_FOLDER_NAME);
    rootFolder = existing.hasNext() ? existing.next() : DriveApp.createFolder(ROOT_FOLDER_NAME);
    rootFolderId = rootFolder.getId();
  }

  // 2.3 บันทึกค่าตั้งต้นใน Settings (เฉพาะ key ที่ยังไม่มี)
  const defaultSettings = [
    ['ORG_NAME', 'งานอาคารสถานที่ SBAC', 'ชื่อระบบ / ชื่อหน่วยงานที่แสดงบนหน้า Login, หัวเว็บ, รายงาน, LINE และ Photo Stamp'],
    ['CODE_PREFIX', 'SB', 'รหัสย่อระบบ 2-4 ตัวอักษรภาษาอังกฤษสำหรับรหัสยืนยันภาพ (เช่น SB, BP)'],
    ['ROOT_FOLDER_ID', rootFolderId, 'Google Drive Folder ID หลักสำหรับเก็บรูปภาพ'],
    ['ROOT_FOLDER_URL', rootFolder.getUrl(), 'ลิงก์โฟลเดอร์หลักบน Google Drive'],
    ['EMAIL_ENABLED', 'FALSE', 'เปิดแจ้งเตือนทาง Email (TRUE/FALSE)'],
    ['EMAIL_RECIPIENTS', '', 'อีเมลผู้รับแจ้งเตือน (คั่นด้วยเครื่องหมายจุลภาค ,)'],
    ['LINE_ENABLED', 'TRUE', 'เปิดแจ้งเตือนทาง LINE OA (TRUE/OFF)'],
    ['LINE_CHANNEL_TOKEN', '', 'LINE Channel Access Token (Long-lived)'],
    ['LINE_GROUP_ID', '', 'LINE Group ID กลุ่มหัวหน้างาน/ทีมช่าง (พิมพ์ /myid ในกลุ่ม)'],
    ['WEB_APP_URL', '', 'URL ของ Web App หลัง Deploy (ใช้ตั้งค่า LINE Webhook)'],
    ['LINE_LIFF_ID', '', 'LINE LIFF ID สำหรับเปิดหน้าต่างเลือกทีมช่างหลายคนบน LINE (เช่น 200xxxxxxx-xxxxxxxx)'],
    ['LINE_LOGIN_CHANNEL_ID', '', 'LINE Login Channel ID สำหรับตรวจยืนยันตัวตน LIFF Photo Stamp'],
    ['PHOTO_STAMP_LIFF_ID', '', 'LINE LIFF ID ของหน้าถ่ายภาพประทับตรา (โฮสต์บน GitHub Pages)'],
    ['RICH_MENU_MODE', 'ROLE_BASED', 'โหมด Rich Menu (ROLE_BASED = แยกหัวหน้า/ช่าง, SINGLE = ชุดเดียว 6 ปุ่ม)'],
    ['RICH_MENU_SUP_ID', '', 'LINE Rich Menu ID สำหรับหัวหน้างาน/Admin (สร้างอัตโนมัติจาก Web App)'],
    ['RICH_MENU_STAFF_ID', '', 'LINE Rich Menu ID สำหรับช่าง (สร้างอัตโนมัติจาก Web App)'],
    ['RICH_MENU_HK_ID', '', 'LINE Rich Menu ID สำหรับแม่บ้าน 3 ปุ่ม (สร้างอัตโนมัติจาก Web App)'],
    ['RICH_MENU_DRIVER_ID', '', 'LINE Rich Menu ID สำหรับคนขับรถ 6 ปุ่ม (สร้างอัตโนมัติจาก Web App)'],
    ['RICH_MENU_EMP_ID', '', 'LINE Rich Menu ID สำหรับพนักงานประจำ 3 ปุ่ม (สร้างอัตโนมัติจาก Web App)'],
    ['PLAN_AUTO_APPROVE_TIME', '21:00', 'เวลาตัดรอบส่งแผนงานล่วงหน้าอัตโนมัติ (HH:mm เช่น 21:00)'],
    ['ROUTINE_SUMMARY_TIME', '', 'เวลาส่งสรุปงานประจำวันเข้า LINE หัวหน้างาน (HH:mm เช่น 17:30, เว้นว่าง = ดูผ่าน Web App เพื่อประหยัดโควตา)'],
    ['WEEKLY_REPORT_ENABLED', 'TRUE', 'เปิดส่งรายงานสรุปประจำสัปดาห์เข้า LINE อัตโนมัติ (TRUE/FALSE)'],
    ['WEEKLY_REPORT_DAY', 'SAT', 'วันในสัปดาห์ที่ส่งรายงานอัตโนมัติ (SUN,MON,TUE,WED,THU,FRI,SAT — ค่าเริ่มต้น SAT)'],
    ['WEEKLY_REPORT_TIME', '18:00', 'เวลาส่งรายงานสรุปประจำสัปดาห์ (HH:mm เช่น 18:00)'],
    ['WEEKLY_REPORT_RECIPIENTS', 'ADMIN', 'กลุ่มผู้รับรายงานประจำสัปดาห์ใน LINE (ADMIN = เฉพาะ Admin, ADMIN_AND_SUP = Admin+หัวหน้า, GROUP_ONLY = กลุ่ม LINE)'],
    ['WORK_START_TIME', '08:00', 'เวลาเข้างานมาตรฐานสำรองสำหรับคำนวณชั่วโมงทำงานจริง (HH:mm เช่น 08:00)'],
    ['WORK_END_TIME', '17:00', 'เวลาเลิกงานมาตรฐานสำรองสำหรับคำนวณชั่วโมงทำงานจริง (HH:mm เช่น 17:00)'],
    ['LUNCH_START_TIME', '12:00', 'เวลาเริ่มพักเที่ยงสำหรับหักชั่วโมงพัก (HH:mm เช่น 12:00)'],
    ['LUNCH_END_TIME', '13:00', 'เวลาสิ้นสุดพักเที่ยงสำหรับหักชั่วโมงพัก (HH:mm เช่น 13:00)'],
    ['WORKPLACE_LAT', '', 'ละติจูดสถานที่ทำงาน (สำหรับตรวจจับ Red-Flag กรณีกด OT นอกพื้นที่)'],
    ['WORKPLACE_LNG', '', 'ลองจิจูดสถานที่ทำงาน (สำหรับตรวจจับ Red-Flag กรณีกด OT นอกพื้นที่)'],
    ['WORKPLACE_RADIUS_M', '500', 'รัศมีพื้นที่ทำงาน (เมตร — ค่าเริ่มต้น 500 ม. เกินกว่านี้จะติดป้ายเตือนในรายงาน OT)'],
    ['PRESET_LOCATIONS', '', 'รายชื่อสถานที่ของหน่วยงาน (ขึ้นบรรทัดใหม่หรือคั่นด้วย , — เว้นว่างจะใช้ค่าเริ่มต้นในโค้ด)'],
    ['GEMINI_OCR_ENABLED', 'FALSE', 'เปิดใช้ Gemini OCR อ่านแท็ก/เวลาจากภาพ Timestamp (TRUE/FALSE)'],
    ['GEMINI_API_KEY', '', 'Gemini API Key จาก Google AI Studio'],
    ['GEMINI_MODEL', 'gemini-3.5-flash-lite', 'ชื่อโมเดล Gemini สำหรับ OCR (ค่าเริ่มต้น gemini-3.5-flash-lite)']
  ];
  seedSettingsIfMissing_(defaultSettings);

  // 2.4 เพิ่มผู้ใช้งานตั้งต้น (หากชีต Staff ยังว่าง — ควรเปลี่ยนรหัส PIN ทันทีหลังเข้าสู่ระบบครั้งแรก)
  const staffSheet = ss.getSheetByName(SHEETS.STAFF);
  if (staffSheet.getLastRow() <= 1) {
    const defaultStaff = [
      ['STF-001', 'Admin ระบบ', 'ADMIN', '0000', 'งานอาคารสถานที่', '', true, ''],
      ['STF-002', 'หัวหน้างาน', 'SUPERVISOR', '0001', 'งานอาคารสถานที่', '', true, ''],
      ['STF-003', 'ช่างคนที่ 1', 'STAFF', '0002', 'งานอาคารสถานที่', '', true, ''],
      ['STF-004', 'ช่างคนที่ 2', 'STAFF', '0003', 'งานอาคารสถานที่', '', true, '']
    ];
    // ตั้งฟอร์แมตคอลัมน์ PIN และ LINE User ID เป็นข้อความก่อนเขียนค่า (ป้องกัน Google Sheets ตัดเลข 0 นำหน้า เช่น 0000 -> 0)
    staffSheet.getRange('D:D').setNumberFormat('@');
    staffSheet.getRange('H:H').setNumberFormat('@');
    staffSheet.getRange(2, 1, defaultStaff.length, defaultStaff[0].length).setValues(defaultStaff);
  }

  // 2.5 นำเข้าข้อมูลงานหลักข้อ 1-20 + รายการย่อยจากภาพที่แนบ (หากยังไม่มีข้อมูล)
  const mainSheet = ss.getSheetByName(SHEETS.MAIN_TASKS);
  if (mainSheet.getLastRow() <= 1) {
    seedInitialTasks_();
  }

  Logger.log('✅ setupDatabase() เสร็จสมบูรณ์! Root Folder: ' + rootFolder.getUrl());
  return {
    success: true,
    message: 'สร้างฐานข้อมูลและนำเข้าข้อมูลตั้งต้นเรียบร้อยแล้ว',
    rootFolderUrl: rootFolder.getUrl()
  };
}

/**
 * นำเข้าข้อมูลตั้งต้นจากแบบฟอร์ม "งานอาคารสถานที่" (ภาพที่แนบทั้ง 2 หน้า)
 */
function seedInitialTasks_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mainSheet = ss.getSheetByName(SHEETS.MAIN_TASKS);
  const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const now = formatDateTime_(new Date());

  const initialData = [
    {
      seq: 1,
      title: 'ติดตั้งไฟแสงสว่างโซลาร์เซลล์',
      items: [
        { desc: 'ติดแผงไฟจานบินที่หลังเสาธง ใช้เสาเหล็กตั้งหน้าแปลน', remarks: '' },
        { desc: 'ย้ายไฟโซลาร์ หน้าอาคารปิยะ ไปส่องตรงทางเข้าประตูวัด', remarks: '' },
        { desc: 'เอาไฟโซลาร์เซลล์ที่เหลือไปติดบริเวณที่จอดรถด้านรั้ววัดเพื่อเพิ่มแสงสว่างกลางคืน', remarks: '' }
      ]
    },
    {
      seq: 2,
      title: 'งานท่อระบายน้ำฝน',
      items: [
        { desc: 'เช็ค แก้ไข ทำความสะอาด ท่อระบายน้ำฝน อาคาร 1 ทุกชั้น', remarks: '' },
        { desc: 'ซ่อมแซม เชื่อมต่อท่อระบายน้ำฝนอาคาร 2 ให้ลงไปที่บ่อน้ำวัด', remarks: '' },
        { desc: 'เช็ค แก้ไข ท่อระบายน้ำฝนอาคาร 2 ทุกชั้น', remarks: '' }
      ]
    },
    {
      seq: 3,
      title: 'งานดาดฟ้า-เทปูน',
      items: [
        { desc: 'เก็บงานดาดฟ้า อาคาร 3', remarks: '' },
        { desc: 'ฉีดล้างทำความสะอาด ซ่อมแซมและทาสีกันซึม รวมทั้งปรับระดับพื้นที่จำเป็น ดาดฟ้าอาคารปิยะ', remarks: '' },
        {
          desc: 'ซ่อมแก้ไขดาดฟ้า อาคาร 2 โซนต้นยางนาตลอดแนว (เหลืออีก 2 จุด ตรงทางเชื่อมอาคารปิยะ กับ อาคาร 2 และที่ล้างจานมุมตึกอาคารปิยะ)',
          remarks: 'ตรวจท่อที่น้ำซึมรั่ว รั่วทั้ง 2 จุด / โรงอาหาร รั่วตรงท่อระบายน้ำ'
        },
        { desc: 'ฉีดล้างดาดฟ้า อาคารปิยะ', remarks: '' },
        { desc: 'เทปูนอาคารปิยะ', remarks: '' },
        { desc: 'ทา PU กันซึมอาคารปิยะ', remarks: '' }
      ]
    },
    {
      seq: 4,
      title: 'ซีลหน้าต่าง',
      items: [
        { desc: 'อาคารปิยะ บางบานที่ยังไม่ได้ทำ', remarks: '' }
      ]
    },
    {
      seq: 5,
      title: 'ระบบคูระบายน้ำ',
      items: [
        { desc: 'ใส่บอลวาล์ว ขนาด 2 นิ้ว มุมห้องสหกรณ์ และก่ออิฐฉาบปิดช่องว่างให้เรียบร้อย', remarks: '' },
        { desc: 'ตรวจสอบการวางตะแกรงกรองเศษใบไม้ตามจุดต่าง ๆ', remarks: '' },
        { desc: 'ทำความสะอาดบ่อพัก แต่ละจุด', remarks: '' },
        { desc: 'แก้ไขทางออก ทางระบายน้ำหน้าโรงเรียน', remarks: '' },
        { desc: 'ทดสอบ เตรียมเครื่องสูบน้ำไดรโว่ ให้เรียบร้อย พร้อมใช้งาน', remarks: '' }
      ]
    },
    {
      seq: 6,
      title: 'ระบบบ่อบำบัดน้ำเสียอาคารปิยะ',
      items: [
        { desc: 'ให้ปิดการใช้งาน 3 วันก่อนแล้ว รื้อแก้ไข ต่อท่อใหม่ แก้ปัญหาท่ออุดตัน', remarks: '' }
      ]
    },
    {
      seq: 7,
      title: 'งานเครื่องสูบน้ำ',
      items: [
        { desc: 'ให้ยกระดับเครื่องสูบน้ำทุกตัวให้สูงขึ้น เพื่อหนีน้ำ (ยุติธรรม-ปภ)', remarks: '' }
      ]
    },
    {
      seq: 8,
      title: 'งานปิดทางเข้าน้ำทางประตู',
      items: [
        { desc: 'งานปิดทางเข้าน้ำทางประตูห้องเรียน ห้องทำงาน อาคาร 2 ให้ตรวจและเตรียมวัสดุที่พร้อมติดตั้งได้เลย รวมถึงยิงซิลิโคนกันน้ำเข้า', remarks: '' }
      ]
    },
    {
      seq: 9,
      title: 'งานป้องกันฝนสาดเข้าอาคารเรียน',
      items: [
        { desc: 'ให้เตรียมป้ายไวนิล และติดตั้งตามจุดที่ฝนมักจะสาด', remarks: '' }
      ]
    },
    {
      seq: 10,
      title: 'งานย้ายของ',
      items: [
        { desc: 'สำหรับพื้นที่เสี่ยงต่อการขังของน้ำ เช่น วัสดุ อุปกรณ์ เฟอร์นิเจอร์ที่เป็นไม้ เป็นเหล็ก หรือเป็นผ้า กระดาษ', remarks: '' }
      ]
    },
    {
      seq: 11,
      title: 'งานจัดเก็บ และขาย',
      items: [
        { desc: 'งานจัดเก็บ และขาย จำหน่ายของที่ไม่จำเป็น เช่น กระดาษ กระดาษลัง ขวดน้ำ เพื่อให้พื้นที่สามารถทำความสะอาดได้ง่าย', remarks: '' }
      ]
    },
    {
      seq: 12,
      title: 'งานทำป้ายชี้บ่งต่าง ๆ',
      items: [
        { desc: 'เช่น สายไฟฟ้า สายแลน ท่อประปา เป็นต้น', remarks: '' }
      ]
    },
    {
      seq: 13,
      title: 'ปลวก',
      items: [
        { desc: 'ติดตาม ดูแลเรื่องปลวก โรงรถ ใต้อาคารปิยะ', remarks: '' }
      ]
    },
    {
      seq: 14,
      title: 'ซ่อมแซม บำรุงรักษา',
      items: [
        { desc: 'ประตูรั้วหน้าโรงเรียน', remarks: '' },
        { desc: 'ประตูป้อมยาม', remarks: '' },
        { desc: 'ประตูโรงจอดรถมอเตอร์ไซค์', remarks: '' },
        { desc: 'ประตูวัด', remarks: '' },
        { desc: 'ประตูบ้านป้าช้อย', remarks: '' },
        { desc: 'ป้ายหน้าโรงเรียน', remarks: '' },
        { desc: 'เสาอาคารที่ร้าว หรือไม่ได้ฉาบ', remarks: '' },
        { desc: 'คิ้วบันไดที่แตกหักและอันตรายต่อการขึ้นลง', remarks: '' },
        { desc: 'บันไดทางขึ้นลง ยุติธรรม', remarks: '' }
      ]
    },
    {
      seq: 15,
      title: 'งานตัดแต่งต้นไม้',
      items: [
        { desc: 'ตัดต้นโพธิ์ หน้าอาคารปิยะ ให้ระดับต่ำกว่าป้ายชื่ออาคารเพื่อให้มองเห็นได้', remarks: '' },
        { desc: 'ตัดต้นไทร ที่ติดอยู่กับต้นยางนา', remarks: '' },
        { desc: 'ตัดต้นไม้ที่ขึ้นรอบ ๆ บริเวณบ่อน้ำวัด', remarks: '' },
        { desc: 'ตัดต้นไม้ที่ขึ้นบริเวณริมรั้ววัด', remarks: '' },
        { desc: 'ตัดต้นไม้บริเวณแนวรั้วโรงจอดรถจนถึงหลังปั๊มน้ำมัน ปตท', remarks: '' },
        { desc: 'ตัดแต่งต้นไม้ บริเวณสนามบาสฝั่งริมรั้ววัด', remarks: '' },
        { desc: 'ติดตั้งระบบกรองใบไม้บนดาดฟ้าอาคาร 2 และบนดาดฟ้าอาคารปิยะ', remarks: '' }
      ]
    },
    {
      seq: 16,
      title: 'กล้องวงจรปิด',
      items: [
        { desc: 'ติดที่ตกค้างพื้นที่ พมจ โซนหน้าบันไดทางขึ้น 3 ตัว', remarks: '' },
        { desc: 'เดินสายแลน 2 เส้นไปที่ชั้น สาม และอาคารจอดรถ', remarks: '' },
        { desc: 'ติดกล้องบริเวณหน้าอาคาร สาม จำนวน 8 ตัว', remarks: '' },
        { desc: 'ย้ายกล้องซิม ไปติดหน้าโรงเรียน', remarks: '' },
        { desc: 'ปรับย้ายกล้อง IMOU ที่ซ้ำซ้อนกับกล้องที่ติดใหม่ไปที่จุดอื่น', remarks: '' }
      ]
    },
    {
      seq: 17,
      title: 'กันสาดหน้าห้อง พมจ',
      items: [
        { desc: 'กันสาดหน้าห้อง พมจ', remarks: '' }
      ]
    },
    {
      seq: 18,
      title: 'ตักใบไม้ในคูระบายน้ำ',
      items: [
        { desc: 'ตักใบไม้ในคูน้ำทุกวัน ที่ฝนตกและทุกอาทิตย์ของสัปดาห์', remarks: '' },
        { desc: 'ท่อระบายน้ำ ทำตะแกรงกั้นขยะ 4 ชั้น หน้า รร', remarks: '' }
      ]
    },
    {
      seq: 19,
      title: 'สนาม',
      items: [
        { desc: 'ตีเส้นช่องจอดรถสนามบาส', remarks: '' }
      ]
    },
    {
      seq: 20,
      title: 'แผ่นวีวาร์บอร์ด',
      items: [
        { desc: 'นำแผ่นวีวาร์บอร์ดลง มาทำเป็นบันได ยุติธรรม', remarks: '' }
      ]
    },
    {
      seq: 21,
      title: 'งานเพิ่มเติม (ซ่อมจุดรั่ว)',
      items: [
        { desc: 'อุดรั่วห้องน้ำหญิง พมจ หน้าอาคาร 1', remarks: 'เพิ่มจากบันทึกลายมือท้ายตาราง' }
      ]
    }
  ];

  const mainRows = [];
  const subRows = [];

  initialData.forEach(mt => {
    const mtId = 'MT-' + padZero_(mt.seq, 3);
    mainRows.push([
      mtId, mt.seq, mt.title, 'งานอาคารสถานที่',
      '', '', true, now
    ]);

    mt.items.forEach((item, idx) => {
      const subNo = idx + 1;
      const taskId = 'T-' + padZero_(mt.seq, 3) + '-' + padZero_(subNo, 2);
      subRows.push([
        taskId, mtId, subNo, item.desc, '',
        'ปกติ', 'รอดำเนินการ', 0, '', item.remarks || '',
        now, now
      ]);
    });
  });

  if (mainRows.length > 0) {
    mainSheet.getRange(2, 1, mainRows.length, mainRows[0].length).setValues(mainRows);
  }
  if (subRows.length > 0) {
    subSheet.getRange(2, 1, subRows.length, subRows[0].length).setValues(subRows);
  }
}

/**
 * (ตัวเลือกเสริม) สร้างโฟลเดอร์ Google Drive ล่วงหน้าสำหรับทุกงานหลักทันที
 * หมายเหตุ: หากไม่รันฟังก์ชันนี้ ระบบจะสร้างโฟลเดอร์ให้อัตโนมัติเมื่อสร้างงานหลักใหม่หรือเมื่อมีการแนบภาพครั้งแรก
 */
function precreateAllMainTaskFolders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.MAIN_TASKS);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][6] === true || String(data[i][6]).toUpperCase() === 'TRUE') {
      ensureMainTaskFolder_(data[i][0]);
    }
  }
  Logger.log('✅ สร้างโฟลเดอร์ Google Drive ครบทุกงานหลักแล้ว');
}

// ============================================================================
// 3. AUTHENTICATION (HASHED PASSWORD/PIN, LOCKOUT, LINE OTP 2FA & ROLE SESSION)
// ============================================================================
function safeStringEq_(a, b) {
  const s1 = String(a || '');
  const s2 = String(b || '');
  const len = Math.max(s1.length, s2.length);
  let diff = s1.length ^ s2.length;
  for (let i = 0; i < len; i++) {
    diff |= (s1.charCodeAt(i) || 0) ^ (s2.charCodeAt(i) || 0);
  }
  return diff === 0;
}

function isHashedCredential_(storedVal) {
  return /^sha256\$[a-f0-9]{8,32}\$[a-f0-9]{64}$/i.test(String(storedVal || '').trim());
}

function computeSha256Hex_(inputStr) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(inputStr || ''), Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + ((b < 0 ? b + 256 : b)).toString(16)).slice(-2)).join('');
}

function hashCredential_(rawSecret, optSalt) {
  const secret = String(rawSecret || '').trim();
  const salt = optSalt
    ? String(optSalt).trim().toLowerCase()
    : String(Utilities.getUuid()).replace(/-/g, '').slice(0, 16).toLowerCase();
  const digest = computeSha256Hex_(salt + ':' + secret);
  return 'sha256$' + salt + '$' + digest;
}

function verifyCredential_(storedVal, inputSecret) {
  const stored = String(storedVal || '').trim();
  const input = String(inputSecret || '').trim();
  if (!stored || !input) return false;
  if (isHashedCredential_(stored)) {
    const parts = stored.split('$');
    const recomputed = hashCredential_(input, parts[1]);
    return safeStringEq_(stored.toLowerCase(), recomputed.toLowerCase());
  }
  return safeStringEq_(stored, input);
}

function upgradeStaffCredentialToHash_(staffId, rawSecret) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.STAFF);
    if (!sheet) return false;
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(staffId)) {
        const cur = String(data[i][3] || '').trim();
        if (!isHashedCredential_(cur)) {
          sheet.getRange(i + 1, 4).setNumberFormat('@').setValue(hashCredential_(rawSecret));
          invalidateStaffWorkloadCache_();
          return true;
        }
        return false;
      }
    }
  } catch (e) {
    Logger.log('upgradeStaffCredentialToHash_ warn: ' + e.message);
  }
  return false;
}

function getLoginFailState_(staffId) {
  try {
    const raw = CacheService.getScriptCache().get('LOGIN_FAIL_' + String(staffId));
    if (!raw) return { count: 0, lockedUntilMs: 0 };
    const obj = JSON.parse(raw);
    return { count: Number(obj.count || 0), lockedUntilMs: Number(obj.lockedUntilMs || 0) };
  } catch (e) {
    return { count: 0, lockedUntilMs: 0 };
  }
}

function setLoginFailState_(staffId, state) {
  try {
    CacheService.getScriptCache().put('LOGIN_FAIL_' + String(staffId), JSON.stringify(state), LOGIN_LOCK_SECONDS);
  } catch (e) {}
}

function clearLoginFailState_(staffId) {
  try {
    CacheService.getScriptCache().remove('LOGIN_FAIL_' + String(staffId));
  } catch (e) {}
}

function notifySecurityLockoutLine_(targetUser, settings) {
  try {
    const s = settings || getSettingsMap_();
    const chToken = String(s['LINE_CHANNEL_TOKEN'] || '').trim();
    if (!chToken) return;
    const orgName = s['ORG_NAME'] || 'งานอาคารสถานที่';
    const timeStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm:ss');
    const recipients = {};
    if (targetUser && targetUser.line_user_id) recipients[String(targetUser.line_user_id).trim()] = true;
    getSheetObjects_(SHEETS.STAFF).forEach(st => {
      if (isTrue_(st.is_active) && String(st.role || '').toUpperCase() === 'ADMIN' && st.line_user_id) {
        recipients[String(st.line_user_id).trim()] = true;
      }
    });
    const uids = Object.keys(recipients).filter(Boolean);
    if (!uids.length) return;
    const msgText = '🚨 แจ้งเตือนความปลอดภัย (' + orgName + ')\n' +
      'มีการกรอกรหัสผ่าน/PIN ผิดครบ ' + LOGIN_MAX_ATTEMPTS + ' ครั้งติดกัน\n' +
      '👤 บัญชีเป้าหมาย: ' + (targetUser ? targetUser.name : '-') + '\n' +
      '🕒 เวลา: ' + timeStr + ' น.\n' +
      '🔒 ระบบล็อกบัญชีนี้ชั่วคราว 15 นาทีโดยอัตโนมัติครับ';
    uids.forEach(uid => {
      try { sendLinePush_(chToken, uid, [{ type: 'text', text: msgText }]); } catch (e) {}
    });
  } catch (e) {
    Logger.log('notifySecurityLockoutLine_ warn: ' + e.message);
  }
}

function notifyAdminLoginLine_(sessionUser, token, settings) {
  try {
    const s = settings || getSettingsMap_();
    const notifyFlag = String(s['SECURITY_NOTIFY_ADMIN_LOGIN'] || 'TRUE').toUpperCase();
    if (notifyFlag === 'FALSE' || notifyFlag === 'OFF' || notifyFlag === '0') return;
    const role = String(sessionUser.role || '').toUpperCase();
    if (role !== 'ADMIN' && role !== 'SUPERVISOR') return;
    const chToken = String(s['LINE_CHANNEL_TOKEN'] || '').trim();
    const uid = String(sessionUser.line_user_id || '').trim();
    if (!chToken || !uid) return;
    const orgName = s['ORG_NAME'] || 'งานอาคารสถานที่';
    const timeStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm:ss');
    const roleLabel = role === 'ADMIN' ? '🛡️ Admin' : '👑 หัวหน้างาน';
    const flexMsg = {
      type: 'flex',
      altText: '🔐 แจ้งเตือนการเข้าสู่ระบบเว็บแอป: ' + sessionUser.name,
      contents: {
        type: 'bubble',
        size: 'kilo',
        header: {
          type: 'box',
          layout: 'vertical',
          backgroundColor: '#1e3a8a',
          paddingAll: '14px',
          contents: [
            { type: 'text', text: '🔐 แจ้งเตือนเข้าสู่ระบบเว็บแอป', color: '#ffffff', weight: 'bold', size: 'md' },
            { type: 'text', text: orgName, color: '#bfdbfe', size: 'xs', margin: 'xs' }
          ]
        },
        body: {
          type: 'box',
          layout: 'vertical',
          spacing: 'sm',
          paddingAll: '14px',
          contents: [
            { type: 'text', text: '👤 ผู้ใช้งาน: ' + sessionUser.name + ' (' + roleLabel + ')', size: 'sm', weight: 'bold', wrap: true },
            { type: 'text', text: '🕒 เวลาเข้าใช้งาน: ' + timeStr + ' น.', size: 'xs', color: '#475569' },
            { type: 'text', text: 'หากเป็นคุณเองสามารถเพิกเฉยได้ แต่หากไม่ใช่คุณให้กดปุ่มด้านล่างเพื่อเตะออกจากระบบทันที', size: 'xs', color: '#64748b', wrap: true, margin: 'sm' }
          ]
        },
        footer: {
          type: 'box',
          layout: 'vertical',
          paddingAll: '12px',
          contents: [
            {
              type: 'button',
              style: 'primary',
              color: '#dc2626',
              height: 'sm',
              action: {
                type: 'postback',
                label: '🚫 ไม่ใช่ฉัน — เตะออกทันที',
                displayText: '🚫 สั่งเตะเซสชันเว็บแอปออกจากระบบ',
                data: 'REVOKE_SESS|' + token
              }
            }
          ]
        }
      }
    };
    sendLinePush_(chToken, uid, [flexMsg]);
  } catch (e) {
    Logger.log('notifyAdminLoginLine_ warn: ' + e.message);
  }
}

function sendLoginOtpLine_(user, otpCode, settings) {
  const s = settings || getSettingsMap_();
  const chToken = String(s['LINE_CHANNEL_TOKEN'] || '').trim();
  const uid = String(user.line_user_id || '').trim();
  if (!chToken || !uid) return false;
  const orgName = s['ORG_NAME'] || 'งานอาคารสถานที่';
  const flexMsg = {
    type: 'flex',
    altText: '🔐 รหัส OTP เข้าเว็บแอป: ' + otpCode + ' (อายุ 3 นาที)',
    contents: {
      type: 'bubble',
      size: 'kilo',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#0f766e',
        paddingAll: '14px',
        contents: [
          { type: 'text', text: '🔐 รหัสยืนยันตัวตน (LINE OTP)', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: orgName, color: '#ccfbf1', size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'sm',
        paddingAll: '16px',
        alignItems: 'center',
        contents: [
          { type: 'text', text: 'สวัสดีคุณ ' + user.name, size: 'sm', color: '#334155' },
          { type: 'text', text: String(otpCode), size: '3xl', weight: 'bold', color: '#0f172a', margin: 'md' },
          { type: 'text', text: '⏱️ ใช้ได้ภายใน 3 นาที • ห้ามบอกรหัสนี้กับผู้อื่น', size: 'xs', color: '#b91c1c', wrap: true, align: 'center', margin: 'sm' }
        ]
      }
    }
  };
  sendLinePush_(chToken, uid, [flexMsg]);
  return true;
}

function getPublicInitInfo() {
  const settings = getSettingsMap_();
  const adminOnly = String(settings['WEB_LOGIN_ADMIN_ONLY'] || 'FALSE').toUpperCase() === 'TRUE';
  const otpEnabled = String(settings['SECURITY_ENABLE_LINE_OTP'] || 'FALSE').toUpperCase() === 'TRUE';
  const staff = getCachedStaffList_()
    .filter(s => {
      if (!isTrue_(s.is_active)) return false;
      if (adminOnly) {
        const r = String(s.role || '').toUpperCase();
        return r === 'ADMIN' || r === 'SUPERVISOR';
      }
      return true;
    })
    .map(s => ({
      staff_id: s.staff_id,
      name: s.name,
      role: s.role,
      department: s.department
    }));

  return {
    orgName: settings['ORG_NAME'] || 'งานอาคารสถานที่',
    webLoginAdminOnly: adminOnly,
    otpEnabled: otpEnabled,
    projectsEnabled: (String(settings['ENABLE_PROJECTS'] || 'FALSE').toUpperCase() === 'TRUE') && (typeof ProjectService_isInstalled_ === 'function'),
    fleetEnabled: (String(settings['ENABLE_FLEET'] || 'FALSE').toUpperCase() === 'TRUE') && (typeof FleetService_isInstalled_ === 'function'),
    bridgeEnabled: (String(settings['TECHSTOCK_BRIDGE_ENABLED'] || 'FALSE').toUpperCase() === 'TRUE') && Boolean(String(settings['TECHSTOCK_BRIDGE_URL'] || '').trim()) && (typeof BridgeService_isInstalled_ === 'function'),
    staffList: staff
  };
}

function issueWebSession_(user, settings) {
  const token = Utilities.getUuid();
  const sessionUser = {
    staff_id: user.staff_id,
    name: user.name,
    role: String(user.role).toUpperCase(),
    department: user.department || '',
    email: user.email || '',
    line_user_id: String(user.line_user_id || '').trim(),
    issued_at_ms: Date.now()
  };
  CacheService.getScriptCache().put('SESSION_' + token, JSON.stringify(sessionUser), SESSION_TTL_SECONDS);
  notifyAdminLoginLine_(sessionUser, token, settings);
  return {
    token: token,
    user: {
      staff_id: sessionUser.staff_id,
      name: sessionUser.name,
      role: sessionUser.role,
      department: sessionUser.department,
      email: sessionUser.email
    }
  };
}

function loginWithPin(staffId, pin) {
  const settings = getSettingsMap_();
  const staffList = getSheetObjects_(SHEETS.STAFF);
  const user = staffList.find(s =>
    String(s.staff_id) === String(staffId) && isTrue_(s.is_active)
  );

  if (!user) {
    return { success: false, message: 'ไม่พบรายชื่อผู้ใช้งานนี้ในระบบ' };
  }

  const role = String(user.role || 'STAFF').toUpperCase();
  const adminOnly = String(settings['WEB_LOGIN_ADMIN_ONLY'] || 'FALSE').toUpperCase() === 'TRUE';
  if (adminOnly && role !== 'ADMIN' && role !== 'SUPERVISOR') {
    return { success: false, message: 'หน้าเว็บแอปสงวนสิทธิ์เฉพาะ Admin และหัวหน้างาน — ช่าง/แม่บ้านกรุณาใช้งานผ่าน LINE OA ครับ' };
  }

  // 1) ตรวจสถานะล็อกชั่วคราว (Brute-Force Lockout)
  const failState = getLoginFailState_(user.staff_id);
  const nowMs = Date.now();
  if (failState.lockedUntilMs && failState.lockedUntilMs > nowMs) {
    const waitMin = Math.max(1, Math.ceil((failState.lockedUntilMs - nowMs) / 60000));
    return {
      success: false,
      locked: true,
      message: 'บัญชีนี้ถูกล็อกชั่วคราวเนื่องจากกรอกรหัสผิดหลายครั้ง กรุณารออีกประมาณ ' + waitMin + ' นาที หรือแจ้ง Admin ปลดล็อก'
    };
  }

  // 2) ตรวจรหัสผ่าน / PIN (รองรับทั้ง SHA-256 Hash และ PIN เดิม)
  if (!verifyCredential_(user.pin, pin)) {
    const nextCount = (failState.lockedUntilMs && failState.lockedUntilMs <= nowMs) ? 1 : (failState.count + 1);
    if (nextCount >= LOGIN_MAX_ATTEMPTS) {
      setLoginFailState_(user.staff_id, { count: nextCount, lockedUntilMs: nowMs + LOGIN_LOCK_SECONDS * 1000 });
      notifySecurityLockoutLine_(user, settings);
      return {
        success: false,
        locked: true,
        message: 'กรอกรหัสผิดครบ ' + LOGIN_MAX_ATTEMPTS + ' ครั้ง ระบบล็อกบัญชีนี้ 15 นาทีและแจ้งเตือน Admin ทาง LINE แล้ว'
      };
    }
    setLoginFailState_(user.staff_id, { count: nextCount, lockedUntilMs: 0 });
    return {
      success: false,
      message: 'รหัสผ่าน / PIN ไม่ถูกต้อง (เหลือสิทธิ์ลองอีก ' + (LOGIN_MAX_ATTEMPTS - nextCount) + ' ครั้ง)'
    };
  }

  // 3) รหัสถูกต้อง: ล้างตัวนับความผิดพลาด + อัปเกรด PIN เดิมเป็น SHA-256 Hash อัตโนมัติ
  clearLoginFailState_(user.staff_id);
  if (!isHashedCredential_(user.pin)) {
    upgradeStaffCredentialToHash_(user.staff_id, pin);
  }

  // 4) ตรวจ LINE OTP 2FA (หากเปิดใช้งานในหน้าตั้งค่า และผู้ใช้ผูก LINE User ID ไว้)
  const otpEnabled = String(settings['SECURITY_ENABLE_LINE_OTP'] || 'FALSE').toUpperCase() === 'TRUE';
  const chToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  const lineUid = String(user.line_user_id || '').trim();

  if (otpEnabled && chToken && lineUid) {
    const otpNum = Math.floor(100000 + Math.random() * 900000);
    const otpCode = String(otpNum);
    const challengeId = Utilities.getUuid();
    const challengePayload = {
      staff_id: user.staff_id,
      name: user.name,
      role: role,
      department: user.department || '',
      email: user.email || '',
      line_user_id: lineUid,
      otpHash: hashCredential_(otpCode),
      attempts: 0,
      expiresAtMs: nowMs + LOGIN_OTP_TTL_SECONDS * 1000
    };
    CacheService.getScriptCache().put('OTP_CHALLENGE_' + challengeId, JSON.stringify(challengePayload), LOGIN_OTP_TTL_SECONDS);
    try {
      sendLoginOtpLine_(user, otpCode, settings);
      return {
        success: true,
        requireOtp: true,
        challengeId: challengeId,
        userName: user.name,
        expiresInSec: LOGIN_OTP_TTL_SECONDS,
        message: 'ส่งรหัส OTP 6 หลักไปที่ LINE ของคุณ ' + user.name + ' แล้ว (ใช้ได้ภายใน 3 นาที)'
      };
    } catch (err) {
      Logger.log('sendLoginOtpLine_ err: ' + err.message);
      // ถ้าส่ง LINE OTP ไม่สำเร็จ (เช่น โควตาหมด) แจ้งชัดเจน ไม่ค้างเงียบ
      return {
        success: false,
        message: 'ส่งรหัส LINE OTP ไม่สำเร็จ (' + err.message + ') กรุณาตรวจสอบการเชื่อมต่อ LINE OA หรือติดต่อ Admin'
      };
    }
  }

  const sess = issueWebSession_(user, settings);
  return {
    success: true,
    token: sess.token,
    user: sess.user,
    otpNotice: (otpEnabled && !lineUid) ? 'บัญชีนี้ยังไม่ได้ผูก LINE User ID จึงข้ามขั้นตอน LINE OTP — แนะนำให้ผูก LINE User ID ในหน้าจัดการทีมงาน' : ''
  };
}

function verifyLoginOtp(challengeId, otpCode) {
  const cid = String(challengeId || '').trim();
  const code = String(otpCode || '').replace(/\s+/g, '').trim();
  if (!cid || !code) {
    return { success: false, message: 'กรุณากรอกรหัส OTP 6 หลัก' };
  }
  const cache = CacheService.getScriptCache();
  const key = 'OTP_CHALLENGE_' + cid;
  const raw = cache.get(key);
  if (!raw) {
    return { success: false, expired: true, message: 'รหัส OTP หมดอายุหรือไม่พบรายการ กรุณาเข้าสู่ระบบใหม่อีกครั้ง' };
  }
  let ch;
  try { ch = JSON.parse(raw); } catch (e) { return { success: false, expired: true, message: 'ข้อมูล OTP ไม่ถูกต้อง กรุณาลองใหม่' }; }

  if (ch.expiresAtMs && Date.now() > Number(ch.expiresAtMs)) {
    cache.remove(key);
    return { success: false, expired: true, message: 'รหัส OTP หมดอายุแล้ว (เกิน 3 นาที) กรุณาเข้าสู่ระบบใหม่' };
  }

  if (!verifyCredential_(ch.otpHash, code)) {
    ch.attempts = Number(ch.attempts || 0) + 1;
    if (ch.attempts >= 5) {
      cache.remove(key);
      return { success: false, expired: true, message: 'กรอกรหัส OTP ผิดครบ 5 ครั้ง ระบบยกเลิกรหัสนี้แล้ว กรุณาล็อกอินใหม่' };
    }
    const remSec = Math.max(10, Math.ceil((Number(ch.expiresAtMs || Date.now()) - Date.now()) / 1000));
    cache.put(key, JSON.stringify(ch), Math.min(LOGIN_OTP_TTL_SECONDS, remSec));
    return { success: false, message: 'รหัส OTP ไม่ถูกต้อง (เหลือสิทธิ์ลองอีก ' + (5 - ch.attempts) + ' ครั้ง)' };
  }

  cache.remove(key);
  const settings = getSettingsMap_();
  const sess = issueWebSession_(ch, settings);
  return {
    success: true,
    token: sess.token,
    user: sess.user
  };
}

function verifySession(token) {
  const user = getSessionUser_(token);
  if (!user) return { valid: false };
  return { valid: true, user: user };
}

function logoutSession(token) {
  if (token) {
    CacheService.getScriptCache().remove('SESSION_' + token);
  }
  return { success: true };
}

function getSessionUser_(token) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  const key = 'SESSION_' + token;
  const raw = cache.get(key);
  if (!raw) return null;
  try {
    const user = JSON.parse(raw);
    // Sliding session refresh: ต่ออายุอัตโนมัติอีก 6 ชม. เมื่อใช้งานเกิน 1 ชม. แล้ว (เพื่อให้ทำงานได้ยาวทั้งวัน)
    const nowMs = Date.now();
    if (!user.issued_at_ms || (nowMs - Number(user.issued_at_ms)) > 3600000) {
      user.issued_at_ms = nowMs;
      cache.put(key, JSON.stringify(user), SESSION_TTL_SECONDS);
    }
    return user;
  } catch (e) {
    return null;
  }
}

function revokeSessionByLine_(targetToken, actorStaff) {
  const tk = String(targetToken || '').trim();
  if (!tk) return { ok: false, message: 'ไม่พบรหัสเซสชัน' };
  const cache = CacheService.getScriptCache();
  const key = 'SESSION_' + tk;
  const raw = cache.get(key);
  if (!raw) {
    return { ok: false, message: 'เซสชันนี้ถูกออกจากระบบไปก่อนหน้านี้แล้ว หรือหมดอายุแล้วครับ' };
  }
  let sessUser = null;
  try { sessUser = JSON.parse(raw); } catch (e) {}
  const actorRole = actorStaff ? String(actorStaff.role || '').toUpperCase() : '';
  const isOwner = Boolean(actorStaff && sessUser && String(actorStaff.staff_id) === String(sessUser.staff_id));
  if (actorRole !== 'ADMIN' && !isOwner) {
    return { ok: false, message: '⛔ คุณไม่มีสิทธิ์ตัดการเชื่อมต่อเซสชันของผู้อื่นครับ' };
  }
  cache.remove(key);
  return {
    ok: true,
    targetName: sessUser ? sessUser.name : '-',
    message: '🔒 ตัดการเชื่อมต่อเซสชันของ ' + (sessUser ? sessUser.name : '-') + ' ออกจากระบบเรียบร้อยแล้วครับ!\n💡 แนะนำให้เปลี่ยนรหัสผ่าน/PIN ทันทีเพื่อความปลอดภัยครับ'
  };
}

function hashAllLegacyPins(token) {
  requireAuth_(token, 'ADMIN');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.STAFF);
  if (!sheet) return { success: true, upgradedCount: 0 };
  const data = sheet.getDataRange().getValues();
  let upgradedCount = 0;
  for (let i = 1; i < data.length; i++) {
    const rawPin = String(data[i][3] || '').trim();
    if (rawPin && !isHashedCredential_(rawPin)) {
      sheet.getRange(i + 1, 4).setNumberFormat('@').setValue(hashCredential_(rawPin));
      upgradedCount++;
    }
  }
  if (upgradedCount > 0) invalidateStaffWorkloadCache_();
  return { success: true, upgradedCount: upgradedCount };
}

function unlockStaffAccount(token, staffId) {
  requireAuth_(token, 'ADMIN');
  clearLoginFailState_(staffId);
  return { success: true };
}

function requireAuth_(token, minRole) {
  const user = getSessionUser_(token);
  if (!user) {
    throw new Error('SESSION_EXPIRED: กรุณาเข้าสู่ระบบใหม่อีกครั้ง');
  }
  const role = String(user.role || '').toUpperCase();
  if (minRole === 'ADMIN') {
    if (role !== 'ADMIN') {
      throw new Error('FORBIDDEN: เฉพาะ Admin (ผู้ดูแลระบบ) เท่านั้นที่ทำรายการนี้ได้');
    }
  } else if (minRole === 'SUPERVISOR' || minRole === true) {
    if (role !== 'ADMIN' && role !== 'SUPERVISOR') {
      throw new Error('FORBIDDEN: เฉพาะหัวหน้างานหรือ Admin เท่านั้นที่ทำรายการนี้ได้');
    }
  }
  return user;
}

// ============================================================================
// 4. DASHBOARD & TASK DATA FETCHING
// ============================================================================
function buildDashboardCoreData_(settings, forceRebuild) {
  if (!forceRebuild && _REQ_MEMO_.dashCore) return _REQ_MEMO_.dashCore;
  if (!forceRebuild) {
    try {
      const hit = getLargeCache_('DASHBOARD_CORE_V2');
      if (hit) {
        _REQ_MEMO_.dashCore = hit;
        return hit;
      }
    } catch (e) {}
  }

  const mainTasks = getCachedActiveMainTasks_()
    .slice()
    .sort((a, b) => Number(a.seq_no) - Number(b.seq_no));

  const activeMainMap = {};
  mainTasks.forEach(m => { activeMainMap[String(m.main_task_id)] = true; });

  const subTasks = getSheetObjects_(SHEETS.SUB_TASKS)
    .filter(t => Boolean(activeMainMap[String(t.main_task_id)]));
  const logs = getSheetObjects_(SHEETS.TASK_LOGS);

  function extractDriveIdQuick_(raw) {
    const s = String(raw || '').trim();
    if (!s) return '';
    const m1 = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/);
    if (m1) return m1[1];
    const m2 = s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
    if (m2) return m2[1];
    if (/^[a-zA-Z0-9_-]{20,}$/.test(s)) return s;
    return '';
  }

  const photoCountMap = {};
  const logCountMap = {};
  const taskThumbMap = {};
  logs.forEach(log => {
    const tid = log.task_id;
    logCountMap[tid] = (logCountMap[tid] || 0) + 1;
    let ids = [];
    try {
      ids = log.image_file_ids ? JSON.parse(log.image_file_ids) : [];
    } catch (e) {
      ids = [];
    }
    if (ids.length) {
      photoCountMap[tid] = (photoCountMap[tid] || 0) + ids.length;
      const fid = extractDriveIdQuick_(ids[0]);
      if (fid) taskThumbMap[tid] = fid;
    }
  });

  const mainThumbMap = {};
  const allEnrichedSubTasks = subTasks.map(t => {
    const initFid = extractDriveIdQuick_(t.initial_photo_url);
    const thumbFid = taskThumbMap[t.task_id] || initFid || '';
    const hiddenFlag = isTrue_(t.is_hidden);
    if (thumbFid && !hiddenFlag) {
      mainThumbMap[String(t.main_task_id)] = thumbFid;
    }
    return {
      ...t,
      progress: Number(t.progress) || 0,
      photo_count: photoCountMap[t.task_id] || (initFid ? 1 : 0),
      log_count: logCountMap[t.task_id] || 0,
      thumb_file_id: thumbFid,
      is_hidden: hiddenFlag
    };
  });

  const enrichedMainTasks = mainTasks.map(m => ({
    ...m,
    thumb_file_id: mainThumbMap[String(m.main_task_id)] || ''
  }));

  const redFlags = buildRedFlagActionInbox_(settings, {
    mainTasks: mainTasks,
    subTasks: allEnrichedSubTasks,
    logs: logs
  });

  const core = {
    mainTasks: enrichedMainTasks,
    allSubTasks: allEnrichedSubTasks,
    redFlags: redFlags
  };
  _REQ_MEMO_.dashCore = core;
  putLargeCache_('DASHBOARD_CORE_V2', core, WARM_CACHE_TTL_SECONDS);
  putLargeCache_('REDFLAG_INBOX_V2', redFlags, WARM_CACHE_TTL_SECONDS);
  return core;
}

function getCachedRedFlagActionInbox_(optSettings) {
  if (_REQ_MEMO_.redFlagInbox) return _REQ_MEMO_.redFlagInbox;
  try {
    const hit = getLargeCache_('REDFLAG_INBOX_V2');
    if (hit) {
      _REQ_MEMO_.redFlagInbox = hit;
      return hit;
    }
  } catch (e) {}
  const inbox = buildRedFlagActionInbox_(optSettings);
  _REQ_MEMO_.redFlagInbox = inbox;
  putLargeCache_('REDFLAG_INBOX_V2', inbox, WARM_CACHE_TTL_SECONDS);
  return inbox;
}

function getDashboardData(token) {
  const user = requireAuth_(token, false);
  const settings = getSettingsMap_();
  const core = buildDashboardCoreData_(settings);
  const isManager = (user.role === 'ADMIN' || user.role === 'SUPERVISOR');

  const visibleSubTasks = isManager
    ? core.allSubTasks
    : core.allSubTasks.filter(t => !t.is_hidden);

  const staffList = getCachedStaffList_()
    .filter(s => isTrue_(s.is_active))
    .map(s => ({
      staff_id: s.staff_id,
      name: s.name,
      role: s.role,
      department: s.department,
      pay_type: normalizePayType_(s.pay_type)
    }));

  return {
    success: true,
    user: user,
    orgName: settings['ORG_NAME'] || 'งานอาคารสถานที่',
    rootFolderUrl: settings['ROOT_FOLDER_URL'] || '',
    presetLocations: getPresetLocations_(settings),
    mainTasks: core.mainTasks,
    subTasks: visibleSubTasks,
    staffList: staffList,
    teams: getActiveTeamsList_(),
    fleetEnabled: (typeof FleetService_isEnabled_ === 'function') ? FleetService_isEnabled_(settings) : false,
    vehicles: (typeof FleetService_getActiveVehicles_ === 'function') ? FleetService_getActiveVehicles_(settings) : [],
    redFlags: isManager ? core.redFlags : null
  };
}

// ============================================================================
// 4B. RED FLAG ACTION INBOX ENGINE & SCHEDULED DIGEST (v4.3.0)
// รวบรวมเฉพาะรายการที่รอ Admin/หัวหน้างานตัดสินใจ: โอนเงิน/ซื้ออะไหล่, รอตรวจรับ, OT, ติดปัญหา
// ============================================================================
function buildRedFlagActionInbox_(optSettings, optData) {
  const settings = optSettings || getSettingsMap_();
  let mainTasks = optData && optData.mainTasks;
  if (!mainTasks) {
    mainTasks = getSheetObjects_(SHEETS.MAIN_TASKS).filter(m => isTrue_(m.is_active));
  }
  const activeMainMap = {};
  mainTasks.forEach(m => { activeMainMap[String(m.main_task_id)] = m; });

  let subTasks = optData && optData.subTasks;
  if (!subTasks) {
    subTasks = getSheetObjects_(SHEETS.SUB_TASKS).filter(t => Boolean(activeMainMap[String(t.main_task_id)]));
  }
  const logs = (optData && optData.logs) || getSheetObjects_(SHEETS.TASK_LOGS);

  const pendingReview = [];
  const pendingDecision = [];
  const pendingFinance = [];
  const pendingOt = [];

  // Map task-linked finance logs by task_id
  const finLogsByTask = {};
  const generalFinLogs = [];
  const nowMs = Date.now();
  const sevenDaysMs = 7 * 86400000;
  const finStepNames = {
    'ขอซื้ออะไหล่': 'APPROVAL',
    'ขอซื้ออะไหล่/เติมน้ำมัน': 'APPROVAL',
    'โอนเงินมาหน่อย': 'TRANSFER',
    'อนุมัติให้ซื้อของ/เติมน้ำมัน': 'RESOLVED_APPROVAL',
    'อนุมัติซื้ออะไหล่': 'RESOLVED_APPROVAL', // กดปุ่มอนุมัติในการ์ด LINE
    'โอนเงินเรียบร้อย': 'RESOLVED_TRANSFER',
    'รับของเรียบร้อย': 'RESOLVED_ALL',
    'ไม่อนุมัติซื้ออะไหล่': 'RESOLVED_ALL',
    'ไม่อนุมัติการเบิกเงิน': 'RESOLVED_ALL',
    'ไม่อนุมัติโอนเงิน': 'RESOLVED_ALL'
  };

  function parseLogTimeMs_(tsRaw) {
    if (!tsRaw) return 0;
    if (tsRaw instanceof Date) return tsRaw.getTime();
    const s = String(tsRaw).trim();
    const dmy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
    if (dmy) {
      let y = Number(dmy[3]);
      if (y > 2400) y -= 543;
      const iso = y + '-' + String(dmy[2]).padStart(2, '0') + '-' + String(dmy[1]).padStart(2, '0') + 'T' +
        String(dmy[4] || '00').padStart(2, '0') + ':' + String(dmy[5] || '00').padStart(2, '0') + ':' + String(dmy[6] || '00').padStart(2, '0') + '+07:00';
      const dt = new Date(iso);
      return isNaN(dt.getTime()) ? 0 : dt.getTime();
    }
    const norm = s.replace(' ', 'T');
    const d = new Date(norm.length === 19 && norm.indexOf('+') === -1 ? (norm + '+07:00') : norm);
    return isNaN(d.getTime()) ? 0 : d.getTime();
  }

  function firstPhotoUrl_(log) {
    try {
      const urls = log.image_urls ? JSON.parse(log.image_urls) : [];
      if (Array.isArray(urls) && urls.length) return String(urls[0] || '');
    } catch (e) {}
    return '';
  }

  logs.forEach(l => {
    const step = String(l.step_type || '').trim();
    const finKind = finStepNames[step];
    if (!finKind) return;
    const tid = String(l.task_id || '').trim();
    const tsMs = parseLogTimeMs_(l.timestamp);
    const entry = {
      log_id: String(l.log_id || ''),
      task_id: tid,
      step: step,
      finKind: finKind,
      note: String(l.note || '').trim(),
      updated_by: String(l.updated_by || '').trim(),
      timestamp: String(l.timestamp || ''),
      tsMs: tsMs,
      photo_url: firstPhotoUrl_(l)
    };
    if (tid === 'FINANCE' || tid === '' || String(l.main_task_id || '') === 'FINANCE') {
      if (!tsMs || (nowMs - tsMs) <= sevenDaysMs) generalFinLogs.push(entry);
    } else {
      if (!finLogsByTask[tid]) finLogsByTask[tid] = [];
      finLogsByTask[tid].push(entry);
    }
  });

  // 1) Scan active SubTasks for Review, Decision, and Task-linked Finance
  subTasks.forEach(t => {
    if (isTrue_(t.is_hidden)) return;
    const st = String(t.status || '').trim();
    if (st === 'เสร็จสิ้น' || st === 'ยกเลิก' || st === 'รออนุมัติแผน') return;
    const tid = String(t.task_id || '');
    const mt = activeMainMap[String(t.main_task_id)] || {};
    const baseItem = {
      task_id: tid,
      job_code: String(t.job_code || '').trim(),
      description: String(t.description || '').trim(),
      main_task_title: mt.title ? (mt.seq_no + '. ' + mt.title) : '',
      assignee: String(t.assignee || '').trim(),
      location: String(t.location || '').trim(),
      priority: String(t.priority || 'ปกติ').trim(),
      due_date: String(t.due_date || '').slice(0, 10),
      updated_at: String(t.updated_at || t.created_at || ''),
      status: st
    };

    if (st === 'รอตรวจรับ') {
      pendingReview.push(baseItem);
    } else if (st === 'รอตัดสินใจ' || st === 'ติดปัญหา') {
      pendingDecision.push(baseItem);
    }

    // ตรวจสถานะเบิกเงิน/โอนเงินของใบงานนี้
    const tFin = (finLogsByTask[tid] || []).slice().sort((a, b) => a.tsMs - b.tsMs);
    const latestFin = tFin.length ? tFin[tFin.length - 1] : null;
    if (latestFin && (latestFin.finKind === 'TRANSFER' || latestFin.finKind === 'APPROVAL')) {
      pendingFinance.push({
        kind: latestFin.finKind,
        isGeneral: false,
        log_id: latestFin.log_id,
        task_id: tid,
        job_code: baseItem.job_code,
        title: baseItem.description,
        requester: latestFin.updated_by || baseItem.assignee,
        note: latestFin.note,
        timestamp: latestFin.timestamp,
        tsMs: latestFin.tsMs,
        photo_url: latestFin.photo_url,
        label: latestFin.finKind === 'TRANSFER' ? '💸 รอโอนเงิน' : '🛒 ขออนุมัติซื้อ/เติมน้ำมัน'
      });
    } else if (st === 'รออะไหล่' && (!latestFin || (latestFin.finKind !== 'RESOLVED_APPROVAL' && latestFin.finKind !== 'RESOLVED_TRANSFER' && latestFin.finKind !== 'RESOLVED_ALL'))) {
      pendingFinance.push({
        kind: 'APPROVAL',
        isGeneral: false,
        log_id: latestFin ? latestFin.log_id : '',
        task_id: tid,
        job_code: baseItem.job_code,
        title: baseItem.description,
        requester: baseItem.assignee || '-',
        note: String(t.remarks || ''),
        timestamp: baseItem.updated_at,
        tsMs: parseLogTimeMs_(baseItem.updated_at),
        photo_url: '',
        label: '🛒 รออะไหล่ / อนุมัติซื้อ'
      });
    }
  });

  // 2) Scan Standalone / General Finance Requests (last 7 days, e.g. fuel transfer)
  generalFinLogs.sort((a, b) => a.tsMs - b.tsMs);
  const latestGenByRequester = {};
  generalFinLogs.forEach(entry => {
    if (entry.finKind === 'TRANSFER' || entry.finKind === 'APPROVAL') {
      const reqKey = (entry.updated_by || 'ทั่วไป').toLowerCase();
      latestGenByRequester[reqKey] = entry;
    } else {
      // RESOLVED_TRANSFER / RESOLVED_APPROVAL / RESOLVED_ALL -> match [แจ้งถึง: ชื่อ] หรือตัวคนส่งเอง
      const mTarget = entry.note.match(/\[แจ้งถึง:\s*([^\]]+)\]/);
      const targets = mTarget
        ? mTarget[1].split(',').map(x => x.trim().toLowerCase()).filter(Boolean)
        : [String(entry.updated_by || '').trim().toLowerCase()];
      targets.forEach(tKey => {
        const cur = latestGenByRequester[tKey];
        if (!cur) return;
        if (entry.finKind === 'RESOLVED_ALL' ||
            (entry.finKind === 'RESOLVED_TRANSFER' && cur.finKind === 'TRANSFER') ||
            (entry.finKind === 'RESOLVED_APPROVAL' && cur.finKind === 'APPROVAL') ||
            (entry.finKind === 'RESOLVED_TRANSFER' && cur.finKind === 'APPROVAL')) {
          delete latestGenByRequester[tKey];
        }
      });
    }
  });
  Object.keys(latestGenByRequester).forEach(k => {
    const e = latestGenByRequester[k];
    pendingFinance.push({
      kind: e.finKind,
      isGeneral: true,
      log_id: e.log_id,
      task_id: 'FINANCE',
      job_code: 'ทั่วไป/น้ำมัน',
      title: e.note ? e.note.replace(/\[แจ้งถึง:[^\]]+\]/g, '').trim() : e.step,
      requester: e.updated_by || '-',
      note: e.note,
      timestamp: e.timestamp,
      tsMs: e.tsMs,
      photo_url: e.photo_url,
      label: e.finKind === 'TRANSFER' ? '💸 รอโอนเงิน (ทั่วไป/น้ำมัน)' : '🛒 ขออนุมัติซื้อ/เติมน้ำมัน'
    });
  });

  // 3) Scan Pending OT Approvals in Attendance (last 31 days)
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss && ss.getSheetByName(SHEETS.ATTENDANCE)) {
      const cutoff31 = nowMs - 31 * 86400000;
      const attRows = getSheetObjects_(SHEETS.ATTENDANCE);
      attRows.forEach(a => {
        if (String(a.ot_status || '').trim().toUpperCase() !== 'PENDING') return;
        const dIso = String(a.date_iso || a.timestamp || '').slice(0, 10);
        const dMs = dIso ? parseLogTimeMs_(dIso + ' 00:00:00') : nowMs;
        if (dMs && dMs < cutoff31) return;
        pendingOt.push({
          att_id: String(a.att_id || ''),
          staff_name: String(a.staff_name || '').trim(),
          date_iso: dIso,
          time_str: String(a.timestamp || '').slice(11, 16) || String(a.effective_out_time || ''),
          ot_reason: String(a.ot_reason || a.note || '').trim(),
          gps_flag: String(a.gps_flag || '').trim()
        });
      });
    }
  } catch (e) {
    Logger.log('buildRedFlagActionInbox_ att warn: ' + e.message);
  }

  pendingFinance.sort((a, b) => (b.tsMs || 0) - (a.tsMs || 0));
  pendingReview.sort((a, b) => String(b.updated_at || '').localeCompare(String(a.updated_at || '')));
  pendingDecision.sort((a, b) => String(b.updated_at || '').localeCompare(String(a.updated_at || '')));
  pendingOt.sort((a, b) => String(b.date_iso || '').localeCompare(String(a.date_iso || '')));

  const totalCount = pendingFinance.length + pendingReview.length + pendingOt.length + pendingDecision.length;
  return {
    totalCount: totalCount,
    counts: {
      finance: pendingFinance.length,
      review: pendingReview.length,
      ot: pendingOt.length,
      decision: pendingDecision.length
    },
    pendingFinance: pendingFinance,
    pendingReview: pendingReview,
    pendingOt: pendingOt,
    pendingDecision: pendingDecision,
    generatedAt: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm')
  };
}

/** RPC: บันทึกผลการพิจารณา (อนุมัติ / โอนเงินแล้ว / ไม่อนุมัติ) รายการเบิกเงินจากหน้า Red Flag Modal */
function acknowledgeFinanceRedFlag(token, payload) {
  const user = requireAuth_(token, 'SUPERVISOR');
  const p = payload || {};
  const isGeneral = Boolean(p.isGeneral) || String(p.task_id || '') === 'FINANCE';
  const act = String(p.action || 'TRANSFER').trim().toUpperCase();
  const itemKind = String(p.kind || '').trim().toUpperCase();
  const isReject = (act === 'REJECT');
  const isApprove = (act === 'APPROVE');
  const actionStep = isReject
    ? (itemKind === 'TRANSFER' ? 'ไม่อนุมัติการเบิกเงิน' : 'ไม่อนุมัติซื้ออะไหล่')
    : (isApprove ? 'อนุมัติให้ซื้อของ/เติมน้ำมัน' : 'โอนเงินเรียบร้อย');
  const requester = String(p.requester || '').trim();
  const silent = Boolean(p.silent);
  const noteText = String(p.note || (actionStep + (silent ? ' (เคลียร์รายการจากแถบ Red Flag)' : ' (ดำเนินการจากแถบ Red Flag หน้าเว็บ)'))).trim();
  const nowStr = formatDateTime_(new Date());
  const tsCode = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmmss');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
  let taskDesc = String(p.title || actionStep).trim();
  let taskJobCode = '';
  let mtTitle = 'การเบิกเงินและจัดซื้อทั่วไป / เติมน้ำมัน';
  let folderUrl = '';

  acquireScriptLock_(15000);
  try {
    if (isGeneral) {
      const targetSuffix = requester ? (' [แจ้งถึง: ' + requester + ']') : '';
      logSheet.appendRow([
        'LOG-RF-' + tsCode, 'FINANCE', 'FINANCE', actionStep, actionStep,
        noteText + targetSuffix, user.name, '[]', '[]', nowStr
      ]);
    } else {
      const taskId = String(p.task_id || '').trim();
      const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
      const found = findRowById_(subSheet, taskId);
      if (!found) throw new Error('ไม่พบใบงานที่ระบุ');
      const rowIdx = found.rowIdx;
      const mainTaskId = String(found.row[1] || '');
      const curStatus = String(found.row[6] || '');
      taskDesc = String(found.row[3] || taskDesc).trim();
      taskJobCode = String(found.row[21] || '').trim();
      let nextStatus = curStatus;
      if (isApprove && curStatus === 'รออะไหล่') nextStatus = 'กำลังดำเนินการ';
      else if (isReject && curStatus === 'รออะไหล่') nextStatus = 'รอตัดสินใจ';
      logSheet.appendRow([
        'LOG-RF-' + tsCode, taskId, mainTaskId, actionStep, nextStatus,
        noteText, user.name, '[]', '[]', nowStr
      ]);
      if (nextStatus !== curStatus) {
        subSheet.getRange(rowIdx, 7).setValue(nextStatus);
        subSheet.getRange(rowIdx, 12).setValue(nowStr);
      }
      const mtObj = mainTaskId ? getSheetObjects_(SHEETS.MAIN_TASKS).find(m => m.main_task_id === mainTaskId) : null;
      if (mtObj) {
        mtTitle = mtObj.seq_no + '. ' + mtObj.title;
        folderUrl = mtObj.drive_folder_url || '';
      }
    }
    invalidateStaffWorkloadCache_();
  } finally {
    releaseScriptLock_();
  }

  // แจ้ง LINE กลับถึงผู้ขอเบิก/คนขับ + แจ้ง Admin ทุกคน (เว้นกรณีผู้ใช้ติ๊กเคลียร์เงียบๆ)
  if (!silent) {
    try {
      const s = getSettingsMap_();
      const chTok = String(s['LINE_CHANNEL_TOKEN'] || '').trim();
      if (chTok) {
        const psLiffId = String(s['PHOTO_STAMP_LIFF_ID'] || '').trim();
        const activeStaff = getSheetObjects_(SHEETS.STAFF).filter(x => isTrue_(x.is_active) && isValidLineTargetId_(x.line_user_id));
        const reqStaff = requester ? activeStaff.find(x => String(x.name || '').trim() === requester) : null;
        const actorStaff = activeStaff.find(x => String(x.name || '').trim() === String(user.name || '').trim());
        const actorUid = actorStaff ? String(actorStaff.line_user_id).trim() : '';

        let staffQuickAction = null;
        if (!isReject && psLiffId) {
          const liffBase = 'https://liff.line.me/' + encodeURIComponent(psLiffId);
          const taskQ = (!isGeneral && p.task_id) ? ('&taskId=' + encodeURIComponent(String(p.task_id))) : '';
          if (isApprove) {
            staffQuickAction = {
              label: '💸 โอนเงินมาหน่อย (ส่งมิเตอร์/QR)',
              uri: liffBase + '?tab=FINANCE&finTag=' + encodeURIComponent('โอนเงินมาหน่อย') + taskQ,
              color: '#b45309'
            };
          } else {
            staffQuickAction = {
              label: '📦 รับของ / แนบใบเสร็จแล้ว',
              uri: liffBase + '?tab=FINANCE&finTag=' + encodeURIComponent('รับของเรียบร้อย') + taskQ,
              color: '#15803d'
            };
          }
        }

        const baseFlex = {
          title: isReject ? ('❌ ' + actionStep) : (isApprove ? '✅ อนุมัติซื้อ/เติมน้ำมันแล้ว' : '🏦 โอนเงินเรียบร้อยแล้ว'),
          mainTaskTitle: mtTitle,
          taskDesc: taskDesc,
          jobCode: taskJobCode,
          assignee: requester || '-',
          status: actionStep,
          statusTag: actionStep,
          note: noteText,
          updatedBy: user.name,
          folderUrl: folderUrl,
          isFinance: true
        };
        const plainCard = buildStatusResponseFlex_(baseFlex);
        const staffCard = staffQuickAction
          ? buildStatusResponseFlex_(Object.assign({}, baseFlex, { quickAction: staffQuickAction }))
          : plainCard;

        const sentUids = new Set();
        const pushItems = [];
        if (reqStaff) {
          const reqUid = String(reqStaff.line_user_id).trim();
          const reqRole = String(reqStaff.role || '').trim().toUpperCase();
          const cardForReq = (reqRole === 'ADMIN' || reqRole === 'SUPERVISOR') ? plainCard : staffCard;
          pushItems.push({ toId: reqUid, messages: [cardForReq], fallbackCard: cardForReq, plainText: baseFlex.title + '\n' + taskDesc });
          sentUids.add(reqUid);
        }
        // แจ้ง Admin ที่ใช้งานอยู่ทุกคนทราบผลด้วยเสมอ (ไม่ส่งซ้ำคนกดหรือผู้ขอ)
        activeStaff.forEach(stf => {
          if (String(stf.role || '').trim().toUpperCase() !== 'ADMIN') return;
          const aUid = String(stf.line_user_id).trim();
          if (aUid === actorUid || sentUids.has(aUid)) return;
          pushItems.push({ toId: aUid, messages: [plainCard], fallbackCard: plainCard, plainText: baseFlex.title + '\n' + taskDesc });
          sentUids.add(aUid);
        });
        sendLinePushFastBatch_(chTok, pushItems);
      }
    } catch (e) {}
  }

  return { success: true, action: act, actionStep: actionStep };
}

/**
 * เตือนซ้ำ Red Flag อัตโนมัติวันละ 2 รอบ (ค่าเริ่มต้น 11:30 และ 16:30 น. Asia/Bangkok)
 * - ยิงเฉพาะเมื่อมีเรื่องค้างจริง (totalCount > 0) เพื่อประหยัดโควตา LINE 100%
 * - กันส่งซ้ำต่อรอบด้วย PropertiesService + LockService
 */
function maybeSendScheduledRedFlagDigest_(optSettings) {
  const settings = optSettings || getSettingsMap_();
  const enabledRaw = String(settings['REDFLAG_REMINDER_ENABLED'] || 'TRUE').trim().toUpperCase();
  if (enabledRaw === 'FALSE' || enabledRaw === 'OFF' || enabledRaw === '0') {
    return { skipped: true, reason: 'DISABLED' };
  }
  const chToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  if (!chToken) return { skipped: true, reason: 'NO_LINE_TOKEN' };

  const rawTimes = String(settings['REDFLAG_REMINDER_TIMES'] || '11:30, 16:30');
  const slots = [];
  rawTimes.split(/[,;\s]+/).forEach(tok => {
    const m = String(tok || '').trim().match(/^(\d{1,2}):(\d{2})$/);
    if (m) {
      const hh = Number(m[1]), mm = Number(m[2]);
      if (hh >= 0 && hh <= 23 && mm >= 0 && mm <= 59) {
        slots.push(String(hh).padStart(2, '0') + ':' + String(mm).padStart(2, '0'));
      }
    }
  });
  if (!slots.length) return { skipped: true, reason: 'NO_SLOTS' };

  const now = new Date();
  const todayIso = Utilities.formatDate(now, 'Asia/Bangkok', 'yyyy-MM-dd');
  const nowHm = Utilities.formatDate(now, 'Asia/Bangkok', 'HH:mm');
  const nowMin = Number(nowHm.slice(0, 2)) * 60 + Number(nowHm.slice(3, 5));

  let matchedSlot = '';
  for (let i = 0; i < slots.length; i++) {
    const sMin = Number(slots[i].slice(0, 2)) * 60 + Number(slots[i].slice(3, 5));
    if (nowMin >= sMin && nowMin < sMin + 25) {
      matchedSlot = slots[i];
      break;
    }
  }
  if (!matchedSlot) return { skipped: true, reason: 'OUTSIDE_WINDOW', nowHm: nowHm };

  const props = PropertiesService.getScriptProperties();
  const dedupeKey = 'LAST_REDFLAG_DIGEST_' + todayIso + '_' + matchedSlot;
  if (props.getProperty(dedupeKey)) {
    return { skipped: true, reason: 'ALREADY_SENT', slot: matchedSlot };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return { skipped: true, reason: 'LOCK_BUSY' };
  let inbox = null;
  try {
    if (props.getProperty(dedupeKey)) {
      return { skipped: true, reason: 'ALREADY_SENT', slot: matchedSlot };
    }
    inbox = buildRedFlagActionInbox_(settings);
    // บันทึกว่าตรวจรอบนี้แล้ว (แม้ไม่มีค้างก็ไม่ส่งให้เปลืองโควตา)
    props.setProperty(dedupeKey, String(inbox.totalCount));
    if (inbox.totalCount === 0) {
      return { skipped: true, reason: 'ZERO_PENDING', slot: matchedSlot };
    }
  } finally {
    lock.releaseLock();
  }
  return dispatchRedFlagDigestToLine_(inbox, settings, true, matchedSlot);
}

/** ส่ง LINE Push แบบ Parallel (UrlFetchApp.fetchAll) เมื่อมีผู้รับ >= 2 คน หรือส่งตรงเมื่อมี 1 คน */
function sendLinePushFastBatch_(channelToken, items) {
  const list = items || [];
  if (!channelToken || !list.length) return 0;
  if (list.length >= 2 && typeof UrlFetchApp !== 'undefined' && typeof UrlFetchApp.fetchAll === 'function') {
    const rep = { sentCount: 0, targetCount: list.length, errors: [] };
    sendLinePushParallel_(channelToken, list, rep);
    return rep.sentCount || 0;
  }
  let ok = 0;
  list.forEach(it => {
    try {
      sendLinePush_(channelToken, it.toId, it.messages);
      ok++;
    } catch (e) {
      Logger.log('sendLinePushFastBatch_ warn: ' + e.message);
    }
  });
  return ok;
}

function dispatchRedFlagDigestToLine_(inbox, settings, isScheduled, optSlot) {
  const chToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  if (!chToken) return { sentCount: 0, reason: 'NO_LINE_TOKEN' };
  const flex = (typeof buildRedFlagDigestFlex_ === 'function')
    ? buildRedFlagDigestFlex_(inbox, settings, isScheduled, optSlot)
    : { type: 'text', text: '🚩 มีรายการรอดำเนินการ ' + inbox.totalCount + ' รายการ' };

  const activeStaff = getCachedStaffList_().filter(s => isTrue_(s.is_active) && s.line_user_id);
  const targets = {};
  activeStaff.forEach(st => {
    const r = String(st.role || '').toUpperCase();
    if (r === 'ADMIN' || r === 'SUPERVISOR') {
      targets[String(st.line_user_id).trim()] = true;
    }
  });
  const uids = Object.keys(targets).filter(Boolean);
  const fallbackTxt = '🚩 มีรายการรออนุมัติ / ค้างจัดการ ' + inbox.totalCount + ' รายการ';
  const pushItems = uids.map(uid => ({
    toId: uid,
    messages: [flex],
    fallbackCard: flex,
    plainText: fallbackTxt
  }));
  const sentCount = sendLinePushFastBatch_(chToken, pushItems);
  return { ok: true, sentCount: sentCount, totalItems: inbox.totalCount, slot: optSlot || 'MANUAL' };
}

/** RPC: ให้ Admin/หัวหน้ากดส่งสรุป Red Flag เข้า LINE ทันทีจากหน้าตั้งค่า */
function sendRedFlagDigestNow(token) {
  requireAuth_(token, 'SUPERVISOR');
  const settings = getSettingsMap_();
  const inbox = buildRedFlagActionInbox_(settings);
  if (inbox.totalCount === 0) {
    return { success: true, sentCount: 0, totalItems: 0, message: '✅ ขณะนี้ไม่มีรายการค้างรอตรวจรับ รอโอนเงิน หรือรออนุมัติ OT เลยครับ (จึงไม่ส่งข้อความให้เปลืองโควตา)' };
  }
  const res = dispatchRedFlagDigestToLine_(inbox, settings, false, 'MANUAL');
  return {
    success: true,
    sentCount: res.sentCount,
    totalItems: inbox.totalCount,
    message: '🚩 ส่งการ์ดสรุป Red Flag (' + inbox.totalCount + ' รายการ) เข้า LINE หัวหน้า/Admin จำนวน ' + res.sentCount + ' คนเรียบร้อยแล้วครับ'
  };
}

/**
 * ดึงข้อมูลทั้งหมดสำหรับศูนย์รายงาน (รวมประวัติและรูปภาพแต่ละขั้นตอน)
 */
/**
 * ข้อมูลศูนย์รายงาน ส่งเฉพาะช่วงวันที่ที่เลือก (yyyy-MM-dd, ว่าง = ไม่จำกัด)
 * งานที่มีความเคลื่อนไหวในช่วงนั้นจะได้ Log ครบทั้งประวัติ เพราะการคิดชั่วโมงงานต้องใช้ตั้งแต่เริ่มจนจบ
 */
function getReportData(token, startDate, endDate) {
  requireAuth_(token, false);
  const settings = getSettingsMap_();

  const mainTasks = getSheetObjects_(SHEETS.MAIN_TASKS)
    .filter(m => isTrue_(m.is_active))
    .sort((a, b) => Number(a.seq_no) - Number(b.seq_no));

  const activeMainMap = {};
  mainTasks.forEach(m => { activeMainMap[String(m.main_task_id)] = true; });

  const subTasks = getSheetObjects_(SHEETS.SUB_TASKS)
    .filter(t => Boolean(activeMainMap[String(t.main_task_id)]))
    .map(t => ({
      ...t,
      progress: Number(t.progress) || 0,
      rework_count: Number(t.rework_count) || 0,
      is_hidden: isTrue_(t.is_hidden)
    }));

  const startIso = String(startDate || '').slice(0, 10);
  const endIso = String(endDate || '').slice(0, 10);
  const hasRange = Boolean(startIso || endIso);
  const inRange = ts => {
    if (!hasRange) return true;
    const day = String(ts || '').slice(0, 10);
    return Boolean(day) && (!startIso || day >= startIso) && (!endIso || day <= endIso);
  };

  let logRows = getSheetObjects_(SHEETS.TASK_LOGS);
  let isAttendanceNeeded = a => true;
  if (hasRange) {
    const activeTaskIds = {};
    subTasks.forEach(t => {
      if (inRange(t.updated_at) || inRange(t.created_at)) activeTaskIds[String(t.task_id)] = true;
    });
    logRows.forEach(l => { if (inRange(l.timestamp)) activeTaskIds[String(l.task_id)] = true; });
    logRows = logRows.filter(l => inRange(l.timestamp) ||
      (String(l.task_id) !== 'FINANCE' && activeTaskIds[String(l.task_id)]));

    // เวลาเข้าออกงานต้องครอบคลุมตั้งแต่ Log แรกถึง Log สุดท้ายของงานที่เลือกด้วย
    let firstDay = startIso;
    let lastDay = endIso;
    logRows.forEach(l => {
      const day = String(l.timestamp || '').slice(0, 10);
      if (!day) return;
      if (firstDay && day < firstDay) firstDay = day;
      if (lastDay && day > lastDay) lastDay = day;
    });
    isAttendanceNeeded = a => {
      const day = String(a.timestamp || '').slice(0, 10);
      return Boolean(day) && (!firstDay || day >= firstDay) && (!lastDay || day <= lastDay);
    };
  }

  const logs = logRows.map(l => {
    let fileIds = [];
    let urls = [];
    try { fileIds = l.image_file_ids ? JSON.parse(l.image_file_ids) : []; } catch (e) {}
    try { urls = l.image_urls ? JSON.parse(l.image_urls) : []; } catch (e) {}
    return {
      ...l,
      images: fileIds.map((id, idx) => ({
        fileId: id,
        viewUrl: urls[idx] || ('https://drive.google.com/file/d/' + id + '/view'),
        thumbUrl: 'https://drive.google.com/thumbnail?id=' + id + '&sz=w1000'
      }))
    };
  });

  const staffList = getSheetObjects_(SHEETS.STAFF)
    .filter(s => isTrue_(s.is_active))
    .map(s => ({
      staff_id: s.staff_id,
      name: s.name,
      role: s.role,
      department: s.department,
      pay_type: normalizePayType_(s.pay_type)
    }));

  const attendance = getSheetObjects_(SHEETS.ATTENDANCE).filter(isAttendanceNeeded).map(a => ({
    ...a,
    thumbUrl: a.photo_file_id ? ('https://drive.google.com/thumbnail?id=' + a.photo_file_id + '&sz=w800') : '',
    viewUrl: a.photo_url || (a.photo_file_id ? ('https://drive.google.com/file/d/' + a.photo_file_id + '/view') : '')
  }));

  // โหลดข้อมูลงานประจำ (RoutineTemplates + RoutineLogs) สำหรับรายงานงานประจำและ Executive Summary
  let routineTemplates = [];
  let routineLogs = [];
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss.getSheetByName(SHEETS.ROUTINE_TEMPLATES)) {
      routineTemplates = getSheetObjects_(SHEETS.ROUTINE_TEMPLATES)
        .filter(r => isTrue_(r.is_active))
        .map(r => ({
          routine_id: String(r.routine_id || ''),
          title: String(r.title || '').trim(),
          location: String(r.location || '').trim(),
          assignee: String(r.assignee || '').trim(),
          frequency: String(r.frequency || 'DAILY').trim().toUpperCase(),
          days_of_week: String(r.days_of_week || 'MON,TUE,WED,THU,FRI,SAT').trim(),
          due_time: String(r.due_time || '17:00').trim()
        }));
    }
    if (ss.getSheetByName(SHEETS.ROUTINE_LOGS)) {
      routineLogs = getSheetObjects_(SHEETS.ROUTINE_LOGS).filter(l => inRange(l.work_date)).map(l => {
        let pUrls = [];
        try { pUrls = l.photo_urls ? JSON.parse(l.photo_urls) : []; } catch (e) {
          if (l.photo_urls) pUrls = [String(l.photo_urls)];
        }
        const cleanUrls = (Array.isArray(pUrls) ? pUrls : []).filter(Boolean);
        return {
          log_id: String(l.log_id || ''),
          routine_id: String(l.routine_id || ''),
          work_date: String(l.work_date || '').slice(0, 10),
          title: String(l.title || ''),
          location: String(l.location || ''),
          staff_name: String(l.staff_name || ''),
          status: String(l.status || 'เสร็จแล้ว'),
          photo_urls: cleanUrls,
          verification_code: String(l.verification_code || ''),
          note: String(l.note || ''),
          created_at: String(l.created_at || '')
        };
      });
    }
  } catch (rtErr) {
    Logger.log('getReportData routine warn: ' + rtErr.message);
  }

  return {
    success: true,
    orgName: settings['ORG_NAME'] || 'งานอาคารสถานที่',
    rootFolderUrl: settings['ROOT_FOLDER_URL'] || '',
    workHoursConfig: {
      workStart: String(settings['WORK_START_TIME'] || '08:00').trim() || '08:00',
      workEnd: String(settings['WORK_END_TIME'] || '17:00').trim() || '17:00',
      lunchStart: String(settings['LUNCH_START_TIME'] || '12:00').trim() || '12:00',
      lunchEnd: String(settings['LUNCH_END_TIME'] || '13:00').trim() || '13:00'
    },
    workplaceGeo: {
      lat: (settings['WORKPLACE_LAT'] !== '' && settings['WORKPLACE_LAT'] !== undefined && isFinite(Number(settings['WORKPLACE_LAT']))) ? Number(settings['WORKPLACE_LAT']) : null,
      lng: (settings['WORKPLACE_LNG'] !== '' && settings['WORKPLACE_LNG'] !== undefined && isFinite(Number(settings['WORKPLACE_LNG']))) ? Number(settings['WORKPLACE_LNG']) : null,
      radiusM: Math.max(50, Number(settings['WORKPLACE_RADIUS_M']) || 500)
    },
    mainTasks: mainTasks,
    subTasks: subTasks,
    logs: logs,
    attendance: attendance,
    routineTemplates: routineTemplates,
    routineLogs: routineLogs,
    staffList: staffList
  };
}

// ============================================================================
// 5. MAIN TASKS CRUD (ADMIN ONLY) + AUTO DRIVE FOLDER
// ============================================================================
function createMainTask(token, payload) {
  requireAuth_(token, true);
  acquireScriptLock_(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.MAIN_TASKS);
    const allMain = getSheetObjects_(SHEETS.MAIN_TASKS);

    const maxSeq = allMain.reduce((max, m) => Math.max(max, Number(m.seq_no) || 0), 0);
    const seqNo = payload.seq_no ? Number(payload.seq_no) : maxSeq + 1;
    const nextNum = allMain.length + 1;
    const mainTaskId = 'MT-' + padZero_(nextNum, 3);
    const title = String(payload.title || '').trim();
    if (!title) throw new Error('กรุณาระบุชื่องานหลัก');

    const now = formatDateTime_(new Date());

    // สร้างโฟลเดอร์บน Google Drive ตามชื่องานหลักทันที
    const folderInfo = createDriveFolderForMainTask_(seqNo, title);

    sheet.appendRow([
      mainTaskId,
      seqNo,
      title,
      payload.department || 'งานอาคารสถานที่',
      folderInfo.id,
      folderInfo.url,
      true,
      now
    ]);

    invalidateStaffWorkloadCache_();
    return {
      success: true,
      mainTask: {
        main_task_id: mainTaskId,
        seq_no: seqNo,
        title: title,
        drive_folder_id: folderInfo.id,
        drive_folder_url: folderInfo.url
      }
    };
  } finally {
    releaseScriptLock_();
  }
}

function updateMainTask(token, payload) {
  requireAuth_(token, true);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.MAIN_TASKS);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(payload.main_task_id)) {
      const newSeq = Number(payload.seq_no) || data[i][1];
      const newTitle = String(payload.title || '').trim() || data[i][2];
      sheet.getRange(i + 1, 2).setValue(newSeq);
      sheet.getRange(i + 1, 3).setValue(newTitle);

      // อัปเดตชื่อโฟลเดอร์บน Drive ด้วยหากมีโฟลเดอร์อยู่แล้ว
      const folderId = data[i][4];
      if (folderId) {
        try {
          const folder = DriveApp.getFolderById(folderId);
          folder.setName(formatFolderName_(newSeq, newTitle));
        } catch (e) {}
      }
      invalidateStaffWorkloadCache_();
      return { success: true };
    }
  }
  throw new Error('ไม่พบงานหลักที่ต้องการแก้ไข');
}

function deleteMainTask(token, mainTaskId) {
  requireAuth_(token, true);
  acquireScriptLock_(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.MAIN_TASKS);
    const data = sheet.getDataRange().getValues();

    let found = false;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(mainTaskId)) {
        sheet.getRange(i + 1, 7).setValue(false); // Soft delete MainTask
        found = true;
        break;
      }
    }
    if (!found) throw new Error('ไม่พบงานหลักที่ต้องการลบ');

    // ลบรายการย่อย (SubTasks) ที่สังกัดงานหลักนี้ด้วย เพื่อไม่ให้เหลือเป็นงานค้างในกราฟ/การ์ดแจ้งเตือน
    const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
    if (subSheet && subSheet.getLastRow() > 1) {
      const subData = subSheet.getDataRange().getValues();
      for (let r = subData.length - 1; r >= 1; r--) {
        if (String(subData[r][1]) === String(mainTaskId)) {
          subSheet.deleteRow(r + 1);
        }
      }
    }
    invalidateStaffWorkloadCache_();
    return { success: true };
  } finally {
    releaseScriptLock_();
  }
}

/**
 * ฟังก์ชันสำหรับกดรันทำความสะอาดรายการย่อยที่ค้างจากงานหลักที่ถูกลบไปแล้ว (รันจาก Apps Script ได้ทันที)
 */
function cleanupOrphanSubTasks() {
  acquireScriptLock_(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const activeMap = getActiveMainTaskIdMap_();
    const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
    let removed = 0;
    if (subSheet && subSheet.getLastRow() > 1) {
      const subData = subSheet.getDataRange().getValues();
      for (let r = subData.length - 1; r >= 1; r--) {
        const mtId = String(subData[r][1] || '').trim();
        if (!mtId || !activeMap[mtId]) {
          subSheet.deleteRow(r + 1);
          removed++;
        }
      }
    }
    invalidateStaffWorkloadCache_();
    Logger.log('cleanupOrphanSubTasks: removed ' + removed + ' orphan row(s)');
    return { success: true, removed: removed };
  } finally {
    releaseScriptLock_();
  }
}

/**
 * ตรวจสอบ (ยังไม่ลบ) รายการในชีต Attendance ของคนที่ไม่มีชื่ออยู่ในทีมงานปัจจุบัน (Staff ที่ is_active = TRUE)
 * กดรันใน Apps Script เพื่อดูรายชื่อและจำนวนแถวก่อนตัดสินใจลบจริง
 */
function previewNonStaffAttendance() {
  return cleanupNonStaffAttendanceCore_(true);
}

/**
 * ลบข้อมูลในชีต Attendance ของคนที่ไม่มีชื่ออยู่ในทีมงานปัจจุบัน (Staff ที่ is_active = TRUE) ออกทั้งหมด
 * หมายเหตุ: กดรันเองเฉพาะในโปรเจกต์ Apps Script ของหน่วยงานที่ต้องการล้าง (เช่น SBAC) — ไม่ทำงานอัตโนมัติ
 */
function cleanupNonStaffAttendance() {
  return cleanupNonStaffAttendanceCore_(false);
}

function cleanupNonStaffAttendanceCore_(dryRun) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const activeStaff = getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active));
  const activeNameSet = {};
  const activeLineSet = {};
  activeStaff.forEach(s => {
    const nm = String(s.name || '').trim().toLowerCase();
    const uid = String(s.line_user_id || '').trim();
    if (nm) activeNameSet[nm] = true;
    if (uid) activeLineSet[uid] = true;
  });

  if (Object.keys(activeNameSet).length === 0) {
    throw new Error('ไม่พบรายชื่อทีมงานที่ใช้งานอยู่ (is_active = TRUE) ในชีต Staff — ยกเลิกเพื่อความปลอดภัย');
  }

  const attSheet = ss.getSheetByName(SHEETS.ATTENDANCE);
  if (!attSheet || attSheet.getLastRow() <= 1) {
    Logger.log('ชีต Attendance ยังไม่มีข้อมูล');
    return { success: true, dryRun: Boolean(dryRun), removed: 0, removedByName: {} };
  }

  const data = attSheet.getDataRange().getValues();
  const removedByName = {};
  let removed = 0;
  let kept = 0;

  for (let r = data.length - 1; r >= 1; r--) {
    const staffName = String(data[r][1] || '').trim();
    const lineUid = String(data[r][2] || '').trim();
    const isCurrentStaff = Boolean(
      (staffName && activeNameSet[staffName.toLowerCase()]) ||
      (lineUid && activeLineSet[lineUid])
    );
    if (isCurrentStaff) {
      kept++;
      continue;
    }
    const label = staffName || '(ไม่ระบุชื่อ)';
    removedByName[label] = (removedByName[label] || 0) + 1;
    if (!dryRun) {
      attSheet.deleteRow(r + 1);
    }
    removed++;
  }

  if (!dryRun && removed > 0) {
    invalidateStaffWorkloadCache_();
  }

  const summaryNames = Object.keys(removedByName).map(k => k + ' (' + removedByName[k] + ' แถว)').join(', ');
  Logger.log(
    (dryRun ? '[PREVIEW — ยังไม่ลบจริง] ' : '[ลบเรียบร้อย] ') +
    'พบข้อมูลนอกรายชื่อทีมงานปัจจุบัน ' + removed + ' แถว (คงเหลือของทีมงานปัจจุบัน ' + kept + ' แถว)' +
    (summaryNames ? ' | รายชื่อ: ' + summaryNames : '')
  );
  return {
    success: true,
    dryRun: Boolean(dryRun),
    removed: removed,
    kept: kept,
    removedByName: removedByName
  };
}

function getActiveMainTaskIdMap_() {
  const map = {};
  getSheetObjects_(SHEETS.MAIN_TASKS).forEach(m => {
    if (isTrue_(m.is_active) && m.main_task_id) {
      map[String(m.main_task_id)] = true;
    }
  });
  return map;
}

function getActiveSubTasks_() {
  const activeMap = getActiveMainTaskIdMap_();
  return getSheetObjects_(SHEETS.SUB_TASKS).filter(t => Boolean(activeMap[String(t.main_task_id)]));
}

// ============================================================================
// 6. SUB TASKS CRUD (ADMIN ONLY)
// ============================================================================
function createSubTask(token, payload) {
  const user = requireAuth_(token, true);
  const description = String(payload.description || '').trim();
  if (!description) throw new Error('กรุณาระบุรายละเอียดรายการงาน');
  const mainTask = getSheetObjects_(SHEETS.MAIN_TASKS).find(m => String(m.main_task_id) === String(payload.main_task_id));
  if (!mainTask) throw new Error('ไม่พบงานหลักที่เลือก');

  // อัปโหลดภาพหน้างานก่อนขอล็อก เพื่อไม่ให้คนอื่นต้องรอ (ตั้งชื่อไฟล์ตามรหัสงานจริงหลังบันทึกเสร็จ)
  const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  let initPhotoFile = null;
  let initPhotoUrl = '';
  let initPhotoFileId = '';
  if (payload.initial_photo && payload.initial_photo.base64) {
    const folderInfo = ensureMainTaskFolder_(payload.main_task_id);
    const folder = DriveApp.getFolderById(folderInfo.id);
    const b64 = payload.initial_photo.base64.indexOf(',') > -1 ? payload.initial_photo.base64.split(',')[1] : payload.initial_photo.base64;
    const blob = Utilities.newBlob(Utilities.base64Decode(b64), payload.initial_photo.mimeType || 'image/jpeg', 'หน้างาน_' + tsCode + '.jpg');
    initPhotoFile = folder.createFile(blob);
    if (!folderInfo.shared) {
      try { initPhotoFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    }
    initPhotoFileId = initPhotoFile.getId();
    initPhotoUrl = initPhotoFile.getUrl();
  }

  let row, taskId, jobCode;
  acquireLockOrDiscardFiles_(15000, [initPhotoFile]);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.SUB_TASKS);
    const subTasks = getSheetObjects_(SHEETS.SUB_TASKS);

    const siblings = subTasks.filter(t => String(t.main_task_id) === String(payload.main_task_id));
    const maxSubNo = siblings.reduce((max, t) => Math.max(max, Number(t.sub_no) || 0), 0);
    const subNo = payload.sub_no ? Number(payload.sub_no) : maxSubNo + 1;

    const mtNum = String(payload.main_task_id).replace('MT-', '');
    taskId = 'T-' + mtNum + '-' + padZero_(subNo, 2) + '-' + String(Date.now()).slice(-3);
    const now = formatDateTime_(new Date());

    if (initPhotoFileId) {
      // บันทึกลง TaskLogs เป็นภาพก่อนดำเนินการด้วย
      ss.getSheetByName(SHEETS.TASK_LOGS).appendRow([
        'LOG-' + tsCode + '-INIT', taskId, payload.main_task_id, 'ก่อนดำเนินการ',
        payload.status || 'รอดำเนินการ', 'ภาพถ่ายหน้างานเริ่มต้น (มอบหมายงาน)',
        user.name, JSON.stringify([initPhotoFileId]), JSON.stringify([initPhotoUrl]), now
      ]);
    }

    ensureSubTasksExtraColumns_();
    jobCode = normalizeJobCode_(payload.job_code) || generateNextJobCode_();
    const scheduledVal = String(payload.scheduled_at || '').trim();
    const todayIsoLocal = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const isFutureAppt = Boolean(scheduledVal && scheduledVal.slice(0, 10) > todayIsoLocal);
    const initialStatus = payload.status
      ? (payload.status === 'รอดำเนินการ' && isFutureAppt ? 'นัดหมายล่วงหน้า' : payload.status)
      : (isFutureAppt ? 'นัดหมายล่วงหน้า' : 'รอดำเนินการ');
    const leadTypeVal = payload.notify_lead_type || (isFutureAppt ? '1D_AND_1H' : 'NONE');
    const vehiclePlateTag = String(payload.vehicle_plate || '').trim();
    const tripModeRaw = String(payload.trip_mode || '').trim().toUpperCase();
    const tripTag = tripModeRaw === 'SINGLE' ? '[🚗 งานวิ่งทั่วไป]' : (tripModeRaw === 'LOOP' ? '[🔁 งานวิ่งรอบ]' : '');
    const rawRemarks = String(payload.remarks || '').trim();
    const prefixTags = [
      (vehiclePlateTag && rawRemarks.indexOf(vehiclePlateTag) === -1) ? ('[🚚 ' + vehiclePlateTag + ']') : '',
      (tripTag && rawRemarks.indexOf(tripTag) === -1) ? tripTag : ''
    ].filter(Boolean).join(' ');
    const finalSubRemarks = prefixTags ? (prefixTags + ' ' + rawRemarks).trim() : rawRemarks;
    row = [
      taskId,
      payload.main_task_id,
      subNo,
      description,
      payload.assignee || '',
      payload.priority || 'ปกติ',
      initialStatus,
      Number(payload.progress) || 0,
      payload.due_date || '',
      finalSubRemarks,
      now,
      now,
      scheduledVal,
      leadTypeVal,
      false,
      false,
      false,
      0,
      initPhotoUrl,
      formatLocations_(payload.location || ''),
      false,
      jobCode,
      '',
      '',
      user.name || ''
    ];

    sheet.appendRow(row);
    invalidateStaffWorkloadCache_();
  } catch (err) {
    // บันทึกไม่สำเร็จ: ไม่ทิ้งรูปที่ไม่มีใบงานไว้ใน Drive
    discardDriveFiles_([initPhotoFile]);
    throw err;
  } finally {
    releaseScriptLock_();
  }

  if (initPhotoFile) {
    try { initPhotoFile.setName(taskId + '_หน้างาน_' + tsCode + '.jpg'); } catch (e) {}
  }

  const isEmergency = (row[5] === 'ด่วนมาก');
  sendNotification_({
    taskId: taskId,
    event: isEmergency ? '🚨 [เคสด่วนพิเศษ] มอบหมายงานใหม่' : 'มอบหมายงานใหม่ (New Job Ticket)',
    mainTaskTitle: mainTask.seq_no + '. ' + mainTask.title,
    taskDesc: row[3],
    jobCode: jobCode,
    location: row[19],
    dueDate: row[8],
    assignee: row[4] || 'ยังไม่ระบุผู้รับผิดชอบ',
    status: row[6],
    priority: row[5],
    scheduledAt: row[12],
    note: row[9],
    updatedBy: user.name,
    assignedBy: user.name || '',
    notifyCategory: 'NEW_JOB',
    includeAdmins: true,
    folderUrl: mainTask.drive_folder_url || '',
    photoFileId: initPhotoFileId,
    notifyAssigneeDirect: true
  });

  return { success: true, task_id: taskId, job_code: jobCode };
}

function updateSubTask(token, payload) {
  const user = requireAuth_(token, true);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  let oldRow, oldAssignee, oldStatus, newAssignee, newStatus, newScheduled, newMainTaskId, scheduleChanged, teamChanged;

  acquireScriptLock_(20000);
  try {
    const found = findRowById_(sheet, payload.task_id);
    if (!found) throw new Error('ไม่พบรายการงานที่ต้องการแก้ไข');
    oldRow = found.row;
    oldAssignee = oldRow[4];
    oldStatus = oldRow[6];
    const oldScheduled = oldRow[12] || '';
    const now = formatDateTime_(new Date());

    newAssignee = payload.assignee !== undefined ? payload.assignee : oldRow[4];
    newStatus = payload.status || oldRow[6];
    newScheduled = payload.scheduled_at !== undefined ? payload.scheduled_at : oldScheduled;
    const newLeadType = payload.notify_lead_type !== undefined ? payload.notify_lead_type : (oldRow[13] || 'NONE');

    const oldMainTaskId = oldRow[1];
    newMainTaskId = payload.main_task_id || oldMainTaskId;
    scheduleChanged = String(oldScheduled) !== String(newScheduled);
    const oldList = parseAssignees_(oldAssignee);
    const newList = parseAssignees_(newAssignee);
    teamChanged = (oldList.join(',') !== newList.join(','));
    const needExtraCols = (payload.job_code !== undefined) || (teamChanged && String(user.role || '').toUpperCase() === 'SUPERVISOR');
    if (needExtraCols) ensureSubTasksExtraColumns_();

    // Batch Write ทั้งแถวใน 1 คำสั่ง (แทนการเรียก setValue แยก 13-15 ครั้ง — เร็วขึ้น ~5 เท่า!)
    const targetLen = Math.max(oldRow.length, needExtraCols ? 25 : 20);
    const rowCopy = oldRow.slice();
    while (rowCopy.length < targetLen) rowCopy.push('');
    rowCopy[1] = newMainTaskId;
    rowCopy[2] = Number(payload.sub_no) || oldRow[2];
    rowCopy[3] = String(payload.description || '').trim() || oldRow[3];
    rowCopy[4] = newAssignee;
    rowCopy[5] = payload.priority || oldRow[5];
    rowCopy[6] = newStatus;
    rowCopy[7] = payload.progress !== undefined ? Number(payload.progress) : oldRow[7];
    rowCopy[8] = payload.due_date !== undefined ? payload.due_date : oldRow[8];
    rowCopy[9] = payload.remarks !== undefined ? payload.remarks : oldRow[9];
    rowCopy[11] = now;
    rowCopy[12] = newScheduled;
    rowCopy[13] = newLeadType;
    if (scheduleChanged) {
      rowCopy[14] = false;
      rowCopy[15] = false;
    }
    if (payload.location !== undefined) {
      rowCopy[19] = formatLocations_(payload.location || '');
    }
    if (payload.job_code !== undefined) {
      rowCopy[21] = normalizeJobCode_(payload.job_code);
    }
    if (teamChanged && String(user.role || '').toUpperCase() === 'SUPERVISOR') {
      rowCopy[24] = user.name || '';
    }
    sheet.getRange(found.rowIdx, 1, 1, rowCopy.length).setValues([rowCopy]);

    // หากมีการย้ายงานหลัก ให้อัปเดต main_task_id ในชีต TaskLogs ของงานนี้ด้วย
    if (String(oldMainTaskId) !== String(newMainTaskId)) {
      const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
      if (logSheet && logSheet.getLastRow() > 1) {
        const logData = logSheet.getDataRange().getValues();
        for (let j = 1; j < logData.length; j++) {
          if (String(logData[j][1]) === String(payload.task_id)) {
            logSheet.getRange(j + 1, 3).setValue(newMainTaskId);
          }
        }
      }
    }

    // ล้างแคชทุกครั้งที่มีการแก้ไขงานย่อยเพื่อให้ Dashboard & LINE เห็นข้อมูลล่าสุดทันที
    invalidateStaffWorkloadCache_();
  } finally {
    releaseScriptLock_();
  }

  const mainTask = getCachedActiveMainTasks_().find(m => m.main_task_id === newMainTaskId);
  const mtTitle = mainTask ? (mainTask.seq_no + '. ' + mainTask.title) : newMainTaskId;

  if (teamChanged) {
    notifyTeamChange_({
      taskId: payload.task_id,
      mainTaskId: newMainTaskId,
      mainTaskTitle: mtTitle,
      taskDesc: payload.description || oldRow[3],
      location: payload.location !== undefined ? formatLocations_(payload.location || '') : (oldRow[19] || ''),
      dueDate: payload.due_date !== undefined ? payload.due_date : (oldRow[8] || ''),
      status: newStatus,
      priority: payload.priority || oldRow[5],
      scheduledAt: newScheduled,
      note: payload.remarks || '',
      updatedBy: user.name,
      folderUrl: mainTask ? (mainTask.drive_folder_url || '') : '',
      oldAssignee: oldAssignee,
      newAssignee: newAssignee
    });
  }

  if (oldStatus !== newStatus || scheduleChanged) {
    let evTitle = 'แก้ไขข้อมูลงาน';
    if (newStatus === 'ยกเลิก') evTitle = '❌ แจ้งยกเลิกงานด่วน';
    else if (scheduleChanged) evTitle = '📅 แจ้งเลื่อนวัน-เวลานัดหมายงาน';

    sendNotification_({
      taskId: payload.task_id,
      event: evTitle,
      mainTaskTitle: mtTitle,
      taskDesc: payload.description || oldRow[3],
      jobCode: String(oldRow[21] || '').trim(),
      location: payload.location !== undefined ? String(payload.location || '').trim() : (oldRow[19] || ''),
      dueDate: payload.due_date !== undefined ? payload.due_date : (oldRow[8] || ''),
      assignee: newAssignee || 'ยังไม่ระบุ',
      status: newStatus,
      statusTag: newStatus,
      priority: payload.priority || oldRow[5],
      scheduledAt: newScheduled,
      note: payload.remarks || '',
      updatedBy: user.name,
      assignedBy: resolveTaskAssignerName_(oldRow, payload.task_id) || user.name,
      notifyCategory: 'PROGRESS',
      folderUrl: mainTask ? (mainTask.drive_folder_url || '') : '',
      notifyAssigneeDirect: true
    });
  }

  return { success: true };
}

/**
 * เรียกงานที่ปิดเสร็จสิ้นไปแล้วกลับมาแก้ไข (Rework / Claim) - เฉพาะแอดมิน
 */
function reopenTaskForRework(token, payload) {
  const user = requireAuth_(token, true);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
  const newStatus = 'กำลังดำเนินการ';
  let taskRow, newCount, newAssignee, newScheduled, reason;

  acquireScriptLock_(20000);
  try {
    const found = findRowById_(subSheet, payload.task_id);
    if (!found) throw new Error('ไม่พบรายการงานที่ต้องการเรียกกลับมาแก้');
    taskRow = found.row;
    const now = formatDateTime_(new Date());
    const oldCount = Number(taskRow[17]) || 0;
    newCount = oldCount + 1;
    newAssignee = payload.assignee !== undefined && payload.assignee !== '' ? payload.assignee : taskRow[4];
    newScheduled = payload.scheduled_at || taskRow[12] || '';
    reason = String(payload.reason || '').trim() || 'เรียกงานกลับมาแก้ไข (Rework)';

    const updated = taskRow.slice();
    while (updated.length < 18) updated.push('');
    updated[4] = newAssignee;
    updated[5] = payload.priority || 'ด่วน';
    updated[6] = newStatus;
    updated[7] = 20;
    updated[9] = '[งานแก้ครั้งที่ ' + newCount + '] ' + reason;
    updated[11] = now;
    updated[12] = newScheduled;
    updated[14] = false;
    updated[15] = false;
    updated[16] = false;
    updated[17] = newCount;
    subSheet.getRange(found.rowIdx, 1, 1, updated.length).setValues([updated]);

    const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
    logSheet.appendRow([
      'LOG-RW-' + tsCode,
      taskRow[0],
      taskRow[1],
      'แจ้งงานแก้ (Rework)',
      newStatus,
      'เรียกงานกลับมาแก้ครั้งที่ ' + newCount + ': ' + reason,
      user.name,
      '[]',
      '[]',
      now
    ]);
    invalidateStaffWorkloadCache_();
  } finally {
    releaseScriptLock_();
  }

  const mainTask = getSheetObjects_(SHEETS.MAIN_TASKS).find(m => m.main_task_id === taskRow[1]);
  sendNotification_({
    taskId: taskRow[0],
    event: '🔁 แจ้งเตือนงานแก้ / งานเคลม (Rework ครั้งที่ ' + newCount + ')',
    mainTaskTitle: mainTask ? (mainTask.seq_no + '. ' + mainTask.title) : taskRow[1],
    taskDesc: taskRow[3],
    jobCode: String(taskRow[21] || '').trim(),
    assignee: newAssignee || 'ยังไม่ระบุ',
    status: newStatus,
    priority: payload.priority || 'ด่วน',
    scheduledAt: newScheduled,
    note: reason,
    updatedBy: user.name,
    assignedBy: resolveTaskAssignerName_(taskRow, taskRow[0]) || user.name,
    notifyCategory: 'NEW_JOB',
    folderUrl: mainTask ? (mainTask.drive_folder_url || '') : '',
    notifyAssigneeDirect: true
  });

  return { success: true, rework_count: newCount };
}

function deleteSubTask(token, taskId) {
  requireAuth_(token, true);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.SUB_TASKS);
  acquireScriptLock_(20000);
  try {
    const found = findRowById_(sheet, taskId);
    if (!found) throw new Error('ไม่พบรายการงานที่ต้องการลบ');
    sheet.deleteRow(found.rowIdx);
    invalidateStaffWorkloadCache_();
    return { success: true };
  } finally {
    releaseScriptLock_();
  }
}

/**
 * ซ่อน / เลิกซ่อนรายการงานที่เสร็จสิ้นแล้ว (Admin และหัวหน้างาน)
 */
function setSubTaskHidden(token, taskId, isHidden) {
  requireAuth_(token, 'SUPERVISOR');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SUB_TASKS);

  acquireScriptLock_(20000);
  try {
    // ตรวจสอบว่ามีคอลัมน์ is_hidden แล้วหรือยัง (ถ้ายังไม่มีให้สร้างให้อัตโนมัติ)
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    let hiddenCol = headers.indexOf('is_hidden') + 1;
    if (hiddenCol === 0) {
      hiddenCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, hiddenCol).setValue('is_hidden').setBackground('#0f766e').setFontColor('#ffffff').setFontWeight('bold');
    }

    const found = findRowById_(sheet, taskId);
    if (!found) throw new Error('ไม่พบรายการงานที่ต้องการซ่อน/เลิกซ่อน');
    if (isHidden && String(found.row[6]) !== 'เสร็จสิ้น') {
      throw new Error('สามารถซ่อนได้เฉพาะงานที่มีสถานะ "เสร็จสิ้น" แล้วเท่านั้น');
    }
    sheet.getRange(found.rowIdx, hiddenCol).setValue(Boolean(isHidden));
    invalidateStaffWorkloadCache_();
    return { success: true, is_hidden: Boolean(isHidden) };
  } finally {
    releaseScriptLock_();
  }
}

// ============================================================================
// 7. TASK PROGRESS, STEP TRACKING & PHOTO UPLOAD (ADMIN + STAFF)
// ============================================================================
function getTaskLogs(token, taskId) {
  requireAuth_(token, false);
  const logs = getSheetObjects_(SHEETS.TASK_LOGS)
    .filter(l => String(l.task_id) === String(taskId))
    .map(l => {
      let fileIds = [];
      let urls = [];
      try { fileIds = l.image_file_ids ? JSON.parse(l.image_file_ids) : []; } catch (e) {}
      try { urls = l.image_urls ? JSON.parse(l.image_urls) : []; } catch (e) {}
      return {
        ...l,
        images: fileIds.map((id, idx) => ({
          fileId: id,
          viewUrl: urls[idx] || ('https://drive.google.com/file/d/' + id + '/view'),
          thumbUrl: 'https://drive.google.com/thumbnail?id=' + id + '&sz=w1000'
        }))
      };
    })
    .reverse(); // ใหม่สุดอยู่บน

  return { success: true, logs: logs };
}

function addTaskProgress(token, payload) {
  const user = requireAuth_(token, false);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
  const before = findRowById_(subSheet, payload.task_id);
  if (!before) throw new Error('ไม่พบรายการงานนี้ในระบบ');

  // อัปโหลดรูปก่อนขอล็อก เพื่อไม่ให้คนอื่นต้องรอระหว่างอัปโหลด
  // ตรวจสอบ/สร้างโฟลเดอร์ Google Drive ตามงานหลักอัตโนมัติ
  const folderInfo = ensureMainTaskFolder_(before.row[1]);
  const folder = DriveApp.getFolderById(folderInfo.id);

  // อัปโหลดรูปภาพทั้งหมดลงในโฟลเดอร์งานหลัก
  const uploadedFiles = [];
  const uploadedFileIds = [];
  const uploadedUrls = [];
  const images = Array.isArray(payload.images) ? payload.images : [];
  const timestampCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  const stepClean = String(payload.step_type || 'อัปเดต').replace(/[^\u0E00-\u0E7Fa-zA-Z0-9_-]/g, '');

  images.forEach((img, idx) => {
    if (!img || !img.base64) return;
    const base64Data = img.base64.indexOf(',') > -1 ? img.base64.split(',')[1] : img.base64;
    const mimeType = img.mimeType || 'image/jpeg';
    const ext = mimeType.indexOf('png') > -1 ? '.png' : '.jpg';
    const fileName = payload.task_id + '_' + stepClean + '_' + timestampCode + '_' + (idx + 1) + ext;

    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, fileName);
    const file = folder.createFile(blob);

    // โฟลเดอร์แม่ที่แชร์ไว้แล้วส่งสิทธิ์ต่อให้ไฟล์เอง จึงไม่ต้องแชร์ซ้ำทีละรูป
    if (!folderInfo.shared) {
      try {
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (shareErr) {
        // กรณีองค์กรจำกัดสิทธิ์แชร์สาธารณะ ให้ข้ามได้โดยไม่ทำให้การบันทึกพัง
      }
    }

    uploadedFiles.push(file);
    uploadedFileIds.push(file.getId());
    uploadedUrls.push(file.getUrl());
  });

  let taskRow, statusAfter, progress, logId, now;
  acquireLockOrDiscardFiles_(30000, uploadedFiles);
  try {
    // หาแถวใหม่หลังได้ล็อก เพราะระหว่างอัปโหลดอาจมีคนลบหรือแก้งาน
    const found = findRowById_(subSheet, payload.task_id);
    if (!found) throw new Error('ไม่พบรายการงานนี้ในระบบ');
    taskRow = found.row;
    const mainTaskId = taskRow[1];
    statusAfter = payload.status_after || taskRow[6];
    progress = payload.progress !== undefined ? Number(payload.progress) : Number(taskRow[7]);

    // ผู้ปฏิบัติงาน (STAFF) ไม่สามารถปิดงานเป็น "เสร็จสิ้น" เองได้ ต้องส่ง "รอตรวจรับ" ให้หัวหน้างาน/Admin ตรวจ
    if (user.role !== 'ADMIN' && user.role !== 'SUPERVISOR' && statusAfter === 'เสร็จสิ้น') {
      statusAfter = 'รอตรวจรับ';
    }
    if (statusAfter === 'เสร็จสิ้น') progress = 100;

    // บันทึกประวัติลงชีต TaskLogs
    now = formatDateTime_(new Date());
    logId = 'LOG-' + timestampCode + '-' + String(Math.floor(Math.random() * 900 + 100));

    logSheet.appendRow([
      logId,
      payload.task_id,
      mainTaskId,
      payload.step_type || 'ระหว่างดำเนินการ',
      statusAfter,
      payload.note || '',
      user.name,
      JSON.stringify(uploadedFileIds),
      JSON.stringify(uploadedUrls),
      now
    ]);

    // อัปเดตสถานะและ progress ในชีต SubTasks
    subSheet.getRange(found.rowIdx, 7, 1, 2).setValues([[statusAfter, progress]]);
    subSheet.getRange(found.rowIdx, 12).setValue(now);
    invalidateStaffWorkloadCache_();
  } catch (err) {
    // บันทึกไม่สำเร็จ: ย้ายรูปที่เพิ่งอัปโหลดลงถังขยะ เพื่อไม่ให้เหลือรูปซ้ำเมื่อกดส่งใหม่
    discardDriveFiles_(uploadedFiles);
    throw err;
  } finally {
    releaseScriptLock_();
  }

  notifyProjectSubTaskHook_(payload.task_id, statusAfter, user.name);

  // ส่งแจ้งเตือน Email / LINE OA ตามกฎการส่งแบบเจาะจงผู้รับ
  const isClosed = (statusAfter === 'เสร็จสิ้น' || payload.step_type === 'ตรวจรับงาน');
  const isWorking = (statusAfter === 'กำลังดำเนินการ');
  sendNotification_({
    taskId: payload.task_id,
    event: isClosed ? '✅ หัวหน้างานตรวจรับและปิดงานเรียบร้อย' : ('อัปเดตความคืบหน้า (' + (payload.step_type || 'อัปเดต') + ')'),
    mainTaskTitle: folderInfo.seqNo + '. ' + folderInfo.title,
    taskDesc: taskRow[3],
    jobCode: String(taskRow[21] || '').trim(),
    location: taskRow[19] || '',
    dueDate: taskRow[8] || '',
    assignee: taskRow[4] || user.name,
    status: statusAfter + ' (' + progress + '%)',
    statusTag: statusAfter,
    priority: taskRow[5],
    note: payload.note || '-',
    photoCount: uploadedFileIds.length,
    updatedBy: user.name,
    assignedBy: resolveTaskAssignerName_(taskRow, payload.task_id),
    notifyCategory: 'PROGRESS',
    folderUrl: folderInfo.url,
    photoFileId: uploadedFileIds.length ? uploadedFileIds[0] : '',
    notifyAssigneeDirect: isClosed || isWorking
  });

  return {
    success: true,
    log_id: logId,
    status_after: statusAfter,
    progress: progress,
    uploadedCount: uploadedFileIds.length,
    driveFolderUrl: folderInfo.url
  };
}

// ============================================================================
// 8. GOOGLE DRIVE AUTO-FOLDER HELPER
// ============================================================================
function ensureMainTaskFolder_(mainTaskId) {
  const cache = CacheService.getScriptCache();
  const cKey = 'PS_FLD_MT_' + String(mainTaskId || '').trim();
  try {
    const hit = cache.get(cKey);
    if (hit) return JSON.parse(hit);
  } catch (e) {}

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.MAIN_TASKS);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(mainTaskId)) {
      const seqNo = data[i][1];
      const title = data[i][2];
      let folderId = data[i][4];
      let folderUrl = data[i][5];

      if (folderId) {
        try {
          const existing = DriveApp.getFolderById(folderId);
          if (!existing.isTrashed()) {
            let sharedOk = false;
            try {
              existing.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
              sharedOk = true;
            } catch (se) {}
            const info = { id: folderId, url: folderUrl || existing.getUrl(), seqNo: seqNo, title: title, shared: sharedOk };
            try { cache.put(cKey, JSON.stringify(info), 21600); } catch (ce) {}
            return info;
          }
        } catch (e) {
          // โฟลเดอร์ถูกลบหรือเข้าถึงไม่ได้ จะสร้างใหม่ด้านล่าง
        }
      }

      const created = createDriveFolderForMainTask_(seqNo, title);
      sheet.getRange(i + 1, 5, 1, 2).setValues([[created.id, created.url]]);
      const info = { id: created.id, url: created.url, seqNo: seqNo, title: title, shared: Boolean(created.shared) };
      try { cache.put(cKey, JSON.stringify(info), 21600); } catch (ce) {}
      return info;
    }
  }
  throw new Error('ไม่พบรหัสงานหลัก: ' + mainTaskId);
}

function createDriveFolderForMainTask_(seqNo, title) {
  const folderName = formatFolderName_(seqNo, title);
  const cache = CacheService.getScriptCache();
  const cKey = 'PS_FLD_SUB_' + Utilities.base64EncodeWebSafe(Utilities.newBlob(folderName).getBytes()).slice(0, 80);
  try {
    const hit = cache.get(cKey);
    if (hit) return JSON.parse(hit);
  } catch (e) {}

  const settings = getSettingsMap_();
  let rootFolder = null;
  if (settings['ROOT_FOLDER_ID']) {
    try {
      rootFolder = DriveApp.getFolderById(settings['ROOT_FOLDER_ID']);
    } catch (e) {
      rootFolder = null;
    }
  }
  if (!rootFolder) {
    const folders = DriveApp.getFoldersByName(ROOT_FOLDER_NAME);
    rootFolder = folders.hasNext() ? folders.next() : DriveApp.createFolder(ROOT_FOLDER_NAME);
    setSettingValue_('ROOT_FOLDER_ID', rootFolder.getId());
    setSettingValue_('ROOT_FOLDER_URL', rootFolder.getUrl());
  }

  const existingSub = rootFolder.getFoldersByName(folderName);
  const targetFolder = existingSub.hasNext() ? existingSub.next() : rootFolder.createFolder(folderName);
  let sharedOk = false;
  try {
    targetFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    sharedOk = true;
  } catch (se) {}

  const info = {
    id: targetFolder.getId(),
    url: targetFolder.getUrl(),
    shared: sharedOk
  };
  try { cache.put(cKey, JSON.stringify(info), 21600); } catch (ce) {}
  return info;
}

function formatFolderName_(seqNo, title) {
  const cleanTitle = String(title || '').replace(/[\\/:*?"<>|]/g, '_').trim();
  return padZero_(seqNo, 2) + '_' + cleanTitle;
}

// ============================================================================
// 9. MANAGEMENT: STAFF & NOTIFICATION SETTINGS (ADMIN + SUPERVISOR)
// ============================================================================
function getAdminSettingsBundle(token) {
  requireAuth_(token, 'SUPERVISOR');
  const settings = getSettingsMap_();
  let legacyPlainPinCount = 0;
  const safeStaffList = getSheetObjects_(SHEETS.STAFF).map(s => {
    const rawPin = String(s.pin || '').trim();
    const isHashed = isHashedCredential_(rawPin);
    if (rawPin && !isHashed) legacyPlainPinCount++;
    const failSt = getLoginFailState_(s.staff_id);
    const isLocked = Boolean(failSt.lockedUntilMs && failSt.lockedUntilMs > Date.now());
    return {
      staff_id: s.staff_id,
      name: s.name,
      role: s.role,
      pin: '', // ไม่ส่งรหัสผ่านหรือ Hash กลับไปยังฝั่ง Browser
      has_pin: Boolean(rawPin),
      pin_hashed: isHashed,
      is_locked: isLocked,
      department: s.department,
      email: s.email,
      is_active: s.is_active,
      line_user_id: s.line_user_id,
      pay_type: s.pay_type
    };
  });
  return {
    success: true,
    staffList: safeStaffList,
    legacyPlainPinCount: legacyPlainPinCount,
    projectPluginInstalled: typeof ProjectService_isInstalled_ === 'function',
    fleetPluginInstalled: typeof FleetService_isInstalled_ === 'function',
    teams: getAllTeamsList_(),
    settings: settings,
    presetLocations: getPresetLocations_(settings),
    defaultPresetLocations: PRESET_LOCATIONS
  };
}

function getPresetLocations_(settingsMap) {
  try {
    const s = settingsMap || getSettingsMap_();
    const raw = String(s['PRESET_LOCATIONS'] || '').trim();
    if (!raw) return PRESET_LOCATIONS.slice();
    const seen = {};
    const out = [];
    raw.split(/[\r\n,，]+/).forEach(item => {
      const clean = String(item || '').trim();
      if (clean && !seen[clean]) {
        seen[clean] = true;
        out.push(clean);
      }
    });
    return out.length ? out : PRESET_LOCATIONS.slice();
  } catch (e) {
    return PRESET_LOCATIONS.slice();
  }
}

/**
 * นำเข้าชื่องานหลักชุดใหญ่จาก Template / Excel / CSV (ADMIN ONLY)
 * - replaceExisting: ปิดการใช้งานงานหลักชุดเดิมทั้งหมดก่อนนำเข้า (ไม่ลบประวัติเก่า)
 * - createDriveFolders: สร้างโฟลเดอร์ Google Drive ให้อัตโนมัติทุกข้อ
 */
function importMainTasksFromTemplate(token, payload) {
  requireAuth_(token, 'SUPERVISOR');
  const p = payload || {};
  const rawList = Array.isArray(p.titles) ? p.titles : String(p.rawText || '').split(/\r?\n/);
  const replaceExisting = Boolean(p.replaceExisting);
  const createFolders = p.createDriveFolders !== false;
  const dept = String(p.department || 'งานอาคารสถานที่').trim() || 'งานอาคารสถานที่';

  // ทำความสะอาดรายชื่อ + ตัดหัวตาราง CSV + ตัดเลขนำหน้า (เช่น "1. " หรือ "1,") + กันซ้ำ
  const headerWords = ['ชื่องานหลัก', 'งานหลัก', 'title', 'main_task', 'main_task_title', 'ลำดับ'];
  const cleanTitles = [];
  const seenTitle = {};
  rawList.forEach(line => {
    let txt = String(line || '').replace(/^\uFEFF/, '').trim();
    if (!txt) return;
    // กรณีวางหรืออัปโหลด CSV แบบ "1,งานซ่อมไฟฟ้า" ให้ดึงคอลัมน์ชื่องานหลัก
    if (/^\d+\s*[,;\t]\s*.+$/.test(txt)) {
      txt = txt.replace(/^\d+\s*[,;\t]\s*/, '').trim();
    } else if (/^\d+\.\s+.+$/.test(txt)) {
      txt = txt.replace(/^\d+\.\s+/, '').trim();
    }
    txt = txt.replace(/^["']|["']$/g, '').trim();
    if (!txt) return;
    if (headerWords.indexOf(txt.toLowerCase()) > -1) return;
    if (!seenTitle[txt]) {
      seenTitle[txt] = true;
      cleanTitles.push(txt);
    }
  });

  if (!cleanTitles.length) {
    throw new Error('ไม่พบรายชื่องานหลักที่จะนำเข้า กรุณากรอกหรือเลือกไฟล์อย่างน้อย 1 รายการ');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.MAIN_TASKS);
    const data = sheet.getDataRange().getValues();
    const now = formatDateTime_(new Date());

    let maxIdNum = 0;
    let maxSeqNo = 0;
    const activeTitleSet = {};

    for (let i = 1; i < data.length; i++) {
      const m = String(data[i][0] || '').match(/(\d+)$/);
      if (m) maxIdNum = Math.max(maxIdNum, Number(m[1]));
      if (replaceExisting) {
        if (isTrue_(data[i][6])) {
          sheet.getRange(i + 1, 7).setValue(false);
        }
      } else if (isTrue_(data[i][6])) {
        maxSeqNo = Math.max(maxSeqNo, Number(data[i][1]) || 0);
        activeTitleSet[String(data[i][2] || '').trim()] = true;
      }
    }

    let importedCount = 0;
    let folderCount = 0;
    let skippedCount = 0;
    const rowsToAppend = [];

    cleanTitles.forEach(title => {
      if (!replaceExisting && activeTitleSet[title]) {
        skippedCount++;
        return;
      }
      maxIdNum++;
      maxSeqNo++;
      const mtId = 'MT-' + padZero_(maxIdNum, 3);
      let fId = '';
      let fUrl = '';
      if (createFolders) {
        try {
          const cf = createDriveFolderForMainTask_(maxSeqNo, title);
          fId = cf.id || '';
          fUrl = cf.url || '';
          if (fId) folderCount++;
        } catch (e) {
          Logger.log('importMainTasks folder warn for ' + title + ': ' + e.message);
        }
      }
      rowsToAppend.push([mtId, maxSeqNo, title, dept, fId, fUrl, true, now]);
      importedCount++;
    });

    if (rowsToAppend.length > 0) {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rowsToAppend.length, 8).setValues(rowsToAppend);
    }

    invalidateStaffWorkloadCache_();
    return {
      success: true,
      importedCount: importedCount,
      folderCount: folderCount,
      skippedCount: skippedCount,
      replacedExisting: replaceExisting
    };
  } finally {
    lock.releaseLock();
  }
}

function ensureTeamsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ensureSheet_(ss, SHEETS.TEAMS, [
    'team_id', 'name', 'members', 'is_active', 'created_at'
  ], '#0f766e');
}

function getAllTeamsList_() {
  ensureTeamsSheet_();
  return getSheetObjects_(SHEETS.TEAMS).map(t => ({
    team_id: t.team_id,
    name: String(t.name || '').trim(),
    members: parseAssignees_(t.members),
    members_text: formatAssignees_(parseAssignees_(t.members)),
    is_active: isTrue_(t.is_active),
    created_at: t.created_at || ''
  }));
}

function getActiveTeamsList_() {
  if (_REQ_MEMO_.activeTeams) return _REQ_MEMO_.activeTeams;
  try {
    if (typeof CacheService !== 'undefined') {
      const hit = CacheService.getScriptCache().get('TEAMS_ACTIVE_V1');
      if (hit) {
        const parsed = JSON.parse(hit);
        _REQ_MEMO_.activeTeams = parsed;
        return parsed;
      }
    }
  } catch (e) {}
  let list = [];
  try {
    list = getAllTeamsList_().filter(t => t.is_active && t.name);
  } catch (e) {
    list = [];
  }
  _REQ_MEMO_.activeTeams = list;
  try {
    if (typeof CacheService !== 'undefined') {
      CacheService.getScriptCache().put('TEAMS_ACTIVE_V1', JSON.stringify(list), 600);
    }
  } catch (e) {}
  return list;
}

function saveTeamPreset(token, payload) {
  requireAuth_(token, 'SUPERVISOR');
  const sheet = ensureTeamsSheet_();
  const data = sheet.getDataRange().getValues();
  const name = String(payload.name || '').trim();
  const membersList = Array.isArray(payload.members) ? parseAssignees_(payload.members.join(',')) : parseAssignees_(payload.members);
  if (!name) throw new Error('กรุณาระบุชื่อทีมช่าง');
  if (!membersList.length) throw new Error('กรุณาเลือกสมาชิกในทีมอย่างน้อย 1 คน');
  const membersStr = formatAssignees_(membersList);
  const now = formatDateTime_(new Date());

  if (payload.team_id) {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(payload.team_id)) {
        sheet.getRange(i + 1, 2).setValue(name);
        sheet.getRange(i + 1, 3).setValue(membersStr);
        sheet.getRange(i + 1, 4).setValue(payload.is_active !== false);
        invalidateStaffWorkloadCache_();
        return { success: true, team_id: payload.team_id };
      }
    }
  }

  let maxNum = 0;
  for (let i = 1; i < data.length; i++) {
    const m = String(data[i][0] || '').match(/(\d+)$/);
    if (m) maxNum = Math.max(maxNum, Number(m[1]));
  }
  const newId = 'TM-' + padZero_(maxNum + 1, 3);
  sheet.appendRow([newId, name, membersStr, true, now]);
  invalidateStaffWorkloadCache_();
  return { success: true, team_id: newId };
}

function deleteTeamPreset(token, teamId) {
  requireAuth_(token, 'SUPERVISOR');
  const sheet = ensureTeamsSheet_();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(teamId)) {
      sheet.deleteRow(i + 1);
      invalidateStaffWorkloadCache_();
      return { success: true };
    }
  }
  throw new Error('ไม่พบทีมที่ต้องการลบ');
}

function deleteStaffMember(token, staffId) {
  const user = requireAuth_(token, 'SUPERVISOR');
  if (String(user.staff_id) === String(staffId)) {
    throw new Error('ไม่สามารถลบบัญชีที่กำลังเข้าสู่ระบบอยู่ได้');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.STAFF);
  const data = sheet.getDataRange().getValues();

  // ตรวจสอบว่าต้องเหลือ Admin ที่ใช้งานอยู่อย่างน้อย 1 คน
  let targetRow = -1;
  let targetRole = '';
  let activeAdminCount = 0;
  for (let i = 1; i < data.length; i++) {
    const role = String(data[i][2]).toUpperCase();
    const active = isTrue_(data[i][6]);
    if (role === 'ADMIN' && active) activeAdminCount++;
    if (String(data[i][0]) === String(staffId)) {
      targetRow = i + 1;
      targetRole = role;
    }
  }

  if (targetRow === -1) throw new Error('ไม่พบรายชื่อที่ต้องการลบ');
  if (targetRole === 'ADMIN' && String(user.role || '').toUpperCase() !== 'ADMIN') {
    throw new Error('FORBIDDEN: เฉพาะ Admin เท่านั้นที่สามารถลบบัญชีระดับ Admin ได้');
  }
  if (targetRole === 'ADMIN' && activeAdminCount <= 1) {
    throw new Error('ไม่สามารถลบ Admin คนสุดท้ายในระบบได้');
  }

  sheet.deleteRow(targetRow);
  invalidateStaffWorkloadCache_();
  return { success: true };
}

function saveStaffMember(token, payload) {
  const actor = requireAuth_(token, 'SUPERVISOR');
  const actorIsAdmin = String(actor.role || '').toUpperCase() === 'ADMIN';
  const sheet = ensureStaffPayTypeColumn_();
  const data = sheet.getDataRange().getValues();

  const name = String(payload.name || '').trim();
  const pin = String(payload.pin || '').trim();
  const role = String(payload.role || 'STAFF').toUpperCase();
  const payType = normalizePayType_(payload.pay_type);
  if (!name) throw new Error('กรุณาระบุชื่อผู้ใช้งาน');
  if (role === 'ADMIN' && !actorIsAdmin) {
    throw new Error('FORBIDDEN: เฉพาะ Admin เท่านั้นที่สามารถกำหนดหรือแก้ไขบัญชีระดับ Admin ได้');
  }

  if (payload.staff_id) {
    if (pin && (pin.length < 4 || pin.length > 32)) {
      throw new Error('กรุณากำหนดรหัสผ่าน / PIN ความยาว 4–32 ตัวอักษร');
    }
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(payload.staff_id)) {
        const existingRole = String(data[i][2] || '').toUpperCase();
        const oldName = String(data[i][1] || '').trim();
        if (existingRole === 'ADMIN' && !actorIsAdmin) {
          throw new Error('FORBIDDEN: เฉพาะ Admin เท่านั้นที่สามารถแก้ไขข้อมูลบัญชีระดับ Admin ได้');
        }
        sheet.getRange(i + 1, 2).setValue(name);
        sheet.getRange(i + 1, 3).setValue(role);
        if (pin) {
          sheet.getRange(i + 1, 4).setNumberFormat('@').setValue(hashCredential_(pin));
          clearLoginFailState_(payload.staff_id);
        }
        sheet.getRange(i + 1, 5).setValue(payload.department || 'งานอาคารสถานที่');
        sheet.getRange(i + 1, 6).setValue(payload.email || '');
        const isAct = payload.is_active !== false;
        const lineUid = String(payload.line_user_id || '').trim();
        sheet.getRange(i + 1, 7).setValue(isAct);
        sheet.getRange(i + 1, 8).setNumberFormat('@').setValue(lineUid);
        sheet.getRange(i + 1, 9).setValue(payType);
        let cascadeStats = null;
        if (oldName && oldName !== name && payload.cascade_rename !== false) {
          try { cascadeStats = renameStaffReferencesAcrossSheets_(oldName, name); } catch (ce) { Logger.log('Cascade rename warn: ' + ce.message); }
        }
        invalidateStaffWorkloadCache_();
        if (lineUid) { try { syncUserRichMenu_(lineUid, isAct ? role : 'INACTIVE'); } catch (e) {} }
        if (typeof BridgeService_autoSyncSingleStaff_ === 'function') { try { BridgeService_autoSyncSingleStaff_(payload.staff_id); } catch (e) {} }
        return { success: true, cascadeStats: cascadeStats };
      }
    }
  }

  if (!pin || pin.length < 4 || pin.length > 32) {
    throw new Error('กรุณากำหนดรหัสผ่าน / PIN ความยาว 4–32 ตัวอักษร');
  }
  const hashedPin = hashCredential_(pin);

  let maxNum = 0;
  for (let i = 1; i < data.length; i++) {
    const m = String(data[i][0] || '').match(/(\d+)$/);
    if (m) maxNum = Math.max(maxNum, Number(m[1]));
  }
  const newId = 'STF-' + padZero_(maxNum + 1, 3);
  const newRow = sheet.getLastRow() + 1;
  const newLineUid = String(payload.line_user_id || '').trim();
  sheet.getRange(newRow, 1, 1, 9).setValues([[
    newId, name, role, hashedPin, payload.department || 'งานอาคารสถานที่',
    payload.email || '', true, newLineUid, payType
  ]]);
  sheet.getRange(newRow, 4).setNumberFormat('@').setValue(hashedPin);
  sheet.getRange(newRow, 8).setNumberFormat('@').setValue(newLineUid);
  invalidateStaffWorkloadCache_();
  if (newLineUid) { try { syncUserRichMenu_(newLineUid, role); } catch (e) {} }
  if (typeof BridgeService_autoSyncSingleStaff_ === 'function') { try { BridgeService_autoSyncSingleStaff_(newId); } catch (e) {} }
  return { success: true, staff_id: newId };
}

/**
 * อัปเดตชื่อช่างเดิม -> ชื่อใหม่ across ทุกชีตประวัติ (Batch update เฉพาะชีตที่มีการเปลี่ยนแปลง — 0 ms ต่อการใช้งานประจำวัน!)
 */
function renameStaffReferencesAcrossSheets_(oldName, newName) {
  const from = String(oldName || '').trim();
  const to = String(newName || '').trim();
  if (!from || !to || from === to) return { totalUpdated: 0, bySheet: {} };

  acquireScriptLock_(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const fromLower = from.toLowerCase();
    const stats = { totalUpdated: 0, bySheet: {} };

    const replaceExact = raw => {
      const s = String(raw || '').trim();
      return (s && s.toLowerCase() === fromLower) ? to : raw;
    };
    const replaceList = raw => {
      const s = String(raw || '').trim();
      if (!s) return raw;
      const parts = parseAssignees_(s);
      let hit = false;
      const mapped = parts.map(p => {
        if (String(p || '').trim().toLowerCase() === fromLower) { hit = true; return to; }
        return p;
      });
      if (!hit) return raw;
      return formatAssignees_(mapped);
    };

    const sheetSpecs = [
      { name: SHEETS.SUB_TASKS, cols: [{ h: 'assignee', mode: 'list' }, { h: 'assigned_by', mode: 'exact' }, { h: 'plan_submitted_by', mode: 'exact' }] },
      { name: SHEETS.TASK_LOGS, cols: [{ h: 'updated_by', mode: 'exact' }] },
      { name: SHEETS.ATTENDANCE, cols: [{ h: 'staff_name', mode: 'exact' }, { h: 'ot_approved_by', mode: 'exact' }] },
      { name: SHEETS.ROUTINE_TEMPLATES, cols: [{ h: 'assignee', mode: 'list' }] },
      { name: SHEETS.ROUTINE_LOGS, cols: [{ h: 'staff_name', mode: 'exact' }] },
      { name: SHEETS.TEAMS, cols: [{ h: 'members', mode: 'list' }] },
      { name: 'Vehicles', cols: [{ h: 'default_driver', mode: 'exact' }] },
      { name: 'FuelLogs', cols: [{ h: 'driver_name', mode: 'exact' }] },
      { name: 'ProjectSteps', cols: [{ h: 'assignees', mode: 'list' }] }
    ];

    sheetSpecs.forEach(spec => {
      const sh = ss.getSheetByName(spec.name);
      if (!sh || sh.getLastRow() <= 1) return;
      const vals = sh.getDataRange().getValues();
      const hdr = vals[0].map(x => String(x || '').trim());
      const colPlans = spec.cols
        .map(c => ({ idx: hdr.indexOf(c.h), mode: c.mode }))
        .filter(c => c.idx > -1);
      if (!colPlans.length) return;

      let changedCells = 0;
      for (let r = 1; r < vals.length; r++) {
        for (let k = 0; k < colPlans.length; k++) {
          const ci = colPlans[k].idx;
          const before = vals[r][ci];
          if (!before) continue;
          const after = colPlans[k].mode === 'list' ? replaceList(before) : replaceExact(before);
          if (after !== before) {
            vals[r][ci] = after;
            changedCells++;
          }
        }
      }
      if (changedCells > 0) {
        sh.getRange(1, 1, vals.length, vals[0].length).setValues(vals);
        stats.bySheet[spec.name] = changedCells;
        stats.totalUpdated += changedCells;
        delete _REQ_MEMO_['SH_' + spec.name];
        delete _REQ_MEMO_['RAW_' + spec.name];
      }
    });
    return stats;
  } finally {
    releaseScriptLock_();
  }
}

/** Web App RPC: ดึงรายชื่อเดิมที่ปรากฏในประวัติงาน/ลงเวลาแต่ไม่มีในรายชื่อทีมงานปัจจุบัน (เพื่อรวมชื่อเก่า -> ชื่อใหม่) */
function getHistoricalStaffNames(token) {
  requireAuth_(token, 'SUPERVISOR');
  const currentSet = {};
  getSheetObjects_(SHEETS.STAFF).forEach(s => {
    const nm = String(s.name || '').trim();
    if (nm) currentSet[nm.toLowerCase()] = true;
  });
  const legacyMap = {};
  const addLegacy = (rawName, source) => {
    const clean = String(rawName || '').trim();
    if (!clean || currentSet[clean.toLowerCase()]) return;
    if (!legacyMap[clean]) legacyMap[clean] = { name: clean, count: 0, sources: {} };
    legacyMap[clean].count++;
    legacyMap[clean].sources[source] = true;
  };
  getSheetObjects_(SHEETS.SUB_TASKS).forEach(t => {
    parseAssignees_(t.assignee || '').forEach(n => addLegacy(n, 'ใบงาน'));
  });
  getSheetObjects_(SHEETS.ATTENDANCE).forEach(a => addLegacy(a.staff_name, 'ลงเวลา'));
  getSheetObjects_(SHEETS.TASK_LOGS).forEach(l => addLegacy(l.updated_by, 'บันทึกงาน'));

  const items = Object.keys(legacyMap).map(k => ({
    name: legacyMap[k].name,
    count: legacyMap[k].count,
    sources: Object.keys(legacyMap[k].sources).join(', ')
  })).sort((a, b) => b.count - a.count || a.name.localeCompare(b.name));
  return { success: true, legacyNames: items };
}

/** Web App RPC: รวมชื่อเก่าเข้ากับชื่อพนักงานปัจจุบัน across ทุกชีตประวัติ */
function mergeStaffHistoricalName(token, oldName, newName) {
  requireAuth_(token, 'SUPERVISOR');
  const from = String(oldName || '').trim();
  const to = String(newName || '').trim();
  if (!from || !to) throw new Error('กรุณาระบุชื่อเดิมและชื่อใหม่ให้ครบถ้วน');
  if (from === to) throw new Error('ชื่อเดิมและชื่อใหม่เหมือนกันอยู่แล้ว');
  acquireScriptLock_(20000);
  try {
    const stats = renameStaffReferencesAcrossSheets_(from, to);
    invalidateStaffWorkloadCache_();
    return { success: true, oldName: from, newName: to, totalUpdated: stats.totalUpdated, bySheet: stats.bySheet };
  } finally {
    releaseScriptLock_();
  }
}

function saveSystemSettings(token, payload) {
  requireAuth_(token, 'SUPERVISOR');
  const allowedKeys = [
    'ORG_NAME', 'CODE_PREFIX', 'EMAIL_ENABLED', 'EMAIL_RECIPIENTS',
    'LINE_ENABLED', 'LINE_CHANNEL_TOKEN', 'LINE_GROUP_ID', 'WEB_APP_URL', 'LINE_LIFF_ID',
    'LINE_LOGIN_CHANNEL_ID', 'PHOTO_STAMP_LIFF_ID',
    'PLAN_AUTO_APPROVE_TIME', 'ROUTINE_SUMMARY_TIME', 'PRESET_LOCATIONS',
    'WEEKLY_REPORT_ENABLED', 'WEEKLY_REPORT_DAY', 'WEEKLY_REPORT_TIME', 'WEEKLY_REPORT_RECIPIENTS',
    'WORK_START_TIME', 'WORK_END_TIME', 'LUNCH_START_TIME', 'LUNCH_END_TIME',
    'WORKPLACE_LAT', 'WORKPLACE_LNG', 'WORKPLACE_RADIUS_M',
    'GEMINI_OCR_ENABLED', 'GEMINI_API_KEY', 'GEMINI_MODEL',
    'WEB_LOGIN_ADMIN_ONLY', 'SECURITY_NOTIFY_ADMIN_LOGIN', 'SECURITY_ENABLE_LINE_OTP',
    'ENABLE_PROJECTS', 'ENABLE_FLEET',
    'NOTIFY_ADMIN_ATTENDANCE',
    'REDFLAG_REMINDER_ENABLED', 'REDFLAG_REMINDER_TIMES',
    'TECHSTOCK_BRIDGE_ENABLED', 'TECHSTOCK_BRIDGE_URL', 'TECHSTOCK_BRIDGE_SECRET'
  ];
  const updates = {};
  allowedKeys.forEach(key => {
    if (payload[key] !== undefined) {
      updates[key] = String(payload[key]);
    }
  });
  setSettingValuesBatch_(updates);
  invalidateStaffWorkloadCache_();
  return { success: true };
}

function testNotificationChannel(token, channel) {
  const user = requireAuth_(token, 'SUPERVISOR');
  const settings = getSettingsMap_();

  if (channel === 'EMAIL') {
    const recipients = String(settings['EMAIL_RECIPIENTS'] || '').trim();
    if (!recipients) throw new Error('กรุณาระบุอีเมลผู้รับแจ้งเตือนและกดบันทึกก่อนทดสอบ');
    const orgTitle = settings['ORG_NAME'] || 'ระบบติดตามงาน';
    MailApp.sendEmail({
      to: recipients,
      subject: '[ทดสอบ] ' + orgTitle,
      htmlBody: '<p>ทดสอบการแจ้งเตือนทางอีเมลจากระบบ <b>' + escapeHtml_(orgTitle) + '</b> สำเร็จ!<br>ทดสอบโดย: ' + escapeHtml_(user.name) + '</p>'
    });
    return { success: true, message: 'ส่งอีเมลทดสอบไปยัง ' + recipients + ' เรียบร้อยแล้ว' };
  }

  if (channel === 'LINE') {
    const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
    const groupId = String(settings['LINE_GROUP_ID'] || '').trim();
    if (!channelToken || !groupId) throw new Error('กรุณาระบุ LINE Channel Access Token และ Group ID แล้วกดบันทึกก่อนทดสอบ');
    sendLinePush_(channelToken, groupId, [{
      type: 'text',
      text: '✅ ทดสอบการแจ้งเตือน LINE OA สำเร็จ!\nระบบ: ' + (settings['ORG_NAME'] || 'งานอาคารสถานที่') + '\nทดสอบโดย: ' + user.name
    }]);
    return { success: true, message: 'ส่งข้อความทดสอบไปยัง LINE OA เรียบร้อยแล้ว' };
  }

  if (channel === 'GEMINI') {
    const apiKey = String(settings['GEMINI_API_KEY'] || '').trim();
    const model = String(settings['GEMINI_MODEL'] || 'gemini-3.5-flash-lite').trim();
    if (!apiKey) throw new Error('กรุณากรอก Gemini API Key และกดบันทึกก่อนทดสอบ');
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent?key=' + encodeURIComponent(apiKey);
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      payload: JSON.stringify({
        contents: [{ parts: [{ text: 'ตอบสั้นๆ ว่า OK' }] }]
      })
    });
    const code = res.getResponseCode();
    if (code < 200 || code >= 300) {
      throw new Error('Gemini API Error (' + code + '): ' + res.getContentText().slice(0, 300));
    }
    return { success: true, message: 'เชื่อมต่อ Gemini OCR (' + model + ') สำเร็จพร้อมใช้งาน!' };
  }

  throw new Error('ไม่รองรับช่องทางแจ้งเตือนนี้');
}

// ============================================================================
// 10. NOTIFICATION ENGINE (EMAIL & TELEGRAM)
// ============================================================================
function isLinePushActive_(settings) {
  const s = settings || getSettingsMap_();
  const token = String(s['LINE_CHANNEL_TOKEN'] || '').trim();
  if (!token) return false;
  // หากกรอก LINE Channel Access Token แล้ว ให้ส่งแจ้งเตือนได้ทันที (เว้นแต่ตั้งใจกดปิดเป็น OFF)
  return String(s['LINE_ENABLED'] || '').trim().toUpperCase() !== 'OFF';
}

function isValidLineTargetId_(id) {
  return /^[CUR][0-9a-fA-F]{10,}$/.test(String(id || '').trim());
}

/**
 * ตรวจสอบว่าสถานะในกลุ่ม "ความก้าวหน้างาน" นี้ต้องแจ้งเตือน Admin หรือไม่
 * แจ้งทุกขั้นตอนสำคัญ: กำลังทำงาน, เสร็จแล้วคับ (รอตรวจรับ), รออะไหล่, ติดปัญหา (รอตัดสินใจ), ปิดงาน, ยกเลิกงาน
 */
function shouldNotifyAdminForProgress_(statusTag, statusStr) {
  const combined = (String(statusTag || '') + ' ' + String(statusStr || '')).trim();
  return combined.includes('กำลังทำงาน') ||
    combined.includes('กำลังดำเนินการ') ||
    combined.includes('เสร็จแล้วคับ') ||
    combined.includes('รอตรวจรับ') ||
    combined.includes('รออะไหล่') ||
    combined.includes('ติดปัญหา') ||
    combined.includes('รอตัดสินใจ') ||
    combined.includes('ยกเลิก');
}

/**
 * หาชื่อหัวหน้างานที่มอบหมายงานนั้น (จากคอลัมน์ assigned_by -> plan_submitted_by -> TaskLogs แรกสุดที่เป็นหัวหน้างาน)
 */
function resolveTaskAssignerName_(taskRow, taskId) {
  if (taskRow) {
    const colAssignedBy = String(taskRow[24] || '').trim();
    if (colAssignedBy) return colAssignedBy;
    const colPlanBy = String(taskRow[22] || '').trim();
    if (colPlanBy) return colPlanBy;
  }
  if (!taskId) return '';
  try {
    const supNames = {};
    getSheetObjects_(SHEETS.STAFF).forEach(s => {
      if (isTrue_(s.is_active) && String(s.role || '').trim().toUpperCase() === 'SUPERVISOR') {
        supNames[String(s.name || '').trim()] = true;
      }
    });
    const logs = getSheetObjects_(SHEETS.TASK_LOGS);
    for (let i = 0; i < logs.length; i++) {
      if (String(logs[i].task_id) === String(taskId)) {
        const by = String(logs[i].updated_by || '').trim();
        if (supNames[by]) return by;
      }
    }
  } catch (e) {}
  return '';
}

/**
 * หา LINE User ID ของผู้รับแจ้งเตือนการมาทำงาน (หัวหน้างานที่มอบหมายงาน + Admin เมื่อเปิด NOTIFY_ADMIN_ATTENDANCE=TRUE)
 */
function resolveAttendanceSupervisorIds_(staffName) {
  const activeStaff = getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active) && isValidLineTargetId_(s.line_user_id));
  const supByName = {};
  const allSupIds = [];
  const adminIds = [];
  activeStaff.forEach(s => {
    const r = String(s.role || '').trim().toUpperCase();
    const uid = String(s.line_user_id).trim();
    if (r === 'SUPERVISOR') {
      supByName[String(s.name || '').trim()] = uid;
      allSupIds.push(uid);
    } else if (r === 'ADMIN') {
      adminIds.push(uid);
    }
  });
  const notifyAdminAtt = String(getSettingsMap_()['NOTIFY_ADMIN_ATTENDANCE'] || 'FALSE').trim().toUpperCase() === 'TRUE';

  const resultSet = new Set();
  if (notifyAdminAtt) {
    adminIds.forEach(uid => resultSet.add(uid));
  }

  if (allSupIds.length) {
    const matchedOpen = new Set();
    const matchedAny = new Set();
    const cleanStaff = String(staffName || '').trim();
    if (cleanStaff) {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
      const activeMain = getActiveMainTaskIdMap_();
      if (subSheet && subSheet.getLastRow() > 1) {
        const data = subSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
          const r = data[i];
          if (!activeMain[String(r[1] || '').trim()]) continue;
          if (!isAssignedTo_(r[4], cleanStaff)) continue;
          const assigner = String(r[24] || r[22] || '').trim();
          if (assigner && supByName[assigner]) {
            matchedAny.add(supByName[assigner]);
            const st = String(r[6] || '').trim();
            if (st !== 'เสร็จสิ้น' && st !== 'ยกเลิก') {
              matchedOpen.add(supByName[assigner]);
            }
          }
        }
      }
    }
    const supPicked = matchedOpen.size > 0
      ? Array.from(matchedOpen)
      : (matchedAny.size > 0 ? Array.from(matchedAny) : (allSupIds.length === 1 ? allSupIds : []));
    supPicked.forEach(uid => resultSet.add(uid));
  }
  return Array.from(resultSet);
}

function sendNotification_(info) {
  const report = { sentCount: 0, targetCount: 0, errors: [], skippedReason: '' };
  try {
    const settings = getSettingsMap_();
    const orgName = settings['ORG_NAME'] || 'งานอาคารสถานที่';

    // 1) EMAIL (แยก try/catch ไม่ให้กระทบการส่ง LINE หาก Email มีปัญหา)
    if (isTrue_(settings['EMAIL_ENABLED']) && settings['EMAIL_RECIPIENTS']) {
      try {
        const subject = '[' + orgName + '] ' + info.event + ' - ' + info.mainTaskTitle;
        const htmlBody = `
          <div style="font-family: sans-serif; line-height: 1.6; color: #1e293b;">
            <h3 style="color: #1e3a8a; margin-bottom: 8px;">📌 ${escapeHtml_(info.event)}</h3>
            <table style="border-collapse: collapse; width: 100%; max-width: 600px;">
              <tr><td style="padding: 6px 0; color: #64748b; width: 130px;">งานหลัก:</td><td><b>${escapeHtml_(info.mainTaskTitle)}</b></td></tr>
              <tr><td style="padding: 6px 0; color: #64748b;">รายการงาน:</td><td>${escapeHtml_(info.taskDesc)}</td></tr>
              <tr><td style="padding: 6px 0; color: #64748b;">ผู้รับผิดชอบ:</td><td>${escapeHtml_(info.assignee)}</td></tr>
              <tr><td style="padding: 6px 0; color: #64748b;">สถานะ:</td><td><b>${escapeHtml_(info.status)}</b></td></tr>
              <tr><td style="padding: 6px 0; color: #64748b;">หมายเหตุ/บันทึก:</td><td>${escapeHtml_(info.note || '-')}</td></tr>
              ${info.photoCount ? `<tr><td style="padding: 6px 0; color: #64748b;">แนบภาพ:</td><td>${info.photoCount} รูป</td></tr>` : ''}
              <tr><td style="padding: 6px 0; color: #64748b;">ผู้บันทึก:</td><td>${escapeHtml_(info.updatedBy)}</td></tr>
            </table>
            ${info.folderUrl ? `<p style="margin-top: 12px;"><a href="${info.folderUrl}" style="background:#1e3a8a;color:#fff;padding:8px 14px;border-radius:6px;text-decoration:none;">📁 เปิดโฟลเดอร์รูปภาพงานหลัก</a></p>` : ''}
          </div>
        `;
        MailApp.sendEmail({
          to: settings['EMAIL_RECIPIENTS'],
          subject: subject,
          htmlBody: htmlBody
        });
      } catch (mailErr) {
        Logger.log('Email notification warning: ' + mailErr.message);
      }
    }

    // 2) LINE OA — ระบบคัดกรองผู้รับแบบเจาะจงตามกฎ (ลดการแจ้งเตือนรบกวน Admin และหัวหน้างานคนอื่น)
    const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
    if (!channelToken) {
      report.skippedReason = 'NO_TOKEN';
      return report;
    }
    if (!info.forceLine && !isLinePushActive_(settings)) {
      report.skippedReason = 'LINE_DISABLED';
      return report;
    }

    const category = String(info.notifyCategory || 'PROGRESS').trim().toUpperCase();
    const isFinance = Boolean(info.isFinance || category === 'FINANCE');
    const psLiffId = String(settings['PHOTO_STAMP_LIFF_ID'] || '').trim();
    const cleanTaskId = String(info.taskId || '').trim();

    // สร้างปุ่มลัดบน Flex Card แยกตามสิทธิ์ผู้รับโดยอัตโนมัติ:
    // - ช่าง (STAFF): การ์ดเปิดงานใหม่ -> ปุ่ม "🔧 เริ่มงาน", การ์ดกำลังทำงาน -> ปุ่ม "☑️ ทำเสร็จแล้วครับ"
    // - หัวหน้างาน / Admin: การ์ดเสร็จแล้วคับ -> ปุ่ม "✅ ตรวจรับงาน" (ปิดงาน 100%), การ์ดการเงิน -> ปุ่มอนุมัติ/โอนเงิน
    let staffQuickAction = info.staffQuickAction || null;
    let managerQuickAction = info.managerQuickAction || info.adminQuickAction || null;
    if (!isFinance && psLiffId && cleanTaskId) {
      const liffBase = 'https://liff.line.me/' + encodeURIComponent(psLiffId);
      const stHint = (String(info.statusTag || '') + ' ' + String(info.status || '')).trim();
      const isNewJobCard = (category === 'NEW_JOB' || category === 'ADVANCE_PLAN') &&
        !stHint.includes('เสร็จสิ้น') && !stHint.includes('ยกเลิก');
      const isWorkingCard = (category === 'PROGRESS') &&
        (stHint.includes('กำลังทำงาน') || stHint.includes('กำลังดำเนินการ'));
      const isDoneReviewCard = (category === 'PROGRESS') &&
        (stHint.includes('เสร็จแล้วคับ') || stHint.includes('รอตรวจรับ'));

      if (!staffQuickAction && isNewJobCard) {
        staffQuickAction = {
          label: '🔧 เริ่มงาน',
          uri: liffBase + '?tab=PROGRESS&status=' + encodeURIComponent('กำลังทำงาน') + '&taskId=' + encodeURIComponent(cleanTaskId),
          color: '#0284c7'
        };
      } else if (!staffQuickAction && isWorkingCard) {
        staffQuickAction = {
          label: '☑️ ทำเสร็จแล้วครับ',
          uri: liffBase + '?tab=PROGRESS&status=' + encodeURIComponent('เสร็จแล้วคับ') + '&taskId=' + encodeURIComponent(cleanTaskId),
          color: '#10b981'
        };
      }

      if (!managerQuickAction && isDoneReviewCard) {
        managerQuickAction = {
          label: '✅ ตรวจรับงาน',
          uri: liffBase + '?tab=PROGRESS&status=' + encodeURIComponent('ปิดงาน') + '&taskId=' + encodeURIComponent(cleanTaskId),
          color: '#15803d'
        };
      }
    } else if (isFinance && psLiffId) {
      const liffBase = 'https://liff.line.me/' + encodeURIComponent(psLiffId);
      const finHint = (String(info.statusTag || '') + ' ' + String(info.status || '')).trim();
      const hasTask = Boolean(cleanTaskId && cleanTaskId !== 'FINANCE');
      const taskQ = hasTask ? ('&taskId=' + encodeURIComponent(cleanTaskId)) : '';
      const requesterName = String(info.updatedBy || info.assignee || '').trim();
      const targetQ = (!hasTask && requesterName) ? ('&target=' + encodeURIComponent(requesterName)) : '';

      const isReqTransfer = Boolean(info.isTransferRequest || finHint.includes('โอนเงินมาหน่อย'));
      const isTransferDone = !isReqTransfer && finHint.includes('โอนเงินเรียบร้อย');
      const isReqBuy = !isReqTransfer && !isTransferDone && finHint.includes('ขอซื้ออะไหล่');
      const isApprovedBuy = !isReqBuy && !isReqTransfer && !isTransferDone && (finHint.includes('อนุมัติให้ซื้อ') || finHint.includes('อนุมัติซื้อ'));

      if (!managerQuickAction && isReqBuy) {
        managerQuickAction = {
          label: '✅ อนุมัติซื้อ / เติมน้ำมัน',
          uri: liffBase + '?tab=FINANCE&finTag=' + encodeURIComponent('อนุมัติให้ซื้อของ/เติมน้ำมัน') + taskQ + targetQ,
          color: '#5b21b6'
        };
      } else if (!managerQuickAction && isReqTransfer) {
        managerQuickAction = {
          label: '🏦 แนบสลิปโอนเงินเรียบร้อย',
          uri: liffBase + '?tab=FINANCE&finTag=' + encodeURIComponent('โอนเงินเรียบร้อย') + taskQ + targetQ,
          color: '#10b981'
        };
      }

      if (!staffQuickAction && isApprovedBuy) {
        staffQuickAction = {
          label: '💸 โอนเงินมาหน่อย (ส่งมิเตอร์/QR)',
          uri: liffBase + '?tab=FINANCE&finTag=' + encodeURIComponent('โอนเงินมาหน่อย') + taskQ,
          color: '#b45309'
        };
      } else if (!staffQuickAction && isTransferDone) {
        staffQuickAction = {
          label: '📦 รับของ / แนบใบเสร็จแล้ว',
          uri: liffBase + '?tab=FINANCE&finTag=' + encodeURIComponent('รับของเรียบร้อย') + taskQ,
          color: '#15803d'
        };
      }
    }

    const baseFlexParams = {
      title: '📌 ' + (info.event || 'อัปเดตงาน'),
      mainTaskTitle: info.mainTaskTitle || '-',
      taskDesc: info.taskDesc || '-',
      jobCode: info.jobCode || '',
      location: info.location || '',
      dueDate: info.dueDate || '',
      scheduledAt: info.scheduledAt || '',
      assignee: info.assignee || 'ยังไม่ระบุ',
      status: info.status || 'รอดำเนินการ',
      statusTag: info.statusTag || '',
      note: info.note || '',
      photoCount: info.photoCount || 0,
      updatedBy: info.updatedBy || '',
      folderUrl: info.folderUrl || '',
      isFinance: isFinance,
      isTransferRequest: Boolean(info.isTransferRequest),
      largeJobCode: Boolean(info.largeJobCode)
    };
    const flexCard = buildStatusResponseFlex_(baseFlexParams);
    const managerFlexCard = managerQuickAction
      ? buildStatusResponseFlex_(Object.assign({}, baseFlexParams, { quickAction: managerQuickAction }))
      : flexCard;
    const staffFlexCard = staffQuickAction
      ? buildStatusResponseFlex_(Object.assign({}, baseFlexParams, { quickAction: staffQuickAction }))
      : flexCard;

    // รองรับส่งหลายรูปพร้อมกันใน 1 Push (สูงสุด 3 รูป + 1 Flex = 4 Objects นับเป็น 1 โควตา LINE!)
    const rawPhotoIds = Array.isArray(info.photoFileIds) && info.photoFileIds.length
      ? info.photoFileIds
      : (info.photoFileId ? [info.photoFileId] : []);
    const uniquePhotoIds = Array.from(new Set(rawPhotoIds.map(x => String(x || '').trim()).filter(Boolean))).slice(0, 3);
    const imageObjs = uniquePhotoIds.map(fid => ({
      type: 'image',
      originalContentUrl: 'https://drive.google.com/thumbnail?id=' + fid + '&sz=w1200',
      previewImageUrl: 'https://drive.google.com/thumbnail?id=' + fid + '&sz=w400'
    }));
    const messages = [flexCard].concat(imageObjs);
    const managerMessages = [managerFlexCard].concat(imageObjs);
    const staffMessages = [staffFlexCard].concat(imageObjs);

    const plainFallbackText =
      '📌 ' + (info.event || 'อัปเดตงาน') + '\n' +
      (info.jobCode ? '🏷️ รหัสงาน: ' + info.jobCode + '\n' : '') +
      '📂 งานหลัก: ' + (info.mainTaskTitle || '-') + '\n' +
      '📝 รายการ: ' + (info.taskDesc || '-') + '\n' +
      (info.location ? '📍 สถานที่: ' + info.location + '\n' : '') +
      '👷 ผู้รับผิดชอบ: ' + formatAssigneesDisplay_(info.assignee) + '\n' +
      '📊 สถานะ: ' + (info.status || 'รอดำเนินการ') +
      (info.dueDate ? '\n📅 กำหนดเสร็จ: ' + formatDueDateThai_(info.dueDate) : '') +
      (info.updatedBy ? '\n👤 ผู้บันทึก: ' + info.updatedBy : '') +
      (info.folderUrl ? '\n📁 โฟลเดอร์รูป: ' + info.folderUrl : '');

    const targetIds = new Set();
    const activeStaff = getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active) && isValidLineTargetId_(s.line_user_id));
    const adminStaff = activeStaff.filter(s => String(s.role || '').trim().toUpperCase() === 'ADMIN');
    const supStaff = activeStaff.filter(s => String(s.role || '').trim().toUpperCase() === 'SUPERVISOR');

    // A) ผู้กดส่ง / ผู้ขอเบิก (ถ้าส่งมาจาก LIFF ที่ไม่มี replyToken)
    if (info.actorLineUserId && isValidLineTargetId_(info.actorLineUserId)) {
      targetIds.add(String(info.actorLineUserId).trim());
    }

    // B) ช่างผู้รับผิดชอบ (กรณีเปิดงานใหม่ / ปิดงาน / อนุมัติ / โอนเงิน / อัปเดตทีม)
    if (info.notifyAssigneeDirect && info.assignee) {
      const assigneeNames = parseAssignees_(info.assignee);
      assigneeNames.forEach(aName => {
        const cleanA = String(aName || '').trim();
        const staffMatch = activeStaff.find(s => String(s.name || '').trim() === cleanA);
        if (staffMatch) targetIds.add(String(staffMatch.line_user_id).trim());
      });
    }

    // C) กฎการส่งหา Admin:
    // - FINANCE: ส่ง Admin ทุกครั้ง
    // - ATTENDANCE: ห้ามส่ง Admin
    // - PROGRESS: ส่ง Admin ทุกขั้นตอนสำคัญ (กำลังทำงาน, เสร็จแล้วคับ/รอตรวจรับ, รออะไหล่, ติดปัญหา, ยกเลิกงาน)
    // - NEW_JOB / ADVANCE_PLAN / เคสด่วนพิเศษที่ระบุ includeAdmins: ส่ง Admin
    let notifyAdmins = false;
    if (category === 'FINANCE') {
      notifyAdmins = true;
    } else if (category === 'ATTENDANCE') {
      notifyAdmins = false;
    } else if (category === 'PROGRESS') {
      notifyAdmins = shouldNotifyAdminForProgress_(info.statusTag, info.status);
    } else if (category === 'NEW_JOB' || category === 'ADVANCE_PLAN' || info.includeAdmins === true) {
      notifyAdmins = true;
    }
    if (notifyAdmins) {
      adminStaff.forEach(s => targetIds.add(String(s.line_user_id).trim()));
    }

    // D) กฎการส่งหาหัวหน้างาน:
    // - หากมีชื่อหัวหน้างานผู้มอบหมายตรงกัน -> ส่งให้หัวหน้างานคนนั้น
    // - หากเปิดงานโดย Admin, ช่างเปิดเอง, ไม่พบชื่อหัวหน้างานใน assigned_by หรือเป็นการเบิกเงิน/ขอซื้อทั่วไป -> แจ้งหัวหน้างานที่ใช้งานอยู่ทุกคนด้วย
    const assignerName = String(info.assignedBy || '').trim();
    const shouldCheckSupervisor =
      category === 'PROGRESS' ||
      category === 'NEW_JOB' ||
      category === 'ADVANCE_PLAN' ||
      category === 'FINANCE';

    if (shouldCheckSupervisor && supStaff.length > 0) {
      const matchedSup = assignerName
        ? supStaff.find(s => String(s.name || '').trim() === assignerName)
        : null;
      if (matchedSup) {
        targetIds.add(String(matchedSup.line_user_id).trim());
      } else {
        supStaff.forEach(s => targetIds.add(String(s.line_user_id).trim()));
      }
    }

    // กรณีระบบยังไม่ได้ผูก LINE User ID รายบุคคลเลย (targetIds ว่าง) จึงค่อย fallback ไปกลุ่มกลาง (ยกเว้น Attendance)
    if (targetIds.size === 0 && category !== 'ATTENDANCE') {
      const rawGroupId = String(settings['LINE_GROUP_ID'] || '').trim();
      if (isValidLineTargetId_(rawGroupId)) targetIds.add(rawGroupId);
    }

    const adminIdSet = {};
    const managerIdSet = {};
    const staffIdSet = {};
    activeStaff.forEach(s => {
      const uid = String(s.line_user_id || '').trim();
      const r = String(s.role || '').trim().toUpperCase();
      if (!uid) return;
      if (r === 'ADMIN') { adminIdSet[uid] = true; managerIdSet[uid] = true; }
      else if (r === 'SUPERVISOR') managerIdSet[uid] = true;
      else staffIdSet[uid] = true;
    });

    const actorUidClean = String(info.actorLineUserId || '').trim();
    const finStatusHint = (String(info.statusTag || '') + ' ' + String(info.status || '')).trim();
    const isFinanceSelfRequest = Boolean(isFinance && (info.isTransferRequest || finStatusHint.includes('ขอซื้ออะไหล่') || finStatusHint.includes('โอนเงินมาหน่อย')));

    const pushItems = Array.from(targetIds).map(toId => {
      const isPrivateUser = /^U[0-9a-fA-F]{10,}$/.test(toId);
      const blockSelfApproveBtn = Boolean(isFinanceSelfRequest && actorUidClean && toId === actorUidClean && !adminIdSet[toId]);
      const useManagerMsgs = Boolean(managerQuickAction && managerIdSet[toId] && !blockSelfApproveBtn);
      const useStaffMsgs = Boolean(!managerIdSet[toId] && staffQuickAction && (staffIdSet[toId] || isPrivateUser));
      return {
        toId: toId,
        messages: useManagerMsgs ? managerMessages : (useStaffMsgs ? staffMessages : messages),
        fallbackCard: useManagerMsgs ? managerFlexCard : (useStaffMsgs ? staffFlexCard : flexCard),
        plainText: plainFallbackText.slice(0, 4500)
      };
    });
    sendLinePushParallel_(channelToken, pushItems, report);
  } catch (err) {
    Logger.log('Notification error (non-blocking): ' + err.message);
    report.errors.push(String(err.message || err).slice(0, 140));
  }
  return report;
}

/**
 * ส่ง LINE Push หาผู้รับหลายคนพร้อมกันแบบ Parallel (UrlFetchApp.fetchAll)
 * ลดเวลาส่ง 4 คนจาก ~3-4 วินาทีเหลือ ~0.5 วินาที พร้อม 3-Tier Fallback เฉพาะรายที่ล้มเหลว
 */
function sendLinePushParallel_(channelToken, items, report) {
  const list = items || [];
  report.targetCount = list.length;
  if (typeof report.sentCount !== 'number' || isNaN(report.sentCount)) report.sentCount = 0;
  if (!Array.isArray(report.errors)) report.errors = [];
  if (!channelToken || !list.length) return report;

  const reqs = list.map(it => ({
    url: 'https://api.line.me/v2/bot/message/push',
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + channelToken },
    payload: JSON.stringify({ to: it.toId, messages: it.messages }),
    muteHttpExceptions: true
  }));

  let responses = [];
  try {
    responses = UrlFetchApp.fetchAll(reqs);
  } catch (batchErr) {
    Logger.log('sendLinePushParallel_ batch fallback: ' + batchErr.message);
    list.forEach(it => {
      try {
        sendLinePush_(channelToken, it.toId, it.messages);
        report.sentCount++;
      } catch (e) {
        if (report.errors.length < 3) report.errors.push(String(e.message || e).slice(0, 140));
      }
    });
    return report;
  }

  for (let i = 0; i < responses.length; i++) {
    const res = responses[i];
    const it = list[i];
    const code = res.getResponseCode();
    if (code < 300) {
      report.sentCount++;
      continue;
    }
    const errText = 'LINE Push HTTP ' + code + ': ' + String(res.getContentText() || '').slice(0, 120);
    Logger.log('LINE Push parallel failed for ' + it.toId + ': ' + errText);
    // กรณีโควตาเต็ม (HTTP 429) ไม่ต้องยิงซ้ำให้เสียเวลาเพิ่ม
    if (code === 429) {
      if (report.errors.length < 3) report.errors.push(errText);
      continue;
    }
    let recovered = false;
    if (it.fallbackCard && it.messages && it.messages.length > 1) {
      try {
        sendLinePush_(channelToken, it.toId, [it.fallbackCard]);
        report.sentCount++;
        recovered = true;
      } catch (e2) {}
    }
    if (!recovered && it.plainText) {
      try {
        sendLinePush_(channelToken, it.toId, [{ type: 'text', text: it.plainText }]);
        report.sentCount++;
        recovered = true;
      } catch (e3) {
        if (report.errors.length < 3) report.errors.push(String(e3.message || errText).slice(0, 140));
      }
    } else if (!recovered) {
      if (report.errors.length < 3) report.errors.push(errText);
    }
  }
  return report;
}

// ============================================================================
// 11. UTILITY HELPERS
// ============================================================================
function ensureSheet_(ss, name, headers, headerBg) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setBackground(headerBg).setFontColor('#ffffff').setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else {
    // อัปเกรดคอลัมน์ใหม่ให้อัตโนมัติหากชีตเดิมมีคอลัมน์ไม่ครบ (ขยาย MaxColumns ก่อนเสมอป้องกัน Out of bounds!)
    const lastCol = Math.max(1, sheet.getLastColumn());
    const existingHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    headers.forEach(h => {
      if (existingHeaders.indexOf(h) === -1) {
        const nextCol = sheet.getLastColumn() + 1;
        if (typeof sheet.getMaxColumns === 'function' && nextCol > sheet.getMaxColumns()) {
          sheet.insertColumnsAfter(sheet.getMaxColumns(), nextCol - sheet.getMaxColumns());
        }
        sheet.getRange(1, nextCol).setValue(h).setBackground(headerBg).setFontColor('#ffffff').setFontWeight('bold');
        existingHeaders.push(h);
      }
    });
  }
  return sheet;
}

function getSheetObjects_(sheetName) {
  const memoKey = 'SH_' + sheetName;
  if (_REQ_MEMO_[memoKey]) return _REQ_MEMO_[memoKey];
  const data = getSheetValues_(sheetName);
  if (data.length <= 1) {
    _REQ_MEMO_[memoKey] = [];
    return [];
  }
  const headers = data[0];
  const result = [];
  for (let i = 1; i < data.length; i++) {
    const obj = {};
    let hasValue = false;
    headers.forEach((h, idx) => {
      let val = data[i][idx];
      if (val instanceof Date) {
        val = formatDateTime_(val);
      }
      if (val !== '' && val !== null && val !== undefined) hasValue = true;
      obj[h] = val;
    });
    if (hasValue) result.push(obj);
  }
  _REQ_MEMO_[memoKey] = result;
  return result;
}

/**
 * อ่านเฉพาะแถวท้ายสุดของชีต (เช่น Attendance วันนี้ หรือ TaskLogs ย้อนหลัง 7 วัน)
 * เพื่อไม่ต้องดึงประวัติหลายหมื่นแถวในคำสั่ง LINE ที่ต้องการความเร็วสูง
 */
function getSheetTailObjects_(sheetName, maxDataRows) {
  const n = Math.max(1, Number(maxDataRows) || 300);
  const fullMemo = _REQ_MEMO_['SH_' + sheetName];
  if (fullMemo) return fullMemo.length > n ? fullMemo.slice(-n) : fullMemo;

  const tailKey = 'TAIL_' + sheetName + '_' + n;
  if (_REQ_MEMO_[tailKey]) return _REQ_MEMO_[tailKey];

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss ? ss.getSheetByName(sheetName) : null;
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol <= 0) {
    _REQ_MEMO_[tailKey] = [];
    return [];
  }

  const totalDataRows = lastRow - 1;
  if (totalDataRows <= n) {
    return getSheetObjects_(sheetName);
  }

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const startRow = lastRow - n + 1;
  const rows = sheet.getRange(startRow, 1, n, lastCol).getValues();
  const result = [];
  for (let i = 0; i < rows.length; i++) {
    const obj = {};
    let hasValue = false;
    for (let idx = 0; idx < headers.length; idx++) {
      let val = rows[i][idx];
      if (val instanceof Date) val = formatDateTime_(val);
      if (val !== '' && val !== null && val !== undefined) hasValue = true;
      obj[headers[idx]] = val;
    }
    if (hasValue) result.push(obj);
  }
  _REQ_MEMO_[tailKey] = result;
  return result;
}

const TIME_SETTING_KEYS_ = {
  PLAN_AUTO_APPROVE_TIME: true,
  ROUTINE_SUMMARY_TIME: true,
  WEEKLY_REPORT_TIME: true,
  WORK_START_TIME: true,
  WORK_END_TIME: true,
  LUNCH_START_TIME: true,
  LUNCH_END_TIME: true
};

/**
 * แปลงค่าเวลาจากชีต Settings ให้เป็นข้อความ 'HH:mm' เสมอ
 * แก้ปัญหา Google Sheets แปลง '08:00' / '18:00' เป็น Date 1899-12-30 อัตโนมัติ จนช่อง <input type="time"> แสดงเป็น --:--
 */
function normalizeSettingTimeHHmm_(rawVal, displayVal) {
  const parseStr = (txt) => {
    const s = String(txt || '').trim();
    if (!s) return '';
    // 1) รูปแบบ 24 ชม. เช่น 8:00, 08:00, 18:00:00
    let m = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
    if (m) {
      const hh = Number(m[1]), mm = Number(m[2]);
      if (hh >= 0 && hh <= 23 && mm >= 0 && mm <= 59) return padZero_(hh, 2) + ':' + padZero_(mm, 2);
    }
    // 2) รูปแบบ 12 ชม. AM/PM เช่น 6:00:00 PM, 12:00 AM
    m = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)$/i);
    if (m) {
      let hh = Number(m[1]);
      const mm = Number(m[2]);
      const ap = m[3].toUpperCase();
      if (hh >= 1 && hh <= 12 && mm >= 0 && mm <= 59) {
        if (ap === 'PM' && hh < 12) hh += 12;
        if (ap === 'AM' && hh === 12) hh = 0;
        return padZero_(hh, 2) + ':' + padZero_(mm, 2);
      }
    }
    // 3) รูปแบบ DateTime เช่น 1899-12-30 18:00:00 หรือ 30/12/1899 6:00:00 PM
    m = s.match(/(?:^|\s)(\d{1,2}):(\d{2})(?::\d{2})?(?:\s*(AM|PM))?$/i);
    if (m) {
      let hh = Number(m[1]);
      const mm = Number(m[2]);
      const ap = m[3] ? m[3].toUpperCase() : '';
      if (ap) {
        if (hh >= 1 && hh <= 12 && mm >= 0 && mm <= 59) {
          if (ap === 'PM' && hh < 12) hh += 12;
          if (ap === 'AM' && hh === 12) hh = 0;
          return padZero_(hh, 2) + ':' + padZero_(mm, 2);
        }
      } else if (hh >= 0 && hh <= 23 && mm >= 0 && mm <= 59) {
        return padZero_(hh, 2) + ':' + padZero_(mm, 2);
      }
    }
    return '';
  };

  // อ่านจาก DisplayValue ก่อนเสมอ (ได้เวลาตามหน้าปัด Google Sheets จริง ไม่ติด LMT offset +06:42 ของปี 1899!)
  const fromDisp = parseStr(displayVal);
  if (fromDisp) return fromDisp;

  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    try {
      return Utilities.formatDate(rawVal, Session.getScriptTimeZone(), 'HH:mm');
    } catch (e) {}
  }
  return parseStr(rawVal);
}

function getSettingsMap_() {
  if (_REQ_MEMO_.settings) return _REQ_MEMO_.settings;
  try {
    if (typeof CacheService !== 'undefined') {
      const hit = CacheService.getScriptCache().get('PS_SETTINGS_V1');
      if (hit) {
        const parsed = JSON.parse(hit);
        _REQ_MEMO_.settings = parsed;
        return parsed;
      }
    }
  } catch (e) {}

  const map = {};
  let loadedDirect = false;
  try {
    if (typeof SpreadsheetApp !== 'undefined') {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss && ss.getSheetByName(SHEETS.SETTINGS);
      if (sheet && sheet.getLastRow() > 1) {
        const range = sheet.getDataRange();
        const vals = range.getValues();
        const disp = range.getDisplayValues();
        for (let i = 1; i < vals.length; i++) {
          const k = String(vals[i][0] || '').trim();
          if (!k) continue;
          const rawV = vals[i][1];
          const dispV = (disp[i] && disp[i][1] !== undefined) ? disp[i][1] : '';
          if (TIME_SETTING_KEYS_[k]) {
            map[k] = normalizeSettingTimeHHmm_(rawV, dispV);
          } else if (rawV instanceof Date) {
            map[k] = formatDateTime_(rawV);
          } else {
            map[k] = (rawV === null || rawV === undefined) ? '' : rawV;
          }
        }
        loadedDirect = true;
      }
    }
  } catch (e) {}

  if (!loadedDirect) {
    const rows = getSheetObjects_(SHEETS.SETTINGS);
    rows.forEach(r => {
      const k = String(r.key || '').trim();
      if (!k) return;
      map[k] = TIME_SETTING_KEYS_[k] ? normalizeSettingTimeHHmm_(r.value, '') : r.value;
    });
  }

  _REQ_MEMO_.settings = map;
  try {
    if (typeof CacheService !== 'undefined') {
      CacheService.getScriptCache().put('PS_SETTINGS_V1', JSON.stringify(map), 300);
    }
  } catch (e) {}
  return map;
}

function getCachedStaffList_() {
  if (_REQ_MEMO_.staffList) return _REQ_MEMO_.staffList;
  try {
    if (typeof CacheService !== 'undefined') {
      const hit = CacheService.getScriptCache().get('STAFF_LIST_CACHE_V1');
      if (hit) {
        const parsed = JSON.parse(hit);
        _REQ_MEMO_.staffList = parsed;
        return parsed;
      }
    }
  } catch (e) {}
  const list = getSheetObjects_(SHEETS.STAFF);
  _REQ_MEMO_.staffList = list;
  try {
    if (typeof CacheService !== 'undefined') {
      CacheService.getScriptCache().put('STAFF_LIST_CACHE_V1', JSON.stringify(list), 600);
    }
  } catch (e) {}
  return list;
}

function getCachedActiveMainTasks_() {
  if (_REQ_MEMO_.activeMainTasks) return _REQ_MEMO_.activeMainTasks;
  try {
    if (typeof CacheService !== 'undefined') {
      const hit = CacheService.getScriptCache().get('MAIN_TASKS_CACHE_V1');
      if (hit) {
        const parsed = JSON.parse(hit);
        _REQ_MEMO_.activeMainTasks = parsed;
        return parsed;
      }
    }
  } catch (e) {}
  const list = getSheetObjects_(SHEETS.MAIN_TASKS).filter(m => isTrue_(m.is_active));
  _REQ_MEMO_.activeMainTasks = list;
  try {
    if (typeof CacheService !== 'undefined') {
      CacheService.getScriptCache().put('MAIN_TASKS_CACHE_V1', JSON.stringify(list), 600);
    }
  } catch (e) {}
  return list;
}

/**
 * แคชงานที่ยังไม่ปิดพร้อมนับจำนวนรูปภาพ (_photoCount) ไว้ในหน่วยความจำ 20 นาที (Trigger สร้างใหม่ทุก 15 นาที)
 * ช่วยให้การกดเมนูค้นหางานใน LINE (งานของฉัน / งานด่วน / เกินกำหนด / ชื่อช่าง) ตอบกลับใน < 15ms โดยไม่ต้องอ่านชีตสด!
 */
function getFastOpenTasksForLine_(forceRebuild) {
  if (!forceRebuild) {
    if (_REQ_MEMO_.lineOpenTasks) return _REQ_MEMO_.lineOpenTasks;
    const hit = getLargeCache_('LINE_OPEN_TASKS_V2');
    if (hit) {
      _REQ_MEMO_.lineOpenTasks = hit;
      return hit;
    }
  }

  const activeMainMap = {};
  getCachedActiveMainTasks_().forEach(m => { activeMainMap[String(m.main_task_id)] = true; });

  const openList = getSheetObjects_(SHEETS.SUB_TASKS)
    .filter(t => Boolean(activeMainMap[String(t.main_task_id)]))
    .filter(t => {
      const st = String(t.status || '').trim();
      return st !== 'เสร็จสิ้น' && st !== 'ยกเลิก';
    });

  const photoMap = {};
  const openIdMap = {};
  openList.forEach(t => {
    const tid = String(t.task_id || '');
    openIdMap[tid] = true;
    photoMap[tid] = String(t.initial_photo_url || '').trim() ? 1 : 0;
  });

  if (openList.length > 0) {
    try {
      if (typeof SpreadsheetApp !== 'undefined') {
        const rows = getSheetValues_(SHEETS.TASK_LOGS);
        if (rows.length > 1) {
          for (let i = 1; i < rows.length; i++) {
            const tid = String(rows[i][1] || '').trim();
            if (!openIdMap[tid]) continue;
            const rawIds = rows[i][7];
            const rawUrls = rows[i][8];
            if (rawIds) {
              try { const a = JSON.parse(rawIds); if (Array.isArray(a)) { photoMap[tid] += a.filter(Boolean).length; continue; } } catch (e) {}
            }
            if (rawUrls) {
              try { const b = JSON.parse(rawUrls); if (Array.isArray(b)) photoMap[tid] += b.filter(Boolean).length; } catch (e) {}
            }
          }
        }
      } else {
        getSheetObjects_(SHEETS.TASK_LOGS).forEach(l => {
          const tid = String(l.task_id || '').trim();
          if (openIdMap[tid]) photoMap[tid] = (photoMap[tid] || 0) + wrCountLogImages_(l);
        });
      }
    } catch (e) {}
  }

  const compact = openList.map(t => ({
    task_id: String(t.task_id || ''),
    main_task_id: String(t.main_task_id || ''),
    job_code: String(t.job_code || '').trim(),
    description: String(t.description || ''),
    assignee: String(t.assignee || ''),
    priority: String(t.priority || 'ปกติ'),
    status: String(t.status || 'รอดำเนินการ'),
    due_date: t.due_date ? String(t.due_date).slice(0, 10) : '',
    scheduled_at: t.scheduled_at ? String(t.scheduled_at).slice(0, 16) : '',
    location: String(t.location || ''),
    remarks: String(t.remarks || ''),
    _photoCount: photoMap[String(t.task_id || '')] || 0
  }));

  _REQ_MEMO_.lineOpenTasks = compact;
  putLargeCache_('LINE_OPEN_TASKS_V2', compact, WARM_CACHE_TTL_SECONDS);
  return compact;
}

function seedSettingsIfMissing_(pairs) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SETTINGS);
  const existing = getSettingsMap_();
  const toAdd = [];
  pairs.forEach(p => {
    if (existing[p[0]] === undefined) {
      toAdd.push([String(p[0] || ''), (p[1] === null || p[1] === undefined) ? '' : String(p[1]), String(p[2] || '')]);
    }
  });
  if (toAdd.length > 0) {
    // ตั้งฟอร์แมตคอลัมน์ค่า (B) เป็นข้อความก่อนเขียน ป้องกัน Sheets แปลง '08:00' / '18:00' เป็น Date 1899
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, toAdd.length, 3).setNumberFormat('@').setValues(toAdd);
    delete _REQ_MEMO_.settings;
    try { if (typeof CacheService !== 'undefined') CacheService.getScriptCache().remove('PS_SETTINGS_V1'); } catch (e) {}
  }
}

function setSettingValuesBatch_(updatesMap) {
  if (!updatesMap || typeof updatesMap !== 'object') return;
  const keys = Object.keys(updatesMap);
  if (!keys.length) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SETTINGS);
  const data = sheet.getDataRange().getValues();
  const remaining = {};
  keys.forEach(k => {
    const v = updatesMap[k];
    remaining[k] = (v === null || v === undefined) ? '' : String(v);
  });

  if (data.length > 1) {
    const colB = [];
    let changedExisting = false;
    for (let i = 1; i < data.length; i++) {
      const k = String(data[i][0]);
      if (Object.prototype.hasOwnProperty.call(remaining, k)) {
        colB.push([remaining[k]]);
        delete remaining[k];
        changedExisting = true;
      } else {
        const cur = data[i][1];
        colB.push([cur instanceof Date ? formatDateTime_(cur) : (cur === null || cur === undefined ? '' : String(cur))]);
      }
    }
    if (changedExisting) {
      const rng = sheet.getRange(2, 2, colB.length, 1);
      rng.setNumberFormat('@');
      rng.setValues(colB);
    }
  }

  const toAppend = Object.keys(remaining).map(k => [String(k), remaining[k], '']);
  if (toAppend.length > 0) {
    const newRow = sheet.getLastRow() + 1;
    sheet.getRange(newRow, 1, toAppend.length, 3).setNumberFormat('@').setValues(toAppend);
  }
  delete _REQ_MEMO_.settings;
  try { if (typeof CacheService !== 'undefined') CacheService.getScriptCache().remove('PS_SETTINGS_V1'); } catch (e) {}
}

function setSettingValue_(key, value) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SETTINGS);
  const data = sheet.getDataRange().getValues();
  const strVal = (value === null || value === undefined) ? '' : String(value);
  let updated = false;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(key)) {
      // บังคับเก็บเป็นข้อความ (@) ก่อน setValue เพื่อไม่ให้เวลา (เช่น 08:00, 18:00) หรือเลขนำหน้า 0 ถูก Sheets แปลงเพี้ยน
      const cell = sheet.getRange(i + 1, 2);
      cell.setNumberFormat('@');
      cell.setValue(strVal);
      updated = true;
      break;
    }
  }
  if (!updated) {
    const newRow = sheet.getLastRow() + 1;
    sheet.getRange(newRow, 1, 1, 3).setNumberFormat('@').setValues([[String(key), strVal, '']]);
  }
  delete _REQ_MEMO_.settings;
  try { if (typeof CacheService !== 'undefined') CacheService.getScriptCache().remove('PS_SETTINGS_V1'); } catch (e) {}
}

function isTrue_(val) {
  return val === true || String(val).toUpperCase() === 'TRUE';
}

function padZero_(num, size) {
  let s = String(num);
  while (s.length < size) s = '0' + s;
  return s;
}

function formatDateTime_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
}

function escapeHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

/**
 * นับจำนวนงานค้างของช่างแต่ละคนแบบเร็วมาก (รองรับงานทีมหลายคน นับให้สมาชิกทุกคนในทีม)
 */
function getStaffWorkloadMap_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('STAFF_WORKLOAD_CACHE');
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const activeMainMap = getActiveMainTaskIdMap_();
  const map = {};
  if (sheet && sheet.getLastRow() > 1) {
    // อ่านคอลัมน์ B (main_task_id) ถึง G (สถานะ) เพื่อกรองเฉพาะงานหลักที่ยังใช้งานอยู่
    const vals = sheet.getRange(2, 2, sheet.getLastRow() - 1, 6).getValues();
    for (let i = 0; i < vals.length; i++) {
      const mtId = String(vals[i][0] || '').trim();
      if (!activeMainMap[mtId]) continue;
      const status = String(vals[i][5] || '').trim();
      if (status === 'เสร็จสิ้น' || status === 'ยกเลิก') continue;
      const names = parseAssignees_(vals[i][3]);
      for (let k = 0; k < names.length; k++) {
        map[names[k]] = (map[names[k]] || 0) + 1;
      }
    }
  }
  cache.put('STAFF_WORKLOAD_CACHE', JSON.stringify(map), 600); // แคชไว้ 10 นาที
  return map;
}

function invalidateStaffWorkloadCache_() {
  if (_LOCK_STATE_.depth > 0) _LOCK_STATE_.dirty = true;
  Object.keys(_REQ_MEMO_).forEach(k => { delete _REQ_MEMO_[k]; });
  try {
    const c = CacheService.getScriptCache();
    c.removeAll([
      'STAFF_WORKLOAD_CACHE',
      'OPEN_TASKS_CACHE_V2',
      'PS_BOOT_BUNDLE_V2',
      'PS_SETTINGS_V1',
      'STAFF_LIST_CACHE_V1',
      'MAIN_TASKS_CACHE_V1',
      'LINE_OPEN_TASKS_V2',
      'DASHBOARD_CORE_V2',
      'REDFLAG_INBOX_V2',
      'TEAMS_ACTIVE_V1',
      'VEHICLES_CACHE_V1'
    ]);
  } catch (e) {}
}

function ensureSubTasksExtraColumns_() {
  if (_REQ_MEMO_.schemaSubOk) return;
  try {
    if (typeof CacheService !== 'undefined' && CacheService.getScriptCache().get('SCHEMA_OK_SUB_V2') === '1') {
      _REQ_MEMO_.schemaSubOk = true;
      return;
    }
  } catch (e) {}
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, SHEETS.SUB_TASKS, [
    'task_id', 'main_task_id', 'sub_no', 'description', 'assignee',
    'priority', 'status', 'progress', 'due_date', 'remarks',
    'created_at', 'updated_at', 'scheduled_at', 'notify_lead_type',
    'notified_prejob', 'notified_delay', 'notified_completion',
    'rework_count', 'initial_photo_url', 'location', 'is_hidden',
    'job_code', 'plan_submitted_by', 'plan_cutoff_at', 'assigned_by'
  ], '#0f766e');
  _REQ_MEMO_.schemaSubOk = true;
  try {
    if (typeof CacheService !== 'undefined') CacheService.getScriptCache().put('SCHEMA_OK_SUB_V2', '1', 21600);
  } catch (e) {}
}

function ensureAttendanceExtraColumns_() {
  if (_REQ_MEMO_.schemaAttOk) {
    const ssFast = SpreadsheetApp.getActiveSpreadsheet();
    const shFast = ssFast && ssFast.getSheetByName(SHEETS.ATTENDANCE);
    if (shFast) return shFast;
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ensureSheet_(ss, SHEETS.ATTENDANCE, [
    'att_id', 'staff_name', 'line_user_id', 'action', 'photo_file_id',
    'photo_url', 'note', 'timestamp',
    'ot_claim_type', 'ot_status', 'ot_approved_by', 'ot_approved_at',
    'effective_out_time', 'raw_timestamp', 'lat', 'lng', 'gps_distance_m'
  ], '#0369a1');
  _REQ_MEMO_.schemaAttOk = true;
  return sh;
}

function ensureStaffPayTypeColumn_() {
  if (_REQ_MEMO_.schemaStfOk) {
    const ssFast = SpreadsheetApp.getActiveSpreadsheet();
    const shFast = ssFast && ssFast.getSheetByName(SHEETS.STAFF);
    if (shFast) return shFast;
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ensureSheet_(ss, SHEETS.STAFF, [
    'staff_id', 'name', 'role', 'pin', 'department', 'email', 'is_active', 'line_user_id', 'pay_type'
  ], '#1e40af');
  _REQ_MEMO_.schemaStfOk = true;
  return sh;
}

function normalizePayType_(raw) {
  const s = String(raw || '').trim().toUpperCase();
  if (s === 'MONTHLY_NO_OT' || s === 'DAILY_OT' || s === 'HOURLY_NO_OT' || s === 'MONTHLY_OT') return s;
  return 'MONTHLY_OT';
}

function isOtEligiblePayType_(payType) {
  const pt = normalizePayType_(payType);
  return pt === 'MONTHLY_OT' || pt === 'DAILY_OT';
}

/**
 * คำนวณระยะห่างระหว่างพิกัด GPS 2 จุด (เมตร — สูตร Haversine)
 */
function calcGpsDistanceMeters_(lat1, lng1, lat2, lng2) {
  const a1 = Number(lat1), o1 = Number(lng1), a2 = Number(lat2), o2 = Number(lng2);
  if (!isFinite(a1) || !isFinite(o1) || !isFinite(a2) || !isFinite(o2)) return null;
  if (a1 === 0 && o1 === 0) return null;
  if (a2 === 0 && o2 === 0) return null;
  const R = 6371000;
  const toRad = d => d * Math.PI / 180;
  const dLat = toRad(a2 - a1);
  const dLng = toRad(o2 - o1);
  const sinDLat = Math.sin(dLat / 2);
  const sinDLng = Math.sin(dLng / 2);
  const h = sinDLat * sinDLat + Math.cos(toRad(a1)) * Math.cos(toRad(a2)) * sinDLng * sinDLng;
  return Math.round(2 * R * Math.atan2(Math.sqrt(h), Math.sqrt(Math.max(0, 1 - h))));
}

/**
 * ตรวจสอบว่าช่างมีการอัปเดตงานใน TaskLogs ช่วง OT ของวันนั้นหรือไม่ (สำหรับ Red-Flag ตรวจจับ OT ปลอม)
 */
function hasStaffTaskActivityInOtWindow_(staffName, dateIso, workEndHHmm, isSunday) {
  try {
    const nm = String(staffName || '').trim();
    if (!nm || !dateIso) return false;
    const logs = getSheetObjects_(SHEETS.TASK_LOGS);
    const endP = String(workEndHHmm || '17:00').split(':');
    const endMin = Number(endP[0]) * 60 + Number(endP[1]);
    for (let i = 0; i < logs.length; i++) {
      const l = logs[i];
      if (String(l.updated_by || '').trim() !== nm) continue;
      if (String(l.task_id || '') === 'FINANCE') continue;
      const ts = String(l.timestamp || '').trim();
      if (ts.slice(0, 10) !== dateIso) continue;
      if (isSunday) return true;
      const hm = ts.slice(11, 16);
      if (/^\d{2}:\d{2}$/.test(hm)) {
        const p = hm.split(':');
        const m = Number(p[0]) * 60 + Number(p[1]);
        if (m >= endMin) return true;
      }
    }
  } catch (e) {}
  return false;
}

/**
 * อนุมัติ / ปฏิเสธ (ปรับเป็นเลิกงานปกติ) / แก้เวลาออกจริงของ OT ในชีต Attendance
 * ใช้ได้ทั้งจากปุ่มบนการ์ด LINE (OT_OK / OT_NO) และจากหน้าเว็บแท็บ 8 (ลงเวลา & OT)
 */
function reviewAttendanceOtCore_(attId, decision, adjustedTimeHHmm, actorName, opts) {
  const options = opts || {};
  const cleanDecision = String(decision || '').trim().toUpperCase();
  if (['APPROVED', 'REJECTED', 'ADJUSTED'].indexOf(cleanDecision) === -1) {
    throw new Error('คำสั่งอนุมัติ OT ไม่ถูกต้อง');
  }
  let cleanAdjHm = '';
  if (cleanDecision === 'ADJUSTED') {
    cleanAdjHm = normalizeSettingTimeHHmm_(adjustedTimeHHmm, '');
    if (!cleanAdjHm) throw new Error('กรุณาระบุเวลาออกที่ต้องการปรับในรูปแบบ HH:mm (เช่น 18:30)');
  }

  acquireScriptLock_(15000);
  let notifyPayload = null;
  try {
    const attSheet = ensureAttendanceExtraColumns_();
    const settings = getSettingsMap_();
    const workEnd = normalizeSettingTimeHHmm_(settings['WORK_END_TIME'], '') || '17:00';
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

    const data = attSheet.getDataRange().getValues();
    const hdr = data[0].map(h => String(h || '').trim());
    const colIdx = name => hdr.indexOf(name);
    const cId = colIdx('att_id');
    const cName = colIdx('staff_name');
    const cUid = colIdx('line_user_id');
    const cAct = colIdx('action');
    const cNote = colIdx('note');
    const cTs = colIdx('timestamp');
    const cClaim = colIdx('ot_claim_type');
    const cStatus = colIdx('ot_status');
    const cBy = colIdx('ot_approved_by');
    const cAt = colIdx('ot_approved_at');
    const cEff = colIdx('effective_out_time');
    const cRaw = colIdx('raw_timestamp');

    let targetRowIdx = -1;
    for (let i = 1; i < data.length; i++) {
      if (attId && String(data[i][cId] || '').trim() === String(attId).trim()) {
        targetRowIdx = i + 1;
        break;
      }
    }

    // กรณีเป็นวันย้อนหลังที่ยังไม่มีแถว "กลับ" จริงในชีต (เป็นเวลาที่ระบบจำลองให้ในรายงาน) -> สร้างแถวกลับใหม่ให้ทันที
    if (targetRowIdx === -1 && options.staffName && options.dateIso) {
      const targetIso = String(options.dateIso).slice(0, 10);
      const effHm = cleanDecision === 'ADJUSTED' ? cleanAdjHm : workEnd;
      const newId = 'ATT-ADJ-' + targetIso.replace(/-/g, '') + '-' + String(Date.now()).slice(-4);
      const staffRec = getCachedStaffList_().find(s => String(s.name || '').trim() === String(options.staffName).trim());
      const lineUid = staffRec ? String(staffRec.line_user_id || '').trim() : '';
      const newRowArr = new Array(hdr.length).fill('');
      newRowArr[cId] = newId;
      newRowArr[cName] = String(options.staffName).trim();
      newRowArr[cUid] = lineUid;
      newRowArr[cAct] = 'กลับ';
      newRowArr[cNote] = cleanDecision === 'REJECTED'
        ? ('(หัวหน้า ' + actorName + ' ปรับเป็นเลิกงานปกติ ' + workEnd + ' น.)')
        : ('(หัวหน้า ' + actorName + ' ปรับเวลาออกเป็น ' + effHm + ' น.)');
      newRowArr[cTs] = targetIso + ' ' + effHm + ':00';
      if (cClaim > -1) newRowArr[cClaim] = cleanDecision === 'REJECTED' ? 'FORGOT_NORMAL' : 'OT_CLAIM';
      if (cStatus > -1) newRowArr[cStatus] = cleanDecision;
      if (cBy > -1) newRowArr[cBy] = actorName;
      if (cAt > -1) newRowArr[cAt] = nowStr;
      if (cEff > -1) newRowArr[cEff] = effHm;
      if (cRaw > -1) newRowArr[cRaw] = targetIso + ' ' + effHm + ':00';

      const appendRowNum = attSheet.getLastRow() + 1;
      if (cTs > -1) attSheet.getRange(appendRowNum, cTs + 1).setNumberFormat('@');
      if (cEff > -1) attSheet.getRange(appendRowNum, cEff + 1).setNumberFormat('@');
      attSheet.getRange(appendRowNum, 1, 1, hdr.length).setValues([newRowArr]);
      return {
        ok: true,
        attId: newId,
        staffName: newRowArr[cName],
        dateIso: targetIso,
        decision: cleanDecision,
        effectiveOutTime: effHm,
        approvedBy: actorName,
        approvedAt: nowStr
      };
    }

    if (targetRowIdx === -1) {
      return { ok: false, reason: 'NOT_FOUND', message: 'ไม่พบรายการลงเวลานี้ในระบบ' };
    }

    const row = data[targetRowIdx - 1];
    const staffName = String(row[cName] || '').trim();
    const staffLineUid = String(row[cUid] || '').trim();
    const curTsVal = row[cTs];
    const curTsStr = (curTsVal instanceof Date) ? formatDateTime_(curTsVal) : String(curTsVal || '').trim();
    const curRawStr = (cRaw > -1 && row[cRaw])
      ? ((row[cRaw] instanceof Date) ? formatDateTime_(row[cRaw]) : String(row[cRaw]).trim())
      : curTsStr;
    const dateIso = curTsStr.slice(0, 10) || curRawStr.slice(0, 10);
    const pD = dateIso.split('-').map(Number);
    const isSunday = (pD.length === 3 && !isNaN(pD[0])) ? (new Date(pD[0], pD[1] - 1, pD[2]).getDay() === 0) : false;

    const rawHm = curRawStr.slice(11, 16) || curTsStr.slice(11, 16) || workEnd;
    let effHm = rawHm;
    let newTsStr = curTsStr;
    if (cleanDecision === 'REJECTED') {
      effHm = workEnd;
      if (!isSunday && dateIso) {
        newTsStr = dateIso + ' ' + workEnd + ':00';
      }
    } else if (cleanDecision === 'ADJUSTED') {
      effHm = cleanAdjHm;
      if (dateIso) newTsStr = dateIso + ' ' + cleanAdjHm + ':00';
    } else if (cleanDecision === 'APPROVED') {
      // หากอนุมัติหลังจากเคยกดปฏิเสธ/แก้มาก่อน ให้คืนเวลาเดิมถ้ามี
      effHm = (cEff > -1 && row[cEff]) ? (normalizeSettingTimeHHmm_(row[cEff], '') || rawHm) : rawHm;
      if (dateIso && effHm === rawHm && curRawStr) newTsStr = curRawStr;
    }

    if (cRaw > -1 && !row[cRaw]) {
      attSheet.getRange(targetRowIdx, cRaw + 1).setNumberFormat('@').setValue(curRawStr);
    }
    if (cTs > -1 && newTsStr) {
      attSheet.getRange(targetRowIdx, cTs + 1).setNumberFormat('@').setValue(newTsStr);
    }
    if (cClaim > -1) {
      attSheet.getRange(targetRowIdx, cClaim + 1).setValue(cleanDecision === 'REJECTED' ? 'FORGOT_NORMAL' : 'OT_CLAIM');
    }
    if (cStatus > -1) attSheet.getRange(targetRowIdx, cStatus + 1).setValue(cleanDecision);
    if (cBy > -1) attSheet.getRange(targetRowIdx, cBy + 1).setValue(actorName);
    if (cAt > -1) attSheet.getRange(targetRowIdx, cAt + 1).setNumberFormat('@').setValue(nowStr);
    if (cEff > -1) attSheet.getRange(targetRowIdx, cEff + 1).setNumberFormat('@').setValue(effHm);
    if (cNote > -1 && options.reviewNote) {
      const prevNote = String(row[cNote] || '').trim();
      const mergedNote = prevNote ? (prevNote + ' | [ตรวจ OT: ' + options.reviewNote + ']') : ('[ตรวจ OT: ' + options.reviewNote + ']');
      attSheet.getRange(targetRowIdx, cNote + 1).setValue(mergedNote);
    }

    if (staffLineUid && isValidLineTargetId_(staffLineUid) && options.notifyStaff !== false) {
      notifyPayload = {
        toId: staffLineUid,
        staffName: staffName,
        dateIso: dateIso,
        decision: cleanDecision,
        effectiveOutTime: effHm,
        isSunday: isSunday,
        actorName: actorName,
        reviewNote: options.reviewNote || ''
      };
    }

    invalidateStaffWorkloadCache_();
    return {
      ok: true,
      attId: String(row[cId] || attId),
      staffName: staffName,
      dateIso: dateIso,
      isSunday: isSunday,
      decision: cleanDecision,
      effectiveOutTime: effHm,
      rawOutTime: rawHm,
      approvedBy: actorName,
      approvedAt: nowStr
    };
  } finally {
    releaseScriptLock_();
    if (notifyPayload) {
      try {
        const s = getSettingsMap_();
        const chTok = String(s['LINE_CHANNEL_TOKEN'] || '').trim();
        if (chTok && isLinePushActive_(s)) {
          let txt = '';
          if (notifyPayload.decision === 'APPROVED') {
            txt = '✅ ผลการตรวจ OT (' + notifyPayload.dateIso + ')\n' +
              '👤 ช่าง: ' + notifyPayload.staffName + '\n' +
              '🔥 สถานะ: อนุมัติ OT เรียบร้อย (เวลาออก ' + notifyPayload.effectiveOutTime + ' น.)\n' +
              '👮 อนุมัติโดย: ' + notifyPayload.actorName;
          } else if (notifyPayload.decision === 'REJECTED') {
            txt = '🏠 ผลการตรวจ OT (' + notifyPayload.dateIso + ')\n' +
              '👤 ช่าง: ' + notifyPayload.staffName + '\n' +
              '📌 สถานะ: ปรับเป็นเลิกงานปกติ (' + notifyPayload.effectiveOutTime + ' น. • ไม่คิด OT)\n' +
              '👮 ดำเนินการโดย: ' + notifyPayload.actorName +
              (notifyPayload.reviewNote ? '\n💬 หมายเหตุ: ' + notifyPayload.reviewNote : '');
          } else {
            txt = '✏️ ผลการตรวจ OT (' + notifyPayload.dateIso + ')\n' +
              '👤 ช่าง: ' + notifyPayload.staffName + '\n' +
              '⏰ ปรับเวลาออกจริงเป็น: ' + notifyPayload.effectiveOutTime + ' น. (อนุมัติ OT ตามเวลาที่ปรับ)\n' +
              '👮 ดำเนินการโดย: ' + notifyPayload.actorName +
              (notifyPayload.reviewNote ? '\n💬 หมายเหตุ: ' + notifyPayload.reviewNote : '');
          }
          sendLinePush_(chTok, notifyPayload.toId, [{ type: 'text', text: txt }]);
        }
      } catch (ne) {
        Logger.log('reviewAttendanceOtCore_ notify warn: ' + ne.message);
      }
    }
  }
}

/**
 * Web App RPC: หัวหน้างาน / Admin กดอนุมัติ ปฏิเสธ หรือปรับเวลา OT จากแท็บ 8 (ลงเวลา & OT)
 */
function reviewAttendanceOt(token, payload) {
  const user = requireAuth_(token, 'SUPERVISOR');
  const p = payload || {};
  const res = reviewAttendanceOtCore_(
    String(p.attId || '').trim(),
    String(p.decision || '').trim(),
    String(p.adjustedTime || '').trim(),
    user.name,
    {
      staffName: String(p.staffName || '').trim(),
      dateIso: String(p.dateIso || '').trim(),
      reviewNote: String(p.reviewNote || '').trim(),
      notifyStaff: p.notifyStaff !== false
    }
  );
  if (!res || !res.ok) throw new Error((res && res.message) || 'อัปเดตสถานะ OT ไม่สำเร็จ');
  return { success: true, result: res };
}

function normalizeJobCode_(raw) {
  return String(raw || '').replace(/[#\s]+/g, '').trim().toUpperCase();
}

function getCleanCodePrefix_(optSettings) {
  const s = optSettings || getSettingsMap_();
  return String(s['CODE_PREFIX'] || 'SB').trim().toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 4) || 'SB';
}

function generateNextJobCode_(optSettings) {
  ensureSubTasksExtraColumns_();
  const prefix = getCleanCodePrefix_(optSettings);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  let maxNum = 0;
  const rx = new RegExp('^' + prefix + '(\\d+)$');
  if (sheet && sheet.getLastRow() > 1 && sheet.getLastColumn() >= 22) {
    const vals = sheet.getRange(2, 22, sheet.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < vals.length; i++) {
      const m = String(vals[i][0] || '').trim().toUpperCase().match(rx);
      if (m) maxNum = Math.max(maxNum, Number(m[1]));
    }
  }
  return prefix + padZero_(maxNum + 1, 2);
}

/**
 * แคชงานที่เปิดอยู่ทั้งหมดไว้ในหน่วยความจำ (CacheService) เพื่อให้ค้นหาด้วย job_code ได้ใน ~10ms
 */
function getOpenTasksCache_() {
  const cached = getLargeCache_('OPEN_TASKS_CACHE_V2');
  if (cached) return cached;
  const openTasks = getActiveSubTasks_()
    .filter(t => t.status !== 'เสร็จสิ้น' && t.status !== 'ยกเลิก' && t.status !== 'รออนุมัติแผน')
    .map(t => ({
      task_id: t.task_id,
      main_task_id: t.main_task_id,
      job_code: normalizeJobCode_(t.job_code),
      description: t.description,
      assignee: t.assignee || '',
      status: t.status || 'รอดำเนินการ',
      due_date: t.due_date ? String(t.due_date).slice(0, 10) : '',
      location: t.location || '',
      priority: t.priority || 'ปกติ'
    }));
  putLargeCache_('OPEN_TASKS_CACHE_V2', openTasks, 600);
  return openTasks;
}

function findOpenTaskByJobCode_(rawJobCode, senderStaff) {
  const target = normalizeJobCode_(rawJobCode);
  if (!target) return null;
  const openTasks = getOpenTasksCache_();
  // 1) ค้นหาจากงานของช่างคนนั้นก่อน (เร็วและแม่นยำที่สุด)
  if (senderStaff && senderStaff.name) {
    const myMatch = openTasks.find(t => t.job_code && t.job_code === target && isAssignedTo_(t.assignee, senderStaff.name));
    if (myMatch) return myMatch;
  }
  // 2) เผื่อหัวหน้างานหรือเพื่อนร่วมงานรายงานแทน -> ค้นหาจากงานที่เปิดอยู่ทั้งหมด
  return openTasks.find(t => t.job_code && t.job_code === target) || null;
}

function computePlanCutoffAt_(scheduledDateIso, cutoffHHmm) {
  const tz = Session.getScriptTimeZone();
  const hhmm = /^\d{1,2}:\d{2}$/.test(String(cutoffHHmm || '').trim()) ? String(cutoffHHmm).trim() : '21:00';
  const parts = hhmm.split(':');
  const hh = Number(parts[0]) || 21;
  const mm = Number(parts[1]) || 0;
  const now = new Date();

  let cutoffDate = new Date(now.getFullYear(), now.getMonth(), now.getDate(), hh, mm, 0);
  if (scheduledDateIso && /^\d{4}-\d{2}-\d{2}$/.test(scheduledDateIso)) {
    const sd = new Date(scheduledDateIso + 'T00:00:00');
    if (!isNaN(sd.getTime())) {
      // ตัดรอบ 21:00 น. ของคืนก่อนวันปฏิบัติงาน
      sd.setDate(sd.getDate() - 1);
      sd.setHours(hh, mm, 0, 0);
      cutoffDate = sd;
    }
  }
  // หากส่งแผนหลังเวลาตัดรอบไปแล้ว ให้เวลา Admin ตรวจแก้ 30 นาทีก่อนระบบส่งอัตโนมัติ
  if (cutoffDate.getTime() <= now.getTime()) {
    cutoffDate = new Date(now.getTime() + 30 * 60000);
  }
  return Utilities.formatDate(cutoffDate, tz, 'yyyy-MM-dd HH:mm');
}

// ============================================================================
// 12. MULTI-ASSIGNEE HELPERS & SMART DIFF TEAM NOTIFICATIONS
// ============================================================================
function parseAssignees_(raw) {
  if (!raw) return [];
  const arr = Array.isArray(raw) ? raw : String(raw).split(/[,，、\n]+/);
  const seen = {};
  const out = [];
  for (let i = 0; i < arr.length; i++) {
    const clean = String(arr[i] || '').replace(/^⭐\s*/, '').trim();
    if (!clean || clean === 'ยังไม่ระบุ' || clean === 'ยังไม่ระบุผู้รับผิดชอบ' || clean === 'ยังไม่มอบหมาย') continue;
    if (!seen[clean]) {
      seen[clean] = true;
      out.push(clean);
    }
  }
  return out;
}

function formatAssignees_(arr) {
  return parseAssignees_(arr).join(', ');
}

function parseLocations_(raw) {
  if (!raw) return [];
  const arr = Array.isArray(raw) ? raw : String(raw).split(/[,，、\n]+/);
  const seen = {};
  const out = [];
  for (let i = 0; i < arr.length; i++) {
    const clean = String(arr[i] || '').trim().replace(/^📍\s*/, '').trim();
    if (!clean) continue;
    const key = clean.toLowerCase();
    if (!seen[key]) {
      seen[key] = true;
      out.push(clean);
    }
  }
  return out;
}

function formatLocations_(raw) {
  return parseLocations_(raw).join(', ');
}

function isAssignedTo_(rawAssignee, staffName) {
  if (!staffName) return false;
  return parseAssignees_(rawAssignee).indexOf(String(staffName).trim()) > -1;
}

function formatAssigneesDisplay_(rawAssignee) {
  const list = parseAssignees_(rawAssignee);
  if (!list.length) return 'ยังไม่ระบุ';
  if (list.length === 1) return list[0];
  return '⭐ ' + list[0] + ', ' + list.slice(1).join(', ') + ' (ทีม ' + list.length + ' คน)';
}

/**
 * แจ้งเตือนแบบ Smart Diff เมื่อมีการเพิ่ม/ถอด/สลับตัวช่างในทีม + ลงประวัติใน TaskLogs
 */
function notifyTeamChange_(info) {
  try {
    const oldList = parseAssignees_(info.oldAssignee);
    const newList = parseAssignees_(info.newAssignee);
    const removed = oldList.filter(n => newList.indexOf(n) === -1);
    const added = newList.filter(n => oldList.indexOf(n) === -1);
    const stayed = newList.filter(n => oldList.indexOf(n) > -1);

    // 1) บันทึกประวัติการเปลี่ยนทีมใน TaskLogs
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
    const now = formatDateTime_(new Date());
    const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
    const diffParts = [];
    if (added.length) diffParts.push('เพิ่ม: ' + added.join(', '));
    if (removed.length) diffParts.push('ถอดออก: ' + removed.join(', '));
    const logNote = 'ปรับทีมผู้รับผิดชอบ [' + (oldList.join(', ') || 'ยังไม่ระบุ') + '] → [' + (newList.join(', ') || 'ยังไม่ระบุ') + ']' +
      (diffParts.length ? ' (' + diffParts.join(' | ') + ')' : '');

    if (logSheet && info.taskId) {
      logSheet.appendRow([
        'LOG-TM-' + tsCode, info.taskId, info.mainTaskId || '',
        'ปรับทีมผู้รับผิดชอบ', info.status || 'กำลังดำเนินการ',
        logNote, info.updatedBy || 'หัวหน้างาน', '[]', '[]', now
      ]);
    }

    // 2) ส่ง LINE Smart Diff Notification
    const settings = getSettingsMap_();
    if (!isLinePushActive_(settings)) return { added: added, removed: removed, stayed: stayed };
    const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
    const activeStaff = getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active) && isValidLineTargetId_(s.line_user_id));
    const staffLineMap = {};
    activeStaff.forEach(s => { staffLineMap[String(s.name || '').trim()] = String(s.line_user_id).trim(); });

    const newTeamDisp = formatAssigneesDisplay_(newList);

    // A) แจ้งช่างที่ถูกถอดออก (เพื่อไม่ให้ไปทำซ้ำ)
    removed.forEach(name => {
      const uid = staffLineMap[name];
      if (!uid) return;
      try {
        sendLinePush_(channelToken, uid, [{
          type: 'text',
          text:
            'ℹ️ แจ้งปรับทีมงาน (ถอดรายชื่อออก)\n' +
            '━━━━━━━━━━━━━━━\n' +
            '📂 งานหลัก: ' + (info.mainTaskTitle || '-') + '\n' +
            '📝 รายการ: ' + (info.taskDesc || '-') + '\n' +
            '👷 ทีมปัจจุบัน: ' + newTeamDisp + '\n' +
            '👤 ปรับโดย: ' + (info.updatedBy || 'หัวหน้างาน') + '\n' +
            'คุณไม่ต้องเข้าปฏิบัติงานรายการนี้แล้วครับ'
        }]);
      } catch (e) {}
    });

    // B) แจ้งช่างที่ถูกเพิ่มเข้ามาใหม่ (ส่งการ์ดงานเต็มรูปแบบ!)
    if (added.length) {
      const addedCard = buildStatusResponseFlex_({
        title: '🆕 คุณถูกเพิ่มเข้าทีมรับผิดชอบงาน',
        mainTaskTitle: info.mainTaskTitle || '-',
        taskDesc: info.taskDesc || '-',
        location: info.location || '',
        dueDate: info.dueDate || '',
        scheduledAt: info.scheduledAt || '',
        assignee: newTeamDisp,
        status: info.status || 'รอดำเนินการ',
        note: (diffParts.length ? '[' + diffParts.join(' | ') + '] ' : '') + (info.note || ''),
        updatedBy: info.updatedBy || 'หัวหน้างาน',
        folderUrl: info.folderUrl || ''
      });
      added.forEach(name => {
        const uid = staffLineMap[name];
        if (!uid) return;
        try { sendLinePush_(channelToken, uid, [addedCard]); } catch (e) {}
      });
    }

    // C) แจ้งเพื่อนร่วมทีมเดิมที่ยังอยู่ (ให้รู้ว่ามีการสลับตัวเพื่อนร่วมทีม)
    if (stayed.length && (added.length || removed.length)) {
      const stayText =
        '🔄 อัปเดตเพื่อนร่วมทีมสำหรับงานนี้\n' +
        '━━━━━━━━━━━━━━━\n' +
        '📂 งานหลัก: ' + (info.mainTaskTitle || '-') + '\n' +
        '📝 รายการ: ' + (info.taskDesc || '-') + '\n' +
        (added.length ? '➕ เพิ่มเข้าทีม: ' + added.join(', ') + '\n' : '') +
        (removed.length ? '➖ ถอดออกจากทีม: ' + removed.join(', ') + '\n' : '') +
        '🤝 ทีมปัจจุบัน: ' + newTeamDisp + '\n' +
        '👤 ปรับโดย: ' + (info.updatedBy || 'หัวหน้างาน');
      stayed.forEach(name => {
        const uid = staffLineMap[name];
        if (!uid) return;
        try { sendLinePush_(channelToken, uid, [{ type: 'text', text: stayText }]); } catch (e) {}
      });
    }

    // D) แจ้งกลุ่มหัวหน้างาน/Admin
    const adminIds = new Set();
    if (settings['LINE_GROUP_ID']) adminIds.add(String(settings['LINE_GROUP_ID']).trim());
    activeStaff.forEach(s => {
      const r = String(s.role || '').toUpperCase();
      if (r === 'ADMIN' || r === 'SUPERVISOR') adminIds.add(String(s.line_user_id).trim());
    });
    // ไม่ส่งซ้ำให้คนที่ได้การ์ดข้างบนไปแล้ว
    const alreadyNotified = new Set([...removed, ...added, ...stayed].map(n => staffLineMap[n]).filter(Boolean));
    const summaryCard = buildStatusResponseFlex_({
      title: '🔄 ปรับเปลี่ยนทีมผู้รับผิดชอบ',
      mainTaskTitle: info.mainTaskTitle || '-',
      taskDesc: info.taskDesc || '-',
      location: info.location || '',
      dueDate: info.dueDate || '',
      assignee: newTeamDisp,
      status: info.status || 'กำลังดำเนินการ',
      note: diffParts.join(' | ') || 'ปรับลำดับหัวหน้าชุด (Lead)',
      updatedBy: info.updatedBy || 'หัวหน้างาน',
      folderUrl: info.folderUrl || ''
    });
    adminIds.forEach(toId => {
      if (alreadyNotified.has(toId)) return;
      try { sendLinePush_(channelToken, toId, [summaryCard]); } catch (e) {}
    });

    return { added: added, removed: removed, stayed: stayed };
  } catch (err) {
    Logger.log('notifyTeamChange_ error: ' + err.message);
    return { added: [], removed: [], stayed: [] };
  }
}

// ============================================================================
// 13. LINE LIFF MULTI-SELECT TEAM PICKER RPCs
// ============================================================================
function getLiffPickerData(params) {
  const p = params || {};
  const cache = CacheService.getScriptCache();
  const settings = getSettingsMap_();
  const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();

  // แสดงเฉพาะช่างที่ active และผูก line_user_id แล้วเท่านั้น (ซ่อนตำแหน่ง EMPLOYEE พนักงานประจำออกจากตัวเลือกทีมช่าง)
  const linkedStaff = getSheetObjects_(SHEETS.STAFF)
    .filter(s => isTrue_(s.is_active) && String(s.line_user_id || '').trim() !== '' && String(s.role || '').toUpperCase() !== 'EMPLOYEE');
  const workloadMap = getStaffWorkloadMap_();
  const picMap = getLineProfilePictureMap_(channelToken, linkedStaff);
  const teams = getActiveTeamsList_().map(t => ({
    team_id: t.team_id,
    name: t.name,
    // กรองเฉพาะสมาชิกที่ยังมีตัวตนและผูก LINE แล้ว
    members: t.members.filter(m => linkedStaff.some(s => s.name === m))
  })).filter(t => t.members.length > 0);

  const staffCards = linkedStaff.map(s => {
    const uid = String(s.line_user_id || '').trim();
    return {
      staff_id: s.staff_id,
      name: s.name,
      role: String(s.role || 'STAFF').toUpperCase(),
      workload: workloadMap[s.name] || 0,
      pictureUrl: picMap[uid] || '',
      initials: getStaffInitials_(s.name)
    };
  }).sort((a, b) => {
    if (a.workload !== b.workload) return a.workload - b.workload;
    const ra = a.role === 'STAFF' ? 0 : 1;
    const rb = b.role === 'STAFF' ? 0 : 1;
    return ra - rb;
  });

  // โหมด 1: ปรับ / สลับตัวทีมช่างในงานที่มีอยู่แล้ว (SWAP)
  if (p.swapToken) {
    const raw = cache.get(String(p.swapToken).trim());
    if (!raw) return { ok: false, error: 'ลิงก์ปรับทีมหมดอายุแล้ว กรุณาพิมพ์ "เปลี่ยนทีม" ใน LINE เพื่อเปิดใหม่อีกครั้ง' };
    const swapMeta = JSON.parse(raw);
    const task = getSheetObjects_(SHEETS.SUB_TASKS).find(t => String(t.task_id) === String(swapMeta.taskId));
    if (!task) return { ok: false, error: 'ไม่พบรายการงานที่ต้องการปรับทีม' };
    const mt = getSheetObjects_(SHEETS.MAIN_TASKS).find(m => m.main_task_id === task.main_task_id);
    const currentAssignees = parseAssignees_(task.assignee);

    return {
      ok: true,
      mode: 'SWAP',
      swapToken: p.swapToken,
      orgName: settings['ORG_NAME'] || 'งานอาคารสถานที่',
      jobInfo: {
        taskId: task.task_id,
        jobCode: task.job_code || '',
        mainTaskTitle: mt ? (mt.seq_no + '. ' + mt.title) : task.main_task_id,
        description: task.description,
        location: task.location || '',
        dueDate: task.due_date ? String(task.due_date).slice(0, 10) : '',
        status: formatLineStatus_(task.status)
      },
      currentAssignees: currentAssignees,
      staffList: staffCards,
      teams: teams
    };
  }

  // โหมด 2: สร้างแผนงานล่วงหน้า (หัวหน้างานส่งขออนุมัติ Admin | Admin สร้างและมอบหมายได้ทันที!)
  if (p.planToken) {
    const raw = cache.get(String(p.planToken).trim());
    if (!raw) return { ok: false, error: 'ลิงก์ส่งแผนงานหมดอายุแล้ว กรุณากด "ส่งแผนงานล่วงหน้า" ใน LINE ใหม่อีกครั้ง' };
    const planMeta = JSON.parse(raw);
    const mainTasks = getSheetObjects_(SHEETS.MAIN_TASKS)
      .filter(m => isTrue_(m.is_active))
      .sort((a, b) => Number(a.seq_no) - Number(b.seq_no))
      .map(m => ({ main_task_id: m.main_task_id, seq_no: m.seq_no, title: m.title }));
    const tomorrow = new Date();
    tomorrow.setDate(tomorrow.getDate() + 1);
    const tomorrowIso = Utilities.formatDate(tomorrow, Session.getScriptTimeZone(), 'yyyy-MM-dd');

    return {
      ok: true,
      mode: 'PLAN',
      planToken: p.planToken,
      actorRole: String(planMeta.actorRole || 'SUPERVISOR').toUpperCase(),
      actorName: planMeta.actorName || '',
      orgName: settings['ORG_NAME'] || 'งานอาคารสถานที่',
      cutoffTime: String(settings['PLAN_AUTO_APPROVE_TIME'] || '21:00'),
      suggestedJobCode: generateNextJobCode_(),
      defaultScheduledDate: tomorrowIso,
      mainTasks: mainTasks,
      presetLocations: getPresetLocations_(settings),
      currentAssignees: [],
      staffList: staffCards,
      teams: teams
    };
  }

  // โหมด 3: Admin แก้ไขและอนุมัติแผนงานล่วงหน้า (PLAN_EDIT)
  if (p.planEditToken) {
    const raw = cache.get(String(p.planEditToken).trim());
    if (!raw) return { ok: false, error: 'ลิงก์แก้ไขแผนงานหมดอายุแล้ว กรุณากดปุ่มแก้ไขบนการ์ดแผนงานใน LINE ใหม่อีกครั้ง' };
    const editMeta = JSON.parse(raw);
    const task = getSheetObjects_(SHEETS.SUB_TASKS).find(t => String(t.task_id) === String(editMeta.taskId));
    if (!task) return { ok: false, error: 'ไม่พบแผนงานที่ต้องการแก้ไข' };
    const mainTasks = getSheetObjects_(SHEETS.MAIN_TASKS)
      .filter(m => isTrue_(m.is_active))
      .sort((a, b) => Number(a.seq_no) - Number(b.seq_no))
      .map(m => ({ main_task_id: m.main_task_id, seq_no: m.seq_no, title: m.title }));

    return {
      ok: true,
      mode: 'PLAN_EDIT',
      planEditToken: p.planEditToken,
      orgName: settings['ORG_NAME'] || 'งานอาคารสถานที่',
      cutoffTime: String(settings['PLAN_AUTO_APPROVE_TIME'] || '21:00'),
      mainTasks: mainTasks,
      presetLocations: getPresetLocations_(settings),
      jobInfo: {
        taskId: task.task_id,
        mainTaskId: task.main_task_id,
        description: task.description || '',
        location: task.location || '',
        jobCode: task.job_code || generateNextJobCode_(),
        scheduledDate: task.due_date ? String(task.due_date).slice(0, 10) : (task.scheduled_at ? String(task.scheduled_at).slice(0, 10) : ''),
        remarks: task.remarks || ''
      },
      currentAssignees: parseAssignees_(task.assignee),
      staffList: staffCards,
      teams: teams
    };
  }

  // โหมด 4: มอบหมายงานใหม่หลายคนพร้อมกัน (ASSIGN)
  if (p.draftId) {
    const raw = cache.get(String(p.draftId).trim());
    if (!raw) return { ok: false, error: 'คำสั่งเปิดงานใหม่หมดอายุแล้ว กรุณาส่งภาพ/แท็ก "เปิดงานใหม่" ใน LINE อีกครั้ง' };
    const state = JSON.parse(raw);
    return {
      ok: true,
      mode: 'ASSIGN',
      draftId: p.draftId,
      orgName: settings['ORG_NAME'] || 'งานอาคารสถานที่',
      suggestedJobCode: generateNextJobCode_(),
      jobInfo: {
        mainTaskTitle: state.mainTaskTitle || '',
        description: state.description || '',
        location: state.location || '',
        dueDate: state.dueDate || ''
      },
      currentAssignees: [],
      staffList: staffCards,
      teams: teams
    };
  }

  return { ok: false, error: 'ไม่พบรหัสงาน (กรุณาเปิดหน้าต่างนี้จากปุ่มใน LINE OA)' };
}

function submitLiffAssignment(payload) {
  const p = payload || {};
  const draftId = String(p.draftId || '').trim();
  if (!draftId) throw new Error('ไม่พบรหัสคำสั่งเปิดงาน');

  const cache = CacheService.getScriptCache();
  const lockKey = 'LOCK_' + draftId;
  if (cache.get(lockKey)) throw new Error('งานนี้ถูกบันทึกไปแล้ว กรุณาปิดหน้าต่างนี้ครับ');

  const raw = cache.get(draftId);
  if (!raw) throw new Error('คำสั่งหมดอายุแล้ว กรุณาเปิดงานใหม่จาก LINE อีกครั้ง');

  cache.put(lockKey, '1', 120);
  cache.remove(draftId);

  const state = JSON.parse(raw);
  const assignees = parseAssignees_(p.assignees || []);
  state.assigneeName = formatAssignees_(assignees);
  state.dueDate = normalizeDateInput_(p.dueDate || '');
  state.jobCode = normalizeJobCode_(p.jobCode);

  const settings = getSettingsMap_();
  const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  const res = finalizeNewJobFromLine_(channelToken, '', state);

  return {
    ok: true,
    jobCode: (res && res.jobCode) || state.jobCode || '',
    assigneeDisplay: formatAssigneesDisplay_(assignees),
    count: assignees.length
  };
}

function submitLiffAdvancePlan(payload) {
  const p = payload || {};
  const planToken = String(p.planToken || '').trim();
  if (!planToken) throw new Error('ไม่พบรหัสคำสั่งส่งแผนงานล่วงหน้า');

  const cache = CacheService.getScriptCache();
  const lockKey = 'LOCK_' + planToken;
  if (cache.get(lockKey)) throw new Error('ส่งแผนงานนี้เรียบร้อยแล้ว กรุณาปิดหน้าต่างนี้ครับ');

  const raw = cache.get(planToken);
  if (!raw) throw new Error('ลิงก์ส่งแผนงานหมดอายุแล้ว กรุณากด "ส่งแผนงานล่วงหน้า" ใน LINE อีกครั้ง');

  const planMeta = JSON.parse(raw);
  if (planMeta.actorRole !== 'ADMIN' && planMeta.actorRole !== 'SUPERVISOR') {
    throw new Error('เฉพาะหัวหน้างานหรือ Admin เท่านั้นที่ส่งแผนงานล่วงหน้าได้');
  }

  cache.put(lockKey, '1', 120);
  cache.remove(planToken);

  return createAdvancePlanCore_({
    mainTaskId: p.mainTaskId,
    newMainTaskTitle: p.newMainTaskTitle || '',
    description: p.description,
    jobCode: p.jobCode,
    scheduledDate: p.scheduledDate,
    location: p.location,
    remarks: p.remarks,
    priority: p.priority,
    assignees: p.assignees,
    actorRole: planMeta.actorRole,
    actorName: planMeta.actorName || 'หัวหน้างาน',
    actorLineUserId: planMeta.userId || '',
    chatId: planMeta.chatId || '',
    photoMsgId: planMeta.photoMsgId || ''
  });
}

/** RPC สำหรับหน้าเว็บแอป: สร้าง/เสนอแผนงานล่วงหน้า (ADMIN สร้างทันที, SUPERVISOR ส่งขออนุมัติ Admin + ตัดรอบ 21:00) */
function submitWebAdvancePlan(token, payload) {
  const user = requireAuth_(token, 'SUPERVISOR');
  const p = payload || {};
  let actorLineUid = '';
  try {
    const actorStaff = getSheetObjects_(SHEETS.STAFF).find(
      s => isTrue_(s.is_active) && String(s.name || '').trim() === String(user.name || '').trim() && s.line_user_id
    );
    if (actorStaff) actorLineUid = String(actorStaff.line_user_id || '').trim();
  } catch (e) {}

  return createAdvancePlanCore_({
    mainTaskId: p.mainTaskId,
    newMainTaskTitle: p.newMainTaskTitle || '',
    description: p.description,
    jobCode: p.jobCode,
    scheduledDate: p.scheduledDate,
    location: p.location,
    remarks: p.remarks,
    vehiclePlate: p.vehiclePlate || '',
    tripMode: p.tripMode || '',
    priority: p.priority || 'ปกติ',
    assignees: p.assignees || [],
    actorRole: user.role,
    actorName: user.name || (user.role === 'ADMIN' ? 'Admin' : 'หัวหน้างาน'),
    actorLineUserId: actorLineUid,
    chatId: ''
  });
}

/**
 * ฟังก์ชันกลางสำหรับสร้างแผนงานล่วงหน้า (ใช้ร่วมกันทั้ง LiffPicker และ PhotoStamp LIFF ?tab=PLAN)
 * - สิทธิ์ ADMIN: สร้างใบงานจริงทันที (สถานะ "รอดำเนินการ") ไม่ต้องรออนุมัติ และยิงการ์ดงานเข้า LINE ช่างเลย!
 * - สิทธิ์ SUPERVISOR: บันทึกเป็น "รออนุมัติแผน" และส่งการ์ดขออนุมัติไปที่ Admin (ตัดรอบอัตโนมัติตาม PLAN_AUTO_APPROVE_TIME)
 */
function createAdvancePlanCore_(opts) {
  const p = opts || {};
  const actorRole = String(p.actorRole || '').trim().toUpperCase();
  if (actorRole !== 'ADMIN' && actorRole !== 'SUPERVISOR') {
    throw new Error('เฉพาะหัวหน้างานหรือ Admin เท่านั้นที่ส่งแผนงานล่วงหน้าได้');
  }

  let mainTaskId = String(p.mainTaskId || '').trim();
  const newMainTaskTitle = String(p.newMainTaskTitle || '').trim();
  const desc = String(p.description || '').trim();
  if (!mainTaskId && !newMainTaskTitle) throw new Error('กรุณาเลือกงานหลักหรือระบุชื่องานหลักใหม่');
  if (!desc) throw new Error('กรุณากรอกรายละเอียดงาน');

  ensureSubTasksExtraColumns_();
  const settings = getSettingsMap_();
  const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  const cutoffHHmm = String(settings['PLAN_AUTO_APPROVE_TIME'] || '21:00').trim();
  const scheduledDate = normalizeDateInput_(p.scheduledDate || '');
  const planCutoffAt = computePlanCutoffAt_(scheduledDate, cutoffHHmm);
  const now = formatDateTime_(new Date());

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!mainTaskId && newMainTaskTitle) {
    acquireScriptLock_(20000);
    try {
      const allMain = getSheetObjects_(SHEETS.MAIN_TASKS);
      const seqNo = allMain.reduce((m, x) => Math.max(m, Number(x.seq_no) || 0), 0) + 1;
      mainTaskId = 'MT-' + padZero_(allMain.length + 1, 3);
      const cf = createDriveFolderForMainTask_(seqNo, newMainTaskTitle);
      ss.getSheetByName(SHEETS.MAIN_TASKS).appendRow([
        mainTaskId, seqNo, newMainTaskTitle, 'งานอาคารสถานที่', cf.id, cf.url, true, now
      ]);
      invalidateStaffWorkloadCache_();
    } finally {
      releaseScriptLock_();
    }
  }

  // โหลดรูปจาก LINE ลง Drive ก่อนขอล็อก เพื่อไม่ให้คนอื่นต้องรอ
  const folderInfo = ensureMainTaskFolder_(mainTaskId);
  let driveFileId = '', driveFileUrl = '';
  if (p.photoMsgId && channelToken) {
    const saved = saveLinePhotoToDrive_(channelToken, p.photoMsgId, folderInfo.id, mainTaskId + '_แผนงาน');
    if (saved) { driveFileId = saved.id; driveFileUrl = saved.url; }
  }

  const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
  const assignees = parseAssignees_(p.assignees || []);
  const assigneeStr = formatAssignees_(assignees);
  const assigneeDisplay = formatAssigneesDisplay_(assignees);
  const location = formatLocations_(p.location || '');
  const vehiclePlate = String(p.vehiclePlate || '').trim();
  const tripModeRaw = String(p.tripMode || '').trim().toUpperCase();
  const tripTag = tripModeRaw === 'SINGLE' ? '[🚗 งานวิ่งทั่วไป]' : (tripModeRaw === 'LOOP' ? '[🔁 งานวิ่งรอบ]' : '');
  const rawPlanRemarks = String(p.remarks || '').trim();
  const planPrefixTags = [
    (vehiclePlate && rawPlanRemarks.indexOf(vehiclePlate) === -1) ? ('[🚚 ' + vehiclePlate + ']') : '',
    (tripTag && rawPlanRemarks.indexOf(tripTag) === -1) ? tripTag : ''
  ].filter(Boolean).join(' ');
  const remarks = planPrefixTags ? (planPrefixTags + ' ' + rawPlanRemarks).trim() : rawPlanRemarks;
  const actorName = String(p.actorName || (actorRole === 'ADMIN' ? 'Admin' : 'หัวหน้างาน')).trim();

  const isAdminDirect = (actorRole === 'ADMIN');
  const initialStatus = isAdminDirect ? 'รอดำเนินการ' : 'รออนุมัติแผน';
  const scheduledAt = scheduledDate ? (scheduledDate + ' 08:00') : '';

  let taskId, jobCode;
  acquireScriptLock_(20000);
  try {
    const siblings = getSheetObjects_(SHEETS.SUB_TASKS).filter(t => t.main_task_id === mainTaskId);
    const subNo = siblings.reduce((m, x) => Math.max(m, Number(x.sub_no) || 0), 0) + 1;
    taskId = 'T-' + mainTaskId.replace('MT-', '') + '-' + padZero_(subNo, 2) + '-' + String(Date.now()).slice(-3);
    jobCode = normalizeJobCode_(p.jobCode) || generateNextJobCode_();

    subSheet.appendRow([
      taskId, mainTaskId, subNo, desc, assigneeStr,
      p.priority || 'ปกติ', initialStatus, 0, scheduledDate,
      remarks || (isAdminDirect ? 'แผนมอบหมายงานล่วงหน้า (สร้างโดย Admin)' : 'แผนมอบหมายงานล่วงหน้า (รออนุมัติ)'),
      now, now, scheduledAt, 'NONE', false, false, false, 0, driveFileUrl, location, false,
      jobCode, actorName, isAdminDirect ? '' : planCutoffAt, actorName
    ]);
    invalidateStaffWorkloadCache_();

    const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
    logSheet.appendRow([
      'LOG-PL-' + tsCode, taskId, mainTaskId,
      isAdminDirect ? 'สร้างแผนงานล่วงหน้า (Admin)' : 'เสนอแผนงานล่วงหน้า',
      initialStatus,
      isAdminDirect
        ? ('สร้างและมอบหมายแผนล่วงหน้า [' + jobCode + '] ทีม: ' + (assigneeStr || 'ยังไม่ระบุ') + ' (สร้างทันทีโดย Admin)')
        : ('เสนอแผนล่วงหน้า [' + jobCode + '] ทีม: ' + (assigneeStr || 'ยังไม่ระบุ') + ' (ตัดรอบ ' + planCutoffAt + ')'),
      actorName,
      JSON.stringify(driveFileId ? [driveFileId] : []),
      JSON.stringify(driveFileUrl ? [driveFileUrl] : []),
      now
    ]);
  } finally {
    releaseScriptLock_();
  }

  const mtTitle = folderInfo.seqNo + '. ' + folderInfo.title;

  if (isAdminDirect) {
    // สิทธิ์ Admin: สร้างและส่งการ์ดมอบหมายงานให้ช่างทันที (พร้อมปุ่ม 🔧 เริ่มงาน เฉพาะช่าง!)
    const lineNotify = sendNotification_({
      taskId: taskId,
      event: '📅 มอบหมายแผนงานล่วงหน้า (Admin)',
      mainTaskTitle: mtTitle,
      taskDesc: desc,
      jobCode: jobCode,
      location: location,
      dueDate: scheduledDate,
      scheduledAt: scheduledAt,
      assignee: assigneeStr || 'ยังไม่ระบุ',
      status: 'รอเริ่มงาน',
      statusTag: 'เปิดงานใหม่',
      priority: p.priority || 'ปกติ',
      note: remarks || 'มอบหมายแผนงานล่วงหน้าโดย ' + actorName,
      updatedBy: actorName,
      assignedBy: actorName,
      notifyCategory: 'ADVANCE_PLAN',
      largeJobCode: true,
      folderUrl: folderInfo.url,
      photoFileId: driveFileId,
      notifyAssigneeDirect: true,
      actorLineUserId: p.actorLineUserId || p.chatId || '',
      forceLine: true
    });

    return {
      ok: true,
      autoApproved: true,
      taskId: taskId,
      jobCode: jobCode,
      cutoffAt: '',
      assigneeDisplay: assigneeDisplay,
      folderUrl: folderInfo.url,
      lineNotify: lineNotify
    };
  }

  // สิทธิ์หัวหน้างาน (SUPERVISOR): ส่งขออนุมัติ Admin ตามขั้นตอนเดิม
  const planInfo = {
    taskId: taskId,
    jobCode: jobCode,
    mainTaskTitle: mtTitle,
    taskDesc: desc,
    location: location,
    scheduledDate: scheduledDate,
    assigneeDisplay: assigneeDisplay,
    submittedBy: actorName,
    cutoffAt: planCutoffAt,
    remarks: remarks,
    folderUrl: folderInfo.url,
    photoFileId: driveFileId
  };

  pushAdvancePlanToAdmins_(channelToken, planInfo);

  const replyTarget = String(p.chatId || p.actorLineUserId || '').trim();
  if (channelToken && isValidLineTargetId_(replyTarget)) {
    const confirmCard = buildStatusResponseFlex_({
      title: '📤 ส่งแผนงานขออนุมัติ Admin แล้ว',
      mainTaskTitle: planInfo.mainTaskTitle,
      taskDesc: desc,
      jobCode: jobCode,
      location: location,
      dueDate: scheduledDate,
      assignee: planInfo.assigneeDisplay,
      status: 'รออนุมัติแผน',
      note: 'หาก Admin ไม่ดำเนินการ ระบบจะส่งให้ช่างอัตโนมัติเวลา ' + planCutoffAt,
      updatedBy: actorName,
      folderUrl: folderInfo.url,
      largeJobCode: true
    });
    try { sendLinePush_(channelToken, replyTarget, [confirmCard]); } catch (e) {}
  }

  return {
    ok: true,
    autoApproved: false,
    taskId: taskId,
    jobCode: jobCode,
    cutoffAt: planCutoffAt,
    assigneeDisplay: planInfo.assigneeDisplay,
    folderUrl: folderInfo.url
  };
}

function submitLiffPlanEditApprove(payload) {
  const p = payload || {};
  const planEditToken = String(p.planEditToken || '').trim();
  if (!planEditToken) throw new Error('ไม่พบรหัสแก้ไขแผนงาน');

  const cache = CacheService.getScriptCache();
  const lockKey = 'LOCK_' + planEditToken;
  if (cache.get(lockKey)) throw new Error('บันทึกและอนุมัติแผนงานนี้ไปแล้วครับ');

  const raw = cache.get(planEditToken);
  if (!raw) throw new Error('ลิงก์แก้ไขแผนงานหมดอายุแล้ว กรุณากดปุ่มแก้ไขบนการ์ดใน LINE อีกครั้ง');

  const editMeta = JSON.parse(raw);
  if (editMeta.actorRole !== 'ADMIN') {
    throw new Error('เฉพาะ Admin เท่านั้นที่แก้ไขและอนุมัติแผนงานได้');
  }

  cache.put(lockKey, '1', 120);
  cache.remove(planEditToken);

  ensureSubTasksExtraColumns_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const assignees = parseAssignees_(p.assignees || []);
  const assigneeStr = formatAssignees_(assignees);
  const scheduledDate = normalizeDateInput_(p.scheduledDate || '');
  const now = formatDateTime_(new Date());

  let jobCode;
  acquireScriptLock_(20000);
  try {
    const found = findRowById_(subSheet, editMeta.taskId);
    if (!found) throw new Error('ไม่พบแผนงานในระบบ');
    const rowIdx = found.rowIdx;
    jobCode = normalizeJobCode_(p.jobCode) || String(found.row[21] || '') || generateNextJobCode_();
    if (p.mainTaskId) subSheet.getRange(rowIdx, 2).setValue(String(p.mainTaskId).trim());
    if (p.description) subSheet.getRange(rowIdx, 4).setValue(String(p.description).trim());
    subSheet.getRange(rowIdx, 5).setValue(assigneeStr);
    subSheet.getRange(rowIdx, 9).setValue(scheduledDate);
    if (p.remarks !== undefined) subSheet.getRange(rowIdx, 10).setValue(String(p.remarks || '').trim());
    subSheet.getRange(rowIdx, 12).setValue(now);
    if (scheduledDate) subSheet.getRange(rowIdx, 13).setValue(scheduledDate + ' 08:00');
    if (p.location !== undefined) subSheet.getRange(rowIdx, 20).setValue(String(p.location || '').trim());
    subSheet.getRange(rowIdx, 22).setValue(jobCode);
    invalidateStaffWorkloadCache_();
  } finally {
    releaseScriptLock_();
  }

  // อนุมัติและยิงการ์ดงานเข้า LINE ช่างทุกคนทันที!
  const res = approveAdvancePlan_(editMeta.taskId, editMeta.actorName || 'Admin', false, 'Admin แก้ไขแผนและอนุมัติส่งงาน');
  return {
    ok: true,
    jobCode: jobCode,
    assigneeDisplay: formatAssigneesDisplay_(assignees),
    approved: res.ok
  };
}

function pushAdvancePlanToAdmins_(channelToken, planInfo) {
  if (!channelToken) return;
  const settings = getSettingsMap_();
  const activeAdmins = getSheetObjects_(SHEETS.STAFF)
    .filter(s => isTrue_(s.is_active) && String(s.role || '').toUpperCase() === 'ADMIN' && String(s.line_user_id || '').trim() !== '');
  const targets = new Set(activeAdmins.map(a => String(a.line_user_id).trim()));
  if (targets.size === 0 && settings['LINE_GROUP_ID']) {
    targets.add(String(settings['LINE_GROUP_ID']).trim());
  }
  const approvalCard = buildAdvancePlanApprovalFlex_(planInfo);
  const msgs = [approvalCard];
  if (planInfo.photoFileId) {
    const thumb = 'https://drive.google.com/thumbnail?id=' + planInfo.photoFileId + '&sz=w1000';
    msgs.unshift({ type: 'image', originalContentUrl: thumb, previewImageUrl: thumb });
  }
  targets.forEach(uid => {
    try { sendLinePush_(channelToken, uid, msgs); } catch (e) {
      Logger.log('pushAdvancePlanToAdmins_ err (' + uid + '): ' + e.message);
    }
  });
}

function approveAdvancePlan_(taskId, approverName, isAutoDispatch, customNote) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
  let row, noteText;
  acquireScriptLock_(20000);
  try {
    const found = findRowById_(subSheet, taskId);
    if (!found) return { ok: false, reason: 'NOT_FOUND' };
    const rowIdx = found.rowIdx;
    row = found.row;
    if (String(row[6] || '').trim() !== 'รออนุมัติแผน') {
      return { ok: false, reason: 'ALREADY_PROCESSED', currentStatus: row[6] };
    }

    const now = formatDateTime_(new Date());
    subSheet.getRange(rowIdx, 7).setValue('รอดำเนินการ');
    subSheet.getRange(rowIdx, 12).setValue(now);
    invalidateStaffWorkloadCache_();

    noteText = customNote || (isAutoDispatch ? 'อนุมัติและส่งมอบหมายงานอัตโนมัติเมื่อครบกำหนดเวลา' : ('อนุมัติแผนงานล่วงหน้าโดย ' + approverName));

    const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
    logSheet.appendRow([
      'LOG-AP-' + tsCode, taskId, row[1],
      isAutoDispatch ? 'ส่งงานอัตโนมัติ (ครบเวลาตัดรอบ)' : 'อนุมัติแผนงานล่วงหน้า',
      'รอดำเนินการ', noteText, approverName || 'Admin', '[]', '[]', now
    ]);
  } finally {
    releaseScriptLock_();
  }

  const mt = getSheetObjects_(SHEETS.MAIN_TASKS).find(m => m.main_task_id === row[1]);
  const mtTitle = mt ? (mt.seq_no + '. ' + mt.title) : row[1];
  const jobCode = String(row[21] || '').trim();
  // ส่งการ์ดมอบหมายงานเข้า LINE ของช่างทุกคนที่เกี่ยวข้อง + หัวหน้างานที่เสนอแผน + Admin (รหัสงานใหญ่พิเศษ!)
  sendNotification_({
    taskId: taskId,
    event: isAutoDispatch ? '⏰ มอบหมายงานล่วงหน้าอัตโนมัติ (ครบเวลาตัดรอบ)' : '✅ อนุมัติแผนงาน — มอบหมายงานใหม่',
    mainTaskTitle: mtTitle,
    taskDesc: row[3],
    jobCode: jobCode,
    location: row[19] || '',
    dueDate: wrExtractDateIso_(row[8]),
    scheduledAt: row[12] || '',
    assignee: row[4] || 'ยังไม่ระบุ',
    status: 'รอเริ่มงาน',
    statusTag: 'เปิดงานใหม่',
    priority: row[5] || 'ปกติ',
    note: noteText + (row[9] ? ' | ' + row[9] : ''),
    updatedBy: approverName || 'Admin',
    assignedBy: resolveTaskAssignerName_(row, taskId),
    notifyCategory: 'ADVANCE_PLAN',
    largeJobCode: true,
    folderUrl: mt ? (mt.drive_folder_url || '') : '',
    notifyAssigneeDirect: true
  });

  return {
    ok: true,
    taskDesc: row[3],
    jobCode: jobCode,
    assigneeDisplay: formatAssigneesDisplay_(row[4])
  };
}

function rejectAdvancePlan_(taskId, approverName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
  let row;
  acquireScriptLock_(20000);
  try {
    const found = findRowById_(subSheet, taskId);
    if (!found) return { ok: false, reason: 'NOT_FOUND' };
    const rowIdx = found.rowIdx;
    row = found.row;
    if (String(row[6] || '').trim() !== 'รออนุมัติแผน') {
      return { ok: false, reason: 'ALREADY_PROCESSED', currentStatus: row[6] };
    }

    const now = formatDateTime_(new Date());
    subSheet.getRange(rowIdx, 7).setValue('ยกเลิก');
    subSheet.getRange(rowIdx, 12).setValue(now);
    invalidateStaffWorkloadCache_();

    const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
    logSheet.appendRow([
      'LOG-RJ-' + tsCode, taskId, row[1], 'ไม่อนุมัติแผนงานล่วงหน้า', 'ยกเลิก',
      'Admin ตีกลับ/ไม่อนุมัติแผนงานล่วงหน้าโดย ' + approverName, approverName || 'Admin', '[]', '[]', now
    ]);
  } finally {
    releaseScriptLock_();
  }

  // แจ้งหัวหน้างานที่เสนอแผน
  const settings = getSettingsMap_();
  const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  const submitterName = String(row[22] || '').trim();
  if (channelToken && submitterName) {
    const subStaff = getSheetObjects_(SHEETS.STAFF).find(s => s.name === submitterName && s.line_user_id);
    if (subStaff) {
      try {
        sendLinePush_(channelToken, String(subStaff.line_user_id).trim(), [{
          type: 'text',
          text:
            '❌ แผนงานล่วงหน้าไม่ได้รับการอนุมัติ\n' +
            '━━━━━━━━━━━━━━━\n' +
            (row[21] ? '🏷️ รหัสงาน: ' + row[21] + '\n' : '') +
            '📝 รายการ: ' + row[3] + '\n' +
            '👑 โดย: ' + approverName + '\n' +
            'กรุณาตรวจสอบหรือปรับแผนและส่งเข้ามาใหม่ครับ'
        }]);
      } catch (e) {}
    }
  }

  return { ok: true, taskDesc: row[3], jobCode: String(row[21] || '') };
}

function submitLiffTeamSwap(payload) {
  const p = payload || {};
  const swapToken = String(p.swapToken || '').trim();
  if (!swapToken) throw new Error('ไม่พบรหัสคำสั่งปรับทีม');

  const cache = CacheService.getScriptCache();
  const lockKey = 'LOCK_' + swapToken;
  if (cache.get(lockKey)) throw new Error('บันทึกการปรับทีมไปแล้ว กรุณาปิดหน้าต่างนี้ครับ');

  const raw = cache.get(swapToken);
  if (!raw) throw new Error('ลิงก์ปรับทีมหมดอายุแล้ว กรุณาพิมพ์ "เปลี่ยนทีม" ใน LINE ใหม่อีกครั้ง');

  const swapMeta = JSON.parse(raw);
  if (swapMeta.actorRole !== 'ADMIN' && swapMeta.actorRole !== 'SUPERVISOR') {
    throw new Error('เฉพาะหัวหน้างานหรือ Admin เท่านั้นที่ปรับเปลี่ยนทีมช่างได้');
  }

  cache.put(lockKey, '1', 120);
  cache.remove(swapToken);

  const newAssignees = parseAssignees_(p.assignees || []);
  const newAssigneeStr = formatAssignees_(newAssignees);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  let taskRow, oldAssigneeStr;
  acquireScriptLock_(20000);
  try {
    const found = findRowById_(subSheet, swapMeta.taskId);
    if (!found) throw new Error('ไม่พบรายการงานในระบบ');
    taskRow = found.row;
    oldAssigneeStr = String(taskRow[4] || '');
    subSheet.getRange(found.rowIdx, 5).setValue(newAssigneeStr);
    subSheet.getRange(found.rowIdx, 12).setValue(formatDateTime_(new Date()));
    invalidateStaffWorkloadCache_();
  } finally {
    releaseScriptLock_();
  }

  const mt = getSheetObjects_(SHEETS.MAIN_TASKS).find(m => m.main_task_id === taskRow[1]);
  const mtTitle = mt ? (mt.seq_no + '. ' + mt.title) : taskRow[1];

  const diff = notifyTeamChange_({
    taskId: taskRow[0],
    mainTaskId: taskRow[1],
    mainTaskTitle: mtTitle,
    taskDesc: taskRow[3],
    location: taskRow[19] || '',
    dueDate: taskRow[8] || '',
    status: taskRow[6] || 'กำลังดำเนินการ',
    priority: taskRow[5] || 'ปกติ',
    scheduledAt: taskRow[12] || '',
    note: p.note || '',
    updatedBy: swapMeta.actorName || 'หัวหน้างาน',
    folderUrl: mt ? (mt.drive_folder_url || '') : '',
    oldAssignee: oldAssigneeStr,
    newAssignee: newAssigneeStr
  });

  // ส่งการ์ดยืนยันกลับไปยังห้องแชทของหัวหน้างานที่กดเปิด LIFF
  const settings = getSettingsMap_();
  const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  if (channelToken && swapMeta.chatId) {
    const diffSummary = [];
    if (diff.added && diff.added.length) diffSummary.push('➕ เพิ่ม: ' + diff.added.join(', '));
    if (diff.removed && diff.removed.length) diffSummary.push('➖ ออก: ' + diff.removed.join(', '));
    const confirmCard = buildStatusResponseFlex_({
      title: '✅ ปรับเปลี่ยนทีมช่างเรียบร้อย',
      mainTaskTitle: mtTitle,
      taskDesc: taskRow[3],
      location: taskRow[19] || '',
      dueDate: taskRow[8] || '',
      assignee: formatAssigneesDisplay_(newAssignees),
      status: taskRow[6] || 'กำลังดำเนินการ',
      note: diffSummary.join(' | ') || 'ปรับลำดับหัวหน้าชุด (Lead)',
      updatedBy: swapMeta.actorName || 'หัวหน้างาน',
      folderUrl: mt ? (mt.drive_folder_url || '') : ''
    });
    try { sendLinePush_(channelToken, swapMeta.chatId, [confirmCard]); } catch (e) {}
  }

  return {
    ok: true,
    added: diff.added || [],
    removed: diff.removed || [],
    assigneeDisplay: formatAssigneesDisplay_(newAssignees)
  };
}

// ============================================================================
// 15. ROUTINE WORK MANAGEMENT (งานประจำวัน / แม่บ้าน — แยกจาก SubTasks)
// ============================================================================
function ensureRoutineSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, SHEETS.ROUTINE_TEMPLATES, [
    'routine_id', 'title', 'location', 'assignee', 'frequency',
    'frequency_days', 'due_time', 'drive_folder_id', 'drive_folder_url',
    'is_active', 'created_at'
  ], '#0f766e');
  ensureSheet_(ss, SHEETS.ROUTINE_LOGS, [
    'log_id', 'routine_id', 'work_date', 'title', 'location',
    'staff_name', 'line_user_id', 'status', 'photo_urls',
    'verification_code', 'note', 'timestamp'
  ], '#0369a1');
}

function isRoutineDueOnDate_(tpl, dateObj) {
  if (!tpl || !isTrue_(tpl.is_active)) return false;
  const d = dateObj instanceof Date ? dateObj : new Date();
  const freq = String(tpl.frequency || 'DAILY').trim().toUpperCase();
  const dow = d.getDay(); // 0=Sun..6=Sat
  const dom = d.getDate(); // 1..31
  if (freq === 'DAILY') return true;
  if (freq === 'WEEKDAYS') return dow >= 1 && dow <= 5;
  if (freq === 'WEEKLY') {
    const rawDays = String(tpl.frequency_days || '').split(/[,;\s]+/).map(x => parseInt(x, 10)).filter(n => !isNaN(n));
    return rawDays.length ? rawDays.indexOf(dow) > -1 : (dow === 1);
  }
  if (freq === 'MONTHLY') {
    const rawDates = String(tpl.frequency_days || '').split(/[,;\s]+/).map(x => parseInt(x, 10)).filter(n => !isNaN(n));
    return rawDates.length ? rawDates.indexOf(dom) > -1 : (dom === 1);
  }
  return true;
}

function getRoutineMonthlyDriveFolder_(dateObj) {
  const d = dateObj instanceof Date ? dateObj : new Date();
  const tz = Session.getScriptTimeZone();
  const ym = Utilities.formatDate(d, tz, 'yyyy-MM');
  const cache = CacheService.getScriptCache();
  const cKey = 'PS_FLD_RT_' + ym;
  try {
    const hit = cache.get(cKey);
    if (hit) return JSON.parse(hit);
  } catch (e) {}

  const rootFolder = createDriveFolderForMainTask_(0, 'งานประจำ_Routine');
  const parent = DriveApp.getFolderById(rootFolder.id);
  const existing = parent.getFoldersByName(ym);
  const sub = existing.hasNext() ? existing.next() : parent.createFolder(ym);
  let sharedOk = false;
  try {
    sub.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    sharedOk = true;
  } catch (e) {}
  const info = { id: sub.getId(), url: sub.getUrl(), parentUrl: rootFolder.url, shared: sharedOk };
  try { cache.put(cKey, JSON.stringify(info), 21600); } catch (ce) {}
  return info;
}

function buildRoutineChecklistForDate_(workDateIso) {
  ensureRoutineSheets_();
  const tz = Session.getScriptTimeZone();
  const targetIso = /^\d{4}-\d{2}-\d{2}$/.test(String(workDateIso || '').trim())
    ? String(workDateIso).trim()
    : Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const targetDate = new Date(targetIso + 'T09:00:00');

  const templates = getSheetObjects_(SHEETS.ROUTINE_TEMPLATES)
    .filter(t => isTrue_(t.is_active))
    .map(t => ({
      routine_id: String(t.routine_id || ''),
      title: String(t.title || ''),
      location: String(t.location || ''),
      assignee: String(t.assignee || ''),
      frequency: String(t.frequency || 'DAILY').toUpperCase(),
      frequency_days: String(t.frequency_days || ''),
      due_time: String(t.due_time || '17:00'),
      drive_folder_url: String(t.drive_folder_url || ''),
      is_active: true,
      is_due: isRoutineDueOnDate_(t, targetDate)
    }));

  const logs = getSheetObjects_(SHEETS.ROUTINE_LOGS).filter(l => {
    const wd = (l.work_date instanceof Date)
      ? Utilities.formatDate(l.work_date, tz, 'yyyy-MM-dd')
      : String(l.work_date || '').slice(0, 10);
    return wd === targetIso;
  });

  const logByRoutine = {};
  logs.forEach(l => {
    const rid = String(l.routine_id || '').trim();
    if (!rid) return;
    let urls = [];
    try { urls = JSON.parse(l.photo_urls || '[]'); } catch (e) { if (l.photo_urls) urls = [String(l.photo_urls)]; }
    logByRoutine[rid] = {
      log_id: String(l.log_id || ''),
      status: String(l.status || 'เสร็จแล้ว'),
      staff_name: String(l.staff_name || ''),
      photo_urls: Array.isArray(urls) ? urls : [],
      verification_code: String(l.verification_code || ''),
      note: String(l.note || ''),
      timestamp: (l.timestamp instanceof Date) ? formatDateTime_(l.timestamp) : String(l.timestamp || '')
    };
  });

  const checklist = templates.filter(t => t.is_due).map(t => {
    const lg = logByRoutine[t.routine_id] || null;
    return {
      routine_id: t.routine_id,
      title: t.title,
      location: t.location,
      assignee: t.assignee,
      frequency: t.frequency,
      frequency_days: t.frequency_days,
      due_time: t.due_time,
      done: Boolean(lg),
      log_status: lg ? lg.status : 'ยังไม่ส่ง',
      done_by: lg ? lg.staff_name : '',
      done_at: lg ? lg.timestamp : '',
      photo_urls: lg ? lg.photo_urls : [],
      verification_code: lg ? lg.verification_code : '',
      note: lg ? lg.note : ''
    };
  });

  return { workDate: targetIso, templates: templates, checklist: checklist, logsCount: logs.length };
}

function getRoutineBoardData(token, workDateIso) {
  requireAuth_(token, false);
  const res = buildRoutineChecklistForDate_(workDateIso);
  const staffList = getSheetObjects_(SHEETS.STAFF)
    .filter(s => isTrue_(s.is_active))
    .map(s => ({ staff_id: s.staff_id, name: s.name, role: s.role, line_user_id: s.line_user_id || '' }));
  res.staffList = staffList;
  return res;
}

function saveRoutineTemplate(token, payload) {
  requireAuth_(token, true);
  ensureRoutineSheets_();
  const p = payload || {};
  const title = String(p.title || '').trim();
  if (!title) throw new Error('กรุณาระบุชื่องานประจำ');

  const assigneeStr = formatAssignees_(p.assignees || p.assignee || '');
  const freq = String(p.frequency || 'DAILY').trim().toUpperCase();
  const freqDays = String(p.frequency_days || '').trim();
  const dueTime = String(p.due_time || '17:00').trim() || '17:00';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.ROUTINE_TEMPLATES);
  const now = formatDateTime_(new Date());

  if (p.routine_id) {
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.routine_id)) {
        sheet.getRange(i + 1, 2).setValue(title);
        sheet.getRange(i + 1, 3).setValue(String(p.location || '').trim());
        sheet.getRange(i + 1, 4).setValue(assigneeStr);
        sheet.getRange(i + 1, 5).setValue(freq);
        sheet.getRange(i + 1, 6).setNumberFormat('@').setValue(freqDays);
        sheet.getRange(i + 1, 7).setNumberFormat('@').setValue(dueTime);
        sheet.getRange(i + 1, 10).setValue(p.is_active !== false);
        invalidateStaffWorkloadCache_();
        return { success: true, count: 1 };
      }
    }
    throw new Error('ไม่พบแม่แบบงานประจำที่ต้องการแก้ไข');
  }

  // รองรับใส่หลายห้อง/จุดพร้อมกัน (คั่นด้วยจุลภาค , หรือขึ้นบรรทัดใหม่) สร้างเป็น 1 แถวต่อ 1 ห้องทันที!
  const rawLoc = String(p.location || '').trim();
  const locList = rawLoc
    ? rawLoc.split(/[,，\n]+/).map(x => x.trim()).filter(Boolean)
    : [''];

  const folder = createDriveFolderForMainTask_(0, 'งานประจำ_Routine');
  const existing = sheet.getDataRange().getValues();
  let maxNum = 0;
  for (let i = 1; i < existing.length; i++) {
    const m = String(existing[i][0] || '').match(/(\d+)$/);
    if (m) maxNum = Math.max(maxNum, Number(m[1]));
  }

  const createdIds = [];
  locList.forEach(loc => {
    maxNum++;
    const rid = 'RT-' + padZero_(maxNum, 3);
    const nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1, 1, 11).setValues([[
      rid, title, loc, assigneeStr, freq, freqDays, dueTime,
      folder.id, folder.url, true, now
    ]]);
    sheet.getRange(nextRow, 6).setNumberFormat('@').setValue(freqDays);
    sheet.getRange(nextRow, 7).setNumberFormat('@').setValue(dueTime);
    createdIds.push(rid);
  });

  invalidateStaffWorkloadCache_();
  return { success: true, count: createdIds.length, routine_ids: createdIds };
}

function deleteRoutineTemplate(token, routineId) {
  requireAuth_(token, true);
  ensureRoutineSheets_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.ROUTINE_TEMPLATES);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(routineId)) {
      sheet.deleteRow(i + 1);
      invalidateStaffWorkloadCache_();
      return { success: true };
    }
  }
  throw new Error('ไม่พบแม่แบบงานประจำ');
}

/**
 * ส่งสรุปงานประจำเข้า LINE หัวหน้างาน วันละ 1 ครั้งตามเวลา ROUTINE_SUMMARY_TIME
 * - ตั้งเวลาก่อนเที่ยง (เช่น 08:00) = สรุปของเมื่อวาน เพราะแม่บ้านส่งงานตอนเย็นก่อนเลิกงาน
 * - ตั้งเวลาตั้งแต่เที่ยงเป็นต้นไป (เช่น 17:30) = สรุปของวันนี้
 */
function maybeSendDailyRoutineSummary_(settings) {
  try {
    const targetHHmm = String((settings && settings['ROUTINE_SUMMARY_TIME']) || '').trim();
    if (!/^\d{1,2}:\d{2}$/.test(targetHHmm)) return; // เว้นว่าง = ไม่ส่งอัตโนมัติ (ประหยัดโควตา LINE)
    if (!isLinePushActive_(settings)) return;

    const tz = 'Asia/Bangkok';
    const now = new Date();
    const todayIso = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('ROUTINE_SUMMARY_SENT_DATE') === todayIso) return;

    const parts = targetHHmm.split(':');
    const targetMins = Number(parts[0]) * 60 + Number(parts[1]);
    const nowMins = Number(Utilities.formatDate(now, tz, 'HH')) * 60 + Number(Utilities.formatDate(now, tz, 'mm'));
    if (nowMins < targetMins) return;

    const isYesterday = targetMins < 12 * 60;
    const summaryIso = isYesterday ? wrAddDaysIso_(todayIso, -1) : todayIso;
    const dp = summaryIso.split('-');
    const dateLabel = (isYesterday ? 'เมื่อวาน ' : 'วันนี้ ') + dp[2] + '/' + dp[1] + '/' + (Number(dp[0]) + 543);

    const board = buildRoutineChecklistForDate_(summaryIso);
    if (!board.checklist || board.checklist.length === 0) {
      props.setProperty('ROUTINE_SUMMARY_SENT_DATE', todayIso);
      return;
    }

    const doneItems = board.checklist.filter(x => x.done);
    const pendingItems = board.checklist.filter(x => !x.done);
    const issueItems = board.checklist.filter(x => x.log_status === 'แจ้งผิดปกติ');

    let msg =
      '🔁 สรุปงานประจำวัน (' + dateLabel + ')\n' +
      '━━━━━━━━━━━━━━━\n' +
      '✅ ส่งแล้ว: ' + doneItems.length + ' / ' + board.checklist.length + ' รายการ\n';
    if (issueItems.length) {
      msg += '🚨 พบจุดผิดปกติ: ' + issueItems.length + ' รายการ\n';
    }
    if (pendingItems.length) {
      msg += '\n⬜ ยังไม่ได้ส่ง (' + pendingItems.length + ' รายการ):\n' +
        pendingItems.slice(0, 12).map((p, idx) =>
          (idx + 1) + '. ' + p.title + (p.location ? ' (' + p.location + ')' : '') + ' — ' + (p.assignee || '-')
        ).join('\n') +
        (pendingItems.length > 12 ? '\n...และอีก ' + (pendingItems.length - 12) + ' รายการ' : '');
    } else {
      msg += '🎉 ส่งงานประจำครบทุกจุดแล้ว!';
    }

    const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
    const recipients = getSheetObjects_(SHEETS.STAFF)
      .filter(s => isTrue_(s.is_active) && isValidLineTargetId_(s.line_user_id))
      .filter(s => {
        const r = String(s.role || '').toUpperCase();
        return r === 'ADMIN' || r === 'SUPERVISOR';
      })
      .map(s => String(s.line_user_id).trim());

    Array.from(new Set(recipients)).forEach(uid => {
      try { sendLinePush_(channelToken, uid, [{ type: 'text', text: msg }]); } catch (e) {}
    });
    props.setProperty('ROUTINE_SUMMARY_SENT_DATE', todayIso);
  } catch (e) {
    Logger.log('maybeSendDailyRoutineSummary_ warn: ' + e.message);
  }
}

/**
 * ลงเวลาเลิกงานอัตโนมัติหลัง 22:00 น. (เวลาไทย) ให้พนักงานที่กด "มา" แต่ลืมกด "กลับ"
 * - ถือว่าเลิกงานตามเวลาเลิกงานมาตรฐานที่ตั้งไว้ในระบบ (WORK_END_TIME เช่น 17:00 น.)
 * - ระบุหมายเหตุชัดเจน "(ระบบลงเวลาให้หลัง 22:00 น.)" และรหัส ATT-AUTO- เพื่อแยกจากเวลาที่ช่างกดเอง
 */
function maybeAutoClockOutMissingStaff_(settings) {
  let lock = null;
  try {
    const s = settings || getSettingsMap_();
    const tz = 'Asia/Bangkok';
    const now = new Date();
    const todayIso = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    const nowMins = Number(Utilities.formatDate(now, tz, 'HH')) * 60 + Number(Utilities.formatDate(now, tz, 'mm'));
    const yesterdayIso = wrAddDaysIso_(todayIso, -1);

    const props = PropertiesService.getScriptProperties();
    const lastDone = String(props.getProperty('AUTO_CLOCKOUT_DONE_DATE') || '').trim();

    const datesToProcess = [];
    if (yesterdayIso && lastDone < yesterdayIso) datesToProcess.push(yesterdayIso);
    if (nowMins >= 22 * 60 && lastDone < todayIso) datesToProcess.push(todayIso);
    if (!datesToProcess.length) return { checked: 0, inserted: 0 };

    if (typeof LockService !== 'undefined') {
      lock = LockService.getScriptLock();
      if (!lock.tryLock(5000)) return { checked: 0, inserted: 0 };
    }

    const attSheet = ensureAttendanceExtraColumns_();
    if (!attSheet || attSheet.getLastRow() <= 1) {
      props.setProperty('AUTO_CLOCKOUT_DONE_DATE', datesToProcess[datesToProcess.length - 1]);
      return { checked: datesToProcess.length, inserted: 0 };
    }

    const workEndRaw = normalizeSettingTimeHHmm_(s['WORK_END_TIME'], '') || '17:00';
    const workEndParts = workEndRaw.split(':');
    const workEndMin = Number(workEndParts[0]) * 60 + Number(workEndParts[1]);

    const rows = getSheetObjects_(SHEETS.ATTENDANCE);
    const staffPayTypeMap = {};
    getCachedStaffList_().forEach(st => {
      const nm = String(st.name || '').trim();
      if (nm) staffPayTypeMap[nm] = normalizePayType_(st.pay_type);
    });
    const isCheckIn = act => act === 'มา' || act.indexOf('in') > -1;
    const isCheckOut = act => act === 'กลับ' || act.indexOf('out') > -1;

    const toAppend = [];
    datesToProcess.forEach(targetIso => {
      const byStaff = {};
      rows.forEach(r => {
        const tsStr = String(r.timestamp || '').trim();
        if (tsStr.slice(0, 10) !== targetIso) return;
        const nm = String(r.staff_name || '').trim();
        if (!nm) return;
        if (!byStaff[nm]) byStaff[nm] = { hasIn: false, hasOut: false, firstInHm: '', lineUid: '' };
        const act = String(r.action || '').trim().toLowerCase();
        if (r.line_user_id && !byStaff[nm].lineUid) byStaff[nm].lineUid = String(r.line_user_id).trim();
        if (isCheckIn(act)) {
          byStaff[nm].hasIn = true;
          const hm = tsStr.slice(11, 16);
          if (hm && (!byStaff[nm].firstInHm || hm < byStaff[nm].firstInHm)) byStaff[nm].firstInHm = hm;
        } else if (isCheckOut(act)) {
          byStaff[nm].hasOut = true;
        }
      });

      let seq = 0;
      Object.keys(byStaff).forEach(nm => {
        const info = byStaff[nm];
        if (!info.hasIn || info.hasOut) return;
        // พนักงานรายชั่วโมง (HOURLY_NO_OT) ไม่เดาเวลาเลิก 17:00 ให้ -> ปล่อยขึ้นป้ายรอหัวหน้ากรอกเวลาออกจริง เพื่อไม่ให้คิดชั่วโมงผิด
        if (staffPayTypeMap[nm] === 'HOURLY_NO_OT') return;
        seq++;
        let outHm = workEndRaw;
        let noteTxt = '(ระบบลงเวลาให้หลัง 22:00 น.)';
        if (info.firstInHm && /^\d{2}:\d{2}$/.test(info.firstInHm)) {
          const inP = info.firstInHm.split(':');
          const inMin = Number(inP[0]) * 60 + Number(inP[1]);
          if (inMin > workEndMin) {
            outHm = info.firstInHm;
            noteTxt = '(ระบบลงเวลาให้หลัง 22:00 น. • เข้างานหลังเวลาเลิกงานมาตรฐาน)';
          }
        }
        toAppend.push([
          'ATT-AUTO-' + targetIso.replace(/-/g, '') + '-' + padZero_(seq, 2),
          nm,
          info.lineUid || '',
          'กลับ',
          '',
          '',
          noteTxt,
          targetIso + ' ' + outHm + ':00',
          'AUTO_NORMAL',
          'NONE',
          '',
          '',
          outHm,
          targetIso + ' ' + outHm + ':00',
          '',
          '',
          ''
        ]);
      });
    });

    if (toAppend.length > 0) {
      const startRow = attSheet.getLastRow() + 1;
      attSheet.getRange(startRow, 8, toAppend.length, 1).setNumberFormat('@');
      attSheet.getRange(startRow, 13, toAppend.length, 2).setNumberFormat('@');
      attSheet.getRange(startRow, 1, toAppend.length, 17).setValues(toAppend);
      Logger.log('🤖 Auto Clock-Out inserted ' + toAppend.length + ' row(s) for ' + datesToProcess.join(', '));
    }

    props.setProperty('AUTO_CLOCKOUT_DONE_DATE', datesToProcess[datesToProcess.length - 1]);
    return { checked: datesToProcess.length, inserted: toAppend.length };
  } catch (e) {
    Logger.log('maybeAutoClockOutMissingStaff_ warn: ' + e.message);
    return { checked: 0, inserted: 0, error: e.message };
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch (le) {}
    }
  }
}


// ============================================================================
// 16. WEEKLY EXECUTIVE REPORT ENGINE (LINE MEGA FLEX + INFOGRAPHIC + AUTO-TRIGGER)
// ============================================================================

const WR_MONTHS_EN_ = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const WR_MONTHS_TH_ = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
const WR_DAYS_CODE_ = ['SUN', 'MON', 'TUE', 'WED', 'THU', 'FRI', 'SAT'];

function wrPad2_(n) {
  return (n < 10 ? '0' : '') + n;
}

function wrDateToIso_(d) {
  return d.getFullYear() + '-' + wrPad2_(d.getMonth() + 1) + '-' + wrPad2_(d.getDate());
}

function wrIsoToDate_(iso) {
  const m = String(iso || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 0, 0, 0, 0);
}

function wrAddDaysIso_(iso, delta) {
  const d = wrIsoToDate_(iso);
  if (!d) return '';
  d.setDate(d.getDate() + delta);
  return wrDateToIso_(d);
}

function wrParseTsMs_(ts) {
  if (!ts) return NaN;
  if (ts instanceof Date) return ts.getTime();
  const s = String(ts).trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?/);
  if (m) {
    return new Date(
      Number(m[1]), Number(m[2]) - 1, Number(m[3]),
      Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0)
    ).getTime();
  }
  const d = new Date(s);
  return isNaN(d.getTime()) ? NaN : d.getTime();
}

function wrExtractDateIso_(val) {
  if (!val) return '';
  if (val instanceof Date) return wrDateToIso_(val);
  const m = String(val).trim().match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : '';
}

function wrFmtShortTh_(iso) {
  const d = wrIsoToDate_(iso);
  if (!d) return String(iso || '');
  return d.getDate() + ' ' + WR_MONTHS_TH_[d.getMonth()];
}

function wrFmtRangeEn_(startIso, endIso) {
  const s = wrIsoToDate_(startIso);
  const e = wrIsoToDate_(endIso);
  if (!s || !e) return startIso + '–' + endIso;
  if (s.getFullYear() === e.getFullYear() && s.getMonth() === e.getMonth()) {
    return s.getDate() + '–' + e.getDate() + ' ' + WR_MONTHS_EN_[e.getMonth()] + ' ' + e.getFullYear();
  }
  if (s.getFullYear() === e.getFullYear()) {
    return s.getDate() + ' ' + WR_MONTHS_EN_[s.getMonth()] + '–' + e.getDate() + ' ' + WR_MONTHS_EN_[e.getMonth()] + ' ' + e.getFullYear();
  }
  return s.getDate() + ' ' + WR_MONTHS_EN_[s.getMonth()] + ' ' + s.getFullYear() + '–' + e.getDate() + ' ' + WR_MONTHS_EN_[e.getMonth()] + ' ' + e.getFullYear();
}

function wrFmtRangeTh_(startIso, endIso) {
  const s = wrIsoToDate_(startIso);
  const e = wrIsoToDate_(endIso);
  if (!s || !e) return startIso + '–' + endIso;
  const beEnd = e.getFullYear() + 543;
  if (s.getFullYear() === e.getFullYear() && s.getMonth() === e.getMonth()) {
    return s.getDate() + '–' + e.getDate() + ' ' + WR_MONTHS_TH_[e.getMonth()] + ' ' + beEnd;
  }
  return s.getDate() + ' ' + WR_MONTHS_TH_[s.getMonth()] + '–' + e.getDate() + ' ' + WR_MONTHS_TH_[e.getMonth()] + ' ' + beEnd;
}

/**
 * คำนวณกรอบสัปดาห์ อาทิตย์–เสาร์ (Sun–Sat) จากวันที่อ้างอิง
 */
function getSunSatWeekBounds_(refDateIso) {
  const tz = Session.getScriptTimeZone();
  const baseIso = (refDateIso && /^\d{4}-\d{2}-\d{2}$/.test(String(refDateIso).trim()))
    ? String(refDateIso).trim()
    : Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const d = wrIsoToDate_(baseIso);
  const dow = d.getDay(); // 0=Sun .. 6=Sat
  const weekStart = wrAddDaysIso_(baseIso, -dow);
  const weekEnd = wrAddDaysIso_(weekStart, 6);
  const prevWeekStart = wrAddDaysIso_(weekStart, -7);
  const prevWeekEnd = wrAddDaysIso_(weekStart, -1);
  return {
    refDate: baseIso,
    weekStart: weekStart,
    weekEnd: weekEnd,
    prevWeekStart: prevWeekStart,
    prevWeekEnd: prevWeekEnd,
    weekLabelEn: wrFmtRangeEn_(weekStart, weekEnd),
    weekLabelTh: wrFmtRangeTh_(weekStart, weekEnd),
    prevWeekLabelTh: wrFmtRangeTh_(prevWeekStart, prevWeekEnd)
  };
}

function wrParseHHmmMin_(hhmm, fallbackMin) {
  const m = String(hhmm || '').trim().match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return fallbackMin;
  return Number(m[1]) * 60 + Number(m[2]);
}

function wrDayAtMinMs_(iso, mins) {
  const d = wrIsoToDate_(iso);
  if (!d) return NaN;
  return d.getTime() + mins * 60000;
}

function wrSubtractIntervals_(baseSegs, cutSegs) {
  let cur = baseSegs.slice();
  (cutSegs || []).forEach(pair => {
    const cs = pair[0], ce = pair[1];
    if (!isFinite(cs) || !isFinite(ce) || ce <= cs) return;
    const next = [];
    cur.forEach(b => {
      const bs = b[0], be = b[1];
      if (ce <= bs || cs >= be) {
        next.push([bs, be]);
      } else {
        if (bs < cs) next.push([bs, cs]);
        if (ce < be) next.push([ce, be]);
      }
    });
    cur = next;
  });
  return cur;
}

function wrBuildAttendanceIndex_(attList) {
  const idx = {};
  (attList || []).forEach(a => {
    const name = String(a.staff_name || '').trim();
    const ms = wrParseTsMs_(a.timestamp);
    if (!name || !isFinite(ms)) return;
    const day = wrDateToIso_(new Date(ms));
    if (!idx[name]) idx[name] = {};
    if (!idx[name][day]) idx[name][day] = { inMs: null, outMs: null, isLeave: false };
    const rec = idx[name][day];
    const act = String(a.action || '').trim().toLowerCase();
    if (act === 'มา' || act.indexOf('in') !== -1) {
      if (rec.inMs === null || ms < rec.inMs) rec.inMs = ms;
    } else if (act === 'กลับ' || act.indexOf('out') !== -1) {
      if (rec.outMs === null || ms > rec.outMs) rec.outMs = ms;
    } else {
      rec.isLeave = true;
    }
  });
  return idx;
}

function wrComputeTaskActualMinutes_(staffName, taskLogs, attIdx, cfg) {
  if (!taskLogs || !taskLogs.length) return 0;
  const sorted = taskLogs.slice().sort((a, b) => wrParseTsMs_(a.timestamp) - wrParseTsMs_(b.timestamp));
  let startMs = NaN;
  let lastFinishMs = NaN; // ช่างกด "เสร็จแล้วคับ" (รอตรวจรับ) ครั้งสุดท้าย
  let lastCloseMs = NaN;  // สำรองกรณีหัวหน้าปิดงานตรงโดยไม่มี log เสร็จแล้วคับ
  const waitIntervals = [];
  let waitOpen = null;

  sorted.forEach(l => {
    const ms = wrParseTsMs_(l.timestamp);
    if (!isFinite(ms)) return;
    const st = String(l.status_after || '').trim();
    const step = String(l.step_type || '').trim();
    const isStart = (st === 'กำลังดำเนินการ' || step.indexOf('กำลังทำงาน') !== -1 || step === 'START');
    const isTechFinish = (st === 'รอตรวจรับ' || step.indexOf('เสร็จแล้ว') !== -1 || step === 'COMPLETE');
    const isSupClose = (st === 'เสร็จสิ้น' || step.indexOf('ปิดงาน') !== -1);
    const isWait = (st === 'รออะไหล่' || st === 'ติดปัญหา' || st === 'รอตัดสินใจ');
    if (isStart && !isFinite(startMs)) startMs = ms;
    if (isTechFinish) lastFinishMs = ms;
    else if (isSupClose) lastCloseMs = ms;
    if (isWait && waitOpen === null) waitOpen = ms;
    else if ((isStart || isTechFinish || isSupClose) && waitOpen !== null) {
      if (ms > waitOpen) waitIntervals.push([waitOpen, ms]);
      waitOpen = null;
    }
  });

  const endMs = isFinite(lastFinishMs) ? lastFinishMs : lastCloseMs;
  if (!isFinite(startMs) || !isFinite(endMs) || endMs <= startMs) return 0;

  const stdInMin = wrParseHHmmMin_(cfg.workStart, 8 * 60);
  const stdOutMin = wrParseHHmmMin_(cfg.workEnd, 17 * 60);
  const lunchSMin = wrParseHHmmMin_(cfg.lunchStart, 12 * 60);
  const lunchEMin = wrParseHHmmMin_(cfg.lunchEnd, 13 * 60);

  const startDay = wrDateToIso_(new Date(startMs));
  const endDay = wrDateToIso_(new Date(endMs));
  const staffAtt = attIdx[staffName] || {};
  let curDay = startDay;
  let guard = 0;
  let totalMin = 0;

  while (curDay <= endDay && guard < 180) {
    guard++;
    const att = staffAtt[curDay] || null;
    const lunchSeg = [[wrDayAtMinMs_(curDay, lunchSMin), wrDayAtMinMs_(curDay, lunchEMin)]];
    let winStart = null, winEnd = null;

    if (startDay === endDay) {
      winStart = startMs;
      winEnd = endMs;
    } else if (curDay === startDay) {
      winStart = startMs;
      winEnd = (att && att.outMs && att.outMs > startMs)
        ? att.outMs
        : Math.max(startMs, wrDayAtMinMs_(curDay, stdOutMin));
    } else if (curDay === endDay) {
      winEnd = endMs;
      winStart = (att && att.inMs && att.inMs < endMs)
        ? att.inMs
        : Math.min(endMs, wrDayAtMinMs_(curDay, stdInMin));
    } else {
      const dow = wrIsoToDate_(curDay).getDay();
      if ((att && !att.inMs && att.isLeave) || (!att && dow === 0)) {
        curDay = wrAddDaysIso_(curDay, 1);
        continue;
      }
      winStart = (att && att.inMs) ? att.inMs : wrDayAtMinMs_(curDay, stdInMin);
      winEnd = (att && att.outMs && att.outMs > winStart)
        ? att.outMs
        : Math.max(winStart, wrDayAtMinMs_(curDay, stdOutMin));
    }

    if (winEnd > winStart) {
      const afterLunch = wrSubtractIntervals_([[winStart, winEnd]], lunchSeg);
      const afterWait = wrSubtractIntervals_(afterLunch, waitIntervals);
      const netMs = afterWait.reduce((s, p) => s + Math.max(0, p[1] - p[0]), 0);
      totalMin += Math.round(netMs / 60000);
    }
    curDay = wrAddDaysIso_(curDay, 1);
  }
  return totalMin;
}

function wrFmtHoursTh_(minutes) {
  const m = Math.max(0, Math.round(minutes || 0));
  if (m === 0) return '0 ชม.';
  const h = Math.floor(m / 60);
  const rm = m % 60;
  if (h === 0) return rm + ' นาที';
  if (rm === 0) return h + ' ชม.';
  return h + ' ชม. ' + rm + ' นาที';
}

function wrCountLogImages_(log) {
  try {
    if (log.image_file_ids) {
      const arr = JSON.parse(log.image_file_ids);
      if (Array.isArray(arr)) return arr.filter(Boolean).length;
    }
  } catch (e) {}
  try {
    if (log.image_urls) {
      const arr2 = JSON.parse(log.image_urls);
      if (Array.isArray(arr2)) return arr2.filter(Boolean).length;
    }
  } catch (e) {}
  return 0;
}

/**
 * คำนวณชุดข้อมูลรายงานประจำสัปดาห์แบบครบวงจร (อาทิตย์–เสาร์ เทียบสัปดาห์ก่อน)
 */
function buildWeeklyReportPayload_(refDateIso, options) {
  const opts = options || {};
  const settings = getSettingsMap_();
  const orgName = String(settings['ORG_NAME'] || 'งานอาคารสถานที่').trim();
  const codePrefix = String(settings['CODE_PREFIX'] || 'SB').trim().toUpperCase();
  const bounds = getSunSatWeekBounds_(refDateIso);
  const workCfg = {
    workStart: String(settings['WORK_START_TIME'] || '08:00').trim() || '08:00',
    workEnd: String(settings['WORK_END_TIME'] || '17:00').trim() || '17:00',
    lunchStart: String(settings['LUNCH_START_TIME'] || '12:00').trim() || '12:00',
    lunchEnd: String(settings['LUNCH_END_TIME'] || '13:00').trim() || '13:00'
  };

  const mainTasks = getSheetObjects_(SHEETS.MAIN_TASKS)
    .filter(m => isTrue_(m.is_active))
    .sort((a, b) => Number(a.seq_no) - Number(b.seq_no));
  const mainMap = {};
  mainTasks.forEach(m => { mainMap[String(m.main_task_id)] = m; });

  const allSubTasks = getSheetObjects_(SHEETS.SUB_TASKS)
    .filter(t => Boolean(mainMap[String(t.main_task_id)]))
    .filter(t => String(t.status || '').trim() !== 'ยกเลิก');

  const allLogs = getSheetObjects_(SHEETS.TASK_LOGS);
  const logsByTask = {};
  allLogs.forEach(l => {
    const tid = String(l.task_id || '').trim();
    if (!tid) return;
    if (!logsByTask[tid]) logsByTask[tid] = [];
    logsByTask[tid].push(l);
  });

  const activeStaff = getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active));
  const staffRoleMap = {};
  activeStaff.forEach(s => {
    staffRoleMap[String(s.name || '').trim()] = String(s.role || 'STAFF').trim().toUpperCase();
  });

  const allAttendance = getSheetObjects_(SHEETS.ATTENDANCE);
  const attIdx = wrBuildAttendanceIndex_(allAttendance);

  const inRange = (iso, s, e) => Boolean(iso && iso >= s && iso <= e);

  // ช่วยจำแนกงานที่อยู่ในขอบเขตของสัปดาห์ [wStart, wEnd]
  const evaluateWeek = (wStart, wEnd) => {
    const inScope = [];
    const doneIds = {};
    allSubTasks.forEach(t => {
      const tid = String(t.task_id || '');
      const status = String(t.status || '').trim();
      const createdD = wrExtractDateIso_(t.created_at);
      const updatedD = wrExtractDateIso_(t.updated_at);
      const dueD = wrExtractDateIso_(t.due_date);
      const schedD = wrExtractDateIso_(t.scheduled_at);
      const tLogs = logsByTask[tid] || [];
      const hasLogInWeek = tLogs.some(l => inRange(wrExtractDateIso_(l.timestamp), wStart, wEnd));
      const hasAssignee = parseAssignees_(t.assignee).length > 0;
      const activeDuringWeek = inRange(createdD, wStart, wEnd) || hasLogInWeek ||
        (hasAssignee && (inRange(updatedD, wStart, wEnd) || inRange(dueD, wStart, wEnd) || inRange(schedD, wStart, wEnd)));

      if (!activeDuringWeek) return;
      inScope.push(t);

      // นับว่า "เสร็จแล้ว" ในสัปดาห์นั้น
      const finishedLogInWeek = tLogs.some(l => {
        const ld = wrExtractDateIso_(l.timestamp);
        if (!inRange(ld, wStart, wEnd)) return false;
        const sa = String(l.status_after || '').trim();
        return sa === 'เสร็จสิ้น' || sa === 'รอตรวจรับ';
      });
      if (status === 'เสร็จสิ้น' || (wEnd !== bounds.weekEnd && finishedLogInWeek)) {
        doneIds[tid] = true;
      }
    });

    const overdueInScope = inScope.filter(t => {
      if (doneIds[String(t.task_id)]) return false;
      const dueD = wrExtractDateIso_(t.due_date);
      return Boolean(dueD && dueD < wEnd);
    });

    const finishedCount = Object.keys(doneIds).length;
    const finishedPct = inScope.length > 0 ? Math.round((finishedCount / inScope.length) * 100) : 0;
    return {
      inScope: inScope,
      doneIds: doneIds,
      finishedCount: finishedCount,
      finishedPct: finishedPct,
      overdueCount: overdueInScope.length,
      overdueTasks: overdueInScope
    };
  };

  const curW = evaluateWeek(bounds.weekStart, bounds.weekEnd);
  const prevW = evaluateWeek(bounds.prevWeekStart, bounds.prevWeekEnd);

  // งานที่ยังไม่มอบหมาย (รวมทั้งหมดปัจจุบัน + สร้างใหม่ในสัปดาห์นี้)
  const openTasksAll = allSubTasks.filter(t => {
    const st = String(t.status || '').trim();
    return st !== 'เสร็จสิ้น' && st !== 'ยกเลิก';
  });
  const unassignedAll = openTasksAll.filter(t => parseAssignees_(t.assignee).length === 0);
  const newUnassignedThisWeek = unassignedAll.filter(t => inRange(wrExtractDateIso_(t.created_at), bounds.weekStart, bounds.weekEnd));
  const assignedDuringThisWeekCount = allSubTasks.filter(t => {
    const cD = wrExtractDateIso_(t.created_at);
    const uD = wrExtractDateIso_(t.updated_at);
    return parseAssignees_(t.assignee).length > 0 && cD && cD < bounds.weekStart && inRange(uD, bounds.weekStart, bounds.weekEnd);
  }).length;
  const estLastWeekUnassigned = Math.max(0, unassignedAll.length - newUnassignedThisWeek.length + assignedDuringThisWeekCount);

  // ส่วนที่ 1: ความคืบหน้าตามกลุ่มงาน (MainTasks)
  const groupMap = {};
  curW.inScope.forEach(t => {
    const mid = String(t.main_task_id || '');
    const mt = mainMap[mid];
    if (!groupMap[mid]) {
      groupMap[mid] = {
        main_task_id: mid,
        seq_no: mt ? Number(mt.seq_no || 0) : 999,
        title: mt ? String(mt.title || mid) : mid,
        label: mt ? (mt.seq_no + ' ' + mt.title) : mid,
        done: 0,
        total: 0
      };
    }
    groupMap[mid].total++;
    if (curW.doneIds[String(t.task_id)]) groupMap[mid].done++;
  });
  const groups = Object.keys(groupMap).map(k => {
    const g = groupMap[k];
    g.pct = g.total > 0 ? Math.round((g.done / g.total) * 100) : 0;
    return g;
  }).sort((a, b) => (b.pct - a.pct) || (b.total - a.total) || (a.seq_no - b.seq_no));

  // ภาพหลักฐานทั้งหมดในสัปดาห์นี้ + แยกรายบุคคล
  let totalPhotosWeek = 0;
  const photosByPerson = {};
  allLogs.forEach(l => {
    const ld = wrExtractDateIso_(l.timestamp);
    if (!inRange(ld, bounds.weekStart, bounds.weekEnd)) return;
    const cnt = wrCountLogImages_(l);
    if (cnt <= 0) return;
    totalPhotosWeek += cnt;
    const by = String(l.updated_by || '').trim();
    if (by) photosByPerson[by] = (photosByPerson[by] || 0) + cnt;
  });

  // ชั่วโมงทำงานจริงรวม + อัตราตรงเวลา + งานรอตรวจรับ
  let totalWorkMinutes = 0;
  const workMinByPerson = {};
  let onTimeWithDue = 0;
  let onTimeDone = 0;

  curW.inScope.forEach(t => {
    const tid = String(t.task_id || '');
    const tLogs = logsByTask[tid] || [];
    const assignees = parseAssignees_(t.assignee);
    const primaryStaff = assignees[0] || '';
    const mins = wrComputeTaskActualMinutes_(primaryStaff, tLogs, attIdx, workCfg);
    if (mins > 0) {
      totalWorkMinutes += mins;
      if (assignees.length) {
        assignees.forEach(name => {
          workMinByPerson[name] = (workMinByPerson[name] || 0) + mins;
        });
      }
    }
    if (curW.doneIds[tid]) {
      const dueD = wrExtractDateIso_(t.due_date);
      if (dueD) {
        onTimeWithDue++;
        let doneD = wrExtractDateIso_(t.updated_at);
        const doneLog = tLogs.slice().reverse().find(l => {
          const sa = String(l.status_after || '').trim();
          return sa === 'เสร็จสิ้น' || sa === 'รอตรวจรับ';
        });
        if (doneLog) doneD = wrExtractDateIso_(doneLog.timestamp) || doneD;
        if (doneD && doneD <= dueD) onTimeDone++;
      }
    }
  });

  const pendingReviewTasks = openTasksAll.filter(t => String(t.status || '').trim() === 'รอตรวจรับ');
  const onTimePct = onTimeWithDue > 0 ? Math.round((onTimeDone / onTimeWithDue) * 100) : null;

  // ส่วนที่ 2A: ต้องติดตาม (งานค้างในสัปดาห์นี้)
  const pendingInScope = curW.inScope.filter(t => !curW.doneIds[String(t.task_id)]);
  const overdueItems = [];
  const waitingItems = [];
  const decisionItems = [];
  const notStartedMap = {};

  pendingInScope.forEach(t => {
    const st = String(t.status || '').trim();
    const dueD = wrExtractDateIso_(t.due_date);
    const isOverdue = Boolean(dueD && dueD < bounds.weekEnd);
    const assignStr = formatAssigneesDisplay_(t.assignee) || 'ยังไม่มอบหมาย';
    const itemObj = {
      task_id: String(t.task_id || ''),
      description: String(t.description || '').trim(),
      assignee: assignStr,
      location: String(t.location || '').trim(),
      status: st,
      due_date: dueD,
      dueLabel: dueD ? wrFmtShortTh_(dueD) : ''
    };
    if (isOverdue) {
      overdueItems.push(itemObj);
    } else if (st === 'รออะไหล่' || st === 'ติดปัญหา') {
      waitingItems.push(itemObj);
    } else if (st === 'รอตัดสินใจ') {
      decisionItems.push(itemObj);
    } else if (parseAssignees_(t.assignee).length > 0 && (st === 'รอดำเนินการ' || st === 'รอเริ่มงาน' || st === 'นัดหมายล่วงหน้า' || st === 'รออนุมัติแผน')) {
      if (!notStartedMap[assignStr]) notStartedMap[assignStr] = [];
      notStartedMap[assignStr].push(itemObj);
    }
  });

  const notStartedByStaff = Object.keys(notStartedMap).map(name => ({
    staffName: name,
    count: notStartedMap[name].length,
    items: notStartedMap[name]
  })).sort((a, b) => b.count - a.count);

  // ส่วนที่ 2B: ยังไม่มอบหมาย + กลุ่มงานค้างสูงสุด + จุดแจ้งเตือนผิดปกติ
  const unassGroupCount = {};
  unassignedAll.forEach(t => {
    const mid = String(t.main_task_id || '');
    const mt = mainMap[mid];
    const lbl = mt ? (mt.seq_no + ' ' + mt.title) : mid;
    unassGroupCount[lbl] = (unassGroupCount[lbl] || 0) + 1;
  });
  const topUnassignedGroups = Object.keys(unassGroupCount)
    .map(k => ({ label: k, count: unassGroupCount[k] }))
    .sort((a, b) => b.count - a.count)
    .slice(0, 5);

  const newUnassignedItems = newUnassignedThisWeek.map(t => {
    const mt = mainMap[String(t.main_task_id || '')];
    return {
      description: String(t.description || '').trim(),
      seqNo: mt ? mt.seq_no : '',
      location: String(t.location || '').trim()
    };
  });

  // ตรวจจับความผิดปกติ / จุดควรตรวจสอบ (งานรอตรวจรับค้าง หรือ งานเลยกำหนดเก่านอกสัปดาห์นี้ หรือ งานซ่อมซ้ำ)
  const oldOverdueTasks = openTasksAll.filter(t => {
    const dueD = wrExtractDateIso_(t.due_date);
    const inCur = curW.inScope.some(x => String(x.task_id) === String(t.task_id));
    return !inCur && dueD && dueD < bounds.weekStart;
  });
  let alertTitle = '';
  let alertText = '';
  if (pendingReviewTasks.length > 0) {
    alertTitle = 'รอตรวจรับค้าง ' + pendingReviewTasks.length + ' งาน';
    alertText = pendingReviewTasks.slice(0, 3).map(t => String(t.description || '').trim() + ' (' + (formatAssigneesDisplay_(t.assignee) || '-') + ')').join(', ') +
      (pendingReviewTasks.length > 3 ? ' และอีก ' + (pendingReviewTasks.length - 3) + ' งาน' : '');
  } else if (oldOverdueTasks.length > 0) {
    alertTitle = 'งานเลยกำหนดสะสมจากสัปดาห์ก่อน ' + oldOverdueTasks.length + ' งาน';
    alertText = oldOverdueTasks.slice(0, 3).map(t => String(t.description || '').trim() + ' (' + (formatAssigneesDisplay_(t.assignee) || 'ยังไม่มอบหมาย') + ')').join(', ') +
      (oldOverdueTasks.length > 3 ? ' และอีก ' + (oldOverdueTasks.length - 3) + ' งาน' : '') + ' — ควรตรวจสอบและปิดหรืออัปเดตสถานะ';
  }

  // ส่วนที่ 3: ผลงานรายบุคคล
  const staffStatsMap = {};
  curW.inScope.forEach(t => {
    const tid = String(t.task_id || '');
    const assignees = parseAssignees_(t.assignee);
    const isDone = Boolean(curW.doneIds[tid]);
    const st = String(t.status || '').trim();
    const dueD = wrExtractDateIso_(t.due_date);
    const isOv = !isDone && Boolean(dueD && dueD < bounds.weekEnd);
    const isNotStarted = !isDone && (st === 'รอดำเนินการ' || st === 'รอเริ่มงาน');
    assignees.forEach(name => {
      if (!staffStatsMap[name]) {
        staffStatsMap[name] = {
          name: name,
          role: staffRoleMap[name] || 'STAFF',
          assigned: 0,
          finished: 0,
          pct: 0,
          photos: photosByPerson[name] || 0,
          workMinutes: workMinByPerson[name] || 0,
          workHoursStr: wrFmtHoursTh_(workMinByPerson[name] || 0),
          overdueCount: 0,
          notStartedCount: 0
        };
      }
      staffStatsMap[name].assigned++;
      if (isDone) staffStatsMap[name].finished++;
      if (isOv) staffStatsMap[name].overdueCount++;
      if (isNotStarted) staffStatsMap[name].notStartedCount++;
    });
  });

  const staffPerformance = Object.keys(staffStatsMap).map(k => {
    const s = staffStatsMap[k];
    s.pct = s.assigned > 0 ? Math.round((s.finished / s.assigned) * 100) : 0;
    return s;
  }).sort((a, b) => (b.assigned - a.assigned) || (b.finished - a.finished));

  const photoOnlyStaff = Object.keys(photosByPerson)
    .filter(name => !staffStatsMap[name] && photosByPerson[name] > 0)
    .map(name => ({ name: name, photos: photosByPerson[name] }))
    .sort((a, b) => b.photos - a.photos);

  // ส่วนที่ 4: การลงเวลาเข้า-ออกงาน (สัปดาห์นี้ vs สัปดาห์ก่อน)
  const evalAttendance = (wStart, wEnd) => {
    const daysSet = {};
    let inCnt = 0, outCnt = 0, leaveCnt = 0;
    const byStaff = {};
    allAttendance.forEach(a => {
      const ms = wrParseTsMs_(a.timestamp);
      if (!isFinite(ms)) return;
      const dayIso = wrDateToIso_(new Date(ms));
      if (!inRange(dayIso, wStart, wEnd)) return;
      daysSet[dayIso] = true;
      const name = String(a.staff_name || '').trim() || 'ไม่ระบุ';
      const act = String(a.action || '').trim().toLowerCase();
      if (!byStaff[name]) byStaff[name] = {};
      if (!byStaff[name][dayIso]) byStaff[name][dayIso] = { inStr: '', outStr: '', leave: false };
      const hm = wrPad2_(new Date(ms).getHours()) + ':' + wrPad2_(new Date(ms).getMinutes());
      if (act === 'มา' || act.indexOf('in') !== -1) {
        inCnt++;
        if (!byStaff[name][dayIso].inStr) byStaff[name][dayIso].inStr = hm;
      } else if (act === 'กลับ' || act.indexOf('out') !== -1) {
        outCnt++;
        byStaff[name][dayIso].outStr = hm;
      } else {
        leaveCnt++;
        byStaff[name][dayIso].leave = true;
      }
    });
    return {
      daysCount: Object.keys(daysSet).length,
      inCount: inCnt,
      outCount: outCnt,
      leaveCount: leaveCnt,
      byStaff: byStaff
    };
  };

  const attCur = evalAttendance(bounds.weekStart, bounds.weekEnd);
  const attPrev = evalAttendance(bounds.prevWeekStart, bounds.prevWeekEnd);

  const staffAttNotes = [];
  const noRecordNames = [];
  const trackedNames = Array.from(new Set(
    staffPerformance.map(s => s.name).concat(Object.keys(attCur.byStaff))
  ));
  trackedNames.forEach(name => {
    const daysObj = attCur.byStaff[name];
    if (!daysObj) {
      if (staffStatsMap[name]) noRecordNames.push(name);
      return;
    }
    const dayKeys = Object.keys(daysObj).sort();
    const fullDays = dayKeys.filter(d => daysObj[d].inStr && daysObj[d].outStr);
    if (fullDays.length >= 2) {
      staffAttNotes.push(name + ' เข้า-ออกครบ ' + fullDays.map(d => wrIsoToDate_(d).getDate()).join(', ') + ' ' + WR_MONTHS_TH_[wrIsoToDate_(fullDays[fullDays.length - 1]).getMonth()]);
    } else if (fullDays.length === 1) {
      const d = fullDays[0];
      staffAttNotes.push(name + ' ' + wrFmtShortTh_(d) + ' ' + daysObj[d].inStr + '–' + daysObj[d].outStr);
    } else {
      const inOnly = dayKeys.filter(d => daysObj[d].inStr).length;
      if (inOnly > 0) staffAttNotes.push(name + ' ลงเข้า ' + inOnly + ' วัน (ยังไม่ลงออก)');
    }
  });

  let attCompText = '';
  if (attCur.daysCount > attPrev.daysCount || attCur.outCount > attPrev.outCount) {
    attCompText = 'ดีขึ้นจากสัปดาห์ก่อนที่มีข้อมูล ' + attPrev.daysCount + ' วัน (ลงออก ' + attPrev.outCount + ' ครั้ง)';
  } else if (attCur.daysCount < attPrev.daysCount) {
    attCompText = 'ลดลงจากสัปดาห์ก่อนที่มีข้อมูล ' + attPrev.daysCount + ' วัน (เข้า ' + attPrev.inCount + ' / ออก ' + attPrev.outCount + ' ครั้ง)';
  } else {
    attCompText = 'ใกล้เคียงสัปดาห์ก่อน (มีข้อมูล ' + attPrev.daysCount + ' วัน, ลงเข้า ' + attPrev.inCount + ' / ออก ' + attPrev.outCount + ' ครั้ง)';
  }

  // ส่วนที่ 5: คำนวณ Insights & ลำดับความสำคัญสัปดาห์หน้า (Deterministic 100%)
  const didWellParts = [];
  if (staffPerformance.length > 0) {
    const byPct = staffPerformance.slice().filter(s => s.finished > 0).sort((a, b) => (b.pct - a.pct) || (b.finished - a.finished));
    const byFinished = staffPerformance.slice().filter(s => s.finished > 0).sort((a, b) => (b.finished - a.finished) || (b.workMinutes - a.workMinutes));
    if (byPct.length) {
      const top1 = byPct[0];
      didWellParts.push(top1.name + ' (ปิด ' + top1.finished + '/' + top1.assigned + ' · ' + top1.pct + '%)');
    }
    if (byFinished.length && (!byPct.length || byFinished[0].name !== byPct[0].name)) {
      const top2 = byFinished[0];
      const hrs = top2.workMinutes > 0 ? ', ' + top2.workHoursStr : '';
      didWellParts.push(top2.name + ' (เสร็จมากสุด ' + top2.finished + ' งาน' + hrs + ')');
    } else if (byPct.length && byPct[0].workMinutes > 0) {
      didWellParts[0] = byPct[0].name + ' (ปิด ' + byPct[0].finished + '/' + byPct[0].assigned + ', ' + byPct[0].workHoursStr + ')';
    }
  }
  const didWellText = didWellParts.length
    ? didWellParts.join(', ')
    : (curW.finishedCount > 0 ? 'ปิดงานรวม ' + curW.finishedCount + ' งานในสัปดาห์นี้' : 'ยังไม่มีงานปิดในรอบสัปดาห์นี้');

  const needFollowParts = [];
  staffPerformance.forEach(s => {
    const reasons = [];
    if (s.overdueCount > 0) reasons.push('เลยกำหนด ' + s.overdueCount + ' งาน');
    if (s.notStartedCount > 0) reasons.push('ยังไม่เริ่ม ' + s.notStartedCount + ' งาน');
    if (reasons.length) needFollowParts.push(s.name + ' (' + reasons.join(', ') + ')');
  });
  const needFollowText = needFollowParts.length
    ? needFollowParts.slice(0, 3).join(', ')
    : 'ไม่มีช่างที่มีงานเลยกำหนดในสัปดาห์นี้';

  const priorities = [];
  // Priority 1: Overdue + Waiting parts
  const p1Parts = [];
  if (overdueItems.length) {
    p1Parts.push('ติดตาม ' + overdueItems[0].assignee + ' ปิดงาน "' + overdueItems[0].description + '" (เลยกำหนด ' + overdueItems[0].dueLabel + ')');
  }
  if (waitingItems.length) {
    p1Parts.push('จัดหาอะไหล่/แก้ปัญหา "' + waitingItems[0].description + '" ของ ' + waitingItems[0].assignee + (waitingItems[0].dueLabel ? ' (กำหนด ' + waitingItems[0].dueLabel + ')' : ''));
  }
  if (p1Parts.length) {
    priorities.push(p1Parts.join(' และ '));
  } else if (pendingReviewTasks.length) {
    priorities.push('ตรวจรับงานที่ช่างส่งเสร็จแล้ว ' + pendingReviewTasks.length + ' งาน เพื่อปิดงานในระบบให้ครบ 100%');
  } else {
    priorities.push('รักษามาตรฐานการปิดงานให้ตรงกำหนดและกระตุ้นให้ลงเวลาเข้า-ออกงานครบทุกวัน');
  }

  // Priority 2: Not started + New unassigned
  const p2Parts = [];
  if (notStartedByStaff.length) {
    p2Parts.push('ติดตาม ' + notStartedByStaff[0].count + ' งานของ ' + notStartedByStaff[0].staffName + ' ที่ยังไม่เริ่ม');
  }
  if (newUnassignedItems.length) {
    p2Parts.push('มอบหมาย ' + newUnassignedItems.length + ' งานใหม่สัปดาห์นี้ที่ยังไม่มีผู้รับผิดชอบ');
  }
  if (p2Parts.length) {
    priorities.push(p2Parts.join(' และ '));
  } else {
    priorities.push('ติดตามงานที่อยู่ระหว่างดำเนินการให้แล้วเสร็จตามแผนในสัปดาห์หน้า');
  }

  // Priority 3: Decisions + Unassigned Backlog
  const p3Parts = [];
  if (decisionItems.length) {
    p3Parts.push('ตัดสินใจเรื่อง "' + decisionItems[0].description + '"' + (decisionItems.length > 1 ? ' และอีก ' + (decisionItems.length - 1) + ' งาน' : ''));
  }
  if (unassignedAll.length > 0) {
    const topStr = topUnassignedGroups.slice(0, 3).map(g => g.label.split(' ')[0]).join(', ');
    p3Parts.push('ทยอยมอบหมายงานค้าง ' + unassignedAll.length + ' งาน' + (topStr ? ' (เริ่มกลุ่ม ' + topStr + ')' : ''));
  }
  if (alertTitle && !decisionItems.length) {
    p3Parts.push('ตรวจสอบ ' + alertTitle);
  }
  if (p3Parts.length) {
    priorities.push(p3Parts.join(', '));
  } else {
    priorities.push('วางแผนงานบำรุงรักษาเชิงป้องกันและตรวจสอบความพร้อมอุปกรณ์ล่วงหน้า');
  }

  const report = {
    orgName: orgName,
    codePrefix: codePrefix,
    weekStart: bounds.weekStart,
    weekEnd: bounds.weekEnd,
    prevWeekStart: bounds.prevWeekStart,
    prevWeekEnd: bounds.prevWeekEnd,
    weekLabelEn: bounds.weekLabelEn,
    weekLabelTh: bounds.weekLabelTh,
    prevWeekLabelTh: bounds.prevWeekLabelTh,
    generatedAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd MMM yyyy HH:mm'),
    kpis: {
      inScope: curW.inScope.length,
      lastWeekInScope: prevW.inScope.length,
      finished: curW.finishedCount,
      finishedPct: curW.finishedPct,
      lastWeekFinishedPct: prevW.finishedPct,
      overdue: curW.overdueCount,
      lastWeekOverdue: prevW.overdueCount,
      unassigned: unassignedAll.length,
      lastWeekUnassigned: estLastWeekUnassigned
    },
    groups: groups,
    groupFooter: {
      photoCount: totalPhotosWeek,
      totalWorkMinutes: totalWorkMinutes,
      totalWorkHoursDec: (totalWorkMinutes / 60).toFixed(1),
      onTimeDone: onTimeDone,
      onTimeWithDue: onTimeWithDue,
      onTimePct: onTimePct,
      pendingReviewCount: pendingReviewTasks.length
    },
    followUps: {
      totalCount: pendingInScope.length,
      overdueItems: overdueItems,
      waitingItems: waitingItems,
      notStartedByStaff: notStartedByStaff,
      decisionItems: decisionItems
    },
    unassignedSummary: {
      newThisWeekCount: newUnassignedItems.length,
      newThisWeekItems: newUnassignedItems,
      totalCount: unassignedAll.length,
      lastWeekCount: estLastWeekUnassigned,
      topGroups: topUnassignedGroups,
      alertTitle: alertTitle,
      alertText: alertText
    },
    staffPerformance: staffPerformance,
    photoOnlyStaff: photoOnlyStaff,
    insights: {
      didWell: didWellText,
      needFollowUp: needFollowText,
      priorities: priorities.slice(0, 3),
      aiEnhanced: false
    },
    attendance: {
      daysWithRecords: attCur.daysCount,
      clockInCount: attCur.inCount,
      clockOutCount: attCur.outCount,
      leaveCount: attCur.leaveCount,
      staffNotes: staffAttNotes,
      noRecordNames: noRecordNames,
      prevDaysWithRecords: attPrev.daysCount,
      prevClockInCount: attPrev.inCount,
      prevClockOutCount: attPrev.outCount,
      comparisonText: attCompText
    }
  };

  // หากเปิดใช้งาน Gemini API ไว้และไม่ได้ปิด useAi → ให้ Gemini ช่วยเกลาส่วน Insights ให้อ่านลื่นแบบผู้บริหาร (fallback ทันทีหากล้มเหลว)
  if (opts.useAi !== false) {
    maybePolishWeeklyInsightsWithGemini_(report, settings);
  }

  return report;
}

/**
 * ใช้ Gemini ช่วยเกลาข้อความสรุปจุดเด่น / ควรติดตาม / ลำดับความสำคัญ 3 ข้อ (ทำงานเฉพาะเมื่อเปิด Gemini และใส่ API Key ไว้)
 */
function maybePolishWeeklyInsightsWithGemini_(report, settings) {
  try {
    const enabled = isTrue_(settings['GEMINI_OCR_ENABLED']);
    const apiKey = String(settings['GEMINI_API_KEY'] || '').trim();
    if (!enabled || !apiKey) return;
    const model = String(settings['GEMINI_MODEL'] || 'gemini-2.0-flash-lite').trim() || 'gemini-2.0-flash-lite';

    const compactFact = {
      org: report.orgName,
      week: report.weekLabelTh,
      kpi: report.kpis,
      overdue: report.followUps.overdueItems.slice(0, 4).map(x => x.description + ' (' + x.assignee + ', กำหนด ' + x.dueLabel + ')'),
      waiting: report.followUps.waitingItems.slice(0, 4).map(x => x.description + ' (' + x.assignee + ', ' + x.status + ')'),
      notStarted: report.followUps.notStartedByStaff.slice(0, 4).map(x => x.staffName + ': ' + x.count + ' งาน'),
      decision: report.followUps.decisionItems.slice(0, 3).map(x => x.description),
      unassignedNew: report.unassignedSummary.newThisWeekCount,
      unassignedTotal: report.unassignedSummary.totalCount,
      topUnassigned: report.unassignedSummary.topGroups.slice(0, 4),
      staff: report.staffPerformance.slice(0, 8).map(s => ({
        name: s.name, assigned: s.assigned, finished: s.finished, pct: s.pct, hours: s.workHoursStr, overdue: s.overdueCount, notStarted: s.notStartedCount
      })),
      draft: report.insights
    };

    const prompt =
      'คุณคือผู้ช่วยผู้บริหารฝ่ายอาคารสถานที่ กรุณาเกลาข้อความรายงานประจำสัปดาห์ให้กระชับ ชัดเจน เป็นภาษาไทยแบบผู้บริหาร ' +
      'โดยห้ามแต่งตัวเลขหรือชื่อคนใหม่ ให้ใช้เฉพาะข้อเท็จจริงจาก JSON นี้เท่านั้น และตอบกลับเป็น JSON ล้วนตามโครงสร้าง:\n' +
      '{"didWell":"...","needFollowUp":"...","priorities":["ข้อ1","ข้อ2","ข้อ3"]}\n' +
      'เงื่อนไข: แต่ละข้อไม่เกิน 140 ตัวอักษร, priorities ต้องมีครบ 3 ข้อ\nDATA:\n' + JSON.stringify(compactFact);

    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent?key=' + encodeURIComponent(apiKey);
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      payload: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { temperature: 0.2, maxOutputTokens: 500 }
      })
    });
    if (res.getResponseCode() < 200 || res.getResponseCode() >= 300) return;
    const body = JSON.parse(res.getContentText() || '{}');
    const rawText = (body.candidates && body.candidates[0] && body.candidates[0].content && body.candidates[0].content.parts && body.candidates[0].content.parts[0] && body.candidates[0].content.parts[0].text) || '';
    const m = rawText.match(/\{[\s\S]*\}/);
    if (!m) return;
    const parsed = JSON.parse(m[0]);
    if (parsed.didWell && typeof parsed.didWell === 'string') {
      report.insights.didWell = parsed.didWell.trim().slice(0, 220);
    }
    if (parsed.needFollowUp && typeof parsed.needFollowUp === 'string') {
      report.insights.needFollowUp = parsed.needFollowUp.trim().slice(0, 220);
    }
    if (Array.isArray(parsed.priorities) && parsed.priorities.length >= 3) {
      const cleanP = parsed.priorities.slice(0, 3).map(x => String(x || '').trim().slice(0, 220)).filter(Boolean);
      if (cleanP.length === 3) {
        report.insights.priorities = cleanP;
        report.insights.aiEnhanced = true;
      }
    }
  } catch (e) {
    Logger.log('maybePolishWeeklyInsightsWithGemini_ fallback: ' + e.message);
  }
}

/**
 * ออก Read-only Share Token (อายุ 30 วัน) สำหรับปุ่มเปิดดูใบ Infographic จาก LINE โดยไม่ต้องล็อกอินซ้ำ
 */
function issueWeeklyReportToken_(weekEndIso, insightsSnapshot) {
  const props = PropertiesService.getScriptProperties();
  let list = [];
  try { list = JSON.parse(props.getProperty('WEEKLY_REPORT_TOKENS_JSON') || '[]'); } catch (e) { list = []; }
  if (!Array.isArray(list)) list = [];
  const nowMs = Date.now();
  const maxAgeMs = 30 * 24 * 3600 * 1000;
  list = list.filter(x => x && x.token && (nowMs - Number(x.createdAt || 0)) < maxAgeMs);

  const token = Utilities.getUuid().replace(/-/g, '').slice(0, 24);
  list.unshift({
    token: token,
    weekEnd: String(weekEndIso || ''),
    createdAt: nowMs,
    insights: insightsSnapshot || null
  });
  if (list.length > 6) list = list.slice(0, 6);
  props.setProperty('WEEKLY_REPORT_TOKENS_JSON', JSON.stringify(list));
  return token;
}

function resolveWeeklyReportToken_(token) {
  const clean = String(token || '').trim();
  if (!clean) return null;
  const props = PropertiesService.getScriptProperties();
  let list = [];
  try { list = JSON.parse(props.getProperty('WEEKLY_REPORT_TOKENS_JSON') || '[]'); } catch (e) { return null; }
  const hit = list.find(x => x && x.token === clean);
  if (!hit) return null;
  if (Date.now() - Number(hit.createdAt || 0) > 30 * 24 * 3600 * 1000) return null;
  return hit;
}

/**
 * Render หน้า Standalone Weekly Infographic (เปิดจากปุ่มบนการ์ด LINE: ?mode=weekly&wt=...)
 */
function renderWeeklyInfographicPage_(weeklyToken) {
  const hit = resolveWeeklyReportToken_(weeklyToken);
  if (!hit) {
    return HtmlService.createHtmlOutput(
      '<!DOCTYPE html><html lang="th"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
      '<title>ลิงก์รายงานหมดอายุ</title><style>body{font-family:"Prompt","Sarabun",sans-serif;background:#f1f5f9;display:flex;align-items:center;justify-content:center;min-height:100vh;margin:0;padding:16px;}' +
      '.box{background:#fff;border-radius:16px;padding:28px;max-width:420px;text-align:center;box-shadow:0 10px 25px rgba(15,23,42,.08);}</style></head>' +
      '<body><div class="box"><div style="font-size:44px;">🔒</div><h2 style="margin:10px 0 6px;color:#0f172a;">ลิงก์ใบรายงานหมดอายุหรือไม่ถูกต้อง</h2>' +
      '<p style="color:#64748b;font-size:14px;line-height:1.6;">กรุณาเปิดดูใบรายงานประจำสัปดาห์ล่าสุดผ่านเมนู <b>ศูนย์รายงาน / PDF</b> ใน Web App ครับ</p></div></body></html>'
    ).setTitle('รายงานประจำสัปดาห์').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  const report = buildWeeklyReportPayload_(hit.weekEnd, { useAi: false });
  if (hit.insights && hit.insights.priorities && hit.insights.priorities.length) {
    report.insights = hit.insights;
  }
  return HtmlService.createHtmlOutput(buildWeeklyInfographicHtml_(report))
    .setTitle('Weekly Report — ' + report.orgName + ' (' + report.weekLabelEn + ')')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * สร้าง HTML ใบรายงาน Weekly Infographic 1 แผ่นเต็ม (รองรับเซฟ PNG 2x และพิมพ์ PDF)
 */
function buildWeeklyInfographicHtml_(r) {
  const esc = escapeHtml_;
  const barColor = pct => pct >= 60 ? '#10b981' : (pct > 0 ? '#f59e0b' : '#cbd5e1');

  const groupRowsHtml = r.groups.length
    ? r.groups.map(g =>
        '<div class="grp-row">' +
          '<div class="grp-name">' + esc(g.label) + '</div>' +
          '<div class="grp-track"><div class="grp-fill" style="width:' + Math.max(g.pct, g.pct > 0 ? 4 : 0) + '%;background:' + barColor(g.pct) + ';"></div></div>' +
          '<div class="grp-val">' + g.done + '/' + g.total + ' · ' + g.pct + '%</div>' +
        '</div>'
      ).join('')
    : '<div style="color:#64748b;font-size:13px;padding:8px 0;">ยังไม่มีงานในรอบสัปดาห์นี้</div>';

  const metaBits = [
    'ภาพหลักฐาน ' + r.groupFooter.photoCount + ' รูป',
    'ชั่วโมงทำงาน ' + r.groupFooter.totalWorkHoursDec + ' ชม.',
    r.groupFooter.onTimeWithDue > 0
      ? ('ตรงเวลา ' + r.groupFooter.onTimeDone + '/' + r.groupFooter.onTimeWithDue + ' งาน (' + r.groupFooter.onTimePct + '%)')
      : 'ตรงเวลา -',
    r.groupFooter.pendingReviewCount > 0
      ? ('รอตรวจรับ ' + r.groupFooter.pendingReviewCount + ' งาน')
      : 'ไม่มีงานรอตรวจรับ'
  ].join(' · ');

  const followCards = [];
  r.followUps.overdueItems.slice(0, 4).forEach(it => {
    followCards.push(
      '<div class="callout red"><div class="c-title">' + esc(it.description) + ' · ' + esc(it.assignee) + '</div>' +
      '<div class="c-sub">เลยกำหนด (' + esc(it.dueLabel) + ')' + (it.location ? ' · ' + esc(it.location) : '') + ' · ' + esc(it.status) + '</div></div>'
    );
  });
  r.followUps.waitingItems.slice(0, 3).forEach(it => {
    followCards.push(
      '<div class="callout amber"><div class="c-title">' + esc(it.description) + ' · ' + esc(it.assignee) + '</div>' +
      '<div class="c-sub">' + esc(it.status) + (it.location ? ' · ' + esc(it.location) : '') + (it.dueLabel ? ' · กำหนด ' + esc(it.dueLabel) : '') + '</div></div>'
    );
  });
  r.followUps.notStartedByStaff.slice(0, 3).forEach(grp => {
    const titles = grp.items.slice(0, 4).map(x => x.description + (x.location ? ' (' + x.location + ')' : '')).join(', ') +
      (grp.items.length > 4 ? ' และอีก ' + (grp.items.length - 4) + ' งาน' : '');
    followCards.push(
      '<div class="callout slate"><div class="c-title">' + esc(grp.staffName) + ' ยังไม่เริ่ม ' + grp.count + ' งาน:</div>' +
      '<div class="c-sub">' + esc(titles) + '</div></div>'
    );
  });
  r.followUps.decisionItems.slice(0, 2).forEach(it => {
    followCards.push(
      '<div class="callout purple"><div class="c-title">รอตัดสินใจ: ' + esc(it.description) + '</div>' +
      '<div class="c-sub">' + (it.location ? esc(it.location) + ' · ' : '') + esc(it.assignee) + '</div></div>'
    );
  });
  if (!followCards.length) {
    followCards.push('<div class="callout green"><div class="c-title">ไม่มีงานค้างที่ต้องติดตามเป็นพิเศษ 🎉</div><div class="c-sub">งานทุกชิ้นในรอบสัปดาห์นี้ดำเนินการตามแผน</div></div>');
  }

  const newUnassHtml = r.unassignedSummary.newThisWeekCount > 0
    ? '<div class="callout amber"><div class="c-title">สัปดาห์นี้ ' + r.unassignedSummary.newThisWeekCount + ' งาน:</div><div class="c-sub">' +
      esc(r.unassignedSummary.newThisWeekItems.slice(0, 4).map(x => x.description + (x.seqNo ? ' (' + x.seqNo + ')' : '')).join(', ')) +
      (r.unassignedSummary.newThisWeekItems.length > 4 ? ' และอีก ' + (r.unassignedSummary.newThisWeekItems.length - 4) + ' งาน' : '') + '</div></div>'
    : '<div class="c-sub" style="margin-bottom:8px;">สัปดาห์นี้ไม่มีงานใหม่ค้างมอบหมาย</div>';

  const topUnassStr = r.unassignedSummary.topGroups.map(g => g.label + ' (' + g.count + ')').join(', ');
  const diffUnass = r.unassignedSummary.totalCount - r.unassignedSummary.lastWeekCount;
  const unassTrend = diffUnass < 0 ? ('ลดจาก ' + r.unassignedSummary.lastWeekCount)
    : (diffUnass > 0 ? ('เพิ่มจาก ' + r.unassignedSummary.lastWeekCount) : ('เท่ากับสัปดาห์ก่อน ' + r.unassignedSummary.lastWeekCount));

  const alertHtml = r.unassignedSummary.alertTitle
    ? '<div class="callout rose" style="margin-top:8px;"><div class="c-title">🔎 ' + esc(r.unassignedSummary.alertTitle) + '</div><div class="c-sub">' + esc(r.unassignedSummary.alertText) + '</div></div>'
    : '';

  const staffRowsHtml = r.staffPerformance.length
    ? r.staffPerformance.map(s => {
        const pillCls = s.pct >= 70 ? 'pill-green' : (s.pct > 0 ? 'pill-amber' : 'pill-red');
        return '<tr>' +
          '<td style="font-weight:700;color:#0f172a;">' + esc(s.name) + '</td>' +
          '<td class="tc">' + s.assigned + '</td>' +
          '<td class="tc">' + s.finished + '</td>' +
          '<td class="tc"><span class="pill ' + pillCls + '">' + s.pct + '%</span></td>' +
          '<td class="tc">' + s.photos + '</td>' +
        '</tr>';
      }).join('')
    : '<tr><td colspan="5" class="tc" style="color:#64748b;padding:12px;">ยังไม่มีงานมอบหมายรายบุคคลในสัปดาห์นี้</td></tr>';

  const photoOnlyHtml = r.photoOnlyStaff.length
    ? '<div class="footnote">' + esc(r.photoOnlyStaff.map(p => p.name + ' (' + p.photos + ' รูป)').join(', ')) + ' ไม่มีงานมอบหมายสัปดาห์นี้ แต่มีการอัปโหลดภาพหลักฐานเข้าระบบ</div>'
    : '';

  const attNotesHtml = [];
  if (r.attendance.staffNotes.length) attNotesHtml.push('<b>' + esc(r.attendance.staffNotes.slice(0, 6).join(' · ')) + '</b>');
  if (r.attendance.noRecordNames.length) attNotesHtml.push('ไม่มีบันทึก: ' + esc(r.attendance.noRecordNames.join(', ')));

  const prioritiesHtml = r.insights.priorities.map((p, idx) =>
    '<div class="prio-row"><span class="prio-num">' + (idx + 1) + '</span><div class="prio-txt">' + esc(p) + '</div></div>'
  ).join('');

  const fileSafeName = 'WeeklyReport_' + r.codePrefix + '_' + r.weekStart + '.png';

  return '<!DOCTYPE html><html lang="th"><head><meta charset="utf-8">' +
    '<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>' +
    '<link href="https://fonts.googleapis.com/css2?family=Prompt:wght@400;600;700;800&family=Sarabun:wght@400;600;700&display=swap" rel="stylesheet">' +
    '<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>' +
    '<style>' +
      '*{box-sizing:border-box;}' +
      'body{margin:0;padding:16px 12px 40px;background:#e2e8f0;font-family:"Sarabun","Prompt",sans-serif;color:#1e293b;}' +
      '.toolbar{max-width:760px;margin:0 auto 14px;display:flex;flex-wrap:wrap;gap:8px;justify-content:flex-end;}' +
      '.tbtn{border:none;border-radius:10px;padding:9px 16px;font-family:"Prompt",sans-serif;font-size:13px;font-weight:700;cursor:pointer;box-shadow:0 2px 6px rgba(15,23,42,.12);}' +
      '.tbtn-png{background:#0f766e;color:#fff;} .tbtn-pdf{background:#1d4ed8;color:#fff;}' +
      '.sheet{max-width:760px;margin:0 auto;background:#f1f5f9;border-radius:20px;overflow:hidden;box-shadow:0 18px 40px rgba(15,23,42,.15);}' +
      '.hero{background:linear-gradient(135deg,#0f766e 0%,#0284c7 55%,#1d4ed8 100%);color:#fff;padding:24px 26px 22px;}' +
      '.hero-badge{display:inline-block;background:rgba(255,255,255,.18);border:1px solid rgba(255,255,255,.28);border-radius:999px;padding:4px 12px;font-family:"Prompt",sans-serif;font-size:11px;font-weight:700;letter-spacing:.4px;}' +
      '.hero h1{margin:10px 0 4px;font-family:"Prompt",sans-serif;font-size:28px;font-weight:800;line-height:1.15;}' +
      '.hero-sub{font-size:14px;opacity:.92;}' +
      '.body{padding:18px 20px 22px;display:flex;flex-direction:column;gap:14px;}' +
      '.kpi-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;}' +
      '.kpi{background:#fff;border-radius:14px;padding:14px 10px 12px;text-align:center;box-shadow:0 2px 6px rgba(15,23,42,.05);border-bottom:4px solid #cbd5e1;}' +
      '.kpi.k-blue{border-bottom-color:#2563eb;} .kpi.k-green{border-bottom-color:#10b981;} .kpi.k-red{border-bottom-color:#ef4444;} .kpi.k-amber{border-bottom-color:#f59e0b;}' +
      '.kpi-num{font-family:"Prompt",sans-serif;font-size:30px;font-weight:800;line-height:1.1;}' +
      '.k-blue .kpi-num{color:#2563eb;} .k-green .kpi-num{color:#059669;} .k-red .kpi-num{color:#dc2626;} .k-amber .kpi-num{color:#d97706;}' +
      '.kpi-lbl{font-family:"Prompt",sans-serif;font-size:13px;font-weight:700;color:#0f172a;margin-top:4px;}' +
      '.kpi-sub{font-size:11px;color:#64748b;margin-top:2px;}' +
      '.card{background:#fff;border-radius:14px;padding:16px 18px;box-shadow:0 2px 6px rgba(15,23,42,.05);border-top:3px solid #0284c7;}' +
      '.card.c-red{border-top-color:#ef4444;} .card.c-amber{border-top-color:#f59e0b;} .card.c-purple{border-top-color:#6366f1;} .card.c-teal{border-top-color:#0d9488;} .card.c-blue{border-top-color:#2563eb;}' +
      '.card-title{font-family:"Prompt",sans-serif;font-size:15px;font-weight:800;color:#0f172a;margin:0 0 12px;}' +
      '.grp-row{display:grid;grid-template-columns:195px 1fr 82px;align-items:center;gap:10px;margin-bottom:7px;font-size:13px;}' +
      '.grp-name{font-weight:600;color:#334155;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}' +
      '.grp-track{height:11px;background:#e2e8f0;border-radius:999px;overflow:hidden;}' +
      '.grp-fill{height:100%;border-radius:999px;}' +
      '.grp-val{text-align:right;font-family:"Prompt",sans-serif;font-size:12px;font-weight:700;color:#0f172a;}' +
      '.meta-line{margin-top:10px;padding-top:8px;border-top:1px solid #f1f5f9;font-size:12px;color:#64748b;}' +
      '.two-col{display:grid;grid-template-columns:1fr 1fr;gap:12px;}' +
      '.callout{border-left:4px solid #94a3b8;background:#f8fafc;border-radius:8px;padding:8px 10px;margin-bottom:8px;}' +
      '.callout.red{border-left-color:#ef4444;background:#fef2f2;} .callout.amber{border-left-color:#f59e0b;background:#fffbeb;}' +
      '.callout.purple{border-left-color:#8b5cf6;background:#f5f3ff;} .callout.rose{border-left-color:#e11d48;background:#fff1f2;}' +
      '.callout.green{border-left-color:#10b981;background:#ecfdf5;} .callout.slate{border-left-color:#64748b;background:#f8fafc;}' +
      '.c-title{font-size:13px;font-weight:700;color:#0f172a;line-height:1.35;}' +
      '.c-sub{font-size:12px;color:#475569;line-height:1.4;margin-top:2px;}' +
      'table.stbl{width:100%;border-collapse:collapse;font-size:13px;}' +
      'table.stbl th{text-align:left;color:#64748b;font-weight:700;font-size:12px;padding:6px 8px;border-bottom:1.5px solid #e2e8f0;}' +
      'table.stbl td{padding:7px 8px;border-bottom:1px solid #f1f5f9;}' +
      '.tc{text-align:center !important;}' +
      '.pill{display:inline-block;padding:2px 9px;border-radius:999px;font-family:"Prompt",sans-serif;font-size:11px;font-weight:700;}' +
      '.pill-green{background:#dcfce7;color:#15803d;} .pill-amber{background:#fef3c7;color:#b45309;} .pill-red{background:#fee2e2;color:#b91c1c;}' +
      '.footnote{font-size:11.5px;color:#64748b;margin-top:8px;}' +
      '.hl-box{border-radius:10px;padding:8px 12px;font-size:13px;margin-top:8px;line-height:1.45;}' +
      '.hl-good{background:#ecfdf5;border:1px solid #a7f3d0;color:#065f46;}' +
      '.hl-warn{background:#fffbeb;border:1px solid #fde68a;color:#92400e;}' +
      '.prio-row{display:flex;align-items:flex-start;gap:10px;margin-bottom:9px;}' +
      '.prio-num{flex:0 0 24px;height:24px;border-radius:50%;background:#2563eb;color:#fff;font-family:"Prompt",sans-serif;font-size:12px;font-weight:800;display:flex;align-items:center;justify-content:center;}' +
      '.prio-txt{font-size:13.5px;color:#1e293b;line-height:1.45;}' +
      '.footer{background:#1e293b;color:#cbd5e1;font-size:11.5px;padding:12px 20px;text-align:center;}' +
      '@media (max-width:640px){.kpi-grid{grid-template-columns:repeat(2,1fr);}.two-col{grid-template-columns:1fr;}.grp-row{grid-template-columns:125px 1fr 72px;}}' +
      '@media print{body{background:#fff;padding:0;}.toolbar{display:none;}.sheet{box-shadow:none;border-radius:0;}}' +
    '</style></head><body>' +
    '<div class="toolbar">' +
      '<button class="tbtn tbtn-png" id="btnPng" onclick="downloadPng()">🖼️ บันทึกเป็นรูปภาพ PNG</button>' +
      '<button class="tbtn tbtn-pdf" onclick="window.print()">🖨️ พิมพ์ / บันทึก PDF</button>' +
    '</div>' +
    '<div class="sheet" id="weeklyCardRoot">' +
      '<div class="hero">' +
        '<div class="hero-badge">📅 WEEKLY REPORT · ' + esc(r.weekLabelEn) + '</div>' +
        '<h1>' + esc(r.orgName) + ' Weekly</h1>' +
        '<div class="hero-sub">สรุปรายงานประจำสัปดาห์ (' + esc(r.weekLabelTh) + ')' + (r.insights.aiEnhanced ? ' · ✨ Gemini Summary' : '') + '</div>' +
      '</div>' +
      '<div class="body">' +
        '<div class="kpi-grid">' +
          '<div class="kpi k-blue"><div class="kpi-num">' + r.kpis.inScope + '</div><div class="kpi-lbl">งานในสัปดาห์นี้</div><div class="kpi-sub">สัปดาห์ก่อน ' + r.kpis.lastWeekInScope + '</div></div>' +
          '<div class="kpi k-green"><div class="kpi-num">' + r.kpis.finished + '</div><div class="kpi-lbl">เสร็จแล้ว (' + r.kpis.finishedPct + '%)</div><div class="kpi-sub">สัปดาห์ก่อน ' + r.kpis.lastWeekFinishedPct + '%</div></div>' +
          '<div class="kpi k-red"><div class="kpi-num">' + r.kpis.overdue + '</div><div class="kpi-lbl">เลยกำหนด</div><div class="kpi-sub">สัปดาห์ก่อน ' + r.kpis.lastWeekOverdue + '</div></div>' +
          '<div class="kpi k-amber"><div class="kpi-num">' + r.kpis.unassigned + '</div><div class="kpi-lbl">ยังไม่มอบหมาย</div><div class="kpi-sub">สัปดาห์ก่อน ' + r.kpis.lastWeekUnassigned + '</div></div>' +
        '</div>' +
        '<div class="card">' +
          '<div class="card-title">📊 ความคืบหน้าตามกลุ่มงาน (Finished by group)</div>' +
          groupRowsHtml +
          '<div class="meta-line">' + esc(metaBits) + '</div>' +
        '</div>' +
        '<div class="two-col">' +
          '<div class="card c-red"><div class="card-title">⚠️ ต้องติดตาม (' + r.followUps.totalCount + ' งานค้าง)</div>' + followCards.join('') + '</div>' +
          '<div class="card c-amber"><div class="card-title">📋 ยังไม่มอบหมาย</div>' + newUnassHtml +
            '<div class="c-sub"><b>รวมทั้งหมด ' + r.unassignedSummary.totalCount + ' งาน</b> (' + esc(unassTrend) + ')' +
              (topUnassStr ? '<br>มากสุด: ' + esc(topUnassStr) : '') +
            '</div>' + alertHtml +
          '</div>' +
        '</div>' +
        '<div class="card c-purple">' +
          '<div class="card-title">👷 ผลงานรายบุคคล (Each person\'s week)</div>' +
          '<table class="stbl"><thead><tr><th>ช่าง</th><th class="tc">ได้รับมอบหมาย</th><th class="tc">เสร็จ</th><th class="tc">% ปิดงาน</th><th class="tc">รูป</th></tr></thead><tbody>' + staffRowsHtml + '</tbody></table>' +
          photoOnlyHtml +
          '<div class="hl-box hl-good"><b>🌟 ทำได้ดี:</b> ' + esc(r.insights.didWell) + '</div>' +
          '<div class="hl-box hl-warn"><b>🔎 ควรติดตาม:</b> ' + esc(r.insights.needFollowUp) + '</div>' +
        '</div>' +
        '<div class="card c-teal">' +
          '<div class="card-title">🕒 การลงเวลาเข้า-ออกงาน</div>' +
          '<div class="c-title">มีข้อมูล ' + r.attendance.daysWithRecords + ' วัน · ลงเวลาเข้า ' + r.attendance.clockInCount + ' ครั้ง · ลงเวลาออก ' + r.attendance.clockOutCount + ' ครั้ง' + (r.attendance.leaveCount > 0 ? ' · ลางาน ' + r.attendance.leaveCount + ' ครั้ง' : '') + '</div>' +
          (attNotesHtml.length ? '<div class="c-sub" style="margin-top:4px;">' + attNotesHtml.join(' · ') + '</div>' : '') +
          '<div class="c-sub" style="margin-top:4px;color:#0f766e;font-weight:600;">' + esc(r.attendance.comparisonText) + '</div>' +
        '</div>' +
        '<div class="card c-blue">' +
          '<div class="card-title">🎯 ลำดับความสำคัญสัปดาห์หน้า</div>' +
          prioritiesHtml +
        '</div>' +
      '</div>' +
      '<div class="footer">ข้อมูลจากศูนย์รายงาน ' + esc(r.orgName) + ' · เปรียบเทียบกับสัปดาห์ก่อน (' + esc(r.prevWeekLabelTh) + ') · อัปเดต ' + esc(r.generatedAt) + ' (Bangkok) · ' + APP_VERSION + '</div>' +
    '</div>' +
    '<script>' +
      'async function downloadPng(){' +
        'const btn=document.getElementById("btnPng"); const old=btn.textContent; btn.textContent="⏳ กำลังสร้างภาพ PNG..."; btn.disabled=true;' +
        'try{' +
          'const el=document.getElementById("weeklyCardRoot");' +
          'const canvas=await html2canvas(el,{scale:2,useCORS:true,backgroundColor:"#f1f5f9"});' +
          'const a=document.createElement("a"); a.download=' + JSON.stringify(fileSafeName) + '; a.href=canvas.toDataURL("image/png"); a.click();' +
        '}catch(e){alert("ไม่สามารถบันทึกภาพได้: "+e.message);}finally{btn.textContent=old;btn.disabled=false;}' +
      '}' +
    '</script></body></html>';
}

/**
 * Web App RPC: ดึงข้อมูลรายงานประจำสัปดาห์ (สำหรับแท็บที่ 9 ในศูนย์รายงาน)
 */
function getWeeklyReportData(token, refDateIso, useAi) {
  requireAuth_(token, 'SUPERVISOR');
  const report = buildWeeklyReportPayload_(refDateIso || '', { useAi: Boolean(useAi) });
  return { success: true, report: report };
}

/**
 * ดึงรายชื่อ LINE User ID / Group ID ผู้รับรายงานประจำสัปดาห์ตามการตั้งค่า WEEKLY_REPORT_RECIPIENTS
 */
function resolveWeeklyReportRecipients_(settings) {
  const mode = String((settings && settings['WEEKLY_REPORT_RECIPIENTS']) || 'ADMIN').trim().toUpperCase();
  const groupId = String((settings && settings['LINE_GROUP_ID']) || '').trim();
  const activeStaff = getSheetObjects_(SHEETS.STAFF)
    .filter(s => isTrue_(s.is_active) && isValidLineTargetId_(s.line_user_id));

  const targets = [];
  if (mode === 'GROUP_ONLY') {
    if (isValidLineTargetId_(groupId)) targets.push(groupId);
  } else if (mode === 'ADMIN_AND_SUP') {
    activeStaff.forEach(s => {
      const r = String(s.role || '').trim().toUpperCase();
      if (r === 'ADMIN' || r === 'SUPERVISOR') targets.push(String(s.line_user_id).trim());
    });
  } else {
    // ค่าเริ่มต้น: ADMIN เท่านั้น (ประหยัดโควตา LINE Push สูงสุด)
    activeStaff.forEach(s => {
      if (String(s.role || '').trim().toUpperCase() === 'ADMIN') targets.push(String(s.line_user_id).trim());
    });
  }
  return Array.from(new Set(targets));
}

/**
 * ส่งรายงานประจำสัปดาห์ (Single Mega Flex Card + ลิงก์ใบ Infographic) เข้า LINE
 */
function dispatchWeeklyExecutiveReport_(refDateIso, options) {
  const opts = options || {};
  const settings = getSettingsMap_();
  const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  if (!channelToken) throw new Error('ยังไม่ได้ตั้งค่า LINE Channel Access Token');

  const recipients = resolveWeeklyReportRecipients_(settings);
  if (!recipients.length) {
    throw new Error('ไม่พบผู้รับที่มี LINE User ID ตามโหมดผู้รับที่ตั้งไว้ (กรุณาผูก LINE User ID ให้บัญชี Admin ในหน้าจัดการทีมงาน)');
  }

  const report = buildWeeklyReportPayload_(refDateIso || '', { useAi: opts.useAi !== false });
  const webAppUrl = String(settings['WEB_APP_URL'] || '').trim();
  let infographicUrl = '';
  if (webAppUrl && webAppUrl.indexOf('https://') === 0) {
    const shareToken = issueWeeklyReportToken_(report.weekEnd, report.insights);
    infographicUrl = webAppUrl + (webAppUrl.indexOf('?') === -1 ? '?' : '&') + 'mode=weekly&wt=' + encodeURIComponent(shareToken);
  }

  const flexMsg = buildWeeklyReportFlexMessage_(report, infographicUrl);
  const plainText = buildWeeklyReportPlainText_(report, infographicUrl);

  const pushItems = recipients.map(toId => ({
    toId: toId,
    messages: [flexMsg],
    fallbackCard: flexMsg,
    plainText: plainText.slice(0, 4500)
  }));

  const delivery = { targetCount: 0, sentCount: 0, errors: [] };
  sendLinePushParallel_(channelToken, pushItems, delivery);
  const sentCount = Number(delivery.sentCount) || 0;
  const failedCount = Math.max(0, recipients.length - sentCount);

  return {
    success: sentCount > 0,
    sentCount: sentCount,
    totalTargets: recipients.length,
    failedCount: failedCount,
    errors: delivery.errors || [],
    infographicUrl: infographicUrl,
    weekLabelTh: report.weekLabelTh,
    aiEnhanced: Boolean(report.insights.aiEnhanced)
  };
}

/**
 * Web App RPC: ส่งรายงานประจำสัปดาห์เข้า LINE ทันที (ปุ่มทดสอบ/ส่งด่วน)
 */
function sendWeeklyReportNow(token, refDateIso, useAi) {
  requireAuth_(token, 'SUPERVISOR');
  return dispatchWeeklyExecutiveReport_(refDateIso || '', { useAi: useAi !== false });
}

/**
 * ตรวจสอบและส่งรายงานประจำสัปดาห์อัตโนมัติ (ทำงานใน Trigger ทุก 15 นาที — ส่งจริงสัปดาห์ละ 1 ครั้งเท่านั้นตามวัน/เวลาที่ตั้งไว้)
 */
function maybeSendWeeklyExecutiveReport_(settings) {
  let lock = null;
  try {
    const enabledRaw = String((settings && settings['WEEKLY_REPORT_ENABLED']) || 'TRUE').trim().toUpperCase();
    if (enabledRaw === 'FALSE' || enabledRaw === 'OFF' || enabledRaw === '0') return;
    if (!isLinePushActive_(settings)) return;

    const targetDay = String((settings && settings['WEEKLY_REPORT_DAY']) || 'SAT').trim().toUpperCase();
    const targetHHmm = String((settings && settings['WEEKLY_REPORT_TIME']) || '18:00').trim();
    if (!/^\d{1,2}:\d{2}$/.test(targetHHmm)) return;

    // ใช้เวลาไทย (Asia/Bangkok) โดยตรง ป้องกันปัญหานาฬิกาเครื่อง Apps Script เป็น UTC/US Pacific
    const tz = 'Asia/Bangkok';
    const now = new Date();
    const todayIso = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    const todayDateObj = wrIsoToDate_(todayIso);
    const todayDowCode = WR_DAYS_CODE_[todayDateObj ? todayDateObj.getDay() : now.getDay()];
    if (todayDowCode !== targetDay) return;

    const parts = targetHHmm.split(':');
    const targetMins = Number(parts[0]) * 60 + Number(parts[1]);
    const nowMins = Number(Utilities.formatDate(now, tz, 'HH')) * 60 + Number(Utilities.formatDate(now, tz, 'mm'));
    if (nowMins < targetMins) return;

    // หากตั้งส่งวันอาทิตย์หรือวันจันทร์ → สรุปรอบสัปดาห์ (อาทิตย์–เสาร์) ที่เพิ่งจบไป; หากส่งวันศุกร์/เสาร์ (ค่าเริ่มต้น) → สรุปรอบสัปดาห์ปัจจุบัน
    let refIso = todayIso;
    if (todayDowCode === 'SUN') {
      refIso = wrAddDaysIso_(refIso, -1);
    } else if (todayDowCode === 'MON') {
      refIso = wrAddDaysIso_(refIso, -2);
    }
    const bounds = getSunSatWeekBounds_(refIso);
    const weekKey = bounds.weekStart;

    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('WEEKLY_REPORT_SENT_WEEK') === weekKey) return;

    // ล็อกกัน Trigger ซ้อนกันในรอบเดียวกัน
    if (typeof LockService !== 'undefined') {
      lock = LockService.getScriptLock();
      if (!lock.tryLock(5000)) return;
    }
    // ตรวจซ้ำหลังได้ Lock
    if (props.getProperty('WEEKLY_REPORT_SENT_WEEK') === weekKey) return;

    // กันยิงซ้ำกรณีส่งไม่ผ่าน (เช่น โควตาเต็ม 429): ลองใหม่ได้สูงสุด 2 ครั้งต่อสัปดาห์
    const failRaw = String(props.getProperty('WEEKLY_REPORT_FAIL_STATE') || '');
    const failParts = failRaw.split(':');
    const failCount = (failParts[0] === weekKey) ? (Number(failParts[1]) || 0) : 0;
    if (failCount >= 2) return;

    // นับครั้งนี้ไว้ก่อนแล้วปล่อยล็อก เพื่อไม่ให้คนอื่นรอระหว่างสร้างรายงานและส่ง LINE (ส่งสำเร็จจะล้างตัวนับด้านล่าง)
    props.setProperty('WEEKLY_REPORT_FAIL_STATE', weekKey + ':' + (failCount + 1));
    if (lock) {
      lock.releaseLock();
      lock = null;
    }

    const res = dispatchWeeklyExecutiveReport_(refIso, { useAi: true });
    if (res && res.sentCount > 0) {
      props.setProperty('WEEKLY_REPORT_SENT_WEEK', weekKey);
      props.deleteProperty('WEEKLY_REPORT_FAIL_STATE');
      Logger.log('✅ Weekly Executive Report sent (' + weekKey + ') to ' + res.sentCount + ' recipient(s)');
    } else {
      Logger.log('⚠️ Weekly Executive Report send failed (' + weekKey + ', attempt ' + (failCount + 1) + '): ' + JSON.stringify(res && res.errors));
    }
  } catch (e) {
    Logger.log('maybeSendWeeklyExecutiveReport_ warn: ' + e.message);
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch (le) {}
    }
  }
}


// ============================================================================
// 17. MOBILE TASK VIEWER ENGINE (LINE READ-ONLY TOKEN + FULL PHOTO GALLERY + 1-CLICK LIFF)
// ============================================================================

function mtvExtractDriveId_(urlOrId) {
  const s = String(urlOrId || '').trim();
  if (!s) return '';
  const m1 = s.match(/\/file\/d\/([a-zA-Z0-9_-]{15,})/);
  if (m1) return m1[1];
  const m2 = s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  if (m2) return m2[1];
  if (/^[a-zA-Z0-9_-]{20,}$/.test(s)) return s;
  return '';
}

function mtvBuildTaskPhotos_(task, taskLogs) {
  const photos = [];
  const seen = {};
  const addPhoto = (rawUrlOrId, meta) => {
    const raw = String(rawUrlOrId || '').trim();
    if (!raw) return;
    const fid = mtvExtractDriveId_(raw);
    const key = fid || raw;
    if (seen[key]) return;
    seen[key] = true;
    photos.push({
      fileId: fid,
      thumbSmallUrl: fid ? ('https://drive.google.com/thumbnail?id=' + fid + '&sz=w320') : raw,
      thumbUrl: fid ? ('https://drive.google.com/thumbnail?id=' + fid + '&sz=w1200') : raw,
      viewUrl: fid ? ('https://drive.google.com/file/d/' + fid + '/view') : raw,
      stepLabel: meta.stepLabel || 'ภาพประกอบ',
      updatedBy: meta.updatedBy || '',
      timestamp: meta.timestamp || '',
      note: meta.note || ''
    });
  };

  // 1) รูปภาพตอนเปิดงาน (initial_photo_url)
  const initRaw = String((task && task.initial_photo_url) || '').trim();
  if (initRaw) {
    let initList = [];
    if (initRaw.charAt(0) === '[') {
      try { initList = JSON.parse(initRaw); } catch (e) { initList = [initRaw]; }
    } else {
      initList = initRaw.split(/[\n,]+/).map(x => x.trim()).filter(Boolean);
    }
    initList.forEach(u => addPhoto(u, {
      stepLabel: '📷 รูปตอนเปิดงาน',
      updatedBy: String(task.assigned_by || '').trim(),
      timestamp: String(task.created_at || '').slice(0, 16),
      note: ''
    }));
  }

  // 2) รูปภาพจากทุกขั้นตอนใน TaskLogs
  (taskLogs || []).forEach(l => {
    let fids = [];
    let urls = [];
    try { fids = l.image_file_ids ? JSON.parse(l.image_file_ids) : []; } catch (e) { fids = []; }
    try { urls = l.image_urls ? JSON.parse(l.image_urls) : []; } catch (e) { urls = []; }
    const count = Math.max(Array.isArray(fids) ? fids.length : 0, Array.isArray(urls) ? urls.length : 0);
    for (let i = 0; i < count; i++) {
      const target = (Array.isArray(fids) && fids[i]) || (Array.isArray(urls) && urls[i]) || '';
      if (!target) continue;
      addPhoto(target, {
        stepLabel: String(l.step_type || l.status_after || 'อัปเดตงาน').trim(),
        updatedBy: String(l.updated_by || '').trim(),
        timestamp: String(l.timestamp || '').slice(0, 16),
        note: String(l.note || '').trim()
      });
    }
  });

  return photos;
}

function mtvReadTokenList_() {
  if (_REQ_MEMO_.mtvTokens) return _REQ_MEMO_.mtvTokens;
  try {
    if (typeof CacheService !== 'undefined') {
      const hit = CacheService.getScriptCache().get('MTV_TOKENS_CACHE_V1');
      if (hit) {
        const parsed = JSON.parse(hit);
        if (Array.isArray(parsed)) {
          _REQ_MEMO_.mtvTokens = parsed;
          return parsed;
        }
      }
    }
  } catch (e) {}
  let list = [];
  try {
    list = JSON.parse(PropertiesService.getScriptProperties().getProperty('MOBILE_TASK_TOKENS_JSON') || '[]');
  } catch (e) { list = []; }
  if (!Array.isArray(list)) list = [];
  _REQ_MEMO_.mtvTokens = list;
  try {
    if (typeof CacheService !== 'undefined') {
      CacheService.getScriptCache().put('MTV_TOKENS_CACHE_V1', JSON.stringify(list), 600);
    }
  } catch (e) {}
  return list;
}

/**
 * ออก Read-only Token อายุ 7 วัน (และนำ Token เดิมที่อายุยังไม่เกิน 24 ชม. กลับมาใช้ซ้ำโดยไม่ต้องเขียน ScriptProperties ใหม่!)
 */
function issueMobileTaskViewToken_(meta) {
  const m = meta || {};
  const vName = String(m.viewerName || '').trim();
  const vRole = String(m.viewerRole || 'STAFF').trim().toUpperCase();
  const vScope = String(m.scope || 'MY_TASKS').trim().toUpperCase();
  const vTarget = String(m.targetStaffName || '').trim();
  const vTitle = String(m.title || 'รายการงาน').trim();

  const nowMs = Date.now();
  const ttlMs = 7 * 24 * 3600 * 1000; // 7 วัน
  const reuseWindowMs = 24 * 3600 * 1000; // ใช้ Token เดิมซ้ำภายใน 24 ชม. (Zero Write!)

  let list = mtvReadTokenList_().filter(x => x && x.token && (nowMs - Number(x.createdAt || 0)) < ttlMs);
  const reusable = list.find(x =>
    x.viewerName === vName &&
    x.viewerRole === vRole &&
    x.scope === vScope &&
    x.targetStaffName === vTarget &&
    x.title === vTitle &&
    (nowMs - Number(x.createdAt || 0)) < reuseWindowMs
  );
  if (reusable) return reusable.token;

  const token = Utilities.getUuid().replace(/-/g, '').slice(0, 24);
  list.unshift({
    token: token,
    viewerName: vName,
    viewerRole: vRole,
    scope: vScope,
    targetStaffName: vTarget,
    title: vTitle,
    createdAt: nowMs
  });
  if (list.length > 30) list = list.slice(0, 30);

  _REQ_MEMO_.mtvTokens = list;
  const serialized = JSON.stringify(list);
  PropertiesService.getScriptProperties().setProperty('MOBILE_TASK_TOKENS_JSON', serialized);
  try {
    if (typeof CacheService !== 'undefined') {
      CacheService.getScriptCache().put('MTV_TOKENS_CACHE_V1', serialized, 600);
    }
  } catch (e) {}
  return token;
}

function resolveMobileTaskViewToken_(token) {
  const clean = String(token || '').trim();
  if (!clean) return null;
  const list = mtvReadTokenList_();
  const hit = list.find(x => x && x.token === clean);
  if (!hit) return null;
  if (Date.now() - Number(hit.createdAt || 0) > 7 * 24 * 3600 * 1000) return null;
  return hit;
}

function mtvCanViewerSeeTask_(session, task) {
  if (!session || !task) return false;
  const role = String(session.viewerRole || 'STAFF').toUpperCase();
  if (role === 'ADMIN' || role === 'SUPERVISOR') return true;
  return Boolean(session.viewerName && isAssignedTo_(task.assignee, session.viewerName));
}

/**
 * สร้างชุดข้อมูลงานที่ได้รับอนุญาตสำหรับ Mobile Task Viewer
 */
function buildMobileTaskViewerData_(session, initialTaskId) {
  const settings = getSettingsMap_();
  const orgName = String(settings['ORG_NAME'] || 'งานอาคารสถานที่').trim();
  const psLiffId = String(settings['PHOTO_STAMP_LIFF_ID'] || '').trim();
  const todayIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const todayDate = new Date(todayIso + 'T00:00:00');

  const mainTasks = getCachedActiveMainTasks_();
  const mainMap = {};
  mainTasks.forEach(m => { mainMap[String(m.main_task_id)] = m; });

  const allSubTasks = getSheetObjects_(SHEETS.SUB_TASKS)
    .filter(t => Boolean(mainMap[String(t.main_task_id)]))
    .filter(t => String(t.status || '').trim() !== 'ยกเลิก');

  const role = String(session.viewerRole || 'STAFF').toUpperCase();
  const isSup = (role === 'ADMIN' || role === 'SUPERVISOR');
  const scope = String(session.scope || 'MY_TASKS').toUpperCase();

  let filtered = allSubTasks.filter(t => String(t.status || '').trim() !== 'เสร็จสิ้น');
  if (!isSup || scope === 'MY_TASKS') {
    filtered = filtered.filter(t => session.viewerName && isAssignedTo_(t.assignee, session.viewerName));
  } else if (scope === 'STAFF_TASKS' && session.targetStaffName) {
    filtered = filtered.filter(t => isAssignedTo_(t.assignee, session.targetStaffName));
  }

  if (scope === 'URGENT') {
    filtered = filtered.filter(t => t.priority === 'ด่วนมาก' || t.priority === 'ด่วน');
  } else if (scope === 'OVERDUE') {
    filtered = filtered.filter(t => t.due_date && String(t.due_date).slice(0, 10) < todayIso);
  } else if (scope === 'REVIEW') {
    filtered = filtered.filter(t => String(t.status || '').trim() === 'รอตรวจรับ');
  } else if (scope === 'BLOCKED') {
    filtered = filtered.filter(t => {
      const s = String(t.status || '').trim();
      return s === 'รออะไหล่' || s === 'ติดปัญหา' || s === 'รอตัดสินใจ';
    });
  }

  // หากเปิดลิงก์เจาะจง tid ที่เพิ่งปิดงานไปแล้ว (และมีสิทธิ์ดู) ให้รวมเข้ามาแสดงด้วยเพื่อไม่ให้ขึ้นไม่พบงาน
  const reqTid = String(initialTaskId || '').trim();
  if (reqTid && !filtered.some(t => String(t.task_id) === reqTid)) {
    const exactTask = allSubTasks.find(t => String(t.task_id) === reqTid);
    if (exactTask && mtvCanViewerSeeTask_(session, exactTask)) {
      filtered.unshift(exactTask);
    }
  }

  // ดึงเฉพาะ TaskLogs ของใบงานที่ผ่านการกรองแล้วเท่านั้น (ข้ามแถวของงานอื่นทันที 10x เร็วขึ้น!)
  const logsByTask = {};
  const targetTaskIds = {};
  filtered.forEach(t => { targetTaskIds[String(t.task_id || '').trim()] = true; });
  if (filtered.length > 0) {
    if (typeof SpreadsheetApp !== 'undefined') {
      const logSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.TASK_LOGS);
      if (logSheet && logSheet.getLastRow() > 1) {
        const rawRows = logSheet.getDataRange().getValues();
        for (let i = 1; i < rawRows.length; i++) {
          const r = rawRows[i];
          const tid = String(r[1] || '').trim();
          if (!targetTaskIds[tid]) continue;
          if (!logsByTask[tid]) logsByTask[tid] = [];
          logsByTask[tid].push({
            log_id: r[0],
            task_id: tid,
            main_task_id: r[2],
            step_type: r[3],
            status_after: r[4],
            note: r[5],
            updated_by: r[6],
            image_file_ids: r[7],
            image_urls: r[8],
            timestamp: (r[9] instanceof Date) ? formatDateTime_(r[9]) : String(r[9] || '')
          });
        }
      }
    } else {
      getSheetObjects_(SHEETS.TASK_LOGS).forEach(l => {
        const tid = String(l.task_id || '').trim();
        if (!targetTaskIds[tid]) return;
        if (!logsByTask[tid]) logsByTask[tid] = [];
        logsByTask[tid].push(l);
      });
    }
  }

  const enriched = filtered.map(t => {
    const tid = String(t.task_id || '');
    const mt = mainMap[String(t.main_task_id)] || {};
    const dueIso = wrExtractDateIso_(t.due_date);
    let lateDays = 0;
    const isClosed = (String(t.status || '').trim() === 'เสร็จสิ้น');
    if (!isClosed && dueIso && dueIso < todayIso) {
      const dd = new Date(dueIso + 'T00:00:00');
      lateDays = Math.max(1, Math.floor((todayDate.getTime() - dd.getTime()) / 86400000));
    }
    const tLogs = (logsByTask[tid] || []).slice().sort((a, b) => wrParseTsMs_(b.timestamp) - wrParseTsMs_(a.timestamp));
    const photos = mtvBuildTaskPhotos_(t, tLogs);

    return {
      task_id: tid,
      main_task_id: String(t.main_task_id || '').trim(),
      job_code: String(t.job_code || '').trim(),
      main_task_title: mt.title ? ((mt.seq_no ? mt.seq_no + '. ' : '') + mt.title) : String(t.main_task_id || ''),
      description: String(t.description || '').trim(),
      assignee_raw: parseAssignees_(t.assignee || ''),
      assignee: formatAssigneesDisplay_(t.assignee) || 'ยังไม่มอบหมาย',
      assigned_by: String(t.assigned_by || '').trim(),
      priority: String(t.priority || 'ปกติ').trim(),
      status: String(t.status || '').trim(),
      status_label: (typeof formatLineStatus_ === 'function') ? formatLineStatus_(t.status) : String(t.status || ''),
      progress: Number(t.progress) || 0,
      due_date: dueIso,
      due_label: dueIso ? wrFmtShortTh_(dueIso) : '',
      late_days: lateDays,
      scheduled_at: String(t.scheduled_at || '').trim().slice(0, 16),
      location: String(t.location || '').trim(),
      remarks: String(t.remarks || '').trim(),
      created_at: String(t.created_at || '').trim().slice(0, 16),
      updated_at: String(t.updated_at || '').trim().slice(0, 16),
      photos: photos,
      logs: tLogs.slice(0, 20).map(l => ({
        step_type: String(l.step_type || '').trim(),
        status_after: String(l.status_after || '').trim(),
        note: String(l.note || '').trim(),
        updated_by: String(l.updated_by || '').trim(),
        timestamp: String(l.timestamp || '').trim().slice(0, 16),
        photo_count: wrCountLogImages_(l)
      }))
    };
  });

  // เรียงลำดับ: งานเลยกำหนดขึ้นก่อน → ด่วนมาก → ด่วน → อัปเดตล่าสุด
  const prioRank = p => (p === 'ด่วนมาก' ? 0 : (p === 'ด่วน' ? 1 : 2));
  enriched.sort((a, b) => (b.late_days - a.late_days) || (prioRank(a.priority) - prioRank(b.priority)));

  let editMeta = null;
  if (isSup) {
    const activeMainArr = getSheetObjects_(SHEETS.MAIN_TASKS)
      .filter(m => isTrue_(m.is_active))
      .sort((a, b) => (Number(a.seq_no) || 0) - (Number(b.seq_no) || 0))
      .map(m => ({ id: String(m.main_task_id || ''), title: (Number(m.seq_no) || 0) + '. ' + String(m.title || '') }));
    const activeStaffNames = getCachedStaffList_()
      .filter(s => isTrue_(s.is_active) && String(s.role || '').toUpperCase() !== 'EMPLOYEE')
      .map(s => String(s.name || '').trim())
      .filter(Boolean);
    editMeta = {
      mainTasks: activeMainArr,
      staffNames: activeStaffNames,
      presetLocations: getPresetLocations_(settings)
    };
  }

  return {
    orgName: orgName,
    appVersion: APP_VERSION,
    viewerName: session.viewerName || '',
    viewerRole: role,
    isSup: isSup,
    mtToken: session._rawToken || '',
    editMeta: editMeta,
    title: session.title || 'รายการงาน',
    psLiffId: psLiffId,
    initialTaskId: reqTid && enriched.some(x => x.task_id === reqTid) ? reqTid : '',
    tasks: enriched
  };
}

/**
 * Mobile Task Viewer Server RPC (v5.1.0): ให้หัวหน้างาน/Admin แก้ไขรายละเอียดงานย่อยตรงจากมือถือใน LINE
 * ตรวจสิทธิ์ผ่าน signed mtToken (เฉพาะ ADMIN / SUPERVISOR เท่านั้น)
 */
function updateSubTaskFromMobileViewer(mtToken, payload) {
  const session = resolveMobileTaskViewToken_(mtToken);
  if (!session) throw new Error('ลิงก์หมดอายุแล้ว กรุณาเปิดจากแชท LINE ใหม่อีกครั้ง');
  const role = String(session.viewerRole || '').trim().toUpperCase();
  if (role !== 'ADMIN' && role !== 'SUPERVISOR') {
    throw new Error('⛔ เฉพาะหัวหน้างานหรือ Admin เท่านั้นที่แก้ไขรายละเอียดงานได้ครับ');
  }
  const p = payload || {};
  const taskId = String(p.task_id || '').trim();
  const desc = String(p.description || '').trim();
  if (!taskId) throw new Error('ไม่พบรหัสใบงาน');
  if (!desc) throw new Error('กรุณากรอกรายละเอียดงาน');

  acquireScriptLock_(20000);
  try {
    ensureSubTasksExtraColumns_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.SUB_TASKS);
    const data = sheet.getDataRange().getValues();
    let rowIdx = -1, oldRow = null;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === taskId) { rowIdx = i + 1; oldRow = data[i]; break; }
    }
    if (rowIdx === -1) throw new Error('ไม่พบรายการงานที่ต้องการแก้ไข');

    const now = formatDateTime_(new Date());
    const newMtId = String(p.main_task_id || oldRow[1] || '').trim();
    const newAssignee = formatAssignees_(p.assignees !== undefined ? p.assignees : (p.assignee || ''));
    const newPriority = String(p.priority || oldRow[5] || 'ปกติ').trim();
    const newStatus = String(p.status || oldRow[6] || 'รอดำเนินการ').trim();
    const newProgress = newStatus === 'เสร็จสิ้น' ? 100 : (newStatus === 'รอตรวจรับ' ? 95 : (newStatus === 'กำลังดำเนินการ' ? Math.max(50, Number(oldRow[7]) || 0) : (Number(oldRow[7]) || 0)));
    const newDueDate = normalizeDateInput_(p.due_date || '');
    const newRemarks = String(p.remarks || '').trim();
    const newLoc = formatLocations_(p.location || '');
    const newJobCode = normalizeJobCode_(p.job_code || '') || String(oldRow[21] || '');

    sheet.getRange(rowIdx, 2).setValue(newMtId);
    sheet.getRange(rowIdx, 4, 1, 7).setValues([[desc, newAssignee, newPriority, newStatus, newProgress, newDueDate, newRemarks]]);
    sheet.getRange(rowIdx, 12).setValue(now);
    sheet.getRange(rowIdx, 20).setValue(newLoc);
    if (newJobCode) sheet.getRange(rowIdx, 22).setValue(newJobCode);

    const actorName = String(session.viewerName || (role === 'ADMIN' ? 'Admin' : 'หัวหน้างาน')).trim();
    ss.getSheetByName(SHEETS.TASK_LOGS).appendRow([
      'LOG-MV-' + Date.now(), taskId, newMtId,
      'แก้ไขรายละเอียดงาน (LINE)', newStatus,
      'แก้ไขโดย ' + actorName + (newRemarks ? ' — ' + newRemarks : ''),
      actorName, '[]', '[]', now
    ]);
    invalidateStaffWorkloadCache_();

    const mtObj = getSheetObjects_(SHEETS.MAIN_TASKS).find(m => String(m.main_task_id) === newMtId) || {};
    return {
      success: true,
      task: {
        task_id: taskId,
        main_task_id: newMtId,
        main_task_title: mtObj.title ? ((mtObj.seq_no ? mtObj.seq_no + '. ' : '') + mtObj.title) : newMtId,
        job_code: newJobCode,
        description: desc,
        assignee_raw: parseAssignees_(newAssignee),
        assignee: formatAssigneesDisplay_(newAssignee) || 'ยังไม่มอบหมาย',
        priority: newPriority,
        status: newStatus,
        status_label: (typeof formatLineStatus_ === 'function') ? formatLineStatus_(newStatus) : newStatus,
        progress: newProgress,
        due_date: newDueDate,
        due_label: newDueDate ? wrFmtShortTh_(newDueDate) : '',
        location: newLoc,
        remarks: newRemarks,
        updated_at: now.slice(0, 16)
      }
    };
  } finally {
    releaseScriptLock_();
  }
}

/**
 * Render หน้า Mobile Task Viewer (เปิดจากลิงก์ใน LINE: ?mode=taskview&mt=...&tid=...)
 */
function renderMobileTaskViewPage_(mtToken, taskId) {
  const session = resolveMobileTaskViewToken_(mtToken);
  if (!session) {
    return HtmlService.createHtmlOutput(
      '<!DOCTYPE html><html lang="th"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
      '<title>ลิงก์หมดอายุ</title><style>body{font-family:"Sarabun","Prompt",sans-serif;background:#f1f5f9;display:flex;align-items:center;justify-content:center;min-height:100vh;margin:0;padding:16px;}' +
      '.box{background:#fff;border-radius:18px;padding:28px;max-width:400px;text-align:center;box-shadow:0 10px 25px rgba(15,23,42,.08);}</style></head>' +
      '<body><div class="box"><div style="font-size:46px;">🔒</div><h2 style="margin:10px 0 6px;color:#0f172a;font-size:20px;">ลิงก์ดูงานหมดอายุหรือไม่ถูกต้อง</h2>' +
      '<p style="color:#64748b;font-size:15px;line-height:1.6;">กรุณากลับไปที่แชท LINE แล้วกดปุ่ม <b>"งานของฉัน"</b> หรือพิมพ์คำว่า <b>"เมนู"</b> เพื่อรับลิงก์ใหม่ครับ</p>' +
      '<div style="margin-top:16px;font-size:12px;color:#94a3b8;">' + APP_VERSION + '</div></div></body></html>'
    ).setTitle('ลิงก์หมดอายุ').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  session._rawToken = mtToken;
  const data = buildMobileTaskViewerData_(session, taskId);
  return HtmlService.createHtmlOutput(buildMobileTaskViewerHtml_(data))
    .setTitle((data.title || 'รายละเอียดงาน') + ' — ' + data.orgName)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function buildMobileTaskViewerHtml_(data) {
  const safeJson = JSON.stringify(data).replace(/</g, '\\u003c').replace(/>/g, '\\u003e').replace(/&/g, '\\u0026');
  return '<!DOCTYPE html><html lang="th"><head><meta charset="utf-8">' +
    '<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>' +
    '<link href="https://fonts.googleapis.com/css2?family=Sarabun:wght@400;600;700;800&display=swap" rel="stylesheet" media="print" onload="this.media=\'all\'">' +
    '<noscript><link href="https://fonts.googleapis.com/css2?family=Sarabun:wght@400;600;700;800&display=swap" rel="stylesheet"></noscript>' +
    '<style>' +
      '*{box-sizing:border-box;-webkit-tap-highlight-color:transparent;}' +
      'body{margin:0;background:#f1f5f9;font-family:"Sarabun",sans-serif;color:#0f172a;padding-bottom:92px;}' +
      '.topbar{position:sticky;top:0;z-index:20;background:linear-gradient(135deg,#0f172a 0%,#1e3a8a 100%);color:#fff;padding:12px 14px;display:flex;align-items:center;gap:10px;box-shadow:0 2px 10px rgba(15,23,42,.2);}' +
      '.back-btn{border:none;background:rgba(255,255,255,.16);color:#fff;border-radius:10px;padding:7px 12px;font-family:inherit;font-size:14px;font-weight:700;cursor:pointer;white-space:nowrap;}' +
      '.tb-info{flex:1;min-width:0;}' +
      '.tb-title{font-size:16px;font-weight:800;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}' +
      '.tb-sub{font-size:12px;color:#bfdbfe;display:flex;align-items:center;gap:6px;}' +
      '.ver-pill{background:rgba(255,255,255,.16);padding:1px 7px;border-radius:999px;font-size:10.5px;font-weight:700;}' +
      '.wrap{max-width:680px;margin:0 auto;padding:12px;}' +
      '.search-inp{width:100%;padding:10px 14px;border-radius:12px;border:1.5px solid #cbd5e1;font-family:inherit;font-size:15px;background:#fff;outline:none;}' +
      '.search-inp:focus{border-color:#2563eb;}' +
      '.chips{display:flex;gap:6px;overflow-x:auto;padding:10px 0 6px;scrollbar-width:none;}' +
      '.chips::-webkit-scrollbar{display:none;}' +
      '.chip{flex:0 0 auto;border:1.5px solid #cbd5e1;background:#fff;color:#334155;border-radius:999px;padding:5px 12px;font-family:inherit;font-size:13px;font-weight:700;cursor:pointer;}' +
      '.chip.active{background:#1d4ed8;border-color:#1d4ed8;color:#fff;}' +
      '.tcard{background:#fff;border-radius:16px;padding:13px;margin-bottom:10px;border:1px solid #e2e8f0;box-shadow:0 2px 6px rgba(15,23,42,.05);display:flex;gap:12px;cursor:pointer;transition:transform .1s;}' +
      '.tcard:active{transform:scale(.99);}' +
      '.tcard.overdue{border-left:5px solid #dc2626;}' +
      '.thumb{flex:0 0 74px;height:74px;border-radius:12px;overflow:hidden;background:#e2e8f0;position:relative;display:flex;align-items:center;justify-content:center;color:#94a3b8;font-size:24px;}' +
      '.thumb img{width:100%;height:100%;object-fit:cover;}' +
      '.thumb-cnt{position:absolute;bottom:3px;right:3px;background:rgba(15,23,42,.78);color:#fff;font-size:10.5px;font-weight:700;padding:1px 6px;border-radius:999px;}' +
      '.tc-body{flex:1;min-width:0;}' +
      '.badges{display:flex;flex-wrap:wrap;gap:5px;margin-bottom:5px;align-items:center;}' +
      '.bdg{display:inline-block;padding:2px 8px;border-radius:999px;font-size:11.5px;font-weight:800;}' +
      '.bdg-code{background:#e0e7ff;color:#3730a3;} .bdg-urgent{background:#fee2e2;color:#b91c1c;} .bdg-high{background:#ffedd5;color:#c2410c;}' +
      '.bdg-late{background:#dc2626;color:#fff;} .bdg-st-prog{background:#dbeafe;color:#1d4ed8;} .bdg-st-wait{background:#ffedd5;color:#c2410c;}' +
      '.bdg-st-rev{background:#fce7f3;color:#be185d;} .bdg-st-done{background:#dcfce7;color:#15803d;} .bdg-st-new{background:#fef9c3;color:#854d0e;} .bdg-st-iss{background:#fee2e2;color:#b91c1c;}' +
      '.tc-desc{font-size:15.5px;font-weight:800;color:#0f172a;line-height:1.35;margin-bottom:4px;}' +
      '.tc-meta{font-size:12.5px;color:#475569;line-height:1.45;}' +
      '.tc-rem{font-size:12px;color:#92400e;background:#fffbeb;border-radius:8px;padding:4px 8px;margin-top:6px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}' +
      '.card{background:#fff;border-radius:16px;padding:16px;margin-bottom:12px;border:1px solid #e2e8f0;box-shadow:0 2px 6px rgba(15,23,42,.04);}' +
      '.sec-ttl{font-size:15px;font-weight:800;color:#0f172a;margin:0 0 10px;display:flex;align-items:center;justify-content:space-between;}' +
      '.dt-title{font-size:19px;font-weight:800;color:#0f172a;line-height:1.35;margin:6px 0 10px;}' +
      '.info-grid{display:grid;grid-template-columns:1fr 1fr;gap:8px;}' +
      '.info-item{background:#f8fafc;border-radius:10px;padding:8px 10px;border:1px solid #f1f5f9;}' +
      '.info-lbl{font-size:11.5px;color:#64748b;font-weight:700;}' +
      '.info-val{font-size:14px;font-weight:700;color:#0f172a;margin-top:2px;word-break:break-word;}' +
      '.remark-box{margin-top:10px;background:#fffbeb;border:1.5px solid #fde68a;border-left:4px solid #f59e0b;border-radius:10px;padding:10px 12px;font-size:14px;color:#78350f;line-height:1.5;white-space:pre-wrap;}' +
      '.gal{display:grid;grid-template-columns:repeat(2,1fr);gap:10px;}' +
      '.gal-item{border-radius:12px;overflow:hidden;border:1px solid #e2e8f0;background:#0f172a;cursor:pointer;}' +
      '.gal-img{width:100%;aspect-ratio:4/3;object-fit:cover;display:block;background:#1e293b;}' +
      '.gal-cap{background:#fff;padding:6px 8px;font-size:11.5px;color:#334155;line-height:1.35;}' +
      '.tl-row{position:relative;padding-left:16px;padding-bottom:12px;border-left:2px solid #cbd5e1;margin-left:6px;}' +
      '.tl-row:last-child{padding-bottom:0;border-left-color:transparent;}' +
      '.tl-dot{position:absolute;left:-7px;top:3px;width:12px;height:12px;border-radius:50%;background:#2563eb;border:2px solid #fff;box-shadow:0 0 0 1px #93c5fd;}' +
      '.tl-head{font-size:13.5px;font-weight:800;color:#0f172a;}' +
      '.tl-sub{font-size:12px;color:#64748b;margin-top:2px;}' +
      '.tl-note{font-size:13px;color:#334155;background:#f8fafc;border-radius:8px;padding:6px 8px;margin-top:4px;}' +
      '.sticky-bar{position:fixed;left:0;right:0;bottom:0;z-index:25;background:rgba(255,255,255,.96);backdrop-filter:blur(8px);border-top:1px solid #cbd5e1;padding:10px 12px;box-shadow:0 -4px 16px rgba(15,23,42,.08);}' +
      '.sticky-inner{max-width:680px;margin:0 auto;display:flex;gap:8px;}' +
      '.act-btn{display:flex;align-items:center;justify-content:center;gap:6px;text-decoration:none;border-radius:12px;padding:12px 14px;font-size:15px;font-weight:800;color:#fff;text-align:center;box-shadow:0 3px 10px rgba(15,23,42,.15);}' +
      '.act-primary{flex:1;} .act-sec{background:#475569;flex:0 0 auto;font-size:13.5px;padding:12px 12px;}' +
      '.lb{position:fixed;inset:0;z-index:50;background:rgba(2,6,23,.94);display:none;flex-direction:column;align-items:center;justify-content:center;padding:16px;}' +
      '.lb.show{display:flex;}' +
      '.lb img{max-width:100%;max-height:74vh;border-radius:12px;object-fit:contain;}' +
      '.lb-meta{color:#e2e8f0;font-size:13px;margin-top:10px;text-align:center;line-height:1.5;}' +
      '.lb-btns{display:flex;gap:10px;margin-top:12px;}' +
      '.lb-btn{border:none;border-radius:10px;padding:9px 16px;font-family:inherit;font-size:14px;font-weight:700;cursor:pointer;text-decoration:none;}' +
      '.edit-ov{position:fixed;inset:0;z-index:60;background:rgba(15,23,42,.65);display:none;align-items:flex-end;justify-content:center;}' +
      '.edit-ov.show{display:flex;}' +
      '.edit-sheet{background:#fff;width:100%;max-width:680px;max-height:88vh;overflow-y:auto;border-radius:20px 20px 0 0;padding:16px 16px 24px;box-shadow:0 -8px 30px rgba(0,0,0,.25);}' +
      '.ef-lbl{display:block;font-size:12.5px;font-weight:800;color:#334155;margin:9px 0 4px;}' +
      '.ef-inp,.ef-sel,.ef-ta{width:100%;padding:9px 11px;border-radius:10px;border:1.5px solid #cbd5e1;font-family:inherit;font-size:14.5px;background:#fff;outline:none;}' +
      '.ef-ta{min-height:66px;resize:vertical;}' +
      '.ef-chips{display:flex;flex-wrap:wrap;gap:6px;margin-top:6px;}' +
      '.ef-chip{padding:5px 10px;border-radius:999px;border:1.5px solid #cbd5e1;background:#f8fafc;color:#334155;font-family:inherit;font-size:12.5px;font-weight:700;cursor:pointer;}' +
      '.ef-chip.on{background:#1d4ed8;border-color:#1d4ed8;color:#fff;}' +
      '.ef-chip.lead{background:#0f766e;border-color:#0f766e;color:#fff;}' +
      '.empty{text-align:center;padding:36px 16px;color:#64748b;font-size:15px;}' +
      '.foot-ver{text-align:center;font-size:11.5px;color:#94a3b8;padding:10px 0 4px;}' +
    '</style></head><body>' +
    '<div class="topbar">' +
      '<button id="btnBack" class="back-btn" style="display:none;" onclick="goList()">‹ รายการ</button>' +
      '<div class="tb-info">' +
        '<div id="tbTitle" class="tb-title"></div>' +
        '<div id="tbSub" class="tb-sub"></div>' +
      '</div>' +
    '</div>' +
    '<div id="appRoot" class="wrap"></div>' +
    '<div id="stickyBar" class="sticky-bar" style="display:none;"><div id="stickyInner" class="sticky-inner"></div></div>' +
    '<div id="lightbox" class="lb" onclick="closeLb()">' +
      '<img id="lbImg" src="" onclick="event.stopPropagation()">' +
      '<div id="lbMeta" class="lb-meta" onclick="event.stopPropagation()"></div>' +
      '<div class="lb-btns" onclick="event.stopPropagation()">' +
        '<a id="lbDrive" href="#" target="_blank" class="lb-btn" style="background:#0284c7;color:#fff;">🔗 เปิดต้นฉบับ Drive</a>' +
        '<button class="lb-btn" style="background:#334155;color:#fff;" onclick="closeLb()">✕ ปิดภาพ</button>' +
      '</div>' +
    '</div>' +
    '<div id="editModal" class="edit-ov" onclick="closeEditModal()">' +
      '<div class="edit-sheet" onclick="event.stopPropagation()">' +
        '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:6px;">' +
          '<b style="font-size:16px;color:#0f172a;">✏️ แก้ไขรายละเอียดงานย่อย</b>' +
          '<button type="button" onclick="closeEditModal()" style="border:none;background:#f1f5f9;border-radius:999px;width:32px;height:32px;font-size:18px;cursor:pointer;">×</button>' +
        '</div>' +
        '<div id="editFormBody"></div>' +
      '</div>' +
    '</div>' +
    '<script>' +
      'const DATA=' + safeJson + ';' +
      'let curTaskId=DATA.initialTaskId||"";' +
      'let filterKey="ALL";' +
      'let searchQ="";' +
      'function esc(s){return String(s||"").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");}' +
      'function stCls(st){if(st==="กำลังดำเนินการ")return "bdg-st-prog";if(st==="รออะไหล่")return "bdg-st-wait";if(st==="รอตรวจรับ")return "bdg-st-rev";if(st==="เสร็จสิ้น")return "bdg-st-done";if(st==="ติดปัญหา"||st==="รอตัดสินใจ")return "bdg-st-iss";return "bdg-st-new";}' +
      'function buildLiffUrl(taskId,statusTag){if(!DATA.psLiffId)return "";let u="https://liff.line.me/"+encodeURIComponent(DATA.psLiffId)+"?tab=PROGRESS&taskId="+encodeURIComponent(taskId);if(statusTag)u+="&status="+encodeURIComponent(statusTag);return u;}' +
      'function openTask(tid){curTaskId=tid;window.scrollTo(0,0);render();}' +
      'function goList(){curTaskId="";window.scrollTo(0,0);render();}' +
      'function setFilter(k){filterKey=k;render();}' +
      'function onSearch(v){searchQ=v||"";renderListOnly();}' +
      'function openLb(idx){const t=DATA.tasks.find(x=>x.task_id===curTaskId);if(!t||!t.photos[idx])return;const p=t.photos[idx];document.getElementById("lbImg").src=p.thumbUrl;document.getElementById("lbMeta").innerHTML="<b>"+esc(p.stepLabel)+"</b>"+(p.updatedBy?" · "+esc(p.updatedBy):"")+(p.timestamp?" · "+esc(p.timestamp):"")+(p.note?"<br>"+esc(p.note):"");document.getElementById("lbDrive").href=p.viewUrl;document.getElementById("lightbox").classList.add("show");}' +
      'function closeLb(){document.getElementById("lightbox").classList.remove("show");}' +
      'function render(){' +
        'const t=curTaskId?DATA.tasks.find(x=>x.task_id===curTaskId):null;' +
        'const backBtn=document.getElementById("btnBack");' +
        'const sticky=document.getElementById("stickyBar");' +
        'if(t){' +
          'backBtn.style.display=DATA.tasks.length>1?"inline-block":"none";' +
          'backBtn.textContent="‹ ทั้งหมด ("+DATA.tasks.length+")";' +
          'document.getElementById("tbTitle").textContent=(t.job_code?"["+t.job_code+"] ":"")+t.description;' +
          'document.getElementById("tbSub").innerHTML="<span>"+esc(DATA.orgName)+"</span><span class=\\"ver-pill\\">"+esc(DATA.appVersion)+"</span>";' +
          'renderDetail(t);' +
          'renderStickyAction(t);' +
        '}else{' +
          'backBtn.style.display="none";' +
          'sticky.style.display="none";' +
          'document.getElementById("tbTitle").textContent=DATA.title+" ("+DATA.tasks.length+")";' +
          'document.getElementById("tbSub").innerHTML="<span>"+esc(DATA.orgName)+(DATA.viewerName?" · "+esc(DATA.viewerName):"")+"</span><span class=\\"ver-pill\\">"+esc(DATA.appVersion)+"</span>";' +
          'renderListShell();' +
        '}' +
      '}' +
      'function renderListShell(){' +
        'const cAll=DATA.tasks.length;' +
        'const cLate=DATA.tasks.filter(x=>x.late_days>0).length;' +
        'const cNew=DATA.tasks.filter(x=>x.status==="รอดำเนินการ"||x.status==="รอเริ่มงาน"||x.status==="นัดหมายล่วงหน้า").length;' +
        'const cProg=DATA.tasks.filter(x=>x.status==="กำลังดำเนินการ").length;' +
        'const cWait=DATA.tasks.filter(x=>x.status==="รออะไหล่"||x.status==="ติดปัญหา"||x.status==="รอตัดสินใจ").length;' +
        'const cRev=DATA.tasks.filter(x=>x.status==="รอตรวจรับ").length;' +
        'const pills=[["ALL","ทั้งหมด ("+cAll+")"]];' +
        'if(cLate>0)pills.push(["LATE","⚠️ เลยกำหนด ("+cLate+")"]);' +
        'if(cNew>0)pills.push(["NEW","รอเริ่มงาน ("+cNew+")"]);' +
        'if(cProg>0)pills.push(["PROG","กำลังทำ ("+cProg+")"]);' +
        'if(cWait>0)pills.push(["WAIT","รออะไหล่/ปัญหา ("+cWait+")"]);' +
        'if(cRev>0)pills.push(["REV","รอตรวจรับ ("+cRev+")"]);' +
        'document.getElementById("appRoot").innerHTML=' +
          '\'<input class="search-inp" type="search" placeholder="🔍 ค้นหาชื่องาน, รหัสงาน, สถานที่, ชื่อช่าง..." value="\'+esc(searchQ)+\'" oninput="onSearch(this.value)">\'+' +
          '\'<div class="chips">\'+pills.map(p=>\'<button class="chip \'+(filterKey===p[0]?"active":"")+\'" onclick="setFilter(\\\'\'+p[0]+\'\\\')">\'+esc(p[1])+\'</button>\').join("")+\'</div>\'+' +
          '\'<div id="listRows"></div>\'+' +
          '\'<div class="foot-ver">\'+esc(DATA.orgName)+\' · Mobile Task Viewer · \'+esc(DATA.appVersion)+\'</div>\';' +
        'renderListOnly();' +
      '}' +
      'function renderListOnly(){' +
        'const q=searchQ.trim().toLowerCase();' +
        'const rows=DATA.tasks.filter(t=>{' +
          'if(filterKey==="LATE"&&!(t.late_days>0))return false;' +
          'if(filterKey==="NEW"&&!(t.status==="รอดำเนินการ"||t.status==="รอเริ่มงาน"||t.status==="นัดหมายล่วงหน้า"))return false;' +
          'if(filterKey==="PROG"&&t.status!=="กำลังดำเนินการ")return false;' +
          'if(filterKey==="WAIT"&&!(t.status==="รออะไหล่"||t.status==="ติดปัญหา"||t.status==="รอตัดสินใจ"))return false;' +
          'if(filterKey==="REV"&&t.status!=="รอตรวจรับ")return false;' +
          'if(q){const hay=(t.job_code+" "+t.main_task_title+" "+t.description+" "+t.location+" "+t.assignee+" "+t.remarks).toLowerCase();if(hay.indexOf(q)===-1)return false;}' +
          'return true;' +
        '});' +
        'const el=document.getElementById("listRows");if(!el)return;' +
        'if(!rows.length){el.innerHTML=\'<div class="empty">🎉 ไม่พบรายการงานตามเงื่อนไข</div>\';return;}' +
        'el.innerHTML=rows.map(t=>{' +
          'const p0=t.photos&&t.photos[0];' +
          'const thumbHtml=p0?(\'<img src="\'+esc(p0.thumbSmallUrl||p0.thumbUrl)+\'" loading="lazy" decoding="async"><span class="thumb-cnt">📷 \'+t.photos.length+\'</span>\'):"📋";' +
          'let bdgs=\'<span class="bdg \'+stCls(t.status)+\'">\'+esc(t.status_label)+\'</span>\';' +
          'if(t.job_code)bdgs=\'<span class="bdg bdg-code">\'+esc(t.job_code)+\'</span>\'+bdgs;' +
          'if(t.priority==="ด่วนมาก")bdgs+=\'<span class="bdg bdg-urgent">🔥 ด่วนมาก</span>\';' +
          'else if(t.priority==="ด่วน")bdgs+=\'<span class="bdg bdg-high">⚡ ด่วน</span>\';' +
          'if(t.late_days>0)bdgs+=\'<span class="bdg bdg-late">เลย \'+t.late_days+\' วัน</span>\';' +
          'return \'<div class="tcard \'+(t.late_days>0?"overdue":"")+\'" onclick="openTask(\\\'\'+esc(t.task_id)+\'\\\')">\'+' +
            '\'<div class="thumb">\'+thumbHtml+\'</div>\'+' +
            '\'<div class="tc-body">\'+' +
              '\'<div class="badges">\'+bdgs+\'</div>\'+' +
              '\'<div class="tc-desc">\'+esc(t.description)+\'</div>\'+' +
              '\'<div class="tc-meta">\'+(t.location?"📍 "+esc(t.location)+" · ":"")+\'👷 \'+esc(t.assignee)+(t.due_label?" · 📅 "+esc(t.due_label):"")+\'</div>\'+' +
              '(t.remarks?\'<div class="tc-rem">📝 \'+esc(t.remarks)+\'</div>\':"")+' +
            '\'</div></div>\';' +
        '}).join("");' +
      '}' +
      'function renderDetail(t){' +
        'let bdgs=\'<span class="bdg \'+stCls(t.status)+\'">\'+esc(t.status_label)+\'</span>\';' +
        'if(t.job_code)bdgs=\'<span class="bdg bdg-code">🏷️ \'+esc(t.job_code)+\'</span>\'+bdgs;' +
        'if(t.priority==="ด่วนมาก")bdgs+=\'<span class="bdg bdg-urgent">🔥 ด่วนมาก</span>\';' +
        'else if(t.priority==="ด่วน")bdgs+=\'<span class="bdg bdg-high">⚡ ด่วน</span>\';' +
        'if(t.late_days>0)bdgs+=\'<span class="bdg bdg-late">⚠️ เลยกำหนด \'+t.late_days+\' วัน</span>\';' +
        'const galHtml=(t.photos&&t.photos.length)?(\'<div class="gal">\'+t.photos.map((p,i)=>' +
          '\'<div class="gal-item" onclick="openLb(\'+i+\')"><img class="gal-img" src="\'+esc(p.thumbSmallUrl||p.thumbUrl)+\'" loading="lazy" decoding="async"><div class="gal-cap"><b>\'+esc(p.stepLabel)+\'</b>\'+(p.timestamp?"<br>"+esc(p.timestamp):"")+(p.updatedBy?" · "+esc(p.updatedBy):"")+\'</div></div>\'' +
        ').join("")+\'</div>\'):\'<div style="color:#64748b;font-size:14px;padding:6px 0;">ยังไม่มีรูปภาพแนบในใบงานนี้</div>\';' +
        'const tlHtml=(t.logs&&t.logs.length)?t.logs.map(l=>' +
          '\'<div class="tl-row"><div class="tl-dot"></div><div class="tl-head">\'+esc(l.step_type||l.status_after)+(l.photo_count>0?" · 📷 "+l.photo_count+" รูป":"")+\'</div>\'+' +
          '\'<div class="tl-sub">\'+esc(l.timestamp)+(l.updated_by?" · โดย "+esc(l.updated_by):"")+\'</div>\'+' +
          '(l.note?\'<div class="tl-note">\'+esc(l.note)+\'</div>\':"")+\'</div>\'' +
        ').join(""):\'<div style="color:#64748b;font-size:14px;">ยังไม่มีประวัติการอัปเดต</div>\';' +
        'document.getElementById("appRoot").innerHTML=' +
          '\'<div class="card">\'+' +
            '\'<div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px;"><div class="badges" style="flex:1;">\'+bdgs+\'</div>\'+' +
            '(DATA.isSup&&DATA.mtToken?\'<button type="button" onclick="openEditModal()" style="flex:0 0 auto;border:none;border-radius:10px;padding:6px 11px;background:#fef3c7;color:#92400e;font-family:inherit;font-size:12.5px;font-weight:800;cursor:pointer;">✏️ แก้ไขงาน</button>\':"")+' +
            '\'</div>\'+' +
            '\'<div style="font-size:12.5px;color:#64748b;font-weight:700;">📂 \'+esc(t.main_task_title)+\'</div>\'+' +
            '\'<div class="dt-title">\'+esc(t.description)+\'</div>\'+' +
            '\'<div class="info-grid">\'+' +
              '\'<div class="info-item"><div class="info-lbl">📍 สถานที่</div><div class="info-val">\'+esc(t.location||"-")+\'</div></div>\'+' +
              '\'<div class="info-item"><div class="info-lbl">👷 ผู้รับผิดชอบ</div><div class="info-val">\'+esc(t.assignee)+\'</div></div>\'+' +
              '\'<div class="info-item"><div class="info-lbl">📅 กำหนดเสร็จ</div><div class="info-val" style="\'+(t.late_days>0?"color:#dc2626;":"")+\'">\'+esc(t.due_label||"ไม่ระบุ")+(t.late_days>0?" (เลย "+t.late_days+" วัน)":"")+\'</div></div>\'+' +
              '\'<div class="info-item"><div class="info-lbl">🗓️ วันนัดหมาย / เปิดงาน</div><div class="info-val">\'+esc(t.scheduled_at||t.created_at||"-")+\'</div></div>\'+' +
            '\'</div>\'+' +
            '(t.remarks?\'<div class="remark-box"><b>📝 หมายเหตุ / คำสั่งหัวหน้า:</b><br>\'+esc(t.remarks)+\'</div>\':"")+' +
          '\'</div>\'+' +
          '\'<div class="card"><div class="sec-ttl"><span>📷 รูปภาพทั้งหมด (\'+(t.photos?t.photos.length:0)+\' รูป)</span><span style="font-size:11.5px;color:#64748b;font-weight:600;">แตะรูปเพื่อขยาย</span></div>\'+galHtml+\'</div>\'+' +
          '\'<div class="card"><div class="sec-ttl"><span>🕒 ประวัติการอัปเดตงาน</span></div>\'+tlHtml+\'</div>\'+' +
          '\'<div class="foot-ver">\'+esc(DATA.orgName)+\' · Mobile Task Viewer · \'+esc(DATA.appVersion)+\'</div>\';' +
      '}' +
      'function renderStickyAction(t){' +
        'const bar=document.getElementById("stickyBar");const inner=document.getElementById("stickyInner");' +
        'if(!DATA.psLiffId||t.status==="เสร็จสิ้น"||t.status==="ยกเลิก"){bar.style.display="none";return;}' +
        'let pLabel="",pColor="#0284c7",pTag="";' +
        'if(DATA.isSup&&t.status==="รอตรวจรับ"){pLabel="✅ ตรวจรับงาน / ปิดงาน (100%)";pColor="#15803d";pTag="ปิดงาน";}' +
        'else if(t.status==="รอดำเนินการ"||t.status==="รอเริ่มงาน"||t.status==="นัดหมายล่วงหน้า"){pLabel="🔧 กดเริ่มงาน (ถ่ายรูป)";pColor="#0284c7";pTag="กำลังทำงาน";}' +
        'else if(t.status==="กำลังดำเนินการ"||t.status==="รออะไหล่"||t.status==="ติดปัญหา"){pLabel="☑️ ทำเสร็จแล้วคับ (ถ่ายรูป)";pColor="#10b981";pTag="เสร็จแล้วคับ";}' +
        'else{pLabel="📷 อัปเดตงานนี้ (ถ่ายรูป)";pColor="#0284c7";pTag="";}' +
        'const pUrl=buildLiffUrl(t.task_id,pTag);' +
        'const otherUrl=buildLiffUrl(t.task_id,"");' +
        'inner.innerHTML=\'<a class="act-btn act-primary" target="_top" rel="noopener noreferrer" style="background:\'+pColor+\';" href="\'+esc(pUrl)+\'">\'+esc(pLabel)+\'</a>\'+' +
          '(pTag?\'<a class="act-btn act-sec" target="_top" rel="noopener noreferrer" href="\'+esc(otherUrl)+\'">📷 สถานะอื่น</a>\':"");' +
        'bar.style.display="block";' +
      '}' +
      'let editAssignees=[];' +
      'function openEditModal(){' +
        'const t=DATA.tasks.find(x=>x.task_id===curTaskId);if(!t||!DATA.isSup)return;' +
        'const em=DATA.editMeta||{mainTasks:[],staffNames:[],presetLocations:[]};' +
        'editAssignees=Array.isArray(t.assignee_raw)?t.assignee_raw.slice():[];' +
        'const mtOpts=(em.mainTasks||[]).map(m=>\'<option value="\'+esc(m.id)+\'" \'+(m.id===t.main_task_id?"selected":"")+\'>\'+esc(m.title)+\'</option>\').join("");' +
        'const stOpts=["รอดำเนินการ","กำลังดำเนินการ","รออะไหล่","รอตัดสินใจ","ติดปัญหา","รอตรวจรับ","เสร็จสิ้น","ยกเลิก"].map(s=>\'<option value="\'+s+\'" \'+(s===t.status?"selected":"")+\'>\'+s+\'</option>\').join("");' +
        'const prOpts=["ปกติ","ด่วน","ด่วนมาก"].map(p=>\'<option value="\'+p+\'" \'+(p===t.priority?"selected":"")+\'>\'+p+\'</option>\').join("");' +
        'const locChips=(em.presetLocations||[]).map(l=>\'<button type="button" class="ef-chip" onclick="toggleEditLoc(\\\'\'+esc(l)+\'\\\')">📍 \'+esc(l)+\'</button>\').join("");' +
        'document.getElementById("editFormBody").innerHTML=' +
          '\'<label class="ef-lbl">📂 งานหลัก</label><select id="efMain" class="ef-sel">\'+mtOpts+\'</select>\'+' +
          '\'<label class="ef-lbl">📝 รายละเอียดงาน *</label><textarea id="efDesc" class="ef-ta">\'+esc(t.description)+\'</textarea>\'+' +
          '\'<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">\'+' +
            '\'<div><label class="ef-lbl">🏷️ รหัสงาน</label><input id="efCode" class="ef-inp" value="\'+esc(t.job_code)+\'"></div>\'+' +
            '\'<div><label class="ef-lbl">📅 กำหนดเสร็จ</label><input id="efDue" type="date" class="ef-inp" value="\'+esc(t.due_date)+\'"></div>\'+' +
          '\'</div>\'+' +
          '\'<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">\'+' +
            '\'<div><label class="ef-lbl">⚡ ความเร่งด่วน</label><select id="efPrio" class="ef-sel">\'+prOpts+\'</select></div>\'+' +
            '\'<div><label class="ef-lbl">📊 สถานะงาน</label><select id="efStat" class="ef-sel">\'+stOpts+\'</select></div>\'+' +
          '\'</div>\'+' +
          '\'<label class="ef-lbl">📍 สถานที่ (แตะเลือกได้หลายจุด หรือพิมพ์คั่นด้วย ,)</label><input id="efLoc" class="ef-inp" value="\'+esc(t.location)+\'"><div class="ef-chips">\'+locChips+\'</div>\'+' +
          '\'<label class="ef-lbl">👷 ทีมช่างผู้รับผิดชอบ (คนแรก = หัวหน้าชุด ⭐)</label><div id="efStaffWrap" class="ef-chips"></div>\'+' +
          '\'<label class="ef-lbl">💬 หมายเหตุ / คำสั่งเพิ่มเติม</label><textarea id="efRem" class="ef-ta">\'+esc(t.remarks)+\'</textarea>\'+' +
          '\'<div id="efErr" style="color:#dc2626;font-size:13px;font-weight:700;margin-top:8px;"></div>\'+' +
          '\'<div style="display:flex;gap:8px;margin-top:14px;"><button type="button" onclick="closeEditModal()" style="flex:0 0 auto;border:1.5px solid #cbd5e1;background:#fff;border-radius:12px;padding:11px 16px;font-family:inherit;font-size:14px;font-weight:700;cursor:pointer;">ยกเลิก</button>' +
          '<button id="efSaveBtn" type="button" onclick="saveEditModal()" style="flex:1;border:none;background:#0f766e;color:#fff;border-radius:12px;padding:11px 16px;font-family:inherit;font-size:15px;font-weight:800;cursor:pointer;">💾 บันทึกการแก้ไข</button></div>\';' +
        'renderEditStaffChips();' +
        'document.getElementById("editModal").classList.add("show");' +
      '}' +
      'function closeEditModal(){document.getElementById("editModal").classList.remove("show");}' +
      'function toggleEditLoc(loc){const el=document.getElementById("efLoc");if(!el)return;const arr=String(el.value||"").split(/[,，、\\n]+/).map(x=>x.trim()).filter(Boolean);const i=arr.findIndex(x=>x.toLowerCase()===loc.toLowerCase());if(i>-1)arr.splice(i,1);else arr.push(loc);el.value=arr.join(", ");}' +
      'function renderEditStaffChips(){const em=DATA.editMeta||{};const names=Array.from(new Set([...(em.staffNames||[]),...editAssignees]));const w=document.getElementById("efStaffWrap");if(!w)return;w.innerHTML=names.map(n=>{const pos=editAssignees.indexOf(n);const cls=pos===0?"lead":(pos>0?"on":"");return \'<button type="button" class="ef-chip \'+cls+\'" onclick="toggleEditStaff(\\\'\'+esc(n)+\'\\\')">\'+(pos===0?"⭐ ":(pos>0?"✓ ":""))+esc(n)+\'</button>\';}).join("");}' +
      'function toggleEditStaff(n){const i=editAssignees.indexOf(n);if(i>-1)editAssignees.splice(i,1);else editAssignees.push(n);renderEditStaffChips();}' +
      'function saveEditModal(){' +
        'const desc=(document.getElementById("efDesc").value||"").trim();' +
        'const errEl=document.getElementById("efErr");' +
        'if(!desc){errEl.textContent="กรุณากรอกรายละเอียดงาน";return;}' +
        'errEl.textContent="";const btn=document.getElementById("efSaveBtn");btn.disabled=true;btn.textContent="⏳ กำลังบันทึก...";' +
        'const payload={task_id:curTaskId,main_task_id:document.getElementById("efMain").value,description:desc,job_code:document.getElementById("efCode").value.trim(),due_date:document.getElementById("efDue").value,priority:document.getElementById("efPrio").value,status:document.getElementById("efStat").value,location:document.getElementById("efLoc").value.trim(),assignees:editAssignees.slice(),remarks:document.getElementById("efRem").value.trim()};' +
        'google.script.run.withSuccessHandler(function(res){' +
          'btn.disabled=false;btn.textContent="💾 บันทึกการแก้ไข";' +
          'if(res&&res.success&&res.task){const idx=DATA.tasks.findIndex(x=>x.task_id===curTaskId);if(idx>-1)Object.assign(DATA.tasks[idx],res.task);closeEditModal();render();}' +
          'else{errEl.textContent="บันทึกไม่สำเร็จ";}' +
        '}).withFailureHandler(function(err){' +
          'btn.disabled=false;btn.textContent="💾 บันทึกการแก้ไข";' +
          'errEl.textContent=(err&&err.message)?err.message:"เกิดข้อผิดพลาดขณะบันทึก";' +
        '}).updateSubTaskFromMobileViewer(DATA.mtToken,payload);' +
      '}' +
      'render();' +
    '</script></body></html>';
}
