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

const ROOT_FOLDER_NAME = 'SBAC_งานอาคารสถานที่_รูปภาพ';
const SESSION_TTL_SECONDS = 21600; // 6 ชั่วโมง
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
// 1. WEB APP ENTRY POINT (รองรับทั้ง Web App ปกติ และ LINE LIFF Picker)
// ============================================================================
function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  if (String(params.health || '') === '1') {
    return ContentService.createTextOutput(JSON.stringify({
      ok: true,
      service: 'sbac-photo-stamp',
      serverTime: psFormatIso_(new Date())
    })).setMimeType(ContentService.MimeType.JSON);
  }
  let draftId = String(params.draftId || '').trim();
  let swapToken = String(params.swapToken || '').trim();
  let planToken = String(params.planToken || '').trim();
  let planEditToken = String(params.planEditToken || '').trim();
  let mode = String(params.mode || '').trim().toLowerCase();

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
    const tpl = HtmlService.createTemplateFromFile('LiffPicker');
    tpl.initJson = JSON.stringify({
      liffId: String(settings['LINE_LIFF_ID'] || '').trim(),
      orgName: String(settings['ORG_NAME'] || 'งานอาคารสถานที่'),
      draftId: draftId,
      swapToken: swapToken,
      planToken: planToken,
      planEditToken: planEditToken
    });
    return tpl.evaluate()
      .setTitle('เลือกทีมช่าง / แผนงาน — ' + (settings['ORG_NAME'] || 'งานอาคารสถานที่'))
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  const settings = getSettingsMap_();
  const appTitle = String(settings['ORG_NAME'] || 'ระบบบันทึกและติดตามงาน').trim() || 'ระบบบันทึกและติดตามงาน';
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle(appTitle)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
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

  ensureSheet_(ss, SHEETS.ATTENDANCE, [
    'att_id', 'staff_name', 'line_user_id', 'action', 'photo_file_id',
    'photo_url', 'note', 'timestamp'
  ], '#0369a1');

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
    ['PLAN_AUTO_APPROVE_TIME', '21:00', 'เวลาตัดรอบส่งแผนงานล่วงหน้าอัตโนมัติ (HH:mm เช่น 21:00)'],
    ['ROUTINE_SUMMARY_TIME', '', 'เวลาส่งสรุปงานประจำวันเข้า LINE หัวหน้างาน (HH:mm เช่น 17:30, เว้นว่าง = ดูผ่าน Web App เพื่อประหยัดโควตา)'],
    ['WORK_START_TIME', '08:00', 'เวลาเข้างานมาตรฐานสำรองสำหรับคำนวณชั่วโมงทำงานจริง (HH:mm เช่น 08:00)'],
    ['WORK_END_TIME', '17:00', 'เวลาเลิกงานมาตรฐานสำรองสำหรับคำนวณชั่วโมงทำงานจริง (HH:mm เช่น 17:00)'],
    ['LUNCH_START_TIME', '12:00', 'เวลาเริ่มพักเที่ยงสำหรับหักชั่วโมงพัก (HH:mm เช่น 12:00)'],
    ['LUNCH_END_TIME', '13:00', 'เวลาสิ้นสุดพักเที่ยงสำหรับหักชั่วโมงพัก (HH:mm เช่น 13:00)'],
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
// 3. AUTHENTICATION (PIN LOGIN & ROLE SESSION)
// ============================================================================
function getPublicInitInfo() {
  const settings = getSettingsMap_();
  const staff = getSheetObjects_(SHEETS.STAFF)
    .filter(s => isTrue_(s.is_active))
    .map(s => ({
      staff_id: s.staff_id,
      name: s.name,
      role: s.role,
      department: s.department
    }));

  return {
    orgName: settings['ORG_NAME'] || 'งานอาคารสถานที่',
    staffList: staff
  };
}

function loginWithPin(staffId, pin) {
  const staffList = getSheetObjects_(SHEETS.STAFF);
  const user = staffList.find(s =>
    String(s.staff_id) === String(staffId) && isTrue_(s.is_active)
  );

  if (!user) {
    return { success: false, message: 'ไม่พบรายชื่อผู้ใช้งานนี้ในระบบ' };
  }

  if (String(user.pin).trim() !== String(pin).trim()) {
    return { success: false, message: 'รหัส PIN ไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง' };
  }

  const token = Utilities.getUuid();
  const sessionUser = {
    staff_id: user.staff_id,
    name: user.name,
    role: String(user.role).toUpperCase(), // 'ADMIN' or 'STAFF'
    department: user.department || '',
    email: user.email || ''
  };

  CacheService.getScriptCache().put('SESSION_' + token, JSON.stringify(sessionUser), SESSION_TTL_SECONDS);

  return {
    success: true,
    token: token,
    user: sessionUser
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
  const raw = CacheService.getScriptCache().get('SESSION_' + token);
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch (e) {
    return null;
  }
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
function getDashboardData(token) {
  const user = requireAuth_(token, false);
  const settings = getSettingsMap_();

  const mainTasks = getSheetObjects_(SHEETS.MAIN_TASKS)
    .filter(m => isTrue_(m.is_active))
    .sort((a, b) => Number(a.seq_no) - Number(b.seq_no));

  const activeMainMap = {};
  mainTasks.forEach(m => { activeMainMap[String(m.main_task_id)] = true; });

  // กรองเฉพาะงานย่อยที่อยู่ภายใต้งานหลักที่ยังใช้งานอยู่ (ป้องกันงานค้างจากงานหลักที่ถูกลบไปแล้ว)
  const subTasks = getSheetObjects_(SHEETS.SUB_TASKS)
    .filter(t => Boolean(activeMainMap[String(t.main_task_id)]));
  const logs = getSheetObjects_(SHEETS.TASK_LOGS);

  // นับจำนวนรูปภาพและจำนวนประวัติอัปเดตต่อ task_id
  const photoCountMap = {};
  const logCountMap = {};
  logs.forEach(log => {
    const tid = log.task_id;
    logCountMap[tid] = (logCountMap[tid] || 0) + 1;
    let ids = [];
    try {
      ids = log.image_file_ids ? JSON.parse(log.image_file_ids) : [];
    } catch (e) {
      ids = [];
    }
    photoCountMap[tid] = (photoCountMap[tid] || 0) + ids.length;
  });

  const enrichedSubTasks = subTasks
    .map(t => ({
      ...t,
      progress: Number(t.progress) || 0,
      photo_count: photoCountMap[t.task_id] || 0,
      log_count: logCountMap[t.task_id] || 0,
      is_hidden: isTrue_(t.is_hidden)
    }))
    // Admin และหัวหน้างานมองเห็นรายการที่ถูกซ่อนได้ (เพื่อกดเปิดดู/เลิกซ่อนได้)
    .filter(t => user.role === 'ADMIN' || user.role === 'SUPERVISOR' || !t.is_hidden);

  const staffList = getSheetObjects_(SHEETS.STAFF)
    .filter(s => isTrue_(s.is_active))
    .map(s => ({
      staff_id: s.staff_id,
      name: s.name,
      role: s.role,
      department: s.department
    }));

  return {
    success: true,
    user: user,
    orgName: settings['ORG_NAME'] || 'งานอาคารสถานที่',
    rootFolderUrl: settings['ROOT_FOLDER_URL'] || '',
    presetLocations: getPresetLocations_(settings),
    mainTasks: mainTasks,
    subTasks: enrichedSubTasks,
    staffList: staffList,
    teams: getActiveTeamsList_()
  };
}

/**
 * ดึงข้อมูลทั้งหมดสำหรับศูนย์รายงาน (รวมประวัติและรูปภาพแต่ละขั้นตอน)
 */
function getReportData(token) {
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

  const logs = getSheetObjects_(SHEETS.TASK_LOGS).map(l => {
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
      department: s.department
    }));

  const attendance = getSheetObjects_(SHEETS.ATTENDANCE).map(a => ({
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
      routineLogs = getSheetObjects_(SHEETS.ROUTINE_LOGS).map(l => {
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
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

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
    lock.releaseLock();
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
}

/**
 * ฟังก์ชันสำหรับกดรันทำความสะอาดรายการย่อยที่ค้างจากงานหลักที่ถูกลบไปแล้ว (รันจาก Apps Script ได้ทันที)
 */
function cleanupOrphanSubTasks() {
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
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.SUB_TASKS);
    const subTasks = getSheetObjects_(SHEETS.SUB_TASKS);
    const mainTasks = getSheetObjects_(SHEETS.MAIN_TASKS);

    const mainTask = mainTasks.find(m => String(m.main_task_id) === String(payload.main_task_id));
    if (!mainTask) throw new Error('ไม่พบงานหลักที่เลือก');

    const siblings = subTasks.filter(t => String(t.main_task_id) === String(payload.main_task_id));
    const maxSubNo = siblings.reduce((max, t) => Math.max(max, Number(t.sub_no) || 0), 0);
    const subNo = payload.sub_no ? Number(payload.sub_no) : maxSubNo + 1;

    const mtNum = String(payload.main_task_id).replace('MT-', '');
    const taskId = 'T-' + mtNum + '-' + padZero_(subNo, 2) + '-' + String(Date.now()).slice(-3);
    const now = formatDateTime_(new Date());

    // หากมีแนบภาพหน้างานเริ่มต้น ให้บันทึกเข้าโฟลเดอร์งานหลักบน Drive
    let initPhotoUrl = '';
    let initPhotoFileId = '';
    if (payload.initial_photo && payload.initial_photo.base64) {
      const folderInfo = ensureMainTaskFolder_(payload.main_task_id);
      const folder = DriveApp.getFolderById(folderInfo.id);
      const b64 = payload.initial_photo.base64.indexOf(',') > -1 ? payload.initial_photo.base64.split(',')[1] : payload.initial_photo.base64;
      const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
      const blob = Utilities.newBlob(Utilities.base64Decode(b64), payload.initial_photo.mimeType || 'image/jpeg', taskId + '_หน้างาน_' + tsCode + '.jpg');
      const file = folder.createFile(blob);
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
      initPhotoFileId = file.getId();
      initPhotoUrl = file.getUrl();
      // บันทึกลง TaskLogs เป็นภาพก่อนดำเนินการด้วย
      ss.getSheetByName(SHEETS.TASK_LOGS).appendRow([
        'LOG-' + tsCode + '-INIT', taskId, payload.main_task_id, 'ก่อนดำเนินการ',
        payload.status || 'รอดำเนินการ', 'ภาพถ่ายหน้างานเริ่มต้น (มอบหมายงาน)',
        user.name, JSON.stringify([initPhotoFileId]), JSON.stringify([initPhotoUrl]), now
      ]);
    }

    ensureSubTasksExtraColumns_();
    const jobCode = normalizeJobCode_(payload.job_code) || generateNextJobCode_();
    const scheduledVal = String(payload.scheduled_at || '').trim();
    const todayIsoLocal = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const isFutureAppt = Boolean(scheduledVal && scheduledVal.slice(0, 10) > todayIsoLocal);
    const initialStatus = payload.status
      ? (payload.status === 'รอดำเนินการ' && isFutureAppt ? 'นัดหมายล่วงหน้า' : payload.status)
      : (isFutureAppt ? 'นัดหมายล่วงหน้า' : 'รอดำเนินการ');
    const leadTypeVal = payload.notify_lead_type || (isFutureAppt ? '1D_AND_1H' : 'NONE');
    const row = [
      taskId,
      payload.main_task_id,
      subNo,
      String(payload.description || '').trim(),
      payload.assignee || '',
      payload.priority || 'ปกติ',
      initialStatus,
      Number(payload.progress) || 0,
      payload.due_date || '',
      payload.remarks || '',
      now,
      now,
      scheduledVal,
      leadTypeVal,
      false,
      false,
      false,
      0,
      initPhotoUrl,
      String(payload.location || '').trim(),
      false,
      jobCode,
      '',
      '',
      user.name || ''
    ];

    if (!row[3]) throw new Error('กรุณาระบุรายละเอียดรายการงาน');
    sheet.appendRow(row);
    invalidateStaffWorkloadCache_();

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
  } finally {
    lock.releaseLock();
  }
}

function updateSubTask(token, payload) {
  const user = requireAuth_(token, true);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(payload.task_id)) {
      const oldAssignee = data[i][4];
      const oldStatus = data[i][6];
      const oldScheduled = data[i][12] || '';
      const now = formatDateTime_(new Date());

      const newAssignee = payload.assignee !== undefined ? payload.assignee : data[i][4];
      const newStatus = payload.status || data[i][6];
      const newScheduled = payload.scheduled_at !== undefined ? payload.scheduled_at : oldScheduled;
      const newLeadType = payload.notify_lead_type !== undefined ? payload.notify_lead_type : (data[i][13] || 'NONE');

      const oldMainTaskId = data[i][1];
      const newMainTaskId = payload.main_task_id || oldMainTaskId;

      sheet.getRange(i + 1, 2).setValue(newMainTaskId);
      sheet.getRange(i + 1, 3).setValue(Number(payload.sub_no) || data[i][2]);
      sheet.getRange(i + 1, 4).setValue(String(payload.description || '').trim() || data[i][3]);
      sheet.getRange(i + 1, 5).setValue(newAssignee);
      sheet.getRange(i + 1, 6).setValue(payload.priority || data[i][5]);
      sheet.getRange(i + 1, 7).setValue(newStatus);
      sheet.getRange(i + 1, 8).setValue(payload.progress !== undefined ? Number(payload.progress) : data[i][7]);
      sheet.getRange(i + 1, 9).setValue(payload.due_date !== undefined ? payload.due_date : data[i][8]);
      sheet.getRange(i + 1, 10).setValue(payload.remarks !== undefined ? payload.remarks : data[i][9]);
      sheet.getRange(i + 1, 12).setValue(now);
      sheet.getRange(i + 1, 13).setValue(newScheduled);
      sheet.getRange(i + 1, 14).setValue(newLeadType);
      if (payload.location !== undefined) {
        sheet.getRange(i + 1, 20).setValue(String(payload.location || '').trim());
      }
      if (payload.job_code !== undefined) {
        ensureSubTasksExtraColumns_();
        sheet.getRange(i + 1, 22).setValue(normalizeJobCode_(payload.job_code));
      }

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

      // หากเปลี่ยนเวลานัดหมาย ให้รีเซ็ต flag แจ้งเตือนล่วงหน้า
      if (String(oldScheduled) !== String(newScheduled)) {
        sheet.getRange(i + 1, 15).setValue(false);
        sheet.getRange(i + 1, 16).setValue(false);
      }

      // แจ้งเตือนหากมีการเปลี่ยนผู้รับผิดชอบ (Smart Diff), ยกเลิกงาน, เลื่อนนัด หรือเปลี่ยนสถานะ
      const oldList = parseAssignees_(oldAssignee);
      const newList = parseAssignees_(newAssignee);
      const teamChanged = (oldList.join(',') !== newList.join(','));
      if (teamChanged || oldStatus !== newStatus) invalidateStaffWorkloadCache_();
      const scheduleChanged = String(oldScheduled) !== String(newScheduled);
      const mainTask = getSheetObjects_(SHEETS.MAIN_TASKS).find(m => m.main_task_id === newMainTaskId);
      const mtTitle = mainTask ? (mainTask.seq_no + '. ' + mainTask.title) : newMainTaskId;

      if (teamChanged) {
        notifyTeamChange_({
          taskId: payload.task_id,
          mainTaskId: newMainTaskId,
          mainTaskTitle: mtTitle,
          taskDesc: payload.description || data[i][3],
          location: payload.location !== undefined ? String(payload.location || '').trim() : (data[i][19] || ''),
          dueDate: payload.due_date !== undefined ? payload.due_date : (data[i][8] || ''),
          status: newStatus,
          priority: payload.priority || data[i][5],
          scheduledAt: newScheduled,
          note: payload.remarks || '',
          updatedBy: user.name,
          folderUrl: mainTask ? (mainTask.drive_folder_url || '') : '',
          oldAssignee: oldAssignee,
          newAssignee: newAssignee
        });
      }

      if (teamChanged && String(user.role || '').toUpperCase() === 'SUPERVISOR') {
        ensureSubTasksExtraColumns_();
        sheet.getRange(i + 1, 25).setValue(user.name || '');
      }

      if (oldStatus !== newStatus || scheduleChanged) {
        let evTitle = 'แก้ไขข้อมูลงาน';
        if (newStatus === 'ยกเลิก') evTitle = '❌ แจ้งยกเลิกงานด่วน';
        else if (scheduleChanged) evTitle = '📅 แจ้งเลื่อนวัน-เวลานัดหมายงาน';

        sendNotification_({
          taskId: payload.task_id,
          event: evTitle,
          mainTaskTitle: mtTitle,
          taskDesc: payload.description || data[i][3],
          jobCode: String(data[i][21] || '').trim(),
          location: payload.location !== undefined ? String(payload.location || '').trim() : (data[i][19] || ''),
          dueDate: payload.due_date !== undefined ? payload.due_date : (data[i][8] || ''),
          assignee: newAssignee || 'ยังไม่ระบุ',
          status: newStatus,
          statusTag: newStatus,
          priority: payload.priority || data[i][5],
          scheduledAt: newScheduled,
          note: payload.remarks || '',
          updatedBy: user.name,
          assignedBy: resolveTaskAssignerName_(data[i], payload.task_id) || user.name,
          notifyCategory: 'PROGRESS',
          folderUrl: mainTask ? (mainTask.drive_folder_url || '') : '',
          notifyAssigneeDirect: true
        });
      }

      return { success: true };
    }
  }
  throw new Error('ไม่พบรายการงานที่ต้องการแก้ไข');
}

/**
 * เรียกงานที่ปิดเสร็จสิ้นไปแล้วกลับมาแก้ไข (Rework / Claim) - เฉพาะแอดมิน
 */
function reopenTaskForRework(token, payload) {
  const user = requireAuth_(token, true);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
  const data = subSheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(payload.task_id)) {
      const now = formatDateTime_(new Date());
      const oldCount = Number(data[i][17]) || 0;
      const newCount = oldCount + 1;
      const newAssignee = payload.assignee !== undefined && payload.assignee !== '' ? payload.assignee : data[i][4];
      const newScheduled = payload.scheduled_at || data[i][12] || '';
      const reason = String(payload.reason || '').trim() || 'เรียกงานกลับมาแก้ไข (Rework)';
      const newStatus = 'กำลังดำเนินการ';

      subSheet.getRange(i + 1, 5).setValue(newAssignee);
      subSheet.getRange(i + 1, 6).setValue(payload.priority || 'ด่วน');
      subSheet.getRange(i + 1, 7).setValue(newStatus);
      subSheet.getRange(i + 1, 8).setValue(20);
      subSheet.getRange(i + 1, 10).setValue('[งานแก้ครั้งที่ ' + newCount + '] ' + reason);
      subSheet.getRange(i + 1, 12).setValue(now);
      subSheet.getRange(i + 1, 13).setValue(newScheduled);
      subSheet.getRange(i + 1, 15).setValue(false);
      subSheet.getRange(i + 1, 16).setValue(false);
      subSheet.getRange(i + 1, 17).setValue(false);
      subSheet.getRange(i + 1, 18).setValue(newCount);

      const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
      logSheet.appendRow([
        'LOG-RW-' + tsCode,
        data[i][0],
        data[i][1],
        'แจ้งงานแก้ (Rework)',
        newStatus,
        'เรียกงานกลับมาแก้ครั้งที่ ' + newCount + ': ' + reason,
        user.name,
        '[]',
        '[]',
        now
      ]);

      const mainTask = getSheetObjects_(SHEETS.MAIN_TASKS).find(m => m.main_task_id === data[i][1]);
      invalidateStaffWorkloadCache_();
      sendNotification_({
        taskId: data[i][0],
        event: '🔁 แจ้งเตือนงานแก้ / งานเคลม (Rework ครั้งที่ ' + newCount + ')',
        mainTaskTitle: mainTask ? (mainTask.seq_no + '. ' + mainTask.title) : data[i][1],
        taskDesc: data[i][3],
        jobCode: String(data[i][21] || '').trim(),
        assignee: newAssignee || 'ยังไม่ระบุ',
        status: newStatus,
        priority: payload.priority || 'ด่วน',
        scheduledAt: newScheduled,
        note: reason,
        updatedBy: user.name,
        assignedBy: resolveTaskAssignerName_(data[i], data[i][0]) || user.name,
        notifyCategory: 'NEW_JOB',
        folderUrl: mainTask ? (mainTask.drive_folder_url || '') : '',
        notifyAssigneeDirect: true
      });

      return { success: true, rework_count: newCount };
    }
  }
  throw new Error('ไม่พบรายการงานที่ต้องการเรียกกลับมาแก้');
}

function deleteSubTask(token, taskId) {
  requireAuth_(token, true);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(taskId)) {
      sheet.deleteRow(i + 1);
      invalidateStaffWorkloadCache_();
      return { success: true };
    }
  }
  throw new Error('ไม่พบรายการงานที่ต้องการลบ');
}

/**
 * ซ่อน / เลิกซ่อนรายการงานที่เสร็จสิ้นแล้ว (Admin และหัวหน้างาน)
 */
function setSubTaskHidden(token, taskId, isHidden) {
  requireAuth_(token, 'SUPERVISOR');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SUB_TASKS);

  // ตรวจสอบว่ามีคอลัมน์ is_hidden แล้วหรือยัง (ถ้ายังไม่มีให้สร้างให้อัตโนมัติ)
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  let hiddenCol = headers.indexOf('is_hidden') + 1;
  if (hiddenCol === 0) {
    hiddenCol = sheet.getLastColumn() + 1;
    sheet.getRange(1, hiddenCol).setValue('is_hidden').setBackground('#0f766e').setFontColor('#ffffff').setFontWeight('bold');
  }

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(taskId)) {
      if (isHidden && String(data[i][6]) !== 'เสร็จสิ้น') {
        throw new Error('สามารถซ่อนได้เฉพาะงานที่มีสถานะ "เสร็จสิ้น" แล้วเท่านั้น');
      }
      sheet.getRange(i + 1, hiddenCol).setValue(Boolean(isHidden));
      return { success: true, is_hidden: Boolean(isHidden) };
    }
  }
  throw new Error('ไม่พบรายการงานที่ต้องการซ่อน/เลิกซ่อน');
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
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
    const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);

    const subData = subSheet.getDataRange().getValues();
    let rowIdx = -1;
    let taskRow = null;
    for (let i = 1; i < subData.length; i++) {
      if (String(subData[i][0]) === String(payload.task_id)) {
        rowIdx = i + 1;
        taskRow = subData[i];
        break;
      }
    }
    if (rowIdx === -1) throw new Error('ไม่พบรายการงานนี้ในระบบ');

    const mainTaskId = taskRow[1];
    let statusAfter = payload.status_after || taskRow[6];
    let progress = payload.progress !== undefined ? Number(payload.progress) : Number(taskRow[7]);

    // ผู้ปฏิบัติงาน (STAFF) ไม่สามารถปิดงานเป็น "เสร็จสิ้น" เองได้ ต้องส่ง "รอตรวจรับ" ให้หัวหน้างาน/Admin ตรวจ
    if (user.role !== 'ADMIN' && user.role !== 'SUPERVISOR' && statusAfter === 'เสร็จสิ้น') {
      statusAfter = 'รอตรวจรับ';
    }
    if (statusAfter === 'เสร็จสิ้น') progress = 100;

    // ตรวจสอบ/สร้างโฟลเดอร์ Google Drive ตามงานหลักอัตโนมัติ
    const folderInfo = ensureMainTaskFolder_(mainTaskId);
    const folder = DriveApp.getFolderById(folderInfo.id);

    // อัปโหลดรูปภาพทั้งหมดลงในโฟลเดอร์งานหลัก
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

      try {
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (shareErr) {
        // กรณีองค์กรจำกัดสิทธิ์แชร์สาธารณะ ให้ข้ามได้โดยไม่ทำให้การบันทึกพัง
      }

      uploadedFileIds.push(file.getId());
      uploadedUrls.push(file.getUrl());
    });

    // บันทึกประวัติลงชีต TaskLogs
    const now = formatDateTime_(new Date());
    const logId = 'LOG-' + timestampCode + '-' + String(Math.floor(Math.random() * 900 + 100));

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
    subSheet.getRange(rowIdx, 7).setValue(statusAfter);
    subSheet.getRange(rowIdx, 8).setValue(progress);
    subSheet.getRange(rowIdx, 12).setValue(now);
    invalidateStaffWorkloadCache_();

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
  } finally {
    lock.releaseLock();
  }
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
  return {
    success: true,
    staffList: getSheetObjects_(SHEETS.STAFF),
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
  return getAllTeamsList_().filter(t => t.is_active && t.name);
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
  if (targetRole === 'ADMIN' && activeAdminCount <= 1) {
    throw new Error('ไม่สามารถลบ Admin คนสุดท้ายในระบบได้');
  }

  sheet.deleteRow(targetRow);
  invalidateStaffWorkloadCache_();
  return { success: true };
}

function saveStaffMember(token, payload) {
  requireAuth_(token, 'SUPERVISOR');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.STAFF);
  const data = sheet.getDataRange().getValues();

  const name = String(payload.name || '').trim();
  const pin = String(payload.pin || '').trim();
  const role = String(payload.role || 'STAFF').toUpperCase();
  if (!name) throw new Error('กรุณาระบุชื่อผู้ใช้งาน');
  if (!pin || pin.length < 4) throw new Error('กรุณากำหนดรหัส PIN อย่างน้อย 4 หลัก');

  if (payload.staff_id) {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(payload.staff_id)) {
        sheet.getRange(i + 1, 2).setValue(name);
        sheet.getRange(i + 1, 3).setValue(role);
        sheet.getRange(i + 1, 4).setNumberFormat('@').setValue(pin);
        sheet.getRange(i + 1, 5).setValue(payload.department || 'งานอาคารสถานที่');
        sheet.getRange(i + 1, 6).setValue(payload.email || '');
        const isAct = payload.is_active !== false;
        const lineUid = String(payload.line_user_id || '').trim();
        sheet.getRange(i + 1, 7).setValue(isAct);
        sheet.getRange(i + 1, 8).setNumberFormat('@').setValue(lineUid);
        invalidateStaffWorkloadCache_();
        if (lineUid) { try { syncUserRichMenu_(lineUid, isAct ? role : 'INACTIVE'); } catch (e) {} }
        return { success: true };
      }
    }
  }

  let maxNum = 0;
  for (let i = 1; i < data.length; i++) {
    const m = String(data[i][0] || '').match(/(\d+)$/);
    if (m) maxNum = Math.max(maxNum, Number(m[1]));
  }
  const newId = 'STF-' + padZero_(maxNum + 1, 3);
  const newRow = sheet.getLastRow() + 1;
  const newLineUid = String(payload.line_user_id || '').trim();
  sheet.getRange(newRow, 1, 1, 8).setValues([[
    newId, name, role, pin, payload.department || 'งานอาคารสถานที่',
    payload.email || '', true, newLineUid
  ]]);
  sheet.getRange(newRow, 4).setNumberFormat('@').setValue(pin);
  sheet.getRange(newRow, 8).setNumberFormat('@').setValue(newLineUid);
  invalidateStaffWorkloadCache_();
  if (newLineUid) { try { syncUserRichMenu_(newLineUid, role); } catch (e) {} }
  return { success: true, staff_id: newId };
}

function saveSystemSettings(token, payload) {
  requireAuth_(token, 'SUPERVISOR');
  const allowedKeys = [
    'ORG_NAME', 'CODE_PREFIX', 'EMAIL_ENABLED', 'EMAIL_RECIPIENTS',
    'LINE_ENABLED', 'LINE_CHANNEL_TOKEN', 'LINE_GROUP_ID', 'WEB_APP_URL', 'LINE_LIFF_ID',
    'LINE_LOGIN_CHANNEL_ID', 'PHOTO_STAMP_LIFF_ID',
    'PLAN_AUTO_APPROVE_TIME', 'ROUTINE_SUMMARY_TIME', 'PRESET_LOCATIONS',
    'WORK_START_TIME', 'WORK_END_TIME', 'LUNCH_START_TIME', 'LUNCH_END_TIME',
    'GEMINI_OCR_ENABLED', 'GEMINI_API_KEY', 'GEMINI_MODEL'
  ];
  allowedKeys.forEach(key => {
    if (payload[key] !== undefined) {
      setSettingValue_(key, String(payload[key]));
    }
  });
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
 * หา LINE User ID ของหัวหน้างานที่มอบหมายงานให้ช่างคนนั้น (สำหรับแจ้งการมาทำงาน: ไม่ส่ง Admin และไม่ส่งหัวหน้าคนอื่น)
 */
function resolveAttendanceSupervisorIds_(staffName) {
  const activeStaff = getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active) && isValidLineTargetId_(s.line_user_id));
  const supByName = {};
  const allSupIds = [];
  activeStaff.forEach(s => {
    const r = String(s.role || '').trim().toUpperCase();
    if (r === 'SUPERVISOR') {
      const uid = String(s.line_user_id).trim();
      supByName[String(s.name || '').trim()] = uid;
      allSupIds.push(uid);
    }
  });
  if (!allSupIds.length) return [];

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
  if (matchedOpen.size > 0) return Array.from(matchedOpen);
  if (matchedAny.size > 0) return Array.from(matchedAny);
  // Fallback กรณีช่างยังไม่มีงานที่บันทึกชื่อผู้มอบหมาย (ยังคงไม่ส่งให้ Admin!)
  return allSupIds.length === 1 ? allSupIds : [];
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
      (info.dueDate ? '\n📅 กำหนดเสร็จ: ' + info.dueDate : '') +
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
    // - หากเปิดงานโดย Admin หรือไม่พบชื่อหัวหน้างานใน assigned_by -> แจ้งหัวหน้างานที่ใช้งานอยู่ด้วย (ยกเว้นเบิกเงินทั่วไปไม่ผูกใบงาน)
    const assignerName = String(info.assignedBy || '').trim();
    const shouldCheckSupervisor =
      category === 'PROGRESS' ||
      category === 'NEW_JOB' ||
      category === 'ADVANCE_PLAN' ||
      (category === 'FINANCE' && Boolean(info.isTaskLinked));

    if (shouldCheckSupervisor && supStaff.length > 0) {
      const matchedSup = assignerName
        ? supStaff.find(s => String(s.name || '').trim() === assignerName)
        : null;
      if (matchedSup) {
        targetIds.add(String(matchedSup.line_user_id).trim());
      } else if (category !== 'FINANCE') {
        supStaff.forEach(s => targetIds.add(String(s.line_user_id).trim()));
      }
    }

    // กรณีระบบยังไม่ได้ผูก LINE User ID รายบุคคลเลย (targetIds ว่าง) จึงค่อย fallback ไปกลุ่มกลาง (ยกเว้น Attendance)
    if (targetIds.size === 0 && category !== 'ATTENDANCE') {
      const rawGroupId = String(settings['LINE_GROUP_ID'] || '').trim();
      if (isValidLineTargetId_(rawGroupId)) targetIds.add(rawGroupId);
    }

    const managerIdSet = {};
    const staffIdSet = {};
    activeStaff.forEach(s => {
      const uid = String(s.line_user_id || '').trim();
      const r = String(s.role || '').trim().toUpperCase();
      if (!uid) return;
      if (r === 'ADMIN' || r === 'SUPERVISOR') managerIdSet[uid] = true;
      else staffIdSet[uid] = true;
    });

    const pushItems = Array.from(targetIds).map(toId => {
      const isPrivateUser = /^U[0-9a-fA-F]{10,}$/.test(toId);
      const useManagerMsgs = Boolean(managerQuickAction && managerIdSet[toId]);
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
    // อัปเกรดคอลัมน์ใหม่ให้อัตโนมัติหากชีตเดิมมีคอลัมน์ไม่ครบ
    const existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    headers.forEach(h => {
      if (existingHeaders.indexOf(h) === -1) {
        const nextCol = sheet.getLastColumn() + 1;
        sheet.getRange(1, nextCol).setValue(h).setBackground(headerBg).setFontColor('#ffffff').setFontWeight('bold');
      }
    });
  }
  return sheet;
}

function getSheetObjects_(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const data = sheet.getDataRange().getValues();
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
  return result;
}

function getSettingsMap_() {
  const rows = getSheetObjects_(SHEETS.SETTINGS);
  const map = {};
  rows.forEach(r => {
    map[r.key] = r.value;
  });
  return map;
}

function seedSettingsIfMissing_(pairs) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SETTINGS);
  const existing = getSettingsMap_();
  pairs.forEach(p => {
    if (existing[p[0]] === undefined) {
      sheet.appendRow(p);
    }
  });
}

function setSettingValue_(key, value) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SETTINGS);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(key)) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value, '']);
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
  try {
    const c = CacheService.getScriptCache();
    c.removeAll(['STAFF_WORKLOAD_CACHE', 'OPEN_TASKS_CACHE', 'PS_BOOT_BUNDLE_V1', 'PS_SETTINGS_V1']);
  } catch (e) {}
}

function ensureSubTasksExtraColumns_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, SHEETS.SUB_TASKS, [
    'task_id', 'main_task_id', 'sub_no', 'description', 'assignee',
    'priority', 'status', 'progress', 'due_date', 'remarks',
    'created_at', 'updated_at', 'scheduled_at', 'notify_lead_type',
    'notified_prejob', 'notified_delay', 'notified_completion',
    'rework_count', 'initial_photo_url', 'location', 'is_hidden',
    'job_code', 'plan_submitted_by', 'plan_cutoff_at', 'assigned_by'
  ], '#0f766e');
}

function normalizeJobCode_(raw) {
  return String(raw || '').replace(/[#\s]+/g, '').trim().toUpperCase();
}

function generateNextJobCode_() {
  ensureSubTasksExtraColumns_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  let maxNum = 0;
  if (sheet && sheet.getLastRow() > 1 && sheet.getLastColumn() >= 22) {
    const vals = sheet.getRange(2, 22, sheet.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < vals.length; i++) {
      const m = String(vals[i][0] || '').trim().toUpperCase().match(/^J(\d+)$/);
      if (m) maxNum = Math.max(maxNum, Number(m[1]));
    }
  }
  return 'J' + padZero_(maxNum + 1, 2);
}

/**
 * แคชงานที่เปิดอยู่ทั้งหมดไว้ในหน่วยความจำ (CacheService) เพื่อให้ค้นหาด้วย job_code ได้ใน ~10ms
 */
function getOpenTasksCache_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('OPEN_TASKS_CACHE');
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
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
  try { cache.put('OPEN_TASKS_CACHE', JSON.stringify(openTasks), 600); } catch (e) {}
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

  // แสดงเฉพาะช่างที่ active และผูก line_user_id แล้วเท่านั้น
  const linkedStaff = getSheetObjects_(SHEETS.STAFF)
    .filter(s => isTrue_(s.is_active) && String(s.line_user_id || '').trim() !== '');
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
    const allMain = getSheetObjects_(SHEETS.MAIN_TASKS);
    const seqNo = allMain.reduce((m, x) => Math.max(m, Number(x.seq_no) || 0), 0) + 1;
    mainTaskId = 'MT-' + padZero_(allMain.length + 1, 3);
    const cf = createDriveFolderForMainTask_(seqNo, newMainTaskTitle);
    ss.getSheetByName(SHEETS.MAIN_TASKS).appendRow([
      mainTaskId, seqNo, newMainTaskTitle, 'งานอาคารสถานที่', cf.id, cf.url, true, now
    ]);
  }

  const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
  const siblings = getSheetObjects_(SHEETS.SUB_TASKS).filter(t => t.main_task_id === mainTaskId);
  const subNo = siblings.reduce((m, x) => Math.max(m, Number(x.sub_no) || 0), 0) + 1;
  const taskId = 'T-' + mainTaskId.replace('MT-', '') + '-' + padZero_(subNo, 2) + '-' + String(Date.now()).slice(-3);
  const jobCode = normalizeJobCode_(p.jobCode) || generateNextJobCode_();
  const assignees = parseAssignees_(p.assignees || []);
  const assigneeStr = formatAssignees_(assignees);
  const assigneeDisplay = formatAssigneesDisplay_(assignees);
  const location = String(p.location || '').trim();
  const remarks = String(p.remarks || '').trim();
  const actorName = String(p.actorName || (actorRole === 'ADMIN' ? 'Admin' : 'หัวหน้างาน')).trim();

  const folderInfo = ensureMainTaskFolder_(mainTaskId);
  let driveFileId = '', driveFileUrl = '';
  if (p.photoMsgId && channelToken) {
    const saved = saveLinePhotoToDrive_(channelToken, p.photoMsgId, folderInfo.id, taskId + '_แผนงาน');
    if (saved) { driveFileId = saved.id; driveFileUrl = saved.url; }
  }

  const isAdminDirect = (actorRole === 'ADMIN');
  const initialStatus = isAdminDirect ? 'รอดำเนินการ' : 'รออนุมัติแผน';
  const scheduledAt = scheduledDate ? (scheduledDate + ' 08:00') : '';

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
  const data = subSheet.getDataRange().getValues();
  let rowIdx = -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(editMeta.taskId)) { rowIdx = i + 1; break; }
  }
  if (rowIdx === -1) throw new Error('ไม่พบแผนงานในระบบ');

  const assignees = parseAssignees_(p.assignees || []);
  const assigneeStr = formatAssignees_(assignees);
  const scheduledDate = normalizeDateInput_(p.scheduledDate || '');
  const jobCode = normalizeJobCode_(p.jobCode) || String(data[rowIdx - 1][21] || '') || generateNextJobCode_();
  const now = formatDateTime_(new Date());

  if (p.mainTaskId) subSheet.getRange(rowIdx, 2).setValue(String(p.mainTaskId).trim());
  if (p.description) subSheet.getRange(rowIdx, 4).setValue(String(p.description).trim());
  subSheet.getRange(rowIdx, 5).setValue(assigneeStr);
  subSheet.getRange(rowIdx, 9).setValue(scheduledDate);
  if (p.remarks !== undefined) subSheet.getRange(rowIdx, 10).setValue(String(p.remarks || '').trim());
  subSheet.getRange(rowIdx, 12).setValue(now);
  if (scheduledDate) subSheet.getRange(rowIdx, 13).setValue(scheduledDate + ' 08:00');
  if (p.location !== undefined) subSheet.getRange(rowIdx, 20).setValue(String(p.location || '').trim());
  subSheet.getRange(rowIdx, 22).setValue(jobCode);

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
  const data = subSheet.getDataRange().getValues();
  let rowIdx = -1, row = null;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(taskId)) { rowIdx = i + 1; row = data[i]; break; }
  }
  if (rowIdx === -1) return { ok: false, reason: 'NOT_FOUND' };
  if (String(row[6] || '').trim() !== 'รออนุมัติแผน') {
    return { ok: false, reason: 'ALREADY_PROCESSED', currentStatus: row[6] };
  }

  const now = formatDateTime_(new Date());
  subSheet.getRange(rowIdx, 7).setValue('รอดำเนินการ');
  subSheet.getRange(rowIdx, 12).setValue(now);
  invalidateStaffWorkloadCache_();

  const mt = getSheetObjects_(SHEETS.MAIN_TASKS).find(m => m.main_task_id === row[1]);
  const mtTitle = mt ? (mt.seq_no + '. ' + mt.title) : row[1];
  const jobCode = String(row[21] || '').trim();
  const noteText = customNote || (isAutoDispatch ? 'อนุมัติและส่งมอบหมายงานอัตโนมัติเมื่อครบกำหนดเวลา' : ('อนุมัติแผนงานล่วงหน้าโดย ' + approverName));

  const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  logSheet.appendRow([
    'LOG-AP-' + tsCode, taskId, row[1],
    isAutoDispatch ? 'ส่งงานอัตโนมัติ (ครบเวลาตัดรอบ)' : 'อนุมัติแผนงานล่วงหน้า',
    'รอดำเนินการ', noteText, approverName || 'Admin', '[]', '[]', now
  ]);

  // ส่งการ์ดมอบหมายงานเข้า LINE ของช่างทุกคนที่เกี่ยวข้อง + หัวหน้างานที่เสนอแผน + Admin (รหัสงานใหญ่พิเศษ!)
  sendNotification_({
    taskId: taskId,
    event: isAutoDispatch ? '⏰ มอบหมายงานล่วงหน้าอัตโนมัติ (ครบเวลาตัดรอบ)' : '✅ อนุมัติแผนงาน — มอบหมายงานใหม่',
    mainTaskTitle: mtTitle,
    taskDesc: row[3],
    jobCode: jobCode,
    location: row[19] || '',
    dueDate: row[8] ? String(row[8]).slice(0, 10) : '',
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
  const data = subSheet.getDataRange().getValues();
  let rowIdx = -1, row = null;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(taskId)) { rowIdx = i + 1; row = data[i]; break; }
  }
  if (rowIdx === -1) return { ok: false, reason: 'NOT_FOUND' };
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
  const data = subSheet.getDataRange().getValues();
  let rowIdx = -1, taskRow = null;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(swapMeta.taskId)) { rowIdx = i + 1; taskRow = data[i]; break; }
  }
  if (rowIdx === -1) throw new Error('ไม่พบรายการงานในระบบ');

  const oldAssigneeStr = String(taskRow[4] || '');
  const now = formatDateTime_(new Date());
  subSheet.getRange(rowIdx, 5).setValue(newAssigneeStr);
  subSheet.getRange(rowIdx, 12).setValue(now);
  invalidateStaffWorkloadCache_();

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

function maybeSendDailyRoutineSummary_(settings) {
  try {
    const targetHHmm = String((settings && settings['ROUTINE_SUMMARY_TIME']) || '').trim();
    if (!/^\d{1,2}:\d{2}$/.test(targetHHmm)) return; // เว้นว่าง = ไม่ส่งอัตโนมัติ (ประหยัดโควตา LINE)
    if (!isLinePushActive_(settings)) return;

    const tz = Session.getScriptTimeZone();
    const now = new Date();
    const todayIso = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('ROUTINE_SUMMARY_SENT_DATE') === todayIso) return;

    const parts = targetHHmm.split(':');
    const targetMins = Number(parts[0]) * 60 + Number(parts[1]);
    const nowMins = now.getHours() * 60 + now.getMinutes();
    if (nowMins < targetMins) return;

    const board = buildRoutineChecklistForDate_(todayIso);
    if (!board.checklist || board.checklist.length === 0) {
      props.setProperty('ROUTINE_SUMMARY_SENT_DATE', todayIso);
      return;
    }

    const doneItems = board.checklist.filter(x => x.done);
    const pendingItems = board.checklist.filter(x => !x.done);
    const issueItems = board.checklist.filter(x => x.log_status === 'แจ้งผิดปกติ');

    let msg =
      '🔁 สรุปงานประจำวัน (' + todayIso + ')\n' +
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
      msg += '🎉 ส่งงานประจำครบทุกจุดแล้ววันนี้!';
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
