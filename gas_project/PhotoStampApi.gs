/**
 * ============================================================================
 * UNIFIED LINE PHOTO STAMP API (LIFF on GitHub Pages -> SBAC Apps Script DB)
 * เชื่อมตรงกับฐานข้อมูลเดิม: MainTasks, SubTasks, TaskLogs, Staff, Teams, Attendance
 * + เก็บประวัติการตรวจพิสูจน์ (SHA-256, EXIF, GPS, TIME_GAP) ในชีต PhotoStampLog
 * ============================================================================
 */

const PS_TIMEZONE = 'Asia/Bangkok';
const PS_MAX_IMAGE_BYTES = 8 * 1024 * 1024; // ~8 MB decoded JPEG
const PS_MAX_PHOTOS_DEFAULT = 10;
const PS_TIME_GAP_DEFAULT = 10;
const PS_SHEET_LOG = 'PhotoStampLog';

const PS_LOG_HEADERS = [
  'submission_id', 'verification_code', 'photo_index', 'photo_code',
  'mode', 'status_tag', 'task_id', 'main_task_id',
  'file_id', 'file_url', 'file_name', 'sha256',
  'source', 'capture_time_client', 'exif_found',
  'device_time_at_send', 'server_time_at_upload', 'time_gap_minutes',
  'lat', 'lng', 'gps_accuracy_m', 'address',
  'width', 'height', 'bytes', 'flags',
  'staff_name', 'line_user_id', 'device_info'
];

// ============================================================================
// 1. MAIN POST ROUTER (เรียกจาก doPost ใน LineBot.gs เมื่อพบ body.psAction)
// ============================================================================
function handlePhotoStampPost_(body) {
  try {
    const action = String(body.psAction || '').trim();
    const idToken = String(body.idToken || '').trim();
    if (!action) return psErr_('BAD_REQUEST', 'ไม่ระบุคำสั่ง psAction');

    // ใช้แคชความเร็วสูง (0 Sheet Reads เมื่อแคชอุ่น) แทนการเปิดอ่าน Google Sheet ซ้ำทุกคำสั่ง
    const bootBundle = psGetSharedBootstrapBundle_();
    const loginChannelId = bootBundle.loginChannelId;
    if (!loginChannelId) {
      console.error('Missing LINE_LOGIN_CHANNEL_ID in Settings or Script Properties');
      return psErr_('SERVER_ERROR', 'ยังไม่ได้ตั้งค่า LINE Login Channel ID ในหน้า "ตั้งค่า & ทีมงาน"');
    }

    // ตรวจสอบ LINE ID Token บนเซิร์ฟเวอร์ทุกครั้ง (มีแคชอายุสั้นตาม exp ของ Token)
    const auth = psVerifyLineIdToken_(idToken, loginChannelId);
    if (!auth.ok) {
      return psErr_('AUTH_FAILED', 'ยืนยันตัวตน LINE ไม่สำเร็จหรือหมดอายุ กรุณาปิดแล้วเปิดหน้านี้ใหม่');
    }

    const staffRec = bootBundle.staffByLineId[auth.lineUserId] || null;
    const isActiveStaff = Boolean(staffRec && staffRec.is_active);
    const allowed = bootBundle.requireAllowlist ? isActiveStaff : true;

    const actor = {
      lineUserId: auth.lineUserId,
      displayName: auth.displayName || (staffRec ? staffRec.name : auth.lineUserId),
      staffName: isActiveStaff ? staffRec.name : (auth.displayName || auth.lineUserId),
      role: isActiveStaff ? String(staffRec.role || 'STAFF').toUpperCase() : 'STAFF',
      payType: isActiveStaff ? normalizePayType_(staffRec.pay_type) : 'MONTHLY_OT',
      isLinked: isActiveStaff,
      allowed: allowed
    };

    if (action === 'bootstrap') {
      return psJson_(psHandleBootstrap_(body, bootBundle, actor));
    }

    if (!actor.allowed) {
      return psErr_('NOT_ALLOWED', 'บัญชี LINE ของคุณยังไม่ได้รับอนุญาตในหน้า "ตั้งค่า & ทีมงาน"');
    }

    const settings = psGetCachedSettings_();
    if (action === 'address') {
      return psJson_(psHandleAddress_(body, settings));
    }
    if (action === 'uploadPhoto') {
      return psJson_(psHandleUploadPhoto_(body, settings, actor));
    }
    if (action === 'complete') {
      return psJson_(psHandleComplete_(body, settings, actor));
    }
    if (action === 'submitPlan') {
      return psJson_(psHandleSubmitPlan_(body, settings, actor));
    }
    if (action === 'ocrFuelPump') {
      if (typeof FleetService_ocrFuelPump_ !== 'function') {
        return psErr_('NOT_AVAILABLE', 'ยังไม่ได้ติดตั้งโมดูล FleetService.gs');
      }
      return psJson_(FleetService_ocrFuelPump_(body.imageBase64, settings));
    }
    if (action === 'ocrOdometer') {
      if (typeof FleetService_ocrOdometer_ !== 'function') {
        return psErr_('NOT_AVAILABLE', 'ยังไม่ได้ติดตั้งโมดูล FleetService.gs');
      }
      return psJson_(FleetService_ocrOdometer_(body.imageBase64, settings));
    }

    return psErr_('BAD_REQUEST', 'ไม่รองรับคำสั่งนี้');
  } catch (err) {
    console.error('handlePhotoStampPost_ error: ' + (err && err.message ? err.message : String(err)));
    if (err && err.code) {
      return psErr_(err.code, err.userMessage || 'เกิดข้อผิดพลาด');
    }
    const rawErrMsg = String(err && err.message ? err.message : err).slice(0, 120);
    return psErr_('SERVER_ERROR', 'เกิดข้อผิดพลาดภายในระบบ (' + rawErrMsg + ')');
  }
}

// ============================================================================
// 2. FAST UNIFIED BOOTSTRAP CACHE — รวมการอ่านชีต 11 รอบเหลือ 0 รอบเมื่อแคชอุ่น (~15ms)!
// ============================================================================
function psGetCachedSettings_() {
  const cache = CacheService.getScriptCache();
  try {
    const raw = cache.get('PS_SETTINGS_V1');
    if (raw) return JSON.parse(raw);
  } catch (e) {}
  const s = getSettingsMap_();
  try { cache.put('PS_SETTINGS_V1', JSON.stringify(s), 300); } catch (e) {}
  return s;
}

function psGetSharedBootstrapBundle_() {
  const cache = CacheService.getScriptCache();
  try {
    const cached = cache.get('PS_BOOT_BUNDLE_V1');
    if (cached) return JSON.parse(cached);
  } catch (e) {}

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = psGetCachedSettings_();
  const props = PropertiesService.getScriptProperties().getProperties();

  // 1) MainTasks (1 read)
  const mainTasks = [];
  const activeMainMap = {};
  const mtMap = {};
  const mtSheet = ss.getSheetByName(SHEETS.MAIN_TASKS);
  if (mtSheet && mtSheet.getLastRow() > 1) {
    const mtData = mtSheet.getDataRange().getValues();
    for (let i = 1; i < mtData.length; i++) {
      if (!isTrue_(mtData[i][6])) continue;
      const id = String(mtData[i][0] || '').trim();
      const seq = Number(mtData[i][1]) || 0;
      const title = String(mtData[i][2] || '').trim();
      if (!id) continue;
      activeMainMap[id] = true;
      mtMap[id] = seq + '. ' + title;
      mainTasks.push({ main_task_id: id, seq_no: seq, title: title });
    }
    mainTasks.sort((a, b) => a.seq_no - b.seq_no);
  }

  const cleanCodePrefix = String(settings['CODE_PREFIX'] || 'SB').trim().toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 4) || 'SB';
  const jobCodeRx = new RegExp('^' + cleanCodePrefix + '(\\d+)$');

  // 2) SubTasks (1 single-pass read -> openTasks + workloadMap + suggestedJobCode พร้อมกันในรอบเดียว!)
  const openTasks = [];
  const workloadMap = {};
  let maxJobNum = 0;
  const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  if (subSheet && subSheet.getLastRow() > 1) {
    const subData = subSheet.getDataRange().getValues();
    const hdr = subData[0].map(h => String(h || '').trim());
    const colLoc = hdr.indexOf('location');
    const colHidden = hdr.indexOf('is_hidden');
    const colJobCode = hdr.indexOf('job_code');

    for (let i = 1; i < subData.length; i++) {
      const r = subData[i];
      if (colJobCode > -1) {
        const jcRaw = String(r[colJobCode] || '').trim().toUpperCase();
        const jm = jcRaw.match(jobCodeRx);
        if (jm) maxJobNum = Math.max(maxJobNum, Number(jm[1]));
      }
      const mtId = String(r[1] || '').trim();
      if (!activeMainMap[mtId]) continue;
      if (colHidden > -1 && isTrue_(r[colHidden])) continue;
      const status = String(r[6] || 'รอดำเนินการ').trim();
      if (status === 'เสร็จสิ้น' || status === 'ยกเลิก' || status === 'รออนุมัติแผน') continue;

      const assignee = String(r[4] || '').trim();
      if (assignee) {
        const names = parseAssignees_(assignee);
        for (let k = 0; k < names.length; k++) {
          workloadMap[names[k]] = (workloadMap[names[k]] || 0) + 1;
        }
      }

      let dueStr = '';
      if (r[8]) {
        dueStr = (r[8] instanceof Date)
          ? Utilities.formatDate(r[8], PS_TIMEZONE, 'yyyy-MM-dd')
          : String(r[8]).slice(0, 10);
      }
      let schedStr = '';
      if (r[12]) {
        schedStr = (r[12] instanceof Date)
          ? Utilities.formatDate(r[12], PS_TIMEZONE, 'yyyy-MM-dd HH:mm')
          : String(r[12]).trim().slice(0, 16);
      }
      openTasks.push({
        task_id: String(r[0] || ''),
        main_task_id: mtId,
        main_task_title: mtMap[mtId] || mtId,
        job_code: colJobCode > -1 ? normalizeJobCode_(r[colJobCode]) : '',
        description: String(r[3] || ''),
        assignee: assignee,
        status: status,
        status_label: formatLineStatus_(status),
        due_date: dueStr,
        remarks: String(r[9] || ''),
        scheduled_at: schedStr,
        location: colLoc > -1 ? String(r[colLoc] || '') : '',
        priority: String(r[5] || 'ปกติ')
      });
    }
  }

  // 3) Staff (1 read -> staffByLineId + linkedStaff)
  const staffByLineId = {};
  const linkedStaff = [];
  const stSheet = ss.getSheetByName(SHEETS.STAFF);
  if (stSheet && stSheet.getLastRow() > 1) {
    const stData = stSheet.getDataRange().getValues();
    for (let i = 1; i < stData.length; i++) {
      const s = stData[i];
      const name = String(s[1] || '').trim();
      const role = String(s[2] || 'STAFF').trim().toUpperCase();
      const active = isTrue_(s[6]);
      const lineUid = String(s[7] || '').trim();
      const payType = normalizePayType_(s[8]);
      if (lineUid) {
        staffByLineId[lineUid] = { staff_id: String(s[0] || ''), name: name, role: role, pay_type: payType, is_active: active };
      }
      if (active && lineUid) {
        linkedStaff.push({
          staff_id: String(s[0] || ''),
          name: name,
          role: role,
          workload: workloadMap[name] || 0
        });
      }
    }
    linkedStaff.sort((a, b) => a.workload - b.workload);
  }

  // 4) Teams (1 optional read — ไม่อัปเดต Header ระหว่างอ่านเพื่อความเร็วสูงสุด)
  const teams = [];
  const tmSheet = ss.getSheetByName(SHEETS.TEAMS);
  if (tmSheet && tmSheet.getLastRow() > 1) {
    const tmData = tmSheet.getDataRange().getValues();
    const linkedNameSet = {};
    linkedStaff.forEach(ls => { linkedNameSet[ls.name] = true; });
    for (let i = 1; i < tmData.length; i++) {
      if (!isTrue_(tmData[i][3])) continue;
      const tName = String(tmData[i][1] || '').trim();
      const members = parseAssignees_(tmData[i][2]).filter(m => Boolean(linkedNameSet[m]));
      if (tName && members.length > 0) {
        teams.push({ team_id: String(tmData[i][0] || ''), name: tName, members: members });
      }
    }
  }

  // 5) Today's Routine Work Checklist (อ่านแบบเบาเพื่อไม่ชะลอการเปิดกล้อง)
  let todayRoutines = [];
  const todayIso = Utilities.formatDate(new Date(), PS_TIMEZONE, 'yyyy-MM-dd');
  try {
    if (ss.getSheetByName(SHEETS.ROUTINE_TEMPLATES)) {
      const rBoard = buildRoutineChecklistForDate_(todayIso);
      todayRoutines = rBoard.checklist || [];
    }
  } catch (e) {}

  const bundle = {
    orgName: settings['ORG_NAME'] || 'ระบบติดตามงาน',
    codePrefix: cleanCodePrefix,
    loginChannelId: String(settings['LINE_LOGIN_CHANNEL_ID'] || props['LINE_LOGIN_CHANNEL_ID'] || '').trim(),
    photoStampLiffId: String(settings['PHOTO_STAMP_LIFF_ID'] || '').trim(),
    requireAllowlist: String(settings['PS_REQUIRE_ALLOWLIST'] || props['REQUIRE_ALLOWLIST'] || 'FALSE').trim().toUpperCase() === 'TRUE',
    enableAddress: String(settings['ENABLE_ADDRESS'] || 'TRUE').toUpperCase() !== 'FALSE',
    mainTasks: mainTasks,
    openTasks: openTasks,
    todayRoutines: todayRoutines,
    routineDate: todayIso,
    staffByLineId: staffByLineId,
    linkedStaff: linkedStaff,
    teams: teams,
    presetLocations: getPresetLocations_(settings),
    suggestedJobCode: cleanCodePrefix + padZero_(maxJobNum + 1, 2),
    planCutoffTime: String(settings['PLAN_AUTO_APPROVE_TIME'] || '21:00').trim(),
    workEnd: normalizeSettingTimeHHmm_(settings['WORK_END_TIME'], '') || '17:00',
    workplaceLat: settings['WORKPLACE_LAT'] || '',
    workplaceLng: settings['WORKPLACE_LNG'] || '',
    workplaceRadiusM: Math.max(50, Number(settings['WORKPLACE_RADIUS_M']) || 500),
    fleetEnabled: (typeof FleetService_isEnabled_ === 'function') ? FleetService_isEnabled_(settings) : false,
    vehicles: (typeof FleetService_getActiveVehicles_ === 'function') ? FleetService_getActiveVehicles_(settings) : []
  };

  try { cache.put('PS_BOOT_BUNDLE_V1', JSON.stringify(bundle), 600); } catch (e) {}
  return bundle;
}

function psHandleBootstrap_(body, bundle, actor) {
  const isSup = (actor.role === 'ADMIN' || actor.role === 'SUPERVISOR');
  const todayIso = Utilities.formatDate(new Date(), PS_TIMEZONE, 'yyyy-MM-dd');
  let openTasks = actor.allowed
    ? (bundle.openTasks || []).map(t => {
        const schedIso = t.scheduled_at ? String(t.scheduled_at).slice(0, 10) : '';
        const isFutureAppt = Boolean((t.status === 'นัดหมายล่วงหน้า' || (schedIso && schedIso > todayIso)) && t.status !== 'กำลังดำเนินการ');
        return {
          task_id: t.task_id,
          main_task_id: t.main_task_id,
          main_task_title: t.main_task_title,
          job_code: t.job_code,
          description: t.description,
          assignee: t.assignee,
          is_mine: actor.isLinked ? isAssignedTo_(t.assignee, actor.staffName) : false,
          status: t.status,
          status_label: t.status_label,
          due_date: t.due_date,
          scheduled_at: t.scheduled_at || '',
          is_future_appt: isFutureAppt,
          location: t.location,
          priority: t.priority
        };
      })
    : [];

  const totalOpenCount = openTasks.length;
  if (!isSup) {
    openTasks = openTasks.filter(t => t.is_mine);
  }
  // เรียงงานที่ต้องทำวันนี้ขึ้นก่อน และจัดงานนัดหมายอนาคตไว้ด้านล่างเพื่อลดโอกาสกดผิดงาน
  openTasks.sort((a, b) => {
    if (a.is_future_appt !== b.is_future_appt) return a.is_future_appt ? 1 : -1;
    if (isSup && a.is_mine !== b.is_mine) return b.is_mine ? 1 : -1;
    return 0;
  });
  const myOpenCount = openTasks.filter(t => t.is_mine).length;

  let routines = actor.allowed
    ? (bundle.todayRoutines || []).map(r => ({
        routine_id: r.routine_id,
        title: r.title,
        location: r.location,
        assignee: r.assignee,
        due_time: r.due_time,
        done: Boolean(r.done),
        log_status: r.log_status || 'ยังไม่ส่ง',
        done_by: r.done_by || '',
        done_at: r.done_at || '',
        is_mine: actor.isLinked ? isAssignedTo_(r.assignee, actor.staffName) : false
      }))
    : [];
  const totalRoutineCount = routines.length;
  if (!isSup) {
    routines = routines.filter(r => r.is_mine);
  } else {
    routines.sort((a, b) => (b.is_mine ? 1 : 0) - (a.is_mine ? 1 : 0));
  }
  const myRoutineCount = routines.filter(r => r.is_mine).length;

  // หากฝั่งมือถือส่งพิกัด GPS ล่าสุดติดมาด้วยในรอบเดียว ให้แปลงที่อยู่กลับไปพร้อมกันเลย (ลดการยิง API ชนกัน 2 รอบ)
  let inlineAddress = '';
  if (actor.allowed && bundle.enableAddress && body && body.lat !== undefined && body.lng !== undefined) {
    const addrRes = psHandleAddress_(body, { ENABLE_ADDRESS: 'TRUE' });
    inlineAddress = (addrRes && addrRes.address) || '';
  }

  const tripCounts = (bundle.fleetEnabled && typeof FleetService_getTripCountsMap_ === 'function' && (actor.role === 'DRIVER' || isSup))
    ? FleetService_getTripCountsMap_(openTasks.map(t => t.task_id))
    : {};

  return {
    ok: true,
    appVersion: typeof APP_VERSION !== 'undefined' ? APP_VERSION : 'v5.0.0',
    serverTime: psFormatIso_(new Date()),
    orgName: bundle.orgName || 'ระบบติดตามงาน',
    codePrefix: bundle.codePrefix || 'SB',
    staff: actor,
    mainTasks: bundle.mainTasks || [],
    openTasks: openTasks,
    myOpenCount: myOpenCount,
    totalOpenCount: totalOpenCount,
    routines: routines,
    myRoutineCount: myRoutineCount,
    totalRoutineCount: totalRoutineCount,
    routineDate: bundle.routineDate || todayIso,
    presetLocations: bundle.presetLocations || getPresetLocations_(),
    staffList: bundle.linkedStaff || [],
    teams: bundle.teams || [],
    fleetEnabled: Boolean(bundle.fleetEnabled),
    vehicles: bundle.vehicles || [],
    tripCounts: tripCounts,
    suggestedJobCode: bundle.suggestedJobCode || ((bundle.codePrefix || 'SB') + '01'),
    planCutoffTime: bundle.planCutoffTime || '21:00',
    workEnd: bundle.workEnd || '17:00',
    maxPhotos: PS_MAX_PHOTOS_DEFAULT,
    enableAddress: bundle.enableAddress,
    address: inlineAddress
  };
}

// ============================================================================
// 3. OPTIONAL REVERSE GEOCODING
// ============================================================================
function psHandleAddress_(body, settings) {
  if (String(settings['ENABLE_ADDRESS'] || 'TRUE').toUpperCase() === 'FALSE') {
    return { ok: true, address: '' };
  }
  const lat = Number(body.lat);
  const lng = Number(body.lng);
  if (!isFinite(lat) || !isFinite(lng) || lat < -90 || lat > 90 || lng < -180 || lng > 180) {
    return { ok: true, address: '' };
  }
  try {
    const res = Maps.newGeocoder().setLanguage('th').reverseGeocode(lat, lng);
    if (res && res.status === 'OK' && res.results && res.results.length > 0) {
      return { ok: true, address: String(res.results[0].formatted_address || '').slice(0, 220) };
    }
  } catch (e) {
    console.error('psHandleAddress_ error: ' + e.message);
  }
  return { ok: true, address: '' };
}

// ============================================================================
// 4. UPLOAD ONE PHOTO PER REQUEST (Idempotent + เก็บเข้าโฟลเดอร์งานหลักตรง!)
// ============================================================================
function psHandleUploadPhoto_(body, settings, actor) {
  const submissionId = psLimit_(body.submissionId, 64);
  const verificationCode = psLimit_(body.verificationCode, 24);
  const photoIndex = parseInt(body.photoIndex, 10);
  const photoTotal = parseInt(body.photoTotal, 10);
  const photoCode = psLimit_(body.photoCode, 32) || (verificationCode + '-' + padZero_(photoIndex, 2));
  const mode = String(body.mode || 'PROGRESS').trim().toUpperCase();
  const statusTag = psLimit_(body.statusTag, 80);
  const source = String(body.source || '').trim().toLowerCase();
  const mimeType = String(body.mimeType || '').trim().toLowerCase();
  const imageBase64 = String(body.imageBase64 || '').trim();

  if (!submissionId || submissionId.length < 8) throw psApiErr_('BAD_REQUEST', 'รหัสชุดส่งภาพไม่ถูกต้อง');
  if (!verificationCode) throw psApiErr_('BAD_REQUEST', 'ไม่พบรหัสยืนยัน');
  if (!isFinite(photoIndex) || photoIndex < 1 || photoIndex > PS_MAX_PHOTOS_DEFAULT) throw psApiErr_('BAD_REQUEST', 'ลำดับรูปภาพไม่ถูกต้อง');
  if (!isFinite(photoTotal) || photoTotal < 1 || photoTotal > PS_MAX_PHOTOS_DEFAULT || photoIndex > photoTotal) throw psApiErr_('BAD_REQUEST', 'จำนวนรูปภาพไม่ถูกต้อง');
  if (source !== 'live' && source !== 'gallery') throw psApiErr_('BAD_REQUEST', 'แหล่งที่มาของภาพไม่ถูกต้อง');
  if (mimeType !== 'image/jpeg') throw psApiErr_('BAD_REQUEST', 'รองรับเฉพาะไฟล์ภาพ JPEG');
  if (!imageBase64) throw psApiErr_('BAD_REQUEST', 'ไม่พบข้อมูลภาพ');
  if (imageBase64.length > Math.ceil(PS_MAX_IMAGE_BYTES * 1.4)) throw psApiErr_('TOO_LARGE', 'ขนาดภาพใหญ่เกิน 8 MB');

  // ตรวจสิทธิ์หัวหน้างาน / Admin สำหรับปุ่มที่สงวนสิทธิ์
  const isSup = (actor.role === 'ADMIN' || actor.role === 'SUPERVISOR');
  const supOnly = ['ปิดงาน', 'ยกเลิกงาน', 'อนุมัติให้ซื้อของ/เติมน้ำมัน', 'โอนเงินเรียบร้อย'];
  if (supOnly.indexOf(statusTag) > -1 && !isSup) {
    throw psApiErr_('NOT_ALLOWED', 'ปุ่ม "' + statusTag + '" สงวนสิทธิ์เฉพาะหัวหน้างาน / Admin เท่านั้น');
  }

  let bytes;
  try {
    bytes = Utilities.base64Decode(imageBase64);
  } catch (e) {
    throw psApiErr_('BAD_REQUEST', 'อ่านข้อมูลภาพ Base64 ไม่สำเร็จ');
  }
  if (!bytes || !bytes.length) throw psApiErr_('BAD_REQUEST', 'ไฟล์ภาพว่างเปล่า');
  if (bytes.length > PS_MAX_IMAGE_BYTES) throw psApiErr_('TOO_LARGE', 'ขนาดภาพใหญ่เกิน 8 MB');
  if (!psIsValidJpeg_(bytes)) throw psApiErr_('BAD_REQUEST', 'ไฟล์ที่ส่งไม่ใช่ภาพ JPEG ที่ถูกต้อง');

  const taskId = psLimit_(body.taskId, 64);
  let mainTaskId = psLimit_(body.mainTaskId, 64);
  const newMainTaskTitle = psLimit_(body.newMainTaskTitle, 140);
  const captureTimeClient = psLimit_(body.captureTimeClient, 40);
  const deviceTimeAtSend = psLimit_(body.deviceTimeAtSend, 40);
  const exifFound = Boolean(body.exifFound);
  const address = psLimit_(body.address, 240);
  const deviceInfo = psLimit_(body.deviceInfo, 120);

  const hasLat = body.lat !== null && body.lat !== undefined && body.lat !== '' && isFinite(Number(body.lat));
  const hasLng = body.lng !== null && body.lng !== undefined && body.lng !== '' && isFinite(Number(body.lng));
  const latVal = hasLat ? Number(body.lat) : '';
  const lngVal = hasLng ? Number(body.lng) : '';
  const hasAcc = body.accuracy !== null && body.accuracy !== undefined && body.accuracy !== '' && isFinite(Number(body.accuracy));
  const accVal = hasAcc ? Math.round(Number(body.accuracy) * 10) / 10 : '';
  const widthVal = isFinite(Number(body.width)) && Number(body.width) > 0 ? Math.round(Number(body.width)) : '';
  const heightVal = isFinite(Number(body.height)) && Number(body.height) > 0 ? Math.round(Number(body.height)) : '';

  const serverNow = new Date();
  const serverIso = psFormatIso_(serverNow);
  const sha256Hex = psSha256Hex_(bytes);
  const timeGapMin = psTimeGapMin_(deviceTimeAtSend, serverNow);
  const timeGapLimit = Number(settings['TIME_GAP_MINUTES']) || PS_TIME_GAP_DEFAULT;

  const flags = [];
  if (timeGapMin !== '' && timeGapMin > timeGapLimit) flags.push('TIME_GAP');
  if (!hasLat || !hasLng) flags.push('NO_GPS');
  if (hasAcc && accVal > 100) flags.push('LOW_GPS_ACCURACY');
  if (source === 'gallery' && !exifFound) flags.push('NO_EXIF_TIME');

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  let uploadRes = null;
  try {
    const logSheet = psEnsureLogSheet_();

    // Fast Idempotency: เช็กจาก CacheService (< 5ms) ก่อนเสมอ และสแกนชีตเฉพาะตอน Retry ที่แคชหลุดเท่านั้น
    const subCache = psGetSubmissionCache_(submissionId);
    const cachedHit = subCache[String(photoIndex)] || null;
    const existing = cachedHit || (body.isRetry ? psFindExistingPhoto_(logSheet, submissionId, photoIndex) : null);
    if (existing) {
      uploadRes = {
        ok: true,
        submissionId: submissionId,
        photoIndex: photoIndex,
        fileId: existing.fileId || '',
        fileUrl: existing.fileUrl,
        mainTaskId: existing.mainTaskId,
        serverTime: existing.serverTime || serverIso,
        flags: flags,
        duplicate: true
      };
    } else {
      // หาโฟลเดอร์ปลายทางใน Google Drive (ดึงจาก CacheService ~5ms ไม่ต้องสแกนชีต/Drive ซ้ำ!)
      let targetFolder = null;
      if (mode === 'ATTENDANCE') {
        targetFolder = createDriveFolderForMainTask_(0, 'ClockIn_ClockOut');
      } else if (mode === 'ROUTINE') {
        targetFolder = getRoutineMonthlyDriveFolder_(serverNow);
      } else if (mode === 'FINANCE' && !taskId) {
        targetFolder = createDriveFolderForMainTask_(0, 'การเบิกเงินและจัดซื้อ');
      } else if (mode === 'NEW_JOB') {
        if (!mainTaskId && newMainTaskTitle) {
          // สร้างงานหลักใหม่ครั้งเดียวต่อ submissionId
          const cache = CacheService.getScriptCache();
          const mtCacheKey = 'PS_NEWMT_' + submissionId;
          const cachedMtId = cache.get(mtCacheKey);
          if (cachedMtId) {
            mainTaskId = cachedMtId;
          } else {
            const allMain = getSheetObjects_(SHEETS.MAIN_TASKS);
            const maxSeq = allMain.reduce((m, x) => Math.max(m, Number(x.seq_no) || 0), 0);
            const seqNo = maxSeq + 1;
            mainTaskId = 'MT-' + padZero_(allMain.length + 1, 3);
            const createdFolder = createDriveFolderForMainTask_(seqNo, newMainTaskTitle);
            SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.MAIN_TASKS).appendRow([
              mainTaskId, seqNo, newMainTaskTitle, 'งานอาคารสถานที่',
              createdFolder.id, createdFolder.url, true, formatDateTime_(serverNow)
            ]);
            cache.put(mtCacheKey, mainTaskId, 1800);
          }
        }
        if (!mainTaskId) throw psApiErr_('BAD_REQUEST', 'กรุณาเลือกงานหลักหรือพิมพ์ชื่องานหลักใหม่');
        targetFolder = ensureMainTaskFolder_(mainTaskId);
      } else {
        // PROGRESS หรือ FINANCE ที่ผูกกับงานย่อย
        if (!mainTaskId && taskId) {
          const tObj = getSheetObjects_(SHEETS.SUB_TASKS).find(t => String(t.task_id) === taskId);
          if (tObj) mainTaskId = tObj.main_task_id;
        }
        if (!mainTaskId) throw psApiErr_('BAD_REQUEST', 'ไม่พบรหัสงานหลักของรายการงานนี้');
        targetFolder = ensureMainTaskFolder_(mainTaskId);
      }

      const tsFile = Utilities.formatDate(serverNow, PS_TIMEZONE, 'yyyyMMdd-HHmmss');
      const safeCode = psSanitizeFile_(photoCode, 32);
      const safeStaff = psSanitizeFile_(actor.staffName, 32);
      const fileName = tsFile + '_' + safeCode + '_' + safeStaff + '.jpg';

      const folder = DriveApp.getFolderById(targetFolder.id);
      const file = folder.createFile(Utilities.newBlob(bytes, 'image/jpeg', fileName));
      // หากโฟลเดอร์แม่เปิดสิทธิ์ ANYONE_WITH_LINK ไว้แล้ว ไฟล์ข้างในรับสิทธิ์อัตโนมัติ (ข้าม setSharing ลดเวลา ~1.2 วิ/รูป!)
      if (!targetFolder.shared) {
        try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
      }

      const fileId = file.getId();
      const fileUrl = file.getUrl();

      logSheet.appendRow([
        psSafeCell_(submissionId),
        psSafeCell_(verificationCode),
        photoIndex,
        psSafeCell_(photoCode),
        mode,
        psSafeCell_(statusTag),
        psSafeCell_(taskId),
        psSafeCell_(mainTaskId),
        fileId,
        fileUrl,
        psSafeCell_(fileName),
        sha256Hex,
        source,
        psSafeCell_(captureTimeClient),
        exifFound ? 'true' : 'false',
        psSafeCell_(deviceTimeAtSend),
        psSafeCell_(serverIso),
        timeGapMin,
        latVal,
        lngVal,
        accVal,
        psSafeCell_(address),
        widthVal,
        heightVal,
        bytes.length,
        psSafeCell_(flags.join(', ')),
        psSafeCell_(actor.staffName),
        psSafeCell_(actor.lineUserId),
        psSafeCell_(deviceInfo)
      ]);

      // เก็บรายการรูปไว้ใน CacheService เพื่อให้ complete อ่านได้ทันทีใน < 5ms ไม่ต้องสแกน PhotoStampLog!
      psPutSubmissionPhotoCache_(submissionId, {
        photoIndex: photoIndex,
        verificationCode: verificationCode,
        mainTaskId: mainTaskId,
        fileId: fileId,
        fileUrl: fileUrl,
        source: source,
        flags: flags.join(', '),
        serverTime: serverIso
      });

      uploadRes = {
        ok: true,
        submissionId: submissionId,
        photoIndex: photoIndex,
        fileId: fileId,
        fileUrl: fileUrl,
        mainTaskId: mainTaskId,
        serverTime: serverIso,
        flags: flags
      };
    }
  } finally {
    lock.releaseLock();
  }

  // Single-Shot Fast Path: หากเป็นการส่งรูปสุดท้าย (หรือส่ง 1 รูป) ให้รัน complete ต่อทันทีใน HTTP Request เดียวกัน!
  if (body.completeInline === true && body.completePayload) {
    try {
      const compRes = psHandleComplete_(body.completePayload, settings, actor);
      uploadRes.completed = true;
      uploadRes.completeResult = compRes;
    } catch (compErr) {
      // รูปอัปโหลดสำเร็จแล้ว แต่ complete ขัดข้อง -> ให้ Client รู้ว่าเฉพาะรูปผ่านและเรียก complete ซ้ำได้
      uploadRes.completed = false;
      uploadRes.completeError = compErr && compErr.userMessage ? compErr.userMessage : (compErr && compErr.message ? compErr.message : 'บันทึกจบงานไม่สำเร็จ');
    }
  }
  return uploadRes;
}

// ============================================================================
// 5. COMPLETE SUBMISSION — บันทึกตรงเข้า SubTasks / TaskLogs / Attendance + ส่ง LINE Flex!
// ============================================================================
function psHandleComplete_(body, settings, actor) {
  const submissionId = psLimit_(body.submissionId, 64);
  const photoTotal = parseInt(body.photoTotal, 10) || 0;
  const mode = String(body.mode || 'PROGRESS').trim().toUpperCase();
  const statusTag = psLimit_(body.statusTag, 80);
  const note = psLimit_(body.note, 500);
  if (!submissionId) throw psApiErr_('BAD_REQUEST', 'ไม่พบรหัส submissionId');

  const isSup = (actor.role === 'ADMIN' || actor.role === 'SUPERVISOR');
  const supOnly = ['ปิดงาน', 'ยกเลิกงาน', 'อนุมัติให้ซื้อของ/เติมน้ำมัน', 'โอนเงินเรียบร้อย'];
  if (supOnly.indexOf(statusTag) > -1 && !isSup) {
    throw psApiErr_('NOT_ALLOWED', 'ปุ่ม "' + statusTag + '" สงวนสิทธิ์เฉพาะหัวหน้างาน / Admin เท่านั้น');
  }

  const cache = CacheService.getScriptCache();
  const doneKey = 'PS_DONE_' + submissionId;
  const alreadyDone = cache.get(doneKey);
  if (alreadyDone) {
    try { return JSON.parse(alreadyDone); } catch (e) {}
  }

  const serverNow = new Date();
  const serverIso = psFormatIso_(serverNow);
  const nowStr = formatDateTime_(serverNow);
  const tsCode = Utilities.formatDate(serverNow, PS_TIMEZONE, 'yyyyMMdd_HHmmss');
  const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);

  let resultObj = null;
  let notifyJob = null;
  let partsApprovalJob = null;
  let otApprovalJob = null;
  let attPushText = '';

  try {
    const logSheet = psEnsureLogSheet_();
    const matched = psReadPhotosForSubmission_(logSheet, submissionId, photoTotal);
    const received = matched.length;
    const verificationCode = matched.length ? matched[0].verificationCode : psLimit_(body.verificationCode, 24);
    const fileIds = matched.map(m => m.fileId).filter(Boolean);
    const fileUrls = matched.map(m => m.fileUrl).filter(Boolean);

    const flagSet = {};
    let liveCount = 0, galleryCount = 0;
    matched.forEach(m => {
      if (m.source === 'live') liveCount++;
      else if (m.source === 'gallery') galleryCount++;
      if (m.flags) {
        m.flags.split(',').map(s => s.trim()).filter(Boolean).forEach(f => { flagSet[f] = true; });
      }
    });
    if (photoTotal > 0 && received < photoTotal) flagSet['INCOMPLETE'] = true;
    const flags = Object.keys(flagSet);
    const stampMetaNote = '[PhotoStamp ' + verificationCode + (flags.length ? ' | ⚠️ ' + flags.join(',') : '') + ']';
    const finalNote = [note, stampMetaNote].filter(Boolean).join(' ');

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
    const taskLogSheet = ss.getSheetByName(SHEETS.TASK_LOGS);

    // ------------------------------------------------------------------------
    // MODE R: ROUTINE — บันทึกงานประจำวัน (แม่บ้าน/ช่าง) ลง RoutineLogs
    // ------------------------------------------------------------------------
    if (mode === 'ROUTINE') {
      ensureRoutineSheets_();
      const routineId = psLimit_(body.routineId, 64);
      if (!routineId) throw psApiErr_('BAD_REQUEST', 'กรุณาเลือกรายการงานประจำที่ต้องการส่ง');

      const tplList = getSheetObjects_(SHEETS.ROUTINE_TEMPLATES);
      const tpl = tplList.find(t => String(t.routine_id) === routineId);
      if (!tpl) throw psApiErr_('BAD_REQUEST', 'ไม่พบรายการงานประจำที่เลือกในระบบ');

      const workDateIso = Utilities.formatDate(serverNow, PS_TIMEZONE, 'yyyy-MM-dd');
      const rStatus = (statusTag === 'แจ้งผิดปกติ') ? 'แจ้งผิดปกติ' : 'เสร็จแล้ว';
      const rFolder = getRoutineMonthlyDriveFolder_(serverNow);
      const rLogSheet = ss.getSheetByName(SHEETS.ROUTINE_LOGS);
      const rLogId = 'RTL-' + tsCode + '-' + String(Date.now()).slice(-3);
      rLogSheet.appendRow([
        rLogId, routineId, workDateIso, String(tpl.title || ''), String(tpl.location || ''),
        actor.staffName, actor.lineUserId, rStatus, JSON.stringify(fileUrls),
        verificationCode, finalNote, nowStr
      ]);

      // ส่ง LINE ทันทีเฉพาะกรณี "แจ้งผิดปกติ" เท่านั้น (ส่งปกติบันทึกเงียบเพื่อประหยัดโควตา LINE!)
      if (rStatus === 'แจ้งผิดปกติ') {
        notifyJob = {
          event: '🚨 แจ้งผิดปกติจากงานประจำ (' + received + ' รูป)',
          mainTaskTitle: '🔁 งานประจำ: ' + (tpl.title || '-'),
          taskDesc: (tpl.title || '') + (tpl.location ? ' — ' + tpl.location : ''),
          location: String(tpl.location || ''),
          assignee: actor.staffName,
          status: 'ติดปัญหา',
          statusTag: 'ติดปัญหา',
          note: finalNote,
          photoCount: received,
          updatedBy: actor.staffName,
          notifyCategory: 'PROGRESS',
          includeAdmins: true,
          folderUrl: rFolder.url,
          photoFileIds: fileIds,
          actorLineUserId: actor.lineUserId,
          forceLine: true
        };
      }

      resultObj = {
        ok: true,
        submissionId: submissionId,
        verificationCode: verificationCode,
        received: received,
        photoTotal: photoTotal || received,
        serverTime: serverIso,
        flags: flags,
        routineId: routineId,
        silentSaved: (rStatus !== 'แจ้งผิดปกติ'),
        folderUrl: rFolder.url,
        summaryText: rStatus === 'แจ้งผิดปกติ'
          ? ('แจ้งผิดปกติ "' + tpl.title + (tpl.location ? ' (' + tpl.location + ')' : '') + '" พร้อมภาพ ' + received + ' รูป และส่งแจ้งหัวหน้างานแล้ว')
          : ('บันทึกงานประจำ "' + tpl.title + (tpl.location ? ' (' + tpl.location + ')' : '') + '" พร้อมภาพ ' + received + ' รูป เรียบร้อยแล้ว')
      };
    }

    // ------------------------------------------------------------------------
    // MODE A: NEW_JOB — สร้างงานย่อยใหม่ (รองรับงานนัดหมายล่วงหน้า + ไม่บังคับรูปเมื่อนัดล่วงหน้า!)
    // ------------------------------------------------------------------------
    else if (mode === 'NEW_JOB') {
      ensureSubTasksExtraColumns_();
      let mainTaskId = (matched[0] && matched[0].mainTaskId) || psLimit_(body.mainTaskId, 64);
      const newMainTitle = psLimit_(body.newMainTaskTitle, 140);
      if (!mainTaskId && newMainTitle) {
        const allMain = getSheetObjects_(SHEETS.MAIN_TASKS);
        const seqNo = allMain.reduce((m, x) => Math.max(m, Number(x.seq_no) || 0), 0) + 1;
        mainTaskId = 'MT-' + padZero_(allMain.length + 1, 3);
        const cf = createDriveFolderForMainTask_(seqNo, newMainTitle);
        ss.getSheetByName(SHEETS.MAIN_TASKS).appendRow([
          mainTaskId, seqNo, newMainTitle, 'งานอาคารสถานที่', cf.id, cf.url, true, nowStr
        ]);
      }
      if (!mainTaskId) throw psApiErr_('BAD_REQUEST', 'ไม่พบรหัสงานหลัก');

      const desc = psLimit_(body.description, 300);
      if (!desc) throw psApiErr_('BAD_REQUEST', 'กรุณากรอกรายละเอียดงานย่อย');

      const folderInfo = ensureMainTaskFolder_(mainTaskId);
      const siblings = getSheetObjects_(SHEETS.SUB_TASKS).filter(t => t.main_task_id === mainTaskId);
      const subNo = siblings.reduce((m, x) => Math.max(m, Number(x.sub_no) || 0), 0) + 1;
      const taskId = 'T-' + mainTaskId.replace('MT-', '') + '-' + padZero_(subNo, 2) + '-' + String(Date.now()).slice(-3);
      const jobCode = normalizeJobCode_(body.jobCode) || generateNextJobCode_();
      const assignees = parseAssignees_(body.assignees || []);
      const assigneeStr = formatAssignees_(assignees);
      const location = formatLocations_(psLimit_(body.location, 240));
      const dueDate = normalizeDateInput_(body.dueDate || '');
      const rawScheduled = psLimit_(body.scheduledAt, 32).replace('T', ' ').trim();
      const todayIso = Utilities.formatDate(serverNow, PS_TIMEZONE, 'yyyy-MM-dd');
      const isFutureAppt = Boolean(rawScheduled && rawScheduled.slice(0, 10) > todayIso);
      const initialStatus = isFutureAppt ? 'นัดหมายล่วงหน้า' : 'รอดำเนินการ';
      const leadType = psLimit_(body.notifyLeadType, 24) || (isFutureAppt ? '1D_AND_1H' : 'NONE');
      const vPlateTag = psLimit_(body.vehiclePlate, 40);
      const tModeRaw = psLimit_(body.tripMode, 16).toUpperCase();
      const tModeTag = tModeRaw === 'SINGLE' ? '[🚗 งานวิ่งทั่วไป]' : (tModeRaw === 'LOOP' ? '[🔁 งานวิ่งรอบ]' : '');
      const njPrefixTags = [
        vPlateTag ? ('[🚚 ' + vPlateTag + ']') : '',
        tModeTag
      ].filter(Boolean).join(' ');
      const njRemarksFinal = njPrefixTags ? (njPrefixTags + (finalNote ? ' ' + finalNote : '')).trim() : finalNote;

      subSheet.appendRow([
        taskId, mainTaskId, subNo, desc, assigneeStr,
        psLimit_(body.priority, 20) || 'ปกติ', initialStatus, 0, dueDate,
        njRemarksFinal, nowStr, nowStr, rawScheduled, leadType, false, false, false, 0,
        fileUrls[0] || '', location, false, jobCode, '', '', actor.staffName || ''
      ]);
      invalidateStaffWorkloadCache_();

      taskLogSheet.appendRow([
        'LOG-PS-' + tsCode, taskId, mainTaskId, isFutureAppt ? 'นัดหมายล่วงหน้า' : 'ก่อนดำเนินการ', initialStatus,
        (isFutureAppt ? 'สร้างงานนัดหมายล่วงหน้า (' + rawScheduled + ') ' : 'เปิดงานใหม่พร้อมภาพประทับตรา (' + received + ' รูป) ') + finalNote,
        actor.staffName, JSON.stringify(fileIds), JSON.stringify(fileUrls), nowStr
      ]);

      notifyJob = {
        taskId: taskId,
        event: isFutureAppt
          ? ('🗓️ นัดหมายงานล่วงหน้า (' + rawScheduled + ')')
          : ('🆕 เปิดงานใหม่ (Photo Stamp ' + received + ' รูป)'),
        mainTaskTitle: folderInfo.seqNo + '. ' + folderInfo.title,
        taskDesc: desc,
        jobCode: jobCode,
        location: location,
        dueDate: dueDate,
        scheduledAt: rawScheduled,
        assignee: assigneeStr || 'ยังไม่ระบุ',
        status: isFutureAppt ? 'นัดหมายล่วงหน้า' : 'รอเริ่มงาน',
        statusTag: isFutureAppt ? 'นัดหมายล่วงหน้า' : 'เปิดงานใหม่',
        note: finalNote,
        photoCount: received,
        updatedBy: actor.staffName,
        assignedBy: actor.staffName || '',
        notifyCategory: 'NEW_JOB',
        includeAdmins: true,
        folderUrl: folderInfo.url,
        photoFileIds: fileIds,
        notifyAssigneeDirect: true,
        actorLineUserId: actor.lineUserId,
        forceLine: true
      };

      resultObj = {
        ok: true,
        submissionId: submissionId,
        verificationCode: verificationCode,
        received: received,
        photoTotal: photoTotal || received,
        serverTime: serverIso,
        flags: flags,
        taskId: taskId,
        jobCode: jobCode,
        folderUrl: folderInfo.url,
        summaryText: isFutureAppt
          ? ('บันทึกงานนัดหมายล่วงหน้า [' + jobCode + '] "' + desc + '" วันนัด ' + rawScheduled + (received > 0 ? ' (แนบภาพ ' + received + ' รูป)' : '') + ' เรียบร้อยแล้ว')
          : ('เปิดงานใหม่ [' + jobCode + '] "' + desc + '" และเก็บภาพ ' + received + ' รูปเข้าโฟลเดอร์งานหลักแล้ว')
      };
    }

    // ------------------------------------------------------------------------
    // MODE B: ATTENDANCE — บันทึกลงชีต Attendance (รองรับแนวทาง 1+2+3: เลือกเลิกปกติ/OT + GPS Red-Flag + อนุมัติ OT บน LINE)
    // ------------------------------------------------------------------------
    else if (mode === 'ATTENDANCE') {
      const actionType = statusTag || 'มา';
      const attSheet = ensureAttendanceExtraColumns_();
      const attId = 'ATT-PS-' + tsCode;
      const todayIso = Utilities.formatDate(serverNow, PS_TIMEZONE, 'yyyy-MM-dd');
      const nowHm = Utilities.formatDate(serverNow, PS_TIMEZONE, 'HH:mm');
      const nowMins = Number(Utilities.formatDate(serverNow, PS_TIMEZONE, 'HH')) * 60 + Number(Utilities.formatDate(serverNow, PS_TIMEZONE, 'mm'));
      const todayObj = wrIsoToDate_(todayIso);
      const isSunday = Boolean(todayObj && todayObj.getDay() === 0);

      const workEnd = normalizeSettingTimeHHmm_(settings['WORK_END_TIME'], '') || '17:00';
      const lunchStart = normalizeSettingTimeHHmm_(settings['LUNCH_START_TIME'], '') || '12:00';
      const lunchEnd = normalizeSettingTimeHHmm_(settings['LUNCH_END_TIME'], '') || '13:00';
      const workEndMin = wrParseHHmmMin_(workEnd, 17 * 60);
      const isAfterWorkEnd = (nowMins > workEndMin);

      const reqOtClaim = String(body.otClaimType || '').trim().toUpperCase();
      const devLat = (body.lat !== null && body.lat !== undefined && body.lat !== '' && isFinite(Number(body.lat))) ? Number(body.lat) : null;
      const devLng = (body.lng !== null && body.lng !== undefined && body.lng !== '' && isFinite(Number(body.lng))) ? Number(body.lng) : null;
      const wpLat = (settings['WORKPLACE_LAT'] !== '' && settings['WORKPLACE_LAT'] !== undefined && isFinite(Number(settings['WORKPLACE_LAT']))) ? Number(settings['WORKPLACE_LAT']) : null;
      const wpLng = (settings['WORKPLACE_LNG'] !== '' && settings['WORKPLACE_LNG'] !== undefined && isFinite(Number(settings['WORKPLACE_LNG']))) ? Number(settings['WORKPLACE_LNG']) : null;
      const wpRadiusM = Math.max(50, Number(settings['WORKPLACE_RADIUS_M']) || 500);
      const gpsDistanceM = (devLat !== null && devLng !== null && wpLat !== null && wpLng !== null)
        ? calcGpsDistanceMeters_(devLat, devLng, wpLat, wpLng)
        : null;

      let otClaimType = 'NORMAL';
      let otStatus = 'NONE';
      let effOutTime = '';
      let savedTimestamp = nowStr;
      let extraNoteTag = '';
      const staffOtEligible = isOtEligiblePayType_(actor.payType);

      if (actionType === 'กลับ' && !staffOtEligible) {
        otClaimType = 'NO_OT_STAFF';
        otStatus = 'NONE';
        effOutTime = nowHm;
        savedTimestamp = nowStr;
      } else if (actionType === 'กลับ' && (isSunday || isAfterWorkEnd)) {
        if (reqOtClaim === 'FORGOT_NORMAL') {
          otClaimType = 'FORGOT_NORMAL';
          otStatus = 'REJECTED';
          effOutTime = workEnd;
          savedTimestamp = isSunday ? nowStr : (todayIso + ' ' + workEnd + ':00');
          extraNoteTag = isSunday
            ? ('(ไม่ขอคิด OT วันอาทิตย์ • กดจริง ' + nowHm + ' น.)')
            : ('(ลืมกดกลับ • เลิกงานปกติ ' + workEnd + ' น. · กดจริง ' + nowHm + ' น.)');
        } else {
          otClaimType = 'OT_CLAIM';
          otStatus = 'PENDING';
          effOutTime = nowHm;
          savedTimestamp = nowStr;

          let clockInHm = '';
          const todayAttRows = getSheetObjects_(SHEETS.ATTENDANCE);
          for (let ai = 0; ai < todayAttRows.length; ai++) {
            const ar = todayAttRows[ai];
            if (String(ar.staff_name || '').trim() !== actor.staffName) continue;
            const aTs = String(ar.timestamp || '').trim();
            if (aTs.slice(0, 10) !== todayIso) continue;
            const aAct = String(ar.action || '').trim().toLowerCase();
            if (aAct === 'มา' || aAct.indexOf('in') > -1) {
              const hm = aTs.slice(11, 16);
              if (hm && (!clockInHm || hm < clockInHm)) clockInHm = hm;
            }
          }

          let estOtMins = 0;
          if (isSunday) {
            const inMin = clockInHm ? wrParseHHmmMin_(clockInHm, nowMins) : nowMins;
            const rawM = Math.max(0, nowMins - inMin);
            const lS = wrParseHHmmMin_(lunchStart, 12 * 60);
            const lE = wrParseHHmmMin_(lunchEnd, 13 * 60);
            const lunchOv = Math.max(0, Math.min(nowMins, lE) - Math.max(inMin, lS));
            estOtMins = Math.max(0, rawM - lunchOv);
          } else {
            estOtMins = Math.max(0, nowMins - workEndMin);
          }

          const redFlags = [];
          if (wpLat !== null && wpLng !== null) {
            if (gpsDistanceM === null) {
              redFlags.push('🚩 ไม่พบพิกัด GPS ตอนกดกลับ');
            } else if (gpsDistanceM > wpRadiusM) {
              redFlags.push('🚩 กดนอกพื้นที่ทำงาน (ห่าง ' + gpsDistanceM.toLocaleString() + ' ม. / เกณฑ์ ' + wpRadiusM + ' ม.)');
            }
          }
          if (!hasStaffTaskActivityInOtWindow_(actor.staffName, todayIso, workEnd, isSunday)) {
            redFlags.push(isSunday ? '🚩 ไม่พบบันทึกอัปเดตใบงานในวันอาทิตย์นี้' : ('🚩 ไม่พบบันทึกอัปเดตใบงานหลัง ' + workEnd + ' น.'));
          }

          otApprovalJob = {
            attId: attId,
            staffName: actor.staffName,
            dateIso: todayIso,
            isSunday: isSunday,
            clockInHm: clockInHm || '-',
            clockOutHm: nowHm,
            workEnd: workEnd,
            estOtMins: estOtMins,
            note: note || '',
            address: address || '',
            gpsDistanceM: gpsDistanceM,
            radiusM: wpRadiusM,
            redFlags: redFlags,
            photoFileId: fileIds[0] || '',
            photoUrl: fileUrls[0] || '',
            verificationCode: verificationCode,
            actorLineUserId: actor.lineUserId
          };
        }
      }

      const attNote = [note, extraNoteTag, (received > 1 ? '(' + received + ' รูป) ' : '') + stampMetaNote].filter(Boolean).join(' ');
      const newAttRow = attSheet.getLastRow() + 1;
      if (typeof attSheet.getMaxRows === 'function' && newAttRow > attSheet.getMaxRows()) {
        attSheet.insertRowsAfter(attSheet.getMaxRows(), 20);
      }
      if (typeof attSheet.getMaxColumns === 'function' && attSheet.getMaxColumns() < 17) {
        attSheet.insertColumnsAfter(attSheet.getMaxColumns(), 17 - attSheet.getMaxColumns());
      }
      attSheet.getRange(newAttRow, 8).setNumberFormat('@');
      attSheet.getRange(newAttRow, 13, 1, 2).setNumberFormat('@');
      attSheet.getRange(newAttRow, 1, 1, 17).setValues([[
        attId, actor.staffName, actor.lineUserId, actionType,
        fileIds[0] || '', fileUrls[0] || '', attNote, savedTimestamp,
        otClaimType, otStatus, '', '', effOutTime, nowStr,
        devLat !== null ? devLat : '', devLng !== null ? devLng : '',
        gpsDistanceM !== null ? gpsDistanceM : ''
      ]]);
      if (otStatus === 'PENDING') invalidateStaffWorkloadCache_();

      const iconMap = { 'มา': '🟢', 'กลับ': '🔴', 'ลาป่วย': '🤒', 'ลากิจ': '📝', 'อื่นๆ': '📌' };
      const icon = iconMap[actionType] || '🕒';
      const photoSummary = received > 0 ? ('Photo Stamp ' + received + ' รูป') : 'ไม่แนบภาพ';
      attPushText =
        icon + ' บันทึก "' + actionType + '" (' + photoSummary + ')\n' +
        '👷 ชื่อ: ' + actor.staffName + '\n' +
        '🔖 รหัส: ' + verificationCode + '\n' +
        '🕒 เวลา: ' + savedTimestamp +
        (extraNoteTag ? '\n📌 ' + extraNoteTag : '') +
        (note ? '\n💬 รายละเอียด: ' + note : '') +
        (flags.length ? '\n⚠️ ' + flags.join(', ') : '') +
        (fileUrls[0] ? '\n📷 ภาพ: ' + fileUrls[0] : '');

      resultObj = {
        ok: true,
        submissionId: submissionId,
        verificationCode: verificationCode,
        received: received,
        photoTotal: photoTotal || received,
        serverTime: serverIso,
        flags: flags,
        otClaimType: otClaimType,
        otStatus: otStatus,
        summaryText: otClaimType === 'FORGOT_NORMAL'
          ? ('บันทึกเลิกงานปกติ (' + workEnd + ' น. • ไม่คิด OT) เรียบร้อยแล้ว')
          : (otClaimType === 'OT_CLAIM'
            ? ('บันทึกเวลากลับ (' + nowHm + ' น.) และส่งคำขออนุมัติ OT ให้หัวหน้างาน/Admin เรียบร้อยแล้ว')
            : (received > 0
              ? ('บันทึก "' + actionType + '" พร้อมภาพ ' + received + ' รูป เรียบร้อยแล้ว')
              : ('บันทึก "' + actionType + '" เรียบร้อยแล้ว')))
      };
    }

    // ------------------------------------------------------------------------
    // MODE C: FINANCE (ทั่วไป/เติมน้ำมัน ไม่ผูกงาน — รองรับระบุคนขับปลายทาง + auto-fallback หาคนขอโอนล่าสุด + ปุ่มลัดครบ!)
    // ------------------------------------------------------------------------
    else if (mode === 'FINANCE' && !psLimit_(body.taskId, 64)) {
      const folderInfo = createDriveFolderForMainTask_(0, 'การเบิกเงินและจัดซื้อ');
      let targetStaffStr = formatAssignees_(body.targetStaff || []);
      // หากหัวหน้างาน/Admin กด "โอนเงินเรียบร้อย" หรือ "อนุมัติ" โดยลืมติ๊กชื่อคนรับ ให้ดึงชื่อผู้ขอโอน/ขอซื้อล่าสุดจาก TaskLogs ให้อัตโนมัติ!
      if (!targetStaffStr && (statusTag === 'โอนเงินเรียบร้อย' || statusTag === 'อนุมัติให้ซื้อของ/เติมน้ำมัน')) {
        const latestReq = psFindLatestFinanceRequester_('FINANCE', actor.staffName);
        if (latestReq) targetStaffStr = latestReq;
      }
      let fleetSummaryLine = '';
      if (typeof FleetService_isEnabled_ === 'function' && FleetService_isEnabled_(settings)) {
        const expType = psLimit_(body.expenseType, 40);
        const plateNo = psLimit_(body.plateNo, 40);
        const vehicleId = psLimit_(body.vehicleId, 32);
        const fuelType = psLimit_(body.fuelType, 40);
        const liters = Number(body.liters) || 0;
        const pricePerLiter = Number(body.pricePerLiter) || 0;
        const totalBaht = Number(body.totalBaht) || 0;
        const odoKm = Number(body.odometerKm) || 0;

        if ((statusTag === 'โอนเงินมาหน่อย' || statusTag === 'ขอซื้ออะไหล่') && (plateNo || vehicleId || expType === 'เติมน้ำมัน' || expType === 'ซ่อมรถ' || totalBaht > 0)) {
          try {
            const fRes = FleetService_recordFuelOrMaintenance_({
              vehicleId: vehicleId,
              plateNo: plateNo,
              driverName: actor.staffName,
              expenseType: expType || 'เติมน้ำมัน',
              fuelType: fuelType,
              liters: liters,
              pricePerLiter: pricePerLiter,
              totalBaht: totalBaht,
              odometerKm: odoKm,
              status: statusTag === 'โอนเงินมาหน่อย' ? 'รอโอนเงิน' : 'รออนุมัติ',
              photoUrl: fileUrls[0] || '',
              note: note
            });
            const bits = [];
            if (fRes.plateNo) bits.push('🚚 ' + fRes.plateNo + (fRes.vehicleType ? ' (' + fRes.vehicleType + ')' : ''));
            if (fRes.fuelType) bits.push('⛽ ' + fRes.fuelType);
            if (fRes.liters > 0 && fRes.pricePerLiter > 0) bits.push(fRes.liters + ' ลิตร × ' + fRes.pricePerLiter + ' บ.');
            if (fRes.totalBaht > 0) bits.push('รวม ' + fRes.totalBaht.toLocaleString() + ' บาท' + (fRes.ocrVerified === 'CHECK' ? ' ⚠️ตรวจยอด' : ''));
            if (fRes.odometerKm > 0) bits.push('🔢 ไมล์ ' + fRes.odometerKm.toLocaleString() + ' กม.' + (fRes.kmPerLiter ? ' (' + fRes.kmPerLiter + ' กม./ลิตร)' : ''));
            fleetSummaryLine = bits.join(' | ');
          } catch (fe) { Logger.log('Fleet record warn: ' + fe.message); }
        } else if (statusTag === 'โอนเงินเรียบร้อย' && targetStaffStr) {
          try { FleetService_markLatestFuelTransferred_(targetStaffStr, fileUrls[0] || '', actor.staffName); } catch (fe) {}
        } else if (statusTag === 'รับของเรียบร้อย') {
          try {
            const attRes = FleetService_attachOdometerAndReceipt_({
              driverName: actor.staffName,
              plateNo: plateNo,
              odometerKm: odoKm,
              receiptUrl: fileUrls[0] || ''
            });
            if (attRes && attRes.ok && attRes.odometerKm > 0) {
              fleetSummaryLine = '🚚 ' + (attRes.plateNo || plateNo || '-') + ' | 🔢 เลขไมล์ ' + attRes.odometerKm.toLocaleString() + ' กม.' + (attRes.kmPerLiter ? ' (เฉลี่ย ' + attRes.kmPerLiter + ' กม./ลิตร)' : '');
            }
          } catch (fe) {}
        }
      }

      const finNoteWithFleet = fleetSummaryLine ? (fleetSummaryLine + (finalNote ? ' — ' + finalNote : '')) : finalNote;
      const logTargetSuffix = targetStaffStr ? (' [แจ้งถึง: ' + targetStaffStr + ']') : '';
      taskLogSheet.appendRow([
        'LOG-PSF-' + tsCode, 'FINANCE', 'FINANCE', statusTag || 'การเบิกเงิน', statusTag || 'การเบิกเงิน',
        finNoteWithFleet + logTargetSuffix, actor.staffName, JSON.stringify(fileIds), JSON.stringify(fileUrls), nowStr
      ]);
      invalidateStaffWorkloadCache_();

      const psLiffId = String(settings['PHOTO_STAMP_LIFF_ID'] || '').trim();
      let adminQuickAction = null;
      if (psLiffId) {
        const liffBase = 'https://liff.line.me/' + encodeURIComponent(psLiffId);
        if (statusTag === 'ขอซื้ออะไหล่') {
          adminQuickAction = {
            label: '✅ อนุมัติให้ ' + truncateStr_(actor.staffName, 16),
            uri: liffBase + '?tab=FINANCE&finTag=' + encodeURIComponent('อนุมัติให้ซื้อของ/เติมน้ำมัน') + '&target=' + encodeURIComponent(actor.staffName),
            color: '#5b21b6'
          };
        } else if (statusTag === 'โอนเงินมาหน่อย') {
          adminQuickAction = {
            label: '🏦 แนบสลิปโอนให้ ' + truncateStr_(actor.staffName, 14),
            uri: liffBase + '?tab=FINANCE&finTag=' + encodeURIComponent('โอนเงินเรียบร้อย') + '&target=' + encodeURIComponent(actor.staffName),
            color: '#10b981'
          };
        }
      }

      const displayStatusTag = (statusTag === 'ขอซื้ออะไหล่') ? 'ขอซื้ออะไหล่/เติมน้ำมัน' : (statusTag || 'การเบิกเงิน');
      notifyJob = {
        event: '💰 ' + displayStatusTag + ' (ทั่วไป/เติมน้ำมัน • ' + received + ' รูป)',
        mainTaskTitle: 'การเบิกเงินและจัดซื้อทั่วไป / เติมน้ำมัน',
        taskDesc: fleetSummaryLine || note || displayStatusTag,
        assignee: targetStaffStr || actor.staffName,
        status: displayStatusTag,
        statusTag: statusTag || 'การเบิกเงิน',
        note: finNoteWithFleet,
        photoCount: received,
        updatedBy: actor.staffName,
        notifyCategory: 'FINANCE',
        isFinance: true,
        isTransferRequest: (statusTag === 'โอนเงินมาหน่อย'),
        isTaskLinked: false,
        folderUrl: folderInfo.url,
        photoFileIds: fileIds,
        notifyAssigneeDirect: Boolean(targetStaffStr),
        adminQuickAction: adminQuickAction,
        actorLineUserId: actor.lineUserId,
        forceLine: true
      };

      resultObj = {
        ok: true,
        submissionId: submissionId,
        verificationCode: verificationCode,
        received: received,
        photoTotal: photoTotal || received,
        serverTime: serverIso,
        flags: flags,
        folderUrl: folderInfo.url,
        summaryText: 'บันทึก "' + displayStatusTag + '"' + (targetStaffStr ? (' แจ้งถึง ' + targetStaffStr) : '') + ' พร้อมหลักฐาน ' + received + ' รูปเรียบร้อยแล้ว'
      };
    }

    // ------------------------------------------------------------------------
    // MODE D: PROGRESS หรือ FINANCE (ผูกกับงานย่อย SubTasks)
    // ------------------------------------------------------------------------
    else {
      const taskId = psLimit_(body.taskId, 64);
      if (!taskId) throw psApiErr_('BAD_REQUEST', 'กรุณาเลือกรายการงานย่อย');

      const data = subSheet.getDataRange().getValues();
      let rowIdx = -1, taskRow = null;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === taskId) { rowIdx = i + 1; taskRow = data[i]; break; }
      }
      if (rowIdx === -1) throw psApiErr_('BAD_REQUEST', 'ไม่พบรายการงานที่เลือกในระบบ');

      const mainTaskId = taskRow[1];
      const folderInfo = ensureMainTaskFolder_(mainTaskId);
      const curStatus = String(taskRow[6] || 'รอดำเนินการ');
      let newStatus = curStatus;
      let newProgress = Number(taskRow[7]) || 0;
      let stepType = statusTag || 'ระหว่างดำเนินการ';
      let notifyAssigneeDirect = true;
      let triggerPartsApproval = false;

      if (statusTag === 'กำลังทำงาน') {
        stepType = 'ระหว่างดำเนินการ'; newStatus = 'กำลังดำเนินการ'; newProgress = Math.max(newProgress, 50);
      } else if (statusTag === 'ออกรถ') {
        const doneTrips = (typeof FleetService_getTripCountsMap_ === 'function')
          ? (FleetService_getTripCountsMap_([taskId])[taskId] || 0)
          : 0;
        const tripNo = doneTrips + 1;
        stepType = 'ออกรถ (เที่ยวที่ ' + tripNo + ')';
        newStatus = 'กำลังดำเนินการ';
        newProgress = Math.max(newProgress, 50);
      } else if (statusTag === 'ส่งถึงปลายทาง') {
        const doneTrips = (typeof FleetService_getTripCountsMap_ === 'function')
          ? (FleetService_getTripCountsMap_([taskId])[taskId] || 0)
          : 0;
        const tripNo = doneTrips + 1;
        stepType = 'ส่งถึงปลายทาง (เที่ยวที่ ' + tripNo + ')';
        newStatus = 'กำลังดำเนินการ';
        newProgress = Math.max(newProgress, 60);
      } else if (statusTag === 'จบงานวันนี้') {
        stepType = 'หลังดำเนินการ (จบงานวันนี้)'; newStatus = 'รอตรวจรับ'; newProgress = 95;
      } else if (statusTag === 'จบงานนี้') {
        stepType = 'ส่งของเสร็จ (งานทั่วไป)'; newStatus = 'รอตรวจรับ'; newProgress = 95;
      } else if (statusTag === 'เสร็จแล้วคับ') {
        stepType = 'หลังดำเนินการ'; newStatus = 'รอตรวจรับ'; newProgress = 95;
      } else if (statusTag === 'รออะไหล่') {
        stepType = 'รออะไหล่'; newStatus = 'รออะไหล่';
      } else if (statusTag === 'ติดปัญหา') {
        stepType = 'ติดปัญหา (รอตัดสินใจ)'; newStatus = 'รอตัดสินใจ';
      } else if (statusTag === 'ปิดงาน') {
        stepType = 'ตรวจรับงาน'; newStatus = 'เสร็จสิ้น'; newProgress = 100; notifyAssigneeDirect = true;
      } else if (statusTag === 'ยกเลิกงาน') {
        stepType = 'ยกเลิกงาน'; newStatus = 'ยกเลิก'; notifyAssigneeDirect = true;
      } else if (statusTag === 'ขอซื้ออะไหล่') {
        stepType = 'ขอซื้ออะไหล่'; newStatus = 'รออะไหล่'; triggerPartsApproval = true;
      } else if (statusTag === 'อนุมัติให้ซื้อของ/เติมน้ำมัน') {
        stepType = 'อนุมัติให้ซื้อของ/เติมน้ำมัน';
        if (curStatus === 'รออะไหล่' || curStatus === 'รอตัดสินใจ') newStatus = 'กำลังดำเนินการ';
        notifyAssigneeDirect = true;
      } else if (statusTag === 'โอนเงินเรียบร้อย') {
        stepType = 'โอนเงินเรียบร้อย'; notifyAssigneeDirect = true;
      } else if (statusTag === 'รับของเรียบร้อย') {
        stepType = 'รับของเรียบร้อย';
        if (curStatus === 'รออะไหล่') newStatus = 'กำลังดำเนินการ';
      }

      taskLogSheet.appendRow([
        'LOG-PS-' + tsCode, taskId, mainTaskId, stepType, newStatus,
        finalNote, actor.staffName, JSON.stringify(fileIds), JSON.stringify(fileUrls), nowStr
      ]);

      subSheet.getRange(rowIdx, 7, 1, 2).setValues([[newStatus, newProgress]]);
      subSheet.getRange(rowIdx, 12).setValue(nowStr);
      invalidateStaffWorkloadCache_();
      notifyProjectSubTaskHook_(taskId, newStatus, actor.staffName);

      const finTags = ['ขอซื้ออะไหล่', 'อนุมัติให้ซื้อของ/เติมน้ำมัน', 'โอนเงินมาหน่อย', 'โอนเงินเรียบร้อย', 'รับของเรียบร้อย'];
      const isFinAction = (mode === 'FINANCE' || finTags.indexOf(statusTag) > -1);
      const isTransferReq = (statusTag === 'โอนเงินมาหน่อย');
      const taskAssigner = resolveTaskAssignerName_(taskRow, taskId);
      const jobCode = String(taskRow[21] || '').trim();
      if (triggerPartsApproval) {
        partsApprovalJob = {
          taskId: taskId,
          jobCode: jobCode,
          requesterLineId: actor.lineUserId,
          folderInfo: folderInfo,
          taskDesc: taskRow[3],
          assignee: taskRow[4] || actor.staffName,
          assignedBy: taskAssigner,
          senderName: actor.staffName,
          note: finalNote,
          photoCount: received,
          driveFileId: fileIds[0] || ''
        };
      } else {
        const shouldPushAssignees = isFinAction
          ? (statusTag === 'อนุมัติให้ซื้อของ/เติมน้ำมัน' || statusTag === 'โอนเงินเรียบร้อย')
          : (statusTag === 'กำลังทำงาน' || statusTag === 'ปิดงาน' || statusTag === 'ยกเลิกงาน');
        // กรณีอนุมัติ/โอนเงินที่ผูกกับใบงาน: รวมทั้งช่างผู้รับผิดชอบ (assignee) + ผู้ขอเบิก/ขอโอนล่าสุดจาก TaskLogs เพื่อไม่ให้ตกหล่น!
        let notifyAssigneeList = parseAssignees_(taskRow[4] || '');
        if (isFinAction && shouldPushAssignees) {
          const latestReq = psFindLatestFinanceRequester_(taskId, actor.staffName);
          if (latestReq && notifyAssigneeList.indexOf(latestReq) === -1) {
            notifyAssigneeList.push(latestReq);
          }
          const extraTargets = Array.isArray(body.targetStaff) ? body.targetStaff : [];
          extraTargets.forEach(tn => {
            const c = String(tn || '').trim();
            if (c && notifyAssigneeList.indexOf(c) === -1) notifyAssigneeList.push(c);
          });
        }
        const effectiveAssigneeStr = notifyAssigneeList.length ? formatAssignees_(notifyAssigneeList) : (taskRow[4] || actor.staffName);
        notifyJob = {
          taskId: taskId,
          event: (isFinAction ? '💰 ' : '📷 ') + (statusTag || 'อัปเดตงาน') + ' (Photo Stamp ' + received + ' รูป)',
          mainTaskTitle: folderInfo.seqNo + '. ' + folderInfo.title,
          taskDesc: taskRow[3],
          jobCode: jobCode,
          location: taskRow[19] || '',
          dueDate: taskRow[8] ? String(taskRow[8]).slice(0, 10) : '',
          assignee: effectiveAssigneeStr,
          status: isFinAction ? statusTag : (newStatus + ' (' + newProgress + '%)'),
          statusTag: statusTag || newStatus,
          note: finalNote,
          photoCount: received,
          updatedBy: actor.staffName,
          assignedBy: taskAssigner,
          notifyCategory: isFinAction ? 'FINANCE' : 'PROGRESS',
          isFinance: isFinAction,
          isTransferRequest: isTransferReq,
          isTaskLinked: true,
          folderUrl: folderInfo.url,
          photoFileIds: isFinAction ? fileIds : (fileIds[0] ? [fileIds[0]] : []),
          notifyAssigneeDirect: shouldPushAssignees,
          actorLineUserId: actor.lineUserId,
          forceLine: true
        };
      }

      resultObj = {
        ok: true,
        submissionId: submissionId,
        verificationCode: verificationCode,
        received: received,
        photoTotal: photoTotal || received,
        serverTime: serverIso,
        flags: flags,
        jobCode: jobCode,
        folderUrl: folderInfo.url,
        summaryText: 'อัปเดต "' + (statusTag || newStatus) + '" และแนบภาพ ' + received + ' รูปเข้างานเรียบร้อยแล้ว'
      };
    }

    invalidateStaffWorkloadCache_();
    try { cache.put(doneKey, JSON.stringify(resultObj), 1800); } catch (e) {}
  } finally {
    lock.releaseLock();
  }

  // ส่งแจ้งเตือน LINE นอก Lock ตามกฎข้อ 1-4 (เจาะจงผู้รับ ไม่หว่าน Admin/หัวหน้าคนอื่น และห้ามส่งปุ่มอนุมัติให้ช่าง!)
  let lineNotifyInfo = { sentCount: 0, targetCount: 0, errors: [], skippedReason: '' };
  try {
    if (resultObj && resultObj.silentSaved) {
      lineNotifyInfo.skippedReason = 'ROUTINE_SILENT';
    } else if (partsApprovalJob && channelToken) {
      lineNotifyInfo = psDispatchPartsApproval_(channelToken, partsApprovalJob, actor.lineUserId);
    } else if (otApprovalJob && channelToken) {
      lineNotifyInfo = psDispatchOtApprovalCard_(channelToken, otApprovalJob);
    } else if (notifyJob) {
      lineNotifyInfo = sendNotification_(notifyJob) || lineNotifyInfo;
    } else if (attPushText && channelToken) {
      // กฎ 4a.ii & 4c: แจ้งการมาทำงาน -> ส่งเฉพาะหัวหน้างานที่มอบหมายงานให้ช่างคนนั้น + ยืนยันให้ช่าง (ห้ามส่ง Admin!)
      lineNotifyInfo = psPushAttendanceToSupervisors_(channelToken, actor.staffName, [{ type: 'text', text: attPushText }], actor.lineUserId);
    }
  } catch (notifyErr) {
    console.error('PhotoStamp LINE notify non-blocking error: ' + notifyErr.message);
    lineNotifyInfo.errors.push(String(notifyErr.message || notifyErr).slice(0, 140));
  }

  resultObj.lineNotify = lineNotifyInfo;
  try { cache.put(doneKey, JSON.stringify(resultObj), 1800); } catch (e) {}
  return resultObj;
}

/**
 * ส่งคำขอซื้ออะไหล่แบบแยกการ์ดตามสิทธิ์:
 * - Admin: ได้การ์ดเหลืองอักษรดำพร้อมปุ่ม ✅ อนุมัติ / ❌ ไม่อนุมัติ
 * - ช่างผู้ขอ & หัวหน้างานที่มอบหมายงานนั้น (ถ้าไม่ใช่ Admin): ได้การ์ดเหลืองอักษรดำแบบอ่านอย่างเดียว (ไม่มีปุ่มอนุมัติ!)
 */
function psDispatchPartsApproval_(channelToken, job, actorLineUserId) {
  const report = { sentCount: 0, targetCount: 0, errors: [], skippedReason: '' };
  if (!channelToken) { report.skippedReason = 'NO_TOKEN'; return report; }

  const approvalCard = buildPartsApprovalFlex_(
    job.taskId, job.requesterLineId, job.folderInfo,
    job.taskDesc, job.senderName, job.note, job.driveFileId
  );
  const infoCard = buildStatusResponseFlex_({
    title: '🛒 ส่งคำขอซื้ออะไหล่เรียบร้อย (รอ Admin อนุมัติ)',
    mainTaskTitle: job.folderInfo.seqNo + '. ' + job.folderInfo.title,
    taskDesc: job.taskDesc,
    jobCode: job.jobCode || '',
    assignee: job.assignee || job.senderName,
    status: 'ขอซื้ออะไหล่ (รออนุมัติ)',
    statusTag: 'ขอซื้ออะไหล่',
    note: job.note || '',
    photoCount: job.photoCount || 0,
    updatedBy: job.senderName,
    folderUrl: job.folderInfo.url || '',
    isFinance: true
  });

  const activeStaff = getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active) && isValidLineTargetId_(s.line_user_id));
  const reqUid = String(job.requesterLineId || actorLineUserId || '').trim();
  const approverIds = new Set();
  activeStaff.forEach(s => {
    if (String(s.role || '').trim().toUpperCase() === 'ADMIN') approverIds.add(String(s.line_user_id).trim());
  });
  const activeSups = activeStaff.filter(s => String(s.role || '').trim().toUpperCase() === 'SUPERVISOR');
  const assigner = String(job.assignedBy || '').trim();
  const supMatch = assigner ? activeSups.find(s => String(s.name || '').trim() === assigner) : null;
  if (supMatch) {
    const sUid = String(supMatch.line_user_id).trim();
    if (sUid !== reqUid) approverIds.add(sUid);
  } else {
    activeSups.forEach(s => {
      const sUid = String(s.line_user_id).trim();
      if (sUid !== reqUid) approverIds.add(sUid);
    });
  }

  const infoIds = new Set();
  if (actorLineUserId && isValidLineTargetId_(actorLineUserId) && !approverIds.has(String(actorLineUserId).trim())) {
    infoIds.add(String(actorLineUserId).trim());
  }

  const pushItems = [];
  approverIds.forEach(aid => {
    pushItems.push({ toId: aid, messages: [approvalCard], fallbackCard: approvalCard });
  });
  infoIds.forEach(uid => {
    pushItems.push({ toId: uid, messages: [infoCard], fallbackCard: infoCard });
  });
  return sendLinePushParallel_(channelToken, pushItems, report);
}

/**
 * สร้างแผนมอบหมายงานล่วงหน้าโดยตรงจากหน้า PhotoStamp LIFF (?tab=PLAN)
 * - ADMIN: สร้างใบงานจริงและยิงการ์ดเข้า LINE ช่างทันที (ไม่ต้องรออนุมัติ!)
 * - SUPERVISOR: บันทึกเป็น "รออนุมัติแผน" และส่งการ์ดขออนุมัติไปที่ Admin
 */
function psHandleSubmitPlan_(body, settings, actor) {
  const role = String(actor.role || '').trim().toUpperCase();
  if (role !== 'ADMIN' && role !== 'SUPERVISOR') {
    throw psApiErr_('NOT_ALLOWED', 'เฉพาะหัวหน้างานหรือ Admin เท่านั้นที่ส่งแผนงานล่วงหน้าได้');
  }
  const submissionId = psLimit_(body.submissionId, 64);
  const cache = CacheService.getScriptCache();
  if (submissionId) {
    const doneKey = 'PS_PLAN_DONE_' + submissionId;
    const hit = cache.get(doneKey);
    if (hit) {
      try { return JSON.parse(hit); } catch (e) {}
    }
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  let res;
  try {
    res = createAdvancePlanCore_({
      mainTaskId: psLimit_(body.mainTaskId, 64),
      newMainTaskTitle: psLimit_(body.newMainTaskTitle, 140),
      description: psLimit_(body.description, 300),
      jobCode: psLimit_(body.jobCode, 24),
      scheduledDate: psLimit_(body.scheduledDate, 20),
      location: formatLocations_(psLimit_(body.location, 240)),
      remarks: psLimit_(body.remarks, 500),
      vehiclePlate: psLimit_(body.vehiclePlate, 40),
      tripMode: psLimit_(body.tripMode, 16),
      priority: psLimit_(body.priority, 20) || 'ปกติ',
      assignees: Array.isArray(body.assignees) ? body.assignees : [],
      actorRole: role,
      actorName: actor.staffName,
      actorLineUserId: actor.lineUserId,
      chatId: actor.lineUserId
    });
  } finally {
    lock.releaseLock();
  }

  const out = Object.assign({
    ok: true,
    serverTime: psFormatIso_(new Date())
  }, res);
  if (submissionId) {
    try { cache.put('PS_PLAN_DONE_' + submissionId, JSON.stringify(out), 1800); } catch (e) {}
  }
  return out;
}

/**
 * ส่งการแจ้งการมาทำงาน (มา/กลับ/ลา) เฉพาะหัวหน้างานที่มอบหมายงานให้ช่างคนนั้น + ยืนยันผู้ส่ง (ห้ามส่ง Admin!)
 */
function psPushAttendanceToSupervisors_(channelToken, staffName, messages, actorLineUserId) {
  const report = { sentCount: 0, targetCount: 0, errors: [], skippedReason: '' };
  if (!channelToken) { report.skippedReason = 'NO_TOKEN'; return report; }
  const targets = new Set();
  if (actorLineUserId && isValidLineTargetId_(actorLineUserId)) targets.add(String(actorLineUserId).trim());
  resolveAttendanceSupervisorIds_(staffName).forEach(uid => targets.add(uid));

  const pushItems = Array.from(targets).map(toId => ({ toId: toId, messages: messages }));
  return sendLinePushParallel_(channelToken, pushItems, report);
}

/**
 * ส่งการ์ดขออนุมัติ OT แยกตามสิทธิ์:
 * - Admin + หัวหน้างาน: ได้การ์ด Flex พร้อมข้อมูล GPS/Red-Flag และปุ่ม ✅ อนุมัติ OT / 🏠 ไม่คิด OT
 * - ช่างผู้ขอ: ได้การ์ดยืนยันแบบอ่านอย่างเดียว (ไม่มีปุ่มอนุมัติ!)
 */
function psDispatchOtApprovalCard_(channelToken, job) {
  const report = { sentCount: 0, targetCount: 0, errors: [], skippedReason: '' };
  if (!channelToken || !job) { report.skippedReason = 'NO_TOKEN'; return report; }

  const approverIds = new Set();
  getCachedStaffList_().forEach(s => {
    const r = String(s.role || '').trim().toUpperCase();
    if (isTrue_(s.is_active) && isValidLineTargetId_(s.line_user_id) && (r === 'ADMIN' || r === 'SUPERVISOR')) {
      approverIds.add(String(s.line_user_id).trim());
    }
  });

  const actorUid = job.actorLineUserId && isValidLineTargetId_(job.actorLineUserId)
    ? String(job.actorLineUserId).trim() : '';

  const approverCard = buildOtApprovalFlexCard_(job, true);
  const viewerCard = buildOtApprovalFlexCard_(job, false);

  const pushItems = [];
  approverIds.forEach(uid => {
    pushItems.push({ toId: uid, messages: [approverCard], fallbackCard: approverCard });
  });
  if (actorUid && !approverIds.has(actorUid)) {
    pushItems.push({ toId: actorUid, messages: [viewerCard], fallbackCard: viewerCard });
  }
  return sendLinePushParallel_(channelToken, pushItems, report);
}

// ============================================================================
// 6. SECURITY & UTILITY HELPERS
// ============================================================================
function psVerifyLineIdToken_(idToken, loginChannelId) {
  if (!idToken || idToken.length < 20) return { ok: false };
  const cache = CacheService.getScriptCache();
  const hash = psSha256Hex_(Utilities.newBlob(idToken).getBytes()).slice(0, 40);
  const cacheKey = 'PS_IDTOK_' + hash;
  const nowSec = Math.floor(Date.now() / 1000);

  try {
    const cachedRaw = cache.get(cacheKey);
    if (cachedRaw) {
      const c = JSON.parse(cachedRaw);
      if (c && Number(c.exp) > nowSec && c.lineUserId) {
        return { ok: true, lineUserId: c.lineUserId, displayName: c.displayName || '' };
      }
    }
  } catch (e) {}

  try {
    const res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
      method: 'post',
      payload: { id_token: idToken, client_id: loginChannelId },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) {
      console.error('psVerifyLineIdToken_ HTTP ' + res.getResponseCode());
      return { ok: false };
    }
    const data = JSON.parse(res.getContentText());
    const audOk = String(data.aud || '') === String(loginChannelId);
    const issOk = String(data.iss || '') === 'https://access.line.me';
    const expSec = Number(data.exp) || 0;
    const sub = String(data.sub || '').trim();
    if (!audOk || !issOk || expSec <= nowSec || !sub) return { ok: false };

    const displayName = String(data.name || '').trim();
    const ttl = Math.min(300, Math.max(1, expSec - nowSec - 5));
    try { cache.put(cacheKey, JSON.stringify({ lineUserId: sub, displayName: displayName, exp: expSec }), ttl); } catch (e) {}
    return { ok: true, lineUserId: sub, displayName: displayName };
  } catch (err) {
    console.error('psVerifyLineIdToken_ err: ' + err.message);
    return { ok: false };
  }
}

function psEnsureLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const existing = ss.getSheetByName(PS_SHEET_LOG);
  if (existing) return existing;
  return ensureSheet_(ss, PS_SHEET_LOG, PS_LOG_HEADERS, '#1e293b');
}

function psGetSubmissionCache_(submissionId) {
  try {
    const raw = CacheService.getScriptCache().get('PS_SUB_' + submissionId);
    if (raw) return JSON.parse(raw) || {};
  } catch (e) {}
  return {};
}

function psPutSubmissionPhotoCache_(submissionId, entry) {
  try {
    const cache = CacheService.getScriptCache();
    const key = 'PS_SUB_' + submissionId;
    const cur = psGetSubmissionCache_(submissionId);
    cur[String(entry.photoIndex)] = entry;
    cache.put(key, JSON.stringify(cur), 1800);
  } catch (e) {}
}

function psFindExistingPhoto_(logSheet, submissionId, photoIndex) {
  if (logSheet.getLastRow() <= 1) return null;
  const vals = logSheet.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0] || '') === submissionId && Number(vals[i][2]) === photoIndex) {
      return {
        fileId: String(vals[i][8] || ''),
        fileUrl: String(vals[i][9] || ''),
        mainTaskId: String(vals[i][7] || ''),
        serverTime: String(vals[i][16] || '')
      };
    }
  }
  return null;
}

function psReadPhotosForSubmission_(logSheet, submissionId, expectedTotal) {
  // Fast Path: อ่านจาก CacheService (< 5ms) แทนการสแกนชีต PhotoStampLog ทั้งหมด!
  const cachedMap = psGetSubmissionCache_(submissionId);
  const cachedArr = Object.keys(cachedMap)
    .map(k => cachedMap[k])
    .filter(Boolean)
    .sort((a, b) => Number(a.photoIndex) - Number(b.photoIndex));
  if (expectedTotal === 0) return [];
  if (cachedArr.length > 0 && (!expectedTotal || cachedArr.length >= expectedTotal)) {
    return cachedArr;
  }

  if (logSheet.getLastRow() <= 1) return cachedArr;
  const vals = logSheet.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0] || '') === submissionId) {
      out.push({
        verificationCode: String(vals[i][1] || ''),
        photoIndex: Number(vals[i][2]) || 0,
        mainTaskId: String(vals[i][7] || ''),
        fileId: String(vals[i][8] || ''),
        fileUrl: String(vals[i][9] || ''),
        source: String(vals[i][12] || ''),
        flags: String(vals[i][25] || '')
      });
    }
  }
  return out.sort((a, b) => a.photoIndex - b.photoIndex);
}

function psFormatIso_(d) {
  return Utilities.formatDate(d, PS_TIMEZONE, "yyyy-MM-dd'T'HH:mm:ss'+07:00'");
}

function psTimeGapMin_(deviceIsoStr, serverDate) {
  if (!deviceIsoStr) return '';
  const d = new Date(deviceIsoStr);
  if (isNaN(d.getTime())) return '';
  return Math.round((Math.abs(serverDate.getTime() - d.getTime()) / 60000) * 10) / 10;
}

function psSha256Hex_(bytes) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes);
  return digest.map(b => ('0' + ((b < 0 ? b + 256 : b)).toString(16)).slice(-2)).join('');
}

function psIsValidJpeg_(bytes) {
  if (!bytes || bytes.length < 4) return false;
  const b0 = bytes[0] < 0 ? bytes[0] + 256 : bytes[0];
  const b1 = bytes[1] < 0 ? bytes[1] + 256 : bytes[1];
  const b2 = bytes[2] < 0 ? bytes[2] + 256 : bytes[2];
  return b0 === 0xFF && b1 === 0xD8 && b2 === 0xFF;
}

function psSafeCell_(val) {
  if (val === null || val === undefined) return '';
  const s = String(val);
  return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}

function psSanitizeFile_(str, maxLen) {
  const clean = String(str || '').replace(/[^\u0E00-\u0E7Fa-zA-Z0-9_-]+/g, '_').replace(/^_+|_+$/g, '');
  return (clean || 'photo').slice(0, maxLen || 32);
}

function psLimit_(val, maxLen) {
  if (val === null || val === undefined) return '';
  return String(val).trim().slice(0, maxLen);
}

function psApiErr_(code, userMessage) {
  const e = new Error(userMessage);
  e.code = code;
  e.userMessage = userMessage;
  return e;
}

function psJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function psErr_(code, message) {
  return psJson_({ ok: false, error: code, message: message });
}

/**
 * ค้นหาชื่อช่าง/พนักงานคนล่าสุดที่ส่งคำขอซื้ออะไหล่หรือขอโอนเงินสำหรับงาน (หรือ 'FINANCE' ทั่วไป)
 * เพื่อใช้เป็นตัวสำรองอัตโนมัติเวลาหัวหน้างาน/Admin กดอนุมัติหรือโอนเงินเรียบร้อยแล้วส่งกลับเข้า LINE ช่างไม่ตกหล่น
 */
function psFindLatestFinanceRequester_(taskIdOrFinance, excludeActorName) {
  try {
    const targetId = String(taskIdOrFinance || '').trim();
    if (!targetId) return '';
    const excl = String(excludeActorName || '').trim().toLowerCase();
    const logs = getSheetObjects_(SHEETS.TASK_LOGS) || [];
    const reqTypes = {
      'โอนเงินมาหน่อย': true,
      'ขอซื้ออะไหล่': true,
      'ขอซื้ออะไหล่/เติมน้ำมัน': true,
      'ขอเบิกเงิน': true
    };
    const maxAgeMs = (targetId === 'FINANCE') ? (14 * 24 * 60 * 60 * 1000) : 0;
    const nowMs = Date.now();
    for (let i = logs.length - 1; i >= 0; i--) {
      const r = logs[i];
      if (!r || String(r.task_id || '').trim() !== targetId) continue;
      const st = String(r.step_type || r.status_after || '').trim();
      if (!reqTypes[st]) continue;
      const who = String(r.updated_by || '').trim();
      if (!who) continue;
      if (excl && who.toLowerCase() === excl) continue;
      if (maxAgeMs > 0 && typeof parseLogTimeMs_ === 'function') {
        const ts = parseLogTimeMs_(r.timestamp);
        if (ts > 0 && (nowMs - ts) > maxAgeMs) break;
      }
      return who;
    }
  } catch (e) {
    Logger.log('psFindLatestFinanceRequester_ error: ' + e.message);
  }
  return '';
}
