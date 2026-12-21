/**
 * ============================================================================
 * SMART TASK <-> TECH-STOCK BRIDGE PLUGIN (v4.1.0)
 * สะพานเชื่อม 1 เส้นแบบ Loosely-Coupled (ปิดได้ 100% หากไม่ได้เชื่อม TECH-STOCK)
 * 1) Incoming (TECH-STOCK -> Smart Task): ping, list_open_tasks, list_master
 * 2) Outgoing (Smart Task -> TECH-STOCK): testTechStockBridge,
 *    syncStaffAndLocationsToTechStock, getTaskBridgeMaterials,
 *    BridgeService_fetchProjectCostsSafe_ (สรุปต้นทุนวัสดุให้โมดูลโครงการ)
 * ============================================================================
 */

function BridgeService_isInstalled_() {
  return true;
}

function BridgeService_getConfig_(optSettings) {
  const s = optSettings || getSettingsMap_();
  return {
    enabled: String(s['TECHSTOCK_BRIDGE_ENABLED'] || 'FALSE').trim().toUpperCase() === 'TRUE',
    url: String(s['TECHSTOCK_BRIDGE_URL'] || '').trim(),
    secret: String(s['TECHSTOCK_BRIDGE_SECRET'] || '').trim(),
    orgName: String(s['ORG_NAME'] || 'งานอาคารสถานที่').trim()
  };
}

function BridgeService_jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * รับคำขอ HTTP POST จากฝั่ง TECH-STOCK (เรียกผ่าน LineBot.gs -> doPost)
 */
function BridgeService_handleIncomingPost_(body) {
  try {
    const cfg = BridgeService_getConfig_();
    if (!cfg.enabled) {
      return BridgeService_jsonResponse_({ ok: false, error: 'BRIDGE_DISABLED', message: 'ยังไม่ได้เปิดใช้งานสะพานเชื่อม TECH-STOCK ในหน้าตั้งค่า Smart Task' });
    }
    if (!cfg.secret) {
      return BridgeService_jsonResponse_({ ok: false, error: 'BRIDGE_SECRET_MISSING', message: 'ยังไม่ได้ตั้งค่ารหัสลับสะพาน (Shared Secret) ฝั่ง Smart Task' });
    }
    const providedSecret = String((body && body.bridgeSecret) || '').trim();
    if (!safeStringEq_(cfg.secret, providedSecret)) {
      return BridgeService_jsonResponse_({ ok: false, error: 'BRIDGE_UNAUTHORIZED', message: 'รหัสลับสะพาน (Shared Secret) ไม่ตรงกัน' });
    }

    const action = String((body && body.bridgeAction) || '').trim().toLowerCase();

    if (action === 'ping') {
      return BridgeService_jsonResponse_({
        ok: true,
        system: 'smart-task',
        version: APP_VERSION,
        orgName: cfg.orgName,
        projectsEnabled: (typeof ProjectService_isEnabled_ === 'function') && ProjectService_isEnabled_()
      });
    }

    if (action === 'list_master') {
      const staff = getSheetObjects_(SHEETS.STAFF)
        .filter(s => isTrue_(s.is_active))
        .map(s => ({
          staff_id: String(s.staff_id || ''),
          name: String(s.name || ''),
          role: String(s.role || 'STAFF').toUpperCase(),
          department: String(s.department || 'งานอาคารสถานที่')
        }));
      const locations = getPresetLocations_();
      return BridgeService_jsonResponse_({
        ok: true,
        orgName: cfg.orgName,
        staff: staff,
        locations: locations
      });
    }

    if (action === 'list_open_tasks') {
      const openTasks = getSheetObjects_(SHEETS.SUB_TASKS)
        .filter(t => {
          const st = String(t.status || '').trim();
          return st !== 'เสร็จสิ้น' && st !== 'ยกเลิก';
        })
        .map(t => ({
          task_id: String(t.task_id || ''),
          job_code: String(t.job_code || ''),
          description: String(t.description || ''),
          assignee: String(t.assignee || ''),
          location: String(t.location || ''),
          status: String(t.status || ''),
          due_date: String(t.due_date || '').slice(0, 10),
          project_id: String(t.project_id || ''),
          project_step_no: t.project_step_no || '',
          project_label: String(t.project_label || '')
        }));

      let activeProjects = [];
      if (typeof ProjectService_isEnabled_ === 'function' && ProjectService_isEnabled_()) {
        try {
          const ss = SpreadsheetApp.getActiveSpreadsheet();
          if (ss.getSheetByName('Projects')) {
            activeProjects = getSheetObjects_('Projects')
              .filter(p => String(p.status || '') !== 'ยกเลิก')
              .map(p => ({
                project_id: String(p.project_id || ''),
                project_code: String(p.project_code || ''),
                name: String(p.name || ''),
                location: String(p.location || ''),
                status: String(p.status || ''),
                progress_pct: Number(p.progress_pct || 0)
              }));
          }
        } catch (e) {}
      }

      return BridgeService_jsonResponse_({
        ok: true,
        orgName: cfg.orgName,
        tasks: openTasks,
        projects: activeProjects
      });
    }

    return BridgeService_jsonResponse_({ ok: false, error: 'UNKNOWN_BRIDGE_ACTION', action: action });
  } catch (err) {
    return BridgeService_jsonResponse_({ ok: false, error: 'BRIDGE_ERROR', message: err.message });
  }
}

/**
 * เรียก API ฝั่ง TECH-STOCK ผ่าน HTTPS POST
 */
function BridgeService_callTechStock_(bridgeAction, extraPayload, optOverrideCfg) {
  const cfg = optOverrideCfg || BridgeService_getConfig_();
  if (!cfg.enabled) throw new Error('ยังไม่ได้เปิดใช้งานสะพานเชื่อม TECH-STOCK ในหน้าตั้งค่า');
  if (!cfg.url) throw new Error('กรุณากรอก TECH-STOCK Web App URL (/exec) และกดบันทึกก่อนครับ');
  if (!cfg.secret) throw new Error('กรุณากรอกรหัสลับสะพาน (Shared Secret) ให้ตรงกันทั้ง 2 ฝั่งก่อนครับ');

  const payload = Object.assign({}, extraPayload || {}, {
    bridgeAction: bridgeAction,
    bridgeSecret: cfg.secret
  });
  const resp = UrlFetchApp.fetch(cfg.url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    followRedirects: true,
    muteHttpExceptions: true
  });
  const code = resp.getResponseCode();
  const txt = resp.getContentText() || '';
  if (code < 200 || code >= 300) {
    throw new Error('TECH-STOCK ตอบกลับ HTTP ' + code + ': ' + txt.slice(0, 160));
  }
  let parsed;
  try { parsed = JSON.parse(txt); } catch (e) {
    throw new Error('TECH-STOCK ไม่ได้ตอบกลับเป็น JSON (กรุณาตรวจสอบว่า Deploy TECH-STOCK ด้วยสิทธิ์ Anyone และใส่ BridgeApi.gs แล้ว)');
  }
  if (!parsed || parsed.ok === false) {
    throw new Error((parsed && (parsed.message || parsed.error)) || 'TECH-STOCK ปฏิเสธคำขอสะพานเชื่อม');
  }
  return parsed;
}

/** RPC: ทดสอบการเชื่อมต่อสะพานจากหน้าตั้งค่า Smart Task */
function testTechStockBridge(token) {
  requireAuth_(token, 'SUPERVISOR');
  const res = BridgeService_callTechStock_('ping', {});
  return {
    success: true,
    orgName: res.orgName || 'TECH-STOCK',
    itemCount: Number(res.itemCount || 0),
    docCount: Number(res.docCount || 0),
    employeeCount: Number(res.employeeCount || 0),
    message: 'เชื่อมต่อ TECH-STOCK (' + (res.orgName || '-') + ') สำเร็จ! พบรายการสินค้า ' + (res.itemCount || 0) + ' รายการ, พนักงาน ' + (res.employeeCount || 0) + ' คน, เอกสาร ' + (res.docCount || 0) + ' ใบ'
  };
}

/** เตรียมข้อมูลพนักงานพร้อม SHA-256 Hash (ห้ามส่งรหัสจริงข้ามเน็ต) */
function BridgeService_prepareStaffSyncRecord_(s) {
  let rawPin = String(s.pin || '').trim();
  let pinHash = '';
  if (rawPin) {
    if (isHashedCredential_(rawPin)) {
      pinHash = rawPin;
    } else {
      // อัปเกรด PIN เดิมเป็น SHA-256 Hash ก่อนส่ง เพื่อให้ทั้ง 2 ระบบใช้ Hash เดียวกันเป๊ะ
      pinHash = hashCredential_(rawPin);
      try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sh = ss.getSheetByName(SHEETS.STAFF);
        if (sh) {
          const d = sh.getDataRange().getValues();
          for (let i = 1; i < d.length; i++) {
            if (String(d[i][0]) === String(s.staff_id)) {
              sh.getRange(i + 1, 4).setNumberFormat('@').setValue(pinHash);
              break;
            }
          }
        }
      } catch (e) {}
    }
  }
  return {
    staff_id: String(s.staff_id || ''),
    name: String(s.name || ''),
    role: String(s.role || 'STAFF').toUpperCase(),
    department: String(s.department || 'งานอาคารสถานที่'),
    email: String(s.email || ''),
    line_user_id: String(s.line_user_id || '').trim(),
    is_active: isTrue_(s.is_active),
    pin_hash: pinHash
  };
}

/** RPC: ซิงค์รายชื่อช่าง, รหัส PIN (แบบ Hash), LINE ID และสถานที่จาก Smart Task ไปยัง TECH-STOCK */
function syncStaffAndLocationsToTechStock(token) {
  requireAuth_(token, 'SUPERVISOR');
  const staff = getSheetObjects_(SHEETS.STAFF)
    .filter(s => isTrue_(s.is_active))
    .map(BridgeService_prepareStaffSyncRecord_);
  const locations = getPresetLocations_();
  const res = BridgeService_callTechStock_('sync_master', {
    staff: staff,
    locations: locations
  });
  return {
    success: true,
    inserted: Number(res.inserted || 0),
    updated: Number(res.updated || 0),
    usersSynced: Number(res.usersSynced || 0),
    sitesCount: Number(res.sitesCount || locations.length),
    message: 'ซิงค์สำเร็จ! เพิ่มพนักงาน ' + (res.inserted || 0) + ' คน, อัปเดต ' + (res.updated || 0) + ' คน, ซิงค์บัญชีรหัส PIN เดียวกัน ' + (res.usersSynced || 0) + ' บัญชี และสถานที่ ' + (res.sitesCount || locations.length) + ' แห่ง'
  };
}

/** Auto-Sync อัตโนมัติหลังแก้ไขรหัสผ่านหรือพนักงาน 1 คนใน Smart Task (ไม่ขัดจังหวะถ้าสะพานปิดหรือออฟไลน์) */
function BridgeService_autoSyncSingleStaff_(staffId) {
  const cfg = BridgeService_getConfig_();
  if (!cfg.enabled || !cfg.url || !cfg.secret) return { skipped: true };
  const s = getSheetObjects_(SHEETS.STAFF).find(x => String(x.staff_id) === String(staffId));
  if (!s) return { skipped: true };
  const rec = BridgeService_prepareStaffSyncRecord_(s);
  return BridgeService_callTechStock_('sync_master', { staff: [rec], locations: [] }, cfg);
}

/** RPC: สร้างลิงก์ 1-Click SSO (One-Time Token อายุ 60 วินาที) สำหรับเปิดข้ามไปเข้าสู่ระบบ TECH-STOCK ทันที */
function createTechStockSsoUrl(token) {
  const sessionUser = requireAuth_(token, 'SUPERVISOR');
  const cfg = BridgeService_getConfig_();
  if (!cfg.enabled || !cfg.url || !cfg.secret) {
    throw new Error('ยังไม่ได้เปิดใช้งานและตั้งค่าสะพาน TECH-STOCK ในหน้าตั้งค่า');
  }
  const s = getSheetObjects_(SHEETS.STAFF).find(x => String(x.staff_id) === String(sessionUser.staff_id));
  const rec = s ? BridgeService_prepareStaffSyncRecord_(s) : {
    staff_id: String(sessionUser.staff_id),
    name: String(sessionUser.name),
    role: String(sessionUser.role || 'SUPERVISOR').toUpperCase(),
    email: String(sessionUser.email || ''),
    line_user_id: String(sessionUser.line_user_id || ''),
    pin_hash: ''
  };
  const res = BridgeService_callTechStock_('issue_sso', rec, cfg);
  if (!res || !res.ssoToken) {
    throw new Error('ฝั่ง TECH-STOCK ไม่สามารถออกรหัส SSO Token ได้ กรุณาตรวจสอบว่าอัปเดต BridgeApi.gs รุ่นล่าสุดแล้ว');
  }
  const sep = cfg.url.indexOf('?') > -1 ? '&' : '?';
  return {
    success: true,
    ssoUrl: cfg.url + sep + 'sso=' + encodeURIComponent(res.ssoToken),
    expiresInSec: Number(res.expiresInSec || 60)
  };
}

/** ดึงต้นทุนวัสดุ/จำนวนเครื่องมือที่ยืมจาก TECH-STOCK ตามรหัสงาน (พร้อม Cache 2 นาที) */
function BridgeService_fetchWorkOrderCosts_(keys) {
  const cfg = BridgeService_getConfig_();
  if (!cfg.enabled || !cfg.url || !cfg.secret) return {};
  const cleanKeys = [];
  const seen = {};
  (keys || []).forEach(k => {
    const c = String(k || '').trim().toUpperCase();
    if (c && !seen[c]) { seen[c] = true; cleanKeys.push(c); }
  });
  if (!cleanKeys.length) return {};

  const cache = CacheService.getScriptCache();
  const cacheKey = 'BRIDGE_COST_' + computeSha256Hex_(cfg.url + '|' + cleanKeys.join(',')).slice(0, 24);
  const cached = cache.get(cacheKey);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }

  try {
    const res = BridgeService_callTechStock_('get_work_order_costs', { keys: cleanKeys }, cfg);
    const byKey = (res && res.byKey) || {};
    try { cache.put(cacheKey, JSON.stringify(byKey), 120); } catch (e) {}
    return byKey;
  } catch (e) {
    Logger.log('BridgeService_fetchWorkOrderCosts_ warn: ' + e.message);
    return {};
  }
}

/** เรียกโดย ProjectService.gs (getProjectsBundle) เพื่อสรุปต้นทุนวัสดุรวมต่อโครงการ */
function BridgeService_fetchProjectCostsSafe_(projects) {
  const cfg = BridgeService_getConfig_();
  if (!cfg.enabled || !cfg.url || !cfg.secret || !Array.isArray(projects) || !projects.length) return {};
  const allKeys = [];
  const projKeyMap = {};
  projects.forEach(p => {
    const pKeys = [];
    if (p.project_code) pKeys.push(String(p.project_code).trim().toUpperCase());
    if (p.project_id) pKeys.push(String(p.project_id).trim().toUpperCase());
    (p.steps || []).forEach(s => {
      if (s.task_id) pKeys.push(String(s.task_id).trim().toUpperCase());
      if (p.project_code && s.step_no) pKeys.push((String(p.project_code) + '-S' + s.step_no).toUpperCase());
    });
    projKeyMap[p.project_id] = pKeys;
    pKeys.forEach(k => allKeys.push(k));
  });

  const byKey = BridgeService_fetchWorkOrderCosts_(allKeys);
  const out = {};
  projects.forEach(p => {
    const seenDoc = {};
    let totalCost = 0;
    let itemCount = 0;
    let borrowedCount = 0;
    (projKeyMap[p.project_id] || []).forEach(k => {
      const hit = byKey[k];
      if (!hit || !Array.isArray(hit.docs)) return;
      hit.docs.forEach(d => {
        if (seenDoc[d.doc_no]) return;
        seenDoc[d.doc_no] = true;
        if (d.doc_type === 'ISSUE') {
          totalCost += Number(d.total_value || 0);
          itemCount += Number(d.total_qty || 0);
        } else if (d.doc_type === 'RETURN_MAT') {
          totalCost -= Number(d.total_value || 0);
        } else if (d.doc_type === 'BORROW' && (d.status === 'ACTIVE' || d.status === 'PARTIAL')) {
          borrowedCount += Number(d.total_qty || 0);
        }
      });
    });
    out[p.project_id] = {
      totalCost: Math.max(0, Math.round(totalCost * 100) / 100),
      itemCount: itemCount,
      borrowedCount: borrowedCount
    };
  });
  return out;
}

/** RPC: ดูรายการเบิกวัสดุ/ยืมเครื่องมือจาก TECH-STOCK ของใบงานเดียว */
function getTaskBridgeMaterials(token, taskId, jobCode) {
  requireAuth_(token, false);
  const keys = [taskId, jobCode].filter(Boolean);
  const byKey = BridgeService_fetchWorkOrderCosts_(keys);
  const seenDoc = {};
  const docs = [];
  let totalCost = 0;
  let borrowedCount = 0;
  Object.keys(byKey).forEach(k => {
    ((byKey[k] && byKey[k].docs) || []).forEach(d => {
      if (seenDoc[d.doc_no]) return;
      seenDoc[d.doc_no] = true;
      docs.push(d);
      if (d.doc_type === 'ISSUE') totalCost += Number(d.total_value || 0);
      else if (d.doc_type === 'RETURN_MAT') totalCost -= Number(d.total_value || 0);
      else if (d.doc_type === 'BORROW' && (d.status === 'ACTIVE' || d.status === 'PARTIAL')) borrowedCount += Number(d.total_qty || 0);
    });
  });
  return {
    success: true,
    totalCost: Math.max(0, Math.round(totalCost * 100) / 100),
    borrowedCount: borrowedCount,
    docs: docs
  };
}
