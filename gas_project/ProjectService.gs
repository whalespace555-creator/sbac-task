/**
 * ============================================================================
 * PROJECT MANAGEMENT PLUGIN (v4.0.0) — Pluggable Optional Module
 * ถอด/เสียบได้อิสระโดยไม่กระทบโค้ดหลัก (Smart Task Core)
 * - รองรับหลายขั้นตอน (Sequential & Parallel via depends_on)
 * - เปลี่ยนทีมช่างตามแต่ละขั้นตอนได้
 * - กำหนดน้ำหนัก % ความก้าวหน้าของแต่ละขั้น (รวม 100%)
 * - ปล่อยขั้นตอนถัดไปอัตโนมัติเมื่อหัวหน้า/Admin กดตรวจรับงาน (เสร็จสิ้น)
 * - เปิด/ปิดผ่าน Feature Flag: Settings['ENABLE_PROJECTS'] = 'TRUE'
 * ============================================================================
 */

const PROJECT_SHEETS = {
  TEMPLATES: 'ProjectTemplates',
  PROJECTS: 'Projects',
  STEPS: 'ProjectSteps'
};

/** Sentinel สำหรับให้ Core ตรวจสอบว่าติดตั้งไฟล์ปลั๊กอินโครงการแล้วหรือไม่ */
function ProjectService_isInstalled_() {
  return true;
}

function ProjectService_isEnabled_(optSettings) {
  try {
    const s = optSettings || getSettingsMap_();
    return String(s['ENABLE_PROJECTS'] || 'FALSE').trim().toUpperCase() === 'TRUE';
  } catch (e) {
    return false;
  }
}

function ProjectService_ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, PROJECT_SHEETS.TEMPLATES, [
    'template_id', 'name', 'description', 'steps_json', 'is_active', 'created_by', 'created_at'
  ], '#4338ca');

  ensureSheet_(ss, PROJECT_SHEETS.PROJECTS, [
    'project_id', 'project_code', 'name', 'template_id', 'main_task_id',
    'location', 'owner_name', 'start_date', 'baseline_end_date', 'estimated_end_date',
    'status', 'progress_pct', 'current_steps_summary', 'remarks', 'created_at', 'updated_at'
  ], '#1e3a8a');

  ensureSheet_(ss, PROJECT_SHEETS.STEPS, [
    'step_id', 'project_id', 'step_no', 'title', 'weight_pct', 'planned_days',
    'depends_on', 'assignees', 'step_status', 'task_id',
    'planned_start', 'planned_end', 'released_at', 'approved_at', 'approved_by', 'remarks'
  ], '#0f766e');

  ProjectService_ensureSubTaskColumns_();
  return ss;
}

function ProjectService_ensureSubTaskColumns_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  if (!sheet) return null;
  const lastCol = sheet.getLastColumn();
  const headers = lastCol > 0 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim()) : [];
  const needed = ['project_id', 'project_step_no', 'project_label'];
  needed.forEach(colName => {
    if (headers.indexOf(colName) === -1) {
      const nextCol = headers.length + 1;
      sheet.getRange(1, nextCol).setValue(colName).setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
      headers.push(colName);
    }
  });
  return { sheet: sheet, headers: headers };
}

function ProjectService_parseDeps_(rawDeps, maxStepNo) {
  const raw = Array.isArray(rawDeps) ? rawDeps.join(',') : String(rawDeps || '');
  const seen = {};
  const out = [];
  raw.split(/[\s,;]+/).forEach(tok => {
    const n = parseInt(tok, 10);
    if (!isNaN(n) && n >= 1 && (!maxStepNo || n <= maxStepNo) && !seen[n]) {
      seen[n] = true;
      out.push(n);
    }
  });
  out.sort((a, b) => a - b);
  return out;
}

function ProjectService_addDaysIso_(isoDate, days) {
  const base = String(isoDate || '').slice(0, 10);
  const m = base.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const d = m
    ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]))
    : new Date();
  d.setDate(d.getDate() + Math.max(0, Number(days || 0)));
  const y = d.getFullYear();
  const mo = String(d.getMonth() + 1).padStart(2, '0');
  const da = String(d.getDate()).padStart(2, '0');
  return y + '-' + mo + '-' + da;
}

function ProjectService_todayIso_() {
  return Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
}

function ProjectService_diffDaysIso_(fromIso, toIso) {
  if (!fromIso || !toIso) return 0;
  const a = String(fromIso).slice(0, 10).split('-').map(Number);
  const b = String(toIso).slice(0, 10).split('-').map(Number);
  if (a.length !== 3 || b.length !== 3) return 0;
  const d1 = Date.UTC(a[0], a[1] - 1, a[2]);
  const d2 = Date.UTC(b[0], b[1] - 1, b[2]);
  return Math.round((d2 - d1) / 86400000);
}

/**
 * ตรวจสอบความถูกต้องของขั้นตอนโครงการ:
 * - มีอย่างน้อย 1 ขั้น
 * - น้ำหนักรวม = 100%
 * - ไม่มี Dependency วนลูป (DAG Cycle Check)
 */
function ProjectService_validateSteps_(rawSteps) {
  if (!Array.isArray(rawSteps) || !rawSteps.length) {
    throw new Error('กรุณากำหนดขั้นตอนโครงการอย่างน้อย 1 ขั้นตอน');
  }
  const n = rawSteps.length;
  const normalized = [];
  let weightSum = 0;

  for (let i = 0; i < n; i++) {
    const st = rawSteps[i] || {};
    const stepNo = i + 1;
    const title = String(st.title || '').trim();
    if (!title) throw new Error('กรุณากรอกชื่อขั้นตอนที่ ' + stepNo);
    const weight = Math.round(Number(st.weight_pct || 0) * 100) / 100;
    if (isNaN(weight) || weight < 0 || weight > 100) {
      throw new Error('น้ำหนัก % ของขั้นตอนที่ ' + stepNo + ' ต้องอยู่ระหว่าง 0–100');
    }
    const days = Math.max(1, parseInt(st.planned_days, 10) || 1);
    const deps = ProjectService_parseDeps_(st.depends_on, n).filter(d => d !== stepNo);
    const assignees = Array.isArray(st.assignees)
      ? st.assignees.map(x => String(x || '').trim()).filter(Boolean).join(', ')
      : String(st.assignees || '').trim();

    weightSum += weight;
    normalized.push({
      step_no: stepNo,
      title: title,
      weight_pct: weight,
      planned_days: days,
      depends_on: deps.join(','),
      depends_list: deps,
      assignees: assignees,
      remarks: String(st.remarks || '').trim()
    });
  }

  if (Math.abs(weightSum - 100) > 0.05) {
    throw new Error('ผลรวมน้ำหนัก % ของทุกขั้นตอนต้องเท่ากับ 100% (ปัจจุบันรวม ' + (Math.round(weightSum * 100) / 100) + '%)');
  }

  // ตรวจ Cycle ใน DAG (Kahn's Algorithm)
  const inDeg = {};
  const adj = {};
  normalized.forEach(s => { inDeg[s.step_no] = 0; adj[s.step_no] = []; });
  normalized.forEach(s => {
    s.depends_list.forEach(dep => {
      adj[dep].push(s.step_no);
      inDeg[s.step_no]++;
    });
  });
  const queue = [];
  Object.keys(inDeg).forEach(k => { if (inDeg[k] === 0) queue.push(Number(k)); });
  let visited = 0;
  while (queue.length) {
    const cur = queue.shift();
    visited++;
    adj[cur].forEach(nxt => {
      inDeg[nxt]--;
      if (inDeg[nxt] === 0) queue.push(nxt);
    });
  }
  if (visited !== n) {
    throw new Error('พบลำดับขั้นตอนที่อ้างอิงวนซ้ำกัน (Cycle) กรุณาตรวจสอบช่อง "รอขั้นที่"');
  }

  return normalized;
}

/** คำนวณวันเริ่ม-จบตามแผน (Baseline Schedule) รองรับขั้นตอนทำขนานกัน */
function ProjectService_computeSchedule_(startDateIso, validatedSteps) {
  const startBase = String(startDateIso || '').slice(0, 10) || ProjectService_todayIso_();
  const byNo = {};
  validatedSteps.forEach(s => { byNo[s.step_no] = s; });

  const computed = {};
  function resolve(stepNo) {
    if (computed[stepNo]) return computed[stepNo];
    const s = byNo[stepNo];
    const deps = ProjectService_parseDeps_(s.depends_on, validatedSteps.length);
    let pStart = startBase;
    deps.forEach(dNo => {
      const depSched = resolve(dNo);
      if (depSched.planned_end > pStart) pStart = depSched.planned_end;
    });
    const pEnd = ProjectService_addDaysIso_(pStart, s.planned_days);
    computed[stepNo] = { planned_start: pStart, planned_end: pEnd };
    return computed[stepNo];
  }

  let baselineEnd = startBase;
  validatedSteps.forEach(s => {
    const sc = resolve(s.step_no);
    s.planned_start = sc.planned_start;
    s.planned_end = sc.planned_end;
    if (sc.planned_end > baselineEnd) baselineEnd = sc.planned_end;
  });
  return baselineEnd;
}

/**
 * ปล่อยขั้นตอนที่เงื่อนไขครบแล้ว (ทุก depends_on ผ่านแล้วหรือข้าม) ให้กลายเป็น SubTask จริง
 */
function ProjectService_releaseReadySteps_(projectId, actorName, optSkipNotify) {
  acquireScriptLock_(20000);
  try {
    const ss = ProjectService_ensureSheets_();
    const projSheet = ss.getSheetByName(PROJECT_SHEETS.PROJECTS);
    const stepSheet = ss.getSheetByName(PROJECT_SHEETS.STEPS);
    const projList = getSheetObjects_(PROJECT_SHEETS.PROJECTS);
    const proj = projList.find(p => String(p.project_id) === String(projectId));
    if (!proj) return { released: [], waitingTeam: [] };
    if (String(proj.status || '') === 'หยุดชั่วคราว' || String(proj.status || '') === 'ยกเลิก' || String(proj.status || '') === 'เสร็จสิ้น') {
      return { released: [], waitingTeam: [] };
    }

    const stepData = stepSheet.getDataRange().getValues();
    const stepRows = [];
    for (let i = 1; i < stepData.length; i++) {
      if (String(stepData[i][1]) === String(projectId)) {
        stepRows.push({ rowIdx: i + 1, vals: stepData[i] });
      }
    }
    const totalSteps = stepRows.length;
    const doneSet = {};
    stepRows.forEach(sr => {
      const st = String(sr.vals[8] || '').trim();
      if (st === 'ผ่านแล้ว' || st === 'ข้าม') doneSet[Number(sr.vals[2])] = true;
    });

    const subInfo = ProjectService_ensureSubTaskColumns_();
    const subSheet = subInfo.sheet;
    const subHeaders = subInfo.headers;
    const colProjId = subHeaders.indexOf('project_id');
    const colProjStepNo = subHeaders.indexOf('project_step_no');
    const colProjLabel = subHeaders.indexOf('project_label');
    const subData = subSheet.getDataRange().getValues();

    // นับ max sub_no ของ main_task_id นี้
    let maxSubNo = 0;
    for (let i = 1; i < subData.length; i++) {
      if (String(subData[i][1]) === String(proj.main_task_id)) {
        maxSubNo = Math.max(maxSubNo, Number(subData[i][2]) || 0);
      }
    }

    const nowStr = formatDateTime_(new Date());
    const todayIso = ProjectService_todayIso_();
    const released = [];
    const waitingTeam = [];

    stepRows.forEach(sr => {
      const curStatus = String(sr.vals[8] || '').trim();
      if (curStatus !== 'รอคิว' && curStatus !== 'รอเลือกทีมช่าง') return;
      const stepNo = Number(sr.vals[2]);
      const deps = ProjectService_parseDeps_(sr.vals[6], totalSteps);
      const depsReady = deps.every(dNo => Boolean(doneSet[dNo]));
      if (!depsReady) return;

      const assignees = String(sr.vals[7] || '').trim();
      const title = String(sr.vals[3] || '').trim();
      const weightPct = Number(sr.vals[4] || 0);
      const plannedDays = Math.max(1, Number(sr.vals[5] || 1));

      if (!assignees) {
        if (curStatus !== 'รอเลือกทีมช่าง') {
          stepSheet.getRange(sr.rowIdx, 9).setValue('รอเลือกทีมช่าง');
        }
        waitingTeam.push({ step_no: stepNo, title: title });
        return;
      }

      // สร้างใบงาน SubTask จริง
      maxSubNo++;
      const taskId = 'T-' + String(proj.project_code || proj.project_id).replace(/[^A-Za-z0-9]/g, '') + '-S' + padZero_(stepNo, 2) + '-' + String(Date.now()).slice(-4);
      const jobCode = String(proj.project_code || proj.project_id) + '-S' + stepNo;
      const dueIso = ProjectService_addDaysIso_(todayIso, plannedDays);
      const projLabel = '🏗️ ' + (proj.project_code || proj.project_id) + ' · ขั้น ' + stepNo + '/' + totalSteps + ' (' + weightPct + '%)';
      const descWithTag = '[' + proj.project_code + ' ขั้น ' + stepNo + '/' + totalSteps + '] ' + title;

      const newRow = new Array(subHeaders.length).fill('');
      newRow[0] = taskId;
      newRow[1] = proj.main_task_id;
      newRow[2] = maxSubNo;
      newRow[3] = descWithTag;
      newRow[4] = assignees;
      newRow[5] = 'ปกติ';
      newRow[6] = 'รอเริ่มงาน';
      newRow[7] = 0;
      newRow[8] = dueIso;
      newRow[9] = String(sr.vals[15] || ('ขั้นตอนโครงการ: ' + proj.name));
      newRow[10] = nowStr;
      newRow[11] = nowStr;
      newRow[12] = '';
      newRow[13] = '';
      newRow[14] = false;
      newRow[15] = false;
      newRow[16] = false;
      newRow[17] = 0;
      newRow[18] = '';
      newRow[19] = String(proj.location || '');
      newRow[20] = false;
      newRow[21] = jobCode;
      newRow[22] = '';
      newRow[23] = '';
      newRow[24] = actorName || proj.owner_name || 'Admin';
      if (colProjId > -1) newRow[colProjId] = String(projectId);
      if (colProjStepNo > -1) newRow[colProjStepNo] = stepNo;
      if (colProjLabel > -1) newRow[colProjLabel] = projLabel;

      subSheet.appendRow(newRow);

      // อัปเดต ProjectSteps เป็น "กำลังทำ" + ผูก task_id
      stepSheet.getRange(sr.rowIdx, 9, 1, 2).setValues([['กำลังทำ', taskId]]);
      stepSheet.getRange(sr.rowIdx, 13).setValue(nowStr);

      released.push({
        step_no: stepNo,
        title: title,
        assignees: assignees,
        task_id: taskId,
        job_code: jobCode,
        due_date: dueIso,
        weight_pct: weightPct,
        project_label: projLabel
      });

      if (!optSkipNotify) {
        runAfterUnlock_(() => {
          sendNotification_({
            taskId: taskId,
            event: '🏗️ มอบหมายงานโครงการ (' + projLabel + ')',
            mainTaskTitle: '🏗️ โครงการ ' + proj.project_code + ': ' + proj.name,
            taskDesc: title,
            jobCode: jobCode,
            location: proj.location || '',
            dueDate: dueIso,
            assignee: assignees,
            status: 'รอเริ่มงาน (0%)',
            statusTag: 'เปิดงานใหม่',
            priority: 'ปกติ',
            note: 'โครงการ ' + proj.name + ' • ขั้นที่ ' + stepNo + '/' + totalSteps + ' (น้ำหนัก ' + weightPct + '%)',
            photoCount: 0,
            updatedBy: actorName || proj.owner_name || 'Admin',
            assignedBy: actorName || proj.owner_name || 'Admin',
            notifyCategory: 'ASSIGN',
            notifyAssigneeDirect: true
          });
        });
      }
    });

    if (released.length > 0) invalidateStaffWorkloadCache_();

    if (waitingTeam.length > 0 && !optSkipNotify) {
      runAfterUnlock_(() => ProjectService_notifyOwnerLine_(proj, '⚠️ โครงการ ' + proj.project_code + ' (' + proj.name + ')\nขั้นตอนที่พร้อมเริ่มแต่ยังไม่ได้เลือกทีมช่าง:\n' +
        waitingTeam.map(w => '• ขั้น ' + w.step_no + ': ' + w.title).join('\n') +
        '\nกรุณาเข้าไปเลือกทีมช่างในหน้าเว็บเมนู 🏗️ โครงการครับ'));
    }

    return { released: released, waitingTeam: waitingTeam };
  } finally {
    releaseScriptLock_();
  }
}

/** คำนวณ % ความก้าวหน้า, วันคาดว่าจะจบ และสรุปขั้นปัจจุบัน แล้วเก็บไว้ในชีต Projects (Denormalized Cache) */
function ProjectService_recalcProject_(projectId) {
  const ss = ProjectService_ensureSheets_();
  const projSheet = ss.getSheetByName(PROJECT_SHEETS.PROJECTS);
  const pData = projSheet.getDataRange().getValues();
  let projRowIdx = -1;
  let projRow = null;
  for (let i = 1; i < pData.length; i++) {
    if (String(pData[i][0]) === String(projectId)) {
      projRowIdx = i + 1;
      projRow = pData[i];
      break;
    }
  }
  if (projRowIdx === -1) return null;

  const steps = getSheetObjects_(PROJECT_SHEETS.STEPS).filter(s => String(s.project_id) === String(projectId));
  steps.sort((a, b) => Number(a.step_no) - Number(b.step_no));

  let doneWeight = 0;
  let allDone = steps.length > 0;
  const activeLabels = [];
  const waitingReview = [];
  const waitingTeam = [];
  let estEnd = String(projRow[8] || '').slice(0, 10) || ProjectService_todayIso_();
  const todayIso = ProjectService_todayIso_();

  steps.forEach(s => {
    const st = String(s.step_status || '').trim();
    if (st === 'ผ่านแล้ว' || st === 'ข้าม') {
      doneWeight += Number(s.weight_pct || 0);
    } else {
      allDone = false;
      if (st === 'กำลังทำ') activeLabels.push('ขั้น ' + s.step_no);
      else if (st === 'รอตรวจรับ') waitingReview.push('ขั้น ' + s.step_no);
      else if (st === 'รอเลือกทีมช่าง') waitingTeam.push('ขั้น ' + s.step_no);
      const pEnd = String(s.planned_end || '').slice(0, 10);
      if (pEnd && pEnd > estEnd) estEnd = pEnd;
      if (st === 'กำลังทำ' || st === 'รอตรวจรับ') {
        const minEst = ProjectService_addDaysIso_(todayIso, Math.max(1, Number(s.planned_days || 1)));
        if (minEst > estEnd && pEnd && todayIso > pEnd) estEnd = minEst;
      }
    }
  });

  const progressPct = allDone ? 100 : Math.min(100, Math.round(doneWeight * 10) / 10);
  let curStatus = String(projRow[10] || 'กำลังดำเนินการ').trim();
  if (allDone && curStatus !== 'ยกเลิก') curStatus = 'เสร็จสิ้น';

  let summary = '';
  if (curStatus === 'เสร็จสิ้น') summary = '✅ เสร็จสมบูรณ์ 100%';
  else if (curStatus === 'ยกเลิก') summary = '❌ ยกเลิกโครงการ';
  else if (curStatus === 'หยุดชั่วคราว') summary = '⏸️ หยุดชั่วคราว';
  else {
    const bits = [];
    if (activeLabels.length) bits.push('กำลังทำ: ' + activeLabels.join(', '));
    if (waitingReview.length) bits.push('รอตรวจรับ: ' + waitingReview.join(', '));
    if (waitingTeam.length) bits.push('รอเลือกทีม: ' + waitingTeam.join(', '));
    summary = bits.join(' | ') || 'รอเริ่มงาน';
  }

  const nowStr = formatDateTime_(new Date());
  projSheet.getRange(projRowIdx, 10, 1, 4).setValues([[estEnd, curStatus, progressPct, summary]]);
  projSheet.getRange(projRowIdx, 16).setValue(nowStr);

  return {
    project_id: projectId,
    project_code: String(projRow[1] || ''),
    name: String(projRow[2] || ''),
    owner_name: String(projRow[6] || ''),
    status: curStatus,
    progress_pct: progressPct,
    summary: summary,
    estimated_end_date: estEnd,
    baseline_end_date: String(projRow[8] || '').slice(0, 10)
  };
}

function ProjectService_notifyOwnerLine_(proj, text) {
  try {
    const s = getSettingsMap_();
    const chToken = String(s['LINE_CHANNEL_TOKEN'] || '').trim();
    if (!chToken) return;
    const activeStaff = getSheetObjects_(SHEETS.STAFF).filter(x => isTrue_(x.is_active) && x.line_user_id);
    const targets = {};
    activeStaff.forEach(st => {
      const r = String(st.role || '').toUpperCase();
      if (r === 'ADMIN' || (proj && String(st.name || '').trim() === String(proj.owner_name || '').trim())) {
        targets[String(st.line_user_id).trim()] = true;
      }
    });
    Object.keys(targets).forEach(uid => {
      try { sendLinePush_(chToken, uid, [{ type: 'text', text: text }]); } catch (e) {}
    });
  } catch (e) {
    Logger.log('ProjectService_notifyOwnerLine_ warn: ' + e.message);
  }
}

/**
 * จุดเชื่อมกลางจาก Core (Web App / Photo Stamp / LINE Bot):
 * เรียกเมื่อใบงานถูกอัปเดตสถานะเป็น "เสร็จสิ้น" (ตรวจรับผ่าน) หรือ "รอตรวจรับ"
 */
function ProjectService_onSubTaskStatusHook_(taskId, newStatus, actorName) {
  if (!ProjectService_isEnabled_()) return { handled: false };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const stepSheet = ss.getSheetByName(PROJECT_SHEETS.STEPS);
  if (!stepSheet) return { handled: false };

  acquireScriptLock_(20000);
  try {
    const data = stepSheet.getDataRange().getValues();
    let matchIdx = -1;
    let matchRow = null;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][9] || '').trim() === String(taskId || '').trim()) {
        matchIdx = i + 1;
        matchRow = data[i];
        break;
      }
    }
    if (matchIdx === -1) return { handled: false };

    const projectId = String(matchRow[1] || '').trim();
    const stepNo = Number(matchRow[2] || 0);
    const stepTitle = String(matchRow[3] || '').trim();
    const curStepStatus = String(matchRow[8] || '').trim();

    if (newStatus === 'เสร็จสิ้น') {
      if (curStepStatus === 'ผ่านแล้ว') return { handled: true, alreadyApproved: true };
      const nowStr = formatDateTime_(new Date());
      stepSheet.getRange(matchIdx, 9).setValue('ผ่านแล้ว');
      stepSheet.getRange(matchIdx, 14, 1, 2).setValues([[nowStr, actorName || 'หัวหน้างาน']]);

      const rel = ProjectService_releaseReadySteps_(projectId, actorName || 'หัวหน้างาน', false);
      const updated = ProjectService_recalcProject_(projectId);

      if (updated) {
        let msg = '✅ โครงการ ' + updated.project_code + ' (' + updated.name + ')\n' +
          'ผ่านตรวจรับขั้นที่ ' + stepNo + ': ' + stepTitle + '\n' +
          '📊 ความก้าวหน้าล่าสุด: ' + updated.progress_pct + '%';
        if (updated.status === 'เสร็จสิ้น') {
          msg += '\n🎉 โครงการเสร็จสมบูรณ์ครบ 100% เรียบร้อยแล้วครับ!';
        } else if (rel.released.length > 0) {
          msg += '\n🚀 ปล่อยขั้นตอนถัดไปอัตโนมัติ (' + rel.released.length + ' ขั้น):\n' +
            rel.released.map(x => '• ขั้น ' + x.step_no + ': ' + x.title + ' → ' + x.assignees).join('\n');
        }
        runAfterUnlock_(() => ProjectService_notifyOwnerLine_(updated, msg));
      }
      return { handled: true, projectId: projectId, releasedCount: rel.released.length, progressPct: updated ? updated.progress_pct : 0 };
    }

    // ซิงค์สถานะระหว่างทำ / รอตรวจรับ ให้หน้าโครงการเห็นเรียลไทม์
    if (curStepStatus !== 'ผ่านแล้ว' && curStepStatus !== 'ข้าม') {
      if (newStatus === 'รอตรวจรับ' && curStepStatus !== 'รอตรวจรับ') {
        stepSheet.getRange(matchIdx, 9).setValue('รอตรวจรับ');
        ProjectService_recalcProject_(projectId);
        return { handled: true, syncedStatus: 'รอตรวจรับ' };
      } else if ((newStatus === 'กำลังดำเนินการ' || newStatus === 'รอเริ่มงาน' || newStatus === 'รออะไหล่') && curStepStatus === 'รอตรวจรับ') {
        stepSheet.getRange(matchIdx, 9).setValue('กำลังทำ');
        ProjectService_recalcProject_(projectId);
        return { handled: true, syncedStatus: 'กำลังทำ' };
      }
    }
    return { handled: true };
  } finally {
    releaseScriptLock_();
  }
}

// ============================================================================
// PUBLIC RPCs FOR ProjectUi.html (Lazy-loaded — Supervisor / Admin)
// ============================================================================
function getProjectsBundle(token) {
  requireAuth_(token, 'SUPERVISOR');
  if (!ProjectService_isEnabled_()) {
    throw new Error('ฟีเจอร์โครงการยังไม่เปิดใช้งาน (กรุณาเปิด "ระบบบริหารโครงการ" ในหน้าตั้งค่าก่อนครับ)');
  }
  ProjectService_ensureSheets_();
  const templates = getSheetObjects_(PROJECT_SHEETS.TEMPLATES)
    .filter(t => isTrue_(t.is_active))
    .map(t => {
      let steps = [];
      try { steps = JSON.parse(t.steps_json || '[]'); } catch (e) {}
      return {
        template_id: t.template_id,
        name: t.name,
        description: t.description || '',
        steps: steps,
        created_by: t.created_by || '',
        created_at: t.created_at || ''
      };
    });

  const projects = getSheetObjects_(PROJECT_SHEETS.PROJECTS);
  const allSteps = getSheetObjects_(PROJECT_SHEETS.STEPS);
  const stepsByProject = {};
  allSteps.forEach(s => {
    const pid = String(s.project_id || '');
    if (!stepsByProject[pid]) stepsByProject[pid] = [];
    stepsByProject[pid].push({
      step_id: s.step_id,
      project_id: pid,
      step_no: Number(s.step_no || 0),
      title: s.title || '',
      weight_pct: Number(s.weight_pct || 0),
      planned_days: Number(s.planned_days || 1),
      depends_on: String(s.depends_on || ''),
      assignees: String(s.assignees || ''),
      step_status: String(s.step_status || 'รอคิว'),
      task_id: String(s.task_id || ''),
      planned_start: String(s.planned_start || '').slice(0, 10),
      planned_end: String(s.planned_end || '').slice(0, 10),
      released_at: String(s.released_at || ''),
      approved_at: String(s.approved_at || ''),
      approved_by: String(s.approved_by || ''),
      remarks: String(s.remarks || '')
    });
  });
  Object.keys(stepsByProject).forEach(pid => {
    stepsByProject[pid].sort((a, b) => a.step_no - b.step_no);
  });

  const todayIso = ProjectService_todayIso_();
  const enrichedProjects = projects.map(p => {
    const baseEnd = String(p.baseline_end_date || '').slice(0, 10);
    const estEnd = String(p.estimated_end_date || baseEnd).slice(0, 10);
    const st = String(p.status || 'กำลังดำเนินการ');
    let delayDays = 0;
    if (st !== 'เสร็จสิ้น' && st !== 'ยกเลิก' && baseEnd) {
      const refDate = estEnd > todayIso ? estEnd : todayIso;
      if (refDate > baseEnd) delayDays = ProjectService_diffDaysIso_(baseEnd, refDate);
    }
    return {
      project_id: p.project_id,
      project_code: p.project_code,
      name: p.name,
      template_id: p.template_id || '',
      main_task_id: p.main_task_id || '',
      location: p.location || '',
      owner_name: p.owner_name || '',
      start_date: String(p.start_date || '').slice(0, 10),
      baseline_end_date: baseEnd,
      estimated_end_date: estEnd,
      status: st,
      progress_pct: Number(p.progress_pct || 0),
      current_steps_summary: p.current_steps_summary || '',
      remarks: p.remarks || '',
      delay_days: delayDays,
      steps: stepsByProject[String(p.project_id)] || []
    };
  }).reverse();

  // หากเชื่อมสะพาน TECH-STOCK ไว้ ดึงสรุปต้นทุนวัสดุต่อโครงการแบบปลอดภัย (ไม่ทำให้ค้างถ้าสะพานปิด)
  let bridgeCosts = {};
  if (typeof BridgeService_fetchProjectCostsSafe_ === 'function') {
    try { bridgeCosts = BridgeService_fetchProjectCostsSafe_(enrichedProjects) || {}; } catch (e) { bridgeCosts = {}; }
  }

  return {
    success: true,
    templates: templates,
    projects: enrichedProjects,
    bridgeCosts: bridgeCosts,
    staffList: getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active)).map(s => ({ staff_id: s.staff_id, name: s.name, role: s.role })),
    teams: getAllTeamsList_().filter(t => t.is_active),
    presetLocations: getPresetLocations_()
  };
}

function saveProjectTemplate(token, payload) {
  const user = requireAuth_(token, 'SUPERVISOR');
  const ss = ProjectService_ensureSheets_();
  const p = payload || {};
  const name = String(p.name || '').trim();
  if (!name) throw new Error('กรุณาระบุชื่อแม่แบบโครงการ');
  const validatedSteps = ProjectService_validateSteps_(p.steps);
  const stepsJson = JSON.stringify(validatedSteps.map(s => ({
    step_no: s.step_no,
    title: s.title,
    weight_pct: s.weight_pct,
    planned_days: s.planned_days,
    depends_on: s.depends_on,
    assignees: s.assignees,
    remarks: s.remarks
  })));

  const sheet = ss.getSheetByName(PROJECT_SHEETS.TEMPLATES);
  const data = sheet.getDataRange().getValues();
  const nowStr = formatDateTime_(new Date());

  if (p.template_id) {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.template_id)) {
        sheet.getRange(i + 1, 2, 1, 3).setValues([[name, String(p.description || '').trim(), stepsJson]]);
        return { success: true, template_id: p.template_id };
      }
    }
  }

  let maxNum = 0;
  for (let i = 1; i < data.length; i++) {
    const m = String(data[i][0] || '').match(/(\d+)$/);
    if (m) maxNum = Math.max(maxNum, Number(m[1]));
  }
  const newId = 'PTPL-' + padZero_(maxNum + 1, 3);
  sheet.appendRow([newId, name, String(p.description || '').trim(), stepsJson, true, user.name, nowStr]);
  return { success: true, template_id: newId };
}

function deleteProjectTemplate(token, templateId) {
  requireAuth_(token, 'SUPERVISOR');
  const ss = ProjectService_ensureSheets_();
  const sheet = ss.getSheetByName(PROJECT_SHEETS.TEMPLATES);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(templateId)) {
      sheet.getRange(i + 1, 5).setValue(false);
      return { success: true };
    }
  }
  throw new Error('ไม่พบแม่แบบที่ต้องการลบ');
}

function createAndStartProject(token, payload) {
  const user = requireAuth_(token, 'SUPERVISOR');
  if (!ProjectService_isEnabled_()) throw new Error('ยังไม่ได้เปิดใช้งานฟีเจอร์โครงการในหน้าตั้งค่า');
  const p = payload || {};
  const name = String(p.name || '').trim();
  if (!name) throw new Error('กรุณาระบุชื่อโครงการ');
  const startDate = String(p.start_date || '').slice(0, 10) || ProjectService_todayIso_();
  const validatedSteps = ProjectService_validateSteps_(p.steps);
  const baselineEnd = ProjectService_computeSchedule_(startDate, validatedSteps);

  acquireScriptLock_(25000);
  try {
    const ss = ProjectService_ensureSheets_();
    const projSheet = ss.getSheetByName(PROJECT_SHEETS.PROJECTS);
    const stepSheet = ss.getSheetByName(PROJECT_SHEETS.STEPS);
    const pData = projSheet.getDataRange().getValues();

    let maxNum = 0;
    for (let i = 1; i < pData.length; i++) {
      const m = String(pData[i][0] || '').match(/(\d+)$/);
      if (m) maxNum = Math.max(maxNum, Number(m[1]));
    }
    const nextNum = maxNum + 1;
    const projectId = 'PRJ-' + padZero_(nextNum, 3);
    const projectCode = String(p.project_code || ('P' + padZero_(nextNum, 2))).trim().toUpperCase().replace(/[^A-Z0-9_-]/g, '') || ('P' + padZero_(nextNum, 2));

    // สร้าง MainTask + โฟลเดอร์ Google Drive 1 โฟลเดอร์สำหรับเก็บภาพทุกขั้นของโครงการนี้
    const mtRes = createMainTask(token, {
      title: '🏗️ โครงการ ' + projectCode + ': ' + name,
      department: 'โครงการ (Project)'
    });
    const mainTaskId = (mtRes && mtRes.mainTask && mtRes.mainTask.main_task_id) || (mtRes && mtRes.main_task_id) || '';
    const nowStr = formatDateTime_(new Date());

    projSheet.appendRow([
      projectId, projectCode, name, String(p.template_id || ''), mainTaskId,
      String(p.location || '').trim(), String(p.owner_name || user.name).trim(),
      startDate, baselineEnd, baselineEnd,
      'กำลังดำเนินการ', 0, 'กำลังเริ่มขั้นตอนแรก', String(p.remarks || '').trim(),
      nowStr, nowStr
    ]);

    const stepRowsToAppend = validatedSteps.map(s => [
      projectId + '-S' + padZero_(s.step_no, 2),
      projectId,
      s.step_no,
      s.title,
      s.weight_pct,
      s.planned_days,
      s.depends_on,
      s.assignees,
      'รอคิว',
      '',
      s.planned_start,
      s.planned_end,
      '', '', '', s.remarks
    ]);
    const startRow = stepSheet.getLastRow() + 1;
    stepSheet.getRange(startRow, 1, stepRowsToAppend.length, 16).setValues(stepRowsToAppend);

    const rel = ProjectService_releaseReadySteps_(projectId, user.name, false);
    const updated = ProjectService_recalcProject_(projectId);

    return {
      success: true,
      project_id: projectId,
      project_code: projectCode,
      main_task_id: mainTaskId,
      released: rel.released,
      waitingTeam: rel.waitingTeam,
      project: updated
    };
  } finally {
    releaseScriptLock_();
  }
}

function updateProjectStatus(token, projectId, newStatus) {
  const user = requireAuth_(token, 'SUPERVISOR');
  const allowed = ['กำลังดำเนินการ', 'หยุดชั่วคราว', 'ยกเลิก'];
  if (allowed.indexOf(newStatus) === -1) throw new Error('สถานะโครงการไม่ถูกต้อง');
  acquireScriptLock_(20000);
  try {
    const ss = ProjectService_ensureSheets_();
    const projSheet = ss.getSheetByName(PROJECT_SHEETS.PROJECTS);
    const data = projSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(projectId)) {
        projSheet.getRange(i + 1, 11).setValue(newStatus);
        projSheet.getRange(i + 1, 16).setValue(formatDateTime_(new Date()));
        if (newStatus === 'กำลังดำเนินการ') {
          ProjectService_releaseReadySteps_(projectId, user.name, false);
        }
        ProjectService_recalcProject_(projectId);
        return { success: true };
      }
    }
    throw new Error('ไม่พบโครงการที่ต้องการปรับสถานะ');
  } finally {
    releaseScriptLock_();
  }
}

function updatePendingProjectStep(token, payload) {
  const user = requireAuth_(token, 'SUPERVISOR');
  const p = payload || {};
  acquireScriptLock_(20000);
  try {
    const ss = ProjectService_ensureSheets_();
    const stepSheet = ss.getSheetByName(PROJECT_SHEETS.STEPS);
    const data = stepSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.step_id)) {
        const curSt = String(data[i][8] || '').trim();
        if (curSt !== 'รอคิว' && curSt !== 'รอเลือกทีมช่าง') {
          throw new Error('แก้ไขได้เฉพาะขั้นตอนที่ยังไม่ถูกปล่อยให้ช่างทำเท่านั้น (ขั้นที่ปล่อยแล้วให้สลับทีมจากใบงานหลัก)');
        }
        const projectId = String(data[i][1]);
        if (p.title !== undefined && String(p.title).trim()) stepSheet.getRange(i + 1, 4).setValue(String(p.title).trim());
        if (p.planned_days !== undefined) stepSheet.getRange(i + 1, 6).setValue(Math.max(1, parseInt(p.planned_days, 10) || 1));
        if (p.assignees !== undefined) {
          const asg = Array.isArray(p.assignees) ? p.assignees.join(', ') : String(p.assignees || '').trim();
          stepSheet.getRange(i + 1, 8).setValue(asg);
        }
        const rel = ProjectService_releaseReadySteps_(projectId, user.name, false);
        ProjectService_recalcProject_(projectId);
        return { success: true, released: rel.released };
      }
    }
    throw new Error('ไม่พบขั้นตอนที่ต้องการแก้ไข');
  } finally {
    releaseScriptLock_();
  }
}

function skipProjectStep(token, projectId, stepId) {
  const user = requireAuth_(token, 'SUPERVISOR');
  acquireScriptLock_(20000);
  try {
    const ss = ProjectService_ensureSheets_();
    const stepSheet = ss.getSheetByName(PROJECT_SHEETS.STEPS);
    const data = stepSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(stepId) && String(data[i][1]) === String(projectId)) {
        const curSt = String(data[i][8] || '').trim();
        if (curSt === 'ผ่านแล้ว' || curSt === 'ข้าม') return { success: true };
        stepSheet.getRange(i + 1, 9).setValue('ข้าม');
        stepSheet.getRange(i + 1, 14, 1, 2).setValues([[formatDateTime_(new Date()), user.name + ' (ข้ามขั้น)']]);
        const rel = ProjectService_releaseReadySteps_(projectId, user.name, false);
        const updated = ProjectService_recalcProject_(projectId);
        return { success: true, released: rel.released, project: updated };
      }
    }
    throw new Error('ไม่พบขั้นตอนที่ต้องการข้าม');
  } finally {
    releaseScriptLock_();
  }
}

/** สำหรับคำสั่งพิมพ์ "โครงการ" ใน LINE OA (เฉพาะ Admin / หัวหน้างาน) */
function ProjectService_getLineSummaryText_() {
  if (!ProjectService_isEnabled_()) {
    return '🏗️ ระบบโครงการยังไม่ถูกเปิดใช้งานครับ (Admin สามารถเปิดได้ในหน้าตั้งค่าเว็บแอป)';
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(PROJECT_SHEETS.PROJECTS)) {
    return '🏗️ ยังไม่มีโครงการในระบบครับ (สร้างโครงการแรกได้ที่เมนู 🏗️ โครงการ บนเว็บแอป)';
  }
  const projs = getSheetObjects_(PROJECT_SHEETS.PROJECTS).filter(p => String(p.status || '') !== 'ยกเลิก');
  if (!projs.length) return '🏗️ ยังไม่มีโครงการที่กำลังดำเนินการอยู่ครับ';
  const lines = ['🏗️ สรุปสถานะโครงการทั้งหมด (' + projs.length + ' โครงการ)'];
  projs.slice(-10).reverse().forEach(p => {
    const pct = Number(p.progress_pct || 0);
    const icon = p.status === 'เสร็จสิ้น' ? '✅' : (p.status === 'หยุดชั่วคราว' ? '⏸️' : '🔵');
    lines.push(icon + ' ' + p.project_code + ' ' + p.name + ' — ' + pct + '%\n   ↳ ' + (p.current_steps_summary || p.status));
  });
  return lines.join('\n');
}
