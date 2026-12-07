/**
 * ============================================================================
 * LINE OA (MESSAGING API) 2-WAY BOT, WEBHOOK & AUTO SCHEDULER (SBAC TASK)
 * รองรับครบทั้ง 7 แท็ก: newjob, เสร็จสิ้น, ซื้ออะไหล่, ปัญหา, ตัดสินใจ, Clock in, Clock out
 * จุดเด่นสำหรับ LINE: ส่งรูปภาพก่อนแล้วกดปุ่ม Quick Reply เลือกแท็กได้ทันทีใน 1 คลิก!
 * ============================================================================
 */

// ============================================================================
// 1. LINE WEBHOOK ENTRY POINT (doPost)
// ============================================================================
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return ContentService.createTextOutput('OK');
    }
    const body = JSON.parse(e.postData.contents);
    const events = body.events || [];
    if (!events.length) return ContentService.createTextOutput('OK');

    const settings = getSettingsMap_();
    const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
    if (!channelToken) return ContentService.createTextOutput('OK');

    events.forEach(ev => {
      try {
        if (ev.type === 'message') {
          handleLineMessage_(channelToken, ev);
        } else if (ev.type === 'postback') {
          handleLinePostback_(channelToken, ev);
        }
      } catch (evErr) {
        Logger.log('LINE Event Error: ' + evErr.message + '\n' + evErr.stack);
      }
    });
  } catch (err) {
    Logger.log('doPost LINE Error: ' + err.message);
  }
  return ContentService.createTextOutput('OK');
}

// ============================================================================
// 2. INCOMING MESSAGE HANDLER (IMAGE & TEXT)
// ============================================================================
function handleLineMessage_(channelToken, ev) {
  const replyToken = ev.replyToken;
  const source = ev.source || {};
  const userId = String(source.userId || '');
  const groupId = String(source.groupId || source.roomId || '');
  const chatId = groupId || userId;

  // แสดงแอนิเมชันกำลังพิมพ์ (•••) ในแชทส่วนตัวทันทีเพื่อให้ผู้ใช้รู้ว่าบอทรับคำสั่งแล้ว
  if (userId && !groupId) showLineLoading_(channelToken, userId, 15);

  const senderStaff = findStaffByLineId_(userId);
  const senderName = senderStaff ? senderStaff.name : getLineDisplayName_(channelToken, userId, groupId);
  const cache = CacheService.getScriptCache();

  // --------------------------------------------------------------------------
  // CASE A: ผู้ใช้ส่งรูปภาพ
  // โหมด Hybrid: ถ้าเปิด Gemini OCR (gemini-3.5-flash-lite) จะอ่านแท็ก/เวลา/พิกัดจากภาพอัตโนมัติ
  // หากอ่านเจอแท็ก -> ทำงานทันที! หากไม่เจอแท็ก -> ส่งปุ่ม Quick Reply 7 แท็กให้กดสำรอง
  // --------------------------------------------------------------------------
  if (ev.message.type === 'image') {
    const imgMsgId = String(ev.message.id);
    const photoCacheKey = 'LINE_PHOTO_' + chatId + '_' + userId;
    cache.put(photoCacheKey, imgMsgId, 300); // จำภาพล่าสุดไว้ 5 นาที

    const settings = getSettingsMap_();
    let ocrResult = null;
    let ocrDiag = '';
    if (!isTrue_(settings['GEMINI_OCR_ENABLED'])) {
      ocrDiag = 'ยังไม่ได้ติ๊กเปิด Gemini OCR ในหน้าตั้งค่า';
    } else if (!settings['GEMINI_API_KEY']) {
      ocrDiag = 'ยังไม่ได้ใส่ Gemini API Key';
    } else {
      const resObj = runGeminiOcrOnLinePhoto_(channelToken, imgMsgId, settings);
      if (resObj && resObj.ok) {
        ocrResult = resObj.data;
      } else {
        ocrDiag = (resObj && resObj.error) ? resObj.error : 'ไม่สามารถอ่านภาพได้';
      }
    }

    if (ocrResult && ocrResult.tag && ocrResult.tag !== 'NONE') {
      cache.remove(photoCacheKey);
      const ocrMetaParts = [];
      if (ocrResult.timestamp_text) ocrMetaParts.push('เวลาบนภาพ: ' + ocrResult.timestamp_text);
      if (ocrResult.location_text) ocrMetaParts.push('สถานที่: ' + ocrResult.location_text);
      if (ocrResult.extracted_note) ocrMetaParts.push('ข้อความ: ' + ocrResult.extracted_note);
      const ocrSummary = ocrMetaParts.length ? '[Gemini OCR] ' + ocrMetaParts.join(' | ') : '';

      const tagLower = String(ocrResult.tag).toLowerCase();
      if (tagLower.includes('clock in') || tagLower.includes('clockin')) {
        recordAttendanceFromLine_(channelToken, replyToken, chatId, userId, senderName, 'Clock in', imgMsgId, ocrSummary);
        return;
      }
      if (tagLower.includes('clock out') || tagLower.includes('clockout')) {
        recordAttendanceFromLine_(channelToken, replyToken, chatId, userId, senderName, 'Clock out', imgMsgId, ocrSummary);
        return;
      }
      if (tagLower.includes('newjob') || tagLower.includes('เปิดงานใหม่')) {
        const draftId = 'LNJ_' + Date.now();
        cache.put(draftId, JSON.stringify({
          chatId: chatId,
          userId: userId,
          senderName: senderName,
          photoMsgId: imgMsgId,
          captionText: ocrSummary
        }), 1800);
        const mainTasks = getSheetObjects_(SHEETS.MAIN_TASKS)
          .filter(m => isTrue_(m.is_active))
          .sort((a, b) => Number(a.seq_no) - Number(b.seq_no));
        const flex = buildMainTaskPickerFlex_(draftId, mainTasks, true);
        const msgs = [];
        if (ocrSummary) msgs.push({ type: 'text', text: '✨ Gemini OCR ตรวจพบแท็ก "เปิดงานใหม่"\n' + ocrSummary });
        msgs.push(flex);
        sendLineReply_(channelToken, replyToken, msgs);
        return;
      }

      // แท็ก กำลังทำงาน / เสร็จแล้วคับ / ปิดงาน / เสร็จสิ้น / ซื้ออะไหล่ / ปัญหา / ตัดสินใจ จาก Gemini OCR
      const matchedTag = ['กำลังทำงาน', 'เสร็จแล้วคับ', 'ปิดงาน', 'เสร็จสิ้น', 'ซื้ออะไหล่', 'ปัญหา', 'ตัดสินใจ'].find(t => ocrResult.tag.indexOf(t) > -1);
      if (matchedTag) {
        const draftId = 'LTG_' + Date.now();
        cache.put(draftId, JSON.stringify({
          tag: matchedTag,
          chatId: chatId,
          userId: userId,
          senderName: senderName,
          senderRole: senderStaff ? String(senderStaff.role).toUpperCase() : 'STAFF',
          photoMsgId: imgMsgId,
          note: ocrSummary
        }), 1800);

        const allOpen = getSheetObjects_(SHEETS.SUB_TASKS)
          .filter(t => t.status !== 'เสร็จสิ้น' && t.status !== 'ยกเลิก');
        let candidates = [];
        if (matchedTag === 'ปิดงาน') {
          candidates = allOpen.filter(t => t.status === 'รอตรวจรับ');
          if (candidates.length === 0) candidates = allOpen;
        } else {
          candidates = senderStaff ? allOpen.filter(t => t.assignee === senderStaff.name) : [];
          if (candidates.length === 0) candidates = allOpen;
        }
        candidates = candidates.slice(0, 12);

        if (candidates.length > 0) {
          const flex = buildTaskPickerFlex_(draftId, matchedTag, senderName, candidates, true);
          const msgs = [];
          if (ocrSummary) msgs.push({ type: 'text', text: '✨ Gemini OCR ตรวจพบแท็ก "' + matchedTag + '"\n' + ocrSummary });
          msgs.push(flex);
          sendLineReply_(channelToken, replyToken, msgs);
          return;
        }
      }
    }

    // Fallback: ไม่เปิด OCR หรือไม่พบแท็กบนภาพ -> ส่งปุ่ม Quick Reply 9 แท็ก
    const ocrHint = (ocrResult && (ocrResult.timestamp_text || ocrResult.location_text))
      ? '\n🕒 อ่านจากภาพ: ' + [ocrResult.timestamp_text, ocrResult.location_text].filter(Boolean).join(' • ')
      : '';
    const diagHint = ocrDiag ? '\n⚠️ (OCR: ' + ocrDiag + ')' : '';
    sendLineReply_(channelToken, replyToken, [{
      type: 'text',
      text: '📷 รับรูปภาพจาก ' + senderName + ' แล้วครับ' + ocrHint + diagHint + '\nกรุณากดเลือกแท็กด้านล่าง (หรือพิมพ์ชื่อแท็ก) เพื่อดำเนินการต่อ:',
      quickReply: {
        items: [
          makeQuickReply_('🆕 เปิดงานใหม่', 'เปิดงานใหม่'),
          makeQuickReply_('🔧 กำลังทำงาน', 'กำลังทำงาน'),
          makeQuickReply_('☑️ เสร็จแล้วคับ', 'เสร็จแล้วคับ'),
          makeQuickReply_('🛒 ซื้ออะไหล่', 'ซื้ออะไหล่'),
          makeQuickReply_('🚨 ปัญหา', 'ปัญหา'),
          makeQuickReply_('🤔 ตัดสินใจ', 'ตัดสินใจ'),
          makeQuickReply_('✅ ปิดงาน', 'ปิดงาน'),
          makeQuickReply_('🟢 Clock in', 'Clock in'),
          makeQuickReply_('🔴 Clock out', 'Clock out')
        ]
      }
    }]);
    return;
  }

  if (ev.message.type !== 'text') return;

  const rawText = String(ev.message.text || '').trim();
  const lowerText = rawText.toLowerCase();

  // คำสั่งดู User ID / Group ID
  if (lowerText === '/myid' || lowerText === 'myid') {
    let idMsg = '🆔 ข้อมูล LINE ID ของคุณ:\n';
    if (userId) idMsg += '👤 User ID (ใส่ในหน้าทีมงาน):\n' + userId + '\n';
    if (groupId) idMsg += '\n👥 Group ID (ใส่ในหน้าตั้งค่ากลุ่ม):\n' + groupId;
    sendLineReply_(channelToken, replyToken, [{ type: 'text', text: idMsg.trim() }]);
    return;
  }

  // คำสั่งคู่มือ
  if (lowerText === '/help' || lowerText === 'help' || lowerText === 'คู่มือ') {
    sendLineReply_(channelToken, replyToken, [{
      type: 'text',
      text:
        '🤖 คู่มือใช้งาน LINE OA งานอาคารสถานที่ SBAC\n' +
        '━━━━━━━━━━━━━━━\n' +
        '💡 วิธีใช้ง่ายที่สุด: ส่งรูปถ่ายหน้างานเข้ามา แล้วกดปุ่มแท็กที่เด้งขึ้นด้านล่างได้เลย!\n\n' +
        '📌 แท็กที่รองรับ:\n' +
        '• เปิดงานใหม่ (หรือ newjob) — เปิดงานใหม่จากภาพหน้างาน\n' +
        '• กำลังทำงาน — อัปเดตภาพระหว่างดำเนินการ\n' +
        '• เสร็จแล้วคับ — ทำเสร็จแล้ว พร้อมให้หัวหน้าตรวจรับ\n' +
        '• ซื้ออะไหล่ — ส่งภาพขออนุมัติซื้ออะไหล่\n' +
        '• ปัญหา — แจ้งงานติดปัญหา\n' +
        '• ตัดสินใจ — แจ้งงานรอตัดสินใจ\n' +
        '• ปิดงาน — หัวหน้างานตรวจรับและปิดงานเสร็จสิ้น (100%)\n' +
        '• Clock in — บันทึกเวลาเริ่มเข้างาน\n' +
        '• Clock out — บันทึกเวลาเลิกงาน\n' +
        '• /myid — ดูรหัส LINE User ID / Group ID'
    }]);
    return;
  }

  // ตรวจสอบว่าผู้ใช้อยู่ระหว่างขั้นตอนกรอกข้อความ (Interactive State) หรือไม่
  const stateKey = 'LINE_STATE_' + chatId + '_' + userId;
  const savedStateRaw = cache.get(stateKey);
  if (savedStateRaw && !hasAnyTag_(lowerText)) {
    const state = JSON.parse(savedStateRaw);
    handleLineInteractiveText_(channelToken, replyToken, chatId, userId, senderName, rawText, state, stateKey);
    return;
  }

  // ดึงรูปภาพล่าสุดที่ผู้ใช้เพิ่งส่งมาภายใน 5 นาที (ถ้ามี)
  const photoCacheKey = 'LINE_PHOTO_' + chatId + '_' + userId;
  const recentPhotoMsgId = cache.get(photoCacheKey) || '';

  // --------------------------------------------------------------------------
  // TAG 1 & 2: CLOCK IN / CLOCK OUT
  // --------------------------------------------------------------------------
  if (lowerText.includes('clock in') || lowerText.includes('clockin')) {
    cache.remove(photoCacheKey);
    recordAttendanceFromLine_(channelToken, replyToken, chatId, userId, senderName, 'Clock in', recentPhotoMsgId, rawText);
    return;
  }
  if (lowerText.includes('clock out') || lowerText.includes('clockout')) {
    cache.remove(photoCacheKey);
    recordAttendanceFromLine_(channelToken, replyToken, chatId, userId, senderName, 'Clock out', recentPhotoMsgId, rawText);
    return;
  }

  // --------------------------------------------------------------------------
  // TAG 3: เปิดงานใหม่ / NEWJOB (เลือกงานหลัก หรือเพิ่มงานหลักใหม่)
  // --------------------------------------------------------------------------
  if (lowerText.includes('เปิดงานใหม่') || lowerText.includes('newjob')) {
    cache.remove(photoCacheKey);
    const cleanCaption = rawText.replace(/#?(เปิดงานใหม่|newjob)/gi, '').trim();
    const draftId = 'LNJ_' + Date.now();
    cache.put(draftId, JSON.stringify({
      chatId: chatId,
      userId: userId,
      senderName: senderName,
      photoMsgId: recentPhotoMsgId,
      captionText: cleanCaption
    }), 1800);

    const mainTasks = getSheetObjects_(SHEETS.MAIN_TASKS)
      .filter(m => isTrue_(m.is_active))
      .sort((a, b) => Number(a.seq_no) - Number(b.seq_no));

    const flex = buildMainTaskPickerFlex_(draftId, mainTasks, Boolean(recentPhotoMsgId));
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // --------------------------------------------------------------------------
  // TAG 4–9: กำลังทำงาน / เสร็จแล้วคับ / ซื้ออะไหล่ / ปัญหา / ตัดสินใจ / ปิดงาน
  // --------------------------------------------------------------------------
  let detectedTag = null;
  if (lowerText.includes('กำลังทำงาน')) detectedTag = 'กำลังทำงาน';
  else if (lowerText.includes('เสร็จแล้วคับ') || lowerText.includes('เสร็จแล้วครับ')) detectedTag = 'เสร็จแล้วคับ';
  else if (lowerText.includes('ปิดงาน')) detectedTag = 'ปิดงาน';
  else if (lowerText.includes('เสร็จสิ้น')) detectedTag = 'เสร็จสิ้น';
  else if (lowerText.includes('ซื้ออะไหล่')) detectedTag = 'ซื้ออะไหล่';
  else if (lowerText.includes('ปัญหา')) detectedTag = 'ปัญหา';
  else if (lowerText.includes('ตัดสินใจ')) detectedTag = 'ตัดสินใจ';

  if (detectedTag) {
    cache.remove(photoCacheKey);
    const cleanNote = rawText.replace(new RegExp('#?' + detectedTag, 'gi'), '').trim();
    const draftId = 'LTG_' + Date.now();
    cache.put(draftId, JSON.stringify({
      tag: detectedTag,
      chatId: chatId,
      userId: userId,
      senderName: senderName,
      senderRole: senderStaff ? String(senderStaff.role).toUpperCase() : 'STAFF',
      photoMsgId: recentPhotoMsgId,
      note: cleanNote
    }), 1800);

    const allOpen = getSheetObjects_(SHEETS.SUB_TASKS)
      .filter(t => t.status !== 'เสร็จสิ้น' && t.status !== 'ยกเลิก');
    let candidates = [];
    if (detectedTag === 'ปิดงาน') {
      candidates = allOpen.filter(t => t.status === 'รอตรวจรับ');
      if (candidates.length === 0) candidates = allOpen;
    } else {
      candidates = senderStaff ? allOpen.filter(t => t.assignee === senderStaff.name) : [];
      if (candidates.length === 0) candidates = allOpen;
    }
    candidates = candidates.slice(0, 12);

    if (candidates.length === 0) {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: 'ℹ️ ไม่พบรายการงานที่เปิดอยู่ในระบบขณะนี้' }]);
      return;
    }

    const flex = buildTaskPickerFlex_(draftId, detectedTag, senderName, candidates, Boolean(recentPhotoMsgId));
    sendLineReply_(channelToken, replyToken, [flex]);
  }
}

// ============================================================================
// 3. INTERACTIVE TEXT INPUT (พิมพ์ชื่องานหลักใหม่ / พิมพ์รายละเอียดงานย่อย)
// ============================================================================
function handleLineInteractiveText_(channelToken, replyToken, chatId, userId, senderName, text, state, stateKey) {
  const cache = CacheService.getScriptCache();

  // พิมพ์ชื่องานหลักใหม่
  if (state.step === 'WAIT_NEW_MAIN_TITLE') {
    const allMain = getSheetObjects_(SHEETS.MAIN_TASKS);
    const maxSeq = allMain.reduce((m, x) => Math.max(m, Number(x.seq_no) || 0), 0);
    const seqNo = maxSeq + 1;
    const mainTaskId = 'MT-' + padZero_(allMain.length + 1, 3);
    const folderInfo = createDriveFolderForMainTask_(seqNo, text);
    const now = formatDateTime_(new Date());

    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.MAIN_TASKS).appendRow([
      mainTaskId, seqNo, text, 'งานอาคารสถานที่', folderInfo.id, folderInfo.url, true, now
    ]);

    state.mainTaskId = mainTaskId;
    state.mainTaskPureTitle = text;
    state.mainTaskTitle = seqNo + '. ' + text;
    state.step = 'WAIT_SUBTASK_DESC';
    cache.put(stateKey, JSON.stringify(state), 1800);

    const askFlex = buildAskSubTaskDescFlex_(stateKey, state.mainTaskTitle, true);
    askFlex.quickReply = {
      items: [makeQuickReply_('📋 ใช้ชื่องานเลย', 'ใช้ชื่องานหลักเลย')]
    };
    sendLineReply_(channelToken, replyToken, [askFlex]);
    return;
  }

  // พิมพ์รายละเอียดงานย่อย (หรือกดปุ่ม "ใช้ชื่องานหลักเลย") -> แสดงการ์ดเลือกสถานที่ (10 แห่ง + อื่นๆ)
  if (state.step === 'WAIT_SUBTASK_DESC') {
    const descText = (text === 'ใช้ชื่องานหลักเลย') ? (state.mainTaskPureTitle || state.mainTaskTitle) : text;
    state.description = descText;
    state.step = 'WAIT_LOCATION';
    const draftId = 'LNJL_' + Date.now();
    cache.put(draftId, JSON.stringify(state), 1800);
    cache.remove(stateKey);

    const flex = buildLocationPickerFlex_(draftId, state.mainTaskTitle, descText);
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // พิมพ์สถานที่ "อื่นๆ" (ไม่เพิ่มเป็น Tag ถาวร) -> ไปเลือกกำหนดเสร็จ
  if (state.step === 'WAIT_CUSTOM_LOCATION') {
    state.location = text;
    state.step = 'WAIT_DUE_DATE';
    const draftId = 'LNJD_' + Date.now();
    cache.put(draftId, JSON.stringify(state), 1800);
    cache.remove(stateKey);

    const flex = buildDueDatePickerFlex_(draftId, state.mainTaskTitle, state.description, text);
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // พิมพ์วันที่กำหนดเสร็จเอง (YYYY-MM-DD หรือ DD/MM/YYYY) -> ไปเลือกช่าง
  if (state.step === 'WAIT_CUSTOM_DUE_DATE') {
    state.dueDate = normalizeDateInput_(text);
    state.step = 'WAIT_ASSIGNEE';
    const draftId = 'LNJA_' + Date.now();
    cache.put(draftId, JSON.stringify(state), 1800);
    cache.remove(stateKey);

    const staffList = getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active));
    const flex = buildStaffPickerFlex_(draftId, state.mainTaskTitle, state.description, staffList);
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }
}

// ============================================================================
// 4. POSTBACK HANDLER (เมื่อผู้ใช้กดปุ่มบน Flex Message)
// ============================================================================
function handleLinePostback_(channelToken, ev) {
  const replyToken = ev.replyToken;
  const source = ev.source || {};
  const userId = String(source.userId || '');
  const groupId = String(source.groupId || source.roomId || '');
  const chatId = groupId || userId;
  const data = String((ev.postback && ev.postback.data) || '');
  const parts = data.split('|');
  const action = parts[0];
  const cache = CacheService.getScriptCache();

  // แสดงแอนิเมชันกำลังพิมพ์ (•••) ในแชทส่วนตัวทันทีใน 0.2 วินาที
  if (userId && !groupId) showLineLoading_(channelToken, userId, 15);

  // 4.1 เลือกงานหลักที่มีอยู่แล้ว (เปิดงานใหม่)
  if (action === 'NJ_MT') {
    const draft = JSON.parse(cache.get(parts[1]) || 'null');
    if (!draft) { sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ คำสั่งหมดอายุ กรุณาส่งภาพและกดแท็ก "เปิดงานใหม่" อีกครั้ง' }]); return; }
    const mt = getSheetObjects_(SHEETS.MAIN_TASKS).find(m => m.main_task_id === parts[2]);
    if (!mt) return;

    const stateKey = 'LINE_STATE_' + chatId + '_' + userId;
    cache.put(stateKey, JSON.stringify({
      ...draft,
      mainTaskId: mt.main_task_id,
      mainTaskPureTitle: mt.title,
      mainTaskTitle: mt.seq_no + '. ' + mt.title,
      step: 'WAIT_SUBTASK_DESC'
    }), 1800);

    const askFlex = buildAskSubTaskDescFlex_(stateKey, mt.seq_no + '. ' + mt.title, false);
    askFlex.quickReply = {
      items: [makeQuickReply_('📋 ใช้ชื่องานเลย', 'ใช้ชื่องานหลักเลย')]
    };
    sendLineReply_(channelToken, replyToken, [askFlex]);
    return;
  }

  // 4.1.5 กดปุ่ม "ใช้ชื่องานหลักเป็นรายละเอียดเลย" -> ข้ามไปเลือกสถานที่ทันที
  if (action === 'NJ_USE_TITLE') {
    const stateKey = parts[1];
    const state = JSON.parse(cache.get(stateKey) || 'null');
    if (!state) {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ คำสั่งหมดอายุ กรุณาส่งภาพและกดแท็ก "เปิดงานใหม่" อีกครั้ง' }]);
      return;
    }
    const descText = state.mainTaskPureTitle || state.mainTaskTitle;
    state.description = descText;
    state.step = 'WAIT_LOCATION';
    const draftId = 'LNJL_' + Date.now();
    cache.put(draftId, JSON.stringify(state), 1800);
    cache.remove(stateKey);

    const flex = buildLocationPickerFlex_(draftId, state.mainTaskTitle, descText);
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // 4.2 เพิ่มงานหลักใหม่ (เปิดงานใหม่)
  if (action === 'NJ_NEWMT') {
    const draft = JSON.parse(cache.get(parts[1]) || 'null');
    if (!draft) { sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ คำสั่งหมดอายุ กรุณาส่งภาพและกดแท็ก "เปิดงานใหม่" อีกครั้ง' }]); return; }
    const stateKey = 'LINE_STATE_' + chatId + '_' + userId;
    cache.put(stateKey, JSON.stringify({ ...draft, step: 'WAIT_NEW_MAIN_TITLE' }), 1800);

    sendLineReply_(channelToken, replyToken, [{
      type: 'text',
      text: '➕ กรุณาพิมพ์ชื่องานหลักใหม่ที่ต้องการเพิ่มเข้าระบบ:'
    }]);
    return;
  }

  // 4.2.5 เลือกสถานที่ (10 สถานที่หลัก หรือ อื่นๆ)
  if (action === 'NJ_LOC') {
    const state = JSON.parse(cache.get(parts[1]) || 'null');
    if (!state) { sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ คำสั่งหมดอายุ กรุณาทำรายการใหม่' }]); return; }
    const locChoice = parts[2];

    if (locChoice === 'OTHER') {
      const stateKey = 'LINE_STATE_' + chatId + '_' + userId;
      cache.put(stateKey, JSON.stringify({ ...state, step: 'WAIT_CUSTOM_LOCATION' }), 1800);
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '📍 กรุณาพิมพ์ชื่อสถานที่เพิ่มเติม (จะบันทึกเฉพาะงานนี้ ไม่เพิ่มเป็น Tag ถาวร):' }]);
      return;
    }

    state.location = (locChoice === 'NONE') ? '' : locChoice;
    state.step = 'WAIT_DUE_DATE';
    const draftId = 'LNJD_' + Date.now();
    cache.put(draftId, JSON.stringify(state), 1800);

    const flex = buildDueDatePickerFlex_(draftId, state.mainTaskTitle, state.description, state.location);
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // 4.2.6 เลือกกำหนดเสร็จ (due_date) -> ไปเลือกช่าง
  if (action === 'NJ_DUE') {
    const state = JSON.parse(cache.get(parts[1]) || 'null');
    if (!state) { sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ คำสั่งหมดอายุ กรุณาทำรายการใหม่' }]); return; }
    const dueChoice = parts[2];

    if (dueChoice === 'CUSTOM') {
      const stateKey = 'LINE_STATE_' + chatId + '_' + userId;
      cache.put(stateKey, JSON.stringify({ ...state, step: 'WAIT_CUSTOM_DUE_DATE' }), 1800);
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '📅 กรุณาพิมพ์วันที่กำหนดเสร็จ เช่น 2026-12-15 หรือ 15/12/2026:' }]);
      return;
    }

    let dueStr = '';
    if (dueChoice !== 'NONE') {
      const daysOffset = Number(dueChoice);
      if (!isNaN(daysOffset)) {
        const d = new Date();
        d.setDate(d.getDate() + daysOffset);
        dueStr = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      }
    }
    state.dueDate = dueStr;
    state.step = 'WAIT_ASSIGNEE';
    const draftId = 'LNJA_' + Date.now();
    cache.put(draftId, JSON.stringify(state), 1800);

    const staffList = getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active));
    const flex = buildStaffPickerFlex_(draftId, state.mainTaskTitle, state.description, staffList);
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // 4.3 เลือกช่าง -> สร้างงานย่อย + โหลดภาพเข้าโฟลเดอร์ Drive + แจ้งเตือนช่าง (พร้อมระบบกันกดซ้ำ!)
  if (action === 'NJ_STF') {
    const lockKey = 'LOCK_' + parts[1];
    if (cache.get(lockKey)) {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⏳ รับทราบ กำลังบันทึกงานใหม่อยู่ กรุณาห้ามกดซ้ำครับ' }]);
      return;
    }
    const state = JSON.parse(cache.get(parts[1]) || 'null');
    if (!state) { sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ คำสั่งหมดอายุ กรุณาทำรายการใหม่' }]); return; }
    cache.put(lockKey, '1', 120); // กันกดซ้ำ 2 นาที (ไม่ลบ draft ทันทีจนกว่าจะล็อกไว้)
    cache.remove(parts[1]);

    const staff = parts[2] === 'NONE' ? null : getSheetObjects_(SHEETS.STAFF).find(s => s.staff_id === parts[2]);
    const assigneeName = staff ? staff.name : '';

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
    const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
    const siblings = getSheetObjects_(SHEETS.SUB_TASKS).filter(t => t.main_task_id === state.mainTaskId);
    const subNo = siblings.reduce((m, x) => Math.max(m, Number(x.sub_no) || 0), 0) + 1;
    const taskId = 'T-' + state.mainTaskId.replace('MT-', '') + '-' + padZero_(subNo, 2) + '-' + String(Date.now()).slice(-3);
    const now = formatDateTime_(new Date());

    const folderInfo = ensureMainTaskFolder_(state.mainTaskId);
    let driveFileId = '', driveFileUrl = '';
    if (state.photoMsgId) {
      const saved = saveLinePhotoToDrive_(channelToken, state.photoMsgId, folderInfo.id, taskId + '_หน้างาน');
      if (saved) { driveFileId = saved.id; driveFileUrl = saved.url; }
    }

    subSheet.appendRow([
      taskId, state.mainTaskId, subNo, state.description, assigneeName,
      'ปกติ', 'รอดำเนินการ', 0, state.dueDate || '', 'เปิดงานผ่าน LINE OA',
      now, now, '', 'NONE', false, false, false, 0, driveFileUrl, state.location || ''
    ]);

    if (driveFileId) {
      const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
      logSheet.appendRow([
        'LOG-LN-' + tsCode, taskId, state.mainTaskId, 'ก่อนดำเนินการ', 'รอดำเนินการ',
        'ภาพหน้างานเริ่มต้น (เปิดงานจาก LINE OA)', state.senderName,
        JSON.stringify([driveFileId]), JSON.stringify([driveFileUrl]), now
      ]);
    }

    sendLineReply_(channelToken, replyToken, [{
      type: 'text',
      text:
        '✅ เพิ่มงานใหม่เข้าระบบเรียบร้อยแล้ว!\n' +
        '📂 งานหลัก: ' + state.mainTaskTitle + '\n' +
        '📝 รายการ: ' + subNo + '. ' + state.description + '\n' +
        (state.location ? '📍 สถานที่: ' + state.location + '\n' : '') +
        (state.dueDate ? '📅 กำหนดเสร็จ: ' + state.dueDate + '\n' : '') +
        '👷 ช่างผู้รับผิดชอบ: ' + (assigneeName || 'ยังไม่ระบุ') + '\n' +
        '📁 โฟลเดอร์รูป: ' + folderInfo.url
    }]);

    // แจ้งเตือนงานใหม่ไปยัง LINE ส่วนตัวของช่าง (พร้อมภาพหน้างาน)
    sendNotification_({
      event: '🆕 มอบหมายงานใหม่ (New Job Ticket)',
      mainTaskTitle: state.mainTaskTitle,
      taskDesc: state.description,
      location: state.location || '',
      dueDate: state.dueDate || '',
      assignee: assigneeName || 'ยังไม่ระบุ',
      status: 'รอดำเนินการ',
      priority: 'ปกติ',
      note: 'เปิดงานผ่าน LINE OA',
      updatedBy: state.senderName,
      folderUrl: folderInfo.url,
      photoFileId: driveFileId,
      notifyAssigneeDirect: true
    });
    return;
  }

  // 4.4 เลือกงานสำหรับแท็ก: กำลังทำงาน / เสร็จสิ้น / ตรวจรับ / ซื้ออะไหล่ / ปัญหา / ตัดสินใจ (พร้อมระบบกันกดซ้ำ!)
  if (action === 'TAG_TASK') {
    const lockKey = 'LOCK_' + parts[1];
    if (cache.get(lockKey)) {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⏳ รับทราบ กำลังบันทึกข้อมูลอยู่ กรุณาห้ามกดซ้ำครับ' }]);
      return;
    }
    const draft = JSON.parse(cache.get(parts[1]) || 'null');
    if (!draft) { sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ คำสั่งหมดอายุ กรุณาส่งภาพ/แท็กใหม่อีกครั้ง' }]); return; }
    cache.put(lockKey, '1', 120);
    cache.remove(parts[1]);

    const taskId = parts[2];
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
    const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
    const data = subSheet.getDataRange().getValues();

    let rowIdx = -1, taskRow = null;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(taskId)) { rowIdx = i + 1; taskRow = data[i]; break; }
    }
    if (rowIdx === -1) return;

    const mainTaskId = taskRow[1];
    const folderInfo = ensureMainTaskFolder_(mainTaskId);
    let driveFileId = '', driveFileUrl = '';
    if (draft.photoMsgId) {
      const saved = saveLinePhotoToDrive_(channelToken, draft.photoMsgId, folderInfo.id, taskId + '_' + draft.tag);
      if (saved) { driveFileId = saved.id; driveFileUrl = saved.url; }
    }

    let newStatus = taskRow[6], newProgress = Number(taskRow[7]) || 50, stepType = 'ระหว่างดำเนินการ';
    if (draft.tag === 'กำลังทำงาน') {
      stepType = 'ระหว่างดำเนินการ';
      newStatus = 'กำลังดำเนินการ';
      newProgress = Math.max(Number(taskRow[7]) || 0, 50);
    } else if (draft.tag === 'เสร็จแล้วคับ') {
      stepType = 'หลังดำเนินการ';
      newStatus = 'รอตรวจรับ';
      newProgress = 95;
    } else if (draft.tag === 'ปิดงาน') {
      stepType = 'ตรวจรับงาน';
      newStatus = 'เสร็จสิ้น';
      newProgress = 100;
    } else if (draft.tag === 'เสร็จสิ้น') {
      stepType = 'หลังดำเนินการ';
      newStatus = (draft.senderRole === 'ADMIN') ? 'เสร็จสิ้น' : 'รอตรวจรับ';
      newProgress = (newStatus === 'เสร็จสิ้น') ? 100 : 95;
    } else if (draft.tag === 'ซื้ออะไหล่') {
      stepType = 'ขออนุมัติซื้ออะไหล่';
      newStatus = 'รออะไหล่';
    } else if (draft.tag === 'ปัญหา') {
      stepType = 'แจ้งปัญหา';
      newStatus = 'ติดปัญหา';
    } else if (draft.tag === 'ตัดสินใจ') {
      stepType = 'รอตัดสินใจ';
      newStatus = 'รอตัดสินใจ';
    }

    const now = formatDateTime_(new Date());
    const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
    logSheet.appendRow([
      'LOG-LN-' + tsCode, taskId, mainTaskId, stepType, newStatus,
      draft.note || ('อัปเดตผ่าน LINE OA แท็ก #' + draft.tag),
      draft.senderName,
      JSON.stringify(driveFileId ? [driveFileId] : []),
      JSON.stringify(driveFileUrl ? [driveFileUrl] : []),
      now
    ]);

    subSheet.getRange(rowIdx, 7).setValue(newStatus);
    subSheet.getRange(rowIdx, 8).setValue(newProgress);
    subSheet.getRange(rowIdx, 12).setValue(now);

    sendLineReply_(channelToken, replyToken, [{
      type: 'text',
      text:
        '✅ บันทึกแท็ก "' + draft.tag + '" เรียบร้อยแล้ว\n' +
        '📝 งาน: ' + taskRow[3] + '\n' +
        '📊 สถานะใหม่: ' + newStatus + ' (' + newProgress + '%)\n' +
        (driveFileUrl ? '📷 อัปโหลดภาพลงโฟลเดอร์งานหลักแล้ว\n' : '') +
        '📁 โฟลเดอร์รูป: ' + folderInfo.url
    }]);

    // กรณีแท็ก "ซื้ออะไหล่" -> ส่ง Flex Card ปุ่มอนุมัติเข้ากลุ่มแอดมิน
    const settings = getSettingsMap_();
    const adminGroupId = String(settings['LINE_GROUP_ID'] || '').trim();
    if (draft.tag === 'ซื้ออะไหล่' && adminGroupId) {
      const approvalCard = buildPartsApprovalFlex_(taskId, draft.userId || chatId, folderInfo, taskRow[3], draft.senderName, draft.note, driveFileId);
      sendLinePush_(channelToken, adminGroupId, [approvalCard]);
    } else {
      const isClosedBySupervisor = (draft.tag === 'ปิดงาน' || newStatus === 'เสร็จสิ้น');
      sendNotification_({
        event: isClosedBySupervisor ? '✅ หัวหน้างานตรวจรับและปิดงานเรียบร้อย' : ('อัปเดตผ่าน LINE OA (#' + draft.tag + ')'),
        mainTaskTitle: folderInfo.seqNo + '. ' + folderInfo.title,
        taskDesc: taskRow[3],
        location: taskRow[19] || '',
        dueDate: taskRow[8] || '',
        assignee: taskRow[4] || draft.senderName,
        status: newStatus + ' (' + newProgress + '%)',
        note: draft.note || '-',
        photoCount: driveFileId ? 1 : 0,
        updatedBy: draft.senderName,
        folderUrl: folderInfo.url,
        photoFileId: driveFileId,
        notifyAssigneeDirect: isClosedBySupervisor
      });
    }
    return;
  }

  // 4.5 แอดมินกดอนุมัติ / ไม่อนุมัติซื้ออะไหล่ -> แจ้งกลับ LINE ช่างทันที
  if (action === 'PARTS_OK' || action === 'PARTS_NO') {
    const taskId = parts[1];
    const requesterLineId = parts[2];
    const approved = (action === 'PARTS_OK');
    const approverStaff = findStaffByLineId_(userId);
    const approverName = approverStaff ? approverStaff.name : getLineDisplayName_(channelToken, userId, groupId);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
    const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
    const data = subSheet.getDataRange().getValues();
    let taskDesc = taskId, mainTaskId = '';
    const now = formatDateTime_(new Date());

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(taskId)) {
        taskDesc = data[i][3];
        mainTaskId = data[i][1];
        if (approved) subSheet.getRange(i + 1, 7).setValue('กำลังดำเนินการ');
        subSheet.getRange(i + 1, 12).setValue(now);
        break;
      }
    }

    const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
    logSheet.appendRow([
      'LOG-PA-' + tsCode, taskId, mainTaskId,
      approved ? 'อนุมัติซื้ออะไหล่' : 'ไม่อนุมัติซื้ออะไหล่',
      approved ? 'กำลังดำเนินการ' : 'รอตัดสินใจ',
      (approved ? 'อนุมัติซื้ออะไหล่โดย ' : 'ไม่อนุมัติซื้ออะไหล่โดย ') + approverName,
      approverName, '[]', '[]', now
    ]);

    const resultText = approved
      ? '✅ อนุมัติซื้ออะไหล่แล้ว!\n📝 งาน: ' + taskDesc + '\n👑 อนุมัติโดย: ' + approverName + '\nสามารถดำเนินการสั่งซื้อ/เปลี่ยนอะไหล่ต่อได้เลยครับ'
      : '❌ ไม่อนุมัติคำขอซื้ออะไหล่\n📝 งาน: ' + taskDesc + '\n👑 โดย: ' + approverName + '\nกรุณาติดต่อหัวหน้างานเพิ่มเติม';

    sendLineReply_(channelToken, replyToken, [{ type: 'text', text: resultText }]);
    if (requesterLineId && requesterLineId !== chatId) {
      sendLinePush_(channelToken, requesterLineId, [{ type: 'text', text: resultText }]);
    }
  }
}

// ============================================================================
// 5. CLOCK IN / CLOCK OUT ATTENDANCE
// ============================================================================
function recordAttendanceFromLine_(channelToken, replyToken, chatId, userId, staffName, actionType, photoMsgId, note) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const attSheet = ss.getSheetByName(SHEETS.ATTENDANCE);
  const now = formatDateTime_(new Date());
  const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');

  const folderInfo = createDriveFolderForMainTask_(0, 'ClockIn_ClockOut');
  let driveFileId = '', driveFileUrl = '';
  if (photoMsgId) {
    const saved = saveLinePhotoToDrive_(channelToken, photoMsgId, folderInfo.id, actionType.replace(/\s+/g, '') + '_' + staffName);
    if (saved) { driveFileId = saved.id; driveFileUrl = saved.url; }
  }

  attSheet.appendRow([
    'ATT-' + tsCode, staffName, userId, actionType, driveFileId, driveFileUrl, note, now
  ]);

  const icon = actionType === 'Clock in' ? '🟢' : '🔴';
  const reply = icon + ' บันทึก ' + actionType + ' สำเร็จ\n👷 ชื่อ: ' + staffName + '\n🕒 เวลา: ' + now + (driveFileUrl ? '\n📷 ดูภาพ: ' + driveFileUrl : '');
  sendLineReply_(channelToken, replyToken, [{ type: 'text', text: reply }]);

  const settings = getSettingsMap_();
  const groupId = String(settings['LINE_GROUP_ID'] || '').trim();
  if (groupId && groupId !== chatId) {
    sendLinePush_(channelToken, groupId, [{ type: 'text', text: reply }]);
  }
}

// ============================================================================
// 6. SCHEDULED TRIGGERS (07:30 DAILY SUMMARY & 15-MIN PRE-JOB / DELAY / COMPLETION)
// ============================================================================
function sendDailyScheduleSummary() {
  const settings = getSettingsMap_();
  if (!isTrue_(settings['LINE_ENABLED']) || !settings['LINE_CHANNEL_TOKEN']) return;
  const channelToken = settings['LINE_CHANNEL_TOKEN'];
  const groupId = String(settings['LINE_GROUP_ID'] || '').trim();

  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const openTasks = getSheetObjects_(SHEETS.SUB_TASKS)
    .filter(t => t.status !== 'เสร็จสิ้น' && t.status !== 'ยกเลิก');
  const staffList = getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active));

  // ส่งตารางงานส่วนตัวให้ช่างแต่ละคนที่มี LINE User ID
  staffList.forEach(st => {
    if (!st.line_user_id) return;
    const myTasks = openTasks.filter(t => t.assignee === st.name);
    if (myTasks.length === 0) return;

    let msg = '🌅 ตารางงานประจำวัน (' + today + ')\n👷 ช่าง: ' + st.name + '\n━━━━━━━━━━━━━━━\n';
    myTasks.slice(0, 15).forEach((t, idx) => {
      const sch = t.scheduled_at ? ' [นัด ' + String(t.scheduled_at).slice(0, 16) + ']' : '';
      msg += (idx + 1) + '. [' + t.status + '] ' + t.description + sch + '\n';
    });
    if (myTasks.length > 15) msg += '...และอีก ' + (myTasks.length - 15) + ' รายการ\n';
    msg += '\n💡 ส่งรูปภาพแล้วกดปุ่ม Clock in เมื่อเริ่มงาน และ เสร็จสิ้น เมื่อจบงานครับ';
    sendLinePush_(channelToken, String(st.line_user_id).trim(), [{ type: 'text', text: msg }]);
  });

  // ส่งสรุปภาพรวมเข้ากลุ่มหัวหน้างาน
  if (groupId) {
    const cProg = openTasks.filter(t => t.status === 'กำลังดำเนินการ').length;
    const cRev = openTasks.filter(t => t.status === 'รอตรวจรับ').length;
    const cIss = openTasks.filter(t => t.status === 'ติดปัญหา').length;
    const cParts = openTasks.filter(t => t.status === 'รออะไหล่').length;
    const cDec = openTasks.filter(t => t.status === 'รอตัดสินใจ').length;
    const cUnassigned = openTasks.filter(t => !t.assignee).length;

    const summary =
      '📊 สรุปงานอาคารสถานที่ประจำวัน (' + today + ')\n' +
      '━━━━━━━━━━━━━━━\n' +
      '📌 งานค้างทั้งหมด: ' + openTasks.length + ' รายการ\n' +
      '🔵 กำลังดำเนินการ: ' + cProg + '\n' +
      '🟠 รออะไหล่: ' + cParts + ' | 🟣 รอตัดสินใจ: ' + cDec + '\n' +
      '🟡 รอหัวหน้าตรวจรับ: ' + cRev + '\n' +
      '🔴 ติดปัญหา: ' + cIss + '\n' +
      '👤 ยังไม่มอบหมายช่าง: ' + cUnassigned;
    sendLinePush_(channelToken, groupId, [{ type: 'text', text: summary }]);
  }
}

function runPeriodicTaskAlerts() {
  const settings = getSettingsMap_();
  if (!isTrue_(settings['LINE_ENABLED']) || !settings['LINE_CHANNEL_TOKEN']) return;
  const channelToken = settings['LINE_CHANNEL_TOKEN'];
  const groupId = String(settings['LINE_GROUP_ID'] || '').trim();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const data = subSheet.getDataRange().getValues();
  if (data.length <= 1) return;

  const staffMap = {};
  getSheetObjects_(SHEETS.STAFF).forEach(s => {
    if (s.line_user_id) staffMap[s.name] = String(s.line_user_id).trim();
  });
  const mainMap = {};
  getSheetObjects_(SHEETS.MAIN_TASKS).forEach(m => mainMap[m.main_task_id] = m);

  const now = new Date();
  const nowHour = now.getHours();

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const status = row[6];
    if (status === 'เสร็จสิ้น' || status === 'ยกเลิก') continue;

    const taskDesc = row[3];
    const assignee = row[4];
    const remarks = row[9];
    const scheduledRaw = row[12];
    const leadType = String(row[13] || 'NONE');
    const notifiedPre = isTrue_(row[14]);
    const notifiedDelay = isTrue_(row[15]);
    const notifiedComp = isTrue_(row[16]);
    const mt = mainMap[row[1]];
    const mtTitle = mt ? (mt.seq_no + '. ' + mt.title) : row[1];
    const techLineId = assignee ? staffMap[assignee] : '';

    if (!scheduledRaw) continue;
    const schedDate = new Date(String(scheduledRaw).replace(' ', 'T'));
    if (isNaN(schedDate.getTime())) continue;

    const diffMins = (schedDate.getTime() - now.getTime()) / 60000;

    // A) แจ้งเตือนงานล่วงหน้า (Pre-Job Reminder)
    if (!notifiedPre && leadType !== 'NONE') {
      let shouldNotify = false;
      if (leadType === '1_HOUR' && diffMins <= 60 && diffMins > 0) shouldNotify = true;
      else if (leadType === '1_DAY' && diffMins <= 1440 && diffMins > 0) shouldNotify = true;
      else if (leadType === 'EVENING_BEFORE') {
        const tomorrow = new Date(now);
        tomorrow.setDate(tomorrow.getDate() + 1);
        if (schedDate.toDateString() === tomorrow.toDateString() && nowHour >= 17 && nowHour <= 19) shouldNotify = true;
      }

      if (shouldNotify) {
        const preMsg =
          '🔔 แจ้งเตือนงานล่วงหน้า (Pre-Job Reminder)\n' +
          '━━━━━━━━━━━━━━━\n' +
          '📂 งานหลัก: ' + mtTitle + '\n' +
          '📝 รายการ: ' + taskDesc + '\n' +
          '👷 ผู้รับผิดชอบ: ' + (assignee || 'ยังไม่ระบุ') + '\n' +
          '⏰ เวลานัดหมาย: ' + String(scheduledRaw) + '\n' +
          (remarks ? '💬 หมายเหตุ: ' + remarks + '\n' : '') +
          (mt && mt.drive_folder_url ? '📁 โฟลเดอร์รูป: ' + mt.drive_folder_url : '');

        if (techLineId) sendLinePush_(channelToken, techLineId, [{ type: 'text', text: preMsg }]);
        if (groupId && groupId !== techLineId) sendLinePush_(channelToken, groupId, [{ type: 'text', text: preMsg }]);
        subSheet.getRange(i + 1, 15).setValue(true);
      }
    }

    // B) แจ้งเตือนงานล่าช้า (Delay Alert: เลยเวลานัดเกิน 15 นาที แต่ยังไม่เริ่มทำ)
    if (!notifiedDelay && status === 'รอดำเนินการ' && diffMins <= -15) {
      const delayMsg =
        '⚠️ แจ้งเตือนงานล่าช้า (Delay Alert)\n' +
        '📝 งาน: ' + taskDesc + '\n' +
        '👷 ช่าง: ' + (assignee || 'ยังไม่ระบุ') + '\n' +
        '⏰ เลยเวลานัดหมาย (' + String(scheduledRaw) + ') เกิน 15 นาทีแล้วยังไม่เริ่มดำเนินการ';
      if (groupId) sendLinePush_(channelToken, groupId, [{ type: 'text', text: delayMsg }]);
      subSheet.getRange(i + 1, 16).setValue(true);
    }

    // C) แจ้งเตือนปิดงานและอัปโหลดหลักฐาน (Job Completion Reminder: เลยเวลานัดเกิน 4 ชม.)
    if (!notifiedComp && diffMins <= -240) {
      const compMsg =
        '📷 เตือนปิดงานและส่งภาพหลักฐาน (Job Completion Reminder)\n' +
        '📝 งาน: ' + taskDesc + '\n' +
        '👷 ช่าง: ' + (assignee || 'ยังไม่ระบุ') + '\n' +
        'หากดำเนินการเสร็จแล้ว กรุณาส่งภาพถ่ายหลังทำเข้ามาใน LINE นี้แล้วกดปุ่ม "เสร็จสิ้น" ครับ';
      if (techLineId) sendLinePush_(channelToken, techLineId, [{ type: 'text', text: compMsg }]);
      else if (groupId) sendLinePush_(channelToken, groupId, [{ type: 'text', text: compMsg }]);
      subSheet.getRange(i + 1, 17).setValue(true);
    }
  }
}

// ============================================================================
// 7. ADMIN SETUP RPCs (SET LINE WEBHOOK & AUTO TRIGGERS)
// ============================================================================
function setLineWebhook(token, webAppUrl) {
  requireAuth_(token, true);
  const settings = getSettingsMap_();
  const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  const url = String(webAppUrl || settings['WEB_APP_URL'] || '').trim();
  if (!channelToken) throw new Error('กรุณากรอก LINE Channel Access Token และกดบันทึกก่อน');
  if (!url || !url.startsWith('https://')) throw new Error('กรุณาระบุ Web App URL (https://script.google.com/...)');

  setSettingValue_('WEB_APP_URL', url);
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/channel/webhook/endpoint', {
    method: 'put',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + channelToken },
    muteHttpExceptions: true,
    payload: JSON.stringify({ endpoint: url })
  });
  const code = res.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error('ตั้งค่า LINE Webhook ไม่สำเร็จ (' + code + '): ' + res.getContentText());
  }
  return { success: true, message: 'เชื่อมต่อ LINE OA Webhook สำเร็จ! (อย่าลืมเปิด "Use webhook" ใน LINE Developers Console ด้วยนะครับ)' };
}

function setupAutoTriggers(token) {
  requireAuth_(token, true);
  ScriptApp.getProjectTriggers().forEach(tr => {
    const fn = tr.getHandlerFunction();
    if (fn === 'sendDailyScheduleSummary' || fn === 'runPeriodicTaskAlerts') {
      ScriptApp.deleteTrigger(tr);
    }
  });

  ScriptApp.newTrigger('sendDailyScheduleSummary').timeBased().everyDays(1).atHour(7).nearMinute(30).create();
  ScriptApp.newTrigger('runPeriodicTaskAlerts').timeBased().everyMinutes(15).create();
  return { success: true, message: 'ตั้งเวลาแจ้งเตือนอัตโนมัติ (07:30 น. และทุก 15 นาที) เรียบร้อยแล้ว!' };
}

// ============================================================================
// 8. FLEX MESSAGE BUILDERS (ปุ่มกดสวยงามบน LINE OA)
// ============================================================================
function makeQuickReply_(label, text) {
  return {
    type: 'action',
    action: { type: 'message', label: truncateStr_(label, 19), text: text }
  };
}

function buildAskSubTaskDescFlex_(stateKey, mainTaskTitle, isNewlyCreated) {
  return {
    type: 'flex',
    altText: 'กรุณาพิมพ์รายละเอียดงานย่อย หรือกดปุ่มใช้ชื่องานหลักเลย',
    contents: {
      type: 'bubble',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#1e3a8a',
        contents: [
          { type: 'text', text: isNewlyCreated ? '✅ สร้างงานหลักใหม่แล้ว' : '📂 เลือกงานหลักเรียบร้อย', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: truncateStr_(mainTaskTitle, 40), color: '#bfdbfe', size: 'xs', margin: 'xs', wrap: true }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'sm',
        contents: [
          { type: 'text', text: '📝 ขั้นตอนถัดไป: กรุณาพิมพ์รายละเอียดงานย่อย / อาการเบื้องต้น ส่งเข้ามาในแชทนี้ได้เลยครับ', size: 'sm', wrap: true, color: '#1e293b' },
          { type: 'text', text: 'หรือหากชื่องานหลักและรายละเอียดเหมือนกัน กดปุ่มด้านล่างได้เลยโดยไม่ต้องพิมพ์:', size: 'xs', wrap: true, color: '#64748b' }
        ]
      },
      footer: {
        type: 'box',
        layout: 'vertical',
        contents: [
          {
            type: 'button',
            style: 'primary',
            color: '#2563eb',
            height: 'sm',
            action: {
              type: 'postback',
              label: '📋 ใช้ชื่องานหลักเป็นรายละเอียดเลย',
              data: 'NJ_USE_TITLE|' + stateKey
            }
          }
        ]
      }
    }
  };
}

function buildMainTaskPickerFlex_(draftId, mainTasks, hasPhoto) {
  // แบ่งเป็นกลุ่มละ 10 ข้อใน Carousel เพื่อไม่ให้ Bubble ยาวเกินไป
  const bubbles = [];
  const chunkSize = 10;
  for (let i = 0; i < mainTasks.length; i += chunkSize) {
    const chunk = mainTasks.slice(i, i + chunkSize);
    const buttons = chunk.map(m => ({
      type: 'button',
      style: 'secondary',
      height: 'sm',
      margin: 'xs',
      action: {
        type: 'postback',
        label: truncateStr_(m.seq_no + '. ' + m.title, 36),
        data: 'NJ_MT|' + draftId + '|' + m.main_task_id
      }
    }));

    if (i + chunkSize >= mainTasks.length) {
      buttons.push({
        type: 'button',
        style: 'primary',
        color: '#059669',
        height: 'sm',
        margin: 'sm',
        action: {
          type: 'postback',
          label: '➕ ไม่มีในรายการ (เพิ่มงานหลักใหม่)',
          data: 'NJ_NEWMT|' + draftId
        }
      });
    }

    bubbles.push({
      type: 'bubble',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#1e3a8a',
        contents: [
          { type: 'text', text: '🆕 เปิดงานใหม่ (newjob)', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: (hasPhoto ? '📷 รับภาพหน้างานแล้ว • ' : '') + 'เลือกงานหลัก (หน้า ' + (bubbles.length + 1) + ')', color: '#bfdbfe', size: 'xs', margin: 'xs' }
        ]
      },
      body: { type: 'box', layout: 'vertical', spacing: 'xs', contents: buttons }
    });
  }

  return {
    type: 'flex',
    altText: 'เลือกงานหลักสำหรับเปิดงานใหม่ (newjob)',
    contents: bubbles.length === 1 ? bubbles[0] : { type: 'carousel', contents: bubbles.slice(0, 10) }
  };
}

function buildLocationPickerFlex_(draftId, mainTaskTitle, desc) {
  const buttons = PRESET_LOCATIONS.map(loc => ({
    type: 'button',
    style: 'secondary',
    height: 'sm',
    margin: 'xs',
    action: {
      type: 'postback',
      label: '📍 ' + truncateStr_(loc, 34),
      data: 'NJ_LOC|' + draftId + '|' + loc
    }
  }));
  buttons.push({
    type: 'button',
    style: 'primary',
    color: '#0284c7',
    height: 'sm',
    margin: 'sm',
    action: { type: 'postback', label: '✏️ อื่นๆ (พิมพ์ระบุเอง)', data: 'NJ_LOC|' + draftId + '|OTHER' }
  });
  buttons.push({
    type: 'button',
    style: 'link',
    height: 'sm',
    action: { type: 'postback', label: '⏭️ ข้าม / ไม่ระบุสถานที่', data: 'NJ_LOC|' + draftId + '|NONE' }
  });

  return {
    type: 'flex',
    altText: 'เลือกสถานที่ของงาน',
    contents: {
      type: 'bubble',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#0369a1',
        contents: [
          { type: 'text', text: '📍 เลือกสถานที่ของงาน', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: truncateStr_(desc, 40), color: '#bae6fd', size: 'xs', margin: 'xs' }
        ]
      },
      body: { type: 'box', layout: 'vertical', spacing: 'xs', contents: buttons }
    }
  };
}

function buildDueDatePickerFlex_(draftId, mainTaskTitle, desc, location) {
  const buttons = [
    { type: 'button', style: 'secondary', height: 'sm', margin: 'xs', action: { type: 'postback', label: '🔥 วันนี้', data: 'NJ_DUE|' + draftId + '|0' } },
    { type: 'button', style: 'secondary', height: 'sm', margin: 'xs', action: { type: 'postback', label: '📅 พรุ่งนี้ (+1 วัน)', data: 'NJ_DUE|' + draftId + '|1' } },
    { type: 'button', style: 'secondary', height: 'sm', margin: 'xs', action: { type: 'postback', label: '📅 ภายใน 3 วัน', data: 'NJ_DUE|' + draftId + '|3' } },
    { type: 'button', style: 'secondary', height: 'sm', margin: 'xs', action: { type: 'postback', label: '📅 ภายใน 7 วัน', data: 'NJ_DUE|' + draftId + '|7' } },
    { type: 'button', style: 'primary', color: '#4f46e5', height: 'sm', margin: 'sm', action: { type: 'postback', label: '✏️ พิมพ์วันที่เอง (YYYY-MM-DD)', data: 'NJ_DUE|' + draftId + '|CUSTOM' } },
    { type: 'button', style: 'link', height: 'sm', action: { type: 'postback', label: '⏭️ ไม่ระบุกำหนดเสร็จ', data: 'NJ_DUE|' + draftId + '|NONE' } }
  ];

  return {
    type: 'flex',
    altText: 'เลือกกำหนดเสร็จของงาน',
    contents: {
      type: 'bubble',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#4338ca',
        contents: [
          { type: 'text', text: '📅 กำหนดเสร็จของงาน', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: (location ? '📍 ' + location + ' • ' : '') + truncateStr_(desc, 30), color: '#e0e7ff', size: 'xs', margin: 'xs' }
        ]
      },
      body: { type: 'box', layout: 'vertical', spacing: 'xs', contents: buttons }
    }
  };
}

function normalizeDateInput_(raw) {
  const s = String(raw || '').trim();
  const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (iso) return iso[1] + '-' + padZero_(iso[2], 2) + '-' + padZero_(iso[3], 2);
  const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (dmy) {
    let yr = Number(dmy[3]);
    if (yr > 2400) yr -= 543; // แปลง พ.ศ. เป็น ค.ศ.
    return yr + '-' + padZero_(dmy[2], 2) + '-' + padZero_(dmy[1], 2);
  }
  return s;
}

function buildStaffPickerFlex_(draftId, mainTaskTitle, desc, staffList) {
  const buttons = staffList.slice(0, 12).map(s => ({
    type: 'button',
    style: 'secondary',
    height: 'sm',
    margin: 'xs',
    action: {
      type: 'postback',
      label: '👷 ' + truncateStr_(s.name, 34),
      data: 'NJ_STF|' + draftId + '|' + s.staff_id
    }
  }));
  buttons.push({
    type: 'button',
    style: 'link',
    height: 'sm',
    action: { type: 'postback', label: '⏳ ยังไม่ระบุช่าง', data: 'NJ_STF|' + draftId + '|NONE' }
  });

  return {
    type: 'flex',
    altText: 'เลือกช่างผู้รับผิดชอบ',
    contents: {
      type: 'bubble',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#0f766e',
        contents: [
          { type: 'text', text: '👷 เลือกช่างผู้รับผิดชอบ', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: truncateStr_(mainTaskTitle, 40), color: '#ccfbf1', size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'xs',
        contents: [
          { type: 'text', text: '📝 ' + truncateStr_(desc, 120), wrap: true, size: 'sm', margin: 'none', color: '#334155' },
          { type: 'separator', margin: 'md' },
          ...buttons
        ]
      }
    }
  };
}

function buildTaskPickerFlex_(draftId, tag, senderName, tasks, hasPhoto) {
  const buttons = tasks.slice(0, 12).map(t => ({
    type: 'button',
    style: 'secondary',
    height: 'sm',
    margin: 'xs',
    action: {
      type: 'postback',
      label: truncateStr_('[' + t.status + '] ' + t.description, 38),
      data: 'TAG_TASK|' + draftId + '|' + t.task_id
    }
  }));

  return {
    type: 'flex',
    altText: 'เลือกรายการงานสำหรับแท็ก ' + tag,
    contents: {
      type: 'bubble',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#4338ca',
        contents: [
          { type: 'text', text: '📌 แท็ก "' + tag + '"', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: 'โดย ' + senderName + (hasPhoto ? ' • 📷 แนบภาพแล้ว' : ''), color: '#e0e7ff', size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'xs',
        contents: [
          { type: 'text', text: 'กรุณาเลือกรายการงานที่ต้องการอัปเดต:', size: 'xs', color: '#64748b' },
          ...buttons
        ]
      }
    }
  };
}

function buildPartsApprovalFlex_(taskId, requesterLineId, folderInfo, taskDesc, senderName, note, driveFileId) {
  const bodyContents = [
    { type: 'text', text: '📂 ' + folderInfo.seqNo + '. ' + folderInfo.title, weight: 'bold', size: 'sm', wrap: true },
    { type: 'text', text: '📝 ' + taskDesc, size: 'sm', wrap: true, margin: 'xs', color: '#334155' },
    { type: 'text', text: '👷 ผู้ขอ: ' + senderName, size: 'xs', margin: 'sm', color: '#64748b' },
    { type: 'text', text: '💬 รายละเอียด: ' + (note || 'ดูตามภาพแนบ'), size: 'xs', wrap: true, color: '#64748b' }
  ];

  const bubble = {
    type: 'bubble',
    header: {
      type: 'box',
      layout: 'vertical',
      backgroundColor: '#ea580c',
      contents: [
        { type: 'text', text: '🛒 ขออนุมัติซื้ออะไหล่', color: '#ffffff', weight: 'bold', size: 'md' }
      ]
    },
    body: { type: 'box', layout: 'vertical', contents: bodyContents },
    footer: {
      type: 'box',
      layout: 'horizontal',
      spacing: 'sm',
      contents: [
        {
          type: 'button',
          style: 'primary',
          color: '#059669',
          height: 'sm',
          action: { type: 'postback', label: '✅ อนุมัติ', data: 'PARTS_OK|' + taskId + '|' + requesterLineId }
        },
        {
          type: 'button',
          style: 'primary',
          color: '#e11d48',
          height: 'sm',
          action: { type: 'postback', label: '❌ ไม่อนุมัติ', data: 'PARTS_NO|' + taskId + '|' + requesterLineId }
        }
      ]
    }
  };

  if (driveFileId) {
    bubble.hero = {
      type: 'image',
      url: 'https://drive.google.com/thumbnail?id=' + driveFileId + '&sz=w1000',
      size: 'full',
      aspectRatio: '16:9',
      aspectMode: 'cover',
      action: { type: 'uri', uri: folderInfo.url }
    };
  }

  return {
    type: 'flex',
    altText: 'ขออนุมัติซื้ออะไหล่: ' + taskDesc,
    contents: bubble
  };
}

// ============================================================================
// 9. LINE MESSAGING API LOW-LEVEL HELPERS
// ============================================================================
function sendLineReply_(channelToken, replyToken, messages) {
  if (!replyToken) return;
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + channelToken },
    muteHttpExceptions: true,
    payload: JSON.stringify({ replyToken: replyToken, messages: messages.slice(0, 5) })
  });
  if (res.getResponseCode() < 200 || res.getResponseCode() >= 300) {
    Logger.log('LINE Reply Error (' + res.getResponseCode() + '): ' + res.getContentText());
  }
}

function sendLinePush_(channelToken, toId, messages) {
  if (!toId) return;
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + channelToken },
    muteHttpExceptions: true,
    payload: JSON.stringify({ to: String(toId).trim(), messages: messages.slice(0, 5) })
  });
  const code = res.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error('LINE Push Error (' + code + '): ' + res.getContentText());
  }
}

function saveLinePhotoToDrive_(channelToken, messageId, driveFolderId, prefixName) {
  try {
    const res = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/message/' + encodeURIComponent(messageId) + '/content', {
      headers: { Authorization: 'Bearer ' + channelToken },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) return null;

    const blob = res.getBlob();
    const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
    const cleanPrefix = String(prefixName || 'LINE').replace(/[^\u0E00-\u0E7Fa-zA-Z0-9_-]/g, '');
    blob.setName(cleanPrefix + '_' + tsCode + '.jpg');

    const folder = DriveApp.getFolderById(driveFolderId);
    const file = folder.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    return { id: file.getId(), url: file.getUrl() };
  } catch (err) {
    Logger.log('saveLinePhotoToDrive_ error: ' + err.message);
    return null;
  }
}

function getLineDisplayName_(channelToken, userId, groupId) {
  try {
    if (!userId) return 'ผู้ใช้ LINE';
    const url = groupId
      ? 'https://api.line.me/v2/bot/group/' + groupId + '/member/' + userId
      : 'https://api.line.me/v2/bot/profile/' + userId;
    const res = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + channelToken },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() === 200) {
      const json = JSON.parse(res.getContentText());
      if (json.displayName) return json.displayName;
    }
  } catch (e) {}
  return 'ผู้ใช้ LINE';
}

function findStaffByLineId_(lineUserId) {
  if (!lineUserId) return null;
  const list = getSheetObjects_(SHEETS.STAFF);
  return list.find(s => String(s.line_user_id || '').trim() === String(lineUserId).trim()) || null;
}

function showLineLoading_(channelToken, userId, seconds) {
  try {
    UrlFetchApp.fetch('https://api.line.me/v2/bot/chat/loading/start', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + channelToken },
      muteHttpExceptions: true,
      payload: JSON.stringify({ chatId: String(userId), loadingSeconds: seconds || 15 })
    });
  } catch (e) {}
}

function hasAnyTag_(lowerText) {
  return ['เปิดงานใหม่', 'newjob', 'กำลังทำงาน', 'เสร็จแล้วคับ', 'เสร็จแล้วครับ', 'ปิดงาน', 'เสร็จสิ้น', 'ซื้ออะไหล่', 'ปัญหา', 'ตัดสินใจ', 'clock in', 'clock out', 'clockin', 'clockout']
    .some(tag => lowerText.includes(tag));
}

function truncateStr_(str, maxLen) {
  const s = String(str || '');
  return s.length > maxLen ? s.slice(0, maxLen - 1) + '…' : s;
}

// ============================================================================
// 10. GEMINI OCR ENGINE (gemini-3.5-flash-lite + Auto Fallback)
// อ่านแท็กทั้ง 7 รูปแบบ, วัน-เวลา, พิกัดสถานที่ และรายละเอียดอะไหล่จากภาพ Timemark / Timestamp
// ============================================================================
function runGeminiOcrOnLinePhoto_(channelToken, messageId, settings) {
  try {
    const apiKey = String(settings['GEMINI_API_KEY'] || '').trim();
    const configuredModel = String(settings['GEMINI_MODEL'] || 'gemini-3.5-flash-lite').trim();
    if (!apiKey) return { ok: false, error: 'ไม่มี API Key' };

    // 1) ดึงไฟล์ภาพจาก LINE Messaging API
    const imgRes = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/message/' + encodeURIComponent(messageId) + '/content', {
      headers: { Authorization: 'Bearer ' + channelToken },
      muteHttpExceptions: true
    });
    if (imgRes.getResponseCode() !== 200) {
      return { ok: false, error: 'โหลดภาพจาก LINE ไม่สำเร็จ (HTTP ' + imgRes.getResponseCode() + ')' };
    }

    const blob = imgRes.getBlob();
    const mimeType = blob.getContentType() || 'image/jpeg';
    const base64Data = Utilities.base64Encode(blob.getBytes());

    // 2) ลำดับโมเดล (ลองโมเดลที่ตั้งค่าไว้ก่อน หาก API คืน 404 ให้สลับไปโมเดลสำรองอัตโนมัติ)
    const candidateModels = Array.from(new Set([
      configuredModel,
      'gemini-3.5-flash-lite',
      'gemini-3.1-flash-lite',
      'gemini-2.5-flash-lite',
      'gemini-2.5-flash'
    ].filter(Boolean)));

    const prompt =
      'คุณคือระบบ OCR สำหรับภาพถ่ายหน้างานจากแอป Timemark / Timestamp Camera ' +
      'จงอ่านข้อความทั้งหมดบนภาพ โดยเฉพาะกรอบแท็ก/หมายเหตุมุมซ้ายล่าง และลายน้ำวันเวลา/สถานที่ ' +
      'แล้วคืนค่าเป็น JSON เท่านั้นตามโครงสร้างนี้:\n' +
      '{\n' +
      '  "tag": "เลือก 1 ค่าจาก [เปิดงานใหม่, newjob, กำลังทำงาน, เสร็จแล้วคับ, ซื้ออะไหล่, ปัญหา, ตัดสินใจ, ปิดงาน, เสร็จสิ้น, Clock in, Clock out, NONE] โดยดูจากคำที่ปรากฏบนภาพหรือในกรอบหมายเหตุ (ไม่สนใจตัวพิมพ์เล็กใหญ่และเครื่องหมาย #)",\n' +
      '  "timestamp_text": "วันและเวลาที่ปรากฏบนลายน้ำ Timestamp (ถ้าไม่มีให้ใส่ค่าว่าง)",\n' +
      '  "location_text": "สถานที่หรือพิกัดที่ปรากฏบนภาพ (ถ้าไม่มีให้ใส่ค่าว่าง)",\n' +
      '  "extracted_note": "ข้อความอื่น ๆ รายการอะไหล่ ราคา หรือหมายเหตุเพิ่มเติมที่อ่านได้จากภาพ (ถ้าไม่มีให้ใส่ค่าว่าง)"\n' +
      '}';

    const payloadObj = {
      contents: [{
        parts: [
          { text: prompt },
          { inline_data: { mime_type: mimeType, data: base64Data } }
        ]
      }],
      generationConfig: {
        temperature: 0.1,
        responseMimeType: 'application/json'
      }
    };

    let lastError = '';
    for (let i = 0; i < candidateModels.length; i++) {
      const model = candidateModels[i];
      const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent?key=' + encodeURIComponent(apiKey);
      const res = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        muteHttpExceptions: true,
        payload: JSON.stringify(payloadObj)
      });

      const code = res.getResponseCode();
      if (code >= 200 && code < 300) {
        const json = JSON.parse(res.getContentText());
        const textOut = json.candidates && json.candidates[0] && json.candidates[0].content &&
          json.candidates[0].content.parts && json.candidates[0].content.parts[0] &&
          json.candidates[0].content.parts[0].text;
        if (!textOut) {
          lastError = 'โมเดล ' + model + ' ไม่ส่งข้อความกลับมา';
          continue;
        }
        const cleaned = String(textOut).replace(/```json|```/gi, '').trim();
        return { ok: true, data: JSON.parse(cleaned), modelUsed: model };
      }

      Logger.log('Gemini OCR Error [' + model + '] HTTP ' + code + ': ' + res.getContentText());
      lastError = model + ' (HTTP ' + code + ')';
      // ถ้าเป็น 404 (ไม่พบชื่อโมเดลนี้ใน API) ให้ลองโมเดลถัดไปทันที ถ้าเป็น 400/403/429 อื่นๆ ก็หยุดหรือแจ้ง
      if (code !== 404) break;
    }

    return { ok: false, error: lastError || 'เชื่อมต่อ Gemini ไม่สำเร็จ' };
  } catch (err) {
    Logger.log('runGeminiOcrOnLinePhoto_ error: ' + err.message);
    return { ok: false, error: err.message };
  }
}
