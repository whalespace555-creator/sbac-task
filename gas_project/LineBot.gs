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
    // รองรับคำขอจากหน้า LIFF Photo Stamp (GitHub Pages -> Apps Script /exec)
    if (body && body.psAction) {
      return handlePhotoStampPost_(body);
    }
    // รองรับคำขอจากสะพานเชื่อม TECH-STOCK (Bridge API v4.1.0)
    if (body && body.bridgeAction && typeof BridgeService_handleIncomingPost_ === 'function') {
      return BridgeService_handleIncomingPost_(body);
    }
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
        } else if (ev.type === 'follow') {
          const fUserId = String((ev.source && ev.source.userId) || '').trim();
          if (fUserId) {
            const fStaff = findStaffByLineId_(fUserId);
            if (fStaff && isTrue_(fStaff.is_active)) {
              syncUserRichMenu_(fUserId, String(fStaff.role || 'STAFF').toUpperCase());
            }
          }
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

  const cache = CacheService.getScriptCache();
  // เรียก showLineLoading_ เฉพาะงานหนัก (เช่น ส่งรูปอ่าน OCR หรือขั้นตอนบันทึกงาน) ส่วนคำสั่งเมนูค้นหางานไวให้ตอบกลับทันทีโดยไม่บล็อกรอ 300ms!
  let needLoading = true;
  if (ev.message && ev.message.type === 'text') {
    const qLower = String(ev.message.text || '').trim().toLowerCase();
    const isFastCmd = (
      qLower === '/myid' || qLower === 'myid' || qLower === 'เมนู' || qLower === 'menu' ||
      qLower === 'งานของฉัน' || qLower === 'งานฉัน' || qLower === 'งานด่วน' ||
      qLower === 'เกินกำหนด' || qLower === 'งานเกินกำหนด' ||
      qLower === 'รอตรวจรับ' || qLower === 'งานรอตรวจรับ' || qLower === 'งานติดขัด' ||
      qLower === 'ค้างตรวจ' || qLower === 'รออนุมัติ' || qLower === 'รอดำเนินการ' ||
      qLower === 'งานรอตรวจ' || qLower === 'รอโอน' || qLower === 'รายการค้าง' ||
      qLower === 'redflag' || qLower === 'โครงการ'
    );
    if (isFastCmd && !cache.get('LINE_STATE_' + chatId + '_' + userId)) {
      needLoading = false;
    }
  }
  if (needLoading && userId && !groupId) showLineLoading_(channelToken, userId, 15);

  const senderStaff = findStaffByLineId_(userId);
  const senderName = senderStaff ? senderStaff.name : getLineDisplayName_(channelToken, userId, groupId);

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

    const photoMetaKey = 'LINE_PHOTO_META_' + chatId + '_' + userId;
    const detectedJobCode = (ocrResult && ocrResult.job_code) ? normalizeJobCode_(ocrResult.job_code) : '';
    const ocrMetaParts = [];
    if (detectedJobCode) ocrMetaParts.push('รหัสงาน: ' + detectedJobCode);
    if (ocrResult && ocrResult.timestamp_text) ocrMetaParts.push('เวลาบนภาพ: ' + ocrResult.timestamp_text);
    if (ocrResult && ocrResult.location_text) ocrMetaParts.push('สถานที่: ' + ocrResult.location_text);
    if (ocrResult && ocrResult.extracted_note) ocrMetaParts.push('ข้อความ: ' + ocrResult.extracted_note);
    const ocrSummary = ocrMetaParts.length ? '[Gemini OCR] ' + ocrMetaParts.join(' | ') : '';

    if (detectedJobCode || ocrSummary) {
      cache.put(photoMetaKey, JSON.stringify({ jobCode: detectedJobCode, ocrSummary: ocrSummary }), 300);
    }

    if (ocrResult && ocrResult.tag && ocrResult.tag !== 'NONE') {
      cache.remove(photoCacheKey);
      cache.remove(photoMetaKey);

      const ocrCmd = detectLineCommand_(ocrResult.tag);
      const senderRole = senderStaff ? String(senderStaff.role || '').toUpperCase() : 'STAFF';
      const isSupervisorOrAdmin = (senderRole === 'ADMIN' || senderRole === 'SUPERVISOR');

      if (ocrCmd && ocrCmd.type === 'ATTENDANCE') {
        recordAttendanceFromLine_(channelToken, replyToken, chatId, userId, senderName, ocrCmd.action, imgMsgId, ocrSummary);
        return;
      }
      if (ocrCmd && ocrCmd.type === 'NEW_JOB') {
        const draftId = 'LNJ_' + Date.now();
        cache.put(draftId, JSON.stringify({
          chatId: chatId,
          userId: userId,
          senderName: senderName,
          photoMsgId: imgMsgId,
          jobCode: detectedJobCode,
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
      if (ocrCmd && ocrCmd.type === 'TASK_TAG') {
        if (ocrCmd.supervisorOnly && !isSupervisorOrAdmin) {
          const hint = ocrCmd.group === 'FINANCE' ? '' : '\nหากช่างทำเสร็จแล้ว กรุณาเลือกปุ่ม "เสร็จแล้วคับ" เพื่อส่งหัวหน้าตรวจรับครับ';
          sendLineReply_(channelToken, replyToken, [{
            type: 'text',
            text: '⛔ แท็ก "' + ocrCmd.tag + '" ใช้ได้เฉพาะหัวหน้างาน / Admin เท่านั้น' + hint,
            quickReply: { items: buildSecondaryGroupQuickReplies_() }
          }]);
          return;
        }
        const draftId = 'LTG_' + Date.now();
        cache.put(draftId, JSON.stringify({
          tag: ocrCmd.tag,
          group: ocrCmd.group || 'PROGRESS',
          allowGeneral: Boolean(ocrCmd.allowGeneral),
          chatId: chatId,
          userId: userId,
          senderName: senderName,
          senderRole: senderRole,
          photoMsgId: imgMsgId,
          note: ocrSummary
        }), 1800);

        // ค้นหาจากรหัสงานในแคชหน่วยความจำ (~10ms) ก่อน -> หากเจอ ให้ขึ้นการ์ดยืนยัน 1 ที!
        const matchedTask = detectedJobCode ? findOpenTaskByJobCode_(detectedJobCode, senderStaff) : null;
        if (matchedTask) {
          const confirmFlex = buildJobCodeConfirmFlex_(draftId, ocrCmd.tag, matchedTask, senderName, true);
          sendLineReply_(channelToken, replyToken, [confirmFlex]);
          return;
        }

        // Fallback: ไม่เจอรหัสงานในภาพ -> แสดงรายการงานที่ช่างรับผิดชอบทั้งหมดให้เลือก
        const candidates = getTaskCandidatesForTag_(ocrCmd.tag, senderStaff);
        if (candidates.length > 0) {
          const flex = buildTaskPickerFlex_(draftId, ocrCmd.tag, senderName, candidates, true, { allowGeneral: Boolean(ocrCmd.allowGeneral) });
          const msgs = [];
          if (ocrSummary) msgs.push({ type: 'text', text: '✨ Gemini OCR ตรวจพบแท็ก "' + ocrCmd.tag + '"\n' + ocrSummary });
          msgs.push(flex);
          sendLineReply_(channelToken, replyToken, msgs);
          return;
        } else if (ocrCmd.allowGeneral) {
          finalizeGeneralFinanceTag_(channelToken, replyToken, chatId, {
            tag: ocrCmd.tag,
            chatId: chatId,
            userId: userId,
            senderName: senderName,
            senderRole: senderRole,
            photoMsgId: imgMsgId,
            note: ocrSummary
          });
          return;
        }
      }
    }

    // Fallback (1 คลิก!): แสดงการ์ดปุ่มใหญ่สีเข้ม "ความก้าวหน้างาน" ทันที + ปุ่มเล็ก Quick Reply ด้านล่างไว้สลับไป การมาทำงาน / เบิกเงิน
    const ocrHint = (ocrResult && (ocrResult.timestamp_text || ocrResult.location_text))
      ? [ocrResult.timestamp_text, ocrResult.location_text].filter(Boolean).join(' • ')
      : '';
    const flex = buildProgressGroupFlex_(senderStaff, true, ocrHint, ocrDiag, detectedJobCode);
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  if (ev.message.type !== 'text') return;

  const rawText = String(ev.message.text || '').trim();
  // ข้ามข้อความยืนยันการกดปุ่มที่เกิดจาก postback displayText (ขึ้นต้นด้วย "✔ ")
  if (rawText.startsWith('✔ ')) return;
  const lowerText = rawText.toLowerCase();

  // คำสั่งดู User ID / Group ID
  if (lowerText === '/myid' || lowerText === 'myid') {
    let idMsg = '🆔 ข้อมูล LINE ID ของคุณ:\n';
    if (userId) idMsg += '👤 User ID (ใส่ในหน้าทีมงาน):\n' + userId + '\n';
    if (groupId) idMsg += '\n👥 Group ID (ใส่ในหน้าตั้งค่ากลุ่ม):\n' + groupId;
    sendLineReply_(channelToken, replyToken, [{ type: 'text', text: idMsg.trim() }]);
    return;
  }

  // คำสั่งเมนูหลัก (พิมพ์ "เมนู" หรือ "menu" เพื่อเรียกปุ่มคำสั่งทั้งหมด)
  const isGroup = Boolean(groupId);
  if (lowerText === 'เมนู' || lowerText === 'menu' || lowerText === '/menu') {
    const settings = getSettingsMap_();
    const flex = buildMainMenuFlex_(senderStaff, isGroup, settings['WEB_APP_URL'] || '');
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // คำสั่งลัดพิมพ์ตรงจากแชท (ไม่ต้องเข้าเมนูก่อนก็ได้)
  if (lowerText === 'งานด่วน') { replyMenuQuery_(channelToken, replyToken, 'URGENT', senderStaff, isGroup); return; }
  if (lowerText === 'เกินกำหนด' || lowerText === 'งานเกินกำหนด') { replyMenuQuery_(channelToken, replyToken, 'OVERDUE', senderStaff, isGroup); return; }
  if (lowerText === 'งานของฉัน' || lowerText === 'งานฉัน') { replyMenuQuery_(channelToken, replyToken, 'MY_TASKS', senderStaff, isGroup); return; }
  if (lowerText === 'รอตรวจรับ' || lowerText === 'งานรอตรวจรับ') { replyMenuQuery_(channelToken, replyToken, 'REVIEW', senderStaff, isGroup); return; }
  if (lowerText === 'งานติดขัด') { replyMenuQuery_(channelToken, replyToken, 'BLOCKED', senderStaff, isGroup); return; }
  if (lowerText === 'สรุปวันนี้' || lowerText === 'สรุปภาพรวม') { replyMenuQuery_(channelToken, replyToken, 'SUMMARY', senderStaff, isGroup); return; }
  if (lowerText === 'โครงการ' || lowerText === 'สรุปโครงการ') {
    const r = senderStaff ? String(senderStaff.role || '').toUpperCase() : '';
    if (r !== 'ADMIN' && r !== 'SUPERVISOR') {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⛔ คำสั่ง "โครงการ" สงวนสิทธิ์เฉพาะหัวหน้างาน / Admin ครับ' }]);
      return;
    }
    const prjMsg = (typeof ProjectService_getLineSummaryText_ === 'function')
      ? ProjectService_getLineSummaryText_()
      : '🏗️ หน่วยงานนี้ยังไม่ได้ติดตั้งโมดูลโครงการครับ';
    sendLineReply_(channelToken, replyToken, [{ type: 'text', text: prjMsg }]);
    return;
  }
  if (lowerText === 'ค้างตรวจ' || lowerText === 'รออนุมัติ' || lowerText === 'รอดำเนินการ' || lowerText === 'งานรอตรวจ' || lowerText === 'รอโอน' || lowerText === 'รายการค้าง' || lowerText === 'redflag') {
    const r = senderStaff ? String(senderStaff.role || '').toUpperCase() : '';
    if (r !== 'ADMIN' && r !== 'SUPERVISOR') {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⛔ คำสั่ง Red Flag (รอดำเนินการ) สงวนสิทธิ์เฉพาะหัวหน้างาน / Admin ครับ' }]);
      return;
    }
    replyRedFlagActionInbox_(channelToken, replyToken);
    return;
  }
  if (lowerText === 'ลงเวลาวันนี้' || lowerText === 'เข้างานวันนี้' || lowerText === 'สรุปลงเวลา' || lowerText === 'clockin') {
    const r = senderStaff ? String(senderStaff.role || '').toUpperCase() : '';
    if (r !== 'ADMIN' && r !== 'SUPERVISOR') {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⛔ คำสั่งดูสรุปลงเวลาทั้งทีม สงวนสิทธิ์เฉพาะหัวหน้างาน / Admin ครับ' }]);
      return;
    }
    replyTodayAttendanceSummary_(channelToken, replyToken);
    return;
  }
  if (lowerText === 'ชื่อช่าง' || lowerText === 'ดูงานตามชื่อช่าง') { replyMenuStaffPicker_(channelToken, replyToken); return; }

  // คำสั่งคู่มือ
  if (lowerText === '/help' || lowerText === 'help' || lowerText === 'คู่มือ') {
    const helpOrg = (getSettingsMap_()['ORG_NAME'] || 'ระบบติดตามงาน').trim();
    sendLineReply_(channelToken, replyToken, [{
      type: 'text',
      text:
        '🤖 คู่มือใช้งาน LINE OA — ' + helpOrg + '\n' +
        '━━━━━━━━━━━━━━━\n' +
        '📷 ส่งภาพหน้างาน -> การ์ดปุ่มสีใหญ่ "ความก้าวหน้างาน" เด้งทันที (กด 1 คลิก!)\n' +
        '🏷️ หากแปะรหัสงาน (เช่น J01) บนภาพ Timemark ระบบจะค้นหางานให้อัตโนมัติ\n' +
        '💡 พิมพ์ "เมนู" เพื่อดูงานด่วน / เกินกำหนด / ชื่อช่าง / ส่งแผนล่วงหน้า / ลงเวลา / เบิกเงิน\n\n' +
        '1️⃣ ความก้าวหน้างาน (กดได้ทันทีเมื่อส่งภาพ):\n' +
        '• เปิดงานใหม่, กำลังทำงาน, เสร็จแล้วคับ, รออะไหล่, ติดปัญหา (รอตัดสินใจ)\n' +
        '• ปิดงาน, ยกเลิกงาน, เปลี่ยนทีม, ส่งแผนงานล่วงหน้า (เฉพาะหัวหน้างาน / Admin)\n\n' +
        '2️⃣ การมาทำงาน (พิมพ์ "ลงเวลา" หรือกดปุ่มด้านล่าง):\n' +
        '• มา, กลับ, ลาป่วย, ลากิจ, อื่นๆ (ระบุ)\n\n' +
        '3️⃣ การเบิกเงิน (พิมพ์ "เบิกเงิน" หรือกดปุ่มด้านล่าง):\n' +
        '• ขอซื้ออะไหล่, โอนเงินมาหน่อย, รับของเรียบร้อย\n' +
        '• อนุมัติให้ซื้อของ/เติมน้ำมัน, โอนเงินเรียบร้อย (เฉพาะหัวหน้างาน / Admin)\n\n' +
        '• พิมพ์ /myid — ดูรหัส LINE User ID / Group ID',
      quickReply: { items: buildMainGroupQuickReplies_() }
    }]);
    return;
  }

  // เรียกการ์ดสถานะความก้าวหน้างานโดยตรง
  if (rawText === 'เลือกกลุ่มสถานะ' || lowerText === 'สถานะ') {
    const flex = buildProgressGroupFlex_(senderStaff, false, '', '', '');
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  const detectedCmd = detectLineCommand_(rawText);

  // ตรวจสอบว่าผู้ใช้อยู่ระหว่างขั้นตอนกรอกข้อความ (Interactive State) หรือไม่
  const stateKey = 'LINE_STATE_' + chatId + '_' + userId;
  const savedStateRaw = cache.get(stateKey);
  if (savedStateRaw && !detectedCmd) {
    const state = JSON.parse(savedStateRaw);
    handleLineInteractiveText_(channelToken, replyToken, chatId, userId, senderName, rawText, state, stateKey);
    return;
  }

  // ดึงรูปภาพล่าสุด + ข้อมูล OCR รหัสงานที่เพิ่งส่งมาภายใน 5 นาที (ถ้ามี)
  const photoCacheKey = 'LINE_PHOTO_' + chatId + '_' + userId;
  const photoMetaKey = 'LINE_PHOTO_META_' + chatId + '_' + userId;
  const recentPhotoMsgId = cache.get(photoCacheKey) || '';
  let cachedPhotoMeta = {};
  try { cachedPhotoMeta = JSON.parse(cache.get(photoMetaKey) || '{}') || {}; } catch (e) {}
  const senderRole = senderStaff ? String(senderStaff.role || '').toUpperCase() : 'STAFF';
  const isSupervisorOrAdmin = (senderRole === 'ADMIN' || senderRole === 'SUPERVISOR');

  if (!detectedCmd) return;

  // --------------------------------------------------------------------------
  // กลุ่มหลักทั้ง 3 กลุ่ม (แสดงเป็นการ์ด Flex ปุ่มใหญ่สีเข้มทุกกลุ่ม! คงรูปภาพในแคชไว้)
  // --------------------------------------------------------------------------
  if (detectedCmd.type === 'GROUP') {
    if (recentPhotoMsgId) cache.put(photoCacheKey, recentPhotoMsgId, 300);
    if (cachedPhotoMeta.jobCode || cachedPhotoMeta.ocrSummary) cache.put(photoMetaKey, JSON.stringify(cachedPhotoMeta), 300);

    if (detectedCmd.group === 'PROGRESS') {
      const flex = buildProgressGroupFlex_(senderStaff, Boolean(recentPhotoMsgId), '', '', cachedPhotoMeta.jobCode || '');
      sendLineReply_(channelToken, replyToken, [flex]);
      return;
    }

    if (detectedCmd.group === 'ATTENDANCE') {
      const flex = buildAttendanceGroupFlex_(Boolean(recentPhotoMsgId));
      sendLineReply_(channelToken, replyToken, [flex]);
      return;
    }

    if (detectedCmd.group === 'FINANCE') {
      const flex = buildFinanceGroupFlex_(Boolean(recentPhotoMsgId), isSupervisorOrAdmin);
      sendLineReply_(channelToken, replyToken, [flex]);
      return;
    }
  }

  // --------------------------------------------------------------------------
  // ส่งแผนมอบหมายงานล่วงหน้า (เฉพาะหัวหน้างาน / Admin -> เปิด LINE LIFF)
  // --------------------------------------------------------------------------
  if (detectedCmd.type === 'PLAN_ADVANCE') {
    replyAdvancePlanLauncher_(channelToken, replyToken, chatId, userId, senderStaff, senderName, recentPhotoMsgId);
    return;
  }

  // --------------------------------------------------------------------------
  // กลุ่มที่ 2: การมาทำงาน (มา / กลับ / ลาป่วย / ลากิจ / อื่นๆ ระบุ)
  // --------------------------------------------------------------------------
  if (detectedCmd.type === 'ATTENDANCE') {
    cache.remove(photoCacheKey);
    recordAttendanceFromLine_(channelToken, replyToken, chatId, userId, senderName, detectedCmd.action, recentPhotoMsgId, detectedCmd.note || '');
    return;
  }
  if (detectedCmd.type === 'ATTENDANCE_OTHER') {
    cache.remove(photoCacheKey);
    cache.put(stateKey, JSON.stringify({
      step: 'WAIT_ATTENDANCE_OTHER',
      chatId: chatId,
      userId: userId,
      senderName: senderName,
      photoMsgId: recentPhotoMsgId
    }), 1800);
    sendLineReply_(channelToken, replyToken, [{
      type: 'text',
      text: '✏️ กรุณาพิมพ์รายละเอียดการมาทำงาน / การลาเพิ่มเติม (เช่น ลาพักร้อน, ไปหน้างานนอกสถานที่, เข้าสาย ฯลฯ):'
    }]);
    return;
  }

  // --------------------------------------------------------------------------
  // กลุ่มที่ 1: เปิดงานใหม่ / NEWJOB
  // --------------------------------------------------------------------------
  if (detectedCmd.type === 'NEW_JOB') {
    cache.remove(photoCacheKey);
    const draftId = 'LNJ_' + Date.now();
    cache.put(draftId, JSON.stringify({
      chatId: chatId,
      userId: userId,
      senderName: senderName,
      photoMsgId: recentPhotoMsgId,
      captionText: detectedCmd.caption || ''
    }), 1800);

    const mainTasks = getSheetObjects_(SHEETS.MAIN_TASKS)
      .filter(m => isTrue_(m.is_active))
      .sort((a, b) => Number(a.seq_no) - Number(b.seq_no));

    const flex = buildMainTaskPickerFlex_(draftId, mainTasks, Boolean(recentPhotoMsgId));
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // --------------------------------------------------------------------------
  // ปรับ / สลับตัวทีมช่างในงานที่มอบหมายไปแล้ว (เฉพาะหัวหน้างาน / Admin -> เปิด LINE LIFF)
  // --------------------------------------------------------------------------
  if (detectedCmd.type === 'SWAP_TEAM') {
    if (!isSupervisorOrAdmin) {
      sendLineReply_(channelToken, replyToken, [{
        type: 'text',
        text: '⛔ คำสั่ง "เปลี่ยนทีม / สลับช่าง" ใช้ได้เฉพาะหัวหน้างาน / Admin เท่านั้นครับ',
        quickReply: { items: buildMainGroupQuickReplies_() }
      }]);
      return;
    }
    const openTasks = getActiveSubTasks_()
      .filter(t => t.status !== 'เสร็จสิ้น' && t.status !== 'ยกเลิก')
      .slice(0, 15);
    if (!openTasks.length) {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: 'ℹ️ ขณะนี้ไม่มีงานที่เปิดอยู่ให้ปรับเปลี่ยนทีมช่างครับ' }]);
      return;
    }
    const draftId = 'LTG_' + Date.now();
    cache.put(draftId, JSON.stringify({
      mode: 'SWAP_PICK',
      tag: 'เปลี่ยนทีม / สลับช่าง',
      chatId: chatId,
      userId: userId,
      senderName: senderName,
      senderRole: senderRole
    }), 1800);
    const flex = buildTaskPickerFlex_(draftId, 'เปลี่ยนทีม / สลับช่าง', senderName, openTasks, false);
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // --------------------------------------------------------------------------
  // กลุ่มที่ 1 (สถานะงานย่อย) & กลุ่มที่ 3 (การเบิกเงิน)
  // --------------------------------------------------------------------------
  if (detectedCmd.type === 'TASK_TAG') {
    if (detectedCmd.supervisorOnly && !isSupervisorOrAdmin) {
      const hint = detectedCmd.group === 'FINANCE' ? '' : '\nหากช่างทำงานเสร็จแล้ว กรุณากดปุ่ม "เสร็จแล้วคับ" เพื่อส่งหัวหน้าตรวจรับครับ';
      sendLineReply_(channelToken, replyToken, [{
        type: 'text',
        text: '⛔ ปุ่ม "' + detectedCmd.tag + '" ใช้ได้เฉพาะหัวหน้างาน / Admin เท่านั้น' + hint,
        quickReply: { items: buildMainGroupQuickReplies_() }
      }]);
      return;
    }

    cache.remove(photoCacheKey);
    cache.remove(photoMetaKey);
    const combinedNote = [detectedCmd.note || '', cachedPhotoMeta.ocrSummary || ''].filter(Boolean).join(' | ');
    // ตรวจรหัสงานจากภาพ OCR ที่แคชไว้ หรือจากข้อความที่พิมพ์มา (เช่น กำลังทำงาน #J05)
    let jobCodeFromMsg = cachedPhotoMeta.jobCode || '';
    if (!jobCodeFromMsg) {
      const mCode = String(rawText || '').match(/#([A-Za-z0-9_-]{2,12})/);
      if (mCode) jobCodeFromMsg = normalizeJobCode_(mCode[1]);
    }

    const draftObj = {
      tag: detectedCmd.tag,
      group: detectedCmd.group || 'PROGRESS',
      allowGeneral: Boolean(detectedCmd.allowGeneral),
      chatId: chatId,
      userId: userId,
      senderName: senderName,
      senderRole: senderRole,
      photoMsgId: recentPhotoMsgId,
      note: combinedNote
    };

    // ถ้าระบบอ่านเจอรหัสงาน -> ค้นหาจากแคชหน่วยความจำ (~10ms) และขึ้นการ์ดยืนยัน 1 ที!
    const matchedTask = jobCodeFromMsg ? findOpenTaskByJobCode_(jobCodeFromMsg, senderStaff) : null;
    if (matchedTask) {
      const draftId = 'LTG_' + Date.now();
      cache.put(draftId, JSON.stringify(draftObj), 1800);
      const confirmFlex = buildJobCodeConfirmFlex_(draftId, detectedCmd.tag, matchedTask, senderName, Boolean(recentPhotoMsgId));
      sendLineReply_(channelToken, replyToken, [confirmFlex]);
      return;
    }

    const candidates = getTaskCandidatesForTag_(detectedCmd.tag, senderStaff);
    if (candidates.length === 0) {
      if (detectedCmd.allowGeneral) {
        finalizeGeneralFinanceTag_(channelToken, replyToken, chatId, draftObj);
        return;
      }
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: 'ℹ️ ไม่พบรายการงานที่เปิดอยู่ในระบบขณะนี้' }]);
      return;
    }

    const draftId = 'LTG_' + Date.now();
    cache.put(draftId, JSON.stringify(draftObj), 1800);
    const flex = buildTaskPickerFlex_(draftId, detectedCmd.tag, senderName, candidates, Boolean(recentPhotoMsgId), { allowGeneral: Boolean(detectedCmd.allowGeneral) });
    sendLineReply_(channelToken, replyToken, [flex]);
  }
}

// ============================================================================
// 3. INTERACTIVE TEXT INPUT (ลำดับ: งานหลัก -> สถานที่ -> งานย่อย -> ช่าง -> กำหนดเสร็จ)
// ============================================================================
function handleLineInteractiveText_(channelToken, replyToken, chatId, userId, senderName, text, state, stateKey) {
  const cache = CacheService.getScriptCache();

  // 3.1 พิมพ์ชื่องานหลักใหม่ -> ไปเลือกสถานที่ของงานก่อน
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
    state.step = 'WAIT_LOCATION';
    const draftId = 'LNJL_' + Date.now();
    cache.put(draftId, JSON.stringify(state), 1800);
    cache.remove(stateKey);

    const flex = buildLocationPickerFlex_(draftId, state.mainTaskTitle, 'สร้างงานหลักใหม่แล้ว • เลือกสถานที่');
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // 3.2 พิมพ์สถานที่ "อื่นๆ" (ไม่เพิ่ม Tag ถาวร) -> ไปกรอกรายละเอียดงานย่อย (ไม่มีปุ่มสีน้ำเงิน)
  if (state.step === 'WAIT_CUSTOM_LOCATION') {
    state.location = text;
    state.step = 'WAIT_SUBTASK_DESC';
    cache.put(stateKey, JSON.stringify(state), 1800);

    sendLineReply_(channelToken, replyToken, [{
      type: 'text',
      text: '📂 งานหลัก: ' + state.mainTaskTitle + '\n📍 สถานที่: ' + text + '\n\n📝 กรุณาพิมพ์รายละเอียดงานย่อย / อาการเบื้องต้น:'
    }]);
    return;
  }

  // 3.3 พิมพ์รายละเอียดงานย่อย -> ไปเลือกช่างผู้รับผิดชอบก่อน
  if (state.step === 'WAIT_SUBTASK_DESC') {
    const descText = (text === 'ใช้ชื่องานหลักเลย') ? (state.mainTaskPureTitle || state.mainTaskTitle) : text;
    state.description = descText;
    state.step = 'WAIT_ASSIGNEE';
    const draftId = 'LNJA_' + Date.now();
    cache.put(draftId, JSON.stringify(state), 1800);
    cache.remove(stateKey);

    const staffList = getSheetObjects_(SHEETS.STAFF)
      .filter(s => isTrue_(s.is_active) && String(s.line_user_id || '').trim() !== '');
    const flex = buildStaffPickerFlex_(draftId, state.mainTaskTitle, descText, staffList, channelToken);
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // 3.4 พิมพ์วันที่กำหนดเสร็จเอง -> บันทึกงานใหม่เข้าระบบ!
  if (state.step === 'WAIT_CUSTOM_DUE_DATE') {
    state.dueDate = normalizeDateInput_(text);
    cache.remove(stateKey);
    finalizeNewJobFromLine_(channelToken, replyToken, state);
    return;
  }

  // 3.5 พิมพ์รายละเอียด "อื่นๆ (ระบุ)" ในกลุ่มการมาทำงาน
  if (state.step === 'WAIT_ATTENDANCE_OTHER') {
    cache.remove(stateKey);
    recordAttendanceFromLine_(channelToken, replyToken, chatId, userId, senderName, 'อื่นๆ', state.photoMsgId || '', text);
    return;
  }
}

// ============================================================================
// 4. POSTBACK HANDLER (ลำดับ: งานหลัก -> สถานที่ -> งานย่อย -> ช่าง -> กำหนดเสร็จ -> บันทึก)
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

  // ข้าม showLineLoading_ สำหรับคำสั่งเมนูค้นหางานและปุ่มเลือกขั้นตอนไว (ลดดีเลย์บล็อก HTTP ~300ms ตอบกลับได้ทันที!)
  const fastPostbacks = { MENU_ACT: 1, MENU_STAFF: 1, NJ_MT: 1, NJ_NEWMT: 1, NJ_LOC: 1, TAG_OTHER: 1 };
  if (!fastPostbacks[action] && userId && !groupId) showLineLoading_(channelToken, userId, 15);

  // 4.1 เลือกงานหลัก -> ไปถามสถานที่ของงานก่อน
  if (action === 'NJ_MT') {
    const draft = JSON.parse(cache.get(parts[1]) || 'null');
    if (!draft) { sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ คำสั่งหมดอายุ กรุณาส่งภาพและกดแท็ก "เปิดงานใหม่" อีกครั้ง' }]); return; }
    const mt = getSheetObjects_(SHEETS.MAIN_TASKS).find(m => m.main_task_id === parts[2]);
    if (!mt) return;

    const nextState = {
      ...draft,
      mainTaskId: mt.main_task_id,
      mainTaskPureTitle: mt.title,
      mainTaskTitle: mt.seq_no + '. ' + mt.title,
      step: 'WAIT_LOCATION'
    };
    const draftId = 'LNJL_' + Date.now();
    cache.put(draftId, JSON.stringify(nextState), 1800);

    const flex = buildLocationPickerFlex_(draftId, nextState.mainTaskTitle, mt.title);
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // 4.2 เพิ่มงานหลักใหม่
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

  // 4.2.5 เลือกสถานที่ (10 แห่ง หรือ อื่นๆ) -> ไปถามรายละเอียดงานย่อย (ไม่มีปุ่มสีน้ำเงิน)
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
    state.step = 'WAIT_SUBTASK_DESC';
    const stateKey = 'LINE_STATE_' + chatId + '_' + userId;
    cache.put(stateKey, JSON.stringify(state), 1800);

    sendLineReply_(channelToken, replyToken, [{
      type: 'text',
      text:
        '📂 งานหลัก: ' + state.mainTaskTitle + '\n' +
        (state.location ? '📍 สถานที่: ' + state.location + '\n' : '') +
        '\n📝 กรุณาพิมพ์รายละเอียดงานย่อย / อาการเบื้องต้น:'
    }]);
    return;
  }

  // 4.3 เลือกช่างผู้รับผิดชอบก่อน -> แล้วค่อยถามกำหนดเสร็จงาน
  if (action === 'NJ_STF') {
    const state = JSON.parse(cache.get(parts[1]) || 'null');
    if (!state) { sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ คำสั่งหมดอายุ กรุณาทำรายการใหม่' }]); return; }

    const staff = parts[2] === 'NONE' ? null : getSheetObjects_(SHEETS.STAFF).find(s => s.staff_id === parts[2]);
    state.assigneeName = staff ? staff.name : '';
    state.step = 'WAIT_DUE_DATE';
    const draftId = 'LNJD_' + Date.now();
    cache.put(draftId, JSON.stringify(state), 1800);

    const flex = buildDueDatePickerFlex_(draftId, state.mainTaskTitle, state.description, state.location, state.assigneeName);
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // 4.3.5 เลือกกำหนดเสร็จงาน -> บันทึกงานใหม่ + โหลดรูปเข้า Drive + แจ้งเตือนช่าง (พร้อมกันกดซ้ำ!)
  if (action === 'NJ_DUE') {
    const lockKey = 'LOCK_' + parts[1];
    if (cache.get(lockKey)) {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⏳ รับทราบ กำลังบันทึกงานใหม่อยู่ กรุณาห้ามกดซ้ำครับ' }]);
      return;
    }
    const state = JSON.parse(cache.get(parts[1]) || 'null');
    if (!state) { sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ คำสั่งหมดอายุ กรุณาทำรายการใหม่' }]); return; }
    const dueChoice = parts[2];

    if (dueChoice === 'CUSTOM') {
      const stateKey = 'LINE_STATE_' + chatId + '_' + userId;
      cache.put(stateKey, JSON.stringify({ ...state, step: 'WAIT_CUSTOM_DUE_DATE' }), 1800);
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '📅 กรุณาพิมพ์วันที่กำหนดเสร็จ เช่น 2026-12-15 หรือ 15/12/2026:' }]);
      return;
    }

    cache.put(lockKey, '1', 120);
    cache.remove(parts[1]);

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
    finalizeNewJobFromLine_(channelToken, replyToken, state);
    return;
  }

  // 4.4 เลือกงานสำหรับแท็กกลุ่มที่ 1 (ความก้าวหน้างาน) และกลุ่มที่ 3 (การเบิกเงิน) (พร้อมระบบกันกดซ้ำ!)
  if (action === 'TAG_TASK') {
    const lockKey = 'LOCK_' + parts[1];
    if (cache.get(lockKey)) {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⏳ รับทราบ กำลังบันทึกข้อมูลอยู่ กรุณาห้ามกดซ้ำครับ' }]);
      return;
    }
    const draft = JSON.parse(cache.get(parts[1]) || 'null');
    if (!draft) { sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ คำสั่งหมดอายุ กรุณาส่งภาพ/แท็กใหม่อีกครั้ง' }]); return; }

    // ตรวจสอบสิทธิ์หัวหน้างาน/Admin สำหรับ ปิดงาน, ยกเลิกงาน, เปลี่ยนทีม, อนุมัติให้ซื้อของ/เติมน้ำมัน, โอนเงินเรียบร้อย
    const isSup = (draft.senderRole === 'ADMIN' || draft.senderRole === 'SUPERVISOR');
    const supOnlyTags = ['ปิดงาน', 'ยกเลิกงาน', 'อนุมัติให้ซื้อของ/เติมน้ำมัน', 'โอนเงินเรียบร้อย', 'เปลี่ยนทีม / สลับช่าง'];
    if (supOnlyTags.indexOf(draft.tag) > -1 && !isSup) {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⛔ ปุ่ม "' + draft.tag + '" ใช้ได้เฉพาะหัวหน้างาน / Admin เท่านั้นครับ' }]);
      return;
    }

    cache.put(lockKey, '1', 120);
    cache.remove(parts[1]);

    const taskId = parts[2];

    // กรณีเลือกงานเพื่อเปิดหน้าต่าง LINE LIFF ปรับ/สลับตัวทีมช่าง
    if (draft.mode === 'SWAP_PICK') {
      const taskObj = getSheetObjects_(SHEETS.SUB_TASKS).find(t => String(t.task_id) === String(taskId));
      if (!taskObj) { sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ ไม่พบรายการงานนี้ในระบบ' }]); return; }
      const mt = getSheetObjects_(SHEETS.MAIN_TASKS).find(m => m.main_task_id === taskObj.main_task_id);
      const swapToken = 'LSWAP_' + Date.now();
      cache.put(swapToken, JSON.stringify({
        taskId: taskObj.task_id,
        chatId: chatId,
        actorName: draft.senderName,
        actorRole: draft.senderRole
      }), 1800);
      const swapUrl = buildLiffPickerUrl_('swapToken=' + encodeURIComponent(swapToken));
      if (!swapUrl) {
        sendLineReply_(channelToken, replyToken, [{
          type: 'text',
          text: '⚠️ ยังไม่ได้ตั้งค่า LINE LIFF ID หรือ Web App URL ในหน้า "ตั้งค่า & ทีมงาน" กรุณาตั้งค่าก่อนใช้งานปุ่มปรับทีมผ่าน LINE ครับ'
        }]);
        return;
      }
      const curTeamDisp = formatAssigneesDisplay_(taskObj.assignee);
      const swapCard = {
        type: 'flex',
        altText: 'เปิดหน้าต่างปรับ/สลับทีมช่าง: ' + taskObj.description,
        contents: {
          type: 'bubble',
          size: 'mega',
          header: {
            type: 'box',
            layout: 'vertical',
            backgroundColor: '#6d28d9',
            paddingAll: '14px',
            contents: [
              { type: 'text', text: '🔄 ปรับ / สลับตัวทีมช่าง', color: '#ffffff', weight: 'bold', size: 'md' },
              { type: 'text', text: mt ? (mt.seq_no + '. ' + mt.title) : taskObj.main_task_id, color: '#ede9fe', size: 'xs', margin: 'xs', wrap: true }
            ]
          },
          body: {
            type: 'box',
            layout: 'vertical',
            spacing: 'xs',
            contents: [
              { type: 'text', text: '📝 ' + truncateStr_(taskObj.description, 120), size: 'sm', weight: 'bold', color: '#0f172a', wrap: true },
              { type: 'text', text: '🤝 ทีมปัจจุบัน: ' + curTeamDisp, size: 'xs', color: '#1d4ed8', weight: 'bold', wrap: true, margin: 'sm' },
              { type: 'text', text: 'กดปุ่มด้านล่างเพื่อเปิดหน้าต่างเลือก/ถอด/สลับตัวช่าง (ระบบจะแจ้งเตือนเฉพาะคนที่เกี่ยวข้องให้อัตโนมัติ)', size: 'xxs', color: '#64748b', wrap: true, margin: 'sm' }
            ]
          },
          footer: {
            type: 'box',
            layout: 'vertical',
            contents: [{
              type: 'button',
              style: 'primary',
              color: '#6d28d9',
              height: 'sm',
              action: { type: 'uri', label: '👥 เปิดหน้าต่างปรับ/สลับทีม (LIFF)', uri: swapUrl }
            }]
          }
        }
      };
      sendLineReply_(channelToken, replyToken, [swapCard]);
      return;
    }

    if (taskId === 'GENERAL') {
      finalizeGeneralFinanceTag_(channelToken, replyToken, chatId, draft);
      return;
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
    const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
    const before = findRowById_(subSheet, taskId);
    if (!before) return;

    // โหลดรูปจาก LINE ลง Drive ก่อนขอล็อก เพื่อไม่ให้คนอื่นต้องรอ
    const folderInfo = ensureMainTaskFolder_(before.row[1]);
    let driveFileId = '', driveFileUrl = '';
    if (draft.photoMsgId) {
      const saved = saveLinePhotoToDrive_(channelToken, draft.photoMsgId, folderInfo.id, taskId + '_' + draft.tag);
      if (saved) { driveFileId = saved.id; driveFileUrl = saved.url; }
    }

    let taskRow, newStatus, newProgress;
    let notifyAssigneeDirect = false;
    let triggerPartsApproval = false;
    acquireScriptLock_(20000);
    try {
      const found = findRowById_(subSheet, taskId);
      if (!found) return;
      taskRow = found.row;
      const mainTaskId = taskRow[1];
      const curStatus = String(taskRow[6] || 'รอดำเนินการ');
      newStatus = curStatus;
      newProgress = Number(taskRow[7]) || 0;
      let stepType = 'ระหว่างดำเนินการ';

      if (draft.tag === 'กำลังทำงาน') {
        stepType = 'ระหว่างดำเนินการ';
        newStatus = 'กำลังดำเนินการ';
        newProgress = Math.max(newProgress, 50);
      } else if (draft.tag === 'เสร็จแล้วคับ') {
        stepType = 'หลังดำเนินการ';
        newStatus = 'รอตรวจรับ';
        newProgress = 95;
      } else if (draft.tag === 'รออะไหล่') {
        stepType = 'รออะไหล่';
        newStatus = 'รออะไหล่';
      } else if (draft.tag === 'ติดปัญหา' || draft.tag === 'ปัญหา' || draft.tag === 'ตัดสินใจ') {
        // แท็ก "ติดปัญหา" บน LINE -> แสดงเป็น "รอตัดสินใจ" บน Web App ตามที่กำหนด
        stepType = 'ติดปัญหา (รอตัดสินใจ)';
        newStatus = 'รอตัดสินใจ';
      } else if (draft.tag === 'ปิดงาน' || draft.tag === 'เสร็จสิ้น') {
        stepType = 'ตรวจรับงาน';
        newStatus = isSup ? 'เสร็จสิ้น' : 'รอตรวจรับ';
        newProgress = (newStatus === 'เสร็จสิ้น') ? 100 : 95;
        notifyAssigneeDirect = (newStatus === 'เสร็จสิ้น');
      } else if (draft.tag === 'ยกเลิกงาน') {
        stepType = 'ยกเลิกงาน';
        newStatus = 'ยกเลิก';
        notifyAssigneeDirect = true;
      } else if (draft.tag === 'ขอซื้ออะไหล่' || draft.tag === 'ซื้ออะไหล่') {
        stepType = 'ขอซื้ออะไหล่';
        newStatus = 'รออะไหล่';
        triggerPartsApproval = true;
      } else if (draft.tag === 'อนุมัติให้ซื้อของ/เติมน้ำมัน') {
        stepType = 'อนุมัติให้ซื้อของ/เติมน้ำมัน';
        if (curStatus === 'รออะไหล่' || curStatus === 'รอตัดสินใจ') newStatus = 'กำลังดำเนินการ';
        notifyAssigneeDirect = true;
      } else if (draft.tag === 'โอนเงินมาหน่อย') {
        stepType = 'โอนเงินมาหน่อย';
      } else if (draft.tag === 'โอนเงินเรียบร้อย') {
        stepType = 'โอนเงินเรียบร้อย';
        notifyAssigneeDirect = true;
      } else if (draft.tag === 'รับของเรียบร้อย') {
        stepType = 'รับของเรียบร้อย';
        if (curStatus === 'รออะไหล่') newStatus = 'กำลังดำเนินการ';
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

      subSheet.getRange(found.rowIdx, 7, 1, 2).setValues([[newStatus, newProgress]]);
      subSheet.getRange(found.rowIdx, 12).setValue(now);
      invalidateStaffWorkloadCache_();
    } finally {
      releaseScriptLock_();
    }

    const finTags = ['ขอซื้ออะไหล่', 'อนุมัติให้ซื้อของ/เติมน้ำมัน', 'โอนเงินมาหน่อย', 'โอนเงินเรียบร้อย', 'รับของเรียบร้อย'];
    const isFinTag = finTags.indexOf(draft.tag) > -1;
    const isTransferReq = (draft.tag === 'โอนเงินมาหน่อย');
    const taskAssigner = resolveTaskAssignerName_(taskRow, taskId);

    // ตอบกลับด้วย Flex Card (กลุ่มเบิกเงินใช้พื้นเหลืองอักษรดำ / ขอโอนเงินใช้พื้นเหลืองอักษรแดงเข้ม)
    const psLiffIdReply = String(getSettingsMap_()['PHOTO_STAMP_LIFF_ID'] || '').trim();
    let replyQuickAction = null;
    if (!isFinTag && psLiffIdReply && newStatus === 'กำลังดำเนินการ' && !isSup) {
      replyQuickAction = {
        label: '☑️ ทำเสร็จแล้วครับ',
        uri: 'https://liff.line.me/' + encodeURIComponent(psLiffIdReply) + '?tab=PROGRESS&status=' + encodeURIComponent('เสร็จแล้วคับ') + '&taskId=' + encodeURIComponent(taskId),
        color: '#10b981'
      };
    }
    const replyCard = buildStatusResponseFlex_({
      title: 'บันทึก "' + draft.tag + '" เรียบร้อย',
      mainTaskTitle: folderInfo.seqNo + '. ' + folderInfo.title,
      taskDesc: taskRow[3],
      jobCode: taskRow[21] || '',
      location: taskRow[19] || '',
      dueDate: taskRow[8] || '',
      assignee: taskRow[4] || draft.senderName,
      status: isFinTag ? draft.tag : newStatus,
      statusTag: draft.tag,
      progress: isFinTag ? undefined : newProgress,
      note: draft.note || '',
      updatedBy: draft.senderName,
      folderUrl: folderInfo.url,
      photoUploaded: Boolean(driveFileUrl),
      isFinance: isFinTag,
      isTransferRequest: isTransferReq,
      quickAction: replyQuickAction
    });
    sendLineReply_(channelToken, replyToken, [replyCard]);

    // กรณีแท็ก "ขอซื้ออะไหล่" -> ส่งการ์ดปุ่มอนุมัติให้ Admin และหัวหน้างาน (ถ้ามี assigned_by ส่งคนนั้น ถ้าไม่มีส่งหัวหน้างานที่ใช้งานทุกคน ยกเว้นผู้ขอเอง)
    if (triggerPartsApproval) {
      const approvalCard = buildPartsApprovalFlex_(taskId, draft.userId || chatId, folderInfo, taskRow[3], draft.senderName, draft.note, driveFileId);
      const activeStaff = getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active) && isValidLineTargetId_(s.line_user_id));
      const reqUid = String(draft.userId || chatId || '').trim();
      const approverIds = new Set();
      activeStaff.forEach(s => {
        if (String(s.role || '').trim().toUpperCase() === 'ADMIN') approverIds.add(String(s.line_user_id).trim());
      });
      const activeSups = activeStaff.filter(s => String(s.role || '').trim().toUpperCase() === 'SUPERVISOR');
      const supMatch = taskAssigner ? activeSups.find(s => String(s.name || '').trim() === taskAssigner) : null;
      if (supMatch) {
        const sUid = String(supMatch.line_user_id).trim();
        if (sUid !== reqUid) approverIds.add(sUid);
      } else {
        activeSups.forEach(s => {
          const sUid = String(s.line_user_id).trim();
          if (sUid !== reqUid) approverIds.add(sUid);
        });
      }
      const pushItems = Array.from(approverIds).map(aid => ({ toId: aid, messages: [approvalCard], fallbackCard: approvalCard }));
      sendLinePushParallel_(channelToken, pushItems, { sentCount: 0, targetCount: 0, errors: [] });
    } else {
      const isClosedBySupervisor = (newStatus === 'เสร็จสิ้น');
      notifyProjectSubTaskHook_(taskId, newStatus, draft.senderName);
      const isCancelledBySupervisor = (newStatus === 'ยกเลิก');
      const eventTitle = isClosedBySupervisor
        ? '✅ หัวหน้างานตรวจรับและปิดงานเรียบร้อย'
        : (isCancelledBySupervisor ? '❌ หัวหน้างานยกเลิกงาน' : (isFinTag ? ('💰 ' + draft.tag) : ('อัปเดตผ่าน LINE OA (#' + draft.tag + ')')));
      sendNotification_({
        taskId: taskId,
        event: eventTitle,
        mainTaskTitle: folderInfo.seqNo + '. ' + folderInfo.title,
        taskDesc: taskRow[3],
        jobCode: taskRow[21] || '',
        location: taskRow[19] || '',
        dueDate: taskRow[8] || '',
        assignee: taskRow[4] || draft.senderName,
        status: isFinTag ? draft.tag : (newStatus + ' (' + newProgress + '%)'),
        statusTag: draft.tag,
        note: draft.note || '-',
        photoCount: driveFileId ? 1 : 0,
        updatedBy: draft.senderName,
        assignedBy: taskAssigner,
        notifyCategory: isFinTag ? 'FINANCE' : 'PROGRESS',
        isFinance: isFinTag,
        isTransferRequest: isTransferReq,
        isTaskLinked: true,
        folderUrl: folderInfo.url,
        photoFileId: driveFileId,
        notifyAssigneeDirect: notifyAssigneeDirect
      });
    }
    return;
  }

  // 4.5 แอดมินกดอนุมัติ / ไม่อนุมัติซื้ออะไหล่ -> ล็อกห้ามช่างอนุมัติเอง + แจ้งกลับด้วยการ์ดเหลืองอักษรดำ
  if (action === 'PARTS_OK' || action === 'PARTS_NO') {
    const taskId = parts[1];
    const requesterLineId = parts[2];
    const approved = (action === 'PARTS_OK');
    const approverStaff = findStaffByLineId_(userId);
    const approverRole = approverStaff ? String(approverStaff.role || '').trim().toUpperCase() : '';
    const approverName = approverStaff ? approverStaff.name : getLineDisplayName_(channelToken, userId, groupId);

    // ป้องกันช่างกดอนุมัติคำขอซื้ออะไหล่เอง (สงวนสิทธิ์เฉพาะ Admin และห้ามผู้ขอเบิกอนุมัติเองถ้าไม่ใช่ Admin)
    if (approverRole !== 'ADMIN' && approverRole !== 'SUPERVISOR') {
      sendLineReply_(channelToken, replyToken, [{
        type: 'text',
        text: '⛔ ช่างไม่สามารถกดอนุมัติคำขอซื้ออะไหล่/เบิกเงินเองได้ครับ (สงวนสิทธิ์เฉพาะ Admin ผู้อนุมัติเท่านั้น)'
      }]);
      return;
    }
    if (String(userId || '').trim() === String(requesterLineId || '').trim() && approverRole !== 'ADMIN') {
      sendLineReply_(channelToken, replyToken, [{
        type: 'text',
        text: '⛔ ผู้ขอซื้ออะไหล่ไม่สามารถกดอนุมัติคำขอของตัวเองได้ครับ กรุณารอ Admin อนุมัติ'
      }]);
      return;
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
    const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
    let taskDesc = taskId, mainTaskId = '', taskRowFound = null;
    let nextStatus = approved ? 'กำลังดำเนินการ' : 'รอตัดสินใจ';
    const now = formatDateTime_(new Date());

    acquireScriptLock_(20000);
    try {
      const found = findRowById_(subSheet, taskId);
      if (found) {
        taskRowFound = found.row;
        taskDesc = found.row[3];
        mainTaskId = found.row[1];
        // การกดครั้งล่าสุดมีผล แต่งานที่เลยขั้นนี้ไปแล้ว (เช่น รอตรวจรับ เสร็จสิ้น ยกเลิก) ให้คงสถานะเดิม
        const curStatus = String(found.row[6] || '');
        if (['รออะไหล่', 'รอตัดสินใจ', 'กำลังดำเนินการ'].indexOf(curStatus) === -1) nextStatus = curStatus;
        if (nextStatus !== curStatus) subSheet.getRange(found.rowIdx, 7).setValue(nextStatus);
        subSheet.getRange(found.rowIdx, 12).setValue(now);
      }

      const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
      logSheet.appendRow([
        'LOG-PA-' + tsCode, taskId, mainTaskId,
        approved ? 'อนุมัติซื้ออะไหล่' : 'ไม่อนุมัติซื้ออะไหล่',
        nextStatus,
        (approved ? 'อนุมัติซื้ออะไหล่โดย ' : 'ไม่อนุมัติซื้ออะไหล่โดย ') + approverName,
        approverName, '[]', '[]', now
      ]);
      invalidateStaffWorkloadCache_();
    } finally {
      releaseScriptLock_();
    }

    const mtObj = mainTaskId ? getSheetObjects_(SHEETS.MAIN_TASKS).find(m => m.main_task_id === mainTaskId) : null;
    const mtTitle = mtObj ? (mtObj.seq_no + '. ' + mtObj.title) : (mainTaskId || 'การเบิกเงิน / ซื้ออะไหล่');
    const settingsMapPa = getSettingsMap_();
    const psLiffIdPa = String(settingsMapPa['PHOTO_STAMP_LIFF_ID'] || '').trim();
    const baseResultParams = {
      title: approved ? '✅ อนุมัติซื้ออะไหล่แล้ว' : '❌ ไม่อนุมัติคำขอซื้ออะไหล่',
      mainTaskTitle: mtTitle,
      taskDesc: taskDesc,
      jobCode: taskRowFound ? String(taskRowFound[21] || '').trim() : '',
      assignee: taskRowFound ? (taskRowFound[4] || '-') : '-',
      status: approved ? 'อนุมัติซื้ออะไหล่แล้ว' : 'ไม่อนุมัติซื้ออะไหล่',
      statusTag: approved ? 'อนุมัติซื้ออะไหล่' : 'ไม่อนุมัติซื้ออะไหล่',
      note: approved ? 'สามารถดำเนินการสั่งซื้อ/เปลี่ยนอะไหล่ต่อได้เลยครับ' : 'กรุณาติดต่อ Admin / หัวหน้างานเพิ่มเติม',
      updatedBy: approverName,
      folderUrl: mtObj ? (mtObj.drive_folder_url || '') : '',
      isFinance: true
    };
    const resultCard = buildStatusResponseFlex_(baseResultParams);
    const staffResultCard = (approved && psLiffIdPa)
      ? buildStatusResponseFlex_(Object.assign({}, baseResultParams, {
        quickAction: {
          label: '💸 โอนเงินมาหน่อย (ส่งมิเตอร์/QR)',
          uri: 'https://liff.line.me/' + encodeURIComponent(psLiffIdPa) + '?tab=FINANCE&finTag=' + encodeURIComponent('โอนเงินมาหน่อย') + '&taskId=' + encodeURIComponent(taskId),
          color: '#b45309'
        }
      }))
      : resultCard;

    sendLineReply_(channelToken, replyToken, [resultCard]);
    const activeStaffAll = getCachedStaffList_().filter(s => isTrue_(s.is_active) && isValidLineTargetId_(s.line_user_id));
    const managerUidSet = {};
    activeStaffAll.forEach(s => {
      const r = String(s.role || '').trim().toUpperCase();
      if (r === 'ADMIN' || r === 'SUPERVISOR') managerUidSet[String(s.line_user_id).trim()] = true;
    });

    const pushTargets = new Set();
    if (requesterLineId && isValidLineTargetId_(requesterLineId) && String(requesterLineId).trim() !== String(chatId).trim()) {
      pushTargets.add(String(requesterLineId).trim());
    }
    // แจ้ง Admin ทุกคนด้วยเสมอเมื่อหัวหน้างานกดอนุมัติ/ไม่อนุมัติซื้ออะไหล่ (ไม่ส่งซ้ำหาก Admin เป็นคนกดเอง)
    activeStaffAll.forEach(s => {
      if (String(s.role || '').trim().toUpperCase() === 'ADMIN') {
        const aUid = String(s.line_user_id).trim();
        if (aUid !== String(chatId).trim()) pushTargets.add(aUid);
      }
    });
    const taskAssigner = taskRowFound ? resolveTaskAssignerName_(taskRowFound, taskId) : '';
    const activeSupsAll = activeStaffAll.filter(s => String(s.role || '').trim().toUpperCase() === 'SUPERVISOR');
    const supMatch = taskAssigner ? activeSupsAll.find(s => String(s.name || '').trim() === taskAssigner) : null;
    if (supMatch) {
      if (String(supMatch.line_user_id).trim() !== String(chatId).trim()) {
        pushTargets.add(String(supMatch.line_user_id).trim());
      }
    } else {
      activeSupsAll.forEach(s => {
        const sUid = String(s.line_user_id).trim();
        if (sUid !== String(chatId).trim()) pushTargets.add(sUid);
      });
    }
    const pushItems = Array.from(pushTargets).map(uid => {
      const cardToSend = managerUidSet[uid] ? resultCard : staffResultCard;
      return { toId: uid, messages: [cardToSend], fallbackCard: cardToSend, plainText: baseResultParams.title + '\n' + taskDesc };
    });
    sendLinePushFastBatch_(channelToken, pushItems);
    return;
  }

  // 4.4.5 กด "เลือกงานอื่นแทน" จากการ์ดยืนยันรหัสงาน -> เปิดรายการงานค้างทั้งหมดของช่าง
  if (action === 'TAG_OTHER') {
    const draftId = parts[1];
    const draft = JSON.parse(cache.get(draftId) || 'null');
    if (!draft) { sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ คำสั่งหมดอายุ กรุณาส่งภาพ/แท็กใหม่อีกครั้ง' }]); return; }
    const senderStaff = findStaffByLineId_(userId);
    const candidates = getTaskCandidatesForTag_(draft.tag, senderStaff);
    if (!candidates.length) {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: 'ℹ️ ไม่พบรายการงานอื่นที่เปิดอยู่ในระบบขณะนี้' }]);
      return;
    }
    const flex = buildTaskPickerFlex_(draftId, draft.tag, draft.senderName, candidates, Boolean(draft.photoMsgId), { allowGeneral: Boolean(draft.allowGeneral) });
    sendLineReply_(channelToken, replyToken, [flex]);
    return;
  }

  // 4.5.5 Admin อนุมัติ / แก้ไข / ตีกลับ แผนงานล่วงหน้า
  if (action === 'PLAN_OK' || action === 'PLAN_NO' || action === 'PLAN_EDIT') {
    const taskId = parts[1];
    const actorStaff = findStaffByLineId_(userId);
    const actorRole = actorStaff ? String(actorStaff.role || '').toUpperCase() : '';
    const actorName = actorStaff ? actorStaff.name : getLineDisplayName_(channelToken, userId, groupId);
    if (actorRole !== 'ADMIN') {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⛔ เฉพาะผู้ดูแลระบบ (Admin) เท่านั้นที่อนุมัติหรือแก้ไขแผนงานล่วงหน้าได้ครับ' }]);
      return;
    }

    if (action === 'PLAN_OK') {
      const res = approveAdvancePlan_(taskId, actorName, false);
      if (res.ok) {
        sendLineReply_(channelToken, replyToken, [{
          type: 'text',
          text: '✅ อนุมัติแผนงานเรียบร้อย!\n' + (res.jobCode ? '🏷️ รหัสงาน: ' + res.jobCode + '\n' : '') + '📝 รายการ: ' + res.taskDesc + '\n🤝 ส่งการ์ดมอบหมายเข้า LINE: ' + res.assigneeDisplay + ' แล้วครับ'
        }]);
      } else if (res.reason === 'ALREADY_PROCESSED') {
        sendLineReply_(channelToken, replyToken, [{ type: 'text', text: 'ℹ️ แผนงานนี้ถูกดำเนินการไปแล้ว (สถานะปัจจุบัน: ' + formatLineStatus_(res.currentStatus) + ')' }]);
      } else {
        sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ ไม่พบแผนงานนี้ในระบบ' }]);
      }
      return;
    }

    if (action === 'PLAN_NO') {
      const res = rejectAdvancePlan_(taskId, actorName);
      if (res.ok) {
        sendLineReply_(channelToken, replyToken, [{
          type: 'text',
          text: '❌ ไม่อนุมัติ / ตีกลับแผนงานเรียบร้อย\n' + (res.jobCode ? '🏷️ รหัสงาน: ' + res.jobCode + '\n' : '') + '📝 รายการ: ' + res.taskDesc + '\nระบบได้แจ้งกลับหัวหน้างานที่เสนอแผนแล้วครับ'
        }]);
      } else if (res.reason === 'ALREADY_PROCESSED') {
        sendLineReply_(channelToken, replyToken, [{ type: 'text', text: 'ℹ️ แผนงานนี้ถูกดำเนินการไปแล้ว (สถานะปัจจุบัน: ' + formatLineStatus_(res.currentStatus) + ')' }]);
      } else {
        sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ ไม่พบแผนงานนี้ในระบบ' }]);
      }
      return;
    }

    if (action === 'PLAN_EDIT') {
      const planEditToken = 'LPEDIT_' + Date.now();
      cache.put(planEditToken, JSON.stringify({
        taskId: taskId,
        chatId: chatId,
        actorName: actorName,
        actorRole: actorRole
      }), 1800);
      const editUrl = buildLiffPickerUrl_('planEditToken=' + encodeURIComponent(planEditToken));
      if (!editUrl) {
        sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ กรุณาตั้งค่า LINE LIFF ID หรือ Web App URL ในหน้าตั้งค่าก่อนใช้งานครับ' }]);
        return;
      }
      sendLineReply_(channelToken, replyToken, [{
        type: 'flex',
        altText: 'แก้ไขและอนุมัติแผนงานล่วงหน้า (LIFF)',
        contents: {
          type: 'bubble',
          body: {
            type: 'box',
            layout: 'vertical',
            spacing: 'sm',
            contents: [
              { type: 'text', text: '✏️ แก้ไขแผนงานล่วงหน้า', weight: 'bold', size: 'md', color: '#0f172a' },
              { type: 'text', text: 'กดปุ่มด้านล่างเพื่อแก้ไขรายละเอียด/ทีมช่าง และอนุมัติส่งให้ช่างทันที', size: 'xs', color: '#475569', wrap: true },
              {
                type: 'button',
                style: 'primary',
                color: '#059669',
                height: 'md',
                margin: 'md',
                action: { type: 'uri', label: '✏️ เปิดหน้าแก้ไขแผนงาน (LIFF)', uri: editUrl }
              }
            ]
          }
        }
      }]);
      return;
    }
  }

  // 4.5.7 เตะเซสชันเว็บแอปออกจากระบบทันที (Security Alert Card: REVOKE_SESS|<token>)
  if (action === 'REVOKE_SESS') {
    const targetToken = parts[1] || '';
    const actorStaff = findStaffByLineId_(userId);
    const res = revokeSessionByLine_(targetToken, actorStaff);
    sendLineReply_(channelToken, replyToken, [{ type: 'text', text: (res && res.message) || 'ดำเนินการเรียบร้อยครับ' }]);
    return;
  }

  // 4.5.6 หัวหน้างาน / Admin อนุมัติหรือปฏิเสธคำขอ OT จากการ์ดแจ้งเตือน LINE
  if (action === 'OT_OK' || action === 'OT_NO') {
    const attId = parts[1];
    const actorStaff = findStaffByLineId_(userId);
    const actorRole = actorStaff ? String(actorStaff.role || '').toUpperCase() : '';
    const actorName = actorStaff ? actorStaff.name : getLineDisplayName_(channelToken, userId, groupId);
    if (actorRole !== 'ADMIN' && actorRole !== 'SUPERVISOR') {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⛔ เฉพาะหัวหน้างานหรือผู้ดูแลระบบ (Admin) เท่านั้นที่อนุมัติหรือปรับลด OT ได้ครับ' }]);
      return;
    }
    const decision = (action === 'OT_OK') ? 'APPROVED' : 'REJECTED';
    const res = reviewAttendanceOtCore_(attId, decision, '', actorName, { notifyStaff: true });
    if (res && res.ok) {
      const msg = decision === 'APPROVED'
        ? ('✅ อนุมัติ OT เรียบร้อย!\n👷 ช่าง: ' + res.staffName + '\n📅 วันที่: ' + res.dateIso + '\n⏰ เวลาออก: ' + res.effectiveOutTime + ' น.\nระบบแจ้งผลให้ช่างทราบแล้วครับ')
        : ('🏠 ปรับเป็นเลิกงานปกติเรียบร้อย (ไม่คิด OT)!\n👷 ช่าง: ' + res.staffName + '\n📅 วันที่: ' + res.dateIso + '\n⏰ ปรับเวลาออกเป็น: ' + res.effectiveOutTime + ' น.\nระบบแจ้งผลให้ช่างทราบแล้วครับ');
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: msg }]);
    } else {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ ไม่พบรายการลงเวลา OT นี้ในระบบ' }]);
    }
    return;
  }

  // 4.6 คำสั่งจาก "เมนู" (งานด่วน / เกินกำหนด / ชื่อช่าง / รอตรวจรับ / ติดขัด / สรุปวันนี้ / งานฉัน / แผนล่วงหน้า / ลงเวลา / เบิกเงิน)
  if (action === 'MENU_ACT') {
    const queryType = parts[1];
    const senderStaff = findStaffByLineId_(userId);
    const senderName = senderStaff ? senderStaff.name : getLineDisplayName_(channelToken, userId, groupId);
    const senderRole = senderStaff ? String(senderStaff.role || '').toUpperCase() : 'STAFF';
    const isSup = (senderRole === 'ADMIN' || senderRole === 'SUPERVISOR');
    const isGroup = Boolean(groupId);
    if (queryType === 'BY_STAFF') {
      replyMenuStaffPicker_(channelToken, replyToken);
    } else if (queryType === 'PLAN_ADVANCE') {
      replyAdvancePlanLauncher_(channelToken, replyToken, chatId, userId, senderStaff, senderName, '');
    } else if (queryType === 'URGENT_SUP' || queryType === 'OVERDUE_SUP') {
      if (!isSup) {
        sendLineReply_(channelToken, replyToken, [{
          type: 'text',
          text: '⛔ ปุ่มแถวนี้สงวนสิทธิ์เฉพาะหัวหน้างาน / Admin เท่านั้นครับ\n💡 หากต้องการดูงานของตัวเอง สามารถพิมพ์คำว่า "งานของฉัน" หรือ "เมนู" ได้เลยครับ'
        }]);
        return;
      }
      replyMenuQuery_(channelToken, replyToken, queryType === 'URGENT_SUP' ? 'URGENT' : 'OVERDUE', senderStaff, isGroup);
    } else if (queryType === 'OPEN_CAMERA') {
      const psLiffId = String(getSettingsMap_()['PHOTO_STAMP_LIFF_ID'] || '').trim();
      if (psLiffId) {
        sendLineReply_(channelToken, replyToken, [{
          type: 'flex',
          altText: 'เปิดหน้าถ่ายรูปทำงาน (LIFF)',
          contents: {
            type: 'bubble',
            body: {
              type: 'box',
              layout: 'vertical',
              spacing: 'sm',
              contents: [
                { type: 'text', text: '📷 ถ่ายรูปทำงาน & ประทับตรา', weight: 'bold', size: 'md', color: '#0f172a' },
                { type: 'button', style: 'primary', color: '#0284c7', height: 'md', margin: 'md', action: { type: 'uri', label: '📷 เปิดกล้องส่งงาน (LIFF)', uri: 'https://liff.line.me/' + encodeURIComponent(psLiffId) + '?tab=PROGRESS' } }
              ]
            }
          }
        }]);
      } else {
        sendLineReply_(channelToken, replyToken, [{
          type: 'text',
          text: '⚠️ ยังไม่ได้ตั้งค่า Photo Stamp LIFF ID ในหน้า "⚙️ ตั้งค่า & ทีมงาน" ครับ (หรือส่งภาพตรงเข้ามาในแชทนี้ได้เลย)'
        }]);
      }
    } else if (queryType === 'TODAY_ATTENDANCE') {
      if (!isSup) {
        sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⛔ เมนูสรุปลงเวลาทั้งทีม สงวนสิทธิ์เฉพาะหัวหน้างาน / Admin ครับ' }]);
        return;
      }
      replyTodayAttendanceSummary_(channelToken, replyToken);
    } else if (queryType === 'MY_ACTION_INBOX') {
      replyWorkerActionInbox_(channelToken, replyToken, senderStaff, senderName);
    } else if (queryType === 'RED_FLAG') {
      if (!isSup) {
        sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⛔ เมนู Red Flag สงวนสิทธิ์เฉพาะหัวหน้างาน / Admin ครับ' }]);
        return;
      }
      replyRedFlagActionInbox_(channelToken, replyToken, parts[2] || 'ALL');
    } else if (queryType === 'GROUP_ATT') {
      sendLineReply_(channelToken, replyToken, [buildAttendanceGroupFlex_(false)]);
    } else if (queryType === 'GROUP_FIN') {
      sendLineReply_(channelToken, replyToken, [buildFinanceGroupFlex_(false, isSup)]);
    } else {
      replyMenuQuery_(channelToken, replyToken, queryType, senderStaff, isGroup);
    }
    return;
  }

  // 4.7 เลือกชื่อช่างจากเมนู "ดูงานตามชื่อช่าง"
  if (action === 'MENU_STAFF') {
    replyMenuTasksByStaff_(channelToken, replyToken, parts[1], senderStaff);
    return;
  }
}

// ============================================================================
// 5. ATTENDANCE & GENERAL DISBURSEMENT (มา / กลับ / ลาป่วย / ลากิจ / อื่นๆ & เบิกทั่วไป)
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
    'ATT-' + tsCode, staffName, userId, actionType, driveFileId, driveFileUrl, note || '', now
  ]);

  const iconMap = {
    'มา': '🟢',
    'Clock in': '🟢',
    'กลับ': '🔴',
    'Clock out': '🔴',
    'ลาป่วย': '🤒',
    'ลากิจ': '📝',
    'อื่นๆ': '📌'
  };
  const icon = iconMap[actionType] || '🕒';
  const reply =
    icon + ' บันทึก "' + actionType + '" สำเร็จ\n' +
    '👷 ชื่อ: ' + staffName + '\n' +
    '🕒 เวลา: ' + now +
    (note ? '\n💬 รายละเอียด: ' + note : '') +
    (driveFileUrl ? '\n📷 ดูภาพ: ' + driveFileUrl : '');
  sendLineReply_(channelToken, replyToken, [{ type: 'text', text: reply }]);

  // กฎ 4a.ii & 4c: แจ้งการมาทำงานส่งเฉพาะหัวหน้างานที่มอบหมายงานให้ช่างคนนั้นเท่านั้น (ห้ามส่งไปที่ Admin!)
  const supIds = resolveAttendanceSupervisorIds_(staffName);
  supIds.forEach(sid => {
    if (sid && sid !== chatId) {
      try { sendLinePush_(channelToken, sid, [{ type: 'text', text: reply }]); } catch (e) {}
    }
  });
}

function finalizeGeneralFinanceTag_(channelToken, replyToken, chatId, draft) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
  const now = formatDateTime_(new Date());
  const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  const folderInfo = createDriveFolderForMainTask_(0, 'การเบิกเงินและจัดซื้อ');

  let driveFileId = '', driveFileUrl = '';
  if (draft.photoMsgId) {
    const saved = saveLinePhotoToDrive_(channelToken, draft.photoMsgId, folderInfo.id, 'FIN_' + draft.tag);
    if (saved) { driveFileId = saved.id; driveFileUrl = saved.url; }
  }

  logSheet.appendRow([
    'LOG-FIN-' + tsCode, 'FINANCE', 'FINANCE', draft.tag, draft.tag,
    draft.note || ('บันทึกกลุ่มการเบิกเงิน (ทั่วไป/เติมน้ำมัน) ผ่าน LINE OA: ' + draft.tag),
    draft.senderName,
    JSON.stringify(driveFileId ? [driveFileId] : []),
    JSON.stringify(driveFileUrl ? [driveFileUrl] : []),
    now
  ]);
  invalidateStaffWorkloadCache_();

  // กฎข้อ 2: กลุ่มการเบิกเงินใช้พื้นหลังเหลืองตัวอักษรดำ (ขอโอนเงิน = แดงเข้ม, โอนเงินเรียบร้อย = เขียวเข้ม)
  const isTransfer = (draft.tag === 'โอนเงินมาหน่อย');
  const isTransferDone = (draft.tag === 'โอนเงินเรียบร้อย');
  const txtColor = isTransfer ? '#991b1b' : (isTransferDone ? '#166534' : '#000000');
  const theme = getTagHeaderTheme_(draft.tag);
  const bodyRows = [
    { type: 'text', text: '💰 หมวด: การเบิกเงิน / จัดซื้อทั่วไป (เติมน้ำมัน)', weight: 'bold', size: 'sm', wrap: true, color: txtColor },
    { type: 'text', text: '📌 สถานะ: ' + draft.tag, size: 'sm', weight: 'bold', color: txtColor, margin: 'xs', wrap: true },
    { type: 'text', text: '👤 ผู้บันทึก: ' + draft.senderName, size: 'xs', color: txtColor, margin: 'xs' },
    { type: 'text', text: '🕒 เวลา: ' + now, size: 'xs', color: txtColor, margin: 'xs' }
  ];
  if (draft.note) bodyRows.push({ type: 'text', text: '💬 รายละเอียด: ' + draft.note, size: 'xs', wrap: true, color: txtColor, margin: 'xs' });
  if (driveFileUrl) bodyRows.push({ type: 'text', text: '📷 แนบหลักฐานลง Drive เรียบร้อย', size: 'xs', weight: 'bold', color: txtColor, margin: 'xs' });

  const bubble = {
    type: 'bubble',
    header: {
      type: 'box',
      layout: 'vertical',
      backgroundColor: '#facc15',
      contents: [
        { type: 'text', text: theme.icon + ' ' + draft.tag, color: txtColor, weight: 'bold', size: 'md', wrap: true }
      ]
    },
    body: {
      type: 'box',
      layout: 'vertical',
      backgroundColor: '#fef08a',
      contents: bodyRows
    }
  };
  if (folderInfo && folderInfo.url && String(folderInfo.url).startsWith('https://')) {
    bubble.footer = {
      type: 'box',
      layout: 'vertical',
      backgroundColor: '#fef08a',
      contents: [{
        type: 'button',
        style: 'secondary',
        height: 'sm',
        action: { type: 'uri', label: '📁 เปิดโฟลเดอร์หลักฐานการเบิกเงิน', uri: folderInfo.url }
      }]
    };
  }

  const flexMsg = { type: 'flex', altText: truncateStr_(draft.tag + ' โดย ' + draft.senderName, 300), contents: bubble };
  sendLineReply_(channelToken, replyToken, [flexMsg]);

  // กฎ 4a.iii & 4b: เบิกเงินทั่วไป (ไม่ผูกงาน) -> ส่งเฉพาะ Admin ที่ทำหน้าที่อนุมัติ
  const pushMsgs = [flexMsg];
  if (driveFileId) {
    const thumb = 'https://drive.google.com/thumbnail?id=' + driveFileId + '&sz=w1000';
    pushMsgs.push({ type: 'image', originalContentUrl: thumb, previewImageUrl: thumb });
  }
  getSheetObjects_(SHEETS.STAFF).forEach(s => {
    if (!isTrue_(s.is_active) || !isValidLineTargetId_(s.line_user_id)) return;
    if (String(s.role || '').trim().toUpperCase() !== 'ADMIN') return;
    const aid = String(s.line_user_id).trim();
    if (aid && aid !== chatId) {
      try {
        sendLinePush_(channelToken, aid, pushMsgs);
      } catch (e) {
        try { sendLinePush_(channelToken, aid, [flexMsg]); } catch (e2) {}
      }
    }
  });
}

// ============================================================================
// 6. SCHEDULED TRIGGERS (07:30 DAILY SUMMARY & 15-MIN PRE-JOB / DELAY / COMPLETION)
// ============================================================================
function sendDailyScheduleSummary() {
  const settings = getSettingsMap_();
  if (!isLinePushActive_(settings)) {
    warmPeriodicCaches_(settings);
    return;
  }
  const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  const groupId = String(settings['LINE_GROUP_ID'] || '').trim();

  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const openTasks = getActiveSubTasks_()
    .filter(t => t.status !== 'เสร็จสิ้น' && t.status !== 'ยกเลิก');
  const staffList = getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active));

  // ส่งตารางงานส่วนตัวให้ช่างแต่ละคนที่มี LINE User ID (รวมงานที่ทำเป็นทีมด้วย)
  staffList.forEach(st => {
    if (!st.line_user_id) return;
    const myTasks = openTasks.filter(t => isAssignedTo_(t.assignee, st.name));
    if (myTasks.length === 0) return;

    let msg = '🌅 ตารางงานประจำวัน (' + today + ')\n👷 ช่าง: ' + st.name + '\n━━━━━━━━━━━━━━━\n';
    myTasks.slice(0, 15).forEach((t, idx) => {
      const sch = t.scheduled_at ? ' [นัด ' + String(t.scheduled_at).slice(0, 16) + ']' : '';
      msg += (idx + 1) + '. [' + formatLineStatus_(t.status) + '] ' + t.description + sch + '\n';
    });
    if (myTasks.length > 15) msg += '...และอีก ' + (myTasks.length - 15) + ' รายการ\n';
    msg += '\n💡 ส่งรูปภาพแล้วกดปุ่ม Clock in เมื่อเริ่มงาน และ เสร็จสิ้น เมื่อจบงานครับ';
    try { sendLinePush_(channelToken, String(st.line_user_id).trim(), [{ type: 'text', text: msg }]); } catch (e) {}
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

  // ลงเวลาเลิกงานอัตโนมัติหลัง 22:00 น. ให้พนักงานที่กด "มา" แต่ลืมกด "กลับ" (ไม่ต้องพึ่ง LINE Push)
  try {
    if (typeof maybeAutoClockOutMissingStaff_ === 'function') maybeAutoClockOutMissingStaff_(settings);
  } catch (e) {}

  if (!isLinePushActive_(settings)) {
    warmPeriodicCaches_(settings);
    return;
  }
  const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  const groupId = String(settings['LINE_GROUP_ID'] || '').trim();

  const data = getSheetValues_(SHEETS.SUB_TASKS);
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
    const mtObj = mainMap[row[1]];
    if (!mtObj || !isTrue_(mtObj.is_active)) continue;
    const status = String(row[6] || '').trim();
    if (status === 'เสร็จสิ้น' || status === 'ยกเลิก') continue;

    // 0) ตรวจสอบแผนงานล่วงหน้า (รออนุมัติแผน): หากถึง/เลยเวลาตัดรอบ (เช่น 21:00 น.) แล้ว Admin ยังไม่กด -> ส่งให้ช่างอัตโนมัติ!
    if (status === 'รออนุมัติแผน') {
      const cutoffRaw = String(row[23] || '').trim();
      if (cutoffRaw) {
        const cutoffDate = new Date(cutoffRaw.replace(' ', 'T'));
        if (!isNaN(cutoffDate.getTime()) && now.getTime() >= cutoffDate.getTime()) {
          try { approveAdvancePlan_(row[0], 'ระบบส่งอัตโนมัติตามกำหนดเวลา', true); } catch (e) { Logger.log('auto approve warn: ' + e.message); }
        }
      }
      continue;
    }

    const taskDesc = row[3];
    const assignee = row[4];
    const remarks = row[9];
    const scheduledRaw = row[12];
    const leadType = String(row[13] || 'NONE');
    const notifiedPreRaw = String(row[14] || '').trim().toUpperCase();
    const notifiedPreDone = (row[14] === true || notifiedPreRaw === 'TRUE' || notifiedPreRaw === 'ALL_SENT');
    const notified1DSent = (notifiedPreRaw === '1D_SENT');
    const notifiedDelay = isTrue_(row[15]);
    const notifiedComp = isTrue_(row[16]);
    const mt = mainMap[row[1]];
    const mtTitle = mt ? (mt.seq_no + '. ' + mt.title) : row[1];
    const techLineIds = parseAssignees_(assignee).map(n => staffMap[n]).filter(Boolean);

    if (!scheduledRaw) continue;
    const schedDate = new Date(String(scheduledRaw).replace(' ', 'T'));
    if (isNaN(schedDate.getTime())) continue;

    const diffMins = (schedDate.getTime() - now.getTime()) / 60000;

    // A) แจ้งเตือนงานล่วงหน้า (Pre-Job Reminder) — รองรับทั้ง 1D_AND_1H (เตือน 1 วัน + 1 ชม.), 1_DAY, 1_HOUR, EVENING_BEFORE
    if (!notifiedPreDone && leadType !== 'NONE') {
      let shouldNotify = false;
      let nextPreFlag = true;
      let preHeaderLabel = '🔔 แจ้งเตือนงานนัดหมายล่วงหน้า (Pre-Job Reminder)';
      if (leadType === '1D_AND_1H') {
        if (!notified1DSent && diffMins <= 1440 && diffMins > 90) {
          shouldNotify = true;
          nextPreFlag = '1D_SENT';
          preHeaderLabel = '🗓️ เตือนงานนัดหมายพรุ่งนี้ (ล่วงหน้า 1 วัน)';
        } else if (diffMins <= 60 && diffMins > 0) {
          shouldNotify = true;
          nextPreFlag = true;
          preHeaderLabel = '⏰ เตือนงานนัดหมายใกล้ถึงเวลา (อีก 1 ชั่วโมง)';
        }
      } else if (leadType === '1_HOUR' && diffMins <= 60 && diffMins > 0) {
        shouldNotify = true;
      } else if (leadType === '1_DAY' && diffMins <= 1440 && diffMins > 0) {
        shouldNotify = true;
      } else if (leadType === 'EVENING_BEFORE') {
        const tomorrow = new Date(now);
        tomorrow.setDate(tomorrow.getDate() + 1);
        if (schedDate.toDateString() === tomorrow.toDateString() && nowHour >= 17 && nowHour <= 19) shouldNotify = true;
      }

      if (shouldNotify) {
        const preMsg =
          preHeaderLabel + '\n' +
          '━━━━━━━━━━━━━━━\n' +
          (row[21] ? '🏷️ รหัสงาน: ' + row[21] + '\n' : '') +
          '📂 งานหลัก: ' + mtTitle + '\n' +
          '📝 รายการ: ' + taskDesc + '\n' +
          (row[19] ? '📍 สถานที่: ' + row[19] + '\n' : '') +
          '👷 ผู้รับผิดชอบ: ' + formatAssigneesDisplay_(assignee) + '\n' +
          '⏰ เวลานัดหมาย: ' + String(scheduledRaw) + '\n' +
          (remarks ? '💬 หมายเหตุ: ' + remarks + '\n' : '') +
          (mt && mt.drive_folder_url ? '📁 โฟลเดอร์รูป: ' + mt.drive_folder_url : '');

        techLineIds.forEach(uid => {
          try { sendLinePush_(channelToken, uid, [{ type: 'text', text: preMsg }]); } catch (e) {}
        });
        if (!techLineIds.length && groupId) {
          try { sendLinePush_(channelToken, groupId, [{ type: 'text', text: preMsg }]); } catch (e) {}
        }
        markSubTaskNotified_(row[0], 15, nextPreFlag);
      }
    }

    // B) แจ้งเตือนงานล่าช้า (Delay Alert: เลยเวลานัดเกิน 15 นาที แต่ยังไม่เริ่มทำ)
    if (!notifiedDelay && (status === 'รอดำเนินการ' || status === 'นัดหมายล่วงหน้า') && diffMins <= -15) {
      const delayMsg =
        '⚠️ แจ้งเตือนงานล่าช้า (Delay Alert)\n' +
        '📝 งาน: ' + taskDesc + '\n' +
        '👷 ช่าง: ' + formatAssigneesDisplay_(assignee) + '\n' +
        '⏰ เลยเวลานัดหมาย (' + String(scheduledRaw) + ') เกิน 15 นาทีแล้วยังไม่เริ่มดำเนินการ';
      if (groupId) sendLinePush_(channelToken, groupId, [{ type: 'text', text: delayMsg }]);
      markSubTaskNotified_(row[0], 16, true);
    }

    // C) แจ้งเตือนปิดงานและอัปโหลดหลักฐาน (Job Completion Reminder: เลยเวลานัดเกิน 4 ชม.)
    if (!notifiedComp && diffMins <= -240) {
      const compMsg =
        '📷 เตือนปิดงานและส่งภาพหลักฐาน (Job Completion Reminder)\n' +
        '📝 งาน: ' + taskDesc + '\n' +
        '👷 ช่าง: ' + formatAssigneesDisplay_(assignee) + '\n' +
        'หากดำเนินการเสร็จแล้ว กรุณาส่งภาพถ่ายหลังทำเข้ามาใน LINE นี้แล้วกดปุ่ม "เสร็จแล้วคับ" ครับ';
      if (techLineIds.length) {
        techLineIds.forEach(uid => {
          try { sendLinePush_(channelToken, uid, [{ type: 'text', text: compMsg }]); } catch (e) {}
        });
      } else if (groupId) {
        sendLinePush_(channelToken, groupId, [{ type: 'text', text: compMsg }]);
      }
      markSubTaskNotified_(row[0], 17, true);
    }
  }

  // เตือนซ้ำรายการค้างรอหัวหน้าจัดการ (Red Flag Digest: ค่าเริ่มต้น 11:30 & 16:30 น. เฉพาะเมื่อมีรายการค้างจริง)
  try {
    if (typeof maybeSendScheduledRedFlagDigest_ === 'function') maybeSendScheduledRedFlagDigest_(settings);
  } catch (e) {}

  // สรุปงานประจำวันส่งเข้า LINE หัวหน้างาน (ทำงานเฉพาะเมื่อตั้งเวลา ROUTINE_SUMMARY_TIME ใน Settings)
  try {
    if (typeof maybeSendDailyRoutineSummary_ === 'function') maybeSendDailyRoutineSummary_(settings);
  } catch (e) {}

  // รายงานสรุปประจำสัปดาห์อัตโนมัติส่งเข้า LINE Admin (ค่าเริ่มต้น: ทุกวันเสาร์ 18:00 น.)
  try {
    if (typeof maybeSendWeeklyExecutiveReport_ === 'function') maybeSendWeeklyExecutiveReport_(settings);
  } catch (e) {}

  // อุ่นแคชข้อมูลหน้าเว็บ Dashboard, หน้า LIFF Photo Stamp และเมนูค้นหางาน LINE ล่วงหน้า (Keep-Warm ทุก 15 นาที แคชอายุ 20 นาที)
  warmPeriodicCaches_(settings);
}

function warmPeriodicCaches_(settings) {
  try {
    // สร้างใหม่ทุกรอบ (ไม่ใช้ของเดิมที่ยังไม่หมดอายุ) เพื่อให้แคชอายุ 20 นาทีไม่ขาดช่วงก่อนรอบถัดไป
    if (typeof psGetSharedBootstrapBundle_ === 'function') psGetSharedBootstrapBundle_(true);
    if (typeof getFastOpenTasksForLine_ === 'function') getFastOpenTasksForLine_(true);
    if (typeof buildDashboardCoreData_ === 'function') buildDashboardCoreData_(settings || getSettingsMap_(), true);
  } catch (e) {}
}

/** บันทึกว่าแจ้งเตือนงานนี้แล้ว โดยหาแถวจากรหัสงานใหม่ เพราะแถวอาจเลื่อนระหว่างส่ง LINE */
function markSubTaskNotified_(taskId, col, value) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.SUB_TASKS);
  try {
    acquireScriptLock_(20000);
    try {
      const found = findRowById_(sheet, taskId);
      if (found) sheet.getRange(found.rowIdx, col).setValue(value);
    } finally {
      releaseScriptLock_();
    }
  } catch (e) {
    // รอล็อกไม่ไหว: ข้ามไปก่อน ไม่ให้งานอื่นในรอบเดียวกันหยุดตาม
    Logger.log('markSubTaskNotified_ warn: ' + e.message);
  }
}

// ============================================================================
// 7. ADMIN SETUP RPCs (SET LINE WEBHOOK & AUTO TRIGGERS)
// ============================================================================
function setLineWebhook(token, webAppUrl) {
  requireAuth_(token, 'SUPERVISOR');
  const settings = getSettingsMap_();
  const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  const url = String(webAppUrl || settings['WEB_APP_URL'] || '').trim();
  if (!channelToken) throw new Error('กรุณากรอก LINE Channel Access Token และกดบันทึกก่อน');
  if (!url || !url.startsWith('https://')) throw new Error('กรุณาระบุ Web App URL (https://script.google.com/...)');

  setSettingValue_('WEB_APP_URL', url);
  setSettingValue_('LINE_ENABLED', 'TRUE');
  invalidateStaffWorkloadCache_();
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
  requireAuth_(token, 'SUPERVISOR');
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
function finalizeNewJobFromLine_(channelToken, replyToken, state) {
  ensureSubTasksExtraColumns_();
  const assigneeName = state.assigneeName || '';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const subSheet = ss.getSheetByName(SHEETS.SUB_TASKS);
  const logSheet = ss.getSheetByName(SHEETS.TASK_LOGS);
  const now = formatDateTime_(new Date());

  // โหลดรูปจาก LINE ลง Drive ก่อนขอล็อก เพื่อไม่ให้คนอื่นต้องรอ
  const folderInfo = ensureMainTaskFolder_(state.mainTaskId);
  let driveFileId = '', driveFileUrl = '';
  if (state.photoMsgId) {
    const saved = saveLinePhotoToDrive_(channelToken, state.photoMsgId, folderInfo.id, state.mainTaskId + '_หน้างาน');
    if (saved) { driveFileId = saved.id; driveFileUrl = saved.url; }
  }

  let subNo, taskId, jobCode;
  acquireScriptLock_(20000);
  try {
    const siblings = getSheetObjects_(SHEETS.SUB_TASKS).filter(t => t.main_task_id === state.mainTaskId);
    subNo = siblings.reduce((m, x) => Math.max(m, Number(x.sub_no) || 0), 0) + 1;
    taskId = 'T-' + state.mainTaskId.replace('MT-', '') + '-' + padZero_(subNo, 2) + '-' + String(Date.now()).slice(-3);
    jobCode = normalizeJobCode_(state.jobCode) || generateNextJobCode_();

    subSheet.appendRow([
      taskId, state.mainTaskId, subNo, state.description, assigneeName,
      'ปกติ', 'รอดำเนินการ', 0, state.dueDate || '', 'เปิดงานผ่าน LINE OA',
      now, now, '', 'NONE', false, false, false, 0, driveFileUrl, state.location || '', false,
      jobCode, '', '', state.senderName || ''
    ]);
    invalidateStaffWorkloadCache_();

    if (driveFileId) {
      const tsCode = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
      logSheet.appendRow([
        'LOG-LN-' + tsCode, taskId, state.mainTaskId, 'ก่อนดำเนินการ', 'รอดำเนินการ',
        'ภาพหน้างานเริ่มต้น (เปิดงานจาก LINE OA)', state.senderName,
        JSON.stringify([driveFileId]), JSON.stringify([driveFileUrl]), now
      ]);
    }
  } finally {
    releaseScriptLock_();
  }

  // ตอบกลับด้วย Flex Card สีเหลือง (รอเริ่มงาน) — รองรับทั้ง replyToken และ Push จาก LINE LIFF
  const replyCard = buildStatusResponseFlex_({
    title: '✅ เพิ่มงานใหม่เข้าระบบเรียบร้อย',
    mainTaskTitle: state.mainTaskTitle,
    taskDesc: subNo + '. ' + state.description,
    jobCode: jobCode,
    location: state.location || '',
    dueDate: state.dueDate || '',
    assignee: formatAssigneesDisplay_(assigneeName),
    status: 'รอเริ่มงาน',
    progress: 0,
    note: '',
    updatedBy: state.senderName,
    folderUrl: folderInfo.url,
    photoUploaded: Boolean(driveFileUrl)
  });
  if (replyToken) {
    sendLineReply_(channelToken, replyToken, [replyCard]);
  } else if (channelToken && state.chatId) {
    try { sendLinePush_(channelToken, state.chatId, [replyCard]); } catch (e) {}
  }

  // แจ้งเตือนงานใหม่ไปยัง LINE ส่วนตัวของช่าง + หัวหน้างานผู้มอบหมาย + Admin (พร้อมภาพหน้างาน)
  sendNotification_({
    taskId: taskId,
    event: '🆕 มอบหมายงานใหม่ (New Job Ticket)',
    mainTaskTitle: state.mainTaskTitle,
    taskDesc: state.description,
    jobCode: jobCode,
    location: state.location || '',
    dueDate: state.dueDate || '',
    assignee: assigneeName || 'ยังไม่ระบุ',
    status: 'รอเริ่มงาน',
    statusTag: 'เปิดงานใหม่',
    priority: 'ปกติ',
    note: 'เปิดงานผ่าน LINE OA',
    updatedBy: state.senderName,
    assignedBy: state.senderName || '',
    notifyCategory: 'NEW_JOB',
    includeAdmins: true,
    folderUrl: folderInfo.url,
    photoFileId: driveFileId,
    notifyAssigneeDirect: true
  });

  return { taskId: taskId, jobCode: jobCode };
}

function formatLineStatus_(status) {
  const s = String(status || '').trim();
  if (s === 'รอดำเนินการ') return 'รอเริ่มงาน';
  if (s === 'รอตัดสินใจ') return 'ติดปัญหา (รอตัดสินใจ)';
  return s || 'รอเริ่มงาน';
}

/** วันที่กำหนดเสร็จสำหรับแสดงในการ์ด เช่น 28/12/2569 (รับได้ทั้ง Date จากชีตและข้อความ yyyy-MM-dd) */
function formatDueDateThai_(dueDate) {
  const iso = wrExtractDateIso_(dueDate);
  if (!iso) return String(dueDate || '');
  const p = iso.split('-');
  return p[2] + '/' + p[1] + '/' + (Number(p[0]) + 543);
}

function getLineStatusTheme_(status, dueDate) {
  const raw = String(status || '').trim();
  const display = formatLineStatus_(raw);
  const todayIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const dueIso = wrExtractDateIso_(dueDate);
  const isOverdue = Boolean(dueIso && dueIso < todayIso && !raw.includes('เสร็จสิ้น') && !raw.includes('ปิดงาน') && !raw.includes('ยกเลิก'));

  // สีน้ำเงินอมม่วง = รออนุมัติแผนล่วงหน้า
  if (raw.includes('รออนุมัติแผน')) {
    return { headerBg: '#4f46e5', bodyBg: '#eef2ff', textColor: '#3730a3', label: 'รออนุมัติแผน' };
  }
  // สีฟ้าอมเขียว = นัดหมายล่วงหน้าข้ามวัน
  if (raw.includes('นัดหมายล่วงหน้า')) {
    return { headerBg: '#0891b2', bodyBg: '#ecfeff', textColor: '#155e75', label: 'นัดหมายล่วงหน้า' };
  }
  // สีเทา = ยกเลิกงาน
  if (raw.includes('ยกเลิก')) {
    return { headerBg: '#64748b', bodyBg: '#f1f5f9', textColor: '#334155', label: display };
  }
  // สีแดง = เกินกำหนด / ติดปัญหา
  if (isOverdue || raw.includes('เกินกำหนด') || raw.includes('ติดปัญหา')) {
    return { headerBg: '#dc2626', bodyBg: '#fee2e2', textColor: '#991b1b', label: isOverdue ? (display + ' (เกินกำหนด)') : display };
  }
  // สีเขียว = ปิดงาน / เสร็จสิ้น
  if (raw.includes('เสร็จสิ้น') || raw.includes('ปิดงาน')) {
    return { headerBg: '#16a34a', bodyBg: '#dcfce7', textColor: '#166534', label: display };
  }
  // สีชมพู = รอตรวจรับ
  if (raw.includes('รอตรวจรับ')) {
    return { headerBg: '#db2777', bodyBg: '#fce7f3', textColor: '#9d174d', label: display };
  }
  // สีส้ม = รออะไหล่
  if (raw.includes('รออะไหล่')) {
    return { headerBg: '#ea580c', bodyBg: '#ffedd5', textColor: '#9a3412', label: display };
  }
  // สีฟ้า = กำลังดำเนินการ (รอดำเนินการต่อ)
  if (raw.includes('กำลังดำเนินการ')) {
    return { headerBg: '#0284c7', bodyBg: '#e0f2fe', textColor: '#075985', label: display };
  }
  // สีเหลือง = รอเริ่มงาน
  if (raw.includes('รอเริ่มงาน') || raw.includes('รอดำเนินการ')) {
    return { headerBg: '#ca8a04', bodyBg: '#fef9c3', textColor: '#854d0e', label: 'รอเริ่มงาน' };
  }
  // สีม่วงแดง = ติดปัญหา (รอตัดสินใจ)
  if (raw.includes('รอตัดสินใจ')) {
    return { headerBg: '#7c3aed', bodyBg: '#f3e8ff', textColor: '#5b21b6', label: display };
  }
  return { headerBg: '#475569', bodyBg: '#f1f5f9', textColor: '#334155', label: display };
}

function buildStatusResponseFlex_(info) {
  const combinedHint = (String(info.statusTag || '') + ' ' + String(info.status || '') + ' ' + String(info.title || '') + ' ' + String(info.event || '')).trim();
  const isTransferReq = Boolean(info.isTransferRequest || combinedHint.includes('โอนเงินมาหน่อย') || combinedHint.includes('ขอโอนเงิน'));
  const isTransferDone = Boolean(!isTransferReq && combinedHint.includes('โอนเงินเรียบร้อย'));
  const isFinance = Boolean(
    info.isFinance || isTransferReq || isTransferDone ||
    combinedHint.includes('ขอซื้ออะไหล่') || combinedHint.includes('อนุมัติให้ซื้อของ') ||
    combinedHint.includes('อนุมัติซื้ออะไหล่') || combinedHint.includes('ไม่อนุมัติซื้ออะไหล่') ||
    combinedHint.includes('รับของเรียบร้อย') || combinedHint.includes('การเบิกเงิน')
  );

  // กฎข้อ 2: กลุ่มการเบิกเงินใช้พื้นหลังเหลืองตัวอักษรดำ (ขอโอนเงิน = แดงเข้ม #991b1b, โอนเงินเรียบร้อย = เขียวเข้ม #166534)
  const finTextColor = isTransferReq ? '#991b1b' : (isTransferDone ? '#166534' : '#000000');
  const theme = isFinance
    ? {
        headerBg: '#facc15',
        headerTextColor: finTextColor,
        bodyBg: '#fef08a',
        textColor: finTextColor,
        label: String(info.statusTag || info.status || 'การเบิกเงิน')
      }
    : Object.assign({ headerTextColor: '#ffffff' }, getLineStatusTheme_(info.status, info.dueDate));

  const bodyRows = [];
  if (info.jobCode) {
    if (info.largeJobCode) {
      // กฎข้อ 3: ขยายรหัสงานให้ใหญ่เด่นชัด เฉพาะการ์ดอนุมัติงานล่วงหน้า (ทั้งฝั่ง Admin และหัวหน้างาน)
      bodyRows.push({
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#eef2ff',
        borderColor: '#4338ca',
        borderWidth: '2px',
        cornerRadius: '10px',
        paddingAll: '10px',
        margin: 'none',
        contents: [
          { type: 'text', text: '🏷️ รหัสงาน', size: 'xs', weight: 'bold', color: '#4338ca', align: 'center' },
          { type: 'text', text: String(info.jobCode), size: '3xl', weight: 'bold', color: '#1e1b4b', align: 'center', margin: 'xs' }
        ]
      });
    } else {
      bodyRows.push({
        type: 'text',
        text: '🏷️ รหัสงาน: ' + info.jobCode + (isFinance ? '' : ' (แปะบนภาพ Timemark เพื่อส่งงานไวขึ้น)'),
        weight: 'bold',
        size: 'xs',
        color: isFinance ? theme.textColor : '#1d4ed8',
        wrap: true
      });
    }
  }
  const cMain = isFinance ? theme.textColor : '#0f172a';
  const cSub = isFinance ? theme.textColor : '#1e293b';
  const cLoc = isFinance ? theme.textColor : '#0369a1';
  const cMuted = isFinance ? theme.textColor : '#334155';
  const cNote = isFinance ? theme.textColor : '#475569';
  const cPhoto = isFinance ? theme.textColor : '#1d4ed8';
  const cBy = isFinance ? theme.textColor : '#64748b';

  bodyRows.push(
    { type: 'text', text: '📂 งานหลัก: ' + (info.mainTaskTitle || '-'), weight: 'bold', size: 'sm', wrap: true, color: cMain, margin: info.jobCode ? 'sm' : 'none' },
    { type: 'text', text: '📝 รายการ: ' + (info.taskDesc || '-'), size: 'sm', wrap: true, margin: 'xs', color: cSub }
  );
  if (info.location) bodyRows.push({ type: 'text', text: '📍 สถานที่: ' + info.location, size: 'xs', wrap: true, margin: 'xs', color: cLoc });
  bodyRows.push({ type: 'text', text: '👷 ผู้รับผิดชอบ: ' + formatAssigneesDisplay_(info.assignee), size: 'xs', wrap: true, margin: 'xs', color: cMuted });
  bodyRows.push({ type: 'text', text: '📊 สถานะ: ' + theme.label + (info.progress !== undefined ? ' (' + info.progress + '%)' : ''), weight: 'bold', size: 'sm', margin: 'xs', color: theme.textColor });
  if (info.dueDate) bodyRows.push({ type: 'text', text: '📅 กำหนดเสร็จ: ' + formatDueDateThai_(info.dueDate), size: 'xs', margin: 'xs', color: cMuted });
  if (info.scheduledAt) bodyRows.push({ type: 'text', text: '⏰ เวลานัดหมาย: ' + info.scheduledAt, size: 'xs', margin: 'xs', color: cMuted });
  if (info.note && info.note !== '-') bodyRows.push({ type: 'text', text: '💬 บันทึก: ' + info.note, size: 'xs', wrap: true, margin: 'xs', color: cNote });
  if (info.photoUploaded || info.photoCount) bodyRows.push({ type: 'text', text: '📷 แนบภาพหลักฐานลง Drive เรียบร้อย' + (info.photoCount ? ' (' + info.photoCount + ' รูป)' : ''), size: 'xs', weight: isFinance ? 'bold' : 'regular', margin: 'xs', color: cPhoto });
  if (info.updatedBy) bodyRows.push({ type: 'text', text: '👤 ผู้บันทึก: ' + info.updatedBy, size: 'xxs', margin: 'sm', color: cBy });

  const bubble = {
    type: 'bubble',
    header: {
      type: 'box',
      layout: 'vertical',
      backgroundColor: theme.headerBg,
      contents: [
        { type: 'text', text: truncateStr_(info.title || info.event || 'อัปเดตสถานะงาน', 42), color: theme.headerTextColor || '#ffffff', weight: 'bold', size: 'md', wrap: true }
      ]
    },
    body: {
      type: 'box',
      layout: 'vertical',
      backgroundColor: theme.bodyBg,
      contents: bodyRows
    }
  };

  const cleanFolderUrl = String(info.folderUrl || '').trim();
  const footerBtns = [];
  if (info.quickAction && info.quickAction.uri && String(info.quickAction.uri).startsWith('https://')) {
    footerBtns.push({
      type: 'button',
      style: 'primary',
      color: info.quickAction.color || '#10b981',
      height: 'sm',
      action: {
        type: 'uri',
        label: truncateStr_(info.quickAction.label || 'ดำเนินการต่อ', 38),
        uri: String(info.quickAction.uri)
      }
    });
  }
  if (cleanFolderUrl.startsWith('https://')) {
    footerBtns.push({
      type: 'button',
      style: 'secondary',
      height: 'sm',
      margin: footerBtns.length ? 'xs' : 'none',
      action: { type: 'uri', label: '📁 เปิดโฟลเดอร์รูปภาพใน Drive', uri: cleanFolderUrl }
    });
  }
  if (footerBtns.length) {
    bubble.footer = {
      type: 'box',
      layout: 'vertical',
      backgroundColor: theme.bodyBg,
      contents: footerBtns
    };
  }

  const cleanAlt = String((info.title || info.event || 'อัปเดตงาน') + ' [' + theme.label + '] ' + (info.taskDesc || ''))
    .replace(/[\r\n]+/g, ' ')
    .trim();

  return {
    type: 'flex',
    altText: truncateStr_(cleanAlt || 'อัปเดตสถานะงาน', 300),
    contents: bubble
  };
}

function makeQuickReply_(label, text) {
  return {
    type: 'action',
    action: { type: 'message', label: truncateStr_(label, 19), text: text }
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
        displayText: '✔ เลือกงานหลัก: ' + truncateStr_(m.seq_no + '. ' + m.title, 40),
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
          displayText: '✔ เพิ่มงานหลักใหม่',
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
          { type: 'text', text: '🆕 เปิดงานใหม่', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: (hasPhoto ? '📷 รับภาพหน้างานแล้ว • ' : '') + 'เลือกงานหลัก (หน้า ' + (bubbles.length + 1) + ')', color: '#bfdbfe', size: 'xs', margin: 'xs' }
        ]
      },
      body: { type: 'box', layout: 'vertical', spacing: 'xs', contents: buttons }
    });
  }

  return {
    type: 'flex',
    altText: 'เลือกงานหลักสำหรับเปิดงานใหม่',
    contents: bubbles.length === 1 ? bubbles[0] : { type: 'carousel', contents: bubbles.slice(0, 10) }
  };
}

function buildLocationPickerFlex_(draftId, mainTaskTitle, subtitleText) {
  const locList = (typeof getPresetLocations_ === 'function' ? getPresetLocations_() : PRESET_LOCATIONS).slice(0, 18);
  const buttons = locList.map(loc => ({
    type: 'button',
    style: 'secondary',
    height: 'sm',
    margin: 'xs',
    action: {
      type: 'postback',
      label: '📍 ' + truncateStr_(loc, 34),
      displayText: '✔ เลือกสถานที่: ' + loc,
      data: 'NJ_LOC|' + draftId + '|' + loc
    }
  }));
  buttons.push({
    type: 'button',
    style: 'primary',
    color: '#0284c7',
    height: 'sm',
    margin: 'sm',
    action: { type: 'postback', label: '✏️ อื่นๆ (พิมพ์ระบุเอง)', displayText: '✔ เลือกสถานที่: อื่นๆ', data: 'NJ_LOC|' + draftId + '|OTHER' }
  });
  buttons.push({
    type: 'button',
    style: 'link',
    height: 'sm',
    action: { type: 'postback', label: '⏭️ ข้าม / ไม่ระบุสถานที่', displayText: '✔ ไม่ระบุสถานที่', data: 'NJ_LOC|' + draftId + '|NONE' }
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
          { type: 'text', text: truncateStr_(mainTaskTitle || subtitleText, 40), color: '#bae6fd', size: 'xs', margin: 'xs' }
        ]
      },
      body: { type: 'box', layout: 'vertical', spacing: 'xs', contents: buttons }
    }
  };
}

function buildDueDatePickerFlex_(draftId, mainTaskTitle, desc, location, assigneeName) {
  const buttons = [
    { type: 'button', style: 'secondary', height: 'sm', margin: 'xs', action: { type: 'postback', label: '🔥 วันนี้', displayText: '✔ กำหนดเสร็จ: วันนี้', data: 'NJ_DUE|' + draftId + '|0' } },
    { type: 'button', style: 'secondary', height: 'sm', margin: 'xs', action: { type: 'postback', label: '📅 พรุ่งนี้ (+1 วัน)', displayText: '✔ กำหนดเสร็จ: พรุ่งนี้', data: 'NJ_DUE|' + draftId + '|1' } },
    { type: 'button', style: 'secondary', height: 'sm', margin: 'xs', action: { type: 'postback', label: '📅 ภายใน 3 วัน', displayText: '✔ กำหนดเสร็จ: ภายใน 3 วัน', data: 'NJ_DUE|' + draftId + '|3' } },
    { type: 'button', style: 'secondary', height: 'sm', margin: 'xs', action: { type: 'postback', label: '📅 ภายใน 7 วัน', displayText: '✔ กำหนดเสร็จ: ภายใน 7 วัน', data: 'NJ_DUE|' + draftId + '|7' } },
    { type: 'button', style: 'primary', color: '#4f46e5', height: 'sm', margin: 'sm', action: { type: 'postback', label: '✏️ พิมพ์วันที่เอง (YYYY-MM-DD)', displayText: '✔ พิมพ์วันที่กำหนดเสร็จเอง', data: 'NJ_DUE|' + draftId + '|CUSTOM' } },
    { type: 'button', style: 'link', height: 'sm', action: { type: 'postback', label: '⏭️ ไม่ระบุกำหนดเสร็จ', displayText: '✔ ไม่ระบุกำหนดเสร็จ', data: 'NJ_DUE|' + draftId + '|NONE' } }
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
          { type: 'text', text: (assigneeName ? '👷 ' + assigneeName + ' • ' : '') + truncateStr_(desc, 28), color: '#e0e7ff', size: 'xs', margin: 'xs' }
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

function getLineProfilePictureMap_(channelToken, staffList) {
  const picMap = {};
  if (!staffList || !staffList.length) return picMap;

  const token = String(channelToken || '').trim() || String(getSettingsMap_()['LINE_CHANNEL_TOKEN'] || '').trim();
  const uids = Array.from(new Set(
    staffList
      .map(s => String(s.line_user_id || '').trim())
      .filter(uid => uid && uid.indexOf('U') === 0)
  ));
  if (!uids.length) return picMap;

  const cache = CacheService.getScriptCache();
  const keys = uids.map(uid => 'LINE_PIC_' + uid);
  let cached = {};
  try {
    cached = cache.getAll(keys) || {};
  } catch (e) {}

  const missingUids = [];
  uids.forEach(uid => {
    const k = 'LINE_PIC_' + uid;
    if (Object.prototype.hasOwnProperty.call(cached, k)) {
      if (cached[k]) picMap[uid] = cached[k];
    } else {
      missingUids.push(uid);
    }
  });

  if (missingUids.length && token) {
    try {
      const reqs = missingUids.map(uid => ({
        url: 'https://api.line.me/v2/bot/profile/' + encodeURIComponent(uid),
        method: 'get',
        headers: { Authorization: 'Bearer ' + token },
        muteHttpExceptions: true
      }));
      const responses = UrlFetchApp.fetchAll(reqs);
      const okToCache = {};
      const emptyToCache = {};
      responses.forEach((res, idx) => {
        const uid = missingUids[idx];
        let picUrl = '';
        try {
          if (res.getResponseCode() === 200) {
            const json = JSON.parse(res.getContentText());
            if (json.pictureUrl && String(json.pictureUrl).indexOf('https://') === 0) {
              picUrl = String(json.pictureUrl);
            }
          }
        } catch (parseErr) {}
        if (picUrl) {
          picMap[uid] = picUrl;
          okToCache['LINE_PIC_' + uid] = picUrl;
        } else {
          emptyToCache['LINE_PIC_' + uid] = '';
        }
      });
      try {
        if (Object.keys(okToCache).length) cache.putAll(okToCache, 21600); // แคชรูปโปรไฟล์ 6 ชม.
        if (Object.keys(emptyToCache).length) cache.putAll(emptyToCache, 3600); // แคชผลว่าง 1 ชม. กันยิงซ้ำ
      } catch (cacheErr) {}
    } catch (fetchErr) {
      Logger.log('getLineProfilePictureMap_ error: ' + fetchErr.message);
    }
  }
  return picMap;
}

function getStaffInitials_(name) {
  const raw = String(name || '').trim();
  if (!raw) return 'ช';
  const stripped = raw
    .replace(/^(ช่าง|นาย|นางสาว|นาง|คุณ|หัวหน้า|พี่)\s*/i, '')
    .trim() || raw;
  const stripMarks = s => s.replace(/[\u0E31\u0E34-\u0E3A\u0E47-\u0E4E]/g, '');
  const words = stripped.split(/\s+/).filter(Boolean);
  if (words.length >= 2) {
    const a = stripMarks(words[0]).charAt(0) || words[0].charAt(0);
    const b = stripMarks(words[1]).charAt(0) || words[1].charAt(0);
    return (a + b).toUpperCase();
  }
  const base = stripMarks(stripped);
  return (base.slice(0, 2) || stripped.slice(0, 2) || 'ช').toUpperCase();
}

function buildStaffAvatarCard_(staff, workloadCount, picUrl, postbackData, displayText, colorIndex) {
  const cnt = Number(workloadCount) || 0;
  let cardBg = '#eff6ff';
  let cardBorder = '#60a5fa';
  let ringColor = '#22c55e';
  let pillBg = '#dcfce7';
  let pillTextColor = '#166534';
  let pillLabel = '🟢 ว่าง';

  if (cnt > 0 && cnt <= 3) {
    cardBg = '#f8fafc';
    cardBorder = '#93c5fd';
    ringColor = '#f59e0b';
    pillBg = '#fef3c7';
    pillTextColor = '#92400e';
    pillLabel = '🟡 ค้าง ' + cnt;
  } else if (cnt >= 4) {
    cardBg = '#fef2f2';
    cardBorder = '#fca5a5';
    ringColor = '#ef4444';
    pillBg = '#fee2e2';
    pillTextColor = '#991b1b';
    pillLabel = '🔴 ค้าง ' + cnt;
  }

  const fallbackPalettes = [
    { bg: '#dbeafe', fg: '#1d4ed8' },
    { bg: '#e0e7ff', fg: '#4338ca' },
    { bg: '#ccfbf1', fg: '#0f766e' },
    { bg: '#fce7f3', fg: '#be185d' },
    { bg: '#fef3c7', fg: '#b45309' },
    { bg: '#e0f2fe', fg: '#0369a1' }
  ];
  const pal = fallbackPalettes[(colorIndex || 0) % fallbackPalettes.length];

  const hasPhoto = Boolean(picUrl && String(picUrl).indexOf('https://') === 0);
  const avatarBox = hasPhoto
    ? {
        type: 'box',
        layout: 'vertical',
        width: '48px',
        height: '48px',
        cornerRadius: '24px',
        borderWidth: '2px',
        borderColor: ringColor,
        backgroundColor: '#e2e8f0',
        contents: [
          {
            type: 'image',
            url: picUrl,
            size: 'full',
            aspectMode: 'cover',
            aspectRatio: '1:1'
          }
        ]
      }
    : {
        type: 'box',
        layout: 'vertical',
        width: '48px',
        height: '48px',
        cornerRadius: '24px',
        borderWidth: '2px',
        borderColor: ringColor,
        backgroundColor: pal.bg,
        justifyContent: 'center',
        alignItems: 'center',
        contents: [
          {
            type: 'text',
            text: getStaffInitials_(staff.name),
            size: 'md',
            weight: 'bold',
            color: pal.fg,
            align: 'center'
          }
        ]
      };

  return {
    type: 'box',
    layout: 'vertical',
    flex: 1,
    backgroundColor: cardBg,
    borderColor: cardBorder,
    borderWidth: '1px',
    cornerRadius: '14px',
    paddingAll: '8px',
    alignItems: 'center',
    action: {
      type: 'postback',
      data: postbackData,
      displayText: displayText
    },
    contents: [
      avatarBox,
      {
        type: 'text',
        text: truncateStr_(staff.name || 'ไม่ระบุชื่อ', 16),
        size: 'xs',
        weight: 'bold',
        color: '#0f172a',
        align: 'center',
        wrap: true,
        maxLines: 2,
        margin: 'sm'
      },
      {
        type: 'box',
        layout: 'vertical',
        backgroundColor: pillBg,
        cornerRadius: '10px',
        paddingStart: '6px',
        paddingEnd: '6px',
        paddingTop: '2px',
        paddingBottom: '2px',
        margin: 'xs',
        contents: [
          {
            type: 'text',
            text: pillLabel,
            size: 'xxs',
            weight: 'bold',
            color: pillTextColor,
            align: 'center'
          }
        ]
      }
    ]
  };
}

function buildStaffAvatarGridRows_(staffChunk, workloadMap, picMap, buildActionFn, baseOffset) {
  const rows = [];
  const cols = 3;
  for (let i = 0; i < staffChunk.length; i += cols) {
    const slice = staffChunk.slice(i, i + cols);
    const rowItems = slice.map((s, idx) => {
      const uid = String(s.line_user_id || '').trim();
      const act = buildActionFn(s);
      return buildStaffAvatarCard_(
        s,
        workloadMap[s.name] || 0,
        picMap[uid] || '',
        act.data,
        act.displayText,
        (baseOffset || 0) + i + idx
      );
    });
    while (rowItems.length < cols) {
      rowItems.push({ type: 'box', layout: 'vertical', flex: 1, contents: [] });
    }
    rows.push({
      type: 'box',
      layout: 'horizontal',
      spacing: 'sm',
      margin: i === 0 ? 'sm' : 'sm',
      contents: rowItems
    });
  }
  return rows;
}

function buildStaffPickerFlex_(draftId, mainTaskTitle, desc, staffList, channelToken) {
  // แสดงเฉพาะช่างที่ผูก line_user_id แล้วเท่านั้น (ซ่อนตำแหน่ง EMPLOYEE พนักงานประจำออกจากตัวเลือกทีมช่าง)
  const linkedStaff = (staffList || []).filter(s => String(s.line_user_id || '').trim() !== '' && String(s.role || '').toUpperCase() !== 'EMPLOYEE');
  // ดึงตัวนับงานค้างจาก CacheService (~10ms) และดึงรูปโปรไฟล์ LINE แบบ Parallel + Cache
  const workloadMap = getStaffWorkloadMap_();
  const sortedStaff = linkedStaff.slice().sort((a, b) => {
    const wa = workloadMap[a.name] || 0;
    const wb = workloadMap[b.name] || 0;
    if (wa !== wb) return wa - wb; // เรียงคนงานน้อย/ว่างขึ้นก่อน
    const ra = String(a.role || '').toUpperCase() === 'STAFF' ? 0 : 1;
    const rb = String(b.role || '').toUpperCase() === 'STAFF' ? 0 : 1;
    return ra - rb; // ให้ตำแหน่งช่าง (STAFF) ขึ้นก่อนเมื่อจำนวนงานเท่ากัน
  });

  const picMap = getLineProfilePictureMap_(channelToken, sortedStaff);
  const liffUrl = buildLiffPickerUrl_('draftId=' + encodeURIComponent(draftId));
  const perPage = 9; // 3 คอลัมน์ x 3 แถว ต่อ 1 การ์ด
  const totalPages = Math.max(1, Math.ceil(sortedStaff.length / perPage));
  const bubbles = [];

  for (let p = 0; p < totalPages && p < 10; p++) {
    const chunk = sortedStaff.slice(p * perPage, (p + 1) * perPage);
    const gridRows = chunk.length
      ? buildStaffAvatarGridRows_(
          chunk,
          workloadMap,
          picMap,
          s => ({
            data: 'NJ_STF|' + draftId + '|' + s.staff_id,
            displayText: '✔ มอบหมายช่าง: ' + s.name
          }),
          p * perPage
        )
      : [{
          type: 'text',
          text: '⚠️ ยังไม่มีช่างที่ผูก LINE User ID ในระบบ\n(กดปุ่ม "ยังไม่ระบุช่าง" ด้านล่างเพื่อบันทึกงานต่อได้ครับ)',
          size: 'xs',
          color: '#b45309',
          wrap: true,
          align: 'center',
          margin: 'md'
        }];

    const pageTag = totalPages > 1 ? (' (หน้า ' + (p + 1) + '/' + totalPages + ')') : '';
    const bodyContents = [
      { type: 'text', text: '📝 ' + truncateStr_(desc, 100), wrap: true, size: 'xs', weight: 'bold', color: '#0f172a' }
    ];
    if (liffUrl) {
      bodyContents.push({
        type: 'button',
        style: 'primary',
        color: '#2563eb',
        height: 'sm',
        margin: 'sm',
        action: { type: 'uri', label: '👥 เลือกหลายคน / ทีมช่าง (LIFF)', uri: liffUrl }
      });
    }
    bodyContents.push(
      { type: 'text', text: 'หรือแตะที่รูปโปรไฟล์เพื่อมอบหมายคนเดียว • 🟢 ว่าง • 🟡 1-3 • 🔴 4+', size: 'xxs', color: '#64748b', wrap: true, margin: 'sm' },
      { type: 'separator', margin: 'sm', color: '#e2e8f0' },
      ...gridRows
    );

    bubbles.push({
      type: 'bubble',
      size: 'mega',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#0f766e',
        paddingAll: '14px',
        contents: [
          { type: 'text', text: '👷 เลือกช่างผู้รับผิดชอบ' + pageTag, color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: truncateStr_(mainTaskTitle || 'งานหลัก', 42), color: '#ccfbf1', size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#ffffff',
        paddingAll: '12px',
        contents: bodyContents
      },
      footer: {
        type: 'box',
        layout: 'vertical',
        paddingAll: '10px',
        backgroundColor: '#f8fafc',
        contents: [
          {
            type: 'button',
            style: 'primary',
            color: '#475569',
            height: 'sm',
            action: { type: 'postback', label: '⏳ ยังไม่ระบุช่าง (มอบหมายภายหลัง)', displayText: '✔ ยังไม่ระบุช่าง', data: 'NJ_STF|' + draftId + '|NONE' }
          }
        ]
      }
    });
  }

  return {
    type: 'flex',
    altText: 'เลือกช่างผู้รับผิดชอบ',
    contents: bubbles.length === 1 ? bubbles[0] : { type: 'carousel', contents: bubbles }
  };
}

function buildLiffPickerUrl_(queryString) {
  const settings = getSettingsMap_();
  const liffId = String(settings['LINE_LIFF_ID'] || '').trim();
  const webAppUrl = String(settings['WEB_APP_URL'] || '').trim();
  if (liffId) {
    return 'https://liff.line.me/' + encodeURIComponent(liffId) + (queryString ? '?' + queryString : '');
  }
  if (webAppUrl && webAppUrl.indexOf('https://') === 0) {
    const sep = webAppUrl.indexOf('?') > -1 ? '&' : '?';
    return webAppUrl + sep + 'mode=liff' + (queryString ? '&' + queryString : '');
  }
  return '';
}

function getTagHeaderTheme_(tag) {
  const t = String(tag || '').trim();
  // กลุ่มที่ 1: ความก้าวหน้างาน
  if (t === 'เปลี่ยนทีม / สลับช่าง') return { bg: '#6d28d9', sub: '#ede9fe', icon: '🔄' };
  if (t === 'กำลังทำงาน') return { bg: '#0284c7', sub: '#e0f2fe', icon: '🔧' };
  if (t === 'เสร็จแล้วคับ') return { bg: '#10b981', sub: '#d1fae5', icon: '☑️' };
  if (t === 'รออะไหล่') return { bg: '#ea580c', sub: '#ffedd5', icon: '🟠' };
  if (t === 'ติดปัญหา' || t === 'ปัญหา' || t === 'ตัดสินใจ') return { bg: '#dc2626', sub: '#fee2e2', icon: '🚨' };
  if (t === 'ปิดงาน' || t === 'เสร็จสิ้น') return { bg: '#15803d', sub: '#dcfce7', icon: '✅' };
  if (t === 'ยกเลิกงาน') return { bg: '#475569', sub: '#f1f5f9', icon: '❌' };
  // กลุ่มที่ 3: การเบิกเงิน
  if (t === 'ขอซื้ออะไหล่' || t === 'ซื้ออะไหล่' || t === 'ขอซื้ออะไหล่/เติมน้ำมัน') return { bg: '#c2410c', sub: '#ffedd5', icon: '🛒' };
  if (t === 'อนุมัติให้ซื้อของ/เติมน้ำมัน') return { bg: '#5b21b6', sub: '#ede9fe', icon: '✅' };
  if (t === 'โอนเงินมาหน่อย') return { bg: '#b45309', sub: '#fef3c7', icon: '💸' };
  if (t === 'โอนเงินเรียบร้อย') return { bg: '#10b981', sub: '#d1fae5', icon: '🏦' };
  if (t === 'รับของเรียบร้อย') return { bg: '#15803d', sub: '#dcfce7', icon: '📦' };
  return { bg: '#1e3a8a', sub: '#dbeafe', icon: '📌' };
}

function buildTaskPickerFlex_(draftId, tag, senderName, tasks, hasPhoto, options) {
  const opts = options || {};
  const headerTheme = getTagHeaderTheme_(tag);
  const todayIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const perPage = 5; // 5 การ์ดใหญ่ต่อหน้า อ่านง่าย กดง่าย ไม่ตัดคำ
  const cappedTasks = (tasks || []).slice(0, 15);
  const totalPages = Math.max(1, Math.ceil(cappedTasks.length / perPage));
  const bubbles = [];

  for (let p = 0; p < totalPages; p++) {
    const chunk = cappedTasks.slice(p * perPage, (p + 1) * perPage);
    const cards = chunk.map((t, idx) => {
      const globalIdx = p * perPage + idx + 1;
      const stTheme = getLineStatusTheme_(t.status, t.due_date);
      const dueStr = t.due_date ? String(t.due_date).slice(0, 10) : '';
      const isOverdue = Boolean(dueStr && dueStr < todayIso && !String(t.status || '').includes('เสร็จสิ้น') && !String(t.status || '').includes('ปิดงาน'));

      const metaParts = [];
      if (t.job_code) metaParts.push('🏷️ ' + t.job_code);
      if (t.location) metaParts.push('📍 ' + t.location);
      metaParts.push('👷 ' + (t.assignee || 'ยังไม่ระบุช่าง'));
      if (dueStr) metaParts.push((isOverdue ? '⚠️ เลยกำหนด ' : '📅 ') + dueStr);

      return {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#ffffff',
        borderColor: isOverdue ? '#fca5a5' : '#cbd5e1',
        borderWidth: '1px',
        cornerRadius: '12px',
        paddingAll: '12px',
        action: {
          type: 'postback',
          data: 'TAG_TASK|' + draftId + '|' + t.task_id,
          displayText: '✔ เลือกงาน: ' + truncateStr_(t.description, 36)
        },
        contents: [
          {
            type: 'box',
            layout: 'horizontal',
            alignItems: 'center',
            justifyContent: 'space-between',
            contents: [
              {
                type: 'box',
                layout: 'vertical',
                backgroundColor: stTheme.bodyBg,
                borderColor: stTheme.headerBg,
                borderWidth: '1px',
                cornerRadius: '8px',
                paddingStart: '8px',
                paddingEnd: '8px',
                paddingTop: '2px',
                paddingBottom: '2px',
                flex: 0,
                contents: [
                  {
                    type: 'text',
                    text: stTheme.label,
                    size: 'xxs',
                    weight: 'bold',
                    color: stTheme.textColor
                  }
                ]
              },
              {
                type: 'text',
                text: 'เลือกงาน ›',
                size: 'xs',
                weight: 'bold',
                color: '#2563eb',
                align: 'end',
                flex: 0
              }
            ]
          },
          {
            type: 'text',
            text: globalIdx + '. ' + truncateStr_(t.description, 110),
            size: 'sm',
            weight: 'bold',
            color: '#0f172a',
            wrap: true,
            margin: 'sm'
          },
          {
            type: 'text',
            text: metaParts.join('  •  '),
            size: 'xxs',
            color: isOverdue ? '#b91c1c' : '#475569',
            wrap: true,
            margin: 'xs'
          }
        ]
      };
    });

    const pageTag = totalPages > 1 ? (' (' + (p + 1) + '/' + totalPages + ')') : '';
    const bubbleObj = {
      type: 'bubble',
      size: 'mega',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: headerTheme.bg,
        paddingAll: '14px',
        contents: [
          { type: 'text', text: headerTheme.icon + ' ' + tag + pageTag, color: '#ffffff', weight: 'bold', size: 'md', wrap: true },
          { type: 'text', text: 'โดย ' + senderName + (hasPhoto ? ' • 📷 แนบภาพแล้ว' : '') + ' • พบ ' + cappedTasks.length + ' งาน', color: headerTheme.sub, size: 'xs', margin: 'xs', wrap: true }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#f1f5f9',
        paddingAll: '12px',
        spacing: 'sm',
        contents: [
          { type: 'text', text: '👆 แตะที่การ์ดงานที่ต้องการบันทึก' + (totalPages > 1 ? ' (ปัดซ้ายเพื่อดูหน้าถัดไป)' : ''), size: 'xs', weight: 'bold', color: '#475569', wrap: true },
          ...cards
        ]
      }
    };

    if (opts.allowGeneral) {
      bubbleObj.footer = {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#f8fafc',
        paddingAll: '10px',
        contents: [{
          type: 'button',
          style: 'primary',
          color: '#0f766e',
          height: 'sm',
          action: {
            type: 'postback',
            label: '⛽ เบิกทั่วไป / เติมน้ำมัน (ไม่ผูกงาน)',
            displayText: '✔ เบิกทั่วไป / เติมน้ำมัน',
            data: 'TAG_TASK|' + draftId + '|GENERAL'
          }
        }]
      };
    }

    bubbles.push(bubbleObj);
  }

  return {
    type: 'flex',
    altText: 'เลือกรายการงานสำหรับ ' + tag,
    contents: bubbles.length === 1 ? bubbles[0] : { type: 'carousel', contents: bubbles }
  };
}

function buildMainGroupQuickReplies_() {
  return [
    makeQuickReply_('📋 ความก้าวหน้างาน', 'ความก้าวหน้างาน'),
    makeQuickReply_('🕒 การมาทำงาน', 'การมาทำงาน'),
    makeQuickReply_('💰 การเบิกเงิน', 'การเบิกเงิน')
  ];
}

function buildSecondaryGroupQuickReplies_() {
  return [
    makeQuickReply_('🕒 การมาทำงาน', 'การมาทำงาน'),
    makeQuickReply_('💰 เบิกเงิน / ซื้อของ', 'การเบิกเงิน')
  ];
}

/**
 * การ์ดปุ่มใหญ่สีเข้ม "ความก้าวหน้างาน" (1 คลิกทันทีเมื่อส่งภาพ!)
 * แยกสีพื้นหลังเข้มให้กดง่ายไม่ต้องเสียเวลาอ่าน + แยกสิทธิ์ช่าง vs หัวหน้างาน/Admin
 */
function buildProgressGroupFlex_(senderStaff, hasPhoto, ocrHint, diagHint, detectedJobCode) {
  const role = senderStaff ? String(senderStaff.role || '').toUpperCase() : 'STAFF';
  const isSup = (role === 'ADMIN' || role === 'SUPERVISOR');

  const mkBigBtn = (label, text, bgColor) => ({
    type: 'button',
    style: 'primary',
    color: bgColor,
    height: 'md',
    margin: 'sm',
    action: { type: 'message', label: label, text: text }
  });

  const buttons = [
    mkBigBtn('🆕 เปิดงานใหม่', 'เปิดงานใหม่', '#1e3a8a'),
    mkBigBtn('🔧 กำลังทำงาน', 'กำลังทำงาน', '#0284c7'),
    mkBigBtn('☑️ เสร็จแล้วคับ (ส่งตรวจรับ)', 'เสร็จแล้วคับ', '#10b981'),
    mkBigBtn('🟠 รออะไหล่', 'รออะไหล่', '#ea580c'),
    mkBigBtn('🚨 ติดปัญหา (รอตัดสินใจ)', 'ติดปัญหา', '#dc2626')
  ];

  // หัวหน้างาน / Admin เห็นปุ่มปิดงาน, ยกเลิกงาน และเปลี่ยนทีมเพิ่มเติม
  if (isSup) {
    buttons.push(
      { type: 'separator', margin: 'md', color: '#cbd5e1' },
      mkBigBtn('✅ ปิดงาน (เสร็จสิ้น 100%)', 'ปิดงาน', '#15803d'),
      mkBigBtn('❌ ยกเลิกงาน', 'ยกเลิกงาน', '#475569'),
      mkBigBtn('🔄 เปลี่ยนทีม / สลับช่าง', 'เปลี่ยนทีม', '#6d28d9')
    );
  }

  const subLines = [];
  if (hasPhoto) subLines.push('📷 รับภาพแล้ว');
  if (detectedJobCode) subLines.push('🏷️ พบรหัสงาน ' + detectedJobCode);
  if (ocrHint) subLines.push(truncateStr_(ocrHint, 36));
  const subText = subLines.length ? subLines.join(' • ') : 'แตะเลือกสถานะงานที่ต้องการ (1 คลิก)';

  const bodyContents = [];
  if (detectedJobCode) {
    bodyContents.push({
      type: 'box',
      layout: 'vertical',
      backgroundColor: '#dbeafe',
      cornerRadius: '8px',
      paddingAll: '8px',
      margin: 'none',
      contents: [
        { type: 'text', text: '✨ อ่านเจอรหัสงาน ' + detectedJobCode + ' จากภาพแล้ว — แตะสถานะด้านล่างเพื่อยืนยันงานทันที!', size: 'xs', weight: 'bold', color: '#1e3a8a', wrap: true }
      ]
    });
  }
  if (diagHint) {
    bodyContents.push({ type: 'text', text: '⚠️ OCR: ' + truncateStr_(diagHint, 60), size: 'xxs', color: '#b45309', wrap: true, margin: 'xs' });
  }
  bodyContents.push(...buttons);

  return {
    type: 'flex',
    altText: 'เลือกสถานะความก้าวหน้างาน',
    contents: {
      type: 'bubble',
      size: 'mega',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#0f172a',
        paddingAll: '14px',
        contents: [
          { type: 'text', text: '📋 รายงานความก้าวหน้างาน', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: subText, color: '#cbd5e1', size: 'xs', margin: 'xs', wrap: true }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#f8fafc',
        paddingAll: '12px',
        contents: bodyContents
      }
    },
    quickReply: { items: buildSecondaryGroupQuickReplies_() }
  };
}

function buildAttendanceGroupFlex_(hasPhoto) {
  const mkBigBtn = (label, text, bgColor) => ({
    type: 'button',
    style: 'primary',
    color: bgColor,
    height: 'md',
    margin: 'sm',
    action: { type: 'message', label: label, text: text }
  });

  return {
    type: 'flex',
    altText: 'เลือกสถานะการมาทำงาน',
    contents: {
      type: 'bubble',
      size: 'mega',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#0f766e',
        paddingAll: '14px',
        contents: [
          { type: 'text', text: '🕒 การมาทำงาน / ลางาน', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: (hasPhoto ? '📷 แนบภาพไว้แล้ว • ' : '') + 'แตะเลือกสถานะด้านล่าง', color: '#ccfbf1', size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#f8fafc',
        paddingAll: '12px',
        contents: [
          mkBigBtn('🟢 มา (เข้างาน)', 'มา', '#16a34a'),
          mkBigBtn('🔴 กลับ (เลิกงาน)', 'กลับ', '#dc2626'),
          mkBigBtn('🤒 ลาป่วย', 'ลาป่วย', '#d97706'),
          mkBigBtn('📝 ลากิจ', 'ลากิจ', '#2563eb'),
          mkBigBtn('✏️ อื่นๆ (ระบุ)', 'อื่นๆ (ระบุ)', '#475569')
        ]
      }
    },
    quickReply: {
      items: [
        makeQuickReply_('📋 ความก้าวหน้างาน', 'ความก้าวหน้างาน'),
        makeQuickReply_('💰 เบิกเงิน / ซื้อของ', 'การเบิกเงิน')
      ]
    }
  };
}

function buildFinanceGroupFlex_(hasPhoto, isSupervisorOrAdmin) {
  const mkBigBtn = (label, text, bgColor) => ({
    type: 'button',
    style: 'primary',
    color: bgColor,
    height: 'md',
    margin: 'sm',
    action: { type: 'message', label: label, text: text }
  });

  // หัวหน้างาน / Admin เห็นครบ 5 ปุ่ม | ช่างเห็นเฉพาะ ขอซื้ออะไหล่/เติมน้ำมัน, โอนเงินมาหน่อย, รับของเรียบร้อย
  const buttons = [
    mkBigBtn('🛒 ขอซื้ออะไหล่/เติมน้ำมัน', 'ขอซื้ออะไหล่', '#c2410c')
  ];
  if (isSupervisorOrAdmin) {
    buttons.push(mkBigBtn('✅ อนุมัติให้ซื้อของ/เติมน้ำมัน', 'อนุมัติให้ซื้อของ/เติมน้ำมัน', '#5b21b6'));
  }
  buttons.push(mkBigBtn('💸 โอนเงินมาหน่อย', 'โอนเงินมาหน่อย', '#b45309'));
  if (isSupervisorOrAdmin) {
    buttons.push(mkBigBtn('🏦 โอนเงินเรียบร้อย', 'โอนเงินเรียบร้อย', '#10b981'));
  }
  buttons.push(mkBigBtn('📦 รับของ/ส่งใบเสร็จ', 'รับของเรียบร้อย', '#15803d'));

  return {
    type: 'flex',
    altText: 'การเบิกเงิน / ซื้อของ',
    contents: {
      type: 'bubble',
      size: 'mega',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#b45309',
        paddingAll: '14px',
        contents: [
          { type: 'text', text: '💰 การเบิกเงิน / ซื้อของ', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: (hasPhoto ? '📷 แนบภาพไว้แล้ว • ' : '') + 'แตะเลือกประเภทรายการด้านล่าง', color: '#fef3c7', size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#f8fafc',
        paddingAll: '12px',
        contents: buttons
      }
    },
    quickReply: {
      items: [
        makeQuickReply_('📋 ความก้าวหน้างาน', 'ความก้าวหน้างาน'),
        makeQuickReply_('🕒 การมาทำงาน', 'การมาทำงาน')
      ]
    }
  };
}

/**
 * การ์ดยืนยัน 1 คลิก เมื่อ OCR อ่านเจอรหัสงานตรงกับแคชงานของช่าง
 */
function buildJobCodeConfirmFlex_(draftId, tag, task, senderName, hasPhoto) {
  const theme = getTagHeaderTheme_(tag);
  return {
    type: 'flex',
    altText: 'ยืนยันอัปเดตงานรหัส ' + task.job_code + ' (' + tag + ')',
    contents: {
      type: 'bubble',
      size: 'mega',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: theme.bg,
        paddingAll: '14px',
        contents: [
          { type: 'text', text: '🏷️ พบรหัสงาน ' + task.job_code + ' อัตโนมัติ!', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: theme.icon + ' แท็ก: ' + tag + (hasPhoto ? ' • 📷 แนบภาพแล้ว' : ''), color: theme.sub, size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#ffffff',
        spacing: 'xs',
        contents: [
          { type: 'text', text: '📝 ' + truncateStr_(task.description, 140), size: 'sm', weight: 'bold', color: '#0f172a', wrap: true },
          { type: 'text', text: (task.location ? '📍 ' + task.location + ' • ' : '') + '👷 ' + formatAssigneesDisplay_(task.assignee), size: 'xs', color: '#475569', wrap: true, margin: 'xs' },
          { type: 'text', text: '📊 สถานะปัจจุบัน: ' + formatLineStatus_(task.status), size: 'xs', color: '#1d4ed8', weight: 'bold', margin: 'xs' }
        ]
      },
      footer: {
        type: 'box',
        layout: 'vertical',
        spacing: 'sm',
        backgroundColor: '#f8fafc',
        contents: [
          {
            type: 'button',
            style: 'primary',
            color: '#16a34a',
            height: 'md',
            action: {
              type: 'postback',
              label: '✅ ยืนยันบันทึกงานนี้ (' + task.job_code + ')',
              displayText: '✔ ยืนยันบันทึกงาน ' + task.job_code,
              data: 'TAG_TASK|' + draftId + '|' + task.task_id
            }
          },
          {
            type: 'button',
            style: 'secondary',
            height: 'sm',
            action: {
              type: 'postback',
              label: '🔄 ไม่ใช่ — แสดงรายการงานอื่นให้เลือก',
              displayText: '✔ ขอเลือกรายการงานอื่น',
              data: 'TAG_OTHER|' + draftId
            }
          }
        ]
      }
    }
  };
}

/**
 * การ์ดขออนุมัติแผนงานล่วงหน้า (1 การ์ดต่อ 1 งาน ส่งเข้า LINE ของ Admin)
 */
function buildAdvancePlanApprovalFlex_(planInfo) {
  // กฎข้อ 3: ขยายขนาดตัวอักษรรหัสงานให้ใหญ่เห็นเด่นชัดบนการ์ดอนุมัติงานล่วงหน้าฝั่ง Admin
  const bodyRows = [
    {
      type: 'box',
      layout: 'vertical',
      backgroundColor: '#eef2ff',
      borderColor: '#4338ca',
      borderWidth: '2px',
      cornerRadius: '10px',
      paddingAll: '10px',
      margin: 'none',
      contents: [
        { type: 'text', text: '🏷️ รหัสงาน', size: 'xs', weight: 'bold', color: '#4338ca', align: 'center' },
        { type: 'text', text: String(planInfo.jobCode || '-'), size: '3xl', weight: 'bold', color: '#1e1b4b', align: 'center', margin: 'xs' }
      ]
    },
    { type: 'text', text: '📂 งานหลัก: ' + (planInfo.mainTaskTitle || '-'), size: 'sm', weight: 'bold', color: '#0f172a', wrap: true, margin: 'md' },
    { type: 'text', text: '📝 รายละเอียด: ' + (planInfo.taskDesc || '-'), size: 'sm', color: '#1e293b', wrap: true, margin: 'xs' }
  ];
  if (planInfo.location) bodyRows.push({ type: 'text', text: '📍 สถานที่: ' + planInfo.location, size: 'xs', color: '#0369a1', wrap: true, margin: 'xs' });
  bodyRows.push(
    { type: 'text', text: '🤝 ทีมช่าง: ' + (planInfo.assigneeDisplay || 'ยังไม่ระบุ'), size: 'sm', weight: 'bold', color: '#0f766e', wrap: true, margin: 'sm' },
    { type: 'text', text: '📅 วันที่ปฏิบัติงาน: ' + (planInfo.scheduledDate || 'ไม่ระบุ'), size: 'xs', color: '#334155', margin: 'xs' },
    { type: 'text', text: '👤 เสนอแผนโดย: ' + (planInfo.submittedBy || 'หัวหน้างาน'), size: 'xs', color: '#64748b', margin: 'xs' }
  );
  if (planInfo.remarks) bodyRows.push({ type: 'text', text: '💬 หมายเหตุ: ' + planInfo.remarks, size: 'xs', color: '#475569', wrap: true, margin: 'xs' });
  bodyRows.push({
    type: 'box',
    layout: 'vertical',
    backgroundColor: '#fef3c7',
    cornerRadius: '8px',
    paddingAll: '8px',
    margin: 'sm',
    contents: [
      { type: 'text', text: '⏰ หากไม่มีการกดอนุมัติ ระบบจะส่งให้ช่างอัตโนมัติเวลา ' + (planInfo.cutoffAt || '21:00'), size: 'xxs', weight: 'bold', color: '#92400e', wrap: true }
    ]
  });

  return {
    type: 'flex',
    altText: 'ขออนุมัติแผนงานล่วงหน้า [' + (planInfo.jobCode || '') + ']: ' + planInfo.taskDesc,
    contents: {
      type: 'bubble',
      size: 'mega',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#4338ca',
        paddingAll: '14px',
        contents: [
          { type: 'text', text: '📋 ขออนุมัติแผนงานล่วงหน้า', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: '1 งานต่อ 1 การ์ด • Admin กดอนุมัติหรือแก้ไขได้ทันที', color: '#e0e7ff', size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#ffffff',
        contents: bodyRows
      },
      footer: {
        type: 'box',
        layout: 'vertical',
        spacing: 'sm',
        backgroundColor: '#f8fafc',
        contents: [
          {
            type: 'button',
            style: 'primary',
            color: '#16a34a',
            height: 'md',
            action: {
              type: 'postback',
              label: '✅ อนุมัติและส่งงานให้ช่างทันที',
              displayText: '✔ อนุมัติแผนงาน ' + (planInfo.jobCode || ''),
              data: 'PLAN_OK|' + planInfo.taskId
            }
          },
          {
            type: 'button',
            style: 'primary',
            color: '#0284c7',
            height: 'sm',
            action: {
              type: 'postback',
              label: '✏️ แก้ไขแผน / ปรับทีม (LIFF)',
              displayText: '✔ แก้ไขแผนงาน ' + (planInfo.jobCode || ''),
              data: 'PLAN_EDIT|' + planInfo.taskId
            }
          },
          {
            type: 'button',
            style: 'primary',
            color: '#dc2626',
            height: 'sm',
            action: {
              type: 'postback',
              label: '❌ ไม่อนุมัติ / ตีกลับ',
              displayText: '✔ ไม่อนุมัติแผนงาน ' + (planInfo.jobCode || ''),
              data: 'PLAN_NO|' + planInfo.taskId
            }
          }
        ]
      }
    }
  };
}

function replyAdvancePlanLauncher_(channelToken, replyToken, chatId, userId, senderStaff, senderName, photoMsgId) {
  const role = senderStaff ? String(senderStaff.role || '').toUpperCase() : 'STAFF';
  if (role !== 'ADMIN' && role !== 'SUPERVISOR') {
    sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⛔ เฉพาะหัวหน้างานหรือ Admin เท่านั้นที่ส่งแผนมอบหมายงานล่วงหน้าได้ครับ' }]);
    return;
  }
  const cache = CacheService.getScriptCache();
  const planToken = 'LPLAN_' + Date.now();
  cache.put(planToken, JSON.stringify({
    chatId: chatId,
    userId: userId,
    actorName: senderName,
    actorRole: role,
    photoMsgId: photoMsgId || ''
  }), 1800);

  const settings = getSettingsMap_();
  const psLiffId = String(settings['PHOTO_STAMP_LIFF_ID'] || '').trim();
  const planUrl = (!photoMsgId && psLiffId)
    ? ('https://liff.line.me/' + encodeURIComponent(psLiffId) + '?tab=PLAN')
    : buildLiffPickerUrl_('planToken=' + encodeURIComponent(planToken));
  if (!planUrl) {
    sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ กรุณาตั้งค่า Photo Stamp LIFF ID หรือ LINE LIFF ID ในหน้าตั้งค่าก่อนใช้งานครับ' }]);
    return;
  }
  const cutoff = String(settings['PLAN_AUTO_APPROVE_TIME'] || '21:00');
  const isAdminActor = (role === 'ADMIN');
  sendLineReply_(channelToken, replyToken, [{
    type: 'flex',
    altText: 'เปิดหน้ากรอกแผนมอบหมายงานล่วงหน้า (LIFF)',
    contents: {
      type: 'bubble',
      size: 'mega',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: isAdminActor ? '#059669' : '#1d4ed8',
        paddingAll: '14px',
        contents: [
          { type: 'text', text: '📅 แผนมอบหมายงานล่วงหน้า', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: isAdminActor ? 'สิทธิ์ Admin: สร้างและส่งงานให้ช่างได้ทันที ไม่ต้องรออนุมัติ' : ('ส่งขออนุมัติ Admin (ตัดรอบอัตโนมัติ ' + cutoff + ' น.)'), color: '#dbeafe', size: 'xs', margin: 'xs', wrap: true }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'xs',
        contents: [
          { type: 'text', text: 'กรอกรายละเอียดงาน, รหัสงาน, วันที่นัดหมาย และติ๊กเลือกช่างเดี่ยวหรือเป็นทีมในหน้าเดียว (ไม่ต้องแนบภาพก็ได้)', size: 'xs', color: '#334155', wrap: true },
          {
            type: 'button',
            style: 'primary',
            color: isAdminActor ? '#059669' : '#1d4ed8',
            height: 'md',
            margin: 'md',
            action: { type: 'uri', label: '📅 เปิดหน้าสร้างแผนงาน (LIFF)', uri: planUrl }
          }
        ]
      }
    }
  }]);
}

function detectLineCommand_(rawText) {
  const s = String(rawText || '').trim();
  if (!s) return null;
  const clean = s.replace(/^#/, '').trim();
  const lower = clean.toLowerCase();

  // 3 กลุ่มหลัก + คำสั่งลัดเรียกแยกต่างหาก
  if (clean === 'ความก้าวหน้างาน' || clean === 'กลุ่มความก้าวหน้างาน') return { type: 'GROUP', group: 'PROGRESS' };
  if (clean === 'การมาทำงาน' || clean === 'กลุ่มการมาทำงาน' || clean === 'ลงเวลา' || clean === 'เข้างาน') return { type: 'GROUP', group: 'ATTENDANCE' };
  if (clean === 'การเบิกเงิน' || clean === 'กลุ่มการเบิกเงิน' || clean === 'เบิกเงิน' || clean === 'ซื้อของ' || clean === 'เบิกเงิน / ซื้อของ') return { type: 'GROUP', group: 'FINANCE' };

  // แผนมอบหมายงานล่วงหน้า (Supervisor/Admin)
  if (clean === 'ส่งแผนงานล่วงหน้า' || clean === 'แผนงานล่วงหน้า' || clean === 'มอบหมายล่วงหน้า' || clean === 'ส่งแผนงาน') {
    return { type: 'PLAN_ADVANCE', supervisorOnly: true };
  }

  // กลุ่มที่ 2: การมาทำงาน (ใช้ exact/prefix เพื่อไม่ให้ชนคำว่า "มา/กลับ" ในประโยคทั่วไป)
  if (/^มา(\s+.*)?$/.test(clean) || lower.includes('clock in') || lower.includes('clockin')) {
    return { type: 'ATTENDANCE', action: 'มา', note: clean.replace(/^(มา|clock\s*in)\s*/i, '').trim() };
  }
  if (/^กลับ(\s+.*)?$/.test(clean) || lower.includes('clock out') || lower.includes('clockout')) {
    return { type: 'ATTENDANCE', action: 'กลับ', note: clean.replace(/^(กลับ|clock\s*out)\s*/i, '').trim() };
  }
  if (/^ลาป่วย(\s+.*)?$/.test(clean)) {
    return { type: 'ATTENDANCE', action: 'ลาป่วย', note: clean.replace(/^ลาป่วย\s*/, '').trim() };
  }
  if (/^ลากิจ(\s+.*)?$/.test(clean)) {
    return { type: 'ATTENDANCE', action: 'ลากิจ', note: clean.replace(/^ลากิจ\s*/, '').trim() };
  }
  if (clean === 'อื่นๆ (ระบุ)' || clean === 'การมาทำงานอื่นๆ') {
    return { type: 'ATTENDANCE_OTHER' };
  }

  // กลุ่มที่ 1: ความก้าวหน้างาน
  if (lower.includes('เปิดงานใหม่') || lower.includes('newjob')) {
    return { type: 'NEW_JOB', caption: clean.replace(/(เปิดงานใหม่|newjob)/gi, '').trim() };
  }
  if (clean.indexOf('กำลังทำงาน') > -1) return { type: 'TASK_TAG', tag: 'กำลังทำงาน', group: 'PROGRESS', note: clean.replace(/กำลังทำงาน/g, '').trim() };
  if (clean.indexOf('เสร็จแล้วคับ') > -1 || clean.indexOf('เสร็จแล้วครับ') > -1) return { type: 'TASK_TAG', tag: 'เสร็จแล้วคับ', group: 'PROGRESS', note: clean.replace(/เสร็จแล้ว(คับ|ครับ)/g, '').trim() };
  if (clean.indexOf('รออะไหล่') > -1) return { type: 'TASK_TAG', tag: 'รออะไหล่', group: 'PROGRESS', note: clean.replace(/รออะไหล่/g, '').trim() };
  if (clean.indexOf('ติดปัญหา') > -1 || /^ปัญหา(\s+.*)?$/.test(clean) || /^ตัดสินใจ(\s+.*)?$/.test(clean)) {
    return { type: 'TASK_TAG', tag: 'ติดปัญหา', group: 'PROGRESS', note: clean.replace(/^(ติดปัญหา|ปัญหา|ตัดสินใจ)\s*/, '').trim() };
  }
  if (clean.indexOf('ปิดงาน') > -1 || /^เสร็จสิ้น(\s+.*)?$/.test(clean)) {
    return { type: 'TASK_TAG', tag: 'ปิดงาน', group: 'PROGRESS', supervisorOnly: true, note: clean.replace(/(ปิดงาน|เสร็จสิ้น)/g, '').trim() };
  }
  if (clean.indexOf('ยกเลิกงาน') > -1) {
    return { type: 'TASK_TAG', tag: 'ยกเลิกงาน', group: 'PROGRESS', supervisorOnly: true, note: clean.replace(/ยกเลิกงาน/g, '').trim() };
  }
  if (clean === 'เปลี่ยนทีม' || clean === 'สลับช่าง' || clean === 'เปลี่ยนช่าง' || clean === 'ปรับทีม' || clean === 'เปลี่ยนทีม / สลับช่าง') {
    return { type: 'SWAP_TEAM', supervisorOnly: true };
  }

  // กลุ่มที่ 3: การเบิกเงิน
  if (clean.indexOf('ขอซื้ออะไหล่') > -1 || clean.indexOf('ขอเติมน้ำมัน') > -1 || /^ซื้ออะไหล่(\s+.*)?$/.test(clean)) {
    return { type: 'TASK_TAG', tag: 'ขอซื้ออะไหล่', group: 'FINANCE', allowGeneral: true, note: clean.replace(/(ขอซื้ออะไหล่\/เติมน้ำมัน|ขอซื้ออะไหล่|ขอเติมน้ำมัน|ซื้ออะไหล่)/g, '').trim() };
  }
  if (clean.indexOf('อนุมัติให้ซื้อของ') > -1 || clean.indexOf('อนุมัติซื้อ') > -1) {
    return { type: 'TASK_TAG', tag: 'อนุมัติให้ซื้อของ/เติมน้ำมัน', group: 'FINANCE', supervisorOnly: true, allowGeneral: true, note: clean.replace(/(อนุมัติให้ซื้อของ\/เติมน้ำมัน|อนุมัติให้ซื้อของ|อนุมัติซื้อ\/น้ำมัน|อนุมัติซื้อ)/g, '').trim() };
  }
  if (clean.indexOf('โอนเงินมาหน่อย') > -1) {
    return { type: 'TASK_TAG', tag: 'โอนเงินมาหน่อย', group: 'FINANCE', allowGeneral: true, note: clean.replace(/โอนเงินมาหน่อย/g, '').trim() };
  }
  if (clean.indexOf('โอนเงินเรียบร้อย') > -1) {
    return { type: 'TASK_TAG', tag: 'โอนเงินเรียบร้อย', group: 'FINANCE', supervisorOnly: true, allowGeneral: true, note: clean.replace(/โอนเงินเรียบร้อย/g, '').trim() };
  }
  if (clean.indexOf('รับของเรียบร้อย') > -1) {
    return { type: 'TASK_TAG', tag: 'รับของเรียบร้อย', group: 'FINANCE', allowGeneral: true, note: clean.replace(/รับของเรียบร้อย/g, '').trim() };
  }

  return null;
}

function getTaskCandidatesForTag_(tag, senderStaff) {
  // อ่านงานที่เปิดอยู่จากแคชหน่วยความจำ (OPEN_TASKS_CACHE ~10ms, ไม่รวมงานที่ยังรออนุมัติแผน)
  const allOpen = getOpenTasksCache_();
  let candidates = [];
  if (tag === 'ปิดงาน') {
    candidates = allOpen.filter(t => t.status === 'รอตรวจรับ');
    if (candidates.length === 0) candidates = allOpen;
  } else if (tag === 'ยกเลิกงาน') {
    candidates = allOpen;
  } else if (tag === 'อนุมัติให้ซื้อของ/เติมน้ำมัน' || tag === 'โอนเงินมาหน่อย' || tag === 'โอนเงินเรียบร้อย' || tag === 'รับของเรียบร้อย') {
    const priorityTasks = allOpen.filter(t => t.status === 'รออะไหล่' || t.status === 'รอตัดสินใจ');
    const otherTasks = allOpen.filter(t => t.status !== 'รออะไหล่' && t.status !== 'รอตัดสินใจ');
    candidates = priorityTasks.concat(otherTasks);
  } else {
    candidates = senderStaff ? allOpen.filter(t => isAssignedTo_(t.assignee, senderStaff.name)) : [];
    if (candidates.length === 0) candidates = allOpen;
  }
  return candidates.slice(0, 15);
}

function buildPartsApprovalFlex_(taskId, requesterLineId, folderInfo, taskDesc, senderName, note, driveFileId) {
  // กฎข้อ 2: การ์ดขอซื้ออะไหล่ในกลุ่มการเบิกเงินใช้พื้นหลังเหลือง + ตัวอักษรดำ (ส่งให้เฉพาะ Admin อนุมัติ)
  const bodyContents = [
    { type: 'text', text: '📂 ' + folderInfo.seqNo + '. ' + folderInfo.title, weight: 'bold', size: 'sm', wrap: true, color: '#000000' },
    { type: 'text', text: '📝 ' + taskDesc, size: 'sm', wrap: true, margin: 'xs', color: '#000000' },
    { type: 'text', text: '👷 ผู้ขอ: ' + senderName, size: 'xs', weight: 'bold', margin: 'sm', color: '#000000' },
    { type: 'text', text: '💬 รายละเอียด: ' + (note || 'ดูตามภาพแนบ'), size: 'xs', wrap: true, color: '#000000' }
  ];

  const bubble = {
    type: 'bubble',
    header: {
      type: 'box',
      layout: 'vertical',
      backgroundColor: '#facc15',
      contents: [
        { type: 'text', text: '🛒 ขออนุมัติซื้ออะไหล่ (สำหรับ Admin)', color: '#000000', weight: 'bold', size: 'md' }
      ]
    },
    body: { type: 'box', layout: 'vertical', backgroundColor: '#fef08a', contents: bodyContents },
    footer: {
      type: 'box',
      layout: 'horizontal',
      spacing: 'sm',
      backgroundColor: '#fef08a',
      contents: [
        {
          type: 'button',
          style: 'primary',
          color: '#059669',
          height: 'sm',
          action: { type: 'postback', label: '✅ อนุมัติ', displayText: '✔ อนุมัติซื้ออะไหล่', data: 'PARTS_OK|' + taskId + '|' + requesterLineId }
        },
        {
          type: 'button',
          style: 'primary',
          color: '#e11d48',
          height: 'sm',
          action: { type: 'postback', label: '❌ ไม่อนุมัติ', displayText: '✔ ไม่อนุมัติซื้ออะไหล่', data: 'PARTS_NO|' + taskId + '|' + requesterLineId }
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
      aspectMode: 'cover'
    };
    if (folderInfo && folderInfo.url && String(folderInfo.url).startsWith('https://')) {
      bubble.hero.action = { type: 'uri', uri: folderInfo.url };
    }
  }

  return {
    type: 'flex',
    altText: truncateStr_('ขออนุมัติซื้ออะไหล่: ' + (taskDesc || ''), 300),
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
  const list = (typeof getCachedStaffList_ === 'function') ? getCachedStaffList_() : getSheetObjects_(SHEETS.STAFF);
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

function hasAnyTag_(rawText) {
  return Boolean(detectLineCommand_(rawText));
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
      'จงอ่านข้อความทั้งหมดบนภาพ โดยเฉพาะกรอบแท็ก/หมายเหตุมุมซ้ายล่าง, รหัสงานสั้น (เช่น J01, J12, #J05, A101) และลายน้ำวันเวลา/สถานที่ ' +
      'แล้วคืนค่าเป็น JSON เท่านั้นตามโครงสร้างนี้:\n' +
      '{\n' +
      '  "tag": "เลือก 1 ค่าจาก [เปิดงานใหม่, newjob, กำลังทำงาน, เสร็จแล้วคับ, รออะไหล่, ติดปัญหา, ปิดงาน, ยกเลิกงาน, มา, กลับ, ลาป่วย, ลากิจ, Clock in, Clock out, ขอซื้ออะไหล่, อนุมัติให้ซื้อของ/เติมน้ำมัน, โอนเงินมาหน่อย, โอนเงินเรียบร้อย, รับของเรียบร้อย, NONE] โดยดูจากคำที่ปรากฏบนภาพหรือในกรอบหมายเหตุ (ไม่สนใจตัวพิมพ์เล็กใหญ่และเครื่องหมาย #)",\n' +
      '  "job_code": "รหัสงานสั้นที่ปรากฏบนภาพหรือในกรอบหมายเหตุ เช่น J01, J12, A101 (ตัดเครื่องหมาย # ออก หากไม่มีให้ใส่ค่าว่าง)",\n' +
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

// ============================================================================
// 11. CHAT COMMAND MENU SYSTEM (พิมพ์ "เมนู" เพื่อดู งานด่วน / เกินกำหนด / ชื่อช่าง ฯลฯ)
// แยกขอบเขตอัตโนมัติ: Admin/หัวหน้างาน/กลุ่มรวม = เห็นทั้งหมด | ช่างแชทส่วนตัว = เห็นเฉพาะงานตัวเอง
// ============================================================================
function buildMainMenuFlex_(senderStaff, isGroup, webAppUrl) {
  const role = senderStaff ? String(senderStaff.role || '').toUpperCase() : '';
  const isStaffPrivate = (!isGroup && role === 'STAFF');
  const isSup = (role === 'ADMIN' || role === 'SUPERVISOR');
  const settings = getSettingsMap_();
  const psLiffId = String(settings['PHOTO_STAMP_LIFF_ID'] || '').trim();
  const psUrl = psLiffId ? ('https://liff.line.me/' + encodeURIComponent(psLiffId)) : '';

  const buttons = [];
  if (psUrl) {
    buttons.push(
      { type: 'button', style: 'primary', color: '#0284c7', height: 'md', margin: 'xs', action: { type: 'uri', label: '📷 ถ่ายรูปประทับตรา / ส่งงาน (LIFF)', uri: psUrl } }
    );
  }
  if (isStaffPrivate) {
    buttons.push(
      { type: 'button', style: 'primary', color: '#1d4ed8', height: 'sm', margin: 'xs', action: { type: 'postback', label: '📋 งานของฉันทั้งหมด', displayText: '✔ ดูงานของฉัน', data: 'MENU_ACT|MY_TASKS' } },
      { type: 'button', style: 'primary', color: '#ea580c', height: 'sm', margin: 'xs', action: { type: 'postback', label: '🔥 งานด่วนของฉัน', displayText: '✔ ดูงานด่วนของฉัน', data: 'MENU_ACT|URGENT' } },
      { type: 'button', style: 'primary', color: '#dc2626', height: 'sm', margin: 'xs', action: { type: 'postback', label: '⏰ งานเกินกำหนดของฉัน', displayText: '✔ ดูงานเกินกำหนดของฉัน', data: 'MENU_ACT|OVERDUE' } },
      { type: 'button', style: 'secondary', height: 'sm', margin: 'xs', action: { type: 'postback', label: '🚧 งานติดขัดของฉัน', displayText: '✔ ดูงานติดขัดของฉัน', data: 'MENU_ACT|BLOCKED' } }
    );
  } else {
    if (isSup) {
      buttons.push(
        { type: 'button', style: 'primary', color: '#b91c1c', height: 'md', margin: 'xs', action: { type: 'postback', label: '🚩 งานรอดำเนินการ (Red Flag)', displayText: '🚩 ตรวจรายการค้างรอหัวหน้าจัดการ', data: 'MENU_ACT|RED_FLAG' } }
      );
      if (psUrl) {
        buttons.push(
          { type: 'button', style: 'primary', color: '#059669', height: 'md', margin: 'xs', action: { type: 'uri', label: '🆕 เปิดงานใหม่ (LIFF)', uri: psUrl + '?tab=NEW_JOB' } },
          { type: 'button', style: 'primary', color: '#4338ca', height: 'md', margin: 'xs', action: { type: 'uri', label: '📅 ส่งแผนงานล่วงหน้า (LIFF)', uri: psUrl + '?tab=PLAN' } }
        );
      } else {
        buttons.push(
          { type: 'button', style: 'primary', color: '#4338ca', height: 'md', margin: 'xs', action: { type: 'postback', label: '📅 ส่งแผนงานล่วงหน้า (LIFF)', displayText: '✔ ส่งแผนงานล่วงหน้า', data: 'MENU_ACT|PLAN_ADVANCE' } }
        );
      }
    }
    buttons.push(
      { type: 'button', style: 'primary', color: '#ea580c', height: 'sm', margin: 'xs', action: { type: 'postback', label: '🔥 งานด่วน (ด่วนมาก/ด่วน)', displayText: '✔ ดูงานด่วนทั้งหมด', data: 'MENU_ACT|URGENT' } },
      { type: 'button', style: 'primary', color: '#dc2626', height: 'sm', margin: 'xs', action: { type: 'postback', label: '⏰ งานเกินกำหนด', displayText: '✔ ดูงานเกินกำหนด', data: 'MENU_ACT|OVERDUE' } },
      { type: 'button', style: 'primary', color: '#0f766e', height: 'sm', margin: 'xs', action: { type: 'postback', label: '👷 ดูงานตามชื่อช่าง', displayText: '✔ เลือกดูงานตามชื่อช่าง', data: 'MENU_ACT|BY_STAFF' } },
      { type: 'button', style: 'primary', color: '#db2777', height: 'sm', margin: 'xs', action: { type: 'postback', label: '🩷 งานรอตรวจรับ', displayText: '✔ ดูงานรอตรวจรับ', data: 'MENU_ACT|REVIEW' } },
      { type: 'button', style: 'secondary', height: 'sm', margin: 'xs', action: { type: 'postback', label: '🚧 งานติดขัด (อะไหล่/ปัญหา)', displayText: '✔ ดูงานติดขัด', data: 'MENU_ACT|BLOCKED' } },
      { type: 'button', style: 'primary', color: '#0369a1', height: 'sm', margin: 'xs', action: { type: 'postback', label: '🕒 สรุปลงเวลาวันนี้ (Clock in/out)', displayText: '🕒 ดูสรุปลงเวลาวันนี้', data: 'MENU_ACT|TODAY_ATTENDANCE' } },
      { type: 'button', style: 'secondary', height: 'sm', margin: 'xs', action: { type: 'postback', label: '📊 สรุปภาพรวมวันนี้ + ลงเวลา', displayText: '✔ ดูสรุปภาพรวมวันนี้', data: 'MENU_ACT|SUMMARY' } }
    );
  }

  // แยกทางเข้าเมนู การมาทำงาน และ การเบิกเงิน ไว้ชัดเจน
  buttons.push(
    { type: 'separator', margin: 'md', color: '#cbd5e1' },
    { type: 'button', style: 'primary', color: '#0f766e', height: 'sm', margin: 'sm', action: { type: 'postback', label: '🕒 การมาทำงาน (มา/กลับ/ลา)', displayText: '✔ เปิดเมนูการมาทำงาน', data: 'MENU_ACT|GROUP_ATT' } },
    { type: 'button', style: 'primary', color: '#b45309', height: 'sm', margin: 'xs', action: { type: 'postback', label: '💰 การเบิกเงิน / ซื้อของ', displayText: '✔ เปิดเมนูการเบิกเงิน', data: 'MENU_ACT|GROUP_FIN' } }
  );

  const menuOrgName = truncateStr_((getSettingsMap_()['ORG_NAME'] || 'ติดตามงาน').trim(), 28);
  return {
    type: 'flex',
    altText: 'เมนูคำสั่ง — ' + menuOrgName,
    contents: {
      type: 'bubble',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#1e3a8a',
        contents: [
          { type: 'text', text: '📋 ' + menuOrgName, color: '#ffffff', weight: 'bold', size: 'md', wrap: true },
          { type: 'text', text: isStaffPrivate ? ('👷 โหมดช่าง: ' + senderStaff.name) : '👑 โหมดภาพรวมทั้งหมด', color: '#bfdbfe', size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'xs',
        contents: buttons
      }
    },
    quickReply: { items: buildMainGroupQuickReplies_() }
  };
}

function replyMenuQuery_(channelToken, replyToken, queryType, senderStaff, isGroup) {
  const settings = getSettingsMap_();
  const webAppUrl = settings['WEB_APP_URL'] || '';
  const role = senderStaff ? String(senderStaff.role || '').toUpperCase() : '';
  const filterBySelf = (queryType === 'MY_TASKS') || (!isGroup && role === 'STAFF');

  const todayIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const todayDate = new Date(todayIso + 'T00:00:00');
  let openTasks = (typeof getFastOpenTasksForLine_ === 'function')
    ? getFastOpenTasksForLine_().slice()
    : getActiveSubTasks_().filter(t => t.status !== 'เสร็จสิ้น' && t.status !== 'ยกเลิก');

  if (filterBySelf) {
    if (!senderStaff) {
      sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ ยังไม่พบ LINE User ID ของคุณในระบบ กรุณาพิมพ์ /myid ส่งให้ Admin เพิ่มในหน้าทีมงานครับ' }]);
      return;
    }
    openTasks = openTasks.filter(t => isAssignedTo_(t.assignee, senderStaff.name));
  }

  // กรณี "สรุปภาพรวมวันนี้"
  if (queryType === 'SUMMARY') {
    const overdueCount = openTasks.filter(t => t.due_date && String(t.due_date).slice(0, 10) < todayIso).length;
    const urgentCount = openTasks.filter(t => t.priority === 'ด่วนมาก' || t.priority === 'ด่วน').length;
    const reviewCount = openTasks.filter(t => t.status === 'รอตรวจรับ').length;
    const partsCount = openTasks.filter(t => t.status === 'รออะไหล่').length;
    const issueCount = openTasks.filter(t => t.status === 'ติดปัญหา' || t.status === 'รอตัดสินใจ').length;
    const inProgCount = openTasks.filter(t => t.status === 'กำลังดำเนินการ').length;

    // เช็กรายชื่อช่างที่ลงเวลาเข้างาน / ลางาน วันนี้ (อ่านเฉพาะท้ายตารางเพื่อความเร็ว)
    const todayAllAtt = getSheetTailObjects_(SHEETS.ATTENDANCE, 300)
      .filter(a => String(a.timestamp || '').startsWith(todayIso));
    const todayIn = todayAllAtt.filter(a => {
      const act = String(a.action || '').trim().toLowerCase();
      return act === 'มา' || act.includes('in');
    });
    const todayLeave = todayAllAtt.filter(a => {
      const act = String(a.action || '').trim();
      return act === 'ลาป่วย' || act === 'ลากิจ' || act === 'อื่นๆ';
    });
    const clockedInNames = Array.from(new Set(todayIn.map(a => a.staff_name).filter(Boolean)));
    const leaveLabels = Array.from(new Set(todayLeave.map(a => a.staff_name + ' (' + a.action + (a.note ? ': ' + truncateStr_(a.note, 20) : '') + ')').filter(Boolean)));

    const bodyRows = [
      { type: 'text', text: '📌 งานค้างทั้งหมด: ' + openTasks.length + ' รายการ', weight: 'bold', size: 'sm', color: '#0f172a' },
      { type: 'text', text: '🔥 งานด่วน/ด่วนมาก: ' + urgentCount + '  |  ⏰ เกินกำหนด: ' + overdueCount, size: 'xs', color: overdueCount > 0 ? '#dc2626' : '#334155', weight: 'bold', margin: 'xs' },
      { type: 'text', text: '🔵 กำลังทำ: ' + inProgCount + '  |  🩷 รอตรวจรับ: ' + reviewCount, size: 'xs', color: '#334155', margin: 'xs' },
      { type: 'text', text: '🟠 รออะไหล่: ' + partsCount + '  |  🚨 ปัญหา/ตัดสินใจ: ' + issueCount, size: 'xs', color: '#334155', margin: 'xs' },
      { type: 'separator', margin: 'md' },
      { type: 'text', text: '🟢 ช่างที่ลงเวลาเข้างานวันนี้ (' + clockedInNames.length + ' คน):', weight: 'bold', size: 'xs', color: '#166534', margin: 'md' },
      { type: 'text', text: clockedInNames.length ? clockedInNames.join(', ') : 'ยังไม่มีการลงเวลาเข้างานวันนี้', size: 'xs', color: '#334155', wrap: true, margin: 'xs' }
    ];
    if (leaveLabels.length) {
      bodyRows.push(
        { type: 'text', text: '📝 ลางาน / อื่นๆ วันนี้ (' + leaveLabels.length + ' รายการ):', weight: 'bold', size: 'xs', color: '#b45309', margin: 'sm' },
        { type: 'text', text: leaveLabels.join(', '), size: 'xs', color: '#334155', wrap: true, margin: 'xs' }
      );
    }

    const bubble = {
      type: 'bubble',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#1e3a8a',
        contents: [
          { type: 'text', text: '📊 สรุปภาพรวมวันนี้ (' + todayIso + ')', color: '#ffffff', weight: 'bold', size: 'md' }
        ]
      },
      body: { type: 'box', layout: 'vertical', backgroundColor: '#eff6ff', contents: bodyRows }
    };
    sendLineReply_(channelToken, replyToken, [{ type: 'flex', altText: 'สรุปภาพรวมวันนี้ ' + todayIso, contents: bubble }]);
    return;
  }

  let list = [];
  let title = '', subtitle = '', headerBg = '#1e3a8a', bodyBg = '#f8fafc';
  const scopeLabel = filterBySelf ? ('เฉพาะของ ' + senderStaff.name) : 'ภาพรวมทั้งหมด';

  if (queryType === 'URGENT') {
    list = openTasks
      .filter(t => t.priority === 'ด่วนมาก' || t.priority === 'ด่วน')
      .sort((a, b) => (a.priority === 'ด่วนมาก' ? 0 : 1) - (b.priority === 'ด่วนมาก' ? 0 : 1));
    title = '🔥 รายการงานด่วน';
    subtitle = scopeLabel + ' • พบ ' + list.length + ' รายการ';
    headerBg = '#ea580c'; bodyBg = '#ffedd5';
  } else if (queryType === 'OVERDUE') {
    list = openTasks
      .filter(t => t.due_date && String(t.due_date).slice(0, 10) < todayIso)
      .map(t => {
        const d = new Date(String(t.due_date).slice(0, 10) + 'T00:00:00');
        const lateDays = Math.max(1, Math.floor((todayDate.getTime() - d.getTime()) / 86400000));
        return { ...t, _lateDays: lateDays };
      })
      .sort((a, b) => b._lateDays - a._lateDays);
    title = '⏰ รายการงานเกินกำหนด';
    subtitle = scopeLabel + ' • เกินกำหนด ' + list.length + ' รายการ';
    headerBg = '#dc2626'; bodyBg = '#fee2e2';
  } else if (queryType === 'REVIEW') {
    list = openTasks.filter(t => t.status === 'รอตรวจรับ');
    title = '🩷 งานรอตรวจรับ';
    subtitle = scopeLabel + ' • รอตรวจ ' + list.length + ' รายการ';
    headerBg = '#db2777'; bodyBg = '#fce7f3';
  } else if (queryType === 'BLOCKED') {
    list = openTasks.filter(t => t.status === 'รออะไหล่' || t.status === 'ติดปัญหา' || t.status === 'รอตัดสินใจ');
    title = '🚧 งานติดขัด (อะไหล่/ปัญหา/ตัดสินใจ)';
    subtitle = scopeLabel + ' • พบ ' + list.length + ' รายการ';
    headerBg = '#b45309'; bodyBg = '#fef3c7';
  } else {
    // MY_TASKS — คำนวณวันเลยกำหนดและเรียงงานเลยกำหนด/ด่วนมากขึ้นบน
    const prioRank = p => (p === 'ด่วนมาก' ? 0 : (p === 'ด่วน' ? 1 : 2));
    list = openTasks.map(t => {
      let lateDays = 0;
      if (t.due_date && String(t.due_date).slice(0, 10) < todayIso) {
        const d = new Date(String(t.due_date).slice(0, 10) + 'T00:00:00');
        lateDays = Math.max(1, Math.floor((todayDate.getTime() - d.getTime()) / 86400000));
      }
      return { ...t, _lateDays: lateDays };
    }).sort((a, b) => (b._lateDays - a._lateDays) || (prioRank(a.priority) - prioRank(b.priority)));
    title = '📋 งานค้างของ ' + (senderStaff ? senderStaff.name : 'ฉัน');
    subtitle = 'งานที่ยังไม่ปิดทั้งหมด ' + list.length + ' รายการ • แตะงานเพื่อดูรูปและรายละเอียดเต็ม';
    headerBg = '#0284c7'; bodyBg = '#f1f5f9';
  }

  let viewToken = '';
  if (list.length > 0 && webAppUrl && String(webAppUrl).indexOf('https://') === 0) {
    try {
      viewToken = issueMobileTaskViewToken_({
        viewerName: senderStaff ? senderStaff.name : '',
        viewerRole: role || (isGroup ? 'SUPERVISOR' : 'STAFF'),
        scope: queryType || 'MY_TASKS',
        targetStaffName: filterBySelf && senderStaff ? senderStaff.name : '',
        title: title
      });
    } catch (e) {}
  }

  const flex = buildMenuTaskListFlex_(title, subtitle, headerBg, bodyBg, list, webAppUrl, {
    viewToken: viewToken,
    hideAssignee: filterBySelf
  });
  sendLineReply_(channelToken, replyToken, [flex]);
}

function replyMenuStaffPicker_(channelToken, replyToken) {
  // แสดงเฉพาะช่างที่ผูก line_user_id แล้วเท่านั้น (อ่านจากแคชความเร็วสูง)
  const rawStaff = (typeof getCachedStaffList_ === 'function') ? getCachedStaffList_() : getSheetObjects_(SHEETS.STAFF);
  const staffList = rawStaff
    .filter(s => isTrue_(s.is_active) && String(s.line_user_id || '').trim() !== '' && String(s.role || '').toUpperCase() !== 'EMPLOYEE');
  if (!staffList.length) {
    sendLineReply_(channelToken, replyToken, [{
      type: 'text',
      text: '⚠️ ยังไม่มีรายชื่อช่างที่ผูก LINE User ID ในระบบ\n(Admin สามารถเพิ่ม LINE User ID ได้ที่หน้า "ตั้งค่า & ทีมงาน" ในเว็บแอปครับ)'
    }]);
    return;
  }
  const workloadMap = getStaffWorkloadMap_();
  const sorted = staffList.slice().sort((a, b) => (workloadMap[b.name] || 0) - (workloadMap[a.name] || 0)); // เรียงคนงานเยอะสุดขึ้นบนเพื่อตามงานง่าย
  const picMap = getLineProfilePictureMap_(channelToken, sorted);

  const perPage = 9;
  const totalPages = Math.max(1, Math.ceil(sorted.length / perPage));
  const bubbles = [];

  for (let p = 0; p < totalPages && p < 10; p++) {
    const chunk = sorted.slice(p * perPage, (p + 1) * perPage);
    const gridRows = buildStaffAvatarGridRows_(
      chunk,
      workloadMap,
      picMap,
      s => ({
        data: 'MENU_STAFF|' + s.staff_id,
        displayText: '✔ ดูงานของ: ' + s.name
      }),
      p * perPage
    );

    const pageTag = totalPages > 1 ? (' (หน้า ' + (p + 1) + '/' + totalPages + ')') : '';
    bubbles.push({
      type: 'bubble',
      size: 'mega',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#0f766e',
        paddingAll: '14px',
        contents: [
          { type: 'text', text: '👷 ดูงานตามชื่อช่าง' + pageTag, color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: 'แตะที่รูปโปรไฟล์ช่างเพื่อดูคิวงานค้างทั้งหมด', color: '#ccfbf1', size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#ffffff',
        paddingAll: '12px',
        contents: [
          { type: 'text', text: '🟢 ว่าง • 🟡 ค้าง 1-3 งาน • 🔴 ค้าง 4+ งาน [เรียงค้างเยอะขึ้นก่อน]', size: 'xxs', color: '#64748b', wrap: true },
          { type: 'separator', margin: 'sm', color: '#e2e8f0' },
          ...gridRows
        ]
      }
    });
  }

  sendLineReply_(channelToken, replyToken, [{
    type: 'flex',
    altText: 'เลือกชื่อช่างเพื่อดูรายการงานค้าง',
    contents: bubbles.length === 1 ? bubbles[0] : { type: 'carousel', contents: bubbles }
  }]);
}

function replyMenuTasksByStaff_(channelToken, replyToken, staffId, viewerStaff) {
  const settings = getSettingsMap_();
  const rawStaff = (typeof getCachedStaffList_ === 'function') ? getCachedStaffList_() : getSheetObjects_(SHEETS.STAFF);
  const staff = rawStaff.find(s => String(s.staff_id) === String(staffId));
  if (!staff) {
    sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ ไม่พบรายชื่อช่างนี้ในระบบ' }]);
    return;
  }

  const todayIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const todayDate = new Date(todayIso + 'T00:00:00');
  const sourceOpen = (typeof getFastOpenTasksForLine_ === 'function')
    ? getFastOpenTasksForLine_()
    : getActiveSubTasks_().filter(t => t.status !== 'เสร็จสิ้น' && t.status !== 'ยกเลิก');
  const list = sourceOpen
    .filter(t => isAssignedTo_(t.assignee, staff.name))
    .map(t => {
      let lateDays = 0;
      if (t.due_date && String(t.due_date).slice(0, 10) < todayIso) {
        const d = new Date(String(t.due_date).slice(0, 10) + 'T00:00:00');
        lateDays = Math.max(1, Math.floor((todayDate.getTime() - d.getTime()) / 86400000));
      }
      return { ...t, _lateDays: lateDays };
    })
    .sort((a, b) => b._lateDays - a._lateDays);

  const webAppUrl = String(settings['WEB_APP_URL'] || '').trim();
  const cardTitle = '👷 งานค้างของ ' + staff.name;
  let viewToken = '';
  if (list.length > 0 && webAppUrl.indexOf('https://') === 0) {
    try {
      viewToken = issueMobileTaskViewToken_({
        viewerName: viewerStaff ? viewerStaff.name : staff.name,
        viewerRole: viewerStaff ? String(viewerStaff.role || 'SUPERVISOR').toUpperCase() : 'SUPERVISOR',
        scope: 'STAFF_TASKS',
        targetStaffName: staff.name,
        title: cardTitle
      });
    } catch (e) {}
  }

  const flex = buildMenuTaskListFlex_(
    cardTitle,
    'ทั้งหมด ' + list.length + ' รายการ • แตะงานเพื่อดูรูปและรายละเอียดเต็ม',
    list.some(t => t._lateDays > 0) ? '#dc2626' : '#0f766e',
    '#f1f5f9',
    list,
    webAppUrl,
    { viewToken: viewToken, hideAssignee: true }
  );
  sendLineReply_(channelToken, replyToken, [flex]);
}

function buildMenuTaskListFlex_(title, subtitle, headerBg, bodyBg, tasks, webAppUrl, opts) {
  const options = opts || {};
  const viewToken = String(options.viewToken || '').trim();
  const cleanWebUrl = String(webAppUrl || '').trim();
  const baseViewUrl = (viewToken && cleanWebUrl.indexOf('https://') === 0)
    ? (cleanWebUrl + (cleanWebUrl.indexOf('?') === -1 ? '?' : '&') + 'mode=taskview&mt=' + encodeURIComponent(viewToken))
    : '';
  const verStr = (typeof APP_VERSION !== 'undefined') ? APP_VERSION : 'v3.5.0';

  const statusColorOf = st => {
    if (st === 'กำลังดำเนินการ') return { bg: '#dbeafe', fg: '#1d4ed8' };
    if (st === 'รออะไหล่') return { bg: '#ffedd5', fg: '#c2410c' };
    if (st === 'รอตรวจรับ') return { bg: '#fce7f3', fg: '#be185d' };
    if (st === 'ติดปัญหา' || st === 'รอตัดสินใจ') return { bg: '#fee2e2', fg: '#b91c1c' };
    return { bg: '#fef9c3', fg: '#854d0e' };
  };

  // ใช้ค่า _photoCount จากแคชความเร็วสูงทันที (0 ms) และสแกน TaskLogs เฉพาะกรณีที่ไม่ได้ส่ง _photoCount มาเท่านั้น!
  const photoCountMap = {};
  if (tasks && tasks.length > 0) {
    const shown = tasks.slice(0, 10);
    const needFallbackScan = shown.some(t => typeof t._photoCount !== 'number');
    if (!needFallbackScan) {
      shown.forEach(t => { photoCountMap[String(t.task_id || '')] = t._photoCount || 0; });
    } else {
      const shownIds = {};
      shown.forEach(t => {
        const tid = String(t.task_id || '');
        shownIds[tid] = true;
        photoCountMap[tid] = String(t.initial_photo_url || '').trim() ? 1 : 0;
      });
      try {
        getSheetObjects_(SHEETS.TASK_LOGS).forEach(l => {
          const tid = String(l.task_id || '');
          if (!shownIds[tid]) return;
          const c = (typeof wrCountLogImages_ === 'function') ? wrCountLogImages_(l) : 0;
          photoCountMap[tid] = (photoCountMap[tid] || 0) + c;
        });
      } catch (e) {}
    }
  }

  const bodyContents = [];
  if (!tasks || tasks.length === 0) {
    bodyContents.push({
      type: 'text',
      text: '🎉 ไม่มีรายการงานในหมวดนี้ครับ',
      size: 'sm',
      color: '#166534',
      weight: 'bold',
      align: 'center',
      margin: 'md'
    });
  } else {
    tasks.slice(0, 10).forEach((t, idx) => {
      const stLabel = formatLineStatus_(t.status);
      const stCol = statusColorOf(String(t.status || '').trim());
      const isLate = Number(t._lateDays || 0) > 0;
      const codePfx = t.job_code ? ('[' + String(t.job_code).trim() + '] ') : '';
      const prioIcon = t.priority === 'ด่วนมาก' ? '🔥 ' : (t.priority === 'ด่วน' ? '⚡ ' : '');
      const locBit = t.location ? ('📍 ' + truncateStr_(t.location, 22)) : '';
      const dueBit = isLate
        ? ('⚠️ เลย ' + t._lateDays + ' วัน')
        : (t.due_date ? ('📅 ' + String(t.due_date).slice(0, 10)) : '');
      const photoCnt = photoCountMap[String(t.task_id || '')] || 0;
      const photoBit = photoCnt > 0 ? ('📷 ' + photoCnt) : '';
      const metaBits = [locBit, dueBit, photoBit].filter(Boolean);
      if (!options.hideAssignee) metaBits.unshift('👷 ' + (t.assignee || 'ยังไม่มอบหมาย'));

      const cardRows = [
        {
          type: 'box',
          layout: 'horizontal',
          alignItems: 'center',
          spacing: 'xs',
          contents: [
            {
              type: 'text',
              text: (idx + 1) + '. ' + prioIcon + codePfx + truncateStr_(t.description, 72),
              size: 'sm',
              weight: 'bold',
              color: '#0f172a',
              wrap: true,
              flex: 1
            }
          ]
        },
        {
          type: 'box',
          layout: 'horizontal',
          alignItems: 'center',
          spacing: 'xs',
          margin: 'xs',
          contents: [
            {
              type: 'box',
              layout: 'vertical',
              backgroundColor: isLate ? '#fee2e2' : stCol.bg,
              cornerRadius: '99px',
              paddingTop: '2px',
              paddingBottom: '2px',
              paddingStart: '7px',
              paddingEnd: '7px',
              flex: 0,
              contents: [
                { type: 'text', text: stLabel || '-', size: 'xxs', weight: 'bold', color: isLate ? '#b91c1c' : stCol.fg }
              ]
            },
            {
              type: 'text',
              text: metaBits.length ? metaBits.join(' • ') : 'แตะเพื่อดูรายละเอียด',
              size: 'xxs',
              color: isLate ? '#b91c1c' : '#475569',
              wrap: true,
              flex: 1
            }
          ].concat(baseViewUrl ? [{
            type: 'text',
            text: 'ดูเต็ม ›',
            size: 'xxs',
            weight: 'bold',
            color: '#1d4ed8',
            align: 'end',
            flex: 0
          }] : [])
        }
      ];

      if (t.remarks && String(t.remarks).trim()) {
        cardRows.push({
          type: 'text',
          text: '📝 ' + truncateStr_(String(t.remarks).trim(), 60),
          size: 'xxs',
          color: '#92400e',
          wrap: true,
          margin: 'xs'
        });
      }

      const itemBox = {
        type: 'box',
        layout: 'horizontal',
        backgroundColor: '#ffffff',
        cornerRadius: '10px',
        borderWidth: '1px',
        borderColor: isLate ? '#fca5a5' : '#e2e8f0',
        margin: idx === 0 ? 'none' : 'sm',
        contents: [
          {
            type: 'box',
            layout: 'vertical',
            width: '4px',
            backgroundColor: isLate ? '#dc2626' : stCol.fg,
            contents: []
          },
          {
            type: 'box',
            layout: 'vertical',
            flex: 1,
            paddingAll: '9px',
            contents: cardRows
          }
        ]
      };

      if (baseViewUrl) {
        itemBox.action = {
          type: 'uri',
          label: 'ดูรายละเอียดงาน',
          uri: baseViewUrl + '&tid=' + encodeURIComponent(String(t.task_id || ''))
        };
      }

      bodyContents.push(itemBox);
    });

    if (tasks.length > 10) {
      bodyContents.push({
        type: 'text',
        text: '...และอีก ' + (tasks.length - 10) + ' รายการ (กดปุ่มด้านล่างเพื่อดูทั้งหมด)',
        size: 'xxs',
        color: '#475569',
        weight: 'bold',
        margin: 'md',
        align: 'center'
      });
    }
  }

  const bubble = {
    type: 'bubble',
    size: 'mega',
    header: {
      type: 'box',
      layout: 'vertical',
      backgroundColor: headerBg,
      paddingAll: '14px',
      contents: [
        { type: 'text', text: truncateStr_(title, 38), color: '#ffffff', weight: 'bold', size: 'md', wrap: true },
        { type: 'text', text: truncateStr_(subtitle, 60), color: '#f8fafc', size: 'xs', margin: 'xs', wrap: true }
      ]
    },
    body: {
      type: 'box',
      layout: 'vertical',
      backgroundColor: bodyBg || '#f1f5f9',
      paddingAll: '10px',
      contents: bodyContents
    }
  };

  if (baseViewUrl && tasks && tasks.length > 0) {
    bubble.footer = {
      type: 'box',
      layout: 'vertical',
      backgroundColor: '#ffffff',
      paddingAll: '10px',
      spacing: 'xs',
      contents: [
        {
          type: 'button',
          style: 'primary',
          color: headerBg || '#0284c7',
          height: 'sm',
          action: {
            type: 'uri',
            label: '📋 ดูทั้งหมดพร้อมรูป (' + tasks.length + ' งาน)',
            uri: baseViewUrl
          }
        },
        {
          type: 'text',
          text: 'แตะที่แต่ละงานเพื่อดูรูปเต็มและกดเริ่ม/จบงานได้เลย · ' + verStr,
          size: 'xxs',
          color: '#64748b',
          align: 'center',
          wrap: true
        }
      ]
    };
  }

  return {
    type: 'flex',
    altText: title + ' (' + (tasks ? tasks.length : 0) + ' รายการ)',
    contents: bubble
  };
}

// ============================================================================
// 11. LINE RICH MENU MANAGEMENT (สร้าง / อัปโหลดภาพ / ผูกแยกตามสิทธิ์ หัวหน้า vs ช่าง)
// ============================================================================
function installLineRichMenus(token, payload) {
  requireAuth_(token, 'SUPERVISOR');
  const settings = getSettingsMap_();
  const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  if (!channelToken) {
    throw new Error('กรุณากรอก LINE Channel Access Token และกดบันทึกการตั้งค่าก่อนติดตั้ง Rich Menu');
  }

  const mode = String((payload && payload.mode) || 'ROLE_BASED').toUpperCase() === 'SINGLE' ? 'SINGLE' : 'ROLE_BASED';
  const supImgB64 = String((payload && payload.supImageBase64) || '').trim();
  const staffImgB64 = String((payload && payload.staffImageBase64) || '').trim();
  const hkImgB64 = String((payload && payload.hkImageBase64) || '').trim();
  const driverImgB64 = String((payload && payload.driverImageBase64) || '').trim();
  const empImgB64 = String((payload && payload.empImageBase64) || '').trim();
  if (!supImgB64) throw new Error('ไม่พบภาพ Rich Menu สำหรับหัวหน้างาน');
  if (mode === 'ROLE_BASED' && !staffImgB64) throw new Error('ไม่พบภาพ Rich Menu สำหรับช่าง');

  const psLiffId = String(settings['PHOTO_STAMP_LIFF_ID'] || '').trim();
  const oldSupId = String(settings['RICH_MENU_SUP_ID'] || '').trim();
  const oldStaffId = String(settings['RICH_MENU_STAFF_ID'] || '').trim();
  const oldHkId = String(settings['RICH_MENU_HK_ID'] || '').trim();
  const oldDriverId = String(settings['RICH_MENU_DRIVER_ID'] || '').trim();
  const oldEmpId = String(settings['RICH_MENU_EMP_ID'] || '').trim();

  // 1) สร้างและอัปโหลด Rich Menu ชุดหัวหน้างาน
  const supMenuDef = buildRichMenuDefinition_('SUP', psLiffId);
  const newSupId = createLineRichMenu_(channelToken, supMenuDef);
  uploadLineRichMenuImage_(channelToken, newSupId, supImgB64);

  let newStaffId = '';
  let newHkId = '';
  let newDriverId = '';
  let newEmpId = '';
  const allStaff = getSheetObjects_(SHEETS.STAFF).filter(s => isTrue_(s.is_active) && /^U[0-9a-fA-F]{10,}$/.test(String(s.line_user_id || '').trim()));
  const supUserIds = Array.from(new Set(allStaff.filter(s => {
    const r = String(s.role || '').toUpperCase();
    return r === 'ADMIN' || r === 'SUPERVISOR';
  }).map(s => String(s.line_user_id).trim())));
  const hkUserIds = Array.from(new Set(allStaff.filter(s => {
    const r = String(s.role || '').toUpperCase();
    return r === 'HOUSEKEEPER';
  }).map(s => String(s.line_user_id).trim())));
  const driverUserIds = Array.from(new Set(allStaff.filter(s => {
    const r = String(s.role || '').toUpperCase();
    return r === 'DRIVER';
  }).map(s => String(s.line_user_id).trim())));
  const empUserIds = Array.from(new Set(allStaff.filter(s => {
    const r = String(s.role || '').toUpperCase();
    return r === 'EMPLOYEE';
  }).map(s => String(s.line_user_id).trim())));
  const staffUserIds = Array.from(new Set(allStaff.filter(s => {
    const r = String(s.role || '').toUpperCase();
    return r !== 'ADMIN' && r !== 'SUPERVISOR' && r !== 'HOUSEKEEPER' && r !== 'DRIVER' && r !== 'EMPLOYEE';
  }).map(s => String(s.line_user_id).trim())));

  if (mode === 'ROLE_BASED') {
    // 2) สร้างและอัปโหลด Rich Menu ชุดช่าง
    const staffMenuDef = buildRichMenuDefinition_('STAFF', psLiffId);
    newStaffId = createLineRichMenu_(channelToken, staffMenuDef);
    uploadLineRichMenuImage_(channelToken, newStaffId, staffImgB64);

    // 3) สร้างและอัปโหลด Rich Menu ชุดแม่บ้าน 3 ปุ่มใหญ่
    if (hkImgB64) {
      const hkMenuDef = buildRichMenuDefinition_('HOUSEKEEPER', psLiffId);
      newHkId = createLineRichMenu_(channelToken, hkMenuDef);
      uploadLineRichMenuImage_(channelToken, newHkId, hkImgB64);
    }

    // 4) สร้างและอัปโหลด Rich Menu ชุดคนขับรถ 6 ปุ่ม (v5.0.0)
    if (driverImgB64) {
      const driverMenuDef = buildRichMenuDefinition_('DRIVER', psLiffId);
      newDriverId = createLineRichMenu_(channelToken, driverMenuDef);
      uploadLineRichMenuImage_(channelToken, newDriverId, driverImgB64);
    }

    // 5) สร้างและอัปโหลด Rich Menu ชุดพนักงานประจำ 3 ปุ่มใหญ่ (v5.1.1)
    if (empImgB64) {
      const empMenuDef = buildRichMenuDefinition_('EMPLOYEE', psLiffId);
      newEmpId = createLineRichMenu_(channelToken, empMenuDef);
      uploadLineRichMenuImage_(channelToken, newEmpId, empImgB64);
    }

    // ตั้งค่าเริ่มต้น (Default) เป็นชุดช่าง เพื่อความปลอดภัยสำหรับผู้ใช้ใหม่ที่ยังไม่ผูกสิทธิ์
    setDefaultLineRichMenu_(channelToken, newStaffId);

    // ผูกชุดหัวหน้างาน, ชุดช่าง, ชุดแม่บ้าน, ชุดคนขับรถ, และชุดพนักงานประจำแยกตามสิทธิ์
    if (supUserIds.length > 0) bulkLinkLineRichMenu_(channelToken, newSupId, supUserIds);
    if (staffUserIds.length > 0) bulkLinkLineRichMenu_(channelToken, newStaffId, staffUserIds);
    if (newHkId && hkUserIds.length > 0) bulkLinkLineRichMenu_(channelToken, newHkId, hkUserIds);
    if (newDriverId && driverUserIds.length > 0) bulkLinkLineRichMenu_(channelToken, newDriverId, driverUserIds);
    else if (driverUserIds.length > 0) bulkLinkLineRichMenu_(channelToken, newStaffId, driverUserIds);
    if (newEmpId && empUserIds.length > 0) bulkLinkLineRichMenu_(channelToken, newEmpId, empUserIds);
    else if (empUserIds.length > 0) bulkLinkLineRichMenu_(channelToken, newStaffId, empUserIds);
  } else {
    // โหมดชุดเดียวเหมือนกันทุกคน (แถว 2 ล็อกสิทธิ์บนเซิร์ฟเวอร์เฉพาะหัวหน้างาน)
    setDefaultLineRichMenu_(channelToken, newSupId);
    const allIds = Array.from(new Set(supUserIds.concat(staffUserIds).concat(hkUserIds).concat(driverUserIds).concat(empUserIds)));
    if (allIds.length > 0) {
      try { bulkUnlinkLineRichMenu_(channelToken, allIds); } catch (e) { Logger.log('bulkUnlink warn: ' + e.message); }
    }
  }

  // บันทึก ID ล่าสุดเก็บไว้ในชีต Settings และเปิดสถานะแจ้งเตือน LINE อัตโนมัติ
  setSettingValue_('LINE_ENABLED', 'TRUE');
  setSettingValue_('RICH_MENU_MODE', mode);
  setSettingValue_('RICH_MENU_SUP_ID', newSupId);
  setSettingValue_('RICH_MENU_STAFF_ID', newStaffId);
  setSettingValue_('RICH_MENU_HK_ID', newHkId);
  setSettingValue_('RICH_MENU_DRIVER_ID', newDriverId);
  setSettingValue_('RICH_MENU_EMP_ID', newEmpId);
  invalidateStaffWorkloadCache_();

  // ลบ Rich Menu เก่าที่ระบบเคยสร้างไว้ เพื่อไม่ให้เปลืองโควต้า
  if (oldSupId && oldSupId !== newSupId) {
    try { deleteLineRichMenu_(channelToken, oldSupId); } catch (e) {}
  }
  if (oldStaffId && oldStaffId !== newStaffId && oldStaffId !== oldSupId) {
    try { deleteLineRichMenu_(channelToken, oldStaffId); } catch (e) {}
  }
  if (oldHkId && oldHkId !== newHkId && oldHkId !== oldSupId && oldHkId !== oldStaffId) {
    try { deleteLineRichMenu_(channelToken, oldHkId); } catch (e) {}
  }
  if (oldDriverId && oldDriverId !== newDriverId && oldDriverId !== oldSupId && oldDriverId !== oldStaffId && oldDriverId !== oldHkId) {
    try { deleteLineRichMenu_(channelToken, oldDriverId); } catch (e) {}
  }
  if (oldEmpId && oldEmpId !== newEmpId && oldEmpId !== oldSupId && oldEmpId !== oldStaffId && oldEmpId !== oldHkId && oldEmpId !== oldDriverId) {
    try { deleteLineRichMenu_(channelToken, oldEmpId); } catch (e) {}
  }

  return {
    success: true,
    mode: mode,
    supMenuId: newSupId,
    staffMenuId: newStaffId,
    hkMenuId: newHkId,
    driverMenuId: newDriverId,
    empMenuId: newEmpId,
    linkedSupervisors: supUserIds.length,
    linkedStaff: staffUserIds.length,
    linkedHousekeepers: hkUserIds.length,
    linkedDrivers: driverUserIds.length,
    linkedEmployees: empUserIds.length,
    usesPhotoStampLiff: Boolean(psLiffId)
  };
}

function syncUserRichMenu_(lineUserId, role) {
  const uid = String(lineUserId || '').trim();
  if (!/^U[0-9a-fA-F]{10,}$/.test(uid)) return;
  const settings = getSettingsMap_();
  const channelToken = String(settings['LINE_CHANNEL_TOKEN'] || '').trim();
  const mode = String(settings['RICH_MENU_MODE'] || '').trim().toUpperCase();
  const supMenuId = String(settings['RICH_MENU_SUP_ID'] || '').trim();
  const staffMenuId = String(settings['RICH_MENU_STAFF_ID'] || '').trim();
  const hkMenuId = String(settings['RICH_MENU_HK_ID'] || '').trim();
  const driverMenuId = String(settings['RICH_MENU_DRIVER_ID'] || '').trim();
  const empMenuId = String(settings['RICH_MENU_EMP_ID'] || '').trim();
  if (!channelToken || !supMenuId) return;

  if (mode === 'ROLE_BASED' && staffMenuId) {
    const r = String(role || 'STAFF').toUpperCase();
    const targetId = (r === 'ADMIN' || r === 'SUPERVISOR')
      ? supMenuId
      : (r === 'HOUSEKEEPER' && hkMenuId
        ? hkMenuId
        : (r === 'DRIVER' && driverMenuId
          ? driverMenuId
          : (r === 'EMPLOYEE' && empMenuId ? empMenuId : staffMenuId)));
    linkSingleUserRichMenu_(channelToken, uid, targetId);
  } else if (mode === 'SINGLE') {
    unlinkSingleUserRichMenu_(channelToken, uid);
  }
}

function buildRichMenuDefinition_(variant, photoStampLiffId) {
  const liffBase = photoStampLiffId ? ('https://liff.line.me/' + encodeURIComponent(photoStampLiffId)) : '';

  // ชุดพนักงานประจำ 3 ปุ่มใหญ่ (ซ้าย: แจ้งซ่อม/พบปัญหา | กลาง: การมาทำงาน | ขวา: การเบิกเงิน)
  if (variant === 'EMPLOYEE') {
    return {
      size: { width: 2500, height: 843 },
      selected: true,
      name: 'Facility_RichMenu_Employee',
      chatBarText: '💼 เมนูพนักงาน',
      areas: [
        {
          bounds: { x: 0, y: 0, width: 833, height: 843 },
          action: liffBase
            ? { type: 'uri', label: 'แจ้งซ่อม/พบปัญหา', uri: liffBase + '?tab=NEW_JOB' }
            : { type: 'message', label: 'แจ้งซ่อม/พบปัญหา', text: 'เปิดงานใหม่' }
        },
        {
          bounds: { x: 833, y: 0, width: 833, height: 843 },
          action: liffBase
            ? { type: 'uri', label: 'การมาทำงาน', uri: liffBase + '?tab=ATTENDANCE' }
            : { type: 'postback', label: 'การมาทำงาน', displayText: '✔ เปิดเมนูการมาทำงาน', data: 'MENU_ACT|GROUP_ATT' }
        },
        {
          bounds: { x: 1666, y: 0, width: 834, height: 843 },
          action: liffBase
            ? { type: 'uri', label: 'การเบิกเงิน', uri: liffBase + '?tab=FINANCE' }
            : { type: 'postback', label: 'การเบิกเงิน', displayText: '✔ เปิดเมนูการเบิกเงิน', data: 'MENU_ACT|GROUP_FIN' }
        }
      ]
    };
  }

  // ชุดแม่บ้าน 3 ปุ่มใหญ่ (1 แถว ขนาดกะทัดรัด 2500x843 ใช้งานง่ายสุดๆ)
  if (variant === 'HOUSEKEEPER') {
    return {
      size: { width: 2500, height: 843 },
      selected: true,
      name: 'Facility_RichMenu_Housekeeper',
      chatBarText: '🧹 เมนูแม่บ้าน',
      areas: [
        {
          bounds: { x: 0, y: 0, width: 833, height: 843 },
          action: liffBase
            ? { type: 'uri', label: 'ส่งงานประจำวัน', uri: liffBase + '?tab=ROUTINE' }
            : { type: 'postback', label: 'ส่งงานประจำวัน', displayText: '✔ เปิดรายการงานประจำวัน', data: 'MENU_ACT|OPEN_CAMERA' }
        },
        {
          bounds: { x: 833, y: 0, width: 833, height: 843 },
          action: liffBase
            ? { type: 'uri', label: 'การมาทำงาน', uri: liffBase + '?tab=ATTENDANCE' }
            : { type: 'postback', label: 'การมาทำงาน', displayText: '✔ เปิดเมนูการมาทำงาน', data: 'MENU_ACT|GROUP_ATT' }
        },
        {
          bounds: { x: 1666, y: 0, width: 834, height: 843 },
          action: liffBase
            ? { type: 'uri', label: 'แจ้งซ่อม/พบปัญหา', uri: liffBase + '?tab=NEW_JOB' }
            : { type: 'message', label: 'แจ้งซ่อม/พบปัญหา', text: 'เปิดงานใหม่' }
        }
      ]
    };
  }

  const photoAction = liffBase
    ? { type: 'uri', label: 'ถ่ายรูปทำงาน', uri: liffBase + '?tab=PROGRESS' }
    : { type: 'postback', label: 'ถ่ายรูปทำงาน', displayText: '✔ เปิดกล้องถ่ายรูปทำงาน', data: 'MENU_ACT|OPEN_CAMERA' };
  const attAction = liffBase
    ? { type: 'uri', label: 'การมาทำงาน', uri: liffBase + '?tab=ATTENDANCE' }
    : { type: 'postback', label: 'การมาทำงาน', displayText: '✔ เปิดเมนูการมาทำงาน', data: 'MENU_ACT|GROUP_ATT' };
  const finAction = liffBase
    ? { type: 'uri', label: 'การเบิกเงิน', uri: liffBase + '?tab=FINANCE' }
    : { type: 'postback', label: 'การเบิกเงิน', displayText: '✔ เปิดเมนูการเบิกเงิน', data: 'MENU_ACT|GROUP_FIN' };

  if (variant === 'DRIVER') {
    const driverRepairAction = liffBase
      ? { type: 'uri', label: 'แจ้งซ่อมรถ', uri: liffBase + '?tab=NEW_JOB' }
      : { type: 'message', label: 'แจ้งซ่อมรถ', text: 'เปิดงานใหม่' };
    return {
      size: { width: 2500, height: 1686 },
      selected: true,
      name: 'Facility_RichMenu_Driver',
      chatBarText: '🚚 เมนูคนขับรถ',
      areas: [
        { bounds: { x: 0, y: 0, width: 833, height: 843 }, action: photoAction },
        { bounds: { x: 833, y: 0, width: 833, height: 843 }, action: attAction },
        { bounds: { x: 1666, y: 0, width: 834, height: 843 }, action: finAction },
        {
          bounds: { x: 0, y: 843, width: 833, height: 843 },
          action: { type: 'postback', label: 'คิวงานของฉัน', displayText: '✔ ดูคิววิ่งรถของฉัน', data: 'MENU_ACT|MY_TASKS' }
        },
        {
          bounds: { x: 833, y: 843, width: 833, height: 843 },
          action: driverRepairAction
        },
        {
          bounds: { x: 1666, y: 843, width: 834, height: 843 },
          action: { type: 'postback', label: 'รอฉันดำเนินการ', displayText: '🔔 ตรวจรายการรอฉันดำเนินการ', data: 'MENU_ACT|MY_ACTION_INBOX' }
        }
      ]
    };
  }

  if (variant === 'STAFF') {
    return {
      size: { width: 2500, height: 1686 },
      selected: true,
      name: 'Facility_RichMenu_Staff',
      chatBarText: '📋 เมนูงานช่าง',
      areas: [
        { bounds: { x: 0, y: 0, width: 833, height: 843 }, action: photoAction },
        { bounds: { x: 833, y: 0, width: 833, height: 843 }, action: attAction },
        { bounds: { x: 1666, y: 0, width: 834, height: 843 }, action: finAction },
        {
          bounds: { x: 0, y: 843, width: 833, height: 843 },
          action: { type: 'postback', label: 'งานของฉัน', displayText: '✔ ดูงานของฉันทั้งหมด', data: 'MENU_ACT|MY_TASKS' }
        },
        {
          bounds: { x: 833, y: 843, width: 833, height: 843 },
          action: { type: 'postback', label: 'งานด่วนของฉัน', displayText: '✔ ดูงานด่วนของฉัน', data: 'MENU_ACT|URGENT' }
        },
        {
          bounds: { x: 1666, y: 843, width: 834, height: 843 },
          action: { type: 'postback', label: 'รอฉันดำเนินการ', displayText: '🔔 ตรวจรายการรอฉันดำเนินการ', data: 'MENU_ACT|MY_ACTION_INBOX' }
        }
      ]
    };
  }

  // ผังที่ 1 ชุดหัวหน้างาน / Admin (v4.3.1):
  // แถวบน (โทนอุ่น = เคลียร์ & ติดตาม): 🚩 รอดำเนินการ | 🔥 งานด่วน | 💰 การเบิกเงิน
  // แถวล่าง (โทนเย็น = สั่งงาน & หน้างาน): 🆕 เปิดงานใหม่ | 📅 แผนงานล่วงหน้า | 📷 ถ่ายรูปทำงาน
  return {
    size: { width: 2500, height: 1686 },
    selected: true,
    name: 'Facility_RichMenu_Supervisor',
    chatBarText: '👑 เมนูหัวหน้างาน',
    areas: [
      {
        bounds: { x: 0, y: 0, width: 833, height: 843 },
        action: { type: 'postback', label: 'รออนุมัติ', displayText: '🚩 ตรวจรายการรออนุมัติ / ค้างจัดการ', data: 'MENU_ACT|RED_FLAG|ALL' }
      },
      {
        bounds: { x: 833, y: 0, width: 833, height: 843 },
        action: { type: 'postback', label: 'งานด่วน', displayText: '✔ ดูงานด่วน (หัวหน้างาน)', data: 'MENU_ACT|URGENT_SUP' }
      },
      { bounds: { x: 1666, y: 0, width: 834, height: 843 }, action: finAction },
      {
        bounds: { x: 0, y: 843, width: 833, height: 843 },
        action: liffBase
          ? { type: 'uri', label: 'เปิดงานใหม่', uri: liffBase + '?tab=NEW_JOB' }
          : { type: 'message', label: 'เปิดงานใหม่', text: 'เปิดงานใหม่' }
      },
      {
        bounds: { x: 833, y: 843, width: 833, height: 843 },
        action: liffBase
          ? { type: 'uri', label: 'แผนงานล่วงหน้า', uri: liffBase + '?tab=PLAN' }
          : { type: 'postback', label: 'แผนงานล่วงหน้า', displayText: '✔ ส่งแผนงานล่วงหน้า', data: 'MENU_ACT|PLAN_ADVANCE' }
      },
      { bounds: { x: 1666, y: 843, width: 834, height: 843 }, action: photoAction }
    ]
  };
}

function createLineRichMenu_(channelToken, richMenuObj) {
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + channelToken },
    payload: JSON.stringify(richMenuObj),
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  const body = res.getContentText();
  if (code >= 300) throw new Error('สร้าง Rich Menu ไม่สำเร็จ (HTTP ' + code + '): ' + body);
  const parsed = JSON.parse(body);
  if (!parsed.richMenuId) throw new Error('ไม่ได้รับ richMenuId จาก LINE API');
  return parsed.richMenuId;
}

function uploadLineRichMenuImage_(channelToken, richMenuId, base64Jpeg) {
  const cleanB64 = String(base64Jpeg || '').replace(/^data:image\/[a-zA-Z0-9+.-]+;base64,/, '');
  const bytes = Utilities.base64Decode(cleanB64);
  const res = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/richmenu/' + encodeURIComponent(richMenuId) + '/content', {
    method: 'post',
    contentType: 'image/jpeg',
    headers: { Authorization: 'Bearer ' + channelToken },
    payload: bytes,
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  if (code >= 300) throw new Error('อัปโหลดภาพ Rich Menu ไม่สำเร็จ (HTTP ' + code + '): ' + res.getContentText());
}

function setDefaultLineRichMenu_(channelToken, richMenuId) {
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/user/all/richmenu/' + encodeURIComponent(richMenuId), {
    method: 'post',
    headers: { Authorization: 'Bearer ' + channelToken },
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  if (code >= 300) throw new Error('ตั้งค่า Default Rich Menu ไม่สำเร็จ (HTTP ' + code + '): ' + res.getContentText());
}

function bulkLinkLineRichMenu_(channelToken, richMenuId, userIds) {
  for (let i = 0; i < userIds.length; i += 500) {
    const chunk = userIds.slice(i, i + 500);
    const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu/bulk/link', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + channelToken },
      payload: JSON.stringify({ richMenuId: richMenuId, userIds: chunk }),
      muteHttpExceptions: true
    });
    if (res.getResponseCode() >= 300) {
      Logger.log('bulkLink warning (HTTP ' + res.getResponseCode() + '): ' + res.getContentText());
    }
  }
}

function bulkUnlinkLineRichMenu_(channelToken, userIds) {
  for (let i = 0; i < userIds.length; i += 500) {
    const chunk = userIds.slice(i, i + 500);
    UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu/bulk/unlink', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + channelToken },
      payload: JSON.stringify({ userIds: chunk }),
      muteHttpExceptions: true
    });
  }
}

function linkSingleUserRichMenu_(channelToken, userId, richMenuId) {
  UrlFetchApp.fetch('https://api.line.me/v2/bot/user/' + encodeURIComponent(userId) + '/richmenu/' + encodeURIComponent(richMenuId), {
    method: 'post',
    headers: { Authorization: 'Bearer ' + channelToken },
    muteHttpExceptions: true
  });
}

function unlinkSingleUserRichMenu_(channelToken, userId) {
  UrlFetchApp.fetch('https://api.line.me/v2/bot/user/' + encodeURIComponent(userId) + '/richmenu', {
    method: 'delete',
    headers: { Authorization: 'Bearer ' + channelToken },
    muteHttpExceptions: true
  });
}

function deleteLineRichMenu_(channelToken, richMenuId) {
  UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu/' + encodeURIComponent(richMenuId), {
    method: 'delete',
    headers: { Authorization: 'Bearer ' + channelToken },
    muteHttpExceptions: true
  });
}


/**
 * การ์ด Flex ขออนุมัติ OT เมื่อช่างกด "กลับ" หลังเวลาเลิกงานหรือวันอาทิตย์
 * - isApprover = true (Admin/หัวหน้างาน): แสดงปุ่ม ✅ อนุมัติ OT + 🏠 ไม่คิด OT (ปรับเป็นเลิกปกติ)
 * - isApprover = false (ช่างผู้ขอ): แสดงแบบอ่านอย่างเดียว ไม่มีปุ่มอนุมัติ
 */
function buildOtApprovalFlexCard_(job, isApprover) {
  const estMin = Math.max(0, Number(job.estOtMins) || 0);
  const otH = Math.floor(estMin / 60);
  const otM = estMin % 60;
  const otLabel = estMin > 0 ? ((otH ? otH + ' ชม. ' : '') + (otM ? otM + ' น.' : '')).trim() : 'ตรวจสอบเวลา';
  const hasFlags = Array.isArray(job.redFlags) && job.redFlags.length > 0;
  const headerBg = hasFlags ? '#b91c1c' : (job.isSunday ? '#be123c' : '#c2410c');
  const titleText = job.isSunday ? '☀️ คำขออนุมัติ OT (วันอาทิตย์)' : '🔥 คำขออนุมัติ OT (หลังเวลาเลิกงาน)';

  const bodyContents = [
    { type: 'text', text: '👷 ช่าง: ' + (job.staffName || '-'), weight: 'bold', size: 'md', color: '#0f172a', wrap: true },
    { type: 'text', text: '📅 วันที่: ' + (job.dateIso || '-') + (job.isSunday ? ' (วันอาทิตย์)' : ''), size: 'sm', color: '#334155', margin: 'xs' },
    { type: 'text', text: '⏰ เข้า ' + (job.clockInHm || '-') + ' น.  →  ออก ' + (job.clockOutHm || '-') + ' น.', size: 'sm', weight: 'bold', color: '#0f766e', margin: 'xs' },
    { type: 'text', text: '🔥 ยอด OT โดยประมาณ: ' + otLabel, size: 'sm', weight: 'bold', color: '#c2410c', margin: 'xs' }
  ];

  if (job.note) {
    bodyContents.push({ type: 'text', text: '💬 เหตุผล/งานที่ทำ: ' + truncateStr_(job.note, 180), size: 'xs', color: '#1e293b', wrap: true, margin: 'sm' });
  }
  if (job.gpsDistanceM !== null && job.gpsDistanceM !== undefined) {
    const distColor = job.gpsDistanceM > (job.radiusM || 500) ? '#dc2626' : '#15803d';
    bodyContents.push({
      type: 'text',
      text: '📍 ระยะห่างจากที่ทำงาน: ' + Number(job.gpsDistanceM).toLocaleString() + ' เมตร',
      size: 'xs', weight: 'bold', color: distColor, margin: 'xs'
    });
  }
  if (job.address) {
    bodyContents.push({ type: 'text', text: '🗺️ พิกัด: ' + truncateStr_(job.address, 100), size: 'xxs', color: '#64748b', wrap: true, margin: 'xs' });
  }

  if (hasFlags) {
    bodyContents.push({
      type: 'box',
      layout: 'vertical',
      backgroundColor: '#fef2f2',
      borderColor: '#fca5a5',
      borderWidth: '1px',
      cornerRadius: '8px',
      paddingAll: '8px',
      margin: 'md',
      contents: [
        { type: 'text', text: '⚠️ จุดควรตรวจสอบ (Red Flag)', weight: 'bold', size: 'xs', color: '#991b1b' }
      ].concat(job.redFlags.map(f => ({ type: 'text', text: f, size: 'xs', color: '#b91c1c', wrap: true, margin: 'xs' })))
    });
  }

  if (!isApprover) {
    bodyContents.push({
      type: 'text',
      text: '⏳ ส่งคำขออนุมัติ OT ให้หัวหน้างาน/Admin แล้ว กรุณารอผลการอนุมัติครับ',
      size: 'xs', color: '#475569', wrap: true, margin: 'md'
    });
  } else {
    bodyContents.push({
      type: 'text',
      text: '💡 หากต้องการแก้ไขเวลาออกเป็นเวลาอื่น (เช่น 18:30) ปรับได้ที่หน้าเว็บแท็บ "8. ลงเวลา & OT"',
      size: 'xxs', color: '#64748b', wrap: true, margin: 'md'
    });
  }

  const bubble = {
    type: 'bubble',
    size: 'mega',
    header: {
      type: 'box',
      layout: 'vertical',
      backgroundColor: headerBg,
      paddingAll: '12px',
      contents: [
        { type: 'text', text: titleText, weight: 'bold', size: 'md', color: '#ffffff' },
        { type: 'text', text: hasFlags ? '⚠️ พบจุดควรตรวจสอบ — กรุณายืนยันก่อนอนุมัติ' : '⏳ รอหัวหน้างาน / Admin ตรวจสอบ', size: 'xs', color: '#fef3c7', margin: 'xs' }
      ]
    },
    body: {
      type: 'box',
      layout: 'vertical',
      spacing: 'xs',
      contents: bodyContents
    }
  };

  if (job.photoFileId) {
    bubble.hero = {
      type: 'image',
      url: 'https://drive.google.com/thumbnail?id=' + job.photoFileId + '&sz=w1000',
      size: 'full',
      aspectRatio: '16:10',
      aspectMode: 'cover'
    };
  }

  if (isApprover) {
    bubble.footer = {
      type: 'box',
      layout: 'vertical',
      spacing: 'sm',
      contents: [
        {
          type: 'button',
          style: 'primary',
          color: '#15803d',
          height: 'sm',
          action: {
            type: 'postback',
            label: truncateStr_('✅ อนุมัติ OT (' + otLabel + ')', 38),
            displayText: '✅ อนุมัติ OT ของ ' + (job.staffName || ''),
            data: 'OT_OK|' + job.attId
          }
        },
        {
          type: 'button',
          style: 'primary',
          color: '#dc2626',
          height: 'sm',
          action: {
            type: 'postback',
            label: truncateStr_('🏠 ไม่คิด OT (ปรับเป็นเลิกปกติ ' + (job.workEnd || '17:00') + ')', 38),
            displayText: '🏠 ปรับเป็นเลิกงานปกติ (ไม่คิด OT) ของ ' + (job.staffName || ''),
            data: 'OT_NO|' + job.attId
          }
        }
      ]
    };
  }

  return {
    type: 'flex',
    altText: (isApprover ? '[รออนุมัติ OT] ' : '[ส่งคำขอ OT] ') + (job.staffName || '') + ' (' + otLabel + ')',
    contents: bubble
  };
}

// ============================================================================
// 11. WEEKLY EXECUTIVE REPORT — SINGLE MEGA LINE FLEX CARD + PLAIN TEXT FALLBACK
// ============================================================================

function wrFxText_(val, fallback) {
  const s = String(val === undefined || val === null ? '' : val).trim();
  return s || (fallback || '-');
}

function wrFxCardBox_(topColor, titleText, innerContents) {
  return {
    type: 'box',
    layout: 'vertical',
    backgroundColor: '#ffffff',
    cornerRadius: '12px',
    borderWidth: '1px',
    borderColor: '#e2e8f0',
    contents: [
      {
        type: 'box',
        layout: 'vertical',
        height: '4px',
        backgroundColor: topColor || '#0284c7',
        contents: []
      },
      {
        type: 'box',
        layout: 'vertical',
        paddingAll: '12px',
        spacing: 'sm',
        contents: [
          {
            type: 'text',
            text: wrFxText_(titleText),
            weight: 'bold',
            size: 'sm',
            color: '#0f172a',
            wrap: true
          }
        ].concat(innerContents || [])
      }
    ]
  };
}

function wrFxKpiBox_(numStr, labelStr, subStr, accentColor) {
  return {
    type: 'box',
    layout: 'vertical',
    flex: 1,
    backgroundColor: '#ffffff',
    cornerRadius: '12px',
    borderWidth: '1px',
    borderColor: '#e2e8f0',
    contents: [
      {
        type: 'box',
        layout: 'vertical',
        paddingTop: '10px',
        paddingBottom: '8px',
        paddingStart: '8px',
        paddingEnd: '8px',
        alignItems: 'center',
        contents: [
          {
            type: 'text',
            text: wrFxText_(numStr, '0'),
            size: 'xxl',
            weight: 'bold',
            color: accentColor,
            align: 'center'
          },
          {
            type: 'text',
            text: wrFxText_(labelStr),
            size: 'xs',
            weight: 'bold',
            color: '#0f172a',
            align: 'center',
            wrap: true,
            margin: 'xs'
          },
          {
            type: 'text',
            text: wrFxText_(subStr),
            size: 'xxs',
            color: '#64748b',
            align: 'center',
            wrap: true,
            margin: 'xs'
          }
        ]
      },
      {
        type: 'box',
        layout: 'vertical',
        height: '4px',
        backgroundColor: accentColor,
        contents: []
      }
    ]
  };
}

function wrFxCallout_(accentColor, bgColor, titleStr, subStr) {
  const textKids = [
    {
      type: 'text',
      text: wrFxText_(titleStr),
      size: 'xs',
      weight: 'bold',
      color: '#0f172a',
      wrap: true
    }
  ];
  if (subStr) {
    textKids.push({
      type: 'text',
      text: wrFxText_(subStr),
      size: 'xxs',
      color: '#475569',
      wrap: true,
      margin: 'xs'
    });
  }
  return {
    type: 'box',
    layout: 'horizontal',
    backgroundColor: bgColor || '#f8fafc',
    cornerRadius: '8px',
    contents: [
      {
        type: 'box',
        layout: 'vertical',
        width: '4px',
        backgroundColor: accentColor || '#64748b',
        contents: []
      },
      {
        type: 'box',
        layout: 'vertical',
        flex: 1,
        paddingAll: '8px',
        contents: textKids
      }
    ]
  };
}

/**
 * สร้างการ์ด LINE Flex ยาวใบเดียวจบ (Single Giga Bubble — กินโควตาแค่ 1 Push ต่อคน!)
 */
function buildWeeklyReportFlexMessage_(r, infographicUrl) {
  const bodyItems = [];

  // 1) KPI 2x2 Grid (4 กล่องตัวเลขเทียบสัปดาห์ก่อน — อ่านชัดเต็มตาบนจอมือถือ)
  bodyItems.push({
    type: 'box',
    layout: 'vertical',
    spacing: 'sm',
    contents: [
      {
        type: 'box',
        layout: 'horizontal',
        spacing: 'sm',
        contents: [
          wrFxKpiBox_(String(r.kpis.inScope), 'งานในสัปดาห์นี้', 'สัปดาห์ก่อน ' + r.kpis.lastWeekInScope, '#2563eb'),
          wrFxKpiBox_(String(r.kpis.finished), 'เสร็จแล้ว (' + r.kpis.finishedPct + '%)', 'สัปดาห์ก่อน ' + r.kpis.lastWeekFinishedPct + '%', '#059669')
        ]
      },
      {
        type: 'box',
        layout: 'horizontal',
        spacing: 'sm',
        contents: [
          wrFxKpiBox_(String(r.kpis.overdue), 'เลยกำหนด', 'สัปดาห์ก่อน ' + r.kpis.lastWeekOverdue, '#dc2626'),
          wrFxKpiBox_(String(r.kpis.unassigned), 'ยังไม่มอบหมาย', 'สัปดาห์ก่อน ' + r.kpis.lastWeekUnassigned, '#d97706')
        ]
      }
    ]
  });

  // 2) ความคืบหน้าตามกลุ่มงาน (Progress Bars)
  const groupContents = [];
  const shownGroups = (r.groups || []).slice(0, 10);
  if (shownGroups.length === 0) {
    groupContents.push({ type: 'text', text: 'ยังไม่มีงานในรอบสัปดาห์นี้', size: 'xs', color: '#64748b' });
  } else {
    shownGroups.forEach(g => {
      const barCol = g.pct >= 60 ? '#10b981' : (g.pct > 0 ? '#f59e0b' : '#cbd5e1');
      const trackContents = g.pct > 0
        ? [{
            type: 'box',
            layout: 'vertical',
            width: Math.min(100, Math.max(4, g.pct)) + '%',
            height: '8px',
            backgroundColor: barCol,
            cornerRadius: '4px',
            contents: []
          }]
        : [];
      groupContents.push({
        type: 'box',
        layout: 'vertical',
        spacing: 'xs',
        contents: [
          {
            type: 'box',
            layout: 'horizontal',
            contents: [
              { type: 'text', text: wrFxText_(g.label), size: 'xs', color: '#334155', flex: 5, wrap: false },
              { type: 'text', text: g.done + '/' + g.total + ' · ' + g.pct + '%', size: 'xs', weight: 'bold', color: '#0f172a', align: 'end', flex: 2 }
            ]
          },
          {
            type: 'box',
            layout: 'vertical',
            height: '8px',
            backgroundColor: '#e2e8f0',
            cornerRadius: '4px',
            contents: trackContents
          }
        ]
      });
    });
    if (r.groups.length > 10) {
      groupContents.push({ type: 'text', text: '...และอีก ' + (r.groups.length - 10) + ' กลุ่มงาน (ดูครบในใบ Infographic)', size: 'xxs', color: '#64748b' });
    }
  }
  const metaSummary = [
    'ภาพหลักฐาน ' + r.groupFooter.photoCount + ' รูป',
    'ชั่วโมงทำงาน ' + r.groupFooter.totalWorkHoursDec + ' ชม.',
    r.groupFooter.onTimeWithDue > 0
      ? ('ตรงเวลา ' + r.groupFooter.onTimeDone + '/' + r.groupFooter.onTimeWithDue + ' (' + r.groupFooter.onTimePct + '%)')
      : 'ตรงเวลา -',
    r.groupFooter.pendingReviewCount > 0 ? ('รอตรวจรับ ' + r.groupFooter.pendingReviewCount + ' งาน') : 'ไม่มีงานรอตรวจรับ'
  ].join(' · ');
  groupContents.push({ type: 'separator', color: '#f1f5f9', margin: 'sm' });
  groupContents.push({ type: 'text', text: metaSummary, size: 'xxs', color: '#64748b', wrap: true });
  bodyItems.push(wrFxCardBox_('#0284c7', '📊 ความคืบหน้าตามกลุ่มงาน', groupContents));

  // 3) ต้องติดตาม (งานค้างในสัปดาห์)
  const followContents = [];
  (r.followUps.overdueItems || []).slice(0, 3).forEach(it => {
    followContents.push(wrFxCallout_(
      '#ef4444', '#fef2f2',
      it.description + ' · ' + it.assignee,
      'เลยกำหนด (' + it.dueLabel + ')' + (it.location ? ' · ' + it.location : '') + ' · ' + it.status
    ));
  });
  (r.followUps.waitingItems || []).slice(0, 2).forEach(it => {
    followContents.push(wrFxCallout_(
      '#f59e0b', '#fffbeb',
      it.description + ' · ' + it.assignee,
      it.status + (it.location ? ' · ' + it.location : '') + (it.dueLabel ? ' · กำหนด ' + it.dueLabel : '')
    ));
  });
  (r.followUps.notStartedByStaff || []).slice(0, 2).forEach(grp => {
    const names = grp.items.slice(0, 3).map(x => x.description + (x.location ? ' (' + x.location + ')' : '')).join(', ') +
      (grp.items.length > 3 ? ' และอีก ' + (grp.items.length - 3) + ' งาน' : '');
    followContents.push(wrFxCallout_(
      '#64748b', '#f8fafc',
      grp.staffName + ' ยังไม่เริ่ม ' + grp.count + ' งาน:',
      names
    ));
  });
  (r.followUps.decisionItems || []).slice(0, 1).forEach(it => {
    followContents.push(wrFxCallout_(
      '#8b5cf6', '#f5f3ff',
      'รอตัดสินใจ: ' + it.description,
      (it.location ? it.location + ' · ' : '') + it.assignee
    ));
  });
  if (!followContents.length) {
    followContents.push(wrFxCallout_('#10b981', '#ecfdf5', 'ไม่มีงานค้างที่ต้องติดตามเป็นพิเศษ 🎉', 'งานทุกชิ้นดำเนินการตามแผน'));
  }
  bodyItems.push(wrFxCardBox_('#ef4444', '⚠️ ต้องติดตาม (' + r.followUps.totalCount + ' งานค้าง)', followContents));

  // 4) ยังไม่มอบหมาย
  const unassContents = [];
  if (r.unassignedSummary.newThisWeekCount > 0) {
    const newNames = r.unassignedSummary.newThisWeekItems.slice(0, 3)
      .map(x => x.description + (x.seqNo ? ' (' + x.seqNo + ')' : '')).join(', ') +
      (r.unassignedSummary.newThisWeekItems.length > 3 ? ' และอีก ' + (r.unassignedSummary.newThisWeekItems.length - 3) + ' งาน' : '');
    unassContents.push(wrFxCallout_('#f59e0b', '#fffbeb', 'สัปดาห์นี้ ' + r.unassignedSummary.newThisWeekCount + ' งาน:', newNames));
  }
  const diffUn = r.unassignedSummary.totalCount - r.unassignedSummary.lastWeekCount;
  const unTrend = diffUn < 0 ? ('ลดจาก ' + r.unassignedSummary.lastWeekCount)
    : (diffUn > 0 ? ('เพิ่มจาก ' + r.unassignedSummary.lastWeekCount) : ('เท่าสัปดาห์ก่อน ' + r.unassignedSummary.lastWeekCount));
  const topGrpStr = (r.unassignedSummary.topGroups || []).slice(0, 4).map(g => g.label + ' (' + g.count + ')').join(', ');
  unassContents.push({
    type: 'text',
    text: 'รวมทั้งหมด ' + r.unassignedSummary.totalCount + ' งาน (' + unTrend + ')' + (topGrpStr ? '\nมากสุด: ' + topGrpStr : ''),
    size: 'xs',
    color: '#334155',
    wrap: true
  });
  if (r.unassignedSummary.alertTitle) {
    unassContents.push(wrFxCallout_('#e11d48', '#fff1f2', '🔎 ' + r.unassignedSummary.alertTitle, r.unassignedSummary.alertText));
  }
  bodyItems.push(wrFxCardBox_('#f59e0b', '📋 ยังไม่มอบหมาย', unassContents));

  // 5) ผลงานรายบุคคล
  const staffContents = [];
  if (!r.staffPerformance || r.staffPerformance.length === 0) {
    staffContents.push({ type: 'text', text: 'ยังไม่มีงานมอบหมายรายบุคคลในสัปดาห์นี้', size: 'xs', color: '#64748b' });
  } else {
    staffContents.push({
      type: 'box',
      layout: 'horizontal',
      paddingBottom: '4px',
      contents: [
        { type: 'text', text: 'ช่าง', size: 'xxs', weight: 'bold', color: '#64748b', flex: 4 },
        { type: 'text', text: 'งาน', size: 'xxs', weight: 'bold', color: '#64748b', align: 'center', flex: 1 },
        { type: 'text', text: 'เสร็จ', size: 'xxs', weight: 'bold', color: '#64748b', align: 'center', flex: 1 },
        { type: 'text', text: '%ปิด', size: 'xxs', weight: 'bold', color: '#64748b', align: 'center', flex: 2 },
        { type: 'text', text: 'รูป', size: 'xxs', weight: 'bold', color: '#64748b', align: 'end', flex: 1 }
      ]
    });
    staffContents.push({ type: 'separator', color: '#e2e8f0' });

    r.staffPerformance.slice(0, 10).forEach(s => {
      const pBg = s.pct >= 70 ? '#dcfce7' : (s.pct > 0 ? '#fef3c7' : '#fee2e2');
      const pFg = s.pct >= 70 ? '#15803d' : (s.pct > 0 ? '#b45309' : '#b91c1c');
      staffContents.push({
        type: 'box',
        layout: 'horizontal',
        alignItems: 'center',
        paddingTop: '4px',
        paddingBottom: '4px',
        contents: [
          { type: 'text', text: wrFxText_(s.name), size: 'xs', weight: 'bold', color: '#0f172a', flex: 4, wrap: false },
          { type: 'text', text: String(s.assigned), size: 'xs', color: '#334155', align: 'center', flex: 1 },
          { type: 'text', text: String(s.finished), size: 'xs', color: '#334155', align: 'center', flex: 1 },
          {
            type: 'box',
            layout: 'vertical',
            flex: 2,
            backgroundColor: pBg,
            cornerRadius: '99px',
            paddingTop: '2px',
            paddingBottom: '2px',
            contents: [{ type: 'text', text: s.pct + '%', size: 'xxs', weight: 'bold', color: pFg, align: 'center' }]
          },
          { type: 'text', text: String(s.photos), size: 'xs', color: '#334155', align: 'end', flex: 1 }
        ]
      });
    });
  }
  if (r.photoOnlyStaff && r.photoOnlyStaff.length) {
    staffContents.push({
      type: 'text',
      text: r.photoOnlyStaff.slice(0, 4).map(p => p.name + ' (' + p.photos + ' รูป)').join(', ') + ' ไม่มีงานมอบหมายแต่มีการอัปโหลดภาพ',
      size: 'xxs',
      color: '#64748b',
      wrap: true
    });
  }
  staffContents.push(wrFxCallout_('#10b981', '#ecfdf5', '🌟 ทำได้ดี', r.insights.didWell));
  staffContents.push(wrFxCallout_('#f59e0b', '#fffbeb', '🔎 ควรติดตาม', r.insights.needFollowUp));
  bodyItems.push(wrFxCardBox_('#6366f1', '👷 ผลงานรายบุคคล', staffContents));

  // 6) การลงเวลาเข้า-ออกงาน
  const attContents = [
    {
      type: 'text',
      text: 'มีข้อมูล ' + r.attendance.daysWithRecords + ' วัน · ลงเข้า ' + r.attendance.clockInCount + ' ครั้ง · ลงออก ' + r.attendance.clockOutCount + ' ครั้ง' +
        (r.attendance.leaveCount > 0 ? ' · ลางาน ' + r.attendance.leaveCount + ' ครั้ง' : ''),
      size: 'xs',
      weight: 'bold',
      color: '#0f172a',
      wrap: true
    }
  ];
  const attSubBits = [];
  if (r.attendance.staffNotes && r.attendance.staffNotes.length) {
    attSubBits.push(r.attendance.staffNotes.slice(0, 5).join(' · '));
  }
  if (r.attendance.noRecordNames && r.attendance.noRecordNames.length) {
    attSubBits.push('ไม่มีบันทึก: ' + r.attendance.noRecordNames.slice(0, 5).join(', '));
  }
  if (attSubBits.length) {
    attContents.push({ type: 'text', text: attSubBits.join(' · '), size: 'xxs', color: '#475569', wrap: true });
  }
  attContents.push({ type: 'text', text: wrFxText_(r.attendance.comparisonText), size: 'xxs', weight: 'bold', color: '#0f766e', wrap: true });
  bodyItems.push(wrFxCardBox_('#0d9488', '🕒 การลงเวลาเข้า-ออกงาน', attContents));

  // 7) ลำดับความสำคัญสัปดาห์หน้า (1, 2, 3)
  const prioContents = (r.insights.priorities || []).slice(0, 3).map((p, idx) => ({
    type: 'box',
    layout: 'horizontal',
    spacing: 'sm',
    alignItems: 'flex-start',
    contents: [
      {
        type: 'box',
        layout: 'vertical',
        width: '22px',
        height: '22px',
        backgroundColor: '#2563eb',
        cornerRadius: '99px',
        justifyContent: 'center',
        alignItems: 'center',
        contents: [{ type: 'text', text: String(idx + 1), size: 'xs', weight: 'bold', color: '#ffffff', align: 'center' }]
      },
      {
        type: 'text',
        text: wrFxText_(p),
        size: 'xs',
        color: '#1e293b',
        flex: 1,
        wrap: true
      }
    ]
  }));
  bodyItems.push(wrFxCardBox_('#2563eb', '🎯 ลำดับความสำคัญสัปดาห์หน้า', prioContents));

  const footerContents = [];
  if (infographicUrl && infographicUrl.indexOf('https://') === 0) {
    footerContents.push({
      type: 'button',
      style: 'primary',
      color: '#0f766e',
      height: 'sm',
      action: {
        type: 'uri',
        label: '📄 เปิดใบ Infographic เต็มแผ่น',
        uri: infographicUrl
      }
    });
  }
  footerContents.push({
    type: 'text',
    text: 'ข้อมูลจากศูนย์รายงาน ' + r.orgName + ' · เทียบสัปดาห์ก่อน (' + r.prevWeekLabelTh + ')',
    size: 'xxs',
    color: '#cbd5e1',
    align: 'center',
    wrap: true
  });

  const bubble = {
    type: 'bubble',
    size: 'giga',
    header: {
      type: 'box',
      layout: 'vertical',
      paddingAll: '16px',
      spacing: 'xs',
      background: {
        type: 'linearGradient',
        angle: '135deg',
        startColor: '#0f766e',
        endColor: '#1d4ed8'
      },
      contents: [
        {
          type: 'box',
          layout: 'horizontal',
          contents: [
            {
              type: 'box',
              layout: 'vertical',
              backgroundColor: '#ffffff33',
              cornerRadius: '99px',
              paddingTop: '3px',
              paddingBottom: '3px',
              paddingStart: '10px',
              paddingEnd: '10px',
              contents: [
                { type: 'text', text: '📅 WEEKLY REPORT · ' + r.weekLabelEn, size: 'xxs', weight: 'bold', color: '#ffffff' }
              ]
            },
            { type: 'filler' }
          ]
        },
        {
          type: 'text',
          text: wrFxText_(r.orgName + ' Weekly'),
          size: 'xl',
          weight: 'bold',
          color: '#ffffff',
          wrap: true,
          margin: 'sm'
        },
        {
          type: 'text',
          text: 'สรุปประจำสัปดาห์ (' + r.weekLabelTh + ')' + (r.insights.aiEnhanced ? ' · ✨ Gemini' : ''),
          size: 'xs',
          color: '#e0f2fe',
          wrap: true
        }
      ]
    },
    body: {
      type: 'box',
      layout: 'vertical',
      backgroundColor: '#f1f5f9',
      paddingAll: '12px',
      spacing: 'md',
      contents: bodyItems
    },
    footer: {
      type: 'box',
      layout: 'vertical',
      backgroundColor: '#1e293b',
      paddingAll: '12px',
      spacing: 'sm',
      contents: footerContents
    }
  };

  return {
    type: 'flex',
    altText: ('📊 รายงานประจำสัปดาห์ ' + r.orgName + ' (' + r.weekLabelTh + ') — เสร็จ ' + r.kpis.finished + '/' + r.kpis.inScope + ' (' + r.kpis.finishedPct + '%)').slice(0, 390),
    contents: bubble
  };
}

/**
 * ข้อความสำรอง (Plain Text Fallback) กรณี LINE Flex ส่งไม่ผ่าน
 */
function buildWeeklyReportPlainText_(r, infographicUrl) {
  const lines = [
    '📊 รายงานสรุปประจำสัปดาห์ — ' + r.orgName,
    '📅 รอบสัปดาห์: ' + r.weekLabelTh + ' (เทียบสัปดาห์ก่อน)',
    '━━━━━━━━━━━━━━━',
    '• งานในสัปดาห์นี้: ' + r.kpis.inScope + ' (สัปดาห์ก่อน ' + r.kpis.lastWeekInScope + ')',
    '• เสร็จแล้ว: ' + r.kpis.finished + ' (' + r.kpis.finishedPct + '% | สัปดาห์ก่อน ' + r.kpis.lastWeekFinishedPct + '%)',
    '• เลยกำหนด: ' + r.kpis.overdue + ' (สัปดาห์ก่อน ' + r.kpis.lastWeekOverdue + ')',
    '• ยังไม่มอบหมาย: ' + r.kpis.unassigned + ' (สัปดาห์ก่อน ' + r.kpis.lastWeekUnassigned + ')',
    '• ภาพหลักฐาน ' + r.groupFooter.photoCount + ' รูป · ชั่วโมงทำงาน ' + r.groupFooter.totalWorkHoursDec + ' ชม.',
    '',
    '🌟 ทำได้ดี: ' + r.insights.didWell,
    '🔎 ควรติดตาม: ' + r.insights.needFollowUp,
    '',
    '🕒 ลงเวลา: มีข้อมูล ' + r.attendance.daysWithRecords + ' วัน (เข้า ' + r.attendance.clockInCount + ' / ออก ' + r.attendance.clockOutCount + ' ครั้ง)',
    '',
    '🎯 ลำดับความสำคัญสัปดาห์หน้า:'
  ];
  (r.insights.priorities || []).forEach((p, idx) => {
    lines.push((idx + 1) + '. ' + p);
  });
  if (infographicUrl) {
    lines.push('', '📄 เปิดใบ Infographic เต็มแผ่น: ' + infographicUrl);
  }
  return lines.join('\n');
}

// ============================================================================
// 16. RED FLAG ACTION INBOX (LINE REPLY + SCHEDULED DIGEST FLEX CARD v4.3.0)
// ============================================================================
function replyRedFlagActionInbox_(channelToken, replyToken, optCategory) {
  const settings = getSettingsMap_();
  const inbox = (typeof getCachedRedFlagActionInbox_ === 'function')
    ? getCachedRedFlagActionInbox_(settings)
    : buildRedFlagActionInbox_(settings);
  if (inbox.totalCount === 0) {
    sendLineReply_(channelToken, replyToken, [{
      type: 'text',
      text: '✅ เยี่ยมมาก! ขณะนี้ไม่มีรายการค้างรอตรวจรับ, รอโอนเงิน/อนุมัติซื้อ, รออนุมัติ OT หรือติดปัญหาในระบบเลยครับ 🎉'
    }]);
    return;
  }
  const cat = String(optCategory || 'ALL').trim().toUpperCase();
  const flex = buildRedFlagDigestFlex_(inbox, settings, false, '', cat);

  // แนบปุ่ม Quick Reply ให้กดเจาะดูเฉพาะแต่ละหมวดได้ทันที (ฟรี Reply API 0 โควตา!)
  const c = inbox.counts || { finance: 0, review: 0, ot: 0, decision: 0 };
  const qrItems = [];
  if (cat !== 'ALL') {
    qrItems.push({ type: 'action', action: { type: 'postback', label: '🚩 รวมทั้งหมด (' + inbox.totalCount + ')', displayText: '🚩 ดูรายการค้างทั้งหมด', data: 'MENU_ACT|RED_FLAG|ALL' } });
  }
  if (c.finance > 0 && cat !== 'FINANCE') {
    qrItems.push({ type: 'action', action: { type: 'postback', label: '💸 รอโอน/ซื้อ (' + c.finance + ')', displayText: '💸 ดูเฉพาะรอโอนเงิน/ซื้อ', data: 'MENU_ACT|RED_FLAG|FINANCE' } });
  }
  if (c.review > 0 && cat !== 'REVIEW') {
    qrItems.push({ type: 'action', action: { type: 'postback', label: '🔍 รอตรวจรับ (' + c.review + ')', displayText: '🔍 ดูเฉพาะงานรอตรวจรับ', data: 'MENU_ACT|RED_FLAG|REVIEW' } });
  }
  if (c.ot > 0 && cat !== 'OT') {
    qrItems.push({ type: 'action', action: { type: 'postback', label: '⏰ รอ OT (' + c.ot + ')', displayText: '⏰ ดูเฉพาะรออนุมัติ OT', data: 'MENU_ACT|RED_FLAG|OT' } });
  }
  if (c.decision > 0 && cat !== 'DECISION') {
    qrItems.push({ type: 'action', action: { type: 'postback', label: '🤔 ติดปัญหา (' + c.decision + ')', displayText: '🤔 ดูเฉพาะงานติดปัญหา', data: 'MENU_ACT|RED_FLAG|DECISION' } });
  }
  if (qrItems.length > 0) {
    flex.quickReply = { items: qrItems };
  }
  sendLineReply_(channelToken, replyToken, [flex]);
}

function buildRedFlagDigestFlex_(inbox, optSettings, isScheduled, optSlot, optCategory) {
  const s = optSettings || getSettingsMap_();
  const orgName = String(s['ORG_NAME'] || 'งานอาคารสถานที่').trim();
  const webAppUrl = String(s['WEB_APP_URL'] || '').trim();
  const psLiffId = String(s['PHOTO_STAMP_LIFF_ID'] || '').trim();
  const liffBase = psLiffId ? ('https://liff.line.me/' + encodeURIComponent(psLiffId)) : '';
  const c = inbox.counts || { finance: 0, review: 0, ot: 0, decision: 0 };
  const cat = String(optCategory || 'ALL').trim().toUpperCase();
  const maxPerSec = (cat === 'ALL') ? 3 : 8;

  function cutTxt(str, maxLen) {
    const t = String(str || '').trim();
    if (!t) return '-';
    return t.length > maxLen ? (t.slice(0, maxLen - 1) + '…') : t;
  }

  function mkKpiBox(emoji, label, num, bg, fg) {
    return {
      type: 'box',
      layout: 'vertical',
      flex: 1,
      backgroundColor: bg,
      cornerRadius: '8px',
      paddingAll: '6px',
      alignItems: 'center',
      contents: [
        { type: 'text', text: emoji + ' ' + String(num), weight: 'bold', size: 'md', color: fg },
        { type: 'text', text: label, size: 'xxs', color: fg, wrap: true, align: 'center' }
      ]
    };
  }

  const bodyContents = [
    {
      type: 'box',
      layout: 'horizontal',
      spacing: 'xs',
      contents: [
        mkKpiBox('💸', 'โอน/ซื้อ', c.finance, c.finance > 0 ? '#fef3c7' : '#f1f5f9', c.finance > 0 ? '#92400e' : '#64748b'),
        mkKpiBox('🔍', 'ตรวจรับ', c.review, c.review > 0 ? '#fce7f3' : '#f1f5f9', c.review > 0 ? '#9d174d' : '#64748b'),
        mkKpiBox('⏰', 'รอ OT', c.ot, c.ot > 0 ? '#e0e7ff' : '#f1f5f9', c.ot > 0 ? '#3730a3' : '#64748b'),
        mkKpiBox('🤔', 'ติดปัญหา', c.decision, c.decision > 0 ? '#fee2e2' : '#f1f5f9', c.decision > 0 ? '#991b1b' : '#64748b')
      ]
    }
  ];

  // 1) รอโอนเงิน / ขออนุมัติซื้อ
  if ((cat === 'ALL' || cat === 'FINANCE') && inbox.pendingFinance && inbox.pendingFinance.length) {
    bodyContents.push(
      { type: 'separator', margin: 'md', color: '#e2e8f0' },
      { type: 'text', text: '💸 รอโอนเงิน / ขออนุมัติซื้อ (' + inbox.pendingFinance.length + ')', weight: 'bold', size: 'sm', color: '#b45309', margin: 'md' }
    );
    inbox.pendingFinance.slice(0, maxPerSec).forEach(item => {
      const lineTitle = (item.kind === 'TRANSFER' ? '🔴 โอนเงิน: ' : '🟣 อนุมัติซื้อ: ') + cutTxt(item.requester + ' · ' + item.title, 54);
      const rowBox = {
        type: 'box',
        layout: 'vertical',
        margin: 'xs',
        paddingAll: '8px',
        backgroundColor: '#fffbeb',
        cornerRadius: '8px',
        contents: [
          { type: 'text', text: lineTitle, size: 'xs', weight: 'bold', color: '#78350f', wrap: true }
        ]
      };
      if (liffBase) {
        const finTag = item.kind === 'TRANSFER' ? 'โอนเงินเรียบร้อย' : 'อนุมัติให้ซื้อของ/เติมน้ำมัน';
        const btnColor = item.kind === 'TRANSFER' ? '#10b981' : '#5b21b6';
        const btnLabel = item.kind === 'TRANSFER'
          ? ('🏦 แนบสลิปโอน: ' + cutTxt(item.requester, 14))
          : ('✅ อนุมัติ: ' + cutTxt(item.requester, 18));
        let uri = liffBase + '?tab=FINANCE&finTag=' + encodeURIComponent(finTag);
        if (!item.isGeneral && item.task_id && item.task_id !== 'FINANCE') {
          uri += '&taskId=' + encodeURIComponent(item.task_id);
        } else if (item.requester) {
          uri += '&target=' + encodeURIComponent(item.requester);
        }
        rowBox.contents.push({
          type: 'button',
          style: 'primary',
          color: btnColor,
          height: 'sm',
          margin: 'xs',
          action: { type: 'uri', label: cutTxt(btnLabel, 38), uri: uri }
        });
      }
      bodyContents.push(rowBox);
    });
    if (inbox.pendingFinance.length > maxPerSec) {
      bodyContents.push({ type: 'text', text: '…และอีก ' + (inbox.pendingFinance.length - maxPerSec) + ' รายการ (กดปุ่มด้านล่างหรือดูในเว็บ)', size: 'xxs', color: '#64748b', margin: 'xs' });
    }
  }

  // 2) รอตรวจรับงาน
  if ((cat === 'ALL' || cat === 'REVIEW') && inbox.pendingReview && inbox.pendingReview.length) {
    bodyContents.push(
      { type: 'separator', margin: 'md', color: '#e2e8f0' },
      { type: 'text', text: '🔍 งานรอตรวจรับ (' + inbox.pendingReview.length + ')', weight: 'bold', size: 'sm', color: '#be185d', margin: 'md' }
    );
    inbox.pendingReview.slice(0, maxPerSec).forEach(t => {
      const codePrefix = t.job_code ? ('[' + t.job_code + '] ') : '';
      const rowBox = {
        type: 'box',
        layout: 'vertical',
        margin: 'xs',
        paddingAll: '8px',
        backgroundColor: '#fdf2f8',
        cornerRadius: '8px',
        contents: [
          { type: 'text', text: codePrefix + cutTxt(t.description, 48), size: 'xs', weight: 'bold', color: '#831843', wrap: true },
          { type: 'text', text: '👷 ' + cutTxt(t.assignee || '-', 28) + (t.location ? (' · 📍 ' + cutTxt(t.location, 18)) : ''), size: 'xxs', color: '#64748b', margin: 'xs', wrap: true }
        ]
      };
      if (liffBase) {
        const uri = liffBase + '?tab=PROGRESS&taskId=' + encodeURIComponent(t.task_id) + '&status=' + encodeURIComponent('ปิดงาน');
        rowBox.contents.push({
          type: 'button',
          style: 'primary',
          color: '#15803d',
          height: 'sm',
          margin: 'xs',
          action: { type: 'uri', label: cutTxt('✅ ตรวจรับ ' + (t.job_code || t.description), 36), uri: uri }
        });
      }
      bodyContents.push(rowBox);
    });
    if (inbox.pendingReview.length > maxPerSec) {
      bodyContents.push({ type: 'text', text: '…และอีก ' + (inbox.pendingReview.length - maxPerSec) + ' งาน (กดปุ่มด้านล่างหรือดูในเว็บ)', size: 'xxs', color: '#64748b', margin: 'xs' });
    }
  }

  // 3) รออนุมัติ OT
  if ((cat === 'ALL' || cat === 'OT') && inbox.pendingOt && inbox.pendingOt.length) {
    bodyContents.push(
      { type: 'separator', margin: 'md', color: '#e2e8f0' },
      { type: 'text', text: '⏰ รออนุมัติ OT (' + inbox.pendingOt.length + ')', weight: 'bold', size: 'sm', color: '#3730a3', margin: 'md' }
    );
    inbox.pendingOt.slice(0, maxPerSec).forEach(o => {
      bodyContents.push({
        type: 'text',
        text: '• ' + cutTxt(o.staff_name, 18) + ' (' + o.date_iso + ' ' + (o.time_str || '') + ')' + (o.ot_reason ? (' — ' + cutTxt(o.ot_reason, 22)) : ''),
        size: 'xs',
        color: '#312e81',
        wrap: true,
        margin: 'xs'
      });
    });
  }

  // 4) ติดปัญหา / รอตัดสินใจ
  if ((cat === 'ALL' || cat === 'DECISION') && inbox.pendingDecision && inbox.pendingDecision.length) {
    bodyContents.push(
      { type: 'separator', margin: 'md', color: '#e2e8f0' },
      { type: 'text', text: '🤔 ติดปัญหา / รอตัดสินใจ (' + inbox.pendingDecision.length + ')', weight: 'bold', size: 'sm', color: '#991b1b', margin: 'md' }
    );
    inbox.pendingDecision.slice(0, maxPerSec).forEach(t => {
      bodyContents.push({
        type: 'text',
        text: '• ' + (t.job_code ? '[' + t.job_code + '] ' : '') + cutTxt(t.description, 44) + ' (' + cutTxt(t.assignee || '-', 16) + ')',
        size: 'xs',
        color: '#7f1d1d',
        wrap: true,
        margin: 'xs'
      });
    });
  }

  const footerContents = [];
  if (webAppUrl && webAppUrl.indexOf('https://') === 0) {
    footerContents.push({
      type: 'button',
      style: 'primary',
      color: '#1e3a8a',
      height: 'sm',
      action: { type: 'uri', label: '🌐 เปิดหน้าเว็บจัดการทั้งหมด', uri: webAppUrl }
    });
  }
  footerContents.push({
    type: 'text',
    text: 'อัปเดต ' + (inbox.generatedAt || '') + ' น. • พิมพ์ "ค้างตรวจ" เพื่อเช็กใหม่ได้ฟรีทุกเมื่อ',
    size: 'xxs',
    color: '#64748b',
    align: 'center',
    wrap: true,
    margin: 'xs'
  });

  const titleTxt = isScheduled
    ? ('⏰ เตือนซ้ำรายการค้าง (' + (optSlot || '') + ' น.)')
    : '🚩 งานรอหัวหน้าดำเนินการ (Red Flag)';

  return {
    type: 'flex',
    altText: '🚩 มีรายการรอหัวหน้าดำเนินการ ' + inbox.totalCount + ' รายการ (โอน/ซื้อ ' + c.finance + ' · ตรวจรับ ' + c.review + ' · OT ' + c.ot + ')',
    contents: {
      type: 'bubble',
      size: 'mega',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#b91c1c',
        paddingAll: '14px',
        contents: [
          { type: 'text', text: titleTxt, color: '#ffffff', weight: 'bold', size: 'md', wrap: true },
          { type: 'text', text: orgName + ' · รวมค้างทั้งหมด ' + inbox.totalCount + ' รายการ', color: '#fecaca', size: 'xs', margin: 'xs', wrap: true }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'xs',
        paddingAll: '14px',
        contents: bodyContents
      },
      footer: {
        type: 'box',
        layout: 'vertical',
        paddingAll: '12px',
        contents: footerContents
      }
    }
  };
}

// ============================================================================
// WORKER PERSONAL ACTION INBOX (🔔 รอฉันดำเนินการ — v5.0.1 สำหรับช่างและคนขับรถ)
// ใช้ replyMessage ฟรีโควตา 100% แสดง: 1) งานใหม่ยังไม่เริ่ม 2) อนุมัติ/โอนแล้วรอส่งใบเสร็จ 3) เกินกำหนด/ตีกลับแก้ไข
// ============================================================================
function getWorkerActionInbox_(staffName) {
  const me = String(staffName || '').trim().toLowerCase();
  const todayIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const notStarted = [];
  const overdueOrRework = [];
  const pendingReceipts = [];

  if (!me) {
    return { notStarted: [], pendingReceipts: [], overdueOrRework: [], totalCount: 0 };
  }

  const openTasks = (typeof getFastOpenTasksForLine_ === 'function')
    ? getFastOpenTasksForLine_()
    : getSheetObjects_(SHEETS.SUB_TASKS).filter(t => t.status !== 'เสร็จสิ้น' && t.status !== 'ยกเลิก');

  openTasks.forEach(t => {
    const assignees = parseAssignees_(t.assignee || '').map(n => n.toLowerCase());
    if (assignees.indexOf(me) === -1) return;
    const st = String(t.status || '').trim();
    const dueD = String(t.due_date || '').slice(0, 10);
    const isOverdue = Boolean(dueD && dueD < todayIso);
    const isRework = Number(t.rework_count || 0) > 0;
    if (st === 'รอดำเนินการ' || st === 'รอเริ่มงาน' || st === 'นัดหมายล่วงหน้า') {
      notStarted.push(t);
    }
    if (isOverdue || isRework) {
      overdueOrRework.push(Object.assign({ _isOverdue: isOverdue, _isRework: isRework }, t));
    }
  });

  // ตรวจบิลที่หัวหน้าอนุมัติซื้อ/โอนเงินให้เราแล้ว แต่เรายังไม่กด "รับของเรียบร้อย / ส่งใบเสร็จ" (ดูย้อนหลัง 7 วัน จากท้ายตาราง)
  try {
    const logs = getSheetTailObjects_(SHEETS.TASK_LOGS, 600);
    const cutoffMs = Date.now() - 7 * 24 * 3600 * 1000;
    const receiptDoneKeys = {};
    for (let i = logs.length - 1; i >= 0; i--) {
      const l = logs[i];
      const step = String(l.step_type || '').trim();
      const updBy = String(l.updated_by || '').trim().toLowerCase();
      const tsStr = String(l.timestamp || '');
      const tsMs = tsStr ? new Date(tsStr.replace(' ', 'T') + '+07:00').getTime() : 0;
      if (tsMs && tsMs < cutoffMs) break;
      const key = String(l.task_id || 'FINANCE') + '|' + updBy;
      if (step === 'รับของเรียบร้อย') {
        receiptDoneKeys[key] = true;
      } else if (step === 'โอนเงินเรียบร้อย' || step === 'อนุมัติให้ซื้อของ/เติมน้ำมัน' || step === 'อนุมัติซื้ออะไหล่') {
        const noteStr = String(l.note || '');
        const matchTarget = noteStr.toLowerCase().indexOf('[แจ้งถึง:') > -1
          ? noteStr.toLowerCase().indexOf(me) > -1
          : (l.task_id && l.task_id !== 'FINANCE' && openTasks.some(ot => String(ot.task_id) === String(l.task_id) && parseAssignees_(ot.assignee).map(x => x.toLowerCase()).indexOf(me) > -1));
        if (matchTarget && !receiptDoneKeys[String(l.task_id || 'FINANCE') + '|' + me]) {
          pendingReceipts.push({
            task_id: String(l.task_id || 'FINANCE'),
            step_type: step,
            note: noteStr.replace(/\[แจ้งถึง:[^\]]*\]/g, '').trim(),
            timestamp: tsStr.slice(0, 16)
          });
          receiptDoneKeys[String(l.task_id || 'FINANCE') + '|' + me] = true;
        }
      }
    }
  } catch (e) { Logger.log('getWorkerActionInbox_ logs warn: ' + e.message); }

  const totalCount = notStarted.length + pendingReceipts.length + overdueOrRework.length;
  return {
    notStarted: notStarted,
    pendingReceipts: pendingReceipts,
    overdueOrRework: overdueOrRework,
    totalCount: totalCount
  };
}

function buildWorkerActionInboxFlex_(staffName, staffRole, inbox, settings) {
  const s = settings || getSettingsMap_();
  const orgName = String(s['ORG_NAME'] || 'ระบบติดตามงาน').trim();
  const psLiffId = String(s['PHOTO_STAMP_LIFF_ID'] || '').trim();
  const liffBase = psLiffId ? ('https://liff.line.me/' + encodeURIComponent(psLiffId)) : '';
  const isDrv = String(staffRole || '').toUpperCase() === 'DRIVER';

  const bodyContents = [];
  if (inbox.totalCount === 0) {
    bodyContents.push({
      type: 'text',
      text: '🎉 เยี่ยมมากครับ! ตอนนี้ไม่มีรายการค้างที่รอคุณดำเนินการเลย',
      size: 'sm', weight: 'bold', color: '#15803d', wrap: true, margin: 'sm'
    });
  } else {
    const addSection = (headerText, colorHex, items, renderLine) => {
      if (!items.length) return;
      bodyContents.push({
        type: 'text', text: headerText + ' (' + items.length + ')',
        size: 'xs', weight: 'bold', color: colorHex, margin: 'md'
      });
      items.slice(0, 4).forEach(item => {
        bodyContents.push({
          type: 'text', text: '• ' + renderLine(item),
          size: 'xs', color: '#334155', wrap: true, margin: 'xs'
        });
      });
      if (items.length > 4) {
        bodyContents.push({ type: 'text', text: '  …และอีก ' + (items.length - 4) + ' รายการ', size: 'xxs', color: '#64748b' });
      }
    };

    addSection('💳 อนุมัติ/โอนแล้ว รอส่งใบเสร็จ', '#b45309', inbox.pendingReceipts, r =>
      (r.step_type === 'โอนเงินเรียบร้อย' ? 'โอนแล้ว: ' : 'อนุมัติซื้อ: ') + truncateStr_(r.note || 'เบิกเงินทั่วไป', 52) + (r.timestamp ? ' (' + r.timestamp.slice(5) + ')' : '')
    );
    addSection('🟡 งานใหม่ที่ยังไม่กดเริ่ม', '#1d4ed8', inbox.notStarted, t =>
      (t.job_code ? '[' + t.job_code + '] ' : '') + truncateStr_(t.description || '-', 54) + (t.location ? ' · 📍' + truncateStr_(t.location, 20) : '')
    );
    addSection('⏰ เกินกำหนด / ถูกตีกลับแก้ไข', '#dc2626', inbox.overdueOrRework, t =>
      (t.job_code ? '[' + t.job_code + '] ' : '') + truncateStr_(t.description || '-', 50) + (t._isRework ? ' (ตีกลับ)' : ' (เลยกำหนด)')
    );
  }

  const footerContents = [];
  if (liffBase) {
    if (inbox.pendingReceipts.length > 0) {
      footerContents.push({
        type: 'button', style: 'primary', color: '#15803d', height: 'sm', margin: 'xs',
        action: { type: 'uri', label: '📦 ส่งใบเสร็จ / รับของเลย', uri: liffBase + '?tab=FINANCE&finTag=' + encodeURIComponent('รับของเรียบร้อย') }
      });
    }
    footerContents.push({
      type: 'button', style: 'primary', color: '#0284c7', height: 'sm', margin: 'xs',
      action: { type: 'uri', label: isDrv ? '📷 เปิดหน้าออกรถ / ส่งงาน' : '📷 เปิดหน้าถ่ายรูปทำงาน', uri: liffBase + '?tab=PROGRESS' }
    });
  }
  footerContents.push({
    type: 'button', style: 'secondary', height: 'sm', margin: 'xs',
    action: { type: 'postback', label: '📋 ดูรายการงานของฉันทั้งหมด', displayText: '✔ ดูงานของฉันทั้งหมด', data: 'MENU_ACT|MY_TASKS' }
  });

  return {
    type: 'flex',
    altText: '🔔 รายการรอ ' + staffName + ' ดำเนินการ (' + inbox.totalCount + ' รายการ)',
    contents: {
      type: 'bubble',
      size: 'mega',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: inbox.totalCount > 0 ? '#dc2626' : '#0f766e',
        paddingAll: '14px',
        contents: [
          { type: 'text', text: '🔔 รอฉันดำเนินการ (' + inbox.totalCount + ')', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: (isDrv ? '🚚 ' : '👷 ') + staffName + ' · ' + orgName, color: '#fee2e2', size: 'xs', margin: 'xs', wrap: true }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'xs',
        paddingAll: '14px',
        contents: bodyContents
      },
      footer: {
        type: 'box',
        layout: 'vertical',
        paddingAll: '12px',
        contents: footerContents
      }
    }
  };
}

function replyWorkerActionInbox_(channelToken, replyToken, senderStaff, fallbackName) {
  const staffName = (senderStaff && senderStaff.name) || fallbackName || '';
  const staffRole = (senderStaff && senderStaff.role) || 'STAFF';
  if (!staffName) {
    sendLineReply_(channelToken, replyToken, [{ type: 'text', text: '⚠️ บัญชี LINE นี้ยังไม่ได้ผูกชื่อในระบบ กรุณาพิมพ์ /myid ส่งให้ Admin ครับ' }]);
    return;
  }
  const inbox = getWorkerActionInbox_(staffName);
  const flexMsg = buildWorkerActionInboxFlex_(staffName, staffRole, inbox, getSettingsMap_());
  sendLineReply_(channelToken, replyToken, [flexMsg]);
}

// ============================================================================
// TODAY ATTENDANCE SUMMARY FOR ADMIN & SUPERVISOR (v5.1.0 — Reply API 0 Push!)
// ============================================================================
function buildTodayAttendanceFlex_(todayIso, attRows, staffList, orgName) {
  const byName = {};
  (attRows || []).forEach(a => {
    const ts = String(a.timestamp || '').trim();
    if (ts.slice(0, 10) !== todayIso) return;
    const nm = String(a.staff_name || '').trim();
    if (!nm) return;
    if (!byName[nm]) byName[nm] = { name: nm, inHm: '', outHm: '', leave: '', otStatus: '' };
    const act = String(a.action || '').trim();
    const low = act.toLowerCase();
    const hm = ts.slice(11, 16);
    if (low === 'มา' || low.indexOf('in') > -1) {
      if (!byName[nm].inHm || (hm && hm < byName[nm].inHm)) byName[nm].inHm = hm;
    } else if (low === 'กลับ' || low.indexOf('out') > -1) {
      const eff = String(a.effective_out_time || '').trim() || hm;
      if (!byName[nm].outHm || (eff && eff > byName[nm].outHm)) byName[nm].outHm = eff;
      if (a.ot_status) byName[nm].otStatus = String(a.ot_status).trim();
    } else {
      byName[nm].leave = act;
    }
  });

  const activeWorkers = (staffList || []).filter(s => {
    const r = String(s.role || '').trim().toUpperCase();
    return isTrue_(s.is_active) && r !== 'ADMIN';
  });
  const checkedIn = [];
  const onLeave = [];
  const notYet = [];
  const seenNames = {};

  activeWorkers.forEach(s => {
    const nm = String(s.name || '').trim();
    if (!nm) return;
    seenNames[nm] = true;
    const rec = byName[nm];
    if (rec && (rec.inHm || rec.outHm)) checkedIn.push(rec);
    else if (rec && rec.leave) onLeave.push(rec);
    else notYet.push(nm);
  });
  Object.keys(byName).forEach(nm => {
    if (seenNames[nm]) return;
    const rec = byName[nm];
    if (rec.inHm || rec.outHm) checkedIn.push(rec);
    else if (rec.leave) onLeave.push(rec);
  });

  const bodyContents = [];
  if (checkedIn.length) {
    bodyContents.push({ type: 'text', text: '🟢 เข้างานแล้ว (' + checkedIn.length + ' คน)', size: 'xs', weight: 'bold', color: '#15803d', margin: 'sm' });
    checkedIn.slice(0, 15).forEach(r => {
      const otTag = r.otStatus === 'PENDING' ? ' 🔥รอOT' : (r.otStatus === 'APPROVED' || r.otStatus === 'ADJUSTED' ? ' ✅OT' : '');
      const line = '• ' + r.name + '  |  เข้า ' + (r.inHm || '-') + ' · ออก ' + (r.outHm || 'กำลังทำงาน') + otTag;
      bodyContents.push({ type: 'text', text: line, size: 'xs', color: '#1e293b', wrap: true, margin: 'xs' });
    });
    if (checkedIn.length > 15) bodyContents.push({ type: 'text', text: '…และอีก ' + (checkedIn.length - 15) + ' คน', size: 'xxs', color: '#64748b' });
  }
  if (onLeave.length) {
    bodyContents.push({ type: 'text', text: '📝 ลางาน / อื่นๆ (' + onLeave.length + ' คน)', size: 'xs', weight: 'bold', color: '#d97706', margin: 'md' });
    onLeave.slice(0, 8).forEach(r => {
      bodyContents.push({ type: 'text', text: '• ' + r.name + ' (' + r.leave + ')', size: 'xs', color: '#78350f', wrap: true, margin: 'xs' });
    });
  }
  if (notYet.length) {
    bodyContents.push({ type: 'text', text: '⚪ ยังไม่ลงเวลา (' + notYet.length + ' คน)', size: 'xs', weight: 'bold', color: '#64748b', margin: 'md' });
    bodyContents.push({ type: 'text', text: notYet.slice(0, 12).join(', ') + (notYet.length > 12 ? ' …' : ''), size: 'xs', color: '#475569', wrap: true, margin: 'xs' });
  }
  if (!bodyContents.length) {
    bodyContents.push({ type: 'text', text: 'ยังไม่มีข้อมูลการลงเวลาสำหรับวันนี้ครับ', size: 'sm', color: '#64748b', margin: 'md' });
  }

  return {
    type: 'flex',
    altText: '🕒 สรุปลงเวลาวันนี้ (' + todayIso + ') เข้าแล้ว ' + checkedIn.length + ' · ลา ' + onLeave.length + ' · ยังไม่ลง ' + notYet.length,
    contents: {
      type: 'bubble',
      size: 'mega',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#0369a1',
        paddingAll: '14px',
        contents: [
          { type: 'text', text: '🕒 สรุป Clock in / Clock out วันนี้', color: '#ffffff', weight: 'bold', size: 'md' },
          { type: 'text', text: todayIso + ' · ' + (orgName || 'ระบบติดตามงาน') + ' (เข้า ' + checkedIn.length + ' / ลา ' + onLeave.length + ' / ยังไม่ลง ' + notYet.length + ')', color: '#bae6fd', size: 'xs', margin: 'xs', wrap: true }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'xs',
        paddingAll: '14px',
        contents: bodyContents
      }
    }
  };
}

function replyTodayAttendanceSummary_(channelToken, replyToken) {
  const todayIso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const attRows = getSheetTailObjects_(SHEETS.ATTENDANCE, 300);
  const staffList = getCachedStaffList_();
  const orgName = String(getSettingsMap_()['ORG_NAME'] || 'ระบบติดตามงาน').trim();
  const flex = buildTodayAttendanceFlex_(todayIso, attRows, staffList, orgName);
  sendLineReply_(channelToken, replyToken, [flex]);
}
