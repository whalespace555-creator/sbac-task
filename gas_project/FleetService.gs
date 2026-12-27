/**
 * ============================================================================
 * FLEET & DRIVER MANAGEMENT PLUGIN (v5.0.0 — Modular / Zero-Overhead)
 * ----------------------------------------------------------------------------
 * - ไฟล์ปลั๊กอินเสริมสำหรับบริหารคนขับรถ (DRIVER), ฐานข้อมูลรถยนต์ (Vehicles),
 *   บันทึกค่าน้ำมัน/ซ่อมรถ (FuelLogs), อ่านตู้หัวจ่าย & เลขไมล์ด้วย Gemini Vision OCR,
 *   และรายงานจำนวนเที่ยววิ่งต่อวัน + อัตราสิ้นเปลือง (กม./ลิตร)
 * - หากปิด ENABLE_FLEET=FALSE หรือไม่ได้ติดตั้งไฟล์นี้ ระบบหลักทำงานปกติ 100% (0 ms)
 * ============================================================================
 */

const FLEET_SHEETS = {
  VEHICLES: 'Vehicles',
  FUEL_LOGS: 'FuelLogs'
};

function FleetService_isInstalled_() {
  return true;
}

function FleetService_isEnabled_(optSettings) {
  const s = optSettings || getSettingsMap_();
  return String(s['ENABLE_FLEET'] || 'FALSE').trim().toUpperCase() === 'TRUE';
}

function FleetService_ensureSheets_() {
  if (_REQ_MEMO_.fleetSheetsOk) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, FLEET_SHEETS.VEHICLES, [
    'vehicle_id', 'plate_no', 'vehicle_type', 'fuel_type_default',
    'default_driver', 'is_active', 'remarks', 'created_at'
  ], '#0f766e');
  ensureSheet_(ss, FLEET_SHEETS.FUEL_LOGS, [
    'fuel_id', 'work_date', 'vehicle_id', 'plate_no', 'vehicle_type',
    'driver_name', 'expense_type', 'fuel_type', 'liters', 'price_per_liter',
    'total_baht', 'odometer_km', 'prev_odometer_km', 'km_per_liter',
    'ocr_verified', 'status', 'photo_url', 'slip_url', 'receipt_url',
    'note', 'approved_by', 'timestamp'
  ], '#b45309');
  _REQ_MEMO_.fleetSheetsOk = true;
}

/**
 * ดึงรายชื่อรถที่ใช้งานอยู่ (แคชใน CacheService 6 ชม. — 0 ms read!)
 */
function FleetService_getActiveVehicles_(optSettings) {
  if (!FleetService_isEnabled_(optSettings)) return [];
  if (_REQ_MEMO_.activeVehicles) return _REQ_MEMO_.activeVehicles;
  try {
    if (typeof CacheService !== 'undefined') {
      const hit = CacheService.getScriptCache().get('VEHICLES_CACHE_V1');
      if (hit) {
        const parsed = JSON.parse(hit);
        _REQ_MEMO_.activeVehicles = parsed;
        return parsed;
      }
    }
  } catch (e) {}

  let list = [];
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss && ss.getSheetByName(FLEET_SHEETS.VEHICLES)) {
      list = getSheetObjects_(FLEET_SHEETS.VEHICLES)
        .filter(v => isTrue_(v.is_active) && String(v.plate_no || '').trim())
        .map(v => ({
          vehicle_id: String(v.vehicle_id || '').trim(),
          plate_no: String(v.plate_no || '').trim(),
          vehicle_type: String(v.vehicle_type || '').trim(),
          fuel_type_default: String(v.fuel_type_default || 'ดีเซล').trim(),
          default_driver: String(v.default_driver || '').trim(),
          remarks: String(v.remarks || '').trim(),
          is_active: true
        }));
    }
  } catch (e) {
    Logger.log('FleetService_getActiveVehicles_ warn: ' + e.message);
  }
  _REQ_MEMO_.activeVehicles = list;
  try {
    if (typeof CacheService !== 'undefined') {
      CacheService.getScriptCache().put('VEHICLES_CACHE_V1', JSON.stringify(list), 21600);
    }
  } catch (e) {}
  return list;
}

function FleetService_getAllVehicles_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss || !ss.getSheetByName(FLEET_SHEETS.VEHICLES)) return [];
    return getSheetObjects_(FLEET_SHEETS.VEHICLES).map(v => ({
      vehicle_id: String(v.vehicle_id || '').trim(),
      plate_no: String(v.plate_no || '').trim(),
      vehicle_type: String(v.vehicle_type || '').trim(),
      fuel_type_default: String(v.fuel_type_default || 'ดีเซล').trim(),
      default_driver: String(v.default_driver || '').trim(),
      remarks: String(v.remarks || '').trim(),
      is_active: isTrue_(v.is_active),
      created_at: String(v.created_at || '')
    }));
  } catch (e) {
    return [];
  }
}

/** Web App RPC: ดึงรายชื่อรถทั้งหมดในหน้าตั้งค่า */
function getVehiclesAdminList(token) {
  requireAuth_(token, 'SUPERVISOR');
  return { success: true, vehicles: FleetService_getAllVehicles_() };
}

/** Web App RPC: เพิ่ม/แก้ไขข้อมูลรถ (ทะเบียน, ประเภท, น้ำมัน, คนขับประจำ) */
function saveVehicle(token, payload) {
  requireAuth_(token, 'SUPERVISOR');
  FleetService_ensureSheets_();
  const p = payload || {};
  const plateNo = String(p.plate_no || '').trim();
  const vehicleType = String(p.vehicle_type || 'กระบะ').trim();
  const fuelDefault = String(p.fuel_type_default || 'ดีเซล').trim();
  const defaultDriver = String(p.default_driver || '').trim();
  const remarks = String(p.remarks || p.brand_model || '').trim();
  const isActive = (p.is_active === undefined) ? true : Boolean(p.is_active);
  if (!plateNo) throw new Error('กรุณาระบุเลขทะเบียนรถ');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(FLEET_SHEETS.VEHICLES);
  const data = sheet.getDataRange().getValues();
  const nowStr = formatDateTime_(new Date());

  if (p.vehicle_id) {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.vehicle_id)) {
        const row = [
          String(p.vehicle_id), plateNo, vehicleType, fuelDefault,
          defaultDriver, isActive, remarks, data[i][7] || nowStr
        ];
        sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
        invalidateStaffWorkloadCache_();
        return { success: true, vehicle_id: String(p.vehicle_id) };
      }
    }
  }

  let maxNum = 0;
  for (let i = 1; i < data.length; i++) {
    const m = String(data[i][0] || '').match(/VEH-(\d+)/);
    if (m) maxNum = Math.max(maxNum, Number(m[1]));
  }
  const newId = 'VEH-' + padZero_(maxNum + 1, 2);
  sheet.appendRow([newId, plateNo, vehicleType, fuelDefault, defaultDriver, isActive, remarks, nowStr]);
  invalidateStaffWorkloadCache_();
  return { success: true, vehicle_id: newId };
}

/** Web App RPC: ลบรถออกจากฐานข้อมูล */
function deleteVehicle(token, vehicleId) {
  requireAuth_(token, 'SUPERVISOR');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(FLEET_SHEETS.VEHICLES);
  if (!sheet) return { success: true };
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(vehicleId)) {
      sheet.deleteRow(i + 1);
      invalidateStaffWorkloadCache_();
      return { success: true };
    }
  }
  return { success: true };
}

/**
 * อ่านตัวเลขจากภาพตู้หัวจ่ายปั๊มน้ำมันด้วย Gemini Vision API + Auto Math Cross-Check
 */
function FleetService_ocrFuelPump_(imageBase64, settings) {
  const s = settings || getSettingsMap_();
  const apiKey = String(s['GEMINI_API_KEY'] || '').trim();
  if (!apiKey) {
    return { ok: false, error: 'NO_GEMINI_KEY', message: 'ยังไม่ได้ใส่ Gemini API Key ในหน้าตั้งค่า' };
  }
  const model = String(s['GEMINI_MODEL'] || 'gemini-2.5-flash').trim() || 'gemini-2.5-flash';
  const cleanB64 = String(imageBase64 || '').replace(/^data:image\/[a-zA-Z0-9+.-]+;base64,/, '').trim();
  if (!cleanB64) return { ok: false, error: 'NO_IMAGE', message: 'ไม่พบข้อมูลภาพ' };

  const promptText =
    'คุณคือระบบอ่านตัวเลขหน้าจอตู้หัวจ่ายน้ำมันปั๊มน้ำมันในประเทศไทย\n' +
    'ให้อ่านค่าจากภาพตู้หัวจ่ายแล้วตอบกลับเป็น JSON object เท่านั้น (ห้ามมีข้อความอื่นนอก JSON):\n' +
    '{\n' +
    '  "fuel_type": "ชนิดน้ำมันเป็นภาษาไทย เช่น ดีเซล B7, ดีเซล, แก๊สโซฮอล์ 95, แก๊สโซฮอล์ 91, E20, เบนซิน (ถ้าไม่เห็นให้ใส่ค่าว่าง)",\n' +
    '  "total_baht": ตัวเลขยอดเงินรวมเป็นบาท (number หรือ 0),\n' +
    '  "liters": ตัวเลขจำนวนลิตร (number หรือ 0),\n' +
    '  "price_per_liter": ตัวเลขราคาต่อลิตร (number หรือ 0),\n' +
    '  "confidence": "HIGH" หรือ "MEDIUM" หรือ "LOW"\n' +
    '}\n' +
    'หมายเหตุสำคัญ: ตู้หัวจ่ายไทยมักแสดง 3 แถวคือ บาท (Baht/Amount), ลิตร (Litre/Volume), และ บาท/ลิตร (Price/Unit) ให้แยกให้ถูกต้องและตรวจสอบว่า liters * price_per_liter ≈ total_baht';

  try {
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' +
      encodeURIComponent(model) + ':generateContent?key=' + encodeURIComponent(apiKey);
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      payload: JSON.stringify({
        contents: [{
          parts: [
            { text: promptText },
            { inline_data: { mime_type: 'image/jpeg', data: cleanB64 } }
          ]
        }],
        generationConfig: {
          temperature: 0.1,
          responseMimeType: 'application/json'
        }
      })
    });
    const code = res.getResponseCode();
    if (code < 200 || code >= 300) {
      return { ok: false, error: 'HTTP_' + code, message: 'Gemini OCR ตอบกลับ HTTP ' + code };
    }
    const parsed = JSON.parse(res.getContentText() || '{}');
    const rawTxt = parsed && parsed.candidates && parsed.candidates[0] &&
      parsed.candidates[0].content && parsed.candidates[0].content.parts &&
      parsed.candidates[0].content.parts[0] ? String(parsed.candidates[0].content.parts[0].text || '') : '';
    const jsonMatch = rawTxt.match(/\{[\s\S]*\}/);
    if (!jsonMatch) return { ok: false, error: 'PARSE_FAIL', message: 'ไม่สามารถอ่านตัวเลขจากภาพได้ชัดเจน' };

    const d = JSON.parse(jsonMatch[0]);
    const liters = Math.max(0, Math.round((Number(d.liters) || 0) * 100) / 100);
    const price = Math.max(0, Math.round((Number(d.price_per_liter) || 0) * 100) / 100);
    const total = Math.max(0, Math.round((Number(d.total_baht) || 0) * 100) / 100);
    const fuelType = String(d.fuel_type || '').trim().slice(0, 40);
    const conf = String(d.confidence || 'MEDIUM').trim().toUpperCase();

    // Auto Math Cross-Check: ตรวจว่า ลิตร × ราคา/ลิตร ตรงกับ ยอดรวม หรือไม่ (ยอมรับคลาดเคลื่อนเศษสตางค์ <= 2 บาท)
    let mathOk = false;
    let calcTotal = 0;
    if (liters > 0 && price > 0 && total > 0) {
      calcTotal = Math.round(liters * price * 100) / 100;
      mathOk = Math.abs(calcTotal - total) <= 2.5;
    }

    return {
      ok: true,
      data: {
        fuel_type: fuelType,
        liters: liters,
        price_per_liter: price,
        total_baht: total,
        calc_total: calcTotal,
        math_ok: mathOk,
        confidence: conf
      }
    };
  } catch (e) {
    Logger.log('FleetService_ocrFuelPump_ err: ' + e.message);
    return { ok: false, error: 'OCR_ERR', message: 'เกิดข้อผิดพลาดขณะอ่านภาพ: ' + e.message };
  }
}

/**
 * อ่านเลขไมล์รถ (Odometer) จากภาพหน้าปัดรถด้วย Gemini Vision API
 */
function FleetService_ocrOdometer_(imageBase64, settings) {
  const s = settings || getSettingsMap_();
  const apiKey = String(s['GEMINI_API_KEY'] || '').trim();
  if (!apiKey) {
    return { ok: false, error: 'NO_GEMINI_KEY', message: 'ยังไม่ได้ใส่ Gemini API Key ในหน้าตั้งค่า' };
  }
  const model = String(s['GEMINI_MODEL'] || 'gemini-2.5-flash').trim() || 'gemini-2.5-flash';
  const cleanB64 = String(imageBase64 || '').replace(/^data:image\/[a-zA-Z0-9+.-]+;base64,/, '').trim();
  if (!cleanB64) return { ok: false, error: 'NO_IMAGE', message: 'ไม่พบข้อมูลภาพ' };

  const promptText =
    'อ่านตัวเลขไมล์สะสมรวม (Total Odometer เป็นกิโลเมตร — ไม่ใช่ Trip A/B) จากภาพหน้าปัดรถยนต์นี้\n' +
    'ตอบกลับเป็น JSON object เท่านั้น:\n' +
    '{"odometer_km": ตัวเลขจำนวนเต็มกิโลเมตร (integer หรือ 0), "confidence": "HIGH" หรือ "MEDIUM" หรือ "LOW"}';

  try {
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' +
      encodeURIComponent(model) + ':generateContent?key=' + encodeURIComponent(apiKey);
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      payload: JSON.stringify({
        contents: [{
          parts: [
            { text: promptText },
            { inline_data: { mime_type: 'image/jpeg', data: cleanB64 } }
          ]
        }],
        generationConfig: {
          temperature: 0.1,
          responseMimeType: 'application/json'
        }
      })
    });
    const code = res.getResponseCode();
    if (code < 200 || code >= 300) {
      return { ok: false, error: 'HTTP_' + code, message: 'Gemini OCR ตอบกลับ HTTP ' + code };
    }
    const parsed = JSON.parse(res.getContentText() || '{}');
    const rawTxt = parsed && parsed.candidates && parsed.candidates[0] &&
      parsed.candidates[0].content && parsed.candidates[0].content.parts &&
      parsed.candidates[0].content.parts[0] ? String(parsed.candidates[0].content.parts[0].text || '') : '';
    const jsonMatch = rawTxt.match(/\{[\s\S]*\}/);
    if (!jsonMatch) return { ok: false, error: 'PARSE_FAIL', message: 'ไม่พบเลขไมล์ชัดเจนในภาพ' };

    const d = JSON.parse(jsonMatch[0]);
    const odo = Math.max(0, Math.round(Number(d.odometer_km) || 0));
    return {
      ok: true,
      data: {
        odometer_km: odo,
        confidence: String(d.confidence || 'MEDIUM').trim().toUpperCase()
      }
    };
  } catch (e) {
    Logger.log('FleetService_ocrOdometer_ err: ' + e.message);
    return { ok: false, error: 'OCR_ERR', message: 'เกิดข้อผิดพลาดขณะอ่านเลขไมล์: ' + e.message };
  }
}

/**
 * หาเลขไมล์ล่าสุดของรถคันนี้จากชีต FuelLogs เพื่อคำนวณ กม./ลิตร
 */
function FleetService_findLastOdometer_(vehicleId, plateNo) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss || !ss.getSheetByName(FLEET_SHEETS.FUEL_LOGS)) return 0;
    const logs = getSheetObjects_(FLEET_SHEETS.FUEL_LOGS);
    const vId = String(vehicleId || '').trim();
    const pNo = String(plateNo || '').trim().toLowerCase();
    for (let i = logs.length - 1; i >= 0; i--) {
      const r = logs[i];
      const match = (vId && String(r.vehicle_id || '').trim() === vId) ||
        (pNo && String(r.plate_no || '').trim().toLowerCase() === pNo);
      if (!match) continue;
      const odo = Number(r.odometer_km) || 0;
      if (odo > 0) return odo;
    }
  } catch (e) {}
  return 0;
}

/**
 * บันทึกรายการเติมน้ำมัน / ซ่อมรถ ลงชีต FuelLogs (เรียกจาก PhotoStampApi.gs Mode C)
 */
function FleetService_recordFuelOrMaintenance_(opts) {
  const o = opts || {};
  FleetService_ensureSheets_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(FLEET_SHEETS.FUEL_LOGS);
  const now = new Date();
  const nowStr = formatDateTime_(now);
  const workDate = Utilities.formatDate(now, 'Asia/Bangkok', 'yyyy-MM-dd');
  const tsCode = Utilities.formatDate(now, 'Asia/Bangkok', 'yyyyMMdd_HHmmss');
  const fuelId = 'FL-' + tsCode + '-' + String(now.getTime()).slice(-3);

  const vehicles = FleetService_getActiveVehicles_();
  let vObj = null;
  if (o.vehicleId) vObj = vehicles.find(v => v.vehicle_id === String(o.vehicleId).trim());
  if (!vObj && o.plateNo) vObj = vehicles.find(v => v.plate_no.toLowerCase() === String(o.plateNo).trim().toLowerCase());

  const vehicleId = vObj ? vObj.vehicle_id : String(o.vehicleId || '').trim();
  const plateNo = vObj ? vObj.plate_no : String(o.plateNo || '').trim();
  const vehicleType = vObj ? vObj.vehicle_type : String(o.vehicleType || '').trim();
  const expenseType = String(o.expenseType || 'เติมน้ำมัน').trim();
  const fuelType = String(o.fuelType || (vObj ? vObj.fuel_type_default : '') || '').trim();
  const liters = Math.max(0, Math.round((Number(o.liters) || 0) * 100) / 100);
  const pricePerLiter = Math.max(0, Math.round((Number(o.pricePerLiter) || 0) * 100) / 100);
  const totalBaht = Math.max(0, Math.round((Number(o.totalBaht) || 0) * 100) / 100);
  const odoKm = Math.max(0, Math.round(Number(o.odometerKm) || 0));

  let prevOdo = 0;
  let kmPerLiter = '';
  if (odoKm > 0 && expenseType === 'เติมน้ำมัน') {
    prevOdo = FleetService_findLastOdometer_(vehicleId, plateNo);
    if (prevOdo > 0 && odoKm > prevOdo && liters > 0) {
      kmPerLiter = Math.round(((odoKm - prevOdo) / liters) * 100) / 100;
    }
  }

  let ocrVerified = '';
  if (expenseType === 'เติมน้ำมัน' && liters > 0 && pricePerLiter > 0 && totalBaht > 0) {
    ocrVerified = (Math.abs((liters * pricePerLiter) - totalBaht) <= 2.5) ? 'OK' : 'CHECK';
  }

  sheet.appendRow([
    fuelId, workDate, vehicleId, plateNo, vehicleType,
    String(o.driverName || '').trim(), expenseType, fuelType,
    liters || '', pricePerLiter || '', totalBaht || '',
    odoKm || '', prevOdo || '', kmPerLiter,
    ocrVerified, String(o.status || 'รอโอนเงิน').trim(),
    String(o.photoUrl || ''), String(o.slipUrl || ''), String(o.receiptUrl || ''),
    String(o.note || '').trim(), String(o.approvedBy || '').trim(), nowStr
  ]);
  delete _REQ_MEMO_['SH_' + FLEET_SHEETS.FUEL_LOGS];
  delete _REQ_MEMO_['RAW_' + FLEET_SHEETS.FUEL_LOGS];

  return {
    ok: true,
    fuelId: fuelId,
    plateNo: plateNo,
    vehicleType: vehicleType,
    fuelType: fuelType,
    liters: liters,
    pricePerLiter: pricePerLiter,
    totalBaht: totalBaht,
    odometerKm: odoKm,
    prevOdometerKm: prevOdo,
    kmPerLiter: kmPerLiter,
    ocrVerified: ocrVerified
  };
}

/**
 * ผูกใบเสร็จ + เลขไมล์รถ เข้ากับบิลน้ำมันล่าสุดของคนขับ (เมื่อกด "รับของ / แนบใบเสร็จแล้ว")
 */
function FleetService_attachOdometerAndReceipt_(opts) {
  const o = opts || {};
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss && ss.getSheetByName(FLEET_SHEETS.FUEL_LOGS);
    if (!sheet || sheet.getLastRow() <= 1) return { ok: false, reason: 'NO_LOGS' };
    const data = sheet.getDataRange().getValues();
    const driverLower = String(o.driverName || '').trim().toLowerCase();
    const plateLower = String(o.plateNo || '').trim().toLowerCase();
    const odoKm = Math.max(0, Math.round(Number(o.odometerKm) || 0));

    for (let i = data.length - 1; i >= 1; i--) {
      const rDriver = String(data[i][5] || '').trim().toLowerCase();
      const rPlate = String(data[i][3] || '').trim().toLowerCase();
      if (driverLower && rDriver !== driverLower) continue;
      if (plateLower && rPlate && rPlate !== plateLower) continue;
      const row = data[i].slice();
      const liters = Number(row[8]) || 0;
      const vId = String(row[2] || '').trim();
      const pNo = String(row[3] || '').trim();
      let prevOdo = Number(row[12]) || 0;
      let kmPerL = row[13] || '';
      if (odoKm > 0) {
        if (!prevOdo) {
          // หาเลขไมล์ก่อนหน้าจากแถวที่เก่ากว่าแถวนี้
          for (let j = i - 1; j >= 1; j--) {
            const mSame = (vId && String(data[j][2] || '').trim() === vId) ||
              (pNo && String(data[j][3] || '').trim().toLowerCase() === pNo.toLowerCase());
            if (mSame && Number(data[j][11]) > 0) {
              prevOdo = Number(data[j][11]);
              break;
            }
          }
        }
        row[11] = odoKm;
        if (prevOdo > 0) row[12] = prevOdo;
        if (prevOdo > 0 && odoKm > prevOdo && liters > 0) {
          kmPerL = Math.round(((odoKm - prevOdo) / liters) * 100) / 100;
          row[13] = kmPerL;
        }
      }
      row[15] = 'เสร็จสิ้น';
      if (o.receiptUrl) row[18] = String(o.receiptUrl);
      sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
      return { ok: true, fuelId: String(row[0]), plateNo: pNo, odometerKm: odoKm, prevOdometerKm: prevOdo, kmPerLiter: kmPerL };
    }
  } catch (e) {
    Logger.log('FleetService_attachOdometerAndReceipt_ warn: ' + e.message);
  }
  return { ok: false, reason: 'NOT_FOUND' };
}

/**
 * อัปเดตสถานะ + ลิงก์สลิปโอนเงินใน FuelLogs เมื่อหัวหน้ากด "โอนเงินเรียบร้อย"
 */
function FleetService_markLatestFuelTransferred_(driverName, slipUrl, approvedBy) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss && ss.getSheetByName(FLEET_SHEETS.FUEL_LOGS);
    if (!sheet || sheet.getLastRow() <= 1) return false;
    const data = sheet.getDataRange().getValues();
    const dLow = String(driverName || '').trim().toLowerCase();
    for (let i = data.length - 1; i >= 1; i--) {
      const rDriver = String(data[i][5] || '').trim().toLowerCase();
      if (dLow && rDriver !== dLow) continue;
      if (String(data[i][15] || '') === 'เสร็จสิ้น') continue;
      const row = data[i].slice();
      row[15] = 'โอนเงินแล้ว';
      if (slipUrl) row[17] = String(slipUrl);
      if (approvedBy) row[20] = String(approvedBy);
      sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
      return true;
    }
  } catch (e) {}
  return false;
}

/**
 * นับจำนวนเที่ยวที่ส่งถึงปลายทางแล้วของแต่ละงาน (สำหรับแสดงปุ่ม "ออกรถ เที่ยวที่ N" / "ถึงปลายทาง เที่ยวที่ N")
 */
function FleetService_getTripCountsMap_(openTaskIds) {
  const counts = {};
  try {
    const idSet = {};
    (openTaskIds || []).forEach(id => { idSet[String(id)] = true; });
    const logs = getSheetObjects_(SHEETS.TASK_LOGS);
    logs.forEach(l => {
      const tid = String(l.task_id || '').trim();
      if (!tid || (openTaskIds && !idSet[tid])) return;
      const st = String(l.step_type || '').trim();
      if (st.indexOf('ส่งถึงปลายทาง') === 0) {
        counts[tid] = (counts[tid] || 0) + 1;
      }
    });
  } catch (e) {}
  return counts;
}

/**
 * Web App RPC (Lazy-loaded): รายงานค่าน้ำมัน, ค่าซ่อมรถ, กม./ลิตร และจำนวนเที่ยววิ่งต่อวัน
 */
function getFleetReportBundle(token, dateStart, dateEnd) {
  requireAuth_(token, false);
  const startIso = String(dateStart || '').slice(0, 10);
  const endIso = String(dateEnd || '').slice(0, 10);
  const vehicles = FleetService_getAllVehicles_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawFuel = (ss && ss.getSheetByName(FLEET_SHEETS.FUEL_LOGS))
    ? getSheetObjects_(FLEET_SHEETS.FUEL_LOGS)
    : [];

  const fuelLogs = rawFuel.filter(r => {
    const d = String(r.work_date || r.timestamp || '').slice(0, 10);
    if (startIso && d && d < startIso) return false;
    if (endIso && d && d > endIso) return false;
    return true;
  });

  // 1) สรุปรายคัน (ค่าน้ำมัน + ค่าซ่อมรถ + อัตราสิ้นเปลืองเฉลี่ย)
  const byVeh = {};
  let grandFuelBaht = 0, grandMaintBaht = 0, grandLiters = 0;
  fuelLogs.forEach(r => {
    const plate = String(r.plate_no || 'ไม่ระบุทะเบียน').trim();
    const vType = String(r.vehicle_type || '-').trim();
    const expType = String(r.expense_type || 'เติมน้ำมัน').trim();
    const liters = Number(r.liters) || 0;
    const baht = Number(r.total_baht) || 0;
    const odo = Number(r.odometer_km) || 0;
    if (!byVeh[plate]) {
      byVeh[plate] = {
        plate_no: plate, vehicle_type: vType, refillCount: 0, maintCount: 0,
        totalLiters: 0, totalFuelBaht: 0, totalMaintBaht: 0,
        minOdo: 0, maxOdo: 0, kmPerLList: []
      };
    }
    const b = byVeh[plate];
    if (expType === 'เติมน้ำมัน') {
      b.refillCount++;
      b.totalLiters += liters;
      b.totalFuelBaht += baht;
      grandLiters += liters;
      grandFuelBaht += baht;
      const kpl = Number(r.km_per_liter) || 0;
      if (kpl > 0 && kpl < 50) b.kmPerLList.push(kpl);
    } else {
      b.maintCount++;
      b.totalMaintBaht += baht;
      grandMaintBaht += baht;
    }
    if (odo > 0) {
      b.minOdo = b.minOdo ? Math.min(b.minOdo, odo) : odo;
      b.maxOdo = Math.max(b.maxOdo, odo);
    }
  });

  const vehicleSummary = Object.keys(byVeh).map(plate => {
    const b = byVeh[plate];
    const distKm = (b.maxOdo > b.minOdo) ? (b.maxOdo - b.minOdo) : 0;
    let avgKmPerL = 0;
    if (distKm > 0 && b.totalLiters > 0) {
      avgKmPerL = Math.round((distKm / b.totalLiters) * 100) / 100;
    } else if (b.kmPerLList.length) {
      avgKmPerL = Math.round((b.kmPerLList.reduce((s, x) => s + x, 0) / b.kmPerLList.length) * 100) / 100;
    }
    return {
      plate_no: b.plate_no,
      vehicle_type: b.vehicle_type,
      refillCount: b.refillCount,
      maintCount: b.maintCount,
      totalLiters: Math.round(b.totalLiters * 100) / 100,
      totalFuelBaht: Math.round(b.totalFuelBaht * 100) / 100,
      totalMaintBaht: Math.round(b.totalMaintBaht * 100) / 100,
      distanceKm: distKm,
      avgKmPerL: avgKmPerL
    };
  }).sort((a, b) => (b.totalFuelBaht + b.totalMaintBaht) - (a.totalFuelBaht + a.totalMaintBaht));

  // 2) สรุปจำนวนเที่ยววิ่งต่อวัน / ต่อคนขับ — แยก "เที่ยววิ่งรอบ (ส่งถึงปลายทาง)" กับ "เที่ยววิ่งทั่วไป (ส่งของเสร็จ (งานทั่วไป))"
  const allLogs = getSheetObjects_(SHEETS.TASK_LOGS);
  const subMap = {};
  getSheetObjects_(SHEETS.SUB_TASKS).forEach(t => { subMap[String(t.task_id)] = t; });
  const tripRows = [];
  const tripsByDriver = {};
  let totalTrips = 0;
  let totalLoopTrips = 0;
  let totalGeneralTrips = 0;

  allLogs.forEach(l => {
    const st = String(l.step_type || '').trim();
    const isLoop = st.indexOf('ส่งถึงปลายทาง') === 0;
    const isGeneral = st.indexOf('ส่งของเสร็จ (งานทั่วไป)') === 0;
    if (!isLoop && !isGeneral) return;
    const dIso = String(l.timestamp || '').slice(0, 10);
    if (startIso && dIso && dIso < startIso) return;
    if (endIso && dIso && dIso > endIso) return;
    const drv = String(l.updated_by || '-').trim();
    const task = subMap[String(l.task_id)] || {};
    totalTrips++;
    if (isLoop) totalLoopTrips++;
    else totalGeneralTrips++;
    if (!tripsByDriver[drv]) {
      tripsByDriver[drv] = { driver: drv, totalTrips: 0, loopTrips: 0, generalTrips: 0, daysSet: {} };
    }
    tripsByDriver[drv].totalTrips++;
    if (isLoop) tripsByDriver[drv].loopTrips++;
    else tripsByDriver[drv].generalTrips++;
    if (dIso) {
      if (!tripsByDriver[drv].daysSet[dIso]) tripsByDriver[drv].daysSet[dIso] = { total: 0, loop: 0, general: 0 };
      tripsByDriver[drv].daysSet[dIso].total++;
      if (isLoop) tripsByDriver[drv].daysSet[dIso].loop++;
      else tripsByDriver[drv].daysSet[dIso].general++;
    }
    tripRows.push({
      date: dIso,
      time: String(l.timestamp || '').slice(11, 16),
      driver: drv,
      trip_kind: isLoop ? 'LOOP' : 'GENERAL',
      step: st,
      job_code: String(task.job_code || ''),
      description: String(task.description || l.task_id || ''),
      note: String(l.note || '')
    });
  });

  const driverTripSummary = Object.keys(tripsByDriver).map(k => {
    const x = tripsByDriver[k];
    const activeDays = Object.keys(x.daysSet).length;
    const daily = Object.keys(x.daysSet).sort().reverse().map(dt => ({
      date: dt,
      trips: x.daysSet[dt].total,
      loop: x.daysSet[dt].loop,
      general: x.daysSet[dt].general
    }));
    return {
      driver: x.driver,
      totalTrips: x.totalTrips,
      loopTrips: x.loopTrips,
      generalTrips: x.generalTrips,
      activeDays: activeDays,
      avgPerDay: activeDays > 0 ? Math.round((x.totalTrips / activeDays) * 10) / 10 : x.totalTrips,
      daily: daily
    };
  }).sort((a, b) => b.totalTrips - a.totalTrips);

  const validKpl = fuelLogs.map(r => Number(r.km_per_liter) || 0).filter(v => v > 0 && v < 50);
  const overallAvgKpl = validKpl.length
    ? Math.round((validKpl.reduce((s, x) => s + x, 0) / validKpl.length) * 100) / 100
    : 0;

  return {
    success: true,
    enabled: FleetService_isEnabled_(),
    vehicles: vehicles,
    kpi: {
      totalFuelBaht: Math.round(grandFuelBaht * 100) / 100,
      totalMaintBaht: Math.round(grandMaintBaht * 100) / 100,
      totalLiters: Math.round(grandLiters * 100) / 100,
      avgKmPerLiter: overallAvgKpl,
      totalTrips: totalTrips,
      loopTrips: totalLoopTrips,
      generalTrips: totalGeneralTrips,
      vehicleCount: vehicles.filter(v => v.is_active).length,
      fuelLogCount: fuelLogs.length
    },
    vehicleSummary: vehicleSummary,
    driverTripSummary: driverTripSummary,
    recentFuelLogs: fuelLogs.slice().reverse().slice(0, 100),
    recentTrips: tripRows.slice().reverse().slice(0, 100)
  };
}
