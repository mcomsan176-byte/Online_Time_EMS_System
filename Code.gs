/**
 * ============================================================================
 * ระบบลงเวลาปฏิบัติงานออนไลน์ — หน่วยกู้ชีพ อบต.พลับพลาไชย (Version 5.0)
 * เฟสที่ 1: โครงสร้างหลัก, แก้ไขบั๊กทั้งหมด และระบบลงเวลาอัจฉริยะ (Core & Smart Form)
 * เฟสที่ 2: ระบบแจ้งเตือนอัจฉริยะผ่าน Telegram (sendPhoto, Triggers, รายงานอัตโนมัติ)
 * เฟสที่ 3: ฟีเจอร์เฉพาะทางงานกู้ชีพและภาคสนาม (ออกเหตุ, กะข้ามคืน, เช็กลิสต์รถ, แจ้งลา/แลกเวร)
 * เฟสที่ 4: Executive Dashboard (Leaflet + Chart.js) และแผงจัดการระบบ (PIN + Audit Log)
 * เฟสที่ 5: รายงานเอกสารราชการรายเดือน (A4 PDF / CSV BOM) และระบบดูแลรักษาระยะยาว (Auto-Cleanup / Archive)
 * ============================================================================
 * แผ่นงาน (Google Sheets) ที่รองรับทั้ง 5 เฟส:
 *  1. name           : รายชื่อเจ้าหน้าที่, สถานะ, ตำแหน่ง, ชุดปฏิบัติการ, เบอร์โทร
 *  2. data_check     : ประวัติการลงเวลา (13 คอลัมน์)
 *  3. data_list      : ค่าตั้งค่าระบบ (Key-Value)
 *  4. leave_requests : การแจ้งลา / ขอแลกเวร (ใช้เต็มรูปแบบในเฟส 3-5)
 *  5. audit_log      : ประวัติการแก้ไขโดยผู้บริหาร (ใช้เต็มรูปแบบในเฟส 4)
 */

// ============================================================================
// 1. ส่วนตั้งค่าเริ่มต้น (Configuration & PropertiesService)
// ============================================================================

/**
 * ค่าตั้งค่าสำรอง (Fallback) กรณีไม่ได้ตั้งค่าใน Script Properties
 * แนะนำ: รันฟังก์ชัน setupScriptProperties() เพื่อเก็บค่าอย่างปลอดภัยใน PropertiesService
 */
const DEFAULT_CONFIG = {
  SPREADSHEET_ID: 'YOUR_SPREADSHEET_ID_HERE',
  DRIVE_FOLDER_ID: 'YOUR_DRIVE_FOLDER_ID_HERE',
  TELEGRAM_BOT_TOKEN: 'YOUR_TELEGRAM_BOT_TOKEN_HERE',
  TELEGRAM_CHAT_ID: 'YOUR_TELEGRAM_CHAT_ID_HERE'
};

// ชื่อแผ่นงานทั้ง 5 แผ่น
const SHEETS = {
  NAME: 'name',
  DATA_CHECK: 'data_check',
  DATA_LIST: 'data_list',
  LEAVE_REQUESTS: 'leave_requests',
  AUDIT_LOG: 'audit_log'
};

// เขตเวลาหลักของระบบ
const TIMEZONE = 'Asia/Bangkok';

// ค่าคงที่ภาษาไทย
const THAI_MONTHS = [
  'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน',
  'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม',
  'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'
];

const THAI_DAYS = [
  'วันอาทิตย์', 'วันจันทร์', 'วันอังคาร', 'วันพุธ',
  'วันพฤหัสบดี', 'วันศุกร์', 'วันเสาร์'
];

/**
 * ดึงค่าคอนฟิกระบบจาก Script Properties (หากยังไม่ตั้งจะใช้ค่าจาก DEFAULT_CONFIG)
 * @returns {Object} ข้อมูลการเชื่อมต่อ Spreadsheet, Drive และ Telegram
 */
function getSecretConfig() {
  const props = PropertiesService.getScriptProperties();
  return {
    SPREADSHEET_ID: props.getProperty('SPREADSHEET_ID') || DEFAULT_CONFIG.SPREADSHEET_ID,
    DRIVE_FOLDER_ID: props.getProperty('DRIVE_FOLDER_ID') || DEFAULT_CONFIG.DRIVE_FOLDER_ID,
    TELEGRAM_BOT_TOKEN: props.getProperty('TELEGRAM_BOT_TOKEN') || DEFAULT_CONFIG.TELEGRAM_BOT_TOKEN,
    TELEGRAM_CHAT_ID: props.getProperty('TELEGRAM_CHAT_ID') || DEFAULT_CONFIG.TELEGRAM_CHAT_ID
  };
}

/**
 * ฟังก์ชันช่วยบันทึกค่าคอนฟิกลง Script Properties (แก้ไขค่าแล้วกดรัน 1 ครั้ง)
 */
function setupScriptProperties() {
  const props = PropertiesService.getScriptProperties();
  props.setProperties({
    SPREADSHEET_ID: DEFAULT_CONFIG.SPREADSHEET_ID,
    DRIVE_FOLDER_ID: DEFAULT_CONFIG.DRIVE_FOLDER_ID,
    TELEGRAM_BOT_TOKEN: DEFAULT_CONFIG.TELEGRAM_BOT_TOKEN,
    TELEGRAM_CHAT_ID: DEFAULT_CONFIG.TELEGRAM_CHAT_ID
  });
  Logger.log('✅ บันทึกค่า Script Properties เรียบร้อยแล้ว');
}

/**
 * เปิดไฟล์ Google Spreadsheet หลักของระบบ
 * @returns {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function getSpreadsheet() {
  const cfg = getSecretConfig();
  if (!cfg.SPREADSHEET_ID || cfg.SPREADSHEET_ID === 'YOUR_SPREADSHEET_ID_HERE') {
    throw new Error('ยังไม่ได้ตั้งค่า SPREADSHEET_ID กรุณาตั้งค่าใน Code.gs หรือ Script Properties');
  }
  return SpreadsheetApp.openById(cfg.SPREADSHEET_ID);
}

// ============================================================================
// 2. ฟังก์ชันเตรียมโครงสร้างฐานข้อมูลอัตโนมัติ (Database Initialization)
// ============================================================================

/**
 * กดรันฟังก์ชันนี้ 1 ครั้ง เพื่อสร้างทั้ง 5 แผ่นงาน พร้อมหัวคอลัมน์และค่าตั้งต้น
 * ปลอดภัย: ไม่ลบข้อมูลเดิมหากแผ่นงานมีข้อมูลอยู่แล้ว
 */
function initializeSheets() {
  try {
    const ss = getSpreadsheet();

    // 1. แผ่นงาน name
    ensureSheetWithHeaders(ss, SHEETS.NAME, [
      'name', 'status', 'position', 'team', 'phone'
    ]);

    // 2. แผ่นงาน data_check (13 คอลัมน์)
    ensureSheetWithHeaders(ss, SHEETS.DATA_CHECK, [
      'timestamp', 'name', 'check_type', 'shift',
      'latitude', 'longitude', 'distance_m', 'status',
      'image_url', 'work_duration', 'note_checklist',
      'device_id', 'audit_flag'
    ]);

    // 3. แผ่นงาน data_list (Key-Value)
    let listSheet = ss.getSheetByName(SHEETS.DATA_LIST);
    if (!listSheet) {
      listSheet = ss.insertSheet(SHEETS.DATA_LIST);
    }
    if (listSheet.getLastRow() === 0) {
      const defaultSettings = [
        ['MAX_DISTANCE', 100, 'ระยะรัศมีสูงสุดที่อนุญาต (เมตร)'],
        ['TARGET_COORDS', '14.510033, 99.915932', 'พิกัดเป้าหมาย อบต.พลับพลาไชย (Lat, Lng)'],
        ['MAX_GPS_ACCURACY', 100, 'ค่าความคลาดเคลื่อน GPS สูงสุดที่ยอมรับได้ (เมตร)'],
        ['ADMIN_PIN', '123456', 'รหัส PIN สำหรับเข้า Dashboard และ Admin Panel'],
        ['SHIFTS_JSON', JSON.stringify([
          { name: 'เวรเช้า', start: '08:30', end: '16:30', overnight: false },
          { name: 'เวรดึก', start: '16:30', end: '08:30', overnight: true },
          { name: 'เวร 24 ชม.', start: '08:30', end: '08:30', overnight: true }
        ]), 'กำหนดกะการทำงาน (รูปแบบ JSON)'],
        ['LATE_GRACE_MINUTES', 15, 'ระยะเวลาผ่อนผันการมาสาย (นาที)'],
        ['FORGOT_CHECKOUT_HOURS', 10, 'จำนวนชั่วโมงแจ้งเตือนลืมลงเวลาออก (ชม.)'],
        ['IMAGE_RETENTION_DAYS', 180, 'จำนวนวันเก็บภาพถ่ายบน Drive ก่อนลบอัตโนมัติ'],
        ['COOLDOWN_MINUTES', 5, 'ระยะเวลากันกดลงเวลาซ้ำ (นาที)'],
        ['AGENCY_NAME', 'หน่วยกู้ชีพ อบต.พลับพลาไชย', 'ชื่อหน่วยงานที่แสดงในระบบและรายงาน']
      ];
      listSheet.getRange(1, 1, defaultSettings.length, 3).setValues(defaultSettings);
    }

    // 4. แผ่นงาน leave_requests
    ensureSheetWithHeaders(ss, SHEETS.LEAVE_REQUESTS, [
      'request_id', 'created_at', 'leave_date', 'name',
      'leave_type', 'substitute_name', 'reason', 'status'
    ]);

    // 5. แผ่นงาน audit_log
    ensureSheetWithHeaders(ss, SHEETS.AUDIT_LOG, [
      'timestamp', 'admin_name', 'action', 'target_user', 'details', 'reason'
    ]);

    Logger.log('✅ ตรวจสอบและเตรียมโครงสร้าง Google Sheets ทั้ง 5 แผ่นงานเรียบร้อยแล้ว');
  } catch (error) {
    Logger.log('❌ initializeSheets Error: ' + error.message);
    throw error;
  }
}

/**
 * ฟังก์ชันช่วยสร้างแผ่นงานและใส่หัวคอลัมน์หากยังไม่มี
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} sheetName
 * @param {string[]} headers
 */
function ensureSheetWithHeaders(ss, sheetName, headers) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  if (sheet.getLastRow() === 0) {
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#e8f0fe');
    sheet.setFrozenRows(1);
  }
}

// ============================================================================
// 3. ระบบ Routing หน้าเว็บ (Web App Router)
// ============================================================================

/**
 * จุดเข้าหลักของ Web App รองรับ Routing หลายหน้าผ่านพารามิเตอร์ ?page=...
 * รองรับ: form (ค่าเริ่มต้น), dashboard, admin, report
 * @param {Object} e Event Object จาก Google Apps Script
 */
function doGet(e) {
  try {
    const pageParam = (e && e.parameter && e.parameter.page)
      ? String(e.parameter.page).toLowerCase().trim()
      : 'form';

    const pageMap = {
      form: { file: 'form', title: 'ระบบลงเวลาปฏิบัติงานออนไลน์ | หน่วยกู้ชีพ อบต.พลับพลาไชย' },
      dashboard: { file: 'dashboard', title: 'Dashboard ผู้บริหาร | หน่วยกู้ชีพ อบต.พลับพลาไชย' },
      admin: { file: 'admin', title: 'แผงจัดการระบบ | หน่วยกู้ชีพ อบต.พลับพลาไชย' },
      report: { file: 'report', title: 'รายงานสรุปรายเดือน | หน่วยกู้ชีพ อบต.พลับพลาไชย' }
    };

    const route = pageMap[pageParam] || pageMap.form;
    const scriptUrl = ScriptApp.getService().getUrl();

    try {
      const template = HtmlService.createTemplateFromFile(route.file);
      template.scriptUrl = scriptUrl;
      template.currentPage = pageParam;

      return template.evaluate()
        .setTitle(route.title)
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
    } catch (fileErr) {
      // กรณีเปิดหน้าที่ยังอยู่ในเฟสถัดไป (เช่น dashboard, admin, report) แสดงหน้าแจ้งสถานะอย่างสุภาพ
      const fallbackHtml = `
        <!DOCTYPE html>
        <html lang="th">
        <head>
          <meta charset="UTF-8">
          <meta name="viewport" content="width=device-width, initial-scale=1">
          <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
          <link href="https://fonts.googleapis.com/css2?family=Prompt:wght@400;600&display=swap" rel="stylesheet">
          <style>body{font-family:'Prompt',sans-serif;background:#f4f6f9;}</style>
        </head>
        <body class="d-flex align-items-center justify-content-center vh-100 p-3">
          <div class="card shadow-sm p-4 text-center" style="max-width:460px;border-radius:16px;">
            <h4 class="text-primary fw-bold mb-2">🚧 หน้านี้กำลังอยู่ระหว่างพัฒนา</h4>
            <p class="text-muted mb-3">ไม่พบไฟล์ <code>${escapeHtml(route.file)}.html</code> ในโปรเจกต์ (จะติดตั้งในเฟสถัดไป)</p>
            <a href="${scriptUrl}?page=form" target="_top" class="btn btn-primary">กลับไปหน้าลงเวลาปฏิบัติงาน</a>
          </div>
        </body>
        </html>
      `;
      return HtmlService.createHtmlOutput(fallbackHtml)
        .setTitle('กำลังพัฒนา | หน่วยกู้ชีพ อบต.พลับพลาไชย')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
  } catch (error) {
    return HtmlService.createHtmlOutput(
      '<h3>เกิดข้อผิดพลาดในการโหลดหน้าเว็บ</h3><p>' + escapeHtml(error.message) + '</p>'
    );
  }
}

/**
 * ฟังก์ชันช่วยแทรกไฟล์ HTML ย่อย (CSS/JS Partial) เข้าไปใน Template
 * @param {string} filename
 * @returns {string}
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ============================================================================
// 4. ฟังก์ชันอ่านค่าตั้งค่าและรายชื่อเจ้าหน้าที่ (Config & Staff API)
// ============================================================================

/**
 * ดึงค่าตั้งค่าระบบทั้งหมดจากชีต data_list
 * รองรับทั้งรูปแบบ Key-Value ใหม่ และตำแหน่งเดิม (B1=ระยะทาง, B2=พิกัด) เพื่อความเข้ากันได้ 100%
 * @returns {Object}
 */
function getConfigValues() {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.DATA_LIST);

    // ค่าเริ่มต้นกรณีชีตว่างหรือยังไม่ได้ตั้งค่าบางรายการ
    const config = {
      maxDistance: 100,
      targetLatitude: 14.510033,
      targetLongitude: 99.915932,
      maxGpsAccuracy: 100,
      cooldownMinutes: 5,
      lateGraceMinutes: 15,
      forgotCheckoutHours: 10,
      imageRetentionDays: 180,
      agencyName: 'หน่วยกู้ชีพ อบต.พลับพลาไชย',
      shifts: [
        { name: 'เวรเช้า', start: '08:30', end: '16:30', overnight: false },
        { name: 'เวรดึก', start: '16:30', end: '08:30', overnight: true },
        { name: 'เวร 24 ชม.', start: '08:30', end: '08:30', overnight: true }
      ]
    };

    if (!sheet || sheet.getLastRow() < 1) {
      return config;
    }

    const lastRow = sheet.getLastRow();
    const rows = sheet.getRange(1, 1, lastRow, 2).getValues();
    const map = {};

    rows.forEach((row) => {
      const key = String(row[0] || '').trim().toUpperCase();
      if (key) {
        map[key] = row[1];
      }
    });

    // รองรับทั้ง Key ใหม่ และตำแหน่งเดิม B1 / B2
    const rawDistance = map['MAX_DISTANCE'] !== undefined ? map['MAX_DISTANCE'] : rows[0][1];
    const parsedDistance = parseFloat(rawDistance);
    if (!isNaN(parsedDistance) && parsedDistance > 0) {
      config.maxDistance = parsedDistance;
    }

    const rawCoords = map['TARGET_COORDS'] !== undefined
      ? map['TARGET_COORDS']
      : (rows.length >= 2 ? rows[1][1] : '');
    if (rawCoords) {
      const parts = String(rawCoords).split(',');
      if (parts.length >= 2) {
        const lat = parseFloat(parts[0].trim());
        const lng = parseFloat(parts[1].trim());
        if (!isNaN(lat) && !isNaN(lng)) {
          config.targetLatitude = lat;
          config.targetLongitude = lng;
        }
      }
    }

    if (map['MAX_GPS_ACCURACY'] !== undefined && !isNaN(parseFloat(map['MAX_GPS_ACCURACY']))) {
      config.maxGpsAccuracy = parseFloat(map['MAX_GPS_ACCURACY']);
    }
    if (map['COOLDOWN_MINUTES'] !== undefined && !isNaN(parseFloat(map['COOLDOWN_MINUTES']))) {
      config.cooldownMinutes = parseFloat(map['COOLDOWN_MINUTES']);
    }
    if (map['LATE_GRACE_MINUTES'] !== undefined && !isNaN(parseFloat(map['LATE_GRACE_MINUTES']))) {
      config.lateGraceMinutes = parseFloat(map['LATE_GRACE_MINUTES']);
    }
    if (map['FORGOT_CHECKOUT_HOURS'] !== undefined && !isNaN(parseFloat(map['FORGOT_CHECKOUT_HOURS']))) {
      config.forgotCheckoutHours = parseFloat(map['FORGOT_CHECKOUT_HOURS']);
    }
    if (map['IMAGE_RETENTION_DAYS'] !== undefined && !isNaN(parseFloat(map['IMAGE_RETENTION_DAYS']))) {
      config.imageRetentionDays = parseFloat(map['IMAGE_RETENTION_DAYS']);
    }
    if (map['AGENCY_NAME']) {
      config.agencyName = String(map['AGENCY_NAME']).trim();
    }
    if (map['SHIFTS_JSON']) {
      try {
        const parsedShifts = JSON.parse(String(map['SHIFTS_JSON']));
        if (Array.isArray(parsedShifts) && parsedShifts.length > 0) {
          config.shifts = parsedShifts;
        }
      } catch (jsonErr) {
        Logger.log('⚠️ SHIFTS_JSON รูปแบบไม่ถูกต้อง ใช้ค่าเริ่มต้นแทน: ' + jsonErr.message);
      }
    }

    // หมายเหตุ: ไม่ส่ง ADMIN_PIN ออกไปให้ฝั่ง Client เพื่อความปลอดภัย
    return config;
  } catch (error) {
    Logger.log('❌ getConfigValues Error: ' + error.message);
    throw new Error('ไม่สามารถโหลดค่าตั้งค่าระบบได้: ' + error.message);
  }
}

/**
 * ดึงรายชื่อเจ้าหน้าที่ที่ยังใช้งานอยู่ (Active) จากชีต name
 * ดักกรณีชีตว่าง (lastRow < 2) และรองรับทั้งโครงสร้างเก่า (1 คอลัมน์) และใหม่ (5 คอลัมน์)
 * @returns {Array<Object>} รายการเจ้าหน้าที่ [{ name, position, team }]
 */
function getNames() {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.NAME);
    if (!sheet) {
      throw new Error('ไม่พบแผ่นงาน "' + SHEETS.NAME + '"');
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return [];
    }

    const numCols = Math.min(Math.max(sheet.getLastColumn(), 1), 5);
    const rows = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
    const staffList = [];

    rows.forEach((row) => {
      const name = String(row[0] || '').trim();
      if (!name) return;

      const status = numCols >= 2 ? String(row[1] || 'Active').trim().toLowerCase() : 'active';
      // อนุญาตเฉพาะสถานะ Active หรือช่องว่าง (สำหรับข้อมูลเดิมที่ยังไม่มีคอลัมน์ status)
      if (status !== '' && status !== 'active' && status !== 'ใช้งาน') {
        return;
      }

      staffList.push({
        name: name,
        position: numCols >= 3 ? String(row[2] || '').trim() : '',
        team: numCols >= 4 ? String(row[3] || '').trim() : ''
      });
    });

    return staffList;
  } catch (error) {
    Logger.log('❌ getNames Error: ' + error.message);
    throw new Error('ไม่สามารถโหลดรายชื่อเจ้าหน้าที่ได้: ' + error.message);
  }
}

/**
 * ตรวจสอบว่าชื่อที่ส่งมามีอยู่จริงในรายชื่อเจ้าหน้าที่ Active หรือไม่
 * @param {string} targetName
 * @returns {boolean}
 */
function isValidActiveStaff(targetName) {
  const cleanName = String(targetName || '').trim();
  if (!cleanName) return false;
  const staffList = getNames();
  return staffList.some((staff) => staff.name === cleanName);
}

// ============================================================================
// 5. ระบบตรวจสอบสถานะล่าสุด (Self-Service Status Check) และตรรกะเข้า-ออกงาน
// ============================================================================

/**
 * ดึงสถานะการลงเวลาล่าสุดของเจ้าหน้าที่ เพื่อแสดงบนหน้าฟอร์มและแนะนำประเภทลงเวลาอัตโนมัติ
 * @param {string} name ชื่อ-นามสกุลเจ้าหน้าที่
 * @returns {Object} ข้อมูลสถานะล่าสุด
 */
function getUserLatestStatus(name) {
  try {
    const cleanName = String(name || '').trim();
    if (!cleanName) {
      return {
        hasRecord: false,
        isCheckedIn: false,
        suggestedType: 'เข้างาน',
        statusText: 'กรุณาเลือกรายชื่อเจ้าหน้าที่'
      };
    }

    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.DATA_CHECK);
    if (!sheet || sheet.getLastRow() < 2) {
      return {
        hasRecord: false,
        isCheckedIn: false,
        suggestedType: 'เข้างาน',
        statusText: 'ยังไม่มีประวัติการลงเวลา — แนะนำให้ลงเวลา "เข้างาน"'
      };
    }

    const lastRow = sheet.getLastRow();
    const numCols = Math.min(sheet.getLastColumn(), 13);
    const data = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();

    // วนหาจากแถวล่างสุดขึ้นบน: แยกเก็บทั้งรายการล่าสุดทุกประเภท และรายการเข้า-ออกงานล่าสุด
    // เพื่อไม่ให้การออกเหตุ ("ปฏิบัติงานนอกสถานที่") ระหว่างเวรมาบดบังสถานะ "เข้างาน" ที่รอลงเวลาออก
    let latestAnyRecord = null;
    let latestShiftRecord = null;
    for (let i = data.length - 1; i >= 0; i--) {
      if (String(data[i][1] || '').trim() === cleanName) {
        const rec = {
          timestamp: new Date(data[i][0]),
          name: String(data[i][1]).trim(),
          checkType: String(data[i][2] || '').trim(),
          shift: numCols >= 4 ? String(data[i][3] || '').trim() : ''
        };
        if (isNaN(rec.timestamp.getTime())) continue;
        if (!latestAnyRecord) latestAnyRecord = rec;
        if (!latestShiftRecord && (rec.checkType === 'เข้างาน' || rec.checkType === 'ออกงาน')) {
          latestShiftRecord = rec;
        }
        if (latestAnyRecord && latestShiftRecord) break;
      }
    }

    const latestRecord = latestShiftRecord || latestAnyRecord;
    if (!latestRecord || isNaN(latestRecord.timestamp.getTime())) {
      return {
        hasRecord: false,
        isCheckedIn: false,
        suggestedType: 'เข้างาน',
        statusText: 'ยังไม่พบประวัติการลงเวลา — แนะนำให้ลงเวลา "เข้างาน"'
      };
    }

    const now = new Date();
    const hoursDiff = (now.getTime() - latestRecord.timestamp.getTime()) / (1000 * 60 * 60);
    const formattedTime = Utilities.formatDate(latestRecord.timestamp, TIMEZONE, 'HH:mm น.');
    const formattedDate = formatThaiShortDate(latestRecord.timestamp);
    // เวร 24 ชม. ขยายกรอบการออกงานเป็น 30 ชม. เพื่อรองรับเวลาส่งมอบเวร
    const maxOpenHours = (latestRecord.shift && latestRecord.shift.indexOf('24') !== -1) ? 30 : 24;

    // กรณีสถานะล่าสุดเป็น "เข้างาน" และยังไม่เกินกรอบเวลาของกะ
    if (latestRecord.checkType === 'เข้างาน' && hoursDiff <= maxOpenHours) {
      const elapsed = calculateWorkTime(latestRecord.timestamp, now);
      return {
        hasRecord: true,
        isCheckedIn: true,
        lastCheckType: latestRecord.checkType,
        lastShift: latestRecord.shift || '',
        lastTimestampIso: latestRecord.timestamp.toISOString(),
        lastTimeDisplay: formattedTime,
        lastDateDisplay: formattedDate,
        elapsedDisplay: `${elapsed.hours} ชม. ${elapsed.minutes} นาที`,
        suggestedType: 'ออกงาน',
        statusText: `เข้างาน (${latestRecord.shift || 'ปกติ'}) เมื่อ ${formattedDate} เวลา ${formattedTime} (ผ่านไป ${elapsed.hours} ชม. ${elapsed.minutes} นาที)`
      };
    }

    // กรณีเข้างานค้างเกินกรอบเวลาของกะ
    if (latestRecord.checkType === 'เข้างาน' && hoursDiff > maxOpenHours) {
      return {
        hasRecord: true,
        isCheckedIn: false,
        expiredOpenCheckIn: true,
        lastCheckType: latestRecord.checkType,
        lastShift: latestRecord.shift || '',
        lastTimeDisplay: formattedTime,
        lastDateDisplay: formattedDate,
        suggestedType: 'เข้างาน',
        statusText: `พบการเข้างานค้างตั้งแต่ ${formattedDate} เวลา ${formattedTime} (เกิน ${maxOpenHours} ชม.) — กรุณาลงเวลา "เข้างาน" ใหม่`
      };
    }

    // กรณีสถานะล่าสุดเป็น "ออกงาน" หรือ "ปฏิบัติงานนอกสถานที่"
    return {
      hasRecord: true,
      isCheckedIn: false,
      lastCheckType: latestRecord.checkType,
      lastShift: latestRecord.shift || '',
      lastTimeDisplay: formattedTime,
      lastDateDisplay: formattedDate,
      suggestedType: 'เข้างาน',
      statusText: `ลงเวลา "${latestRecord.checkType}" ล่าสุดเมื่อ ${formattedDate} เวลา ${formattedTime}`
    };
  } catch (error) {
    Logger.log('❌ getUserLatestStatus Error: ' + error.message);
    return {
      hasRecord: false,
      isCheckedIn: false,
      suggestedType: 'เข้างาน',
      statusText: 'ไม่สามารถตรวจสอบสถานะล่าสุดได้ชั่วคราว'
    };
  }
}

/**
 * ตรวจสอบความถูกต้องของประวัติเข้า-ออกงานฝั่ง Server (ป้องกันเข้างานซ้ำ / ออกงานซ้ำ / Cooldown)
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string} name
 * @param {string} checkType
 * @param {number} cooldownMinutes
 * @returns {Object} { valid, message, checkInRecord }
 */
function validateAttendanceSequence(sheet, name, checkType, cooldownMinutes) {
  const lastRow = sheet.getLastRow();
  const now = new Date();

  // แยกหาทั้งรายการล่าสุดทุกประเภท (สำหรับ Cooldown) และรายการเข้า-ออกงานล่าสุด (สำหรับจับคู่เวร)
  let latestAnyRow = null;
  let latestShiftRow = null;
  if (lastRow >= 2) {
    const colsToRead = Math.min(Math.max(sheet.getLastColumn(), 3), 4);
    const data = sheet.getRange(2, 1, lastRow - 1, colsToRead).getValues();
    for (let i = data.length - 1; i >= 0; i--) {
      if (String(data[i][1] || '').trim() === name) {
        const ts = new Date(data[i][0]);
        if (!isNaN(ts.getTime())) {
          const rec = {
            timestamp: ts,
            checkType: String(data[i][2] || '').trim(),
            shift: colsToRead >= 4 ? String(data[i][3] || '').trim() : ''
          };
          if (!latestAnyRow) latestAnyRow = rec;
          if (!latestShiftRow && (rec.checkType === 'เข้างาน' || rec.checkType === 'ออกงาน')) {
            latestShiftRow = rec;
          }
          if (latestAnyRow && latestShiftRow) break;
        }
      }
    }
  }

  // ตรวจสอบ Cooldown ป้องกันการกดซ้ำรัวๆ
  if (latestAnyRow && latestAnyRow.checkType === checkType) {
    const minsDiff = (now.getTime() - latestAnyRow.timestamp.getTime()) / (1000 * 60);
    if (minsDiff < cooldownMinutes) {
      const waitMins = Math.ceil(cooldownMinutes - minsDiff);
      return {
        valid: false,
        message: `คุณเพิ่งลงเวลา "${checkType}" ไปเมื่อสักครู่ กรุณารออย่างน้อย ${waitMins} นาที`
      };
    }
  }

  const latestRow = latestShiftRow;
  const maxOpenHours = (latestRow && latestRow.shift && latestRow.shift.indexOf('24') !== -1) ? 30 : 24;

  if (checkType === 'เข้างาน') {
    // ห้ามกดเข้างานซ้ำหากยังไม่ได้ออกงาน (ภายในกรอบเวลาของกะ)
    if (latestRow && latestRow.checkType === 'เข้างาน') {
      const hoursDiff = (now.getTime() - latestRow.timestamp.getTime()) / (1000 * 60 * 60);
      if (hoursDiff <= maxOpenHours) {
        const prevTime = Utilities.formatDate(latestRow.timestamp, TIMEZONE, 'HH:mm น.');
        return {
          valid: false,
          message: `ไม่สามารถเข้างานซ้ำได้ เนื่องจากคุณได้ลงเวลาเข้างานไว้แล้วเมื่อ ${prevTime} (กรุณาลงเวลา "ออกงาน" ก่อน)`
        };
      }
    }
    return { valid: true, checkInRecord: null };
  }

  if (checkType === 'ออกงาน') {
    if (!latestRow) {
      return {
        valid: false,
        message: 'ไม่พบประวัติการลงเวลาเข้างาน กรุณาลงเวลา "เข้างาน" ก่อน'
      };
    }
    if (latestRow.checkType === 'ออกงาน') {
      const prevOutTime = Utilities.formatDate(latestRow.timestamp, TIMEZONE, 'HH:mm น.');
      return {
        valid: false,
        message: `ไม่สามารถออกงานซ้ำได้ เนื่องจากคุณได้ลงเวลาออกงานไปแล้วเมื่อ ${prevOutTime}`
      };
    }
    if (latestRow.checkType !== 'เข้างาน') {
      return {
        valid: false,
        message: 'ไม่พบรายการเข้างานล่าสุดที่รอลงเวลาออก กรุณาลงเวลา "เข้างาน" ก่อน'
      };
    }

    const hoursDiff = (now.getTime() - latestRow.timestamp.getTime()) / (1000 * 60 * 60);
    if (hoursDiff > maxOpenHours) {
      return {
        valid: false,
        message: `ประวัติการเข้างานล่าสุดเกิน ${maxOpenHours} ชั่วโมงแล้ว ไม่สามารถลงเวลาออกงานย้อนหลังได้ กรุณาแจ้งผู้บริหารแก้ไขเวลา`
      };
    }

    return {
      valid: true,
      checkInRecord: {
        timestamp: latestRow.timestamp,
        shift: latestRow.shift || '',
        checkInTimeDisplay: Utilities.formatDate(latestRow.timestamp, TIMEZONE, 'HH:mm:ss')
      }
    };
  }

  // กรณี "ปฏิบัติงานนอกสถานที่" อนุญาตให้บันทึกได้แม้กำลังอยู่ในเวร (บันทึกภารกิจออกเหตุได้ไม่ขัดขวางเวรหลัก)
  return { valid: true, checkInRecord: null };
}

/**
 * ตรวจสอบ Device Fingerprint ว่ามีชื่ออื่นใช้เครื่องเดียวกันลงเวลาภายใน 30 นาทีล่าสุดหรือไม่
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string} currentName
 * @param {string} deviceId
 * @returns {string} ข้อความ Flag (ว่างหากปกติ)
 */
function checkDeviceOverlap(sheet, currentName, deviceId) {
  if (!deviceId || sheet.getLastRow() < 2) return '';

  const lastRow = sheet.getLastRow();
  const numCols = sheet.getLastColumn();
  if (numCols < 12) return ''; // ยังไม่มีคอลัมน์ device_id

  // ตรวจสอบย้อนหลังสูงสุด 50 แถวล่าสุดเพื่อประสิทธิภาพสูงสุด
  const startRow = Math.max(2, lastRow - 49);
  const rowCount = lastRow - startRow + 1;
  const rows = sheet.getRange(startRow, 1, rowCount, 12).getValues();

  const nowMs = Date.now();
  const windowMs = 30 * 60 * 1000; // 30 นาที
  const matchedUsers = new Set();

  for (let i = rows.length - 1; i >= 0; i--) {
    const rowTime = new Date(rows[i][0]);
    if (isNaN(rowTime.getTime())) continue;
    if (nowMs - rowTime.getTime() > windowMs) continue;

    const rowName = String(rows[i][1] || '').trim();
    const rowDeviceId = String(rows[i][11] || '').trim();

    if (rowDeviceId === deviceId && rowName && rowName !== currentName) {
      matchedUsers.add(rowName);
    }
  }

  if (matchedUsers.size > 0) {
    return '🚩 ใช้เครื่องเดียวกับ: ' + Array.from(matchedUsers).join(', ');
  }
  return '';
}

// ============================================================================
// 6. ฟังก์ชันหลักในการบันทึกเวลา (Atomic Validation + Upload + Save)
// ============================================================================

/**
 * บันทึกการลงเวลาปฏิบัติงานแบบครบวงจรภายใน LockService
 * ข้อดี: ตรวจสอบสิทธิ์/GPS/เงื่อนไขทั้งหมดให้ผ่านก่อน จึงค่อยอัปโหลดภาพขึ้น Drive (ไม่มีภาพค้างขยะ)
 * @param {Object} payload { name, checkType, shift, latitude, longitude, accuracy, imageBase64, deviceId, note }
 * @returns {Object} ผลลัพธ์การบันทึก
 */
function saveAttendance(payload) {
  const lock = LockService.getScriptLock();
  let lockAcquired = false;

  try {
    // 1. ขอ Lock ป้องกันข้อมูลทับกันเมื่อมีคนกดพร้อมกัน (รอสูงสุด 15 วินาที)
    lock.waitLock(15000);
    lockAcquired = true;

    // 2. ตรวจสอบข้อมูลนำเข้าเบื้องต้น
    if (!payload) {
      throw new Error('ไม่พบข้อมูลที่ส่งมา');
    }

    const name = String(payload.name || '').trim();
    const checkType = String(payload.checkType || '').trim();
    let shift = String(payload.shift || 'ปกติ').trim();
    const latitude = parseFloat(payload.latitude);
    const longitude = parseFloat(payload.longitude);
    const accuracy = payload.accuracy !== undefined ? parseFloat(payload.accuracy) : null;
    const imageBase64 = String(payload.imageBase64 || '').trim();
    const deviceId = String(payload.deviceId || 'unknown').trim().substring(0, 64);
    const missionLocation = String(payload.missionLocation || '').trim();
    const note = String(payload.note || '').trim();
    const checklist = payload.checklist || null;

    if (!name) throw new Error('กรุณาเลือกชื่อ-นามสกุล');
    if (!['เข้างาน', 'ออกงาน', 'ปฏิบัติงานนอกสถานที่'].includes(checkType)) {
      throw new Error('ประเภทการลงเวลาไม่ถูกต้อง');
    }
    if (isNaN(latitude) || isNaN(longitude)) {
      throw new Error('พิกัด GPS ไม่ถูกต้อง กรุณาดึงพิกัดใหม่');
    }
    if (!imageBase64) {
      throw new Error('กรุณาถ่ายภาพหลักฐานก่อนบันทึก');
    }

    const isOffSite = (checkType === 'ปฏิบัติงานนอกสถานที่');
    if (isOffSite && !missionLocation) {
      throw new Error('กรณีปฏิบัติงานนอกสถานที่/ออกเหตุ กรุณาระบุชื่อสถานที่หรือภารกิจ');
    }

    // 3. ตรวจสอบว่ารายชื่อมีอยู่ในฐานข้อมูลจริงและสถานะ Active
    if (!isValidActiveStaff(name)) {
      throw new Error('ไม่พบรายชื่อ "' + name + '" ในระบบ หรือสถานะถูกปิดใช้งาน');
    }

    // 4. โหลดค่าตั้งค่าและคำนวณระยะห่าง GPS ฝั่ง Server (Haversine)
    const config = getConfigValues();
    const distanceMeters = calculateDistanceMeters(
      latitude,
      longitude,
      config.targetLatitude,
      config.targetLongitude
    );
    const roundedDistance = Math.round(distanceMeters * 100) / 100;

    // บังคับตรวจรัศมี GPS ฝั่ง Server (ยกเว้นโหมดปฏิบัติงานนอกสถานที่)
    if (!isOffSite && distanceMeters > config.maxDistance) {
      throw new Error(
        `คุณอยู่นอกพื้นที่ที่อนุญาต (ห่าง ${roundedDistance.toFixed(2)} เมตร / กำหนดไม่เกิน ${config.maxDistance} เมตร)`
      );
    }

    // 5. เตรียมแผ่นงาน data_check และตรวจสอบลำดับการเข้า-ออกงาน
    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.DATA_CHECK);
    if (!sheet) {
      initializeSheets();
      sheet = ss.getSheetByName(SHEETS.DATA_CHECK);
    }

    const validation = validateAttendanceSequence(sheet, name, checkType, config.cooldownMinutes);
    if (!validation.valid) {
      throw new Error(validation.message);
    }

    // 6. คำนวณระยะเวลาทำงานและสถานะกะ (ตรงเวลา / มาสาย / ล่วงเวลา)
    const now = new Date();
    const timeString = Utilities.formatDate(now, TIMEZONE, 'HH:mm:ss');
    let workTimeInfo = null;
    let workTimeDisplay = '';
    let checkInTimeDisplay = '';

    if (checkType === 'ออกงาน' && validation.checkInRecord) {
      checkInTimeDisplay = validation.checkInRecord.checkInTimeDisplay;
      workTimeInfo = calculateWorkTime(validation.checkInRecord.timestamp, now);
      workTimeDisplay = workTimeInfo.display;
      // ใช้กะเดียวกับตอนเข้างานเพื่อคำนวณล่วงเวลา (OT) ให้แม่นยำ
      if (validation.checkInRecord.shift && validation.checkInRecord.shift !== 'ปกติ') {
        shift = validation.checkInRecord.shift;
      }
    }

    const statusLabel = evaluateShiftStatus(
      checkType,
      shift,
      now,
      validation.checkInRecord ? validation.checkInRecord.timestamp : null,
      config
    );

    // 7. สรุปผลเช็กลิสต์รถกู้ชีพและหมายเหตุ
    const checklistSummary = formatVehicleChecklistSummary(checklist);
    const noteParts = [];
    if (isOffSite && missionLocation) {
      noteParts.push(`ภารกิจ/สถานที่: ${missionLocation}`);
    }
    if (checklistSummary) {
      noteParts.push(`เช็กรถ: ${checklistSummary}`);
    }
    if (note) {
      noteParts.push(`หมายเหตุ: ${note}`);
    }
    if (accuracy !== null && !isNaN(accuracy)) {
      noteParts.push(`GPS ±${Math.round(accuracy)}ม.`);
    }
    const combinedNoteColumn = noteParts.join(' | ');

    // 8. ตรวจสอบ Device Fingerprint ซ้ำซ้อน
    const auditFlag = checkDeviceOverlap(sheet, name, deviceId);

    // 9. ผ่านเงื่อนไขทั้งหมดแล้ว -> อัปโหลดภาพขึ้น Google Drive (JPEG + โฟลเดอร์ ปี/เดือน อัตโนมัติ)
    const uploadResult = uploadImageToMonthlyFolder(imageBase64, name, checkType, now);
    const imageUrl = uploadResult.imageUrl;

    // 10. บันทึกข้อมูลลงชีต data_check (13 คอลัมน์)
    const rowData = [
      now,                 // A: timestamp
      name,                // B: name
      checkType,           // C: check_type
      shift,               // D: shift
      latitude,            // E: latitude
      longitude,           // F: longitude
      roundedDistance,     // G: distance_m
      statusLabel,         // H: status
      imageUrl,            // I: image_url
      workTimeDisplay,     // J: work_duration
      combinedNoteColumn,  // K: note_checklist
      deviceId,            // L: device_id
      auditFlag            // M: audit_flag
    ];

    sheet.appendRow(rowData);
    SpreadsheetApp.flush();

    // 11. ส่งแจ้งเตือน Telegram แบบส่งรูปภาพ (sendPhoto + Fallback ข้อความ HTML)
    const telegramNote = [
      isOffSite && missionLocation ? `สถานที่/ภารกิจ: ${missionLocation}` : '',
      note
    ].filter(Boolean).join(' | ');

    try {
      sendTelegramNotification({
        name: name,
        type: checkType,
        shift: shift,
        statusLabel: statusLabel,
        time: timeString,
        dateDisplay: formatThaiFullDate(now),
        lat: latitude,
        lng: longitude,
        distance: roundedDistance,
        imageUrl: imageUrl,
        photoBlob: uploadResult.blob,
        workTime: workTimeDisplay,
        note: telegramNote,
        checklistSummary: checklistSummary,
        auditFlag: auditFlag
      });
    } catch (tgErr) {
      Logger.log('⚠️ Telegram Notification Error: ' + tgErr.message);
    }

    return {
      success: true,
      message: isOffSite
        ? 'บันทึกปฏิบัติงานนอกสถานที่เรียบร้อย'
        : (checkType === 'เข้างาน' ? 'บันทึกเข้างานเรียบร้อย' : 'บันทึกออกงานเรียบร้อย'),
      checkType: checkType,
      shift: shift,
      statusLabel: statusLabel,
      name: name,
      timestamp: timeString,
      dateDisplay: formatThaiFullDate(now),
      distance: roundedDistance,
      checkInTime: checkInTimeDisplay,
      workTime: workTimeDisplay,
      missionLocation: missionLocation,
      checklistSummary: checklistSummary,
      imageUrl: imageUrl,
      auditFlag: auditFlag
    };
  } catch (error) {
    Logger.log('❌ saveAttendance Error: ' + error.message);
    throw new Error(error.message || 'ไม่สามารถบันทึกข้อมูลได้');
  } finally {
    if (lockAcquired) {
      try {
        lock.releaseLock();
      } catch (releaseErr) {
        Logger.log('⚠️ Lock release warning: ' + releaseErr.message);
      }
    }
  }
}

// ============================================================================
// 7. การจัดการไฟล์ภาพบน Google Drive (Auto Year/Month Folder + JPEG)
// ============================================================================

/**
 * อัปโหลดภาพ JPEG ขึ้น Google Drive โดยแยกโฟลเดอร์ตามปี พ.ศ. และเดือนอัตโนมัติ
 * ตัวอย่างโครงสร้าง: RootFolder / 2569 / 12-ธันวาคม / 25691215_083015_เข้างาน_สมชาย.jpg
 * @param {string} base64Input Data URL หรือ Base64 string
 * @param {string} staffName
 * @param {string} checkType
 * @param {Date} dateObj
 * @returns {string} ลิงก์รูปภาพบน Google Drive
 */
function uploadImageToMonthlyFolder(base64Input, staffName, checkType, dateObj) {
  try {
    const cfg = getSecretConfig();
    if (!cfg.DRIVE_FOLDER_ID || cfg.DRIVE_FOLDER_ID === 'YOUR_DRIVE_FOLDER_ID_HERE') {
      throw new Error('ยังไม่ได้ตั้งค่า DRIVE_FOLDER_ID กรุณาตั้งค่าใน Code.gs หรือ Script Properties');
    }

    // ตัด prefix data:image/...;base64, ออกหากมี
    const cleanBase64 = base64Input.indexOf(',') !== -1
      ? base64Input.split(',')[1]
      : base64Input;

    const rootFolder = DriveApp.getFolderById(cfg.DRIVE_FOLDER_ID);
    const targetFolder = getOrCreateMonthlyFolder(rootFolder, dateObj);

    const buddhistYear = dateObj.getFullYear() + 543;
    const dateStamp = Utilities.formatDate(dateObj, TIMEZONE, 'MMdd_HHmmss');
    const safeName = String(staffName || 'unknown').replace(/[^\u0E00-\u0E7Fa-zA-Z0-9_-]/g, '_');
    const fileName = `${buddhistYear}${dateStamp}_${checkType}_${safeName}.jpg`;

    const bytes = Utilities.base64Decode(cleanBase64);
    const blob = Utilities.newBlob(bytes, MimeType.JPEG, fileName);
    const file = targetFolder.createFile(blob);

    // ตั้งสิทธิ์ให้เปิดดูผ่านลิงก์ได้ (สำหรับ Dashboard และ Telegram)
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    return {
      imageUrl: `https://drive.google.com/uc?id=${file.getId()}`,
      fileId: file.getId(),
      fileName: fileName,
      blob: blob
    };
  } catch (error) {
    Logger.log('❌ uploadImageToMonthlyFolder Error: ' + error.message);
    throw new Error('ไม่สามารถอัปโหลดรูปภาพไปยัง Google Drive ได้: ' + error.message);
  }
}

/**
 * ค้นหาหรือสร้างโฟลเดอร์ย่อยตามปี พ.ศ. และเดือน เช่น "2569" -> "12-ธันวาคม"
 * @param {GoogleAppsScript.Drive.Folder} rootFolder
 * @param {Date} dateObj
 * @returns {GoogleAppsScript.Drive.Folder}
 */
function getOrCreateMonthlyFolder(rootFolder, dateObj) {
  const buddhistYear = String(dateObj.getFullYear() + 543);
  const monthIdx = dateObj.getMonth();
  const monthNum = String(monthIdx + 1).padStart(2, '0');
  const monthFolderName = `${monthNum}-${THAI_MONTHS[monthIdx]}`;

  const yearFolder = getOrCreateSubFolder(rootFolder, buddhistYear);
  return getOrCreateSubFolder(yearFolder, monthFolderName);
}

/**
 * ฟังก์ชันช่วยหาโฟลเดอร์ย่อยตามชื่อ ถ้าไม่มีให้สร้างใหม่
 * @param {GoogleAppsScript.Drive.Folder} parentFolder
 * @param {string} folderName
 * @returns {GoogleAppsScript.Drive.Folder}
 */
function getOrCreateSubFolder(parentFolder, folderName) {
  const folders = parentFolder.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  }
  return parentFolder.createFolder(folderName);
}

// ============================================================================
// 8. ระบบแจ้งเตือนอัจฉริยะผ่าน Telegram (เฟส 2: sendPhoto + Fallback + HTML)
// ============================================================================

/**
 * ตรวจสอบว่าตั้งค่า Telegram Bot Token และ Chat ID ครบถ้วนหรือไม่
 * @returns {Object|null} คืนค่า { token, chatId } หรือ null หากยังไม่ได้ตั้งค่า
 */
function getValidTelegramConfig() {
  const cfg = getSecretConfig();
  if (!cfg.TELEGRAM_BOT_TOKEN || cfg.TELEGRAM_BOT_TOKEN === 'YOUR_TELEGRAM_BOT_TOKEN_HERE' ||
      !cfg.TELEGRAM_CHAT_ID || cfg.TELEGRAM_CHAT_ID === 'YOUR_TELEGRAM_CHAT_ID_HERE') {
    Logger.log('ℹ️ ข้ามการส่ง Telegram เนื่องจากยังไม่ได้ตั้งค่า Token หรือ Chat ID');
    return null;
  }
  return {
    token: cfg.TELEGRAM_BOT_TOKEN,
    chatId: cfg.TELEGRAM_CHAT_ID
  };
}

/**
 * ส่งแจ้งเตือนรายบุคคลเข้ากลุ่ม Telegram ด้วยรูปภาพที่มีลายน้ำโดยตรง (sendPhoto)
 * พร้อม Fallback ส่งข้อความ HTML อัตโนมัติหากการส่งรูปภาพมีปัญหา
 * @param {Object} info ข้อมูลการลงเวลาและ photoBlob
 */
function sendTelegramNotification(info) {
  const tg = getValidTelegramConfig();
  if (!tg) return;

  let icon = '🟢';
  if (info.type === 'ออกงาน') icon = '🔴';
  else if (info.type === 'ปฏิบัติงานนอกสถานที่') icon = '🚑';

  const mapsUrl = `https://maps.google.com/?q=${info.lat},${info.lng}`;
  const safeName = escapeHtml(info.name);
  const safeType = escapeHtml(info.type);
  const safeShift = escapeHtml(info.shift || 'ปกติ');

  let caption = `${icon} <b>แจ้งเตือนการ${safeType}</b>\n`;
  caption += `👤 <b>ชื่อ:</b> ${safeName}\n`;
  caption += `🗓️ <b>กะ/เวร:</b> ${safeShift}`;
  if (info.statusLabel) {
    if (info.statusLabel.indexOf('สาย') !== -1) {
      caption += ` (⚠️ <b>${escapeHtml(info.statusLabel)}</b>)`;
    } else if (info.statusLabel.indexOf('ล่วงเวลา') !== -1) {
      caption += ` (⭐ <b>${escapeHtml(info.statusLabel)}</b>)`;
    } else if (info.statusLabel === 'ตรงเวลา' || info.statusLabel.indexOf('ครบเวร') !== -1) {
      caption += ` (✅ ${escapeHtml(info.statusLabel)})`;
    } else if (info.statusLabel === 'ออกก่อนเวลา') {
      caption += ` (⚠️ ${escapeHtml(info.statusLabel)})`;
    }
  }
  caption += `\n`;
  caption += `📅 <b>วันที่:</b> ${escapeHtml(info.dateDisplay)}\n`;
  caption += `🕒 <b>เวลา:</b> <b>${escapeHtml(info.time)} น.</b>\n`;
  caption += `📍 <b>พิกัด:</b> ห่าง ${Number(info.distance || 0).toFixed(2)} ม. — <a href="${mapsUrl}">เปิดดู Google Maps</a>\n`;

  if (info.workTime) {
    caption += `⏱️ <b>ระยะเวลาปฏิบัติงาน:</b> <b>${escapeHtml(info.workTime)}</b>\n`;
  }
  if (info.checklistSummary) {
    caption += `🚑 <b>เช็กรถ/อุปกรณ์:</b> ${escapeHtml(info.checklistSummary)}\n`;
  }
  if (info.note) {
    caption += `📝 <b>หมายเหตุ/ภารกิจ:</b> ${escapeHtml(info.note)}\n`;
  }
  if (info.auditFlag) {
    caption += `🚨 <b>แจ้งเตือนระบบ:</b> ${escapeHtml(info.auditFlag)}\n`;
  }
  if (info.imageUrl) {
    caption += `🔗 <a href="${info.imageUrl}">เปิดดูภาพต้นฉบับบน Drive</a>`;
  }

  // Telegram จำกัดความยาว caption ของ sendPhoto ไม่เกิน 1,024 ตัวอักษร
  let photoSent = false;
  if (info.photoBlob) {
    if (caption.length <= 1000) {
      photoSent = sendTelegramPhoto(info.photoBlob, caption);
    } else {
      // กรณีแคปชันยาวเกิน 1,000 ตัวอักษร ส่งรูปพร้อมหัวข้อสั้น แล้วส่งข้อความเต็มตามหลัง
      const shortCaption = `${icon} <b>${safeType}: ${safeName}</b> (${escapeHtml(info.time)} น.)`;
      photoSent = sendTelegramPhoto(info.photoBlob, shortCaption);
      if (photoSent) {
        sendTelegramHtmlMessage(caption);
        return;
      }
    }
  }

  // Fallback: หากส่งรูปไม่สำเร็จหรือไม่มี Blob ให้ส่งเป็นข้อความ HTML ปกติ
  if (!photoSent) {
    Logger.log('⚠️ sendPhoto ไม่สำเร็จ สลับไปใช้ Fallback sendMessage (HTML)');
    sendTelegramHtmlMessage(caption);
  }
}

/**
 * ส่งไฟล์รูปภาพ (Blob) ไปยัง Telegram Bot API ผ่าน multipart/form-data (/sendPhoto)
 * @param {GoogleAppsScript.Base.Blob} photoBlob
 * @param {string} captionHtml แคปชันรูปแบบ HTML (ไม่เกิน 1,024 ตัวอักษร)
 * @returns {boolean} true หากส่งสำเร็จ
 */
function sendTelegramPhoto(photoBlob, captionHtml) {
  try {
    const tg = getValidTelegramConfig();
    if (!tg || !photoBlob) return false;

    const payload = {
      chat_id: String(tg.chatId),
      caption: captionHtml,
      parse_mode: 'HTML',
      photo: photoBlob
    };

    const options = {
      method: 'post',
      payload: payload,
      muteHttpExceptions: true
    };

    const response = UrlFetchApp.fetch(
      'https://api.telegram.org/bot' + tg.token + '/sendPhoto',
      options
    );
    const code = response.getResponseCode();
    if (code === 200) {
      return true;
    }

    Logger.log(`⚠️ Telegram sendPhoto Error (${code}): ${response.getContentText()}`);
    return false;
  } catch (error) {
    Logger.log('❌ sendTelegramPhoto Exception: ' + error.message);
    return false;
  }
}

/**
 * ส่งข้อความรูปแบบ HTML ไปยัง Telegram Bot API (แบ่งส่งอัตโนมัติหากข้อความยาวเกิน 3,900 ตัวอักษร)
 * @param {string} htmlMessage
 * @param {boolean} disablePreview ปิดตัวอย่างลิงก์ (ค่าเริ่มต้น true สำหรับรายงาน)
 * @returns {boolean}
 */
function sendTelegramHtmlMessage(htmlMessage, disablePreview) {
  try {
    const tg = getValidTelegramConfig();
    if (!tg) return false;

    const maxLen = 3900;
    const chunks = splitMessageByLines(String(htmlMessage || ''), maxLen);
    let allSuccess = true;

    chunks.forEach((chunk) => {
      const payload = {
        chat_id: String(tg.chatId),
        text: chunk,
        parse_mode: 'HTML',
        disable_web_page_preview: disablePreview === undefined ? true : Boolean(disablePreview)
      };

      const options = {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      };

      const response = UrlFetchApp.fetch(
        'https://api.telegram.org/bot' + tg.token + '/sendMessage',
        options
      );
      const code = response.getResponseCode();
      if (code !== 200) {
        allSuccess = false;
        Logger.log(`⚠️ Telegram sendMessage Error (${code}): ${response.getContentText()}`);
      }
    });

    return allSuccess;
  } catch (error) {
    Logger.log('❌ sendTelegramHtmlMessage Exception: ' + error.message);
    return false;
  }
}

/**
 * แบ่งข้อความยาวออกเป็นท่อนตามขึ้นบรรทัดใหม่ เพื่อไม่ให้ตัดกลางแท็ก HTML
 * @param {string} text
 * @param {number} maxLen
 * @returns {string[]}
 */
function splitMessageByLines(text, maxLen) {
  if (text.length <= maxLen) return [text];
  const lines = text.split('\n');
  const chunks = [];
  let current = '';

  lines.forEach((line) => {
    if ((current + '\n' + line).length > maxLen && current.length > 0) {
      chunks.push(current);
      current = line;
    } else {
      current = current ? (current + '\n' + line) : line;
    }
  });
  if (current) chunks.push(current);
  return chunks;
}

/**
 * ฟังก์ชันทดสอบการเชื่อมต่อ Telegram (กดรันเพื่อทดสอบได้ทันทีจาก Apps Script Editor)
 */
function testTelegramConnection() {
  const now = new Date();
  const timeStr = Utilities.formatDate(now, TIMEZONE, 'HH:mm:ss น.');
  const msg = `✅ <b>ทดสอบการเชื่อมต่อ Telegram สำเร็จ</b>\n` +
    `🏥 <b>หน่วยงาน:</b> หน่วยกู้ชีพ อบต.พลับพลาไชย\n` +
    `📅 <b>วันที่:</b> ${escapeHtml(formatThaiFullDate(now))}\n` +
    `🕒 <b>เวลาทดสอบ:</b> ${escapeHtml(timeStr)}`;
  const ok = sendTelegramHtmlMessage(msg, true);
  Logger.log(ok ? '✅ ส่งข้อความทดสอบสำเร็จ' : '❌ ส่งข้อความทดสอบไม่สำเร็จ กรุณาตรวจสอบ Token/Chat ID');
  return ok;
}

// ============================================================================
// 9. ระบบตั้งเวลาอัตโนมัติและรายงาน Telegram (เฟส 2: Triggers & Auto-Reports)
// ============================================================================

/**
 * กดรันฟังก์ชันนี้เพียงครั้งเดียว เพื่อล้าง Trigger เดิมทั้งหมดและติดตั้ง Trigger อัตโนมัติใหม่ให้ครบทั้ง 5 รายการ
 * 1. sendDailyReport           : ทุกวัน ช่วงเวลา 07:00 - 08:00 น.
 * 2. checkForgotCheckOut       : ทุก 2 ชั่วโมง (แจ้งเตือนกรณีลืมลงเวลาออกงาน)
 * 3. sendWeeklyReport          : ทุกวันจันทร์ เวลา 08:00 - 09:00 น.
 * 4. sendMonthlyReport         : วันที่ 1 ของทุกเดือน เวลา 08:00 - 09:00 น.
 * 5. cleanupExpiredDriveImages : วันที่ 1 ของทุกเดือน เวลา 02:00 - 03:00 น. (ลบภาพถ่ายเก่าเกินกำหนด)
 */
function setupSystem() {
  try {
    // 1. ล้าง Trigger เดิมทั้งหมดเพื่อป้องกันการซ้ำซ้อน
    clearAllTriggers();

    // 2. รายงานสรุปรายวันอัตโนมัติ (07:00 - 08:00 น.)
    ScriptApp.newTrigger('sendDailyReport')
      .timeBased()
      .everyDays(1)
      .atHour(7)
      .inTimezone(TIMEZONE)
      .create();

    // 3. ตรวจสอบและแจ้งเตือนลืมลงเวลาออกงาน (ทุก 2 ชั่วโมง)
    ScriptApp.newTrigger('checkForgotCheckOut')
      .timeBased()
      .everyHours(2)
      .create();

    // 4. รายงานสรุปรายสัปดาห์ (ทุกวันจันทร์ 08:00 - 09:00 น.)
    ScriptApp.newTrigger('sendWeeklyReport')
      .timeBased()
      .onWeekDay(ScriptApp.WeekDay.MONDAY)
      .atHour(8)
      .inTimezone(TIMEZONE)
      .create();

    // 5. รายงานสรุปรายเดือน (วันที่ 1 ของทุกเดือน 08:00 - 09:00 น.)
    ScriptApp.newTrigger('sendMonthlyReport')
      .timeBased()
      .onMonthDay(1)
      .atHour(8)
      .inTimezone(TIMEZONE)
      .create();

    // 6. ลบภาพถ่ายหลักฐานเก่าเกินจำนวนวันที่กำหนดบน Google Drive (วันที่ 1 ของทุกเดือน 02:00 - 03:00 น.)
    ScriptApp.newTrigger('cleanupExpiredDriveImages')
      .timeBased()
      .onMonthDay(1)
      .atHour(2)
      .inTimezone(TIMEZONE)
      .create();

    const summary = [
      '✅ ติดตั้งระบบอัตโนมัติครบทั้ง 5 Trigger เรียบร้อยแล้ว:',
      '  1) sendDailyReport           -> ทุกวัน เวลา 07:00 - 08:00 น.',
      '  2) checkForgotCheckOut       -> ทุก 2 ชั่วโมง',
      '  3) sendWeeklyReport          -> ทุกวันจันทร์ เวลา 08:00 - 09:00 น.',
      '  4) sendMonthlyReport         -> วันที่ 1 ของทุกเดือน เวลา 08:00 - 09:00 น.',
      '  5) cleanupExpiredDriveImages -> วันที่ 1 ของทุกเดือน เวลา 02:00 - 03:00 น.'
    ].join('\n');

    Logger.log(summary);
    return { success: true, message: summary };
  } catch (error) {
    Logger.log('❌ setupSystem Error: ' + error.message);
    throw new Error('ติดตั้ง Trigger ไม่สำเร็จ: ' + error.message);
  }
}

/**
 * ลบ Trigger ทั้งหมดในโปรเจกต์
 */
function clearAllTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach((trigger) => {
    ScriptApp.deleteTrigger(trigger);
  });
  Logger.log(`🧹 ล้าง Trigger เดิมจำนวน ${triggers.length} รายการเรียบร้อยแล้ว`);
}

/**
 * รายงานสรุปรายวันอัตโนมัติ (ส่งทุกเช้า 07:00-08:00 น. สรุปยอดของเมื่อวาน)
 * แยกเป็น 3 กลุ่มชัดเจน: ✅ มาปฏิบัติงาน, 📝 ลา/แลกเวร, ❌ ขาดงาน/ไม่พบข้อมูล
 * @param {string} [customDateStr] ระบุวันที่ต้องการทดสอบในรูปแบบ 'yyyy-MM-dd' (ไม่ระบุ = เมื่อวาน)
 */
function sendDailyReport(customDateStr) {
  try {
    const config = getConfigValues();
    const staffList = getNames();
    if (staffList.length === 0) {
      Logger.log('ℹ️ ไม่มีรายชื่อเจ้าหน้าที่ Active ในชีต name จึงข้ามการส่งรายงานรายวัน');
      return;
    }

    const now = new Date();
    let targetDate;
    if (customDateStr && /^\d{4}-\d{2}-\d{2}$/.test(String(customDateStr))) {
      const parts = customDateStr.split('-');
      targetDate = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]), 12, 0, 0);
    } else {
      targetDate = new Date(now.getTime());
      targetDate.setDate(targetDate.getDate() - 1);
    }

    const targetDateStr = Utilities.formatDate(targetDate, TIMEZONE, 'yyyy-MM-dd');
    const displayDate = formatThaiFullDate(targetDate);
    const reportGeneratedAt = Utilities.formatDate(now, TIMEZONE, 'HH:mm น.');

    // 1. ดึงข้อมูลการลงเวลาในวันเป้าหมาย
    const ss = getSpreadsheet();
    const dataSheet = ss.getSheetByName(SHEETS.DATA_CHECK);
    const presentMap = {}; // { name: { firstIn, lastOut, isOffSite, isLate, shift } }

    if (dataSheet && dataSheet.getLastRow() >= 2) {
      const numCols = Math.min(dataSheet.getLastColumn(), 13);
      const rows = dataSheet.getRange(2, 1, dataSheet.getLastRow() - 1, numCols).getValues();

      rows.forEach((row) => {
        const ts = new Date(row[0]);
        if (isNaN(ts.getTime())) return;

        const rowDateStr = Utilities.formatDate(ts, TIMEZONE, 'yyyy-MM-dd');
        if (rowDateStr !== targetDateStr) return;

        const name = String(row[1] || '').trim();
        const type = String(row[2] || '').trim();
        const shift = numCols >= 4 ? String(row[3] || '').trim() : '';
        const status = numCols >= 8 ? String(row[7] || '').trim() : '';
        const timeStr = Utilities.formatDate(ts, TIMEZONE, 'HH:mm');

        if (!name) return;

        if (type === 'เข้างาน' || type === 'ปฏิบัติงานนอกสถานที่') {
          if (!presentMap[name]) {
            presentMap[name] = {
              firstIn: timeStr,
              lastOut: '',
              isOffSite: type === 'ปฏิบัติงานนอกสถานที่',
              isLate: status.indexOf('สาย') !== -1,
              shift: shift
            };
          } else if (type === 'ปฏิบัติงานนอกสถานที่') {
            presentMap[name].isOffSite = true;
          }
        } else if (type === 'ออกงาน') {
          if (!presentMap[name]) {
            presentMap[name] = {
              firstIn: 'เข้าเวรก่อนหน้า',
              lastOut: timeStr,
              isOffSite: false,
              isLate: false,
              shift: shift
            };
          } else {
            presentMap[name].lastOut = timeStr;
          }
        }
      });
    }

    // 2. ดึงข้อมูลการแจ้งลา / ขอแลกเวรในวันเป้าหมายจากชีต leave_requests
    const leaveMap = getLeaveMapForDate(ss, targetDateStr);

    // 3. จำแนกรายชื่อเจ้าหน้าที่ Active ออกเป็น 3 กลุ่มชัดเจน
    const presentList = [];
    const leaveList = [];
    const absentList = [];

    staffList.forEach((staff) => {
      const name = staff.name;
      if (presentMap[name]) {
        presentList.push({ name: name, info: presentMap[name] });
      } else if (leaveMap[name]) {
        leaveList.push({ name: name, info: leaveMap[name] });
      } else {
        absentList.push(name);
      }
    });

    // 4. สร้างข้อความรายงานรูปแบบ HTML (ปลอดภัยจากอักขระพิเศษ 100%)
    let msg = `📊 <b>สรุปการปฏิบัติงานประจำวัน</b>\n`;
    msg += `🏥 <b>${escapeHtml(config.agencyName)}</b>\n`;
    msg += `📅 ${escapeHtml(displayDate)}\n`;
    msg += `<i>(ส่งรายงานอัตโนมัติ ณ เวลา ${escapeHtml(reportGeneratedAt)})</i>\n`;
    msg += `━━━━━━━━━━━━━━━━━━━━\n`;
    msg += `👥 เจ้าหน้าที่ทั้งหมด: <b>${staffList.length}</b> คน\n`;
    msg += `✅ มาปฏิบัติงาน: <b>${presentList.length}</b> | 📝 ลา/แลกเวร: <b>${leaveList.length}</b> | ❌ ขาด: <b>${absentList.length}</b>\n`;
    msg += `━━━━━━━━━━━━━━━━━━━━\n\n`;

    // กลุ่มที่ 1: มาทำงาน
    msg += `✅ <b>มาปฏิบัติงาน (${presentList.length} คน)</b>\n`;
    if (presentList.length > 0) {
      presentList.forEach((item, idx) => {
        const info = item.info;
        const outPart = info.lastOut ? ` - ออก ${info.lastOut}` : ' - <i>ยังไม่พบเวลาออก</i>';
        const tags = [];
        if (info.isOffSite) tags.push('🚑 นอกสถานที่');
        if (info.isLate) tags.push('⚠️ สาย');
        const tagText = tags.length > 0 ? ` [${tags.join(', ')}]` : '';
        msg += `${idx + 1}. ${escapeHtml(item.name)} (เข้า ${escapeHtml(info.firstIn)}${outPart})${tagText}\n`;
      });
    } else {
      msg += `• ไม่มีข้อมูล\n`;
    }

    // กลุ่มที่ 2: ลา / แลกเวร
    msg += `\n📝 <b>ลา / แลกเวร (${leaveList.length} คน)</b>\n`;
    if (leaveList.length > 0) {
      leaveList.forEach((item, idx) => {
        const lv = item.info;
        const subText = lv.substituteName ? ` → แทนโดย: ${escapeHtml(lv.substituteName)}` : '';
        const statusTag = lv.status ? ` [${escapeHtml(lv.status)}]` : '';
        msg += `${idx + 1}. ${escapeHtml(item.name)} — ${escapeHtml(lv.leaveType)}${subText}${statusTag}\n`;
      });
    } else {
      msg += `• ไม่มี\n`;
    }

    // กลุ่มที่ 3: ขาดงาน / ไม่พบข้อมูล
    msg += `\n❌ <b>ขาดงาน / ไม่พบข้อมูล (${absentList.length} คน)</b>\n`;
    if (absentList.length > 0) {
      absentList.forEach((name, idx) => {
        msg += `${idx + 1}. ${escapeHtml(name)}\n`;
      });
    } else {
      msg += `• ไม่มี (ปฏิบัติงานครบถ้วน)\n`;
    }

    sendTelegramHtmlMessage(msg, true);
    Logger.log(`✅ ส่งรายงานรายวันสำหรับ ${targetDateStr} เรียบร้อยแล้ว`);
  } catch (error) {
    Logger.log('❌ sendDailyReport Error: ' + error.message);
  }
}

/**
 * ตรวจสอบและแจ้งเตือนกรณีเจ้าหน้าที่ลืมลงเวลาออกงาน (ทำงานตาม Trigger ทุก 2 ชม.)
 * มีระบบ Anti-Spam Deduplication ด้วย PropertiesService เพื่อไม่แจ้งเตือนซ้ำซากสำหรับเวรเดิม
 */
function checkForgotCheckOut() {
  try {
    const config = getConfigValues();
    const ss = getSpreadsheet();
    const dataSheet = ss.getSheetByName(SHEETS.DATA_CHECK);
    if (!dataSheet || dataSheet.getLastRow() < 2) {
      return;
    }

    const activeStaffSet = new Set(getNames().map((s) => s.name));
    if (activeStaffSet.size === 0) return;

    const lastRow = dataSheet.getLastRow();
    const numCols = Math.min(dataSheet.getLastColumn(), 13);
    const rows = dataSheet.getRange(2, 1, lastRow - 1, numCols).getValues();

    // หาสถานะเข้า-ออกงานล่าสุดของเจ้าหน้าที่แต่ละคน (ไม่ให้รายการออกเหตุมาบังสถานะเข้างานค้าง)
    const latestByUser = {};
    for (let i = 0; i < rows.length; i++) {
      const ts = new Date(rows[i][0]);
      const name = String(rows[i][1] || '').trim();
      const type = String(rows[i][2] || '').trim();
      const shift = numCols >= 4 ? String(rows[i][3] || '').trim() : 'ปกติ';
      if (!name || isNaN(ts.getTime()) || !activeStaffSet.has(name)) continue;
      if (type !== 'เข้างาน' && type !== 'ออกงาน') continue;

      if (!latestByUser[name] || ts.getTime() >= latestByUser[name].timestamp.getTime()) {
        latestByUser[name] = {
          timestamp: ts,
          checkType: type,
          shift: shift
        };
      }
    }

    // โหลดรายการที่เคยแจ้งเตือนไปแล้ว (ล้างรายการที่เก่ากว่า 48 ชม.)
    const props = PropertiesService.getScriptProperties();
    const rawAlerted = props.getProperty('FORGOT_ALERTED_MAP');
    let alertedMap = {};
    try {
      alertedMap = rawAlerted ? JSON.parse(rawAlerted) : {};
    } catch (e) {
      alertedMap = {};
    }

    const now = new Date();
    const nowMs = now.getTime();
    const maxRetentionMs = 48 * 60 * 60 * 1000;
    Object.keys(alertedMap).forEach((k) => {
      if (nowMs - Number(alertedMap[k] || 0) > maxRetentionMs) {
        delete alertedMap[k];
      }
    });

    const baseThresholdHours = Number(config.forgotCheckoutHours) || 10;
    const overdueList = [];

    Object.keys(latestByUser).forEach((name) => {
      const rec = latestByUser[name];
      if (rec.checkType !== 'เข้างาน') return;

      const elapsedHours = (nowMs - rec.timestamp.getTime()) / (1000 * 60 * 60);
      // ปรับเกณฑ์ตามกะเวร (เช่น เวร 24 ชม. หรือเวรดึก 16 ชม.) เพื่อไม่แจ้งเตือนเร็วเกินจริง
      let thresholdHours = baseThresholdHours;
      if (rec.shift.indexOf('24') !== -1) {
        thresholdHours = Math.max(baseThresholdHours, 25);
      } else if (rec.shift.indexOf('ดึก') !== -1) {
        thresholdHours = Math.max(baseThresholdHours, 17);
      }

      // เตือนเฉพาะที่เกินเกณฑ์ และไม่เก่ากว่า 36 ชั่วโมง
      if (elapsedHours >= thresholdHours && elapsedHours <= 36) {
        const alertKey = `${name}|${rec.timestamp.getTime()}`;
        if (!alertedMap[alertKey]) {
          const elapsed = calculateWorkTime(rec.timestamp, now);
          overdueList.push({
            name: name,
            shift: rec.shift,
            checkInDisplay: `${formatThaiShortDate(rec.timestamp)} ${Utilities.formatDate(rec.timestamp, TIMEZONE, 'HH:mm น.')}`,
            elapsedDisplay: `${elapsed.hours} ชม. ${elapsed.minutes} นาที`,
            alertKey: alertKey
          });
        }
      }
    });

    if (overdueList.length === 0) {
      props.setProperty('FORGOT_ALERTED_MAP', JSON.stringify(alertedMap));
      return;
    }

    const webAppUrl = ScriptApp.getService().getUrl();
    let msg = `⏰ <b>แจ้งเตือนลืมลงเวลาออกงาน</b>\n`;
    msg += `🏥 <b>${escapeHtml(config.agencyName)}</b>\n`;
    msg += `พบเจ้าหน้าที่เข้างานเกินเกณฑ์และยังไม่ลงเวลาออก จำนวน <b>${overdueList.length} คน</b>:\n`;
    msg += `━━━━━━━━━━━━━━━━━━━━\n`;

    overdueList.forEach((item, idx) => {
      msg += `${idx + 1}. 👤 <b>${escapeHtml(item.name)}</b>\n`;
      msg += `   • กะ: ${escapeHtml(item.shift || 'ปกติ')} | เข้างาน: ${escapeHtml(item.checkInDisplay)}\n`;
      msg += `   • ค้างมาแล้ว: <b>${escapeHtml(item.elapsedDisplay)}</b>\n`;
      alertedMap[item.alertKey] = nowMs;
    });

    if (webAppUrl) {
      msg += `\n📲 <a href="${webAppUrl}?page=form">คลิกที่นี่เพื่อลงเวลาออกงาน</a>`;
    }

    const sent = sendTelegramHtmlMessage(msg, true);
    if (sent) {
      props.setProperty('FORGOT_ALERTED_MAP', JSON.stringify(alertedMap));
      Logger.log(`✅ แจ้งเตือนลืมลงเวลาออกงาน ${overdueList.length} รายการเรียบร้อยแล้ว`);
    }
  } catch (error) {
    Logger.log('❌ checkForgotCheckOut Error: ' + error.message);
  }
}

/**
 * รายงานสรุปรายสัปดาห์อัตโนมัติ (ส่งทุกวันจันทร์ เวลา 08:00 น. สรุปย้อนหลัง 7 วัน)
 */
function sendWeeklyReport() {
  try {
    const now = new Date();
    const endDate = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 1); // อาทิตย์ที่ผ่านมา
    const startDate = new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate() - 6); // จันทร์ที่ผ่านมา

    const startStr = Utilities.formatDate(startDate, TIMEZONE, 'yyyy-MM-dd');
    const endStr = Utilities.formatDate(endDate, TIMEZONE, 'yyyy-MM-dd');
    const periodLabel = `${formatThaiShortDate(startDate)} – ${formatThaiShortDate(endDate)}`;

    sendPeriodDigestReport('📈 สรุปผลการปฏิบัติงานรายสัปดาห์', periodLabel, startStr, endStr);
  } catch (error) {
    Logger.log('❌ sendWeeklyReport Error: ' + error.message);
  }
}

/**
 * รายงานสรุปรายเดือนอัตโนมัติ (ส่งวันที่ 1 ของทุกเดือน เวลา 08:00 น. สรุปเดือนก่อนหน้า)
 */
function sendMonthlyReport() {
  try {
    const now = new Date();
    // เดือนก่อนหน้า: วันที่ 1 ถึงวันสุดท้ายของเดือนก่อนหน้า
    const startDate = new Date(now.getFullYear(), now.getMonth() - 1, 1);
    const endDate = new Date(now.getFullYear(), now.getMonth(), 0);

    const startStr = Utilities.formatDate(startDate, TIMEZONE, 'yyyy-MM-dd');
    const endStr = Utilities.formatDate(endDate, TIMEZONE, 'yyyy-MM-dd');
    const periodLabel = `เดือน${THAI_MONTHS[startDate.getMonth()]} พ.ศ. ${startDate.getFullYear() + 543}`;

    sendPeriodDigestReport('📑 สรุปผลการปฏิบัติงานประจำเดือน', periodLabel, startStr, endStr);
  } catch (error) {
    Logger.log('❌ sendMonthlyReport Error: ' + error.message);
  }
}

/**
 * สร้างและส่งรายงานสรุปช่วงเวลา (ใช้ร่วมกันทั้งรายสัปดาห์และรายเดือน)
 * @param {string} title
 * @param {string} periodLabel
 * @param {string} startStr 'yyyy-MM-dd'
 * @param {string} endStr 'yyyy-MM-dd'
 */
function sendPeriodDigestReport(title, periodLabel, startStr, endStr) {
  const config = getConfigValues();
  const report = buildPeriodAttendanceStats(startStr, endStr);

  if (report.staffStats.length === 0) {
    Logger.log('ℹ️ ไม่มีรายชื่อเจ้าหน้าที่สำหรับสร้างรายงานช่วงเวลา');
    return;
  }

  let msg = `<b>${escapeHtml(title)}</b>\n`;
  msg += `🏥 <b>${escapeHtml(config.agencyName)}</b>\n`;
  msg += `🗓️ ช่วงเวลา: <b>${escapeHtml(periodLabel)}</b>\n`;
  msg += `━━━━━━━━━━━━━━━━━━━━\n`;
  msg += `📌 <b>ภาพรวมหน่วยงาน</b>\n`;
  msg += `• เวรปฏิบัติงานรวม: <b>${report.totals.totalShifts}</b> ครั้ง\n`;
  msg += `• ชั่วโมงทำงานรวม: <b>${formatMinutesToThaiHours(report.totals.totalMinutes)}</b>\n`;
  msg += `• มาตรงเวลา: <b>${report.totals.onTimeCount}</b> | มาสาย: <b>${report.totals.lateCount}</b>\n`;
  msg += `• ลืมลงเวลาออก: <b>${report.totals.forgotCheckoutCount}</b> ครั้ง | ลา/แลกเวร: <b>${report.totals.leaveCount}</b> วัน\n`;
  msg += `━━━━━━━━━━━━━━━━━━━━\n\n`;
  msg += `👥 <b>สรุปรายบุคคล</b>\n`;

  report.staffStats.forEach((s, idx) => {
    const hrsText = formatMinutesToThaiHours(s.totalMinutes);
    const extras = [];
    if (s.lateCount > 0) extras.push(`สาย ${s.lateCount}`);
    if (s.forgotCheckoutCount > 0) extras.push(`ลืมออก ${s.forgotCheckoutCount}`);
    if (s.leaveCount > 0) extras.push(`ลา/แลก ${s.leaveCount}`);
    const extraStr = extras.length > 0 ? ` (${extras.join(', ')})` : '';

    msg += `${idx + 1}. <b>${escapeHtml(s.name)}</b>\n`;
    msg += `   • ${s.shiftsWorked} เวร | รวม ${escapeHtml(hrsText)} | ตรงเวลา ${s.onTimeCount}${escapeHtml(extraStr)}\n`;
  });

  sendTelegramHtmlMessage(msg, true);
  Logger.log(`✅ ส่งรายงาน "${title}" (${startStr} ถึง ${endStr}) เรียบร้อยแล้ว`);
}

/**
 * ประมวลผลสถิติการปฏิบัติงานรายบุคคลในช่วงวันที่กำหนด (ใช้ทั้ง Telegram Digest และ Report หน้าเว็บ)
 * @param {string} startDateStr 'yyyy-MM-dd'
 * @param {string} endDateStr 'yyyy-MM-dd'
 * @returns {Object} { totals, staffStats }
 */
function buildPeriodAttendanceStats(startDateStr, endDateStr) {
  const ss = getSpreadsheet();
  const staffList = getNames();
  const statsMap = {};

  staffList.forEach((staff) => {
    statsMap[staff.name] = {
      name: staff.name,
      position: staff.position || '',
      team: staff.team || '',
      shiftsWorked: 0,
      offSiteCount: 0,
      totalMinutes: 0,
      onTimeCount: 0,
      lateCount: 0,
      forgotCheckoutCount: 0,
      leaveCount: 0
    };
  });

  // 1. ประมวลผลจากชีต data_check
  const dataSheet = ss.getSheetByName(SHEETS.DATA_CHECK);
  if (dataSheet && dataSheet.getLastRow() >= 2) {
    const numCols = Math.min(dataSheet.getLastColumn(), 13);
    const rows = dataSheet.getRange(2, 1, dataSheet.getLastRow() - 1, numCols).getValues();

    // จัดกลุ่มบันทึกตามรายชื่อและเรียงตามเวลาเก่า -> ใหม่
    const logsByUser = {};
    rows.forEach((row) => {
      const ts = new Date(row[0]);
      if (isNaN(ts.getTime())) return;
      const dateStr = Utilities.formatDate(ts, TIMEZONE, 'yyyy-MM-dd');
      if (dateStr < startDateStr || dateStr > endDateStr) return;

      const name = String(row[1] || '').trim();
      if (!name) return;
      if (!statsMap[name]) {
        statsMap[name] = {
          name: name, position: '', team: '',
          shiftsWorked: 0, offSiteCount: 0, totalMinutes: 0,
          onTimeCount: 0, lateCount: 0, forgotCheckoutCount: 0, leaveCount: 0
        };
      }
      if (!logsByUser[name]) logsByUser[name] = [];
      logsByUser[name].push({
        timestamp: ts,
        checkType: String(row[2] || '').trim(),
        status: numCols >= 8 ? String(row[7] || '').trim() : '',
        workDuration: numCols >= 10 ? String(row[9] || '').trim() : ''
      });
    });

    Object.keys(logsByUser).forEach((name) => {
      const userLogs = logsByUser[name].sort((a, b) => a.timestamp - b.timestamp);
      const stat = statsMap[name];
      let openCheckIn = null;

      userLogs.forEach((log) => {
        if (log.checkType === 'เข้างาน') {
          // หากมีเวรก่อนหน้าค้างอยู่โดยไม่มีออกงาน ให้นับเป็นลืมลงเวลาออก 1 ครั้ง
          if (openCheckIn) {
            stat.forgotCheckoutCount++;
          }
          stat.shiftsWorked++;
          if (log.status.indexOf('สาย') !== -1) {
            stat.lateCount++;
          } else {
            stat.onTimeCount++;
          }
          openCheckIn = log;
        } else if (log.checkType === 'ออกงาน') {
          let mins = parseThaiDurationToMinutes(log.workDuration);
          if (mins === 0 && openCheckIn) {
            mins = Math.round(Math.max(0, log.timestamp - openCheckIn.timestamp) / (1000 * 60));
          }
          stat.totalMinutes += mins;
          openCheckIn = null;
        } else if (log.checkType === 'ปฏิบัติงานนอกสถานที่') {
          stat.shiftsWorked++;
          stat.offSiteCount++;
          stat.onTimeCount++;
        }
      });

      // หากสิ้นสุดช่วงเวลายังมีเข้างานค้างอยู่และผ่านไปแล้วเกิน 24 ชม. นับเป็นลืมลงเวลาออก
      if (openCheckIn) {
        const hoursSince = (Date.now() - openCheckIn.timestamp.getTime()) / (1000 * 60 * 60);
        if (hoursSince > 24) {
          stat.forgotCheckoutCount++;
        }
      }
    });
  }

  // 2. ประมวลผลวันลา / แลกเวรจากชีต leave_requests
  const leaveSheet = ss.getSheetByName(SHEETS.LEAVE_REQUESTS);
  if (leaveSheet && leaveSheet.getLastRow() >= 2) {
    const lCols = Math.min(leaveSheet.getLastColumn(), 8);
    const lRows = leaveSheet.getRange(2, 1, leaveSheet.getLastRow() - 1, lCols).getValues();
    lRows.forEach((row) => {
      const leaveDateStr = normalizeDateCellToYmd(row[2]);
      const name = String(row[3] || '').trim();
      const status = lCols >= 8 ? String(row[7] || '').trim() : '';
      if (!leaveDateStr || !name) return;
      if (leaveDateStr < startDateStr || leaveDateStr > endDateStr) return;
      if (status === 'ไม่อนุมัติ') return;
      if (statsMap[name]) {
        statsMap[name].leaveCount++;
      }
    });
  }

  // เรียงลำดับจากชั่วโมงทำงานมาก -> น้อย
  const staffStats = Object.values(statsMap).sort((a, b) => {
    if (b.totalMinutes !== a.totalMinutes) return b.totalMinutes - a.totalMinutes;
    return b.shiftsWorked - a.shiftsWorked;
  });

  const totals = staffStats.reduce((acc, s) => {
    acc.totalShifts += s.shiftsWorked;
    acc.totalMinutes += s.totalMinutes;
    acc.onTimeCount += s.onTimeCount;
    acc.lateCount += s.lateCount;
    acc.forgotCheckoutCount += s.forgotCheckoutCount;
    acc.leaveCount += s.leaveCount;
    return acc;
  }, {
    totalShifts: 0,
    totalMinutes: 0,
    onTimeCount: 0,
    lateCount: 0,
    forgotCheckoutCount: 0,
    leaveCount: 0
  });

  return { totals: totals, staffStats: staffStats };
}

/**
 * ดึงรายการแจ้งลา/แลกเวรของวันที่กำหนดจากชีต leave_requests
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} targetDateStr 'yyyy-MM-dd'
 * @returns {Object} Map { name: { leaveType, substituteName, reason, status } }
 */
function getLeaveMapForDate(ss, targetDateStr) {
  const result = {};
  const leaveSheet = ss.getSheetByName(SHEETS.LEAVE_REQUESTS);
  if (!leaveSheet || leaveSheet.getLastRow() < 2) return result;

  const numCols = Math.min(leaveSheet.getLastColumn(), 8);
  const rows = leaveSheet.getRange(2, 1, leaveSheet.getLastRow() - 1, numCols).getValues();

  rows.forEach((row) => {
    const leaveDateStr = normalizeDateCellToYmd(row[2]);
    if (leaveDateStr !== targetDateStr) return;

    const name = String(row[3] || '').trim();
    const leaveType = numCols >= 5 ? String(row[4] || '').trim() : 'ลา';
    const substituteName = numCols >= 6 ? String(row[5] || '').trim() : '';
    const reason = numCols >= 7 ? String(row[6] || '').trim() : '';
    const status = numCols >= 8 ? String(row[7] || '').trim() : '';

    if (!name || status === 'ไม่อนุมัติ') return;
    result[name] = {
      leaveType: leaveType,
      substituteName: substituteName,
      reason: reason,
      status: status
    };
  });

  return result;
}

// ============================================================================
// 10. ระบบงานกู้ชีพภาคสนาม: กะเวรข้ามคืน, เช็กลิสต์รถกู้ชีพ และแจ้งลา/แลกเวร (เฟส 3)
// ============================================================================

/**
 * คำนวณสถานะการปฏิบัติงานเทียบกับกะที่เลือก (รองรับเวรเช้า, เวรดึกข้ามคืน และเวร 24 ชม.)
 * - เข้างาน: ตรงเวลา / มาสาย (X นาที)
 * - ออกงาน: ปกติ (ครบเวร) / ออกก่อนเวลา / ล่วงเวลา (OT X ชม. Y นาที)
 * - ปฏิบัติงานนอกสถานที่: นอกสถานที่
 * @param {string} checkType
 * @param {string} shiftName
 * @param {Date} now
 * @param {Date|null} checkInTimestamp
 * @param {Object} config
 * @returns {string}
 */
function evaluateShiftStatus(checkType, shiftName, now, checkInTimestamp, config) {
  if (checkType === 'ปฏิบัติงานนอกสถานที่') {
    return 'นอกสถานที่';
  }

  const shifts = Array.isArray(config.shifts) ? config.shifts : [];
  const shiftObj = shifts.find((s) => String(s.name || '').trim() === String(shiftName || '').trim());

  if (!shiftObj || !shiftObj.start || !shiftObj.end) {
    return checkType === 'เข้างาน' ? 'ตรงเวลา' : 'ปกติ';
  }

  const startMin = parseHhMmToMinutes(shiftObj.start);
  const endMin = parseHhMmToMinutes(shiftObj.end);
  if (startMin === null || endMin === null) {
    return checkType === 'เข้างาน' ? 'ตรงเวลา' : 'ปกติ';
  }

  const graceMins = Number(config.lateGraceMinutes) || 15;

  if (checkType === 'เข้างาน') {
    // หาจุดเริ่มกะที่ใกล้เคียงเวลาปัจจุบันมากที่สุด (ครอบคลุมกรณีเข้าเวรข้ามเที่ยงคืน)
    const nowLocal = new Date(Utilities.formatDate(now, TIMEZONE, 'yyyy/MM/dd HH:mm:ss'));
    const nowMinutesOfDay = (nowLocal.getHours() * 60) + nowLocal.getMinutes();

    let diffMins = nowMinutesOfDay - startMin;
    // ปรับกรณีข้ามเที่ยงคืน (เช่น กะเริ่ม 23:30 แต่เข้างาน 00:10 -> สาย 40 นาที ไม่ใช่เร็วกว่า 23 ชม.)
    if (diffMins < -720) {
      diffMins += 1440;
    } else if (diffMins > 720) {
      diffMins -= 1440;
    }

    // หากมาช้ากว่าเวลาเริ่มกะเกินระยะผ่อนผัน (และไม่เกิน 6 ชม. เพื่อกันความสับสนข้ามกะ)
    if (diffMins > graceMins && diffMins <= 360) {
      if (diffMins >= 60) {
        const lh = Math.floor(diffMins / 60);
        const lm = diffMins % 60;
        return `มาสาย (${lh} ชม. ${lm} นาที)`;
      }
      return `มาสาย (${diffMins} นาที)`;
    }
    return 'ตรงเวลา';
  }

  if (checkType === 'ออกงาน' && checkInTimestamp) {
    // คำนวณระยะเวลากะตามตาราง (รองรับเวรข้ามคืน และเวร 24 ชม. ที่ start === end)
    let scheduledMins;
    if (shiftObj.overnight || endMin <= startMin) {
      scheduledMins = (1440 - startMin) + endMin;
    } else {
      scheduledMins = endMin - startMin;
    }

    const actualMins = Math.round(Math.max(0, now.getTime() - checkInTimestamp.getTime()) / (1000 * 60));
    const otThreshold = 30; // ทำเกินเวลากะตั้งแต่ 30 นาทีขึ้นไป นับเป็นล่วงเวลา (OT)

    if (actualMins >= scheduledMins + otThreshold) {
      const otMins = actualMins - scheduledMins;
      return `ล่วงเวลา (OT ${formatMinutesToThaiHours(otMins)})`;
    }
    if (actualMins < scheduledMins - 30) {
      return 'ออกก่อนเวลา';
    }
    return 'ปกติ (ครบเวร)';
  }

  return 'ปกติ';
}

/**
 * แปลงเวลา "HH:mm" เป็นจำนวนนาทีตั้งแต่เที่ยงคืน
 * @param {string} hhmm
 * @returns {number|null}
 */
function parseHhMmToMinutes(hhmm) {
  const match = String(hhmm || '').trim().match(/^(\d{1,2}):(\d{2})$/);
  if (!match) return null;
  const h = parseInt(match[1], 10);
  const m = parseInt(match[2], 10);
  if (h < 0 || h > 23 || m < 0 || m > 59) return null;
  return (h * 60) + m;
}

/**
 * จัดรูปแบบผลเช็กลิสต์ส่งมอบเวรและรถกู้ชีพเป็นข้อความสรุปที่อ่านง่าย
 * @param {Object|null} checklist { enabled, fuel, oxygen, firstAid, radio, issueNote }
 * @returns {string}
 */
function formatVehicleChecklistSummary(checklist) {
  if (!checklist || !checklist.enabled) return '';

  const items = [
    { key: 'fuel', label: 'น้ำมันรถกู้ชีพ' },
    { key: 'oxygen', label: 'ถังออกซิเจน' },
    { key: 'firstAid', label: 'อุปกรณ์ปฐมพยาบาล' },
    { key: 'radio', label: 'วิทยุสื่อสาร' }
  ];

  const readyCount = items.filter((item) => checklist[item.key] === true).length;
  const faultyLabels = items
    .filter((item) => checklist[item.key] !== true)
    .map((item) => item.label);

  const issueNote = String(checklist.issueNote || '').trim();

  if (faultyLabels.length === 0) {
    return issueNote
      ? `✅ พร้อมครบ (${readyCount}/${items.length}) — ${issueNote}`
      : `✅ พร้อมครบทุกรายการ (${readyCount}/${items.length})`;
  }

  const issuePart = issueNote ? ` (${issueNote})` : '';
  return `⚠️ ไม่พร้อม/ชำรุด: ${faultyLabels.join(', ')}${issuePart}`;
}

/**
 * บันทึกคำขอแจ้งลา / ขอแลกเวร ลงชีต leave_requests พร้อมส่งแจ้งเตือน Telegram
 * @param {Object} payload { name, leaveDate, leaveType, substituteName, reason }
 * @returns {Object} ผลลัพธ์การบันทึกคำขอ
 */
function submitLeaveRequest(payload) {
  const lock = LockService.getScriptLock();
  let lockAcquired = false;

  try {
    lock.waitLock(15000);
    lockAcquired = true;

    if (!payload) throw new Error('ไม่พบข้อมูลคำขอ');

    const name = String(payload.name || '').trim();
    const leaveDate = String(payload.leaveDate || '').trim();
    const leaveType = String(payload.leaveType || '').trim();
    const substituteName = String(payload.substituteName || '').trim();
    const reason = String(payload.reason || '').trim();

    if (!name) throw new Error('กรุณาเลือกชื่อ-นามสกุลผู้แจ้ง');
    if (!isValidActiveStaff(name)) {
      throw new Error('ไม่พบรายชื่อผู้แจ้งในระบบ หรือสถานะถูกปิดใช้งาน');
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(leaveDate)) {
      throw new Error('กรุณาระบุวันที่ลา / แลกเวรให้ถูกต้อง');
    }
    if (!['ลาป่วย', 'ลากิจ', 'ขอแลกเวร'].includes(leaveType)) {
      throw new Error('ประเภทคำขอไม่ถูกต้อง');
    }
    if (!reason) {
      throw new Error('กรุณาระบุเหตุผล / รายละเอียด');
    }

    if (leaveType === 'ขอแลกเวร') {
      if (!substituteName) {
        throw new Error('กรณีขอแลกเวร กรุณาเลือกชื่อผู้เข้าเวรแทน');
      }
      if (substituteName === name) {
        throw new Error('ไม่สามารถเลือกชื่อตนเองเป็นผู้เข้าเวรแทนได้');
      }
      if (!isValidActiveStaff(substituteName)) {
        throw new Error('ไม่พบรายชื่อผู้เข้าเวรแทนในระบบ หรือสถานะถูกปิดใช้งาน');
      }
    }

    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.LEAVE_REQUESTS);
    if (!sheet) {
      initializeSheets();
      sheet = ss.getSheetByName(SHEETS.LEAVE_REQUESTS);
    }

    // ตรวจสอบไม่ให้แจ้งลา/แลกเวรซ้ำในวันเดียวกัน (ยกเว้นคำขอเดิมที่ไม่อนุมัติ)
    const lastRow = sheet.getLastRow();
    let seqCount = 1;
    const todayStamp = Utilities.formatDate(new Date(), TIMEZONE, 'yyyyMMdd');

    if (lastRow >= 2) {
      const existing = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
      for (let i = 0; i < existing.length; i++) {
        const rowId = String(existing[i][0] || '');
        if (rowId.indexOf(`LR-${todayStamp}-`) === 0) {
          seqCount++;
        }
        const rowDate = normalizeDateCellToYmd(existing[i][2]);
        const rowName = String(existing[i][3] || '').trim();
        const rowStatus = String(existing[i][7] || '').trim();
        if (rowDate === leaveDate && rowName === name && rowStatus !== 'ไม่อนุมัติ') {
          throw new Error(`คุณมีรายการแจ้งลา/แลกเวรสำหรับวันที่ ${leaveDate} อยู่แล้ว (สถานะ: ${rowStatus || 'รออนุมัติ'})`);
        }
      }
    }

    const requestId = `LR-${todayStamp}-${String(seqCount).padStart(3, '0')}`;
    const now = new Date();
    const status = 'รออนุมัติ';

    sheet.appendRow([
      requestId,                                // A: request_id
      now,                                      // B: created_at
      leaveDate,                                // C: leave_date (YYYY-MM-DD)
      name,                                     // D: name
      leaveType,                                // E: leave_type
      leaveType === 'ขอแลกเวร' ? substituteName : '', // F: substitute_name
      reason,                                   // G: reason
      status                                    // H: status
    ]);
    SpreadsheetApp.flush();

    // แจ้งเตือนเข้ากลุ่ม Telegram
    const dateParts = leaveDate.split('-');
    const dateObj = new Date(Number(dateParts[0]), Number(dateParts[1]) - 1, Number(dateParts[2]), 12, 0, 0);
    const thaiDateDisplay = formatThaiFullDate(dateObj);

    try {
      const icon = leaveType === 'ขอแลกเวร' ? '🔄' : '📝';
      let msg = `${icon} <b>แจ้ง${escapeHtml(leaveType)}</b>\n`;
      msg += `🆔 <b>รหัสคำขอ:</b> <code>${escapeHtml(requestId)}</code>\n`;
      msg += `👤 <b>ผู้แจ้ง:</b> ${escapeHtml(name)}\n`;
      msg += `📅 <b>วันที่:</b> ${escapeHtml(thaiDateDisplay)}\n`;
      if (leaveType === 'ขอแลกเวร' && substituteName) {
        msg += `🤝 <b>ผู้เข้าเวรแทน:</b> ${escapeHtml(substituteName)}\n`;
      }
      msg += `💬 <b>เหตุผล:</b> ${escapeHtml(reason)}\n`;
      msg += `📌 <b>สถานะ:</b> <i>${status}</i>`;
      sendTelegramHtmlMessage(msg, true);
    } catch (tgErr) {
      Logger.log('⚠️ Leave Request Telegram Error: ' + tgErr.message);
    }

    return {
      success: true,
      requestId: requestId,
      leaveDate: leaveDate,
      thaiDateDisplay: thaiDateDisplay,
      leaveType: leaveType,
      substituteName: leaveType === 'ขอแลกเวร' ? substituteName : '',
      status: status
    };
  } catch (error) {
    Logger.log('❌ submitLeaveRequest Error: ' + error.message);
    throw new Error(error.message || 'ไม่สามารถส่งคำขอแจ้งลา/แลกเวรได้');
  } finally {
    if (lockAcquired) {
      try {
        lock.releaseLock();
      } catch (e) {}
    }
  }
}

/**
 * ดึงประวัติคำขอแจ้งลา / แลกเวรล่าสุดของเจ้าหน้าที่ (สูงสุด 10 รายการล่าสุด)
 * @param {string} name
 * @returns {Array<Object>}
 */
function getUserLeaveRequests(name) {
  try {
    const cleanName = String(name || '').trim();
    if (!cleanName) return [];

    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.LEAVE_REQUESTS);
    if (!sheet || sheet.getLastRow() < 2) return [];

    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
    const list = [];

    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][3] || '').trim() !== cleanName) continue;
      const dateStr = normalizeDateCellToYmd(rows[i][2]);
      let thaiDate = dateStr;
      if (/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
        const p = dateStr.split('-');
        thaiDate = formatThaiShortDate(new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12, 0, 0));
      }
      list.push({
        requestId: String(rows[i][0] || ''),
        leaveDate: dateStr,
        thaiDate: thaiDate,
        leaveType: String(rows[i][4] || ''),
        substituteName: String(rows[i][5] || ''),
        reason: String(rows[i][6] || ''),
        status: String(rows[i][7] || 'รออนุมัติ')
      });
      if (list.length >= 10) break;
    }

    return list;
  } catch (error) {
    Logger.log('❌ getUserLeaveRequests Error: ' + error.message);
    return [];
  }
}

// ============================================================================
// 11. ระบบยืนยันตัวตนผู้บริหาร, Executive Dashboard และแผงจัดการระบบ (เฟส 4)
// ============================================================================

/**
 * อ่านรหัส ADMIN_PIN จากแผ่นงาน data_list (ใช้งานเฉพาะฝั่ง Server เท่านั้น)
 * @returns {string}
 */
function getAdminPinFromSheet() {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.DATA_LIST);
    if (!sheet || sheet.getLastRow() < 1) return '123456';

    const rows = sheet.getRange(1, 1, sheet.getLastRow(), 2).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim().toUpperCase() === 'ADMIN_PIN') {
        const pin = String(rows[i][1] || '').trim();
        return pin || '123456';
      }
    }
    return '123456';
  } catch (e) {
    return '123456';
  }
}

/**
 * ตรวจสอบความถูกต้องของรหัส PIN (โยน Error ทันทีหากไม่ถูกต้อง)
 * @param {string} pin
 */
function requireValidAdminPin(pin) {
  const inputPin = String(pin || '').trim();
  const actualPin = getAdminPinFromSheet();
  if (!inputPin || inputPin !== actualPin) {
    throw new Error('รหัส PIN ผู้บริหารไม่ถูกต้อง หรือสิทธิ์หมดอายุ กรุณาเข้าสู่ระบบใหม่');
  }
}

/**
 * API ตรวจสอบรหัส PIN สำหรับหน้า Dashboard และ Admin Panel
 * @param {string} pin
 * @returns {Object} { valid, agencyName }
 */
function verifyAdminPin(pin) {
  try {
    const inputPin = String(pin || '').trim();
    const actualPin = getAdminPinFromSheet();
    const valid = Boolean(inputPin && inputPin === actualPin);
    const config = valid ? getConfigValues() : null;
    return {
      valid: valid,
      agencyName: config ? config.agencyName : 'หน่วยกู้ชีพ อบต.พลับพลาไชย'
    };
  } catch (error) {
    Logger.log('❌ verifyAdminPin Error: ' + error.message);
    throw new Error('ไม่สามารถตรวจสอบรหัส PIN ได้: ' + error.message);
  }
}

/**
 * บันทึกประวัติการแก้ไขระบบลงแผ่นงาน audit_log
 * @param {string} adminName
 * @param {string} action
 * @param {string} targetUser
 * @param {string} details
 * @param {string} reason
 */
function writeAuditLog(adminName, action, targetUser, details, reason) {
  try {
    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.AUDIT_LOG);
    if (!sheet) {
      initializeSheets();
      sheet = ss.getSheetByName(SHEETS.AUDIT_LOG);
    }
    sheet.appendRow([
      new Date(),
      String(adminName || 'ผู้บริหาร').trim(),
      String(action || 'SYSTEM').trim(),
      String(targetUser || '-').trim(),
      String(details || '').trim(),
      String(reason || '-').trim()
    ]);
  } catch (e) {
    Logger.log('⚠️ writeAuditLog Warning: ' + e.message);
  }
}

/**
 * API ดึงข้อมูลสรุปทั้งหมดสำหรับหน้า Executive Dashboard (KPI, ตาราง, แผนที่, กราฟ)
 * @param {string} pin รหัส PIN ผู้บริหาร
 * @param {string} [targetDateStr] วันที่ต้องการดู 'yyyy-MM-dd' (ค่าเริ่มต้นวันนี้)
 * @param {number} [rangeDays] จำนวนวันย้อนหลังสำหรับกราฟ (7 หรือ 30, ค่าเริ่มต้น 7)
 * @returns {Object}
 */
function getDashboardSummary(pin, targetDateStr, rangeDays) {
  try {
    requireValidAdminPin(pin);

    const config = getConfigValues();
    const ss = getSpreadsheet();
    const staffList = getNames(); // รายชื่อ Active ทั้งหมด
    const now = new Date();

    const dateStr = (targetDateStr && /^\d{4}-\d{2}-\d{2}$/.test(String(targetDateStr)))
      ? String(targetDateStr)
      : Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd');

    const dateParts = dateStr.split('-');
    const targetDateObj = new Date(Number(dateParts[0]), Number(dateParts[1]) - 1, Number(dateParts[2]), 12, 0, 0);
    const chartWindow = (Number(rangeDays) === 30) ? 30 : 7;

    // 1. อ่านข้อมูลจากชีต data_check
    const dataSheet = ss.getSheetByName(SHEETS.DATA_CHECK);
    const allRows = (dataSheet && dataSheet.getLastRow() >= 2)
      ? dataSheet.getRange(2, 1, dataSheet.getLastRow() - 1, Math.min(dataSheet.getLastColumn(), 13)).getValues()
      : [];

    const recordsForDate = [];
    const checkedInUsers = {};      // ทุกคนที่มาปฏิบัติงานวันนี้ (รวมออกเหตุ)
    const normalCheckInUsers = {};  // เฉพาะคนที่กด "เข้างาน" ปกติ (ต้องลงเวลาออกงาน)
    const checkedOutUsers = {};     // คนที่กด "ออกงาน" แล้ว
    const offSiteUsers = new Set();
    let flaggedCount = 0;

    // Map เก็บจำนวนการมาทำงานรายวันเพื่อสร้างกราฟแนวโน้ม (ย้อนหลัง 7 หรือ 14 วัน)
    const trendDaysCount = chartWindow === 30 ? 14 : 7;
    const trendDates = [];
    const trendPresentSets = {};
    for (let d = trendDaysCount - 1; d >= 0; d--) {
      const dt = new Date(targetDateObj.getTime());
      dt.setDate(dt.getDate() - d);
      const ymd = Utilities.formatDate(dt, TIMEZONE, 'yyyy-MM-dd');
      trendDates.push({ ymd: ymd, label: Utilities.formatDate(dt, TIMEZONE, 'dd/MM') });
      trendPresentSets[ymd] = new Set();
    }
    const minTrendYmd = trendDates[0].ymd;

    allRows.forEach((row) => {
      const ts = new Date(row[0]);
      if (isNaN(ts.getTime())) return;

      const rowYmd = Utilities.formatDate(ts, TIMEZONE, 'yyyy-MM-dd');
      const name = String(row[1] || '').trim();
      const checkType = String(row[2] || '').trim();
      if (!name) return;

      // สะสมข้อมูลกราฟแนวโน้มรายวัน
      if (rowYmd >= minTrendYmd && rowYmd <= dateStr && trendPresentSets[rowYmd]) {
        if (checkType === 'เข้างาน' || checkType === 'ปฏิบัติงานนอกสถานที่') {
          trendPresentSets[rowYmd].add(name);
        }
      }

      // เก็บรายการเฉพาะวันที่เลือก
      if (rowYmd !== dateStr) return;

      const shift = row.length >= 4 ? String(row[3] || '').trim() : '';
      const lat = row.length >= 5 ? parseFloat(row[4]) : NaN;
      const lng = row.length >= 6 ? parseFloat(row[5]) : NaN;
      const distance = row.length >= 7 ? parseFloat(row[6]) : 0;
      const status = row.length >= 8 ? String(row[7] || '').trim() : '';
      const imageUrl = row.length >= 9 ? String(row[8] || '').trim() : '';
      const workDuration = row.length >= 10 ? String(row[9] || '').trim() : '';
      const noteChecklist = row.length >= 11 ? String(row[10] || '').trim() : '';
      const deviceId = row.length >= 12 ? String(row[11] || '').trim() : '';
      const auditFlag = row.length >= 13 ? String(row[12] || '').trim() : '';
      const timeDisplay = Utilities.formatDate(ts, TIMEZONE, 'HH:mm:ss');

      if (auditFlag) flaggedCount++;

      if (checkType === 'เข้างาน') {
        if (!checkedInUsers[name]) {
          checkedInUsers[name] = { time: Utilities.formatDate(ts, TIMEZONE, 'HH:mm น.'), shift: shift || 'ปกติ' };
        }
        if (!normalCheckInUsers[name]) {
          normalCheckInUsers[name] = { time: Utilities.formatDate(ts, TIMEZONE, 'HH:mm น.'), shift: shift || 'ปกติ' };
        }
      } else if (checkType === 'ออกงาน') {
        checkedOutUsers[name] = { time: Utilities.formatDate(ts, TIMEZONE, 'HH:mm น.') };
      } else if (checkType === 'ปฏิบัติงานนอกสถานที่') {
        offSiteUsers.add(name);
        if (!checkedInUsers[name]) {
          checkedInUsers[name] = { time: Utilities.formatDate(ts, TIMEZONE, 'HH:mm น.'), shift: shift || 'นอกสถานที่' };
        }
      }

      recordsForDate.push({
        timestampMs: ts.getTime(),
        timeDisplay: timeDisplay,
        name: name,
        checkType: checkType,
        shift: shift || '-',
        latitude: isNaN(lat) ? null : lat,
        longitude: isNaN(lng) ? null : lng,
        distance: isNaN(distance) ? 0 : distance,
        status: status || '-',
        imageUrl: imageUrl,
        workDuration: workDuration || '-',
        noteChecklist: noteChecklist || '-',
        deviceId: deviceId || '-',
        auditFlag: auditFlag
      });
    });

    // เรียงตารางจากเวลาล่าสุดไปเก่าสุด
    recordsForDate.sort((a, b) => b.timestampMs - a.timestampMs);

    // 2. อ่านข้อมูลลา / แลกเวรสำหรับวันที่เลือก + สำหรับกราฟแนวโน้ม
    const leaveMap = getLeaveMapForDate(ss, dateStr);
    const trendLeaveCounts = {};
    trendDates.forEach((t) => { trendLeaveCounts[t.ymd] = new Set(); });

    const leaveSheet = ss.getSheetByName(SHEETS.LEAVE_REQUESTS);
    if (leaveSheet && leaveSheet.getLastRow() >= 2) {
      const lRows = leaveSheet.getRange(2, 1, leaveSheet.getLastRow() - 1, Math.min(leaveSheet.getLastColumn(), 8)).getValues();
      lRows.forEach((r) => {
        const ly = normalizeDateCellToYmd(r[2]);
        const lname = String(r[3] || '').trim();
        const lstatus = r.length >= 8 ? String(r[7] || '').trim() : '';
        if (ly && lname && lstatus !== 'ไม่อนุมัติ' && trendLeaveCounts[ly]) {
          trendLeaveCounts[ly].add(lname);
        }
      });
    }

    // 3. คำนวณ KPI & รายชื่อแต่ละกลุ่ม
    const presentSet = new Set(Object.keys(checkedInUsers));
    const checkOutSet = new Set(Object.keys(checkedOutUsers));
    const notCheckout = [];
    const leaveList = [];
    const absentList = [];

    Object.keys(normalCheckInUsers).forEach((name) => {
      if (!checkOutSet.has(name)) {
        notCheckout.push({
          name: name,
          checkInTime: normalCheckInUsers[name].time,
          shift: normalCheckInUsers[name].shift
        });
      }
    });

    staffList.forEach((staff) => {
      const n = staff.name;
      if (presentSet.has(n) || checkOutSet.has(n)) return;
      if (leaveMap[n]) {
        leaveList.push({
          name: n,
          leaveType: leaveMap[n].leaveType,
          substituteName: leaveMap[n].substituteName,
          status: leaveMap[n].status,
          reason: leaveMap[n].reason
        });
      } else {
        absentList.push(n);
      }
    });

    // 4. กราฟแท่งเปรียบเทียบชั่วโมงการทำงานรายบุคคล (ย้อนหลัง 7 หรือ 30 วัน)
    const rangeStartObj = new Date(targetDateObj.getTime());
    rangeStartObj.setDate(rangeStartObj.getDate() - (chartWindow - 1));
    const rangeStartStr = Utilities.formatDate(rangeStartObj, TIMEZONE, 'yyyy-MM-dd');
    const periodStats = buildPeriodAttendanceStats(rangeStartStr, dateStr);

    const staffHoursChart = {
      rangeLabel: `${formatThaiShortDate(rangeStartObj)} – ${formatThaiShortDate(targetDateObj)} (${chartWindow} วัน)`,
      labels: periodStats.staffStats.slice(0, 15).map((s) => s.name),
      hours: periodStats.staffStats.slice(0, 15).map((s) => Math.round((s.totalMinutes / 60) * 100) / 100),
      shifts: periodStats.staffStats.slice(0, 15).map((s) => s.shiftsWorked)
    };

    // 5. กราฟแนวโน้มรายวัน
    const totalStaffCount = staffList.length;
    const dailyTrendChart = {
      labels: trendDates.map((t) => t.label),
      presentCounts: trendDates.map((t) => trendPresentSets[t.ymd].size),
      leaveCounts: trendDates.map((t) => trendLeaveCounts[t.ymd].size),
      absentCounts: trendDates.map((t) => {
        const covered = new Set([...trendPresentSets[t.ymd], ...trendLeaveCounts[t.ymd]]);
        return Math.max(0, totalStaffCount - covered.size);
      })
    };

    return {
      dateStr: dateStr,
      thaiDateDisplay: formatThaiFullDate(targetDateObj),
      agencyName: config.agencyName,
      config: {
        targetLatitude: config.targetLatitude,
        targetLongitude: config.targetLongitude,
        maxDistance: config.maxDistance
      },
      kpi: {
        totalStaff: totalStaffCount,
        checkInCount: presentSet.size,
        checkOutCount: checkOutSet.size,
        notCheckoutCount: notCheckout.length,
        leaveCount: leaveList.length,
        absentCount: absentList.length,
        offSiteCount: offSiteUsers.size,
        flaggedCount: flaggedCount
      },
      notCheckout: notCheckout,
      leaveList: leaveList,
      absentList: absentList,
      records: recordsForDate,
      charts: {
        staffHours: staffHoursChart,
        dailyTrend: dailyTrendChart
      }
    };
  } catch (error) {
    Logger.log('❌ getDashboardSummary Error: ' + error.message);
    throw new Error(error.message || 'ไม่สามารถโหลดข้อมูล Dashboard ได้');
  }
}

// ----------------------------------------------------------------------------
// 11.1 Web Admin Panel: จัดการรายชื่อเจ้าหน้าที่
// ----------------------------------------------------------------------------

/**
 * ดึงรายชื่อเจ้าหน้าที่ทั้งหมด (ทั้ง Active และ Inactive) สำหรับหน้า Admin
 * @param {string} pin
 * @returns {Array<Object>}
 */
function adminGetAllStaff(pin) {
  try {
    requireValidAdminPin(pin);
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.NAME);
    if (!sheet || sheet.getLastRow() < 2) return [];

    const numCols = Math.min(Math.max(sheet.getLastColumn(), 1), 5);
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, numCols).getValues();
    const result = [];

    rows.forEach((row, idx) => {
      const name = String(row[0] || '').trim();
      if (!name) return;
      result.push({
        rowIndex: idx + 2,
        name: name,
        status: numCols >= 2 && String(row[1] || '').trim() ? String(row[1]).trim() : 'Active',
        position: numCols >= 3 ? String(row[2] || '').trim() : '',
        team: numCols >= 4 ? String(row[3] || '').trim() : '',
        phone: numCols >= 5 ? String(row[4] || '').trim() : ''
      });
    });

    return result;
  } catch (error) {
    Logger.log('❌ adminGetAllStaff Error: ' + error.message);
    throw new Error(error.message);
  }
}

/**
 * เพิ่มหรือแก้ไขข้อมูลเจ้าหน้าที่ในชีต name พร้อมบันทึก audit_log
 * @param {string} pin
 * @param {string} adminName
 * @param {Object} payload { rowIndex (optional), name, status, position, team, phone }
 */
function adminSaveStaff(pin, adminName, payload) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    requireValidAdminPin(pin);
    lock.waitLock(10000);
    locked = true;

    const name = String(payload.name || '').trim();
    const status = String(payload.status || 'Active').trim() === 'Inactive' ? 'Inactive' : 'Active';
    const position = String(payload.position || '').trim();
    const team = String(payload.team || '').trim();
    const phone = String(payload.phone || '').trim();
    const rowIndex = payload.rowIndex ? parseInt(payload.rowIndex, 10) : 0;

    if (!name) throw new Error('กรุณากรอกชื่อ-นามสกุลเจ้าหน้าที่');

    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.NAME);
    if (!sheet) {
      initializeSheets();
      sheet = ss.getSheetByName(SHEETS.NAME);
    }

    // ตรวจสอบชื่อซ้ำ
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const existingNames = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < existingNames.length; i++) {
        const currentRowNum = i + 2;
        if (String(existingNames[i][0] || '').trim() === name && currentRowNum !== rowIndex) {
          throw new Error(`มีรายชื่อ "${name}" อยู่ในระบบแล้ว`);
        }
      }
    }

    if (rowIndex >= 2 && rowIndex <= lastRow) {
      const oldRow = sheet.getRange(rowIndex, 1, 1, 5).getValues()[0];
      sheet.getRange(rowIndex, 1, 1, 5).setValues([[name, status, position, team, phone]]);
      writeAuditLog(
        adminName,
        'EDIT_STAFF',
        name,
        `เดิม: [${oldRow[0]} / ${oldRow[1] || 'Active'} / ${oldRow[2] || '-'} / ${oldRow[3] || '-'}] -> ใหม่: [${name} / ${status} / ${position || '-'} / ${team || '-'}]`,
        'แก้ไขข้อมูลเจ้าหน้าที่ผ่าน Admin Panel'
      );
      return { success: true, message: `อัปเดตข้อมูล "${name}" เรียบร้อยแล้ว` };
    } else {
      sheet.appendRow([name, status, position, team, phone]);
      writeAuditLog(
        adminName,
        'ADD_STAFF',
        name,
        `เพิ่มเจ้าหน้าที่ใหม่ (${position || '-'} / ${team || '-'} / สถานะ: ${status})`,
        'เพิ่มรายชื่อผ่าน Admin Panel'
      );
      return { success: true, message: `เพิ่มเจ้าหน้าที่ "${name}" เรียบร้อยแล้ว` };
    }
  } catch (error) {
    Logger.log('❌ adminSaveStaff Error: ' + error.message);
    throw new Error(error.message);
  } finally {
    if (locked) lock.releaseLock();
  }
}

/**
 * สลับสถานะเจ้าหน้าที่ Active <-> Inactive
 * @param {string} pin
 * @param {string} adminName
 * @param {number} rowIndex
 * @param {string} newStatus
 */
function adminToggleStaffStatus(pin, adminName, rowIndex, newStatus) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    requireValidAdminPin(pin);
    lock.waitLock(10000);
    locked = true;

    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.NAME);
    const idx = parseInt(rowIndex, 10);
    if (!sheet || idx < 2 || idx > sheet.getLastRow()) {
      throw new Error('ไม่พบแถวข้อมูลเจ้าหน้าที่ที่ต้องการแก้ไข');
    }

    const cleanStatus = newStatus === 'Inactive' ? 'Inactive' : 'Active';
    const staffName = String(sheet.getRange(idx, 1).getValue() || '').trim();
    const oldStatus = String(sheet.getRange(idx, 2).getValue() || 'Active').trim();
    sheet.getRange(idx, 2).setValue(cleanStatus);

    writeAuditLog(
      adminName,
      'TOGGLE_STAFF_STATUS',
      staffName,
      `เปลี่ยนสถานะ: ${oldStatus} -> ${cleanStatus}`,
      'ปรับสถานะการใช้งานผ่าน Admin Panel'
    );

    return { success: true, message: `เปลี่ยนสถานะ "${staffName}" เป็น ${cleanStatus} แล้ว` };
  } catch (error) {
    Logger.log('❌ adminToggleStaffStatus Error: ' + error.message);
    throw new Error(error.message);
  } finally {
    if (locked) lock.releaseLock();
  }
}

// ----------------------------------------------------------------------------
// 11.2 Web Admin Panel: ตั้งค่าระบบ พิกัด รัศมี และกะการทำงาน
// ----------------------------------------------------------------------------

/**
 * ดึงค่าตั้งค่าระบบทั้งหมดสำหรับหน้า Admin Panel
 * @param {string} pin
 * @returns {Object}
 */
function adminGetSettings(pin) {
  requireValidAdminPin(pin);
  return getConfigValues();
}

/**
 * อัปเดตค่าตั้งค่าระบบลงชีต data_list พร้อมบันทึก audit_log
 * @param {string} pin
 * @param {string} adminName
 * @param {Object} settings
 */
function adminUpdateSettings(pin, adminName, settings) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    requireValidAdminPin(pin);
    lock.waitLock(10000);
    locked = true;

    const maxDistance = parseFloat(settings.maxDistance);
    const targetLat = parseFloat(settings.targetLatitude);
    const targetLng = parseFloat(settings.targetLongitude);
    const maxGpsAccuracy = parseFloat(settings.maxGpsAccuracy);
    const lateGraceMinutes = parseFloat(settings.lateGraceMinutes);
    const forgotCheckoutHours = parseFloat(settings.forgotCheckoutHours);
    const cooldownMinutes = parseFloat(settings.cooldownMinutes);
    const imageRetentionDays = parseFloat(settings.imageRetentionDays);
    const agencyName = String(settings.agencyName || 'หน่วยกู้ชีพ อบต.พลับพลาไชย').trim();
    const newPin = String(settings.newPin || '').trim();
    const shifts = Array.isArray(settings.shifts) ? settings.shifts : [];

    if (isNaN(maxDistance) || maxDistance < 10) throw new Error('ระยะรัศมีสูงสุดต้องไม่น้อยกว่า 10 เมตร');
    if (isNaN(targetLat) || isNaN(targetLng)) throw new Error('พิกัดเป้าหมายไม่ถูกต้อง');
    if (shifts.length === 0) throw new Error('ต้องมีกะการทำงานอย่างน้อย 1 กะ');
    shifts.forEach((s, idx) => {
      if (!s || !String(s.name || '').trim()) throw new Error(`กรุณาระบุชื่อกะในลำดับที่ ${idx + 1}`);
      if (parseHhMmToMinutes(s.start) === null || parseHhMmToMinutes(s.end) === null) {
        throw new Error(`รูปแบบเวลาของกะ "${s.name}" ไม่ถูกต้อง (ต้องเป็น HH:mm)`);
      }
    });
    if (newPin && newPin.length < 4) throw new Error('รหัส PIN ใหม่ต้องมีอย่างน้อย 4 ตัวอักษร');

    const updates = {
      MAX_DISTANCE: maxDistance,
      TARGET_COORDS: `${targetLat.toFixed(6)}, ${targetLng.toFixed(6)}`,
      MAX_GPS_ACCURACY: isNaN(maxGpsAccuracy) ? 100 : maxGpsAccuracy,
      SHIFTS_JSON: JSON.stringify(shifts),
      LATE_GRACE_MINUTES: isNaN(lateGraceMinutes) ? 15 : lateGraceMinutes,
      FORGOT_CHECKOUT_HOURS: isNaN(forgotCheckoutHours) ? 10 : forgotCheckoutHours,
      IMAGE_RETENTION_DAYS: isNaN(imageRetentionDays) ? 180 : imageRetentionDays,
      COOLDOWN_MINUTES: isNaN(cooldownMinutes) ? 5 : cooldownMinutes,
      AGENCY_NAME: agencyName
    };
    if (newPin) {
      updates.ADMIN_PIN = newPin;
    }

    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.DATA_LIST);
    if (!sheet) {
      initializeSheets();
      sheet = ss.getSheetByName(SHEETS.DATA_LIST);
    }

    const lastRow = sheet.getLastRow();
    const keyRowMap = {};
    if (lastRow >= 1) {
      const keys = sheet.getRange(1, 1, lastRow, 1).getValues();
      keys.forEach((r, idx) => {
        const k = String(r[0] || '').trim().toUpperCase();
        if (k) keyRowMap[k] = idx + 1;
      });
    }

    Object.keys(updates).forEach((key) => {
      if (keyRowMap[key]) {
        sheet.getRange(keyRowMap[key], 2).setValue(updates[key]);
      } else {
        sheet.appendRow([key, updates[key], 'ตั้งค่าผ่าน Admin Panel']);
      }
    });
    SpreadsheetApp.flush();

    writeAuditLog(
      adminName,
      'UPDATE_CONFIG',
      'data_list',
      `พิกัด: ${updates.TARGET_COORDS} | รัศมี: ${maxDistance}ม. | กะ: ${shifts.length} รายการ${newPin ? ' | เปลี่ยนรหัส PIN แล้ว' : ''}`,
      String(settings.reason || 'ปรับปรุงค่าตั้งค่าระบบผ่าน Admin Panel')
    );

    return {
      success: true,
      pinChanged: Boolean(newPin),
      message: 'บันทึกการตั้งค่าระบบเรียบร้อยแล้ว'
    };
  } catch (error) {
    Logger.log('❌ adminUpdateSettings Error: ' + error.message);
    throw new Error(error.message);
  } finally {
    if (locked) lock.releaseLock();
  }
}

// ----------------------------------------------------------------------------
// 11.3 Web Admin Panel: แก้ไขเวลาย้อนหลัง (Manual Override) และอนุมัติลา/แลกเวร
// ----------------------------------------------------------------------------

/**
 * ดึงรายชื่อเจ้าหน้าที่ที่มีการเข้างานค้างอยู่ (ยังไม่ได้ลงเวลาออกภายใน 48 ชม.) เพื่อให้หัวหน้ากดลงเวลาย้อนหลังได้ง่าย
 * @param {string} pin
 * @returns {Array<Object>}
 */
function adminGetOpenCheckIns(pin) {
  try {
    requireValidAdminPin(pin);
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.DATA_CHECK);
    if (!sheet || sheet.getLastRow() < 2) return [];

    const numCols = Math.min(sheet.getLastColumn(), 13);
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, numCols).getValues();
    const latestByUser = {};

    rows.forEach((row) => {
      const ts = new Date(row[0]);
      const name = String(row[1] || '').trim();
      const type = String(row[2] || '').trim();
      const shift = numCols >= 4 ? String(row[3] || '').trim() : 'ปกติ';
      if (!name || isNaN(ts.getTime())) return;
      if (type !== 'เข้างาน' && type !== 'ออกงาน') return;
      if (!latestByUser[name] || ts.getTime() >= latestByUser[name].timestamp.getTime()) {
        latestByUser[name] = { timestamp: ts, checkType: type, shift: shift };
      }
    });

    const nowMs = Date.now();
    const openList = [];
    Object.keys(latestByUser).forEach((name) => {
      const rec = latestByUser[name];
      if (rec.checkType !== 'เข้างาน') return;
      const hoursDiff = (nowMs - rec.timestamp.getTime()) / (1000 * 60 * 60);
      if (hoursDiff <= 72) {
        openList.push({
          name: name,
          shift: rec.shift || 'ปกติ',
          checkInDateYmd: Utilities.formatDate(rec.timestamp, TIMEZONE, 'yyyy-MM-dd'),
          checkInDisplay: `${formatThaiShortDate(rec.timestamp)} ${Utilities.formatDate(rec.timestamp, TIMEZONE, 'HH:mm น.')}`,
          hoursElapsed: Math.round(hoursDiff * 10) / 10
        });
      }
    });

    return openList.sort((a, b) => b.hoursElapsed - a.hoursElapsed);
  } catch (error) {
    Logger.log('❌ adminGetOpenCheckIns Error: ' + error.message);
    throw new Error(error.message);
  }
}

/**
 * บันทึกเวลาเข้า/ออกย้อนหลังโดยผู้บริหาร (Manual Override + Audit Log + Telegram)
 * @param {string} pin
 * @param {string} adminName
 * @param {Object} payload { name, checkType, dateStr, timeStr, shift, reason }
 */
function adminManualOverride(pin, adminName, payload) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    requireValidAdminPin(pin);
    lock.waitLock(15000);
    locked = true;

    const cleanAdmin = String(adminName || '').trim();
    if (!cleanAdmin) throw new Error('กรุณาระบุชื่อผู้บริหาร/หัวหน้างานผู้ดำเนินการ');

    const name = String(payload.name || '').trim();
    const checkType = String(payload.checkType || 'ออกงาน').trim();
    const dateStr = String(payload.dateStr || '').trim();
    const timeStr = String(payload.timeStr || '').trim();
    const shift = String(payload.shift || 'ปกติ').trim();
    const reason = String(payload.reason || '').trim();

    if (!name) throw new Error('กรุณาเลือกชื่อเจ้าหน้าที่');
    if (!['เข้างาน', 'ออกงาน'].includes(checkType)) throw new Error('ประเภทการลงเวลาไม่ถูกต้อง');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
    if (!/^\d{2}:\d{2}$/.test(timeStr)) throw new Error('รูปแบบเวลาไม่ถูกต้อง (HH:mm)');
    if (!reason) throw new Error('กรุณาระบุเหตุผลการแก้ไขเวลาย้อนหลัง');

    const overrideDate = new Date(`${dateStr}T${timeStr}:00+07:00`);
    if (isNaN(overrideDate.getTime())) throw new Error('วัน-เวลาไม่ถูกต้อง');

    const config = getConfigValues();
    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.DATA_CHECK);
    if (!sheet) {
      initializeSheets();
      sheet = ss.getSheetByName(SHEETS.DATA_CHECK);
    }

    // หากเป็นการลงเวลา "ออกงาน" ย้อนหลัง ให้ค้นหาเวลาเข้างานล่าสุดก่อนเวลาที่ระบุเพื่อคำนวณระยะเวลาทำงาน
    let workTimeDisplay = '';
    if (checkType === 'ออกงาน' && sheet.getLastRow() >= 2) {
      const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
      let matchedCheckIn = null;
      for (let i = rows.length - 1; i >= 0; i--) {
        if (String(rows[i][1] || '').trim() === name && String(rows[i][2] || '').trim() === 'เข้างาน') {
          const ts = new Date(rows[i][0]);
          if (!isNaN(ts.getTime()) && ts.getTime() <= overrideDate.getTime()) {
            const hrs = (overrideDate.getTime() - ts.getTime()) / (1000 * 60 * 60);
            if (hrs <= 36) {
              matchedCheckIn = ts;
              break;
            }
          }
        }
      }
      if (matchedCheckIn) {
        workTimeDisplay = calculateWorkTime(matchedCheckIn, overrideDate).display;
      }
    }

    const rowData = [
      overrideDate,
      name,
      checkType,
      shift,
      config.targetLatitude,
      config.targetLongitude,
      0,
      'แก้ไขโดยผู้บริหาร',
      '',
      workTimeDisplay,
      `ลงเวลาย้อนหลังโดย ${cleanAdmin}: ${reason}`,
      'ADMIN-OVERRIDE',
      ''
    ];

    sheet.appendRow(rowData);
    SpreadsheetApp.flush();

    const dateTimeDisplay = `${formatThaiShortDate(overrideDate)} เวลา ${timeStr} น.`;
    writeAuditLog(
      cleanAdmin,
      'MANUAL_OVERRIDE',
      name,
      `ลงเวลา "${checkType}" ย้อนหลัง ณ ${dateTimeDisplay} (กะ: ${shift}${workTimeDisplay ? ', รวม: ' + workTimeDisplay : ''})`,
      reason
    );

    // แจ้งเตือน Telegram
    try {
      let msg = `🛠️ <b>บันทึกเวลาย้อนหลังโดยผู้บริหาร</b>\n`;
      msg += `👤 <b>เจ้าหน้าที่:</b> ${escapeHtml(name)}\n`;
      msg += `📌 <b>ประเภท:</b> ${escapeHtml(checkType)} (กะ: ${escapeHtml(shift)})\n`;
      msg += `🕒 <b>วัน-เวลาที่บันทึก:</b> ${escapeHtml(dateTimeDisplay)}\n`;
      if (workTimeDisplay) {
        msg += `⏱️ <b>ระยะเวลาทำงาน:</b> ${escapeHtml(workTimeDisplay)}\n`;
      }
      msg += `📝 <b>เหตุผล:</b> ${escapeHtml(reason)}\n`;
      msg += `👮 <b>ผู้ดำเนินการ:</b> ${escapeHtml(cleanAdmin)}`;
      sendTelegramHtmlMessage(msg, true);
    } catch (tgErr) {
      Logger.log('⚠️ Manual Override Telegram Error: ' + tgErr.message);
    }

    return {
      success: true,
      message: `บันทึก${checkType}ย้อนหลังให้ "${name}" ณ ${dateTimeDisplay} เรียบร้อยแล้ว`,
      workTime: workTimeDisplay
    };
  } catch (error) {
    Logger.log('❌ adminManualOverride Error: ' + error.message);
    throw new Error(error.message);
  } finally {
    if (locked) lock.releaseLock();
  }
}

/**
 * ดึงรายการคำขอแจ้งลา / ขอแลกเวร สำหรับผู้บริหารพิจารณาอนุมัติ
 * @param {string} pin
 * @param {string} [statusFilter] 'รออนุมัติ' หรือ 'ทั้งหมด'
 * @returns {Array<Object>}
 */
function adminGetLeaveRequests(pin, statusFilter) {
  try {
    requireValidAdminPin(pin);
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.LEAVE_REQUESTS);
    if (!sheet || sheet.getLastRow() < 2) return [];

    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
    const list = [];
    const filter = String(statusFilter || 'ทั้งหมด').trim();

    for (let i = rows.length - 1; i >= 0; i--) {
      const status = String(rows[i][7] || 'รออนุมัติ').trim();
      if (filter !== 'ทั้งหมด' && status !== filter) continue;

      const leaveYmd = normalizeDateCellToYmd(rows[i][2]);
      let thaiDate = leaveYmd;
      if (/^\d{4}-\d{2}-\d{2}$/.test(leaveYmd)) {
        const p = leaveYmd.split('-');
        thaiDate = formatThaiShortDate(new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12, 0, 0));
      }

      list.push({
        requestId: String(rows[i][0] || ''),
        leaveDate: leaveYmd,
        thaiDate: thaiDate,
        name: String(rows[i][3] || '').trim(),
        leaveType: String(rows[i][4] || '').trim(),
        substituteName: String(rows[i][5] || '').trim(),
        reason: String(rows[i][6] || '').trim(),
        status: status
      });
      if (list.length >= 60) break;
    }

    return list;
  } catch (error) {
    Logger.log('❌ adminGetLeaveRequests Error: ' + error.message);
    throw new Error(error.message);
  }
}

/**
 * อนุมัติ หรือ ไม่อนุมัติ คำขอแจ้งลา/แลกเวร พร้อมแจ้งเตือน Telegram และบันทึก audit_log
 * @param {string} pin
 * @param {string} adminName
 * @param {string} requestId
 * @param {string} newStatus 'อนุมัติ' | 'ไม่อนุมัติ'
 * @param {string} [remark]
 */
function adminUpdateLeaveStatus(pin, adminName, requestId, newStatus, remark) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    requireValidAdminPin(pin);
    lock.waitLock(10000);
    locked = true;

    const cleanStatus = newStatus === 'อนุมัติ' ? 'อนุมัติ' : 'ไม่อนุมัติ';
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.LEAVE_REQUESTS);
    if (!sheet || sheet.getLastRow() < 2) throw new Error('ไม่พบข้อมูลคำขอแจ้งลา');

    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
    let targetRowIdx = -1;
    let targetRow = null;
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === String(requestId || '').trim()) {
        targetRowIdx = i + 2;
        targetRow = rows[i];
        break;
      }
    }

    if (targetRowIdx === -1) throw new Error('ไม่พบรหัสคำขอ ' + requestId);

    const oldStatus = String(targetRow[7] || 'รออนุมัติ');
    const staffName = String(targetRow[3] || '');
    const leaveType = String(targetRow[4] || '');
    const leaveYmd = normalizeDateCellToYmd(targetRow[2]);

    sheet.getRange(targetRowIdx, 8).setValue(cleanStatus);
    SpreadsheetApp.flush();

    writeAuditLog(
      adminName,
      'UPDATE_LEAVE_STATUS',
      staffName,
      `คำขอ ${requestId} (${leaveType} วันที่ ${leaveYmd}): ${oldStatus} -> ${cleanStatus}`,
      String(remark || 'พิจารณาคำขอผ่าน Admin Panel')
    );

    try {
      const icon = cleanStatus === 'อนุมัติ' ? '✅' : '❌';
      let msg = `${icon} <b>ผลการพิจารณาคำขอ${escapeHtml(leaveType)}</b>\n`;
      msg += `🆔 <b>รหัส:</b> <code>${escapeHtml(requestId)}</code>\n`;
      msg += `👤 <b>ผู้แจ้ง:</b> ${escapeHtml(staffName)}\n`;
      msg += `📅 <b>วันที่:</b> ${escapeHtml(leaveYmd)}\n`;
      msg += `📌 <b>ผลพิจารณา:</b> <b>${escapeHtml(cleanStatus)}</b> (โดย ${escapeHtml(adminName || 'ผู้บริหาร')})`;
      if (remark) msg += `\n💬 <b>หมายเหตุ:</b> ${escapeHtml(remark)}`;
      sendTelegramHtmlMessage(msg, true);
    } catch (tgErr) {
      Logger.log('⚠️ Leave Status Telegram Error: ' + tgErr.message);
    }

    return { success: true, message: `อัปเดตสถานะคำขอ ${requestId} เป็น "${cleanStatus}" แล้ว` };
  } catch (error) {
    Logger.log('❌ adminUpdateLeaveStatus Error: ' + error.message);
    throw new Error(error.message);
  } finally {
    if (locked) lock.releaseLock();
  }
}

/**
 * ดึงประวัติการแก้ไขระบบล่าสุดจากชีต audit_log
 * @param {string} pin
 * @param {number} [limit]
 * @returns {Array<Object>}
 */
function adminGetAuditLogs(pin, limit) {
  try {
    requireValidAdminPin(pin);
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.AUDIT_LOG);
    if (!sheet || sheet.getLastRow() < 2) return [];

    const maxRows = Number(limit) || 50;
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
    const list = [];

    for (let i = rows.length - 1; i >= 0; i--) {
      const ts = new Date(rows[i][0]);
      list.push({
        timestamp: isNaN(ts.getTime())
          ? String(rows[i][0] || '')
          : `${formatThaiShortDate(ts)} ${Utilities.formatDate(ts, TIMEZONE, 'HH:mm:ss')}`,
        adminName: String(rows[i][1] || ''),
        action: String(rows[i][2] || ''),
        targetUser: String(rows[i][3] || ''),
        details: String(rows[i][4] || ''),
        reason: String(rows[i][5] || '')
      });
      if (list.length >= maxRows) break;
    }

    return list;
  } catch (error) {
    Logger.log('❌ adminGetAuditLogs Error: ' + error.message);
    throw new Error(error.message);
  }
}

// ============================================================================
// 12. รายงานเอกสารราชการรายเดือนและการดูแลรักษาระบบระยะยาว (เฟส 5)
// ============================================================================

/**
 * API ดึงรายงานสรุปการปฏิบัติงานประจำเดือนสำหรับออกเอกสารราชการ (A4 PDF / CSV)
 * รองรับการดึงข้อมูลจากทั้งชีต data_check และชีตสำรองรายปีงบประมาณ (archive_FY...) อัตโนมัติ
 * @param {string} pin รหัส PIN ผู้บริหาร
 * @param {number} buddhistYear ปี พ.ศ. เช่น 2569
 * @param {number} monthNumber เดือน 1-12
 * @returns {Object} ข้อมูลสรุปรายบุคคล, ยอดรวม และบันทึกดิบของเดือนนั้น
 */
function getMonthlyOfficialReport(pin, buddhistYear, monthNumber) {
  try {
    requireValidAdminPin(pin);

    const now = new Date();
    const ceYear = (Number(buddhistYear) > 2400)
      ? Number(buddhistYear) - 543
      : now.getFullYear();
    const month = (Number(monthNumber) >= 1 && Number(monthNumber) <= 12)
      ? Number(monthNumber)
      : (now.getMonth() + 1);

    const startDate = new Date(ceYear, month - 1, 1, 0, 0, 0);
    const endDate = new Date(ceYear, month, 0, 23, 59, 59); // วันสุดท้ายของเดือน
    const daysInMonth = endDate.getDate();

    const startStr = Utilities.formatDate(startDate, TIMEZONE, 'yyyy-MM-dd');
    const endStr = Utilities.formatDate(endDate, TIMEZONE, 'yyyy-MM-dd');
    const todayStr = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd');

    // จำนวนวันในเดือนที่ผ่านมาแล้ว (ใช้คำนวณวันขาดไม่ให้นับวันที่ในอนาคต)
    let evaluatedDays = daysInMonth;
    if (todayStr < startStr) {
      evaluatedDays = 0;
    } else if (todayStr >= startStr && todayStr <= endStr) {
      evaluatedDays = parseInt(todayStr.split('-')[2], 10);
    }

    const config = getConfigValues();
    const ss = getSpreadsheet();
    const staffList = getNames();

    const statsMap = {};
    const teamSet = new Set();

    staffList.forEach((s) => {
      if (s.team) teamSet.add(s.team);
      statsMap[s.name] = {
        name: s.name,
        position: s.position || '-',
        team: s.team || '-',
        shiftsWorked: 0,
        workDatesSet: new Set(),
        offSiteCount: 0,
        totalMinutes: 0,
        onTimeCount: 0,
        lateCount: 0,
        otCount: 0,
        forgotCheckoutCount: 0,
        leaveDatesSet: new Set(),
        leaveCount: 0
      };
    });

    // รวมข้อมูลจาก data_check และชีต archive_FY* (กรณีเรียกดูเดือนของปีงบประมาณเก่า)
    const sourceSheets = [];
    const mainSheet = ss.getSheetByName(SHEETS.DATA_CHECK);
    if (mainSheet) sourceSheets.push(mainSheet);

    ss.getSheets().forEach((sh) => {
      if (sh.getName().indexOf('archive_FY') === 0) {
        sourceSheets.push(sh);
      }
    });

    const logsByUser = {};
    const rawLogs = [];

    sourceSheets.forEach((sheet) => {
      if (sheet.getLastRow() < 2) return;
      const numCols = Math.min(sheet.getLastColumn(), 13);
      const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, numCols).getValues();

      rows.forEach((row) => {
        const ts = new Date(row[0]);
        if (isNaN(ts.getTime())) return;
        const ymd = Utilities.formatDate(ts, TIMEZONE, 'yyyy-MM-dd');
        if (ymd < startStr || ymd > endStr) return;

        const name = String(row[1] || '').trim();
        const checkType = String(row[2] || '').trim();
        const shift = numCols >= 4 ? String(row[3] || '').trim() : '';
        const distance = numCols >= 7 ? parseFloat(row[6]) : 0;
        const status = numCols >= 8 ? String(row[7] || '').trim() : '';
        const workDuration = numCols >= 10 ? String(row[9] || '').trim() : '';
        const noteChecklist = numCols >= 11 ? String(row[10] || '').trim() : '';
        if (!name) return;

        if (!statsMap[name]) {
          statsMap[name] = {
            name: name, position: '-', team: '-',
            shiftsWorked: 0, workDatesSet: new Set(), offSiteCount: 0,
            totalMinutes: 0, onTimeCount: 0, lateCount: 0, otCount: 0,
            forgotCheckoutCount: 0, leaveDatesSet: new Set(), leaveCount: 0
          };
        }

        if (!logsByUser[name]) logsByUser[name] = [];
        logsByUser[name].push({
          timestamp: ts,
          ymd: ymd,
          checkType: checkType,
          status: status,
          workDuration: workDuration
        });

        rawLogs.push({
          timestampMs: ts.getTime(),
          dateDisplay: formatThaiShortDate(ts),
          timeDisplay: Utilities.formatDate(ts, TIMEZONE, 'HH:mm:ss'),
          name: name,
          checkType: checkType,
          shift: shift || '-',
          distance: isNaN(distance) ? 0 : distance,
          status: status || '-',
          workDuration: workDuration || '-',
          noteChecklist: noteChecklist || '-'
        });
      });
    });

    rawLogs.sort((a, b) => a.timestampMs - b.timestampMs);

    // ประมวลผลสถิติรายบุคคล
    Object.keys(logsByUser).forEach((name) => {
      const logs = logsByUser[name].sort((a, b) => a.timestamp - b.timestamp);
      const st = statsMap[name];
      let openCheckIn = null;

      logs.forEach((log) => {
        if (log.checkType === 'เข้างาน') {
          if (openCheckIn) st.forgotCheckoutCount++;
          st.shiftsWorked++;
          st.workDatesSet.add(log.ymd);
          if (log.status.indexOf('สาย') !== -1) st.lateCount++;
          else st.onTimeCount++;
          openCheckIn = log;
        } else if (log.checkType === 'ออกงาน') {
          let mins = parseThaiDurationToMinutes(log.workDuration);
          if (mins === 0 && openCheckIn) {
            mins = Math.round(Math.max(0, log.timestamp - openCheckIn.timestamp) / (1000 * 60));
          }
          st.totalMinutes += mins;
          if (log.status.indexOf('ล่วงเวลา') !== -1 || log.status.indexOf('OT') !== -1) {
            st.otCount++;
          }
          openCheckIn = null;
        } else if (log.checkType === 'ปฏิบัติงานนอกสถานที่') {
          st.shiftsWorked++;
          st.offSiteCount++;
          st.workDatesSet.add(log.ymd);
          st.onTimeCount++;
        }
      });

      if (openCheckIn) {
        const hrs = (Date.now() - openCheckIn.timestamp.getTime()) / (1000 * 60 * 60);
        if (hrs > 24) st.forgotCheckoutCount++;
      }
    });

    // ประมวลผลวันลา / แลกเวรจากชีต leave_requests
    const leaveSheet = ss.getSheetByName(SHEETS.LEAVE_REQUESTS);
    if (leaveSheet && leaveSheet.getLastRow() >= 2) {
      const lRows = leaveSheet.getRange(2, 1, leaveSheet.getLastRow() - 1, Math.min(leaveSheet.getLastColumn(), 8)).getValues();
      lRows.forEach((r) => {
        const ymd = normalizeDateCellToYmd(r[2]);
        const name = String(r[3] || '').trim();
        const status = r.length >= 8 ? String(r[7] || '').trim() : '';
        if (!ymd || !name || ymd < startStr || ymd > endStr || status === 'ไม่อนุมัติ') return;
        if (statsMap[name]) {
          statsMap[name].leaveDatesSet.add(ymd);
          statsMap[name].leaveCount++;
        }
      });
    }

    // สรุปเป็นอาร์เรย์สำหรับแสดงตาราง
    const rowsOutput = Object.values(statsMap).map((st) => {
      const coveredDays = new Set([...st.workDatesSet, ...st.leaveDatesSet]).size;
      const absentDays = Math.max(0, evaluatedDays - coveredDays);
      return {
        name: st.name,
        position: st.position,
        team: st.team,
        shiftsWorked: st.shiftsWorked,
        workDays: st.workDatesSet.size,
        offSiteCount: st.offSiteCount,
        totalMinutes: st.totalMinutes,
        totalHoursDisplay: formatMinutesToThaiHours(st.totalMinutes),
        totalHoursDecimal: Math.round((st.totalMinutes / 60) * 100) / 100,
        onTimeCount: st.onTimeCount,
        lateCount: st.lateCount,
        otCount: st.otCount,
        leaveCount: st.leaveCount,
        absentDays: absentDays,
        forgotCheckoutCount: st.forgotCheckoutCount
      };
    }).sort((a, b) => a.name.localeCompare(b.name, 'th'));

    const totals = rowsOutput.reduce((acc, r) => {
      acc.shiftsWorked += r.shiftsWorked;
      acc.workDays += r.workDays;
      acc.offSiteCount += r.offSiteCount;
      acc.totalMinutes += r.totalMinutes;
      acc.onTimeCount += r.onTimeCount;
      acc.lateCount += r.lateCount;
      acc.otCount += r.otCount;
      acc.leaveCount += r.leaveCount;
      acc.absentDays += r.absentDays;
      acc.forgotCheckoutCount += r.forgotCheckoutCount;
      return acc;
    }, {
      shiftsWorked: 0, workDays: 0, offSiteCount: 0, totalMinutes: 0,
      onTimeCount: 0, lateCount: 0, otCount: 0, leaveCount: 0,
      absentDays: 0, forgotCheckoutCount: 0
    });
    totals.totalHoursDisplay = formatMinutesToThaiHours(totals.totalMinutes);
    totals.totalHoursDecimal = Math.round((totals.totalMinutes / 60) * 100) / 100;

    return {
      meta: {
        agencyName: config.agencyName,
        monthNumber: month,
        monthName: THAI_MONTHS[month - 1],
        buddhistYear: ceYear + 543,
        startStr: startStr,
        endStr: endStr,
        daysInMonth: daysInMonth,
        evaluatedDays: evaluatedDays,
        generatedAtThai: `${formatThaiFullDate(now)} เวลา ${Utilities.formatDate(now, TIMEZONE, 'HH:mm น.')}`,
        teams: Array.from(teamSet).sort(),
        imageRetentionDays: config.imageRetentionDays
      },
      totals: totals,
      rows: rowsOutput,
      rawLogs: rawLogs
    };
  } catch (error) {
    Logger.log('❌ getMonthlyOfficialReport Error: ' + error.message);
    throw new Error(error.message || 'ไม่สามารถสร้างรายงานประจำเดือนได้');
  }
}

// ----------------------------------------------------------------------------
// 12.1 ระบบดูแลรักษาระยะยาวอัตโนมัติ (Drive Auto-Cleanup & Yearly Archive)
// ----------------------------------------------------------------------------

/**
 * ลบภาพถ่ายหลักฐานบน Google Drive ที่เก่าเกินจำนวนวัน IMAGE_RETENTION_DAYS อัตโนมัติ
 * (ย้ายลงถังขยะ Drive อย่างปลอดภัย กู้คืนได้ภายใน 30 วันตามนโยบาย Google Drive)
 * @param {string} [triggeredBy] ชื่อผู้สั่งงาน หรือ 'Auto-Trigger'
 * @returns {Object} สรุปจำนวนไฟล์และโฟลเดอร์ที่ทำความสะอาด
 */
function cleanupExpiredDriveImages(triggeredBy) {
  try {
    const cfg = getSecretConfig();
    if (!cfg.DRIVE_FOLDER_ID || cfg.DRIVE_FOLDER_ID === 'YOUR_DRIVE_FOLDER_ID_HERE') {
      return { success: false, message: 'ยังไม่ได้ตั้งค่า DRIVE_FOLDER_ID' };
    }

    const appConfig = getConfigValues();
    // กำหนดขั้นต่ำปลอดภัย 30 วัน เพื่อป้องกันการตั้งค่าผิดพลาดแล้วลบภาพใหม่
    const retentionDays = Math.max(30, Number(appConfig.imageRetentionDays) || 180);
    const cutoffMs = Date.now() - (retentionDays * 24 * 60 * 60 * 1000);

    const rootFolder = DriveApp.getFolderById(cfg.DRIVE_FOLDER_ID);
    const stats = { trashedFiles: 0, removedFolders: 0 };

    cleanupFolderRecursive(rootFolder, cutoffMs, stats, true);

    const actor = triggeredBy || 'Auto-Trigger (Monthly Cleanup)';
    const msgText = `ล้างภาพถ่ายเก่าเกิน ${retentionDays} วันเสร็จสิ้น: ย้ายลงถังขยะ ${stats.trashedFiles} ไฟล์, ลบโฟลเดอร์ว่าง ${stats.removedFolders} โฟลเดอร์`;
    Logger.log('🧹 ' + msgText);

    if (stats.trashedFiles > 0 || triggeredBy) {
      writeAuditLog(actor, 'DRIVE_AUTO_CLEANUP', 'Google Drive', msgText, `นโยบายเก็บภาพ ${retentionDays} วัน`);
    }

    if (stats.trashedFiles > 0) {
      try {
        const tgMsg = `🧹 <b>รายงานการดูแลพื้นที่ Google Drive อัตโนมัติ</b>\n` +
          `🏥 <b>${escapeHtml(appConfig.agencyName)}</b>\n` +
          `• นโยบายเก็บภาพถ่าย: <b>${retentionDays} วัน</b>\n` +
          `• ย้ายไฟล์ภาพเก่าลงถังขยะแล้ว: <b>${stats.trashedFiles} ไฟล์</b>\n` +
          `• ลบโฟลเดอร์ย่อยที่ว่าง: <b>${stats.removedFolders} โฟลเดอร์</b>`;
        sendTelegramHtmlMessage(tgMsg, true);
      } catch (e) {}
    }

    return {
      success: true,
      retentionDays: retentionDays,
      trashedFiles: stats.trashedFiles,
      removedFolders: stats.removedFolders,
      message: msgText
    };
  } catch (error) {
    Logger.log('❌ cleanupExpiredDriveImages Error: ' + error.message);
    throw new Error('ล้างภาพถ่ายเก่าไม่สำเร็จ: ' + error.message);
  }
}

/**
 * ฟังก์ชันช่วยไล่ตรวจสอบและย้ายไฟล์เก่าลงถังขยะแบบ Recursive ในโฟลเดอร์ปี/เดือน
 * @param {GoogleAppsScript.Drive.Folder} folder
 * @param {number} cutoffMs
 * @param {Object} stats
 * @param {boolean} isRoot
 */
function cleanupFolderRecursive(folder, cutoffMs, stats, isRoot) {
  const files = folder.getFiles();
  while (files.hasNext()) {
    const file = files.next();
    if (file.getDateCreated().getTime() < cutoffMs) {
      file.setTrashed(true);
      stats.trashedFiles++;
    }
  }

  const subFolders = folder.getFolders();
  while (subFolders.hasNext()) {
    const sub = subFolders.next();
    cleanupFolderRecursive(sub, cutoffMs, stats, false);
  }

  // หากไม่ใช่โฟลเดอร์หลัก และไม่มีไฟล์หรือโฟลเดอร์ย่อยหลงเหลือแล้ว ให้ย้ายโฟลเดอร์ว่างลงถังขยะ
  if (!isRoot && !folder.getFiles().hasNext() && !folder.getFolders().hasNext()) {
    folder.setTrashed(true);
    stats.removedFolders++;
  }
}

/**
 * แยกเก็บข้อมูลลงเวลาเก่าตามปีงบประมาณไทย (1 ต.ค. – 30 ก.ย.) ไปไว้ในชีตสำรอง archive_FYxxxx
 * เพื่อให้ชีต data_check ทำงานรวดเร็วตลอดเวลา
 * @param {number} [fiscalYearThai] ปีงบประมาณ พ.ศ. (เช่น 2569 = 1 ต.ค. 2568 - 30 ก.ย. 2569) หากไม่ระบุจะเลือกปีงบประมาณก่อนหน้า
 * @param {string} [triggeredBy]
 * @returns {Object}
 */
function archiveFiscalYearData(fiscalYearThai, triggeredBy) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    lock.waitLock(20000);
    locked = true;

    const now = new Date();
    const nowCeYear = now.getFullYear();
    const nowMonth = now.getMonth() + 1;
    // ปีงบประมาณปัจจุบัน (พ.ศ.): ต.ค.–ธ.ค. นับเป็นปีงบประมาณถัดไป
    const currentFiscalYearThai = (nowMonth >= 10) ? (nowCeYear + 544) : (nowCeYear + 543);
    const targetFyThai = (Number(fiscalYearThai) > 2400)
      ? Number(fiscalYearThai)
      : (currentFiscalYearThai - 1);

    // คำนวณช่วงวันที่ของปีงบประมาณเป้าหมาย (1 ต.ค. (FY-1) ถึง 30 ก.ย. FY)
    const fyEndCe = targetFyThai - 543;
    const fyStartStr = `${fyEndCe - 1}-10-01`;
    const fyEndStr = `${fyEndCe}-09-30`;

    const ss = getSpreadsheet();
    const dataSheet = ss.getSheetByName(SHEETS.DATA_CHECK);
    if (!dataSheet || dataSheet.getLastRow() < 2) {
      return {
        success: true,
        archivedCount: 0,
        fiscalYearThai: targetFyThai,
        message: `ไม่พบข้อมูลในชีต data_check สำหรับปีงบประมาณ ${targetFyThai}`
      };
    }

    const numCols = Math.max(dataSheet.getLastColumn(), 13);
    const headers = dataSheet.getRange(1, 1, 1, numCols).getValues()[0];
    const allRows = dataSheet.getRange(2, 1, dataSheet.getLastRow() - 1, numCols).getValues();

    const rowsToArchive = [];
    const rowsToKeep = [];

    allRows.forEach((row) => {
      const ts = new Date(row[0]);
      if (isNaN(ts.getTime())) {
        rowsToKeep.push(row);
        return;
      }
      const ymd = Utilities.formatDate(ts, TIMEZONE, 'yyyy-MM-dd');
      if (ymd >= fyStartStr && ymd <= fyEndStr) {
        rowsToArchive.push(row);
      } else {
        rowsToKeep.push(row);
      }
    });

    if (rowsToArchive.length === 0) {
      return {
        success: true,
        archivedCount: 0,
        fiscalYearThai: targetFyThai,
        message: `ไม่พบรายการลงเวลาในช่วงปีงบประมาณ ${targetFyThai} (${fyStartStr} ถึง ${fyEndStr}) ใน data_check`
      };
    }

    // 1. สร้างหรือเปิดชีตสำรอง archive_FYxxxx และเขียนข้อมูลลงไปก่อน (ปลอดภัยสูงสุด)
    const archiveSheetName = `archive_FY${targetFyThai}`;
    let archiveSheet = ss.getSheetByName(archiveSheetName);
    if (!archiveSheet) {
      archiveSheet = ss.insertSheet(archiveSheetName);
      const hRange = archiveSheet.getRange(1, 1, 1, headers.length);
      hRange.setValues([headers]);
      hRange.setFontWeight('bold');
      hRange.setBackground('#fef3c7');
      archiveSheet.setFrozenRows(1);
    }

    const startAppendRow = archiveSheet.getLastRow() + 1;
    archiveSheet.getRange(startAppendRow, 1, rowsToArchive.length, numCols).setValues(rowsToArchive);
    SpreadsheetApp.flush();

    // 2. เมื่อข้อมูลถูกบันทึกลงชีตสำรองสมบูรณ์แล้ว จึงอัปเดตชีต data_check ให้เหลือเฉพาะแถวที่ต้องเก็บไว้
    const totalExistingRows = dataSheet.getLastRow() - 1;
    dataSheet.getRange(2, 1, totalExistingRows, numCols).clearContent();
    if (rowsToKeep.length > 0) {
      dataSheet.getRange(2, 1, rowsToKeep.length, numCols).setValues(rowsToKeep);
    }
    SpreadsheetApp.flush();

    const actor = triggeredBy || 'System Archive';
    const msgText = `แยกเก็บข้อมูลปีงบประมาณ ${targetFyThai} จำนวน ${rowsToArchive.length} แถว ไปยังชีต "${archiveSheetName}" เรียบร้อยแล้ว (คงเหลือใน data_check ${rowsToKeep.length} แถว)`;
    Logger.log('📦 ' + msgText);

    writeAuditLog(actor, 'YEARLY_ARCHIVE', archiveSheetName, msgText, `ช่วง ${fyStartStr} ถึง ${fyEndStr}`);

    try {
      const appConfig = getConfigValues();
      const tgMsg = `📦 <b>รายงานการแยกเก็บข้อมูลรายปีงบประมาณ (Yearly Archive)</b>\n` +
        `🏥 <b>${escapeHtml(appConfig.agencyName)}</b>\n` +
        `• ปีงบประมาณ: <b>พ.ศ. ${targetFyThai}</b> (${fyStartStr} ถึง ${fyEndStr})\n` +
        `• ย้ายไปชีตสำรอง: <code>${escapeHtml(archiveSheetName)}</code> (<b>${rowsToArchive.length} แถว</b>)\n` +
        `• คงเหลือใน data_check: <b>${rowsToKeep.length} แถว</b>`;
      sendTelegramHtmlMessage(tgMsg, true);
    } catch (e) {}

    return {
      success: true,
      archivedCount: rowsToArchive.length,
      remainingCount: rowsToKeep.length,
      archiveSheetName: archiveSheetName,
      fiscalYearThai: targetFyThai,
      message: msgText
    };
  } catch (error) {
    Logger.log('❌ archiveFiscalYearData Error: ' + error.message);
    throw new Error('แยกเก็บข้อมูลรายปีงบประมาณไม่สำเร็จ: ' + error.message);
  } finally {
    if (locked) lock.releaseLock();
  }
}

/**
 * API สั่งล้างภาพถ่ายเก่าเกินกำหนดจากหน้าเว็บ (ตรวจสอบ PIN)
 */
function adminRunDriveCleanup(pin, adminName) {
  requireValidAdminPin(pin);
  return cleanupExpiredDriveImages(adminName || 'ผู้บริหาร');
}

/**
 * API สั่งแยกเก็บข้อมูลรายปีงบประมาณจากหน้าเว็บ (ตรวจสอบ PIN)
 */
function adminRunFiscalArchive(pin, adminName, fiscalYearThai) {
  requireValidAdminPin(pin);
  return archiveFiscalYearData(fiscalYearThai, adminName || 'ผู้บริหาร');
}

// ============================================================================
// 13. ฟังก์ชันคำนวณและยูทิลิตี้ (Utilities)
// ============================================================================

/**
 * แปลงค่าวันที่จากเซลล์ Google Sheets (ทั้ง Date object และ String) เป็น 'yyyy-MM-dd'
 * @param {*} cellValue
 * @returns {string}
 */
function normalizeDateCellToYmd(cellValue) {
  if (!cellValue) return '';
  if (cellValue instanceof Date && !isNaN(cellValue.getTime())) {
    return Utilities.formatDate(cellValue, TIMEZONE, 'yyyy-MM-dd');
  }
  const str = String(cellValue).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, TIMEZONE, 'yyyy-MM-dd');
  }
  return '';
}

/**
 * แปลงข้อความระยะเวลาไทย เช่น "8 ชั่วโมง 15 นาที 30 วินาที" เป็นจำนวนนาทีรวม
 * @param {string} durationStr
 * @returns {number}
 */
function parseThaiDurationToMinutes(durationStr) {
  if (!durationStr) return 0;
  const str = String(durationStr);
  const hMatch = str.match(/(\d+)\s*ชั่วโมง/);
  const mMatch = str.match(/(\d+)\s*นาที/);
  const sMatch = str.match(/(\d+)\s*วินาที/);
  const h = hMatch ? parseInt(hMatch[1], 10) : 0;
  const m = mMatch ? parseInt(mMatch[1], 10) : 0;
  const s = sMatch ? parseInt(sMatch[1], 10) : 0;
  return (h * 60) + m + Math.round(s / 60);
}

/**
 * แปลงจำนวนนาทีรวมเป็นข้อความ "X ชม. Y นาที"
 * @param {number} totalMinutes
 * @returns {string}
 */
function formatMinutesToThaiHours(totalMinutes) {
  const mins = Math.max(0, Math.round(Number(totalMinutes) || 0));
  const h = Math.floor(mins / 60);
  const m = mins % 60;
  return `${h} ชม. ${m} นาที`;
}

/**
 * คำนวณระยะห่างระหว่างพิกัด 2 จุดด้วย Haversine Formula (หน่วย: เมตร)
 * @param {number} lat1
 * @param {number} lon1
 * @param {number} lat2
 * @param {number} lon2
 * @returns {number} ระยะทางเป็นเมตร
 */
function calculateDistanceMeters(lat1, lon1, lat2, lon2) {
  const R = 6371000; // รัศมีโลกหน่วยเมตร
  const toRad = (deg) => deg * (Math.PI / 180);
  const dLat = toRad(lat2 - lat1);
  const dLon = toRad(lon2 - lon1);
  const a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
            Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) *
            Math.sin(dLon / 2) * Math.sin(dLon / 2);
  const c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
  return R * c;
}

/**
 * คำนวณระยะเวลาทำงานระหว่างเวลาเข้าและเวลาออก
 * @param {Date} checkInTime
 * @param {Date} checkOutTime
 * @returns {Object} { hours, minutes, seconds, totalMinutes, display }
 */
function calculateWorkTime(checkInTime, checkOutTime) {
  const diffMs = Math.max(0, checkOutTime.getTime() - checkInTime.getTime());
  const hours = Math.floor(diffMs / (1000 * 60 * 60));
  const minutes = Math.floor((diffMs % (1000 * 60 * 60)) / (1000 * 60));
  const seconds = Math.floor((diffMs % (1000 * 60)) / 1000);
  const totalMinutes = Math.round(diffMs / (1000 * 60));

  return {
    hours: hours,
    minutes: minutes,
    seconds: seconds,
    totalMinutes: totalMinutes,
    display: `${hours} ชั่วโมง ${minutes} นาที ${seconds} วินาที`
  };
}

/**
 * แปลงวันที่เป็นรูปแบบไทยแบบเต็ม เช่น "วันอังคารที่ 15 ธันวาคม พ.ศ. 2569"
 * @param {Date} dateObj
 * @returns {string}
 */
function formatThaiFullDate(dateObj) {
  const d = new Date(Utilities.formatDate(dateObj, TIMEZONE, 'yyyy/MM/dd HH:mm:ss'));
  const dayName = THAI_DAYS[d.getDay()];
  const monthName = THAI_MONTHS[d.getMonth()];
  const thaiYear = d.getFullYear() + 543;
  return `${dayName}ที่ ${d.getDate()} ${monthName} พ.ศ. ${thaiYear}`;
}

/**
 * แปลงวันที่เป็นรูปแบบไทยแบบสั้น เช่น "15 ธ.ค. 2569"
 * @param {Date} dateObj
 * @returns {string}
 */
function formatThaiShortDate(dateObj) {
  const shortMonths = [
    'ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.',
    'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'
  ];
  const d = new Date(Utilities.formatDate(dateObj, TIMEZONE, 'yyyy/MM/dd HH:mm:ss'));
  return `${d.getDate()} ${shortMonths[d.getMonth()]} ${d.getFullYear() + 543}`;
}

/**
 * แปลงอักขระพิเศษให้ปลอดภัยสำหรับ HTML (ป้องกัน Telegram Parse Error และ XSS)
 * @param {string} text
 * @returns {string}
 */
function escapeHtml(text) {
  return String(text || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

// ============================================================================
// 14. เครื่องมือทดสอบระบบและสร้างข้อมูลจำลอง (Demo Data & Self-Diagnostic)
// ============================================================================

const DEMO_STAFF_LIST = [
  ['นายสมชาย ใจดี (ทดสอบ)', 'Active', 'พนักงานกู้ชีพ (EMT-B)', 'ชุดปฏิบัติการ A', '081-111-0001'],
  ['นางสาวสมหญิง รักงาน (ทดสอบ)', 'Active', 'พนักงานกู้ชีพ (EMT-B)', 'ชุดปฏิบัติการ A', '081-111-0002'],
  ['นายกิตติ กล้าหาญ (ทดสอบ)', 'Active', 'พนักงานขับรถกู้ชีพ', 'ชุดปฏิบัติการ A', '081-111-0003'],
  ['นายธนากร ไวว่อง (ทดสอบ)', 'Active', 'พนักงานกู้ชีพ (FR)', 'ชุดปฏิบัติการ B', '081-111-0004'],
  ['นางสาวปรียา พยาบาล (ทดสอบ)', 'Active', 'พยาบาลเวชกิจฉุกเฉิน', 'ชุดปฏิบัติการ B', '081-111-0005'],
  ['นายมานะ อดทน (ทดสอบ)', 'Active', 'พนักงานขับรถกู้ชีพ', 'ชุดปฏิบัติการ B', '081-111-0006']
];

/**
 * สร้างข้อมูลจำลองสมจริงย้อนหลัง 7 วันลงใน Google Sheets เพื่อทดสอบหน้า Form, Dashboard, Admin และ Report
 * ปลอดภัย: ข้อมูลจำลองทุกแถวจะติดป้าย [DEMO] / DEMO- เพื่อให้ลบออกได้เฉพาะข้อมูลจำลองด้วย clearDemoData()
 */
function seedDemoData() {
  try {
    initializeSheets();
    const ss = getSpreadsheet();
    const cfg = getConfigValues();
    const baseLat = cfg.targetLatitude || 14.510033;
    const baseLng = cfg.targetLongitude || 99.915932;

    // 1. เพิ่มรายชื่อเจ้าหน้าที่จำลอง (เฉพาะที่ยังไม่มี)
    const nameSheet = ss.getSheetByName(SHEETS.NAME);
    const existingNames = new Set(
      nameSheet.getLastRow() >= 2
        ? nameSheet.getRange(2, 1, nameSheet.getLastRow() - 1, 1).getValues().flat().map((n) => String(n || '').trim())
        : []
    );
    const newStaffRows = DEMO_STAFF_LIST.filter((r) => !existingNames.has(r[0]));
    if (newStaffRows.length > 0) {
      nameSheet.getRange(nameSheet.getLastRow() + 1, 1, newStaffRows.length, 5).setValues(newStaffRows);
    }

    // 2. สร้างประวัติการลงเวลาจำลองย้อนหลัง 6 วันจนถึงวันนี้ (ครบทุกเคส: ตรงเวลา, สาย, OT, ออกเหตุ, ค้างออก, ธงเครื่องซ้ำ)
    const dataSheet = ss.getSheetByName(SHEETS.DATA_CHECK);
    const now = new Date();
    const checkRows = [];

    const makeDate = (daysAgo, hh, mm) => {
      const d = new Date(now.getTime());
      d.setDate(d.getDate() - daysAgo);
      const ymd = Utilities.formatDate(d, TIMEZONE, 'yyyy-MM-dd');
      return new Date(`${ymd}T${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}:00+07:00`);
    };

    // ย้อนหลัง 6 วันถึงเมื่อวาน
    for (let d = 6; d >= 1; d--) {
      // คนที่ 1: เข้าเวรเช้าตรงเวลา + ออกงานครบเวร
      checkRows.push([
        makeDate(d, 8, 22), DEMO_STAFF_LIST[0][0], 'เข้างาน', 'เวรเช้า',
        baseLat + 0.00012, baseLng + 0.00008, 15.8, 'ตรงเวลา', '', '',
        'เช็กรถ: ✅ พร้อมครบทุกรายการ (4/4) | [DEMO]', 'DEMO-DEV-001', ''
      ]);
      checkRows.push([
        makeDate(d, 16, 35), DEMO_STAFF_LIST[0][0], 'ออกงาน', 'เวรเช้า',
        baseLat + 0.00010, baseLng + 0.00005, 12.4, 'ปกติ (ครบเวร)', '', '8 ชั่วโมง 13 นาที 0 วินาที',
        'เช็กรถ: ✅ พร้อมครบทุกรายการ (4/4) | [DEMO]', 'DEMO-DEV-001', ''
      ]);

      // คนที่ 2: มาสายบางวัน + มีล่วงเวลา OT
      const isLate = (d % 2 === 0);
      checkRows.push([
        makeDate(d, 8, isLate ? 52 : 25), DEMO_STAFF_LIST[1][0], 'เข้างาน', 'เวรเช้า',
        baseLat - 0.00009, baseLng + 0.00011, 15.5, isLate ? 'มาสาย (22 นาที)' : 'ตรงเวลา', '', '',
        'เช็กรถ: ✅ พร้อมครบทุกรายการ (4/4) | [DEMO]', 'DEMO-DEV-002', ''
      ]);
      checkRows.push([
        makeDate(d, 17, 45), DEMO_STAFF_LIST[1][0], 'ออกงาน', 'เวรเช้า',
        baseLat - 0.00005, baseLng + 0.00009, 11.2, 'ล่วงเวลา (OT 1 ชม. 15 นาที)', '',
        isLate ? '8 ชั่วโมง 53 นาที 0 วินาที' : '9 ชั่วโมง 20 นาที 0 วินาที',
        '[DEMO]', 'DEMO-DEV-002', ''
      ]);

      // คนที่ 3: เวรดึกข้ามคืน (วันคี่) + ออกเหตุนอกสถานที่
      if (d % 2 === 1) {
        checkRows.push([
          makeDate(d, 16, 25), DEMO_STAFF_LIST[2][0], 'เข้างาน', 'เวรดึก',
          baseLat + 0.00006, baseLng - 0.00007, 10.1, 'ตรงเวลา', '', '',
          'เช็กรถ: ⚠️ ไม่พร้อม/ชำรุด: ถังออกซิเจน (ความดันเหลือครึ่งถัง) | [DEMO]', 'DEMO-DEV-003', ''
        ]);
        checkRows.push([
          makeDate(d, 21, 15), DEMO_STAFF_LIST[2][0], 'ปฏิบัติงานนอกสถานที่', 'เวรดึก',
          baseLat + 0.0125, baseLng - 0.0092, 1705.4, 'นอกสถานที่', '', '',
          'ภารกิจ/สถานที่: อุบัติเหตุ จยย. ถนนสายหลัก ม.3 | [DEMO]', 'DEMO-DEV-003', ''
        ]);
        if (d > 1) {
          checkRows.push([
            makeDate(d - 1, 8, 32), DEMO_STAFF_LIST[2][0], 'ออกงาน', 'เวรดึก',
            baseLat + 0.00004, baseLng - 0.00005, 7.2, 'ปกติ (ครบเวร)', '', '16 ชั่วโมง 7 นาที 0 วินาที',
            '[DEMO]', 'DEMO-DEV-003', ''
          ]);
        }
      }
    }

    // ข้อมูลของ "วันนี้" เพื่อให้เปิด Dashboard เห็นทันทีครบทุก KPI + แผนที่ + ธงตรวจสอบ
    checkRows.push([
      makeDate(0, 8, 18), DEMO_STAFF_LIST[0][0], 'เข้างาน', 'เวรเช้า',
      baseLat + 0.00011, baseLng + 0.00006, 13.8, 'ตรงเวลา', '', '',
      'เช็กรถ: ✅ พร้อมครบทุกรายการ (4/4) | [DEMO]', 'DEMO-DEV-SHARED', ''
    ]);
    // คนที่ 2 ใช้เครื่องเดียวกับคนที่ 1 -> ติดธง 🚩
    checkRows.push([
      makeDate(0, 8, 24), DEMO_STAFF_LIST[1][0], 'เข้างาน', 'เวรเช้า',
      baseLat + 0.00014, baseLng + 0.00007, 17.3, 'ตรงเวลา', '', '',
      'เช็กรถ: ✅ พร้อมครบทุกรายการ (4/4) | [DEMO]', 'DEMO-DEV-SHARED',
      `🚩 ใช้เครื่องเดียวกับ: ${DEMO_STAFF_LIST[0][0]}`
    ]);
    // คนที่ 3 มาสายและยังค้างออก (เพื่อทดสอบหน้า Admin Manual Override)
    checkRows.push([
      makeDate(0, 8, 55), DEMO_STAFF_LIST[2][0], 'เข้างาน', 'เวรเช้า',
      baseLat - 0.00012, baseLng + 0.00015, 20.9, 'มาสาย (25 นาที)', '', '',
      'เช็กรถ: ⚠️ ไม่พร้อม/ชำรุด: น้ำมันรถกู้ชีพ (เหลือ 1/4 ถัง) | [DEMO]', 'DEMO-DEV-003', ''
    ]);
    // คนที่ 4 ออกเหตุนอกสถานที่วันนี้ (จุดหมุดส้มบนแผนที่ Leaflet)
    checkRows.push([
      makeDate(0, 9, 10), DEMO_STAFF_LIST[3][0], 'ปฏิบัติงานนอกสถานที่', 'เวรเช้า',
      baseLat + 0.0085, baseLng + 0.0062, 1158.6, 'นอกสถานที่', '', '',
      'ภารกิจ/สถานที่: รับผู้ป่วยฉุกเฉิน ม.5 ส่ง รพ.อู่ทอง | [DEMO]', 'DEMO-DEV-004', ''
    ]);

    dataSheet.getRange(dataSheet.getLastRow() + 1, 1, checkRows.length, 13).setValues(checkRows);

    // 3. เพิ่มคำขอแจ้งลา / ขอแลกเวรจำลองวันนี้ (คนที่ 5 ลาป่วย, คนที่ 6 ขอแลกเวร)
    const leaveSheet = ss.getSheetByName(SHEETS.LEAVE_REQUESTS);
    const todayYmd = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd');
    const demoLeaves = [
      ['LR-DEMO-001', now, todayYmd, DEMO_STAFF_LIST[4][0], 'ลาป่วย', '', 'มีไข้สูง พักรักษาตัว [DEMO]', 'อนุมัติ'],
      ['LR-DEMO-002', now, todayYmd, DEMO_STAFF_LIST[5][0], 'ขอแลกเวร', DEMO_STAFF_LIST[0][0], 'ติดภารกิจครอบครัว ขอสลับเวรเช้า [DEMO]', 'รออนุมัติ']
    ];
    leaveSheet.getRange(leaveSheet.getLastRow() + 1, 1, demoLeaves.length, 8).setValues(demoLeaves);

    // 4. เพิ่ม Audit Log จำลอง
    writeAuditLog('ระบบทดสอบ (DEMO)', 'SEED_DEMO_DATA', 'ทุกแผ่นงาน', `สร้างข้อมูลจำลองลงเวลา ${checkRows.length} แถว และใบลา ${demoLeaves.length} รายการ`, '[DEMO] ทดสอบระบบ');

    SpreadsheetApp.flush();
    const msg = `✅ สร้างข้อมูลจำลองเรียบร้อยแล้ว (เจ้าหน้าที่ ${newStaffRows.length} รายใหม่, ลงเวลา ${checkRows.length} แถว, ใบลา/แลกเวร ${demoLeaves.length} รายการ)`;
    Logger.log(msg);
    return { success: true, message: msg };
  } catch (error) {
    Logger.log('❌ seedDemoData Error: ' + error.message);
    throw error;
  }
}

/**
 * ลบเฉพาะข้อมูลจำลองที่สร้างจาก seedDemoData() ออกอย่างปลอดภัย (ไม่กระทบข้อมูลจริง)
 * @param {boolean} [removeDemoStaff=true] ลบรายชื่อเจ้าหน้าที่ (ทดสอบ) ออกจากชีต name ด้วยหรือไม่
 */
function clearDemoData(removeDemoStaff) {
  try {
    const shouldRemoveStaff = removeDemoStaff === undefined ? true : Boolean(removeDemoStaff);
    const ss = getSpreadsheet();
    const removed = { data_check: 0, leave_requests: 0, audit_log: 0, name: 0 };

    // 1. ลบแถวที่มี [DEMO] หรือ DEMO- ใน data_check
    removed.data_check = removeMatchingRowsFromSheet(ss.getSheetByName(SHEETS.DATA_CHECK), (row) => {
      const note = String(row[10] || '');
      const dev = String(row[11] || '');
      return note.indexOf('[DEMO]') !== -1 || dev.indexOf('DEMO-') === 0;
    });

    // 2. ลบแถวที่มี LR-DEMO- หรือ [DEMO] ใน leave_requests
    removed.leave_requests = removeMatchingRowsFromSheet(ss.getSheetByName(SHEETS.LEAVE_REQUESTS), (row) => {
      const id = String(row[0] || '');
      const reason = String(row[6] || '');
      return id.indexOf('LR-DEMO-') === 0 || reason.indexOf('[DEMO]') !== -1;
    });

    // 3. ลบแถวที่มี [DEMO] ใน audit_log
    removed.audit_log = removeMatchingRowsFromSheet(ss.getSheetByName(SHEETS.AUDIT_LOG), (row) => {
      const admin = String(row[1] || '');
      const reason = String(row[5] || '');
      return admin.indexOf('(DEMO)') !== -1 || reason.indexOf('[DEMO]') !== -1;
    });

    // 4. ลบรายชื่อเจ้าหน้าที่ (ทดสอบ) ออกจากชีต name
    if (shouldRemoveStaff) {
      const demoNames = new Set(DEMO_STAFF_LIST.map((r) => r[0]));
      removed.name = removeMatchingRowsFromSheet(ss.getSheetByName(SHEETS.NAME), (row) => {
        return demoNames.has(String(row[0] || '').trim());
      });
    }

    SpreadsheetApp.flush();
    const msg = `🧹 ล้างข้อมูลจำลองเสร็จสิ้น: data_check=${removed.data_check}, leave_requests=${removed.leave_requests}, audit_log=${removed.audit_log}, name=${removed.name}`;
    Logger.log(msg);
    return { success: true, removed: removed, message: msg };
  } catch (error) {
    Logger.log('❌ clearDemoData Error: ' + error.message);
    throw error;
  }
}

/**
 * ฟังก์ชันช่วยลบเฉพาะแถวที่ตรงเงื่อนไขจากแผ่นงาน (รักษาหัวคอลัมน์และแถวข้อมูลจริงไว้ครบถ้วน)
 */
function removeMatchingRowsFromSheet(sheet, predicateFn) {
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const numCols = sheet.getLastColumn();
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, numCols).getValues();
  const kept = [];
  let deletedCount = 0;

  rows.forEach((row) => {
    if (predicateFn(row)) {
      deletedCount++;
    } else {
      kept.push(row);
    }
  });

  if (deletedCount > 0) {
    sheet.getRange(2, 1, rows.length, numCols).clearContent();
    if (kept.length > 0) {
      sheet.getRange(2, 1, kept.length, numCols).setValues(kept);
    }
  }
  return deletedCount;
}

/**
 * ตรวจสอบความพร้อมของระบบทั้งหมดในคลิกเดียว (กด Run จาก Apps Script Editor แล้วดูผลใน Execution Log)
 */
function runSelfDiagnostic() {
  const report = [];
  const pass = (msg) => report.push(`✅ [PASS] ${msg}`);
  const warn = (msg) => report.push(`⚠️ [WARN] ${msg}`);
  const fail = (msg) => report.push(`❌ [FAIL] ${msg}`);

  // 1. ตรวจค่า Config
  const secret = getSecretConfig();
  if (secret.SPREADSHEET_ID && secret.SPREADSHEET_ID !== 'YOUR_SPREADSHEET_ID_HERE') {
    pass('SPREADSHEET_ID ตั้งค่าแล้ว');
  } else {
    fail('ยังไม่ได้ตั้งค่า SPREADSHEET_ID');
  }

  // 2. ตรวจการเข้าถึง Google Sheets และทั้ง 5 แผ่นงาน
  try {
    const ss = getSpreadsheet();
    pass(`เปิด Spreadsheet "${ss.getName()}" สำเร็จ`);
    Object.values(SHEETS).forEach((shName) => {
      const sh = ss.getSheetByName(shName);
      if (sh) pass(`พบแผ่นงาน "${shName}" (${sh.getLastRow()} แถว)`);
      else warn(`ไม่พบแผ่นงาน "${shName}" (กดรัน initializeSheets เพื่อสร้างอัตโนมัติ)`);
    });
  } catch (e) {
    fail('ไม่สามารถเปิด Spreadsheet ได้: ' + e.message);
  }

  // 3. ตรวจการเข้าถึง Google Drive Folder
  try {
    if (!secret.DRIVE_FOLDER_ID || secret.DRIVE_FOLDER_ID === 'YOUR_DRIVE_FOLDER_ID_HERE') {
      fail('ยังไม่ได้ตั้งค่า DRIVE_FOLDER_ID');
    } else {
      const folder = DriveApp.getFolderById(secret.DRIVE_FOLDER_ID);
      pass(`เข้าถึงโฟลเดอร์ Drive "${folder.getName()}" สำเร็จ`);
    }
  } catch (e) {
    fail('ไม่สามารถเข้าถึงโฟลเดอร์ Google Drive: ' + e.message);
  }

  // 4. ตรวจ Telegram Config
  if (getValidTelegramConfig()) {
    pass('ตั้งค่า TELEGRAM_BOT_TOKEN และ TELEGRAM_CHAT_ID แล้ว');
  } else {
    warn('ยังไม่ได้ตั้งค่า Telegram Token หรือ Chat ID (ระบบจะข้ามการส่งแจ้งเตือน)');
  }

  // 5. ตรวจ Trigger อัตโนมัติ
  const triggers = ScriptApp.getProjectTriggers().map((t) => t.getHandlerFunction());
  const expectedTriggers = ['sendDailyReport', 'checkForgotCheckOut', 'sendWeeklyReport', 'sendMonthlyReport', 'cleanupExpiredDriveImages'];
  const missingTriggers = expectedTriggers.filter((fn) => !triggers.includes(fn));
  if (missingTriggers.length === 0) {
    pass('ติดตั้ง Trigger อัตโนมัติครบทั้ง 5 รายการแล้ว');
  } else {
    warn(`ยังขาด Trigger: ${missingTriggers.join(', ')} (กดรัน setupSystem เพื่อติดตั้ง)`);
  }

  // 6. Unit Tests ตรรกะหลัก (Haversine, กะข้ามคืน/OT, Duration, HTML Escape)
  const distZero = calculateDistanceMeters(14.510033, 99.915932, 14.510033, 99.915932);
  if (distZero === 0) pass('Unit Test: Haversine (พิกัดเดียวกัน = 0 ม.)');
  else fail('Unit Test: Haversine ผิดพลาด (' + distZero + ')');

  const mins = parseThaiDurationToMinutes('8 ชั่วโมง 15 นาที 30 วินาที');
  if (mins === 496) pass('Unit Test: parseThaiDurationToMinutes = 496 นาที');
  else fail('Unit Test: parseThaiDurationToMinutes ผิดพลาด (' + mins + ')');

  const escaped = escapeHtml('<script>a & b</script>');
  if (escaped === '&lt;script&gt;a &amp; b&lt;/script&gt;') pass('Unit Test: escapeHtml ปลอดภัย');
  else fail('Unit Test: escapeHtml ผิดพลาด');

  const sampleCfg = {
    lateGraceMinutes: 15,
    shifts: [{ name: 'เวรดึก', start: '16:30', end: '08:30', overnight: true }]
  };
  const checkInNight = new Date('2026-12-15T16:28:00+07:00');
  const checkOutNightOt = new Date('2026-12-16T09:30:00+07:00'); // 17 ชม. 2 นาที (OT 1 ชม. 2 นาที)
  const stIn = evaluateShiftStatus('เข้างาน', 'เวรดึก', checkInNight, null, sampleCfg);
  const stOut = evaluateShiftStatus('ออกงาน', 'เวรดึก', checkOutNightOt, checkInNight, sampleCfg);
  if (stIn === 'ตรงเวลา' && stOut.indexOf('ล่วงเวลา') !== -1) {
    pass(`Unit Test: เวรดึกข้ามคืน (เข้า="${stIn}", ออก="${stOut}")`);
  } else {
    fail(`Unit Test: เวรดึกข้ามคืนผิดพลาด (เข้า="${stIn}", ออก="${stOut}")`);
  }

  const output = '========== SELF-DIAGNOSTIC REPORT ==========\n' + report.join('\n') + '\n============================================';
  Logger.log(output);
  return output;
}
