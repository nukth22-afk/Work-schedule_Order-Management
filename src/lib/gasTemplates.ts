import { DEFAULT_SPREADSHEET_ID } from '../types/schedule';

export function generateCodeGs(spreadsheetId = DEFAULT_SPREADSHEET_ID): string {
  return `/**
 * Order Management — Work Schedule Web App & LINE Bot Backend (Google Apps Script)
 * Google Sheet ID: ${spreadsheetId}
 *
 * วิธีตั้งค่า Script Properties (Project Settings -> Script Properties):
 *  - LINE_CHANNEL_ACCESS_TOKEN : Channel Access Token จาก LINE Developers (Messaging API)
 *  - LINE_TARGET_ID            : Group ID หรือ User ID ปลายทางที่ต้องการให้บอทส่งแจ้งเตือน
 */

const SPREADSHEET_ID = '${spreadsheetId}';

const TEAM_CONFIG = [
  { key: 'Oursource', lineHeader: '👥 ทีม Oursource' },
  { key: '3BB Tier1', lineHeader: '⭐ ทีม 3BB Tier1' },
  { key: 'Oursource Dotline', lineHeader: '🌐 ทีม Oursource Dotline' },
  { key: '3BB Dotline', lineHeader: '📡 ทีม 3BB Dotline' }
];

const MONTH_PATTERNS = [
  { index: 0, patterns: [/\\bjan(?:uary)?\\b/i, /ม\\.?\\s*ค\\.?/, /มกราคม/] },
  { index: 1, patterns: [/\\bfeb(?:ruary)?\\b/i, /ก\\.?\\s*พ\\.?/, /กุมภาพันธ์/] },
  { index: 2, patterns: [/\\bmar(?:ch)?\\b/i, /มี\\.?\\s*ค\\.?/, /มีนาคม/] },
  { index: 3, patterns: [/\\bapr(?:il)?\\b/i, /เม\\.?\\s*ย\\.?/, /เมษายน/] },
  { index: 4, patterns: [/\\bmay\\b/i, /พ\\.?\\s*ค\\.?/, /พฤษภาคม/] },
  { index: 5, patterns: [/\\bjun(?:e)?\\b/i, /มิ\\.?\\s*ย\\.?/, /มิถุนายน/] },
  { index: 6, patterns: [/\\bjul(?:y)?\\b/i, /ก\\.?\\s*ค\\.?/, /กรกฎาคม/] },
  { index: 7, patterns: [/\\baug(?:ust)?\\b/i, /ส\\.?\\s*ค\\.?/, /สิงหาคม/] },
  { index: 8, patterns: [/\\bsep(?:t|tember)?\\b/i, /ก\\.?\\s*ย\\.?/, /กันยายน/] },
  { index: 9, patterns: [/\\boct(?:ober)?\\b/i, /ต\\.?\\s*ค\\.?/, /ตุลาคม/] },
  { index: 10, patterns: [/\\bnov(?:ember)?\\b/i, /พ\\.?\\s*ย\\.?/, /พฤศจิกายน/] },
  { index: 11, patterns: [/\\bdec(?:ember)?\\b/i, /ธ\\.?\\s*ค\\.?/, /ธันวาคม/] }
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Order Management — ตารางวันทำงาน')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * รองรับทั้ง:
 * 1) LINE Messaging API Webhook (บันทึก Group ID อัตโนมัติเมื่อเชิญบอทเข้ากลุ่ม + พิมพ์ "วันนี้" / "พรุ่งนี้" / "ตารางงาน")
 * 2) การอัปโหลดไฟล์ Excel (.xlsx) แบบไม่ต้องล็อกอินจากหน้าเว็บหลัก
 * (Deploy เป็น Web App โดยตั้ง Execute as: Me และ Who has access: Anyone)
 */
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    // 1. LINE Webhook Events (join group / message)
    if (Array.isArray(body.events)) {
      handleLineWebhookEvents_(body.events);
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 2. Excel upload from Web App
    if (body.action === 'uploadExcelSheets') {
      const result = uploadExcelSheets(body.sheets || []);
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(
      JSON.stringify({ status: 'ok' })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ error: err && err.message ? err.message : String(err) })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * ดึงตารางงานวันปัจจุบัน (Today) และพรุ่งนี้ (Tomorrow) ตามเวลาประเทศไทย (Asia/Bangkok)
 */
function getTodayAndTomorrowSchedules() {
  const tz = 'Asia/Bangkok';
  const now = new Date();
  const todayIso = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const tomorrow = new Date(now.getTime() + 24 * 60 * 60 * 1000);
  const tomorrowIso = Utilities.formatDate(tomorrow, tz, 'yyyy-MM-dd');

  return {
    today: getScheduleByIsoDate(todayIso),
    tomorrow: getScheduleByIsoDate(tomorrowIso)
  };
}

/**
 * ดึงตารางการทำงานตามวันที่ (รูปแบบ YYYY-MM-DD)
 */
function getScheduleByIsoDate(isoDate) {
  const parts = String(isoDate).split('-').map(Number);
  const year = parts[0];
  const monthIndex = parts[1] - 1;
  const day = parts[2];
  const displayDate = pad2_(day) + '/' + pad2_(monthIndex + 1) + '/' + year;

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = findMonthlySheet_(ss, year, monthIndex);

  const emptyTeams = createEmptyTeams_();
  if (!sheet) {
    return {
      isoDate: isoDate,
      displayDate: displayDate,
      sheetName: null,
      found: false,
      reason: 'ไม่พบชีทของเดือน ' + pad2_(monthIndex + 1) + '/' + year,
      teams: emptyTeams,
      lineMessage: formatLineMessage_(displayDate, emptyTeams)
    };
  }

  const values = sheet.getDataRange().getDisplayValues();
  const result = parseScheduleFromValues_(values, day, displayDate, sheet.getName());
  result.isoDate = isoDate;
  result.lineMessage = formatLineMessage_(displayDate, result.teams);
  return result;
}

/**
 * อัปโหลดและอัปเดตทับข้อมูลทุกชีทเดือนจากไฟล์ Excel (.xlsx) ที่อ่านด้วย SheetJS ฝั่งหน้าเว็บ
 */
function uploadExcelSheets(sheetsPayload) {
  if (!Array.isArray(sheetsPayload) || sheetsPayload.length === 0) {
    throw new Error('ไม่พบข้อมูลชีทสำหรับอัปเดต');
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const updatedNames = [];

  sheetsPayload.forEach(function (item) {
    const cleanName = normalizeSheetName_(item.name);
    const meta = parseSheetMonthYear_(cleanName);
    let targetSheet = ss.getSheetByName(cleanName);

    if (!targetSheet && meta.monthIndex !== null) {
      targetSheet = findMonthlySheet_(ss, meta.year || new Date().getFullYear(), meta.monthIndex);
    }

    if (!targetSheet) {
      targetSheet = ss.insertSheet(cleanName);
    } else {
      targetSheet.clearContents();
    }

    const rows = item.rows || [];
    if (rows.length > 0) {
      const maxCols = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 1);
      const normalized = rows.map(function (r) {
        const copy = r.slice();
        while (copy.length < maxCols) copy.push('');
        return copy;
      });
      targetSheet.getRange(1, 1, normalized.length, maxCols).setValues(normalized);
    }

    updatedNames.push(targetSheet.getName());
  });

  return {
    success: true,
    updatedCount: updatedNames.length,
    updatedSheets: updatedNames
  };
}

/**
 * บอทแจ้งเตือน LINE Messaging API — ส่งตารางงานวันปัจจุบันอัตโนมัติ (ตั้ง Trigger 07:30 น.)
 */
function sendDailyTodayScheduleToLine() {
  const todayIso = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  const schedule = getScheduleByIsoDate(todayIso);
  if (!schedule.found) {
    Logger.log('ไม่พบตารางงานวันที่ ' + todayIso + ': ' + schedule.reason);
    return;
  }
  pushLineTextMessage_(schedule.lineMessage);
}

/**
 * บอทแจ้งเตือน LINE Messaging API — ส่งตารางงานวันถัดไป (พรุ่งนี้) อัตโนมัติทุกวัน เวลา 15:50 น.
 */
function sendDailyTomorrowScheduleToLine() {
  const tomorrow = new Date(Date.now() + 24 * 60 * 60 * 1000);
  const tomorrowIso = Utilities.formatDate(tomorrow, 'Asia/Bangkok', 'yyyy-MM-dd');
  const schedule = getScheduleByIsoDate(tomorrowIso);
  if (!schedule.found) {
    Logger.log('ไม่พบตารางงานวันพรุ่งนี้ ' + tomorrowIso + ': ' + schedule.reason);
    return;
  }
  pushLineTextMessage_(schedule.lineMessage);
}

/**
 * ตั้ง Trigger แบบระบุเวลาเป๊ะ 15:50 น. (Asia/Bangkok) สำหรับส่งตารางงานวันถัดไป
 */
function scheduleDaily1550Trigger() {
  const existing = ScriptApp.getProjectTriggers();
  existing.forEach(function (t) {
    if (t.getHandlerFunction() === 'sendDailyTomorrowScheduleToLine') {
      ScriptApp.deleteTrigger(t);
    }
  });

  const now = new Date();
  const todayBangkokIso = Utilities.formatDate(now, 'Asia/Bangkok', 'yyyy-MM-dd');
  let target = new Date(todayBangkokIso + 'T15:50:00+07:00');

  if (target.getTime() <= now.getTime() + 60 * 1000) {
    const tomorrow = new Date(now.getTime() + 24 * 60 * 60 * 1000);
    const tomorrowBangkokIso = Utilities.formatDate(tomorrow, 'Asia/Bangkok', 'yyyy-MM-dd');
    target = new Date(tomorrowBangkokIso + 'T15:50:00+07:00');
  }

  ScriptApp.newTrigger('sendDailyTomorrowScheduleToLine')
    .timeBased()
    .at(target)
    .create();

  Logger.log('ตั้งเวลาส่งตารางงานวันถัดไปเรียบร้อย: ' + Utilities.formatDate(target, 'Asia/Bangkok', 'dd/MM/yyyy HH:mm'));
}

/**
 * สร้าง Time-driven Triggers รายวันให้อัตโนมัติ (รันฟังก์ชันนี้ 1 ครั้ง)
 * แจ้งเตือนตารางงานวันถัดไปทุกวัน เวลา 15:50 น. (Asia/Bangkok)
 */
function setupDailyLineTriggers() {
  const existing = ScriptApp.getProjectTriggers();
  existing.forEach(function (t) {
    const fn = t.getHandlerFunction();
    if (
      fn === 'sendDailyTodayScheduleToLine' ||
      fn === 'sendDailyTomorrowScheduleToLine' ||
      fn === 'scheduleDaily1550Trigger'
    ) {
      ScriptApp.deleteTrigger(t);
    }
  });

  // รันทุกวันช่วง 14:00 น. เพื่อสร้างรอบส่งเป๊ะเวลา 15:50 น. ของวันนั้น
  ScriptApp.newTrigger('scheduleDaily1550Trigger')
    .timeBased()
    .everyDays(1)
    .atHour(14)
    .inTimezone('Asia/Bangkok')
    .create();

  // ตั้งรอบส่ง 15:50 น. รอบแรกทันที
  scheduleDaily1550Trigger();
}

function handleLineWebhookEvents_(events) {
  const props = PropertiesService.getScriptProperties();

  events.forEach(function (ev) {
    const source = ev && ev.source ? ev.source : {};
    const targetId = source.groupId || source.roomId || source.userId || '';

    // บันทึก Group ID อัตโนมัติทันทีที่เชิญบอทเข้ากลุ่มหรือมีข้อความในกลุ่ม
    if (source.groupId) {
      props.setProperty('LINE_TARGET_ID', source.groupId);
    } else if (!props.getProperty('LINE_TARGET_ID') && targetId) {
      props.setProperty('LINE_TARGET_ID', targetId);
    }

    if (ev.type === 'join' && ev.replyToken) {
      replyLineTextMessage_(
        ev.replyToken,
        '✅ เชื่อมต่อบอทตารางงาน Order Management กับกลุ่มนี้เรียบร้อยแล้ว!\\nพิมพ์ "วันนี้" หรือ "พรุ่งนี้" เพื่อเรียกดูตารางงานได้ตลอดเวลาครับ'
      );
      return;
    }

    if (ev.type === 'message' && ev.message && ev.message.type === 'text' && ev.replyToken) {
      const text = String(ev.message.text || '').trim().toLowerCase();
      if (text === 'วันนี้' || text === 'ตารางงาน' || text === 'ตารางงานวันนี้' || text === 'today') {
        const todayIso = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
        const schedule = getScheduleByIsoDate(todayIso);
        replyLineTextMessage_(
          ev.replyToken,
          schedule.found ? schedule.lineMessage : ('ไม่พบตารางงานวันนี้ (' + (schedule.reason || '') + ')')
        );
      } else if (text === 'พรุ่งนี้' || text === 'ตารางงานพรุ่งนี้' || text === 'tomorrow') {
        const tomorrowIso = Utilities.formatDate(new Date(Date.now() + 86400000), 'Asia/Bangkok', 'yyyy-MM-dd');
        const schedule = getScheduleByIsoDate(tomorrowIso);
        replyLineTextMessage_(
          ev.replyToken,
          schedule.found ? schedule.lineMessage : ('ไม่พบตารางงานพรุ่งนี้ (' + (schedule.reason || '') + ')')
        );
      } else if (text === 'groupid' || text === 'เช็คกลุ่ม') {
        replyLineTextMessage_(
          ev.replyToken,
          '✅ บันทึก Group ID ของกลุ่มนี้เรียบร้อยแล้ว\\nID: ' + (source.groupId || targetId)
        );
      }
    }
  });
}

function replyLineTextMessage_(replyToken, messageText) {
  const token = PropertiesService.getScriptProperties().getProperty('LINE_CHANNEL_ACCESS_TOKEN');
  if (!token || !replyToken) return;

  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({
      replyToken: replyToken,
      messages: [{ type: 'text', text: messageText }]
    }),
    muteHttpExceptions: true
  });
}

function pushLineTextMessage_(messageText) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('LINE_CHANNEL_ACCESS_TOKEN');
  const targetId = props.getProperty('LINE_TARGET_ID');

  if (!token || !targetId) {
    throw new Error('กรุณาตั้งค่า LINE_CHANNEL_ACCESS_TOKEN ใน Script Properties และเชิญบอทเข้ากลุ่ม LINE เพื่อบันทึก Group ID อัตโนมัติ');
  }

  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({
      to: targetId,
      messages: [{ type: 'text', text: messageText }]
    }),
    muteHttpExceptions: true
  });

  if (res.getResponseCode() >= 300) {
    throw new Error('LINE API Error (' + res.getResponseCode() + '): ' + res.getContentText());
  }
}

/* ==================== Parsing Helpers ==================== */

function createEmptyTeams_() {
  return {
    'Oursource': { morning: [], late: [] },
    '3BB Tier1': { morning: [], late: [] },
    'Oursource Dotline': { morning: [], late: [] },
    '3BB Dotline': { morning: [], late: [] }
  };
}

function pad2_(n) {
  return n < 10 ? '0' + n : String(n);
}

function normalizeSheetName_(name) {
  return String(name || '').replace(/ตา+รางงาน/g, 'ตารางงาน').replace(/\\s+/g, ' ').trim();
}

function parseSheetMonthYear_(name) {
  const cleaned = String(name || '').replace(/\\s+/g, ' ').trim();
  let monthIndex = null;
  for (let i = 0; i < MONTH_PATTERNS.length; i++) {
    if (MONTH_PATTERNS[i].patterns.some(function (re) { return re.test(cleaned); })) {
      monthIndex = MONTH_PATTERNS[i].index;
      break;
    }
  }
  let year = null;
  const m = cleaned.match(/\\b(20\\d{2}|25\\d{2})\\b/);
  if (m) {
    const num = Number(m[1]);
    year = num >= 2400 ? num - 543 : num;
  }
  return { monthIndex: monthIndex, year: year };
}

function findMonthlySheet_(ss, year, monthIndex) {
  const sheets = ss.getSheets();
  let yearlessFallback = null;
  for (let i = 0; i < sheets.length; i++) {
    const meta = parseSheetMonthYear_(sheets[i].getName());
    if (meta.monthIndex === monthIndex && meta.year === year) {
      return sheets[i];
    }
    if (meta.monthIndex === monthIndex && meta.year === null && !yearlessFallback) {
      yearlessFallback = sheets[i];
    }
  }
  return yearlessFallback;
}

function detectTeamKey_(colA) {
  const text = String(colA || '').replace(/\\s+/g, ' ').trim().toLowerCase();
  if (!text) return null;
  if (text.indexOf('dotline') !== -1) {
    if (text.indexOf('3bb') !== -1) return '3BB Dotline';
    if (text.indexOf('oursource') !== -1 || text.indexOf('outsource') !== -1) return 'Oursource Dotline';
  }
  if (text.indexOf('3bb') !== -1 && (text.indexOf('tier') !== -1 || text.indexOf('t1') !== -1)) {
    return '3BB Tier1';
  }
  if (text.indexOf('oursource') !== -1 || text.indexOf('outsource') !== -1) {
    return 'Oursource';
  }
  return null;
}

function cleanEmployeeName_(raw) {
  return String(raw || '')
    .replace(/\\s+/g, ' ')
    .trim()
    .replace(/(ี่){2,}/g, 'ี่')
    .replace(/ี+่+/g, 'ี่')
    .replace(/([\\u0E31\\u0E34-\\u0E3A\\u0E47-\\u0E4E])\\1+/g, '$1')
    .replace(/พี่ี่/g, 'พี่')
    .trim();
}

function isSummaryRow_(rawColB) {
  const s = String(rawColB || '').replace(/\\s+/g, ' ').trim();
  if (!s || /^\\d+$/.test(s)) return true;
  const l = s.toLowerCase();
  const skips = [
    'man per day', 'man/day', 'เช้า', 'สาย', 'หยุด', 'ลา',
    '3+, โยกงาน เช้า', '3+, โยกงาน สาย', '3+ เช้า', '3+ สาย', 'โทร confirm',
    'group', 'day', 'รวม', 'สรุป', 'total', 'summary', 'ชื่อพนักงาน', 'พนักงาน'
  ];
  if (skips.indexOf(l) !== -1) return true;
  return l.indexOf('man per day') !== -1 || l.indexOf('โยกงาน') !== -1 || l.indexOf('confirm') !== -1 || l.indexOf('3+,') !== -1 || l.indexOf('3+ ') !== -1;
}

function classifyShift_(rawVal) {
  const v = String(rawVal || '').replace(/\\s+/g, ' ').trim();
  if (!v) return null;
  const l = v.toLowerCase();
  if (l === 'หยุด' || l === 'ลา' || l.indexOf('หยุด') === 0 || l.indexOf('ลา') === 0) return null;
  if (v === 'เช้า' || /^ot\\s*เช้า$/i.test(v)) return 'morning';
  if (v === 'สาย' || /^ot\\s*สาย$/i.test(v)) return 'late';
  return null;
}

function parseScheduleFromValues_(rows, targetDay, displayDate, sheetName) {
  const teams = createEmptyTeams_();
  let colIdx = -1;
  const dayRow = rows[3] || [];
  for (let c = 2; c < dayRow.length; c++) {
    const num = parseInt(String(dayRow[c] || '').trim(), 10);
    if (num === targetDay) {
      colIdx = c;
      break;
    }
  }

  if (colIdx === -1) {
    return {
      displayDate: displayDate,
      sheetName: sheetName,
      found: false,
      reason: 'ไม่พบวันที่ ' + pad2_(targetDay) + ' ในชีท ' + sheetName,
      teams: teams
    };
  }

  let currentTeam = null;
  for (let r = 4; r < rows.length; r++) {
    const colA = String(rows[r][0] || '').trim();
    const colB = String(rows[r][1] || '').trim();
    if (colA) {
      const detected = detectTeamKey_(colA);
      if (detected) currentTeam = detected;
      else if (colA.toLowerCase() === 'group' || colA.toLowerCase().indexOf('man per day') !== -1 || colA.indexOf('สรุป') !== -1) {
        currentTeam = null;
        continue;
      }
    }
    if (!currentTeam || isSummaryRow_(colB)) continue;
    const emp = cleanEmployeeName_(colB);
    const shift = classifyShift_(rows[r][colIdx]);
    if (emp && shift && teams[currentTeam][shift].indexOf(emp) === -1) {
      teams[currentTeam][shift].push(emp);
    }
  }

  return {
    displayDate: displayDate,
    sheetName: sheetName,
    found: true,
    teams: teams
  };
}

function formatLineMessage_(displayDate, teams) {
  const divider = '━━━━━━━━━━━━━━━━━━━';
  const blocks = TEAM_CONFIG.map(function (t) {
    const morning = teams[t.key].morning.length ? teams[t.key].morning.join(', ') : '-';
    const late = teams[t.key].late.length ? teams[t.key].late.join(', ') : '-';
    return t.lineHeader + '\\n🌅 กะเช้า: ' + morning + '\\n🌤️ กะสาย: ' + late;
  });
  return '📢 ทีม Order Management\\n📅 (' + displayDate + ')\\n' + divider + '\\n' + blocks.join('\\n\\n') + '\\n' + divider;
}
`;
}

export function generateIndexHtml(): string {
  return `<!DOCTYPE html>
<html lang="th">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Order Management — ตารางวันทำงาน</title>
  <script src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"></script>
  <style>
    :root { --bg: #f8fafc; --card: #ffffff; --border: #e2e8f0; --text: #0f172a; --muted: #64748b; --accent: #059669; }
    * { box-sizing: border-box; font-family: "IBM Plex Sans Thai", -apple-system, BlinkMacSystemFont, sans-serif; }
    body { margin: 0; background: var(--bg); color: var(--text); }
    .wrap { max-width: 1120px; margin: 0 auto; padding: 24px 16px 48px; }
    h1 { font-size: 24px; margin: 0 0 6px; }
    .sub { color: var(--muted); font-size: 14px; margin-bottom: 24px; }
    .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(320px, 1fr)); gap: 20px; margin-bottom: 24px; }
    .card { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 20px; }
    .card-head { display: flex; justify-content: space-between; align-items: center; gap: 12px; padding-bottom: 14px; border-bottom: 1px solid var(--border); }
    .team { padding: 12px 0; border-bottom: 1px solid #f1f5f9; }
    .team:last-child { border-bottom: none; padding-bottom: 0; }
    .team-title { font-weight: 600; font-size: 14px; margin-bottom: 6px; }
    .shift-row { font-size: 14px; line-height: 1.6; color: #334155; }
    .btn { background: var(--accent); color: #fff; border: none; border-radius: 8px; padding: 9px 14px; font-size: 13px; font-weight: 600; cursor: pointer; white-space: nowrap; }
    .btn:hover { background: #047857; }
    .btn-dark { background: #0f172a; }
    .btn-dark:hover { background: #1e293b; }
    .controls { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; }
    input[type="date"], input[type="file"] { border: 1px solid var(--border); border-radius: 8px; padding: 8px 12px; font-size: 14px; background: #fff; }
    .toast { position: fixed; bottom: 24px; right: 24px; background: #0f172a; color: #fff; padding: 12px 18px; border-radius: 10px; font-size: 14px; display: none; z-index: 999; }
  </style>
</head>
<body>
  <div class="wrap">
    <h1>ทีม Order Management — ตารางวันทำงาน</h1>
    <div class="sub">ดึงข้อมูลอัตโนมัติจาก Google Sheets และรองรับการอัปโหลดไฟล์ Excel (.xlsx)</div>

    <div class="grid">
      <div class="card" id="todayCard">กำลังโหลดตารางงานวันนี้...</div>
      <div class="card" id="tomorrowCard">กำลังโหลดตารางงานพรุ่งนี้...</div>
    </div>

    <div class="card" style="margin-bottom:24px;">
      <h2 style="font-size:17px;margin:0 0 12px;">ค้นหาตารางงานตามวันที่</h2>
      <div class="controls" style="margin-bottom:16px;">
        <input type="date" id="datePicker" />
        <button class="btn btn-dark" onclick="searchByDate()">ค้นหา</button>
      </div>
      <div id="customCard" style="color:#64748b;font-size:14px;">เลือกวันที่แล้วกด "ค้นหา" เพื่อดูตารางการทำงาน</div>
    </div>

    <div class="card">
      <h2 style="font-size:17px;margin:0 0 12px;">อัปโหลดไฟล์ Excel (.xlsx) ไปยัง Google Sheets</h2>
      <div class="controls">
        <input type="file" id="excelInput" accept=".xlsx,.xls" />
        <button class="btn" onclick="uploadExcel()">อัปโหลดและอัปเดตตารางงาน</button>
      </div>
      <div id="uploadStatus" style="margin-top:12px;font-size:13px;color:#475569;"></div>
    </div>
  </div>

  <div class="toast" id="toast">คัดลอกเรียบร้อยแล้ว</div>

  <script>
    const TEAM_ORDER = [
      { key: 'Oursource', label: '👥 ทีม Oursource' },
      { key: '3BB Tier1', label: '⭐ ทีม 3BB Tier1' },
      { key: 'Oursource Dotline', label: '🌐 ทีม Oursource Dotline' },
      { key: '3BB Dotline', label: '📡 ทีม 3BB Dotline' }
    ];

    function showToast(msg) {
      const el = document.getElementById('toast');
      el.textContent = msg;
      el.style.display = 'block';
      setTimeout(() => { el.style.display = 'none'; }, 2400);
    }

    function copyText(text) {
      navigator.clipboard.writeText(text).then(() => showToast('คัดลอกเรียบร้อยแล้ว'));
    }

    function renderScheduleCard(containerId, title, data) {
      const el = document.getElementById(containerId);
      if (!data || !data.found) {
        el.innerHTML = '<div class="card-head"><strong>' + title + '</strong></div><p style="color:#64748b;font-size:14px;">' + (data && data.reason ? data.reason : 'ไม่พบข้อมูล') + '</p>';
        return;
      }
      const teamsHtml = TEAM_ORDER.map(function (t) {
        const morning = data.teams[t.key].morning.length ? data.teams[t.key].morning.join(', ') : '-';
        const late = data.teams[t.key].late.length ? data.teams[t.key].late.join(', ') : '-';
        return '<div class="team"><div class="team-title">' + t.label + '</div><div class="shift-row">🌅 กะเช้า: ' + morning + '</div><div class="shift-row">🌤️ กะสาย: ' + late + '</div></div>';
      }).join('');

      el.innerHTML =
        '<div class="card-head"><div><div style="font-weight:700;font-size:16px;">' + title + '</div><div style="font-size:13px;color:#64748b;">' + data.displayDate + ' · ' + (data.sheetName || '') + '</div></div>' +
        '<button class="btn" id="copy_' + containerId + '">📋 คัดลอกตารางงาน</button></div>' + teamsHtml;

      document.getElementById('copy_' + containerId).onclick = function () {
        copyText(data.lineMessage);
      };
    }

    function loadInitial() {
      google.script.run.withSuccessHandler(function (res) {
        renderScheduleCard('todayCard', 'ตารางงานวันนี้ (Today)', res.today);
        renderScheduleCard('tomorrowCard', 'ตารางงานพรุ่งนี้ (Tomorrow)', res.tomorrow);
      }).getTodayAndTomorrowSchedules();
    }

    function searchByDate() {
      const val = document.getElementById('datePicker').value;
      if (!val) return;
      document.getElementById('customCard').textContent = 'กำลังค้นหา...';
      google.script.run.withSuccessHandler(function (res) {
        renderScheduleCard('customCard', 'ตารางงานวันที่เลือก', res);
      }).getScheduleByIsoDate(val);
    }

    function uploadExcel() {
      const input = document.getElementById('excelInput');
      const status = document.getElementById('uploadStatus');
      if (!input.files || !input.files[0]) {
        status.textContent = 'กรุณาเลือกไฟล์ .xlsx ก่อนอัปโหลด';
        return;
      }
      const reader = new FileReader();
      reader.onload = function (e) {
        const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
        const payload = wb.SheetNames.map(function (name) {
          const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '', raw: false });
          return { name: name, rows: rows };
        });
        status.textContent = 'กำลังอัปเดต ' + payload.length + ' ชีทลง Google Sheets...';
        google.script.run
          .withSuccessHandler(function (res) {
            status.textContent = 'อัปเดตสำเร็จ ' + res.updatedCount + ' ชีท (' + res.updatedSheets.join(', ') + ')';
            showToast('อัปเดตตารางงานลง Google Sheets สำเร็จ');
            loadInitial();
          })
          .withFailureHandler(function (err) {
            status.textContent = 'เกิดข้อผิดพลาด: ' + err.message;
          })
          .uploadExcelSheets(payload);
      };
      reader.readAsArrayBuffer(input.files[0]);
    }

    window.onload = loadInitial;
  </script>
</body>
</html>
`;
}
