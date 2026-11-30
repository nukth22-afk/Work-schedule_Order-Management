import * as XLSX from 'xlsx';
import {
  DaySchedule,
  ParsedExcelSheet,
  TEAM_ORDER,
  TeamKey,
  TeamShiftRoster,
} from '../types/schedule';

const MONTH_PATTERNS: Array<{ index: number; short: string; patterns: RegExp[] }> = [
  { index: 0, short: 'JAN', patterns: [/\bjan(?:uary)?\b/i, /ม\.?\s*ค\.?/, /มกราคม/] },
  { index: 1, short: 'FEB', patterns: [/\bfeb(?:ruary)?\b/i, /ก\.?\s*พ\.?/, /กุมภาพันธ์/] },
  { index: 2, short: 'MAR', patterns: [/\bmar(?:ch)?\b/i, /มี\.?\s*ค\.?/, /มีนาคม/] },
  { index: 3, short: 'APR', patterns: [/\bapr(?:il)?\b/i, /เม\.?\s*ย\.?/, /เมษายน/] },
  { index: 4, short: 'MAY', patterns: [/\bmay\b/i, /พ\.?\s*ค\.?/, /พฤษภาคม/] },
  { index: 5, short: 'JUN', patterns: [/\bjun(?:e)?\b/i, /มิ\.?\s*ย\.?/, /มิถุนายน/] },
  { index: 6, short: 'JUL', patterns: [/\bjul(?:y)?\b/i, /ก\.?\s*ค\.?/, /กรกฎาคม/] },
  { index: 7, short: 'AUG', patterns: [/\baug(?:ust)?\b/i, /ส\.?\s*ค\.?/, /สิงหาคม/] },
  { index: 8, short: 'SEP', patterns: [/\bsep(?:t|tember)?\b/i, /ก\.?\s*ย\.?/, /กันยายน/] },
  { index: 9, short: 'OCT', patterns: [/\boct(?:ober)?\b/i, /ต\.?\s*ค\.?/, /ตุลาคม/] },
  { index: 10, short: 'NOV', patterns: [/\bnov(?:ember)?\b/i, /พ\.?\s*ย\.?/, /พฤศจิกายน/] },
  { index: 11, short: 'DEC', patterns: [/\bdec(?:ember)?\b/i, /ธ\.?\s*ค\.?/, /ธันวาคม/] },
];

export const THAI_WEEKDAYS = [
  'วันอาทิตย์',
  'วันจันทร์',
  'วันอังคาร',
  'วันพุธ',
  'วันพฤหัสบดี',
  'วันศุกร์',
  'วันเสาร์',
];

export const THAI_WEEKDAYS_SHORT = [
  'อาทิตย์',
  'จันทร์',
  'อังคาร',
  'พุธ',
  'พฤหัสบดี',
  'ศุกร์',
  'เสาร์',
];

export const THAI_MONTHS = [
  'มกราคม',
  'กุมภาพันธ์',
  'มีนาคม',
  'เมษายน',
  'พฤษภาคม',
  'มิถุนายน',
  'กรกฎาคม',
  'สิงหาคม',
  'กันยายน',
  'ตุลาคม',
  'พฤศจิกายน',
  'ธันวาคม',
];

export const ENGLISH_MONTHS_SHORT = [
  'JAN',
  'FEB',
  'MAR',
  'APR',
  'MAY',
  'JUN',
  'JUL',
  'AUG',
  'SEP',
  'OCT',
  'NOV',
  'DEC',
];

/**
 * Returns current date parts in Asia/Bangkok timezone (UTC+7).
 */
export function getBangkokDateParts(offsetDays = 0): {
  year: number;
  monthIndex: number; // 0-11
  day: number;
  weekdayIndex: number; // 0=Sun..6=Sat
  isoDate: string;
} {
  const now = new Date();
  // Format current Bangkok date as YYYY-MM-DD
  const formatter = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Bangkok',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
  });
  const baseIso = formatter.format(now); // e.g. "2026-11-30"
  const [y, m, d] = baseIso.split('-').map(Number);
  const utcDate = new Date(Date.UTC(y, m - 1, d + offsetDays));
  const year = utcDate.getUTCFullYear();
  const monthIndex = utcDate.getUTCMonth();
  const day = utcDate.getUTCDate();
  const weekdayIndex = utcDate.getUTCDay();
  const isoDate = `${year}-${String(monthIndex + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
  return { year, monthIndex, day, weekdayIndex, isoDate };
}

export function parseISODate(isoDate: string): {
  year: number;
  monthIndex: number;
  day: number;
  weekdayIndex: number;
  displayDate: string;
  thaiWeekday: string;
} {
  const [y, m, d] = isoDate.split('-').map(Number);
  const utcDate = new Date(Date.UTC(y, m - 1, d));
  const year = utcDate.getUTCFullYear();
  const monthIndex = utcDate.getUTCMonth();
  const day = utcDate.getUTCDate();
  const weekdayIndex = utcDate.getUTCDay();
  const displayDate = `${String(day).padStart(2, '0')}/${String(monthIndex + 1).padStart(2, '0')}/${year}`;
  return {
    year,
    monthIndex,
    day,
    weekdayIndex,
    displayDate,
    thaiWeekday: THAI_WEEKDAYS[weekdayIndex],
  };
}

export function shiftISODate(isoDate: string, deltaDays: number): string {
  const [y, m, d] = isoDate.split('-').map(Number);
  const utcDate = new Date(Date.UTC(y, m - 1, d + deltaDays));
  return `${utcDate.getUTCFullYear()}-${String(utcDate.getUTCMonth() + 1).padStart(2, '0')}-${String(utcDate.getUTCDate()).padStart(2, '0')}`;
}

/**
 * Extracts month (0-11) and optional Gregorian year from messy Thai/English sheet names
 * such as "ตาารางงาน JAN 2026 ", "ตารางงาน  OCT", "ตารางงาน NOV  ", "ตารางงาน DEC".
 */
export function parseSheetMonthYear(sheetName: string): {
  monthIndex: number | null;
  year: number | null;
} {
  const cleaned = sheetName.replace(/\s+/g, ' ').trim();
  let monthIndex: number | null = null;
  for (const item of MONTH_PATTERNS) {
    if (item.patterns.some((re) => re.test(cleaned))) {
      monthIndex = item.index;
      break;
    }
  }

  let year: number | null = null;
  const yearMatch = cleaned.match(/\b(20\d{2}|25\d{2})\b/);
  if (yearMatch) {
    const num = Number(yearMatch[1]);
    year = num >= 2400 ? num - 543 : num;
  }

  return { monthIndex, year };
}

/**
 * Cleans messy Excel sheet tab names while preserving month/year clarity.
 * E.g. "ตาารางงาน JAN 2026 " -> "ตารางงาน JAN 2026", "ตารางงาน  OCT" -> "ตารางงาน OCT"
 */
export function normalizeSheetName(rawName: string): string {
  return rawName
    .replace(/ตา+รางงาน/g, 'ตารางงาน')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Finds the best matching sheet from a list for a given (year, monthIndex).
 * Priority:
 *  1) Exact month + exact year
 *  2) Exact month + no year specified in sheet title (e.g. "ตารางงาน NOV", "ตารางงาน DEC")
 */
export function findBestSheetForDate<T extends { title?: string; cleanName?: string; monthIndex: number | null; year: number | null }>(
  sheets: T[],
  year: number,
  monthIndex: number
): T | null {
  const exactYear = sheets.find(
    (s) => s.monthIndex === monthIndex && s.year === year
  );
  if (exactYear) return exactYear;

  const yearless = sheets.find(
    (s) => s.monthIndex === monthIndex && s.year === null
  );
  if (yearless) return yearless;

  return null;
}

/**
 * Detects which of the 4 Order Management teams a Column A string represents.
 * Checks Dotline teams BEFORE base teams so "Oursource Dotline" never matches "Oursource".
 */
export function detectTeamKey(rawColA: unknown): TeamKey | null {
  const text = String(rawColA ?? '')
    .replace(/\s+/g, ' ')
    .trim();
  if (!text) return null;
  const lower = text.toLowerCase();

  if (lower.includes('dotline')) {
    if (lower.includes('3bb')) return '3BB Dotline';
    if (lower.includes('oursource') || lower.includes('outsource')) {
      return 'Oursource Dotline';
    }
  }
  if (lower.includes('3bb') && (lower.includes('tier') || lower.includes('t1'))) {
    return '3BB Tier1';
  }
  if (lower.includes('oursource') || lower.includes('outsource')) {
    return 'Oursource';
  }
  return null;
}

/**
 * Returns true if a Column A or Column B value is a summary/header row rather than an employee name.
 */
export function isSummaryOrHeaderRow(rawColB: string, rawColA = ''): boolean {
  const name = rawColB.replace(/\s+/g, ' ').trim();
  const colA = rawColA.replace(/\s+/g, ' ').trim().toLowerCase();

  if (!name) return true;
  if (/^\d+$/.test(name)) return true;

  const lower = name.toLowerCase();

  const exactSkips = new Set([
    'man per day',
    'man/day',
    'man perday',
    'เช้า',
    'สาย',
    'หยุด',
    'ลา',
    'ot เช้า',
    'ot สาย',
    '3+, โยกงาน เช้า',
    '3+, โยกงาน สาย',
    '3+ เช้า',
    '3+ สาย',
    'โยกงาน เช้า',
    'โยกงาน สาย',
    'โทร confirm',
    'confirm',
    'รวม',
    'รวมทั้งหมด',
    'สรุป',
    'total',
    'summary',
    'group',
    'day',
    'ชื่อ',
    'ชื่อพนักงาน',
    'พนักงาน',
    'name',
    'staff',
    'team',
    'ทีม',
    'ลำดับ',
    'no',
    'no.',
    'หมายเหตุ',
    'remark',
    'note',
    '-',
  ]);

  if (exactSkips.has(lower)) return true;

  const partialSkips = [
    'man per day',
    'man/day',
    'โยกงาน',
    'โทร confirm',
    'โทรconfirm',
    '3+,',
    '3+ ',
    '3+เช้า',
    '3+สาย',
    'รวมกะ',
    'รวมพนักงาน',
    'สรุปยอด',
  ];

  if (partialSkips.some((kw) => lower.includes(kw))) return true;

  if (
    colA &&
    !detectTeamKey(colA) &&
    (colA.includes('man per day') ||
      colA.includes('สรุป') ||
      colA.includes('total') ||
      colA.includes('รวม') ||
      colA.includes('หมายเหตุ'))
  ) {
    return true;
  }

  return false;
}

/**
 * Cleans typos and duplicate Thai combining vowels/tone marks in employee names.
 * Specifically ensures "พี่ี่โอม" -> "พี่โอม" and removes duplicate Thai tone/vowel marks.
 */
export function cleanEmployeeName(rawName: string): string {
  let cleaned = String(rawName ?? '')
    .replace(/\u200B|\uFEFF/g, '')
    .replace(/\s+/g, ' ')
    .trim();

  // Fix repeated Thai vowel+tone clusters such as "พี่ี่โอม" -> "พี่โอม"
  cleaned = cleaned
    .replace(/(ี่){2,}/g, 'ี่')
    .replace(/ี+่+/g, 'ี่')
    .replace(/ิ+่+/g, 'ิ่')
    .replace(/([\u0E31\u0E34-\u0E3A\u0E47-\u0E4E])\1+/g, '$1')
    .replace(/พี่ี่/g, 'พี่');

  return cleaned.trim();
}

/**
 * Classifies a shift cell value into 'morning' | 'late' | null.
 * - "เช้า" / "OT เช้า" -> 'morning'
 * - "สาย" / "OT สาย" -> 'late'
 * - "หยุด", "ลา", empty, etc. -> null
 */
export function classifyShiftCell(rawValue: unknown): 'morning' | 'late' | null {
  const val = String(rawValue ?? '')
    .replace(/\s+/g, ' ')
    .trim();
  if (!val) return null;

  const lower = val.toLowerCase();

  // Explicitly exclude leave / off values
  if (
    lower === 'หยุด' ||
    lower === 'ลา' ||
    lower === 'off' ||
    lower === '-' ||
    lower.startsWith('หยุด') ||
    lower.startsWith('ลา')
  ) {
    return null;
  }

  // Morning shift ("เช้า" or "OT เช้า")
  if (
    val === 'เช้า' ||
    /^ot\s*เช้า$/i.test(val) ||
    /^เช้า\s*\(?ot\)?$/i.test(val) ||
    lower === 'otเช้า'
  ) {
    return 'morning';
  }

  // Late shift ("สาย" or "OT สาย")
  if (
    val === 'สาย' ||
    /^ot\s*สาย$/i.test(val) ||
    /^สาย\s*\(?ot\)?$/i.test(val) ||
    lower === 'otสาย'
  ) {
    return 'late';
  }

  return null;
}

/**
 * Parses a day-number cell in Row 4 (index 3) such as "01", "1", 1, or "01/11/2026".
 */
export function parseDayNumberCell(rawCell: unknown): number | null {
  if (rawCell === null || rawCell === undefined || rawCell === '') return null;
  if (typeof rawCell === 'number' && Number.isFinite(rawCell)) {
    const rounded = Math.round(rawCell);
    if (rounded >= 1 && rounded <= 31) return rounded;
    return null;
  }
  const str = String(rawCell).trim();
  if (/^0?[1-9]$|^[12]\d$|^3[01]$/.test(str)) {
    return parseInt(str, 10);
  }
  const slashMatch = str.match(/^0?([1-9]|[12]\d|3[01])[/.-]\d{1,2}/);
  if (slashMatch) {
    return parseInt(slashMatch[1], 10);
  }
  return null;
}

export function createEmptyTeams(): Record<TeamKey, TeamShiftRoster> {
  return {
    Oursource: { morning: [], late: [] },
    '3BB Tier1': { morning: [], late: [] },
    'Oursource Dotline': { morning: [], late: [] },
    '3BB Dotline': { morning: [], late: [] },
  };
}

/**
 * Parses a 2D sheet grid (from Google Sheets API or SheetJS) for a specific date.
 * Specification:
 *  - Row 3 (index 2): Weekday names starting from Col C (index 2)
 *  - Row 4 (index 3): Day numbers (01..31) starting from Col C (index 2)
 *  - Col A (index 0): 4 Team group names (may appear only on first row of each group)
 *  - Col B (index 1): Employee names under each group
 */
export function extractDayScheduleFromRows(
  rows: string[][],
  isoDate: string,
  sheetName: string | null
): DaySchedule {
  const dateInfo = parseISODate(isoDate);
  const teams = createEmptyTeams();

  if (!rows || rows.length < 5) {
    return {
      isoDate,
      displayDate: dateInfo.displayDate,
      thaiWeekday: dateInfo.thaiWeekday,
      sheetName,
      found: false,
      reason: 'ไม่พบข้อมูลแถวตารางงานในชีทนี้',
      teams,
      totalMorning: 0,
      totalLate: 0,
    };
  }

  // Locate the day column starting from Col C (index 2), prioritizing Row 4 (index 3).
  let dayRowIndex = 3;
  let targetColIndex = -1;

  const searchDayRow = (rIdx: number): number => {
    const row = rows[rIdx];
    if (!row) return -1;
    for (let c = 2; c < row.length; c++) {
      const parsed = parseDayNumberCell(row[c]);
      if (parsed === dateInfo.day) {
        return c;
      }
    }
    return -1;
  };

  targetColIndex = searchDayRow(3);
  if (targetColIndex === -1) {
    // Fallback check nearby header rows (rows 2..5) in case of slight offset
    for (const candidateRow of [2, 4, 1, 0]) {
      const foundCol = searchDayRow(candidateRow);
      if (foundCol !== -1) {
        dayRowIndex = candidateRow;
        targetColIndex = foundCol;
        break;
      }
    }
  }

  if (targetColIndex === -1) {
    return {
      isoDate,
      displayDate: dateInfo.displayDate,
      thaiWeekday: dateInfo.thaiWeekday,
      sheetName,
      found: false,
      reason: `ไม่พบคอลัมน์วันที่ ${String(dateInfo.day).padStart(2, '0')} ในชีท ${sheetName ?? ''}`.trim(),
      teams,
      totalMorning: 0,
      totalLate: 0,
    };
  }

  let currentTeam: TeamKey | null = null;
  let detectedAnyTeam = false;

  for (let r = dayRowIndex + 1; r < rows.length; r++) {
    const row = rows[r];
    if (!row || row.length === 0) continue;

    const rawColA = String(row[0] ?? '').trim();
    const rawColB = String(row[1] ?? '').trim();

    // Update current team if Column A contains one of the 4 known team headers
    if (rawColA) {
      const detected = detectTeamKey(rawColA);
      if (detected) {
        currentTeam = detected;
        detectedAnyTeam = true;
      } else if (
        rawColA.toLowerCase() === 'group' ||
        rawColA.toLowerCase().includes('man per day') ||
        rawColA.toLowerCase().includes('total') ||
        rawColA.includes('สรุป') ||
        rawColA.includes('รวม')
      ) {
        // Reached sub-header or summary section
        currentTeam = null;
        continue;
      }
    }

    if (!currentTeam) continue;
    if (isSummaryOrHeaderRow(rawColB, rawColA)) continue;

    const employeeName = cleanEmployeeName(rawColB);
    if (!employeeName) continue;

    const shiftType = classifyShiftCell(row[targetColIndex]);
    if (!shiftType) continue;

    const list = teams[currentTeam][shiftType];
    if (!list.includes(employeeName)) {
      list.push(employeeName);
    }
  }

  const totalMorning = TEAM_ORDER.reduce(
    (sum, t) => sum + teams[t.key].morning.length,
    0
  );
  const totalLate = TEAM_ORDER.reduce(
    (sum, t) => sum + teams[t.key].late.length,
    0
  );

  return {
    isoDate,
    displayDate: dateInfo.displayDate,
    thaiWeekday: dateInfo.thaiWeekday,
    sheetName,
    found: detectedAnyTeam,
    reason: detectedAnyTeam
      ? undefined
      : 'ไม่พบกลุ่มทีมหลักในคอลัมน์ A ของชีทนี้',
    teams,
    totalMorning,
    totalLate,
  };
}

/**
 * Formats a DaySchedule into the EXACT LINE message specification.
 */
export function formatLineMessage(schedule: DaySchedule): string {
  const divider = '━━━━━━━━━━━━━━━━━━━';
  const sections = TEAM_ORDER.map((team) => {
    const roster = schedule.teams[team.key];
    const morningText = roster.morning.length > 0 ? roster.morning.join(', ') : '-';
    const lateText = roster.late.length > 0 ? roster.late.join(', ') : '-';
    return `${team.lineHeader}\n🌅 กะเช้า: ${morningText}\n🌤️ กะสาย: ${lateText}`;
  });

  return [
    '📢 ทีม Order Management',
    `📅 (${schedule.displayDate})`,
    divider,
    sections.join('\n\n'),
    divider,
  ].join('\n');
}

/**
 * Copies text to clipboard safely (works inside sandboxed iframes too).
 */
export async function copyToClipboard(text: string): Promise<boolean> {
  try {
    if (navigator.clipboard && window.isSecureContext) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {
    // Fallback to execCommand below
  }

  try {
    const textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.style.position = 'fixed';
    textarea.style.left = '-9999px';
    textarea.style.top = '0';
    document.body.appendChild(textarea);
    textarea.focus();
    textarea.select();
    const ok = document.execCommand('copy');
    document.body.removeChild(textarea);
    return ok;
  } catch {
    return false;
  }
}

/**
 * Reads an uploaded .xlsx file using SheetJS, cleans employee typos in preview stats,
 * and returns normalized 2D string grids ready to upload to Google Sheets or preview locally.
 */
export async function parseExcelWorkbook(file: File): Promise<ParsedExcelSheet[]> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', raw: false });

  const parsedSheets: ParsedExcelSheet[] = [];

  for (const originalName of workbook.SheetNames) {
    const worksheet = workbook.Sheets[originalName];
    if (!worksheet) continue;

    const rawRows = XLSX.utils.sheet_to_json<unknown[]>(worksheet, {
      header: 1,
      defval: '',
      raw: false,
      blankrows: true,
    });

    // Normalize every cell to string & trim trailing completely empty rows
    const rows: string[][] = rawRows.map((row) =>
      Array.isArray(row) ? row.map((cell) => (cell === null || cell === undefined ? '' : String(cell))) : []
    );

    while (rows.length > 0 && rows[rows.length - 1].every((c) => c.trim() === '')) {
      rows.pop();
    }

    if (rows.length === 0) continue;

    // Inspect day count in row 4 (index 3) and employee count + typos
    let detectedDays = 0;
    const row4 = rows[3] || [];
    for (let c = 2; c < row4.length; c++) {
      if (parseDayNumberCell(row4[c]) !== null) {
        detectedDays++;
      }
    }

    let currentTeam: TeamKey | null = null;
    let detectedEmployees = 0;
    const cleanedTypos: Array<{ before: string; after: string }> = [];
    const seenTypoPairs = new Set<string>();

    for (let r = 4; r < rows.length; r++) {
      const row = rows[r];
      const rawColA = String(row[0] ?? '').trim();
      const rawColB = String(row[1] ?? '').trim();

      if (rawColA) {
        const team = detectTeamKey(rawColA);
        if (team) {
          currentTeam = team;
        } else if (
          rawColA.toLowerCase().includes('man per day') ||
          rawColA.toLowerCase().includes('total') ||
          rawColA.includes('สรุป')
        ) {
          currentTeam = null;
          continue;
        }
      }

      if (currentTeam && !isSummaryOrHeaderRow(rawColB, rawColA)) {
        detectedEmployees++;
        const cleaned = cleanEmployeeName(rawColB);
        if (cleaned !== rawColB.trim()) {
          const pairKey = `${rawColB.trim()}->${cleaned}`;
          if (!seenTypoPairs.has(pairKey)) {
            seenTypoPairs.add(pairKey);
            cleanedTypos.push({ before: rawColB.trim(), after: cleaned });
          }
          // Clean directly in the grid so Google Sheets gets clean names too
          row[1] = cleaned;
        }
      }
    }

    const { monthIndex, year } = parseSheetMonthYear(originalName);
    const cleanName = normalizeSheetName(originalName);
    const colCount = rows.reduce((max, r) => Math.max(max, r.length), 0);

    // Keep sheets that look like monthly schedules (either month name detected or day numbers detected)
    if (monthIndex !== null || detectedDays >= 15) {
      parsedSheets.push({
        originalName,
        cleanName,
        monthIndex,
        year,
        rows,
        rowCount: rows.length,
        colCount,
        detectedEmployees,
        detectedDays,
        cleanedTypos,
      });
    }
  }

  return parsedSheets;
}

/**
 * Generates and downloads a realistic sample Excel file matching
 * Work schedule_Order Management.xlsx for instant testing.
 */
export function downloadSampleExcelTemplate(): void {
  const wb = XLSX.utils.book_new();
  const today = getBangkokDateParts(0);
  const nextMonthIndex = (today.monthIndex + 1) % 12;
  const nextMonthYear = today.monthIndex === 11 ? today.year + 1 : today.year;

  const monthsToGenerate = [
    {
      name: `ตารางงาน ${ENGLISH_MONTHS_SHORT[today.monthIndex]} ${today.year}`,
      year: today.year,
      monthIndex: today.monthIndex,
    },
    {
      name: `ตารางงาน ${ENGLISH_MONTHS_SHORT[nextMonthIndex]} ${nextMonthYear}`,
      year: nextMonthYear,
      monthIndex: nextMonthIndex,
    },
  ];

  const sampleStaff: Array<{ team: TeamKey; members: string[] }> = [
    { team: 'Oursource', members: ['นุ๊ก', 'เอิร์ธ', 'มายด์', 'พี่ี่โอม', 'แพรว'] },
    { team: '3BB Tier1', members: ['ต้น', 'บีม', 'ฟ้า', 'ปอนด์'] },
    { team: 'Oursource Dotline', members: ['เจมส์', 'แนท', 'กิ๊ฟ'] },
    { team: '3BB Dotline', members: ['แบงค์', 'น้ำ', 'เตย'] },
  ];

  const shiftCycle = ['เช้า', 'เช้า', 'สาย', 'OT เช้า', 'สาย', 'หยุด', 'OT สาย', 'เช้า', 'ลา'];

  for (const m of monthsToGenerate) {
    const daysInMonth = new Date(Date.UTC(m.year, m.monthIndex + 1, 0)).getUTCDate();
    const row1: string[] = [`ตารางวันทำงาน ทีม Order Management — ${THAI_MONTHS[m.monthIndex]} ${m.year}`];
    const row2: string[] = [];
    const row3: string[] = ['ทีม', 'ชื่อพนักงาน'];
    const row4: string[] = ['', 'วันที่'];

    for (let d = 1; d <= daysInMonth; d++) {
      const wd = new Date(Date.UTC(m.year, m.monthIndex, d)).getUTCDay();
      row3.push(THAI_WEEKDAYS_SHORT[wd]);
      row4.push(String(d).padStart(2, '0'));
    }

    const aoa: string[][] = [row1, row2, row3, row4];
    let empSeed = 0;

    for (const group of sampleStaff) {
      group.members.forEach((member, idx) => {
        empSeed++;
        const row: string[] = [idx === 0 ? group.team : '', member];
        for (let d = 1; d <= daysInMonth; d++) {
          const val = shiftCycle[(d + empSeed * 2) % shiftCycle.length];
          row.push(val);
        }
        aoa.push(row);
      });
    }

    // Add realistic summary rows that parser must ignore
    const summaryLabels = [
      'Man Per day',
      'เช้า',
      'สาย',
      'หยุด',
      '3+, โยกงาน เช้า',
      '3+, โยกงาน สาย',
      'โทร Confirm',
    ];
    for (const label of summaryLabels) {
      const row = ['', label];
      for (let d = 1; d <= daysInMonth; d++) {
        row.push('0');
      }
      aoa.push(row);
    }

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(wb, ws, m.name);
  }

  XLSX.writeFile(wb, 'Work schedule_Order Management.xlsx');
}
