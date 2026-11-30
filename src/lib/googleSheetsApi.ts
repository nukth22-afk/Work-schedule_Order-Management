import {
  DaySchedule,
  ParsedExcelSheet,
  SpreadsheetTabInfo,
  UploadPlanItem,
} from '../types/schedule';
import {
  createEmptyTeams,
  extractDayScheduleFromRows,
  findBestSheetForDate,
  parseISODate,
  parseSheetMonthYear,
} from './scheduleParser';

const SHEETS_BASE_URL = 'https://sheets.googleapis.com/v4/spreadsheets';

interface SheetsApiError {
  error?: {
    code?: number;
    message?: string;
    status?: string;
  };
}

async function handleApiResponse<T>(res: Response): Promise<T> {
  if (!res.ok) {
    let detail = `HTTP ${res.status}`;
    try {
      const errBody = (await res.json()) as SheetsApiError;
      if (errBody?.error?.message) {
        detail = errBody.error.message;
      }
    } catch {
      // ignore json parse failure
    }
    if (res.status === 401) {
      throw new Error('สิทธิ์การเข้าถึงหมดอายุ กรุณาลงชื่อเข้าใช้ Google ใหม่อีกครั้ง');
    }
    if (res.status === 403) {
      if (
        detail.toLowerCase().includes('insufficient authentication scopes') ||
        detail.toLowerCase().includes('insufficient_scope')
      ) {
        throw new Error(
          'ยังไม่ได้ติ๊กอนุญาตสิทธิ์ Google Sheets ในหน้าต่างยืนยันของ Google กรุณากด "ขอสิทธิ์ Google Sheets ใหม่" แล้วติ๊กถูก (✓) ที่ช่องสิทธิ์ Google Sheets'
        );
      }
      throw new Error(
        `บัญชี Google นี้ไม่มีสิทธิ์เข้าถึงหรือแก้ไขไฟล์ Google Sheet นี้ (${detail})`
      );
    }
    if (res.status === 404) {
      throw new Error('ไม่พบ Google Sheet ตาม ID ที่ระบุ กรุณาตรวจสอบ Spreadsheet ID');
    }
    throw new Error(`เกิดข้อผิดพลาดจาก Google Sheets API: ${detail}`);
  }
  return (await res.json()) as T;
}

export async function fetchSpreadsheetMeta(
  accessToken: string,
  spreadsheetId: string
): Promise<{ title: string; sheets: SpreadsheetTabInfo[] }> {
  const url = `${SHEETS_BASE_URL}/${encodeURIComponent(
    spreadsheetId
  )}?fields=properties.title,sheets.properties(sheetId,title)`;

  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${accessToken}` },
  });

  const data = await handleApiResponse<{
    properties?: { title?: string };
    sheets?: Array<{ properties?: { sheetId?: number; title?: string } }>;
  }>(res);

  const sheets: SpreadsheetTabInfo[] = (data.sheets ?? []).map((item) => {
    const title = item.properties?.title ?? '';
    const { monthIndex, year } = parseSheetMonthYear(title);
    return {
      sheetId: item.properties?.sheetId ?? 0,
      title,
      monthIndex,
      year,
    };
  });

  return {
    title: data.properties?.title ?? 'Order Management Schedule',
    sheets,
  };
}

export async function fetchSheetValues(
  accessToken: string,
  spreadsheetId: string,
  sheetTitle: string
): Promise<string[][]> {
  const safeRange = `'${sheetTitle.replace(/'/g, "''")}'!A1:AZ200`;
  const url = `${SHEETS_BASE_URL}/${encodeURIComponent(
    spreadsheetId
  )}/values/${encodeURIComponent(safeRange)}?valueRenderOption=FORMATTED_VALUE`;

  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${accessToken}` },
  });

  const data = await handleApiResponse<{ values?: string[][] }>(res);
  return data.values ?? [];
}

/**
 * Fetches DaySchedules for one or more ISO dates (e.g. Today + Tomorrow) while
 * caching sheet fetches per tab so dates in the same month only hit the API once.
 */
export async function fetchSchedulesForDates(
  accessToken: string,
  spreadsheetId: string,
  isoDates: string[],
  knownSheets?: SpreadsheetTabInfo[]
): Promise<{
  schedules: Record<string, DaySchedule>;
  sheets: SpreadsheetTabInfo[];
  spreadsheetTitle?: string;
}> {
  let sheets = knownSheets;
  let spreadsheetTitle: string | undefined;

  if (!sheets) {
    const meta = await fetchSpreadsheetMeta(accessToken, spreadsheetId);
    sheets = meta.sheets;
    spreadsheetTitle = meta.title;
  }

  const sheetDataCache = new Map<string, string[][]>();
  const schedules: Record<string, DaySchedule> = {};

  for (const isoDate of isoDates) {
    const info = parseISODate(isoDate);
    const matched = findBestSheetForDate(sheets, info.year, info.monthIndex);

    if (!matched) {
      schedules[isoDate] = {
        isoDate,
        displayDate: info.displayDate,
        thaiWeekday: info.thaiWeekday,
        sheetName: null,
        found: false,
        reason: `ไม่พบชีทของเดือน ${String(info.monthIndex + 1).padStart(2, '0')}/${info.year} ใน Google Sheet`,
        teams: createEmptyTeams(),
        totalMorning: 0,
        totalLate: 0,
      };
      continue;
    }

    let rows = sheetDataCache.get(matched.title);
    if (!rows) {
      rows = await fetchSheetValues(accessToken, spreadsheetId, matched.title);
      sheetDataCache.set(matched.title, rows);
    }

    schedules[isoDate] = extractDayScheduleFromRows(rows, isoDate, matched.title);
  }

  return { schedules, sheets, spreadsheetTitle };
}

/**
 * Plans how uploaded Excel sheets will map to existing tabs in the target Google Sheet.
 */
export function buildUploadPlan(
  existingSheets: SpreadsheetTabInfo[],
  parsedSheets: ParsedExcelSheet[]
): UploadPlanItem[] {
  return parsedSheets.map((sheet) => {
    // 1. Exact clean name match (trimmed, case-insensitive)
    const byExactName = existingSheets.find(
      (ex) =>
        ex.title.replace(/\s+/g, ' ').trim().toLowerCase() ===
        sheet.cleanName.toLowerCase()
    );
    if (byExactName) {
      return {
        sheet,
        targetTitle: byExactName.title,
        action: 'overwrite',
        existingSheetId: byExactName.sheetId,
      };
    }

    // 2. Same month & year match (including yearless match if uploaded sheet is yearless)
    if (sheet.monthIndex !== null) {
      const byMonthYear = existingSheets.find(
        (ex) =>
          ex.monthIndex === sheet.monthIndex &&
          (ex.year === sheet.year || ex.year === null || sheet.year === null)
      );
      if (byMonthYear) {
        return {
          sheet,
          targetTitle: byMonthYear.title,
          action: 'overwrite',
          existingSheetId: byMonthYear.sheetId,
        };
      }
    }

    return {
      sheet,
      targetTitle: sheet.cleanName,
      action: 'create',
    };
  });
}

/**
 * Executes the confirmed upload plan: creates missing tabs, clears matched tabs,
 * and writes normalized Excel rows into the Google Sheet.
 */
export async function executeUploadPlan(
  accessToken: string,
  spreadsheetId: string,
  plan: UploadPlanItem[],
  onProgress?: (current: number, total: number, sheetName: string) => void
): Promise<{ created: number; overwritten: number }> {
  const tabsToCreate = plan.filter((item) => item.action === 'create');

  if (tabsToCreate.length > 0) {
    const batchRes = await fetch(
      `${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${accessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          requests: tabsToCreate.map((item) => ({
            addSheet: {
              properties: {
                title: item.targetTitle,
              },
            },
          })),
        }),
      }
    );
    await handleApiResponse(batchRes);
  }

  let created = 0;
  let overwritten = 0;

  for (let i = 0; i < plan.length; i++) {
    const item = plan[i];
    onProgress?.(i + 1, plan.length, item.targetTitle);

    const escapedTitle = `'${item.targetTitle.replace(/'/g, "''")}'`;

    if (item.action === 'overwrite') {
      const clearRes = await fetch(
        `${SHEETS_BASE_URL}/${encodeURIComponent(
          spreadsheetId
        )}/values/${encodeURIComponent(`${escapedTitle}!A1:ZZ500`)}:clear`,
        {
          method: 'POST',
          headers: {
            Authorization: `Bearer ${accessToken}`,
            'Content-Type': 'application/json',
          },
          body: JSON.stringify({}),
        }
      );
      await handleApiResponse(clearRes);
      overwritten++;
    } else {
      created++;
    }

    const updateRes = await fetch(
      `${SHEETS_BASE_URL}/${encodeURIComponent(
        spreadsheetId
      )}/values/${encodeURIComponent(`${escapedTitle}!A1`)}?valueInputOption=USER_ENTERED`,
      {
        method: 'PUT',
        headers: {
          Authorization: `Bearer ${accessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          range: `${escapedTitle}!A1`,
          majorDimension: 'ROWS',
          values: item.sheet.rows,
        }),
      }
    );
    await handleApiResponse(updateRes);
  }

  return { created, overwritten };
}
