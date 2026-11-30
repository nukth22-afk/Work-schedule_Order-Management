import {
  DEFAULT_SPREADSHEET_ID,
  DaySchedule,
} from '../types/schedule';
import {
  createEmptyTeams,
  extractDayScheduleFromRows,
  parseISODate,
} from './scheduleParser';

interface GvizCell {
  v?: unknown;
  f?: string | null;
}

interface GvizResponse {
  status?: string;
  table?: {
    cols?: Array<{ label?: string }>;
    rows?: Array<{ c?: Array<GvizCell | null> }>;
  };
}

const MONTH_CANDIDATES: Record<number, string[]> = {
  0: ['JAN', 'JANUARY'],
  1: ['FEB', 'FEBRUARY'],
  2: ['MAR', 'MARCH'],
  3: ['APR', 'APRIL'],
  4: ['MAY'],
  5: ['JUNE', 'JUN'],
  6: ['JULY', 'JUL'],
  7: ['AUG', 'AUGUST'],
  8: ['SEP', 'SEPT', 'SEPTEMBER'],
  9: ['OCT', 'OCTOBER'],
  10: ['NOV', 'NOVEMBER'],
  11: ['DEC', 'DECEMBER'],
};

const clientSheetRowsCache = new Map<string, { fetchedAt: number; rows: string[][] }>();
const CACHE_TTL_MS = 60 * 1000;

function fetchGvizJsonp(
  spreadsheetId: string,
  sheetName: string,
  timeoutMs = 10000
): Promise<GvizResponse> {
  return new Promise((resolve, reject) => {
    const callbackName = `__omGvizCb_${Date.now()}_${Math.floor(Math.random() * 1e6)}`;
    const script = document.createElement('script');
    let settled = false;

    const cleanup = () => {
      if (script.parentNode) {
        script.parentNode.removeChild(script);
      }
      try {
        delete (window as unknown as Record<string, unknown>)[callbackName];
      } catch {
        (window as unknown as Record<string, unknown>)[callbackName] = undefined;
      }
    };

    const timer = window.setTimeout(() => {
      if (!settled) {
        settled = true;
        cleanup();
        reject(new Error('หมดเวลาเชื่อมต่อ Google Sheets'));
      }
    }, timeoutMs);

    (window as unknown as Record<string, unknown>)[callbackName] = (
      response: GvizResponse
    ) => {
      if (!settled) {
        settled = true;
        window.clearTimeout(timer);
        cleanup();
        resolve(response);
      }
    };

    script.onerror = () => {
      if (!settled) {
        settled = true;
        window.clearTimeout(timer);
        cleanup();
        reject(new Error('ไม่สามารถโหลดข้อมูลจาก Google Sheets ได้'));
      }
    };

    const tqx = `out:json;responseHandler:${callbackName}`;
    script.src = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(
      spreadsheetId
    )}/gviz/tq?tqx=${encodeURIComponent(tqx)}&headers=0&sheet=${encodeURIComponent(
      sheetName
    )}`;
    document.head.appendChild(script);
  });
}

function gvizToRows(resp: GvizResponse): string[][] {
  const rows = resp.table?.rows ?? [];
  return rows.map((row) =>
    (row.c ?? []).map((cell) => {
      if (!cell) return '';
      if (cell.f !== undefined && cell.f !== null) return String(cell.f);
      if (cell.v !== undefined && cell.v !== null) return String(cell.v);
      return '';
    })
  );
}

function buildCandidateSheetNames(year: number, monthIndex: number): string[] {
  const tokens = MONTH_CANDIDATES[monthIndex] ?? [];
  const candidates: string[] = [];

  for (const token of tokens) {
    // 1. Exact month + year (e.g. "ตารางงาน JAN 2026", "ตารางงาน Dec 2025")
    candidates.push(`ตารางงาน ${token} ${year}`);
    const titleCase = token.charAt(0) + token.slice(1).toLowerCase();
    if (titleCase !== token) {
      candidates.push(`ตารางงาน ${titleCase} ${year}`);
    }
  }

  for (const token of tokens) {
    // 2. Yearless tab (e.g. "ตารางงาน NOV", "ตารางงาน DEC", "ตารางงาน JUNE")
    candidates.push(`ตารางงาน ${token}`);
    const titleCase = token.charAt(0) + token.slice(1).toLowerCase();
    if (titleCase !== token) {
      candidates.push(`ตารางงาน ${titleCase}`);
    }
  }

  return Array.from(new Set(candidates));
}

function isValidScheduleGrid(rows: string[][], monthIndex: number): boolean {
  if (!rows || rows.length < 6) return false;
  // Confirm row 0/1/2/3/4 contains team markers or weekday/day structure
  const flatText = rows
    .slice(0, 40)
    .map((r) => String(r[0] ?? '').toLowerCase())
    .join(' ');
  const hasTeams =
    flatText.includes('oursource') ||
    flatText.includes('outsource') ||
    flatText.includes('3bb');
  if (!hasTeams) return false;

  // Guard against Google silently falling back to the first tab when a sheet name doesn't exist:
  // If row 0 col A has a month label, verify it doesn't belong to a DIFFERENT month!
  const headerCell = String(rows[0]?.[0] ?? '').trim().toUpperCase();
  if (headerCell) {
    const tokens = MONTH_CANDIDATES[monthIndex] ?? [];
    const allMonthTokens = Object.values(MONTH_CANDIDATES).flat();
    const matchedAnotherMonth = allMonthTokens.some(
      (tok) => headerCell.includes(tok) && !tokens.includes(tok)
    );
    if (matchedAnotherMonth) return false;
  }

  return true;
}

/**
 * Pure browser-side zero-login schedule fetcher via Google GViz JSONP.
 * Used automatically when hosted on static platforms like GitHub Pages where /api/* is unavailable.
 */
export async function fetchSchedulesDirectFromBrowser(
  isoDates: string[],
  forceRefresh = false,
  spreadsheetId = DEFAULT_SPREADSHEET_ID
): Promise<Record<string, DaySchedule>> {
  if (forceRefresh) {
    clientSheetRowsCache.clear();
  }

  const results: Record<string, DaySchedule> = {};

  for (const isoDate of isoDates) {
    const info = parseISODate(isoDate);
    const cacheKey = `${spreadsheetId}:${info.year}-${info.monthIndex}`;
    const cached = clientSheetRowsCache.get(cacheKey);

    if (cached && Date.now() - cached.fetchedAt < CACHE_TTL_MS) {
      const sheetLabel = cached.rows[0]?.[0]
        ? `ตารางงาน ${cached.rows[0][0].trim()}`
        : `เดือน ${info.monthIndex + 1}/${info.year}`;
      results[isoDate] = extractDayScheduleFromRows(cached.rows, isoDate, sheetLabel);
      continue;
    }

    const candidates = buildCandidateSheetNames(info.year, info.monthIndex);
    let matchedRows: string[][] | null = null;
    let matchedTitle: string | null = null;

    for (const candidateName of candidates) {
      try {
        const resp = await fetchGvizJsonp(spreadsheetId, candidateName);
        if (resp.status !== 'ok') continue;
        const rows = gvizToRows(resp);
        if (isValidScheduleGrid(rows, info.monthIndex)) {
          matchedRows = rows;
          matchedTitle = candidateName;
          break;
        }
      } catch {
        // try next candidate
      }
    }

    if (matchedRows && matchedTitle) {
      clientSheetRowsCache.set(cacheKey, {
        fetchedAt: Date.now(),
        rows: matchedRows,
      });
      results[isoDate] = extractDayScheduleFromRows(matchedRows, isoDate, matchedTitle);
    } else {
      results[isoDate] = {
        isoDate,
        displayDate: info.displayDate,
        thaiWeekday: info.thaiWeekday,
        sheetName: null,
        found: false,
        reason: `ไม่พบชีทของเดือน ${String(info.monthIndex + 1).padStart(2, '0')}/${info.year} ในตารางงาน`,
        teams: createEmptyTeams(),
        totalMorning: 0,
        totalLate: 0,
      };
    }
  }

  return results;
}
