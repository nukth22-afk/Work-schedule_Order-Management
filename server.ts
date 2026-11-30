import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import * as XLSX from 'xlsx';
import { createServer as createViteServer } from 'vite';
import {
  DEFAULT_SPREADSHEET_ID,
  DaySchedule,
  SpreadsheetTabInfo,
} from './src/types/schedule.ts';
import {
  createEmptyTeams,
  extractDayScheduleFromRows,
  findBestSheetForDate,
  parseISODate,
  parseSheetMonthYear,
} from './src/lib/scheduleParser.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT) || 3000;
const SPREADSHEET_ID =
  process.env.GOOGLE_SHEET_ID || DEFAULT_SPREADSHEET_ID;
const CACHE_TTL_MS = 60 * 1000;

interface CachedWorkbook {
  fetchedAt: number;
  tabs: SpreadsheetTabInfo[];
  rowsByTitle: Map<string, string[][]>;
}

let workbookCache: CachedWorkbook | null = null;
let configuredGasUrl: string = (process.env.GAS_WEB_APP_URL || '').trim();

function isValidGasWebAppUrl(rawUrl: string): boolean {
  try {
    const parsed = new URL(rawUrl);
    return (
      parsed.protocol === 'https:' &&
      parsed.hostname === 'script.google.com' &&
      parsed.pathname.startsWith('/macros/s/')
    );
  } catch {
    return false;
  }
}

async function loadPublicGoogleSheet(forceRefresh = false): Promise<CachedWorkbook> {
  if (
    !forceRefresh &&
    workbookCache &&
    Date.now() - workbookCache.fetchedAt < CACHE_TTL_MS
  ) {
    return workbookCache;
  }

  const exportUrl = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(
    SPREADSHEET_ID
  )}/export?format=xlsx`;

  const response = await fetch(exportUrl, {
    redirect: 'follow',
    headers: {
      'User-Agent': 'OrderManagementScheduleApp/1.0',
    },
  });

  if (!response.ok) {
    throw new Error(
      `ไม่สามารถดึงข้อมูลจาก Google Sheet ได้ (HTTP ${response.status}) กรุณาตรวจสอบว่าไฟล์แชร์แบบ "ทุกคนที่มีลิงก์สามารถดูได้"`
    );
  }

  const contentType = response.headers.get('content-type') || '';
  if (contentType.includes('text/html')) {
    throw new Error(
      'Google Sheet นี้ยังไม่ได้เปิดแชร์สาธารณะแบบ "ทุกคนที่มีลิงก์สามารถดูได้" (Anyone with the link - Viewer)'
    );
  }

  const arrayBuffer = await response.arrayBuffer();
  const wb = XLSX.read(Buffer.from(arrayBuffer), { type: 'buffer', raw: false });

  const tabs: SpreadsheetTabInfo[] = [];
  const rowsByTitle = new Map<string, string[][]>();

  wb.SheetNames.forEach((title, idx) => {
    const ws = wb.Sheets[title];
    if (!ws) return;
    const rawRows = XLSX.utils.sheet_to_json<unknown[]>(ws, {
      header: 1,
      defval: '',
      raw: false,
      blankrows: true,
    });
    const normalizedRows = rawRows.map((row) =>
      Array.isArray(row)
        ? row.map((cell) => (cell === null || cell === undefined ? '' : String(cell)))
        : []
    );

    const { monthIndex, year } = parseSheetMonthYear(title);
    tabs.push({
      sheetId: idx,
      title,
      monthIndex,
      year,
    });
    rowsByTitle.set(title, normalizedRows);
  });

  workbookCache = {
    fetchedAt: Date.now(),
    tabs,
    rowsByTitle,
  };

  return workbookCache;
}

async function startServer() {
  const app = express();
  app.use(express.json({ limit: '15mb' }));

  // Zero-login automatic read from Google Sheets
  app.get('/api/schedules', async (req, res) => {
    try {
      const datesParam = String(req.query.dates || '').trim();
      const forceRefresh = req.query.refresh === '1' || req.query.refresh === 'true';

      const requestedDates = datesParam
        .split(',')
        .map((d) => d.trim())
        .filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d));

      const cached = await loadPublicGoogleSheet(forceRefresh);
      const schedules: Record<string, DaySchedule> = {};

      for (const isoDate of requestedDates) {
        const info = parseISODate(isoDate);
        const matched = findBestSheetForDate(cached.tabs, info.year, info.monthIndex);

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

        const rows = cached.rowsByTitle.get(matched.title) || [];
        schedules[isoDate] = extractDayScheduleFromRows(rows, isoDate, matched.title);
      }

      res.json({
        spreadsheetId: SPREADSHEET_ID,
        sheets: cached.tabs,
        schedules,
        fetchedAt: cached.fetchedAt,
        gasUrlConfigured: Boolean(configuredGasUrl),
      });
    } catch (err) {
      const message =
        err instanceof Error
          ? err.message
          : 'เกิดข้อผิดพลาดในการโหลดข้อมูลจาก Google Sheet';
      res.status(502).json({ error: message });
    }
  });

  // Check if a Google Apps Script Web App URL is configured for zero-login uploads
  app.get('/api/gas/config', (_req, res) => {
    res.json({
      configured: Boolean(configuredGasUrl),
      gasWebAppUrl: configuredGasUrl,
    });
  });

  app.post('/api/gas/config', (req, res) => {
    const rawUrl = String(req.body?.gasWebAppUrl || '').trim();
    if (!rawUrl) {
      configuredGasUrl = '';
      res.json({ configured: false, gasWebAppUrl: '' });
      return;
    }
    if (!isValidGasWebAppUrl(rawUrl)) {
      res.status(400).json({
        error:
          'URL ของ Google Apps Script Web App ต้องขึ้นต้นด้วย https://script.google.com/macros/s/',
      });
      return;
    }
    configuredGasUrl = rawUrl;
    res.json({ configured: true, gasWebAppUrl: configuredGasUrl });
  });

  // Proxy Excel upload to Google Apps Script Web App (zero-login write using owner's GAS deployment)
  app.post('/api/gas/upload', async (req, res) => {
    try {
      const targetUrl = String(req.body?.gasWebAppUrl || configuredGasUrl || '').trim();
      const sheets = req.body?.sheets;

      if (!targetUrl || !isValidGasWebAppUrl(targetUrl)) {
        res.status(400).json({
          error:
            'กรุณาระบุ Google Apps Script Web App URL ที่ถูกต้อง (https://script.google.com/macros/s/...)',
        });
        return;
      }

      if (!Array.isArray(sheets) || sheets.length === 0) {
        res.status(400).json({ error: 'ไม่พบข้อมูลชีทสำหรับอัปเดต' });
        return;
      }

      // Persist valid URL in memory for subsequent requests in this server instance
      configuredGasUrl = targetUrl;

      const gasRes = await fetch(targetUrl, {
        method: 'POST',
        redirect: 'follow',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({
          action: 'uploadExcelSheets',
          sheets,
        }),
      });

      const text = await gasRes.text();
      if (!gasRes.ok) {
        res.status(502).json({
          error: `Google Apps Script ตอบกลับผิดพลาด (HTTP ${gasRes.status})`,
        });
        return;
      }

      let parsed: Record<string, unknown>;
      try {
        parsed = JSON.parse(text) as Record<string, unknown>;
      } catch {
        res.status(502).json({
          error:
            'Apps Script ไม่ได้ส่งผลลัพธ์เป็น JSON กรุณาตรวจสอบว่า Deploy ด้วยสิทธิ์ "Who has access: Anyone" และใช้โค้ด Code.gs เวอร์ชันล่าสุด',
        });
        return;
      }

      if (parsed.error) {
        res.status(400).json({ error: String(parsed.error) });
        return;
      }

      // Invalidate public sheet cache so Dashboard immediately reflects newly uploaded data
      workbookCache = null;

      res.json(parsed);
    } catch (err) {
      const message =
        err instanceof Error
          ? err.message
          : 'ไม่สามารถส่งข้อมูลไปยัง Google Apps Script ได้';
      res.status(502).json({ error: message });
    }
  });

  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve(__dirname, 'dist');
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Order Management server running on http://0.0.0.0:${PORT}`);
  });
}

void startServer();
