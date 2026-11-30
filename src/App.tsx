import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { User } from 'firebase/auth';
import {
  CalendarDays,
  CalendarSearch,
  ChevronLeft,
  ChevronRight,
  LogOut,
  RefreshCw,
  AlertCircle,
  Upload,
} from 'lucide-react';
import {
  DEFAULT_SPREADSHEET_ID,
  DaySchedule,
  ParsedExcelSheet,
  SpreadsheetTabInfo,
} from './types/schedule';
import {
  createEmptyTeams,
  extractDayScheduleFromRows,
  findBestSheetForDate,
  getBangkokDateParts,
  parseISODate,
  shiftISODate,
} from './lib/scheduleParser';
import { googleSignIn, initAuth, logout } from './lib/googleAuth';
import { fetchSchedulesForDates } from './lib/googleSheetsApi';
import { fetchSchedulesDirectFromBrowser } from './lib/publicSheetClient';
import { GoogleSignInButton } from './components/GoogleSignInButton';
import { ScheduleCard } from './components/ScheduleCard';
import { ExcelUploadPanel } from './components/ExcelUploadPanel';
import { GasLineBotPanel } from './components/GasLineBotPanel';
import { ProgramHubSection } from './components/ProgramHubSection';
import { Toast, ToastState } from './components/Toast';

type ActiveTab = 'dashboard' | 'upload' | 'gas';

interface PublicSchedulesResponse {
  spreadsheetId: string;
  sheets: SpreadsheetTabInfo[];
  schedules: Record<string, DaySchedule>;
  fetchedAt: number;
  error?: string;
}

function resolveLocalSchedule(
  localSheets: ParsedExcelSheet[],
  isoDate: string
): DaySchedule {
  const info = parseISODate(isoDate);
  const matched = findBestSheetForDate(localSheets, info.year, info.monthIndex);
  if (!matched) {
    return {
      isoDate,
      displayDate: info.displayDate,
      thaiWeekday: info.thaiWeekday,
      sheetName: null,
      found: false,
      reason: `ไม่พบชีทของเดือน ${String(info.monthIndex + 1).padStart(2, '0')}/${info.year} ในไฟล์ Excel ที่โหลด`,
      teams: createEmptyTeams(),
      totalMorning: 0,
      totalLate: 0,
    };
  }
  return extractDayScheduleFromRows(matched.rows, isoDate, matched.cleanName);
}

export default function App() {
  const todayInfo = useMemo(() => getBangkokDateParts(0), []);
  const tomorrowInfo = useMemo(() => getBangkokDateParts(1), []);

  const [activeTab, setActiveTab] = useState<ActiveTab>('dashboard');
  const [user, setUser] = useState<User | null>(null);
  const [accessToken, setAccessToken] = useState<string | null>(null);
  const [isLoggingIn, setIsLoggingIn] = useState(false);

  const [sheetTabs, setSheetTabs] = useState<SpreadsheetTabInfo[]>([]);
  const [localSheets, setLocalSheets] = useState<ParsedExcelSheet[]>([]);

  const [todaySchedule, setTodaySchedule] = useState<DaySchedule | null>(null);
  const [tomorrowSchedule, setTomorrowSchedule] = useState<DaySchedule | null>(null);
  const [loadingMain, setLoadingMain] = useState(true);
  const [loadError, setLoadError] = useState<string | null>(null);

  const [selectedDate, setSelectedDate] = useState<string>(todayInfo.isoDate);
  const [customSchedule, setCustomSchedule] = useState<DaySchedule | null>(null);
  const [loadingCustom, setLoadingCustom] = useState(false);
  const [customError, setCustomError] = useState<string | null>(null);

  const [toast, setToast] = useState<ToastState | null>(null);
  const toastTimerRef = useRef<number | null>(null);

  const showToast = useCallback(
    (message: string, variant: 'success' | 'error' = 'success') => {
      if (toastTimerRef.current) {
        window.clearTimeout(toastTimerRef.current);
      }
      setToast({ id: Date.now(), message, variant });
      toastTimerRef.current = window.setTimeout(() => {
        setToast(null);
      }, 2800);
    },
    []
  );

  // Zero-login automatic fetch: tries backend /api/schedules first, falls back to direct browser GViz JSONP (for GitHub Pages / static hosts)
  const loadPublicSchedules = useCallback(
    async (dates: string[], forceRefresh = false): Promise<PublicSchedulesResponse> => {
      const qs = new URLSearchParams({
        dates: dates.join(','),
        ...(forceRefresh ? { refresh: '1' } : {}),
      });

      try {
        const res = await fetch(`./api/schedules?${qs.toString()}`);
        const contentType = res.headers.get('content-type') || '';
        if (res.ok && contentType.includes('application/json')) {
          const data = (await res.json()) as PublicSchedulesResponse;
          if (!data.error) {
            return data;
          }
        }
      } catch {
        // Static hosting (e.g. GitHub Pages) has no /api server — fall back to direct browser GViz JSONP
      }

      const schedules = await fetchSchedulesDirectFromBrowser(
        dates,
        forceRefresh,
        DEFAULT_SPREADSHEET_ID
      );
      return {
        spreadsheetId: DEFAULT_SPREADSHEET_ID,
        sheets: [],
        schedules,
        fetchedAt: Date.now(),
      };
    },
    []
  );

  const loadTodayAndTomorrow = useCallback(
    async (forceRefresh = false, tokenOverride?: string | null) => {
      setLoadingMain(true);
      setLoadError(null);
      const tokenToUse = tokenOverride !== undefined ? tokenOverride : accessToken;

      try {
        // 1. Default zero-login path: fetch directly from Google Sheet without requiring login
        const data = await loadPublicSchedules(
          [todayInfo.isoDate, tomorrowInfo.isoDate],
          forceRefresh
        );
        setSheetTabs(data.sheets);
        setTodaySchedule(data.schedules[todayInfo.isoDate] ?? null);
        setTomorrowSchedule(data.schedules[tomorrowInfo.isoDate] ?? null);
      } catch (publicErr) {
        // 2. Fallback to signed-in Google Sheets API if sheet is private and user is authenticated
        if (tokenToUse) {
          try {
            const res = await fetchSchedulesForDates(
              tokenToUse,
              DEFAULT_SPREADSHEET_ID,
              [todayInfo.isoDate, tomorrowInfo.isoDate]
            );
            setSheetTabs(res.sheets);
            setTodaySchedule(res.schedules[todayInfo.isoDate] ?? null);
            setTomorrowSchedule(res.schedules[tomorrowInfo.isoDate] ?? null);
            return;
          } catch (oauthErr) {
            setLoadError(
              oauthErr instanceof Error
                ? oauthErr.message
                : 'ไม่สามารถโหลดข้อมูลจาก Google Sheets ได้'
            );
            return;
          }
        }

        setLoadError(
          publicErr instanceof Error
            ? publicErr.message
            : 'ไม่สามารถโหลดข้อมูลจาก Google Sheet ได้'
        );
      } finally {
        setLoadingMain(false);
      }
    },
    [accessToken, loadPublicSchedules, todayInfo.isoDate, tomorrowInfo.isoDate]
  );

  // Immediately load Today & Tomorrow on page open with ZERO login!
  useEffect(() => {
    void loadTodayAndTomorrow(false, null);
  }, [loadTodayAndTomorrow]);

  useEffect(() => {
    const unsubscribe = initAuth(
      (authedUser, token) => {
        setUser(authedUser);
        setAccessToken(token);
      },
      () => {
        setUser(null);
        setAccessToken(null);
      }
    );
    return () => unsubscribe();
  }, []);

  const handleLogin = async () => {
    setIsLoggingIn(true);
    try {
      const result = await googleSignIn();
      if (result) {
        setUser(result.user);
        setAccessToken(result.accessToken);
        showToast('ลงชื่อเข้าใช้บัญชี Google สำเร็จ');
        if (loadError) {
          await loadTodayAndTomorrow(true, result.accessToken);
        }
      }
    } catch (err) {
      const msg =
        err instanceof Error
          ? err.message
          : 'การลงชื่อเข้าใช้ Google ไม่สำเร็จ';
      showToast(msg, 'error');
    } finally {
      setIsLoggingIn(false);
    }
  };

  const handleLogout = async () => {
    await logout();
    setUser(null);
    setAccessToken(null);
    showToast('ออกจากระบบเรียบร้อยแล้ว');
  };

  const handleSearchDate = useCallback(
    async (targetIsoDate: string) => {
      if (!targetIsoDate) return;
      setSelectedDate(targetIsoDate);
      setCustomError(null);
      setLoadingCustom(true);

      try {
        // Zero-login search directly from Google Sheet
        const data = await loadPublicSchedules([targetIsoDate], false);
        setSheetTabs(data.sheets);
        setCustomSchedule(data.schedules[targetIsoDate] ?? null);
      } catch (publicErr) {
        if (accessToken) {
          try {
            const res = await fetchSchedulesForDates(
              accessToken,
              DEFAULT_SPREADSHEET_ID,
              [targetIsoDate],
              sheetTabs.length > 0 ? sheetTabs : undefined
            );
            setCustomSchedule(res.schedules[targetIsoDate] ?? null);
            return;
          } catch (oauthErr) {
            const msg =
              oauthErr instanceof Error
                ? oauthErr.message
                : 'ไม่สามารถค้นหาตารางงานของวันที่เลือกได้';
            setCustomError(msg);
            showToast(msg, 'error');
            return;
          }
        }

        if (localSheets.length > 0) {
          setCustomSchedule(resolveLocalSchedule(localSheets, targetIsoDate));
          return;
        }

        const msg =
          publicErr instanceof Error
            ? publicErr.message
            : 'ไม่สามารถค้นหาตารางงานของวันที่เลือกได้';
        setCustomError(msg);
        showToast(msg, 'error');
      } finally {
        setLoadingCustom(false);
      }
    },
    [accessToken, loadPublicSchedules, localSheets, sheetTabs, showToast]
  );

  const handleLocalPreviewLoaded = useCallback(
    (sheets: ParsedExcelSheet[]) => {
      setLocalSheets(sheets);
      if (loadError) {
        setTodaySchedule(resolveLocalSchedule(sheets, todayInfo.isoDate));
        setTomorrowSchedule(resolveLocalSchedule(sheets, tomorrowInfo.isoDate));
      }
    },
    [loadError, todayInfo.isoDate, tomorrowInfo.isoDate]
  );

  const handleSheetsUpdated = useCallback(
    async (summary: { created: number; overwritten: number }) => {
      showToast(
        `อัปเดต Google Sheets สำเร็จ (เขียนทับ ${summary.overwritten}, สร้างใหม่ ${summary.created})`
      );
      await loadTodayAndTomorrow(true);
      if (customSchedule) {
        await handleSearchDate(selectedDate);
      }
    },
    [customSchedule, handleSearchDate, loadTodayAndTomorrow, selectedDate, showToast]
  );

  const isAuthenticated = Boolean(user && accessToken);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 flex flex-col">
      {/* 3-Zone Top Bar Contract */}
      <header className="border-b border-slate-200 bg-white">
        <div className="mx-auto flex h-16 max-w-6xl items-center justify-between gap-8 px-4 sm:px-6">
          {/* Zone 1: Single-line Brand Title */}
          <button
            type="button"
            onClick={() => setActiveTab('dashboard')}
            className="text-base font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 cursor-pointer"
          >
            ศูนย์รวมโปรแกรมงานช่าง
          </button>

          {/* Zone 2: Concise single-line navigation links */}
          <nav
            aria-label="หลัก"
            className="hidden md:flex items-center gap-6 text-sm font-medium text-slate-600"
          >
            <button
              type="button"
              onClick={() => setActiveTab('dashboard')}
              className={`py-1 transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                activeTab === 'dashboard'
                  ? 'text-slate-950 font-semibold underline decoration-emerald-600 decoration-2 underline-offset-8'
                  : 'hover:text-slate-900'
              }`}
            >
              หน้าหลัก
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('upload')}
              className={`py-1 transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                activeTab === 'upload'
                  ? 'text-slate-950 font-semibold underline decoration-emerald-600 decoration-2 underline-offset-8'
                  : 'hover:text-slate-900'
              }`}
            >
              อัปโหลด Excel
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('gas')}
              className={`py-1 transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                activeTab === 'gas'
                  ? 'text-slate-950 font-semibold underline decoration-emerald-600 decoration-2 underline-offset-8'
                  : 'hover:text-slate-900'
              }`}
            >
              Apps Script &amp; LINE Bot
            </button>
          </nav>

          {/* Zone 3: 1 Primary Action (Refresh live data directly — no login needed) */}
          <div className="flex items-center shrink-0">
            {isAuthenticated ? (
              <button
                type="button"
                onClick={handleLogout}
                className="inline-flex h-10 items-center gap-2 rounded-lg border border-slate-300 bg-white px-3.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                title={user?.email ?? undefined}
              >
                <span className="max-w-[130px] truncate">
                  {user?.displayName || user?.email}
                </span>
                <LogOut className="h-3.5 w-3.5 text-slate-400" />
              </button>
            ) : (
              <button
                type="button"
                onClick={() => void loadTodayAndTomorrow(true)}
                disabled={loadingMain}
                className="inline-flex h-10 items-center gap-1.5 rounded-lg bg-slate-900 px-4 text-xs font-medium text-white transition-colors hover:bg-slate-800 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
              >
                <RefreshCw
                  className={`h-3.5 w-3.5 ${loadingMain ? 'animate-spin' : ''}`}
                />
                <span>รีเฟรชตารางงาน</span>
              </button>
            )}
          </div>
        </div>

        {/* Mobile Navigation Tabs */}
        <div className="flex items-center gap-1 overflow-x-auto border-t border-slate-100 px-4 py-2 md:hidden">
          <button
            type="button"
            onClick={() => setActiveTab('dashboard')}
            className={`rounded-lg px-3 py-1.5 text-xs font-medium whitespace-nowrap shrink-0 ${
              activeTab === 'dashboard'
                ? 'bg-slate-900 text-white'
                : 'text-slate-600'
            }`}
          >
            หน้าหลัก
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('upload')}
            className={`rounded-lg px-3 py-1.5 text-xs font-medium whitespace-nowrap shrink-0 ${
              activeTab === 'upload'
                ? 'bg-slate-900 text-white'
                : 'text-slate-600'
            }`}
          >
            อัปโหลด Excel
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('gas')}
            className={`rounded-lg px-3 py-1.5 text-xs font-medium whitespace-nowrap shrink-0 ${
              activeTab === 'gas'
                ? 'bg-slate-900 text-white'
                : 'text-slate-600'
            }`}
          >
            Apps Script &amp; LINE Bot
          </button>
        </div>
      </header>

      {/* Main Content Viewport */}
      <main className="mx-auto w-full max-w-6xl flex-1 px-4 py-8 sm:px-6">
        {/* Page Heading for secondary tabs */}
        {activeTab !== 'dashboard' && (
          <div className="mb-8 flex flex-wrap items-end justify-between gap-4">
            <h1 className="flex items-center gap-3 text-2xl font-bold tracking-tight text-slate-950 sm:text-3xl text-balance">
              <CalendarDays className="h-7 w-7 shrink-0 text-emerald-600" aria-hidden="true" />
              <span>
                {activeTab === 'upload' && 'อัปโหลดและอัปเดตตารางงาน (.xlsx)'}
                {activeTab === 'gas' && 'Google Apps Script & บอทแจ้งเตือน LINE'}
              </span>
            </h1>
          </div>
        )}

        {/* MAIN VIEW: Top = ศูนย์รวมโปรแกรมงานช่าง | Bottom = ตารางวันทำงาน ทีม Order Management */}
        {activeTab === 'dashboard' && (
          <div className="space-y-12">
            {/* TOP SECTION: ศูนย์รวมโปรแกรมงานช่าง */}
            <ProgramHubSection />

            {/* BOTTOM SECTION: ตารางวันทำงาน ทีม Order Management */}
            <div className="space-y-8 border-t border-slate-200 pt-10">
              <div className="flex flex-wrap items-end justify-between gap-4">
                <div>
                  <h2 className="flex items-center gap-3 text-2xl font-bold tracking-tight text-slate-950 sm:text-3xl text-balance">
                    <CalendarDays className="h-7 w-7 shrink-0 text-emerald-600" aria-hidden="true" />
                    <span>ตารางวันทำงาน ทีม Order Management</span>
                  </h2>
                </div>

                <div className="flex items-center gap-2 shrink-0">
                  <button
                    type="button"
                    onClick={() => setActiveTab('upload')}
                    className="inline-flex h-10 items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 text-sm font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap cursor-pointer"
                  >
                    <Upload className="h-4 w-4 text-slate-500" />
                    <span>อัปโหลด .xlsx</span>
                  </button>
                </div>
              </div>
            {/* API Error Banner (only shown if public sheet fetch fails) */}
            {loadError && (
              <div className="flex flex-wrap items-center justify-between gap-4 rounded-xl border border-red-200 bg-red-50 px-5 py-4 text-sm text-red-900">
                <div className="flex items-start gap-3">
                  <AlertCircle className="mt-0.5 h-5 w-5 shrink-0 text-red-600" />
                  <div>
                    <div className="font-semibold">ไม่สามารถดึงข้อมูลจาก Google Sheets</div>
                    <div className="mt-0.5 text-red-800">{loadError}</div>
                  </div>
                </div>
                <div className="flex items-center gap-2 shrink-0">
                  <button
                    type="button"
                    onClick={() => void loadTodayAndTomorrow(true)}
                    className="inline-flex h-10 items-center rounded-lg border border-red-300 bg-white px-3.5 text-xs font-medium text-red-800 hover:bg-red-100/60 whitespace-nowrap cursor-pointer"
                  >
                    ลองใหม่อีกครั้ง
                  </button>
                  <GoogleSignInButton
                    onClick={handleLogin}
                    loading={isLoggingIn}
                    label="Sign in with Google"
                  />
                </div>
              </div>
            )}

            {/* Today & Tomorrow 2-Card Grid (Loads automatically with ZERO login!) */}
            <div className="grid grid-cols-1 gap-6 lg:grid-cols-2 items-stretch">
              <ScheduleCard
                title="ตารางการทำงานวันนี้ (Today)"
                subtitle={`${parseISODate(todayInfo.isoDate).thaiWeekday} · ${parseISODate(todayInfo.isoDate).displayDate}`}
                schedule={todaySchedule}
                loading={loadingMain}
                onCopied={(msg) => showToast(msg)}
                onActionHint={() => setActiveTab('upload')}
                actionHintLabel="อัปโหลดไฟล์ Excel (.xlsx)"
              />

              <ScheduleCard
                title="ตารางการทำงานพรุ่งนี้ (Tomorrow)"
                subtitle={`${parseISODate(tomorrowInfo.isoDate).thaiWeekday} · ${parseISODate(tomorrowInfo.isoDate).displayDate}`}
                schedule={tomorrowSchedule}
                loading={loadingMain}
                onCopied={(msg) => showToast(msg)}
                onActionHint={() => setActiveTab('upload')}
                actionHintLabel="อัปโหลดไฟล์ Excel (.xlsx)"
              />
            </div>

            {/* Date Picker Section */}
            <div className="space-y-4 pt-2">
              <div className="flex flex-wrap items-end justify-between gap-4 border-t border-slate-200 pt-6">
                <div>
                  <h2 className="text-lg font-semibold tracking-tight text-slate-900">
                    ค้นหาตารางการทำงานตามวันที่ (Date Picker)
                  </h2>
                  <p className="mt-1 text-sm text-slate-500">
                    เลือกดูตารางการทำงานย้อนหลังหรือล่วงหน้าของวันใดก็ได้จากข้อมูลทุกชีทเดือนที่มีใน Google Sheet
                  </p>
                </div>

                <form
                  onSubmit={(e) => {
                    e.preventDefault();
                    void handleSearchDate(selectedDate);
                  }}
                  className="flex flex-wrap items-center gap-2"
                >
                  <button
                    type="button"
                    onClick={() => void handleSearchDate(shiftISODate(selectedDate, -1))}
                    aria-label="วันก่อนหน้า"
                    title="วันก่อนหน้า"
                    className="inline-flex h-10 w-10 items-center justify-center rounded-lg border border-slate-300 bg-white text-slate-600 transition-colors hover:bg-slate-50 cursor-pointer"
                  >
                    <ChevronLeft className="h-4 w-4" />
                  </button>

                  <input
                    type="date"
                    value={selectedDate}
                    onChange={(e) => setSelectedDate(e.target.value)}
                    aria-label="เลือกวันที่ต้องการค้นหา"
                    className="h-10 rounded-lg border border-slate-300 bg-white px-3 font-mono text-sm text-slate-900 tabular-nums focus:border-emerald-600 focus:outline-none focus:ring-2 focus:ring-emerald-600/20"
                  />

                  <button
                    type="button"
                    onClick={() => void handleSearchDate(shiftISODate(selectedDate, 1))}
                    aria-label="วันถัดไป"
                    title="วันถัดไป"
                    className="inline-flex h-10 w-10 items-center justify-center rounded-lg border border-slate-300 bg-white text-slate-600 transition-colors hover:bg-slate-50 cursor-pointer"
                  >
                    <ChevronRight className="h-4 w-4" />
                  </button>

                  <button
                    type="submit"
                    disabled={loadingCustom || !selectedDate}
                    className="inline-flex h-10 items-center gap-2 rounded-lg bg-slate-900 px-4 text-sm font-medium text-white transition-colors hover:bg-slate-800 disabled:opacity-50 whitespace-nowrap cursor-pointer"
                  >
                    <CalendarSearch className="h-4 w-4" />
                    <span>{loadingCustom ? 'กำลังค้นหา...' : 'ค้นหา'}</span>
                  </button>
                </form>
              </div>

              {customError && (
                <div className="flex items-center gap-2 rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-700">
                  <AlertCircle className="h-4 w-4 shrink-0" />
                  <span>{customError}</span>
                </div>
              )}

              {customSchedule || loadingCustom ? (
                <ScheduleCard
                  title={`ตารางการทำงานวันที่เลือก (${parseISODate(selectedDate).displayDate})`}
                  schedule={customSchedule}
                  loading={loadingCustom}
                  onCopied={(msg) => showToast(msg)}
                />
              ) : (
                <div className="rounded-xl border border-slate-200 bg-white px-6 py-10 text-center text-sm text-slate-500">
                  เลือกวันที่จากปฏิทินด้านบน แล้วกดปุ่ม <strong>ค้นหา</strong> เพื่อแสดงตารางการทำงานและคัดลอกข้อความส่งเข้า LINE
                </div>
              )}
            </div>
            </div>
          </div>
        )}

        {/* EXCEL UPLOAD VIEW */}
        {activeTab === 'upload' && (
          <ExcelUploadPanel
            spreadsheetId={DEFAULT_SPREADSHEET_ID}
            isAuthenticated={isAuthenticated}
            accessToken={accessToken}
            existingTabs={sheetTabs}
            onSignIn={handleLogin}
            signingIn={isLoggingIn}
            onLocalPreviewLoaded={handleLocalPreviewLoaded}
            onSheetsUpdated={handleSheetsUpdated}
            onToast={showToast}
            onOpenGasGuide={() => setActiveTab('gas')}
          />
        )}

        {/* GOOGLE APPS SCRIPT & LINE BOT VIEW */}
        {activeTab === 'gas' && (
          <GasLineBotPanel
            spreadsheetId={DEFAULT_SPREADSHEET_ID}
            previewSchedule={todaySchedule ?? customSchedule}
            onToast={(msg) => showToast(msg)}
          />
        )}
      </main>

      <footer className="border-t border-slate-200 bg-white">
        <div className="mx-auto flex max-w-6xl items-center justify-between gap-4 px-4 py-4 text-xs text-slate-500 sm:px-6">
          <span>ศูนย์รวมโปรแกรมงานช่าง · ทีม Order Management</span>
        </div>
      </footer>

      <Toast toast={toast} />
    </div>
  );
}
