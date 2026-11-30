import React, { useEffect, useRef, useState } from 'react';
import {
  Upload,
  FileSpreadsheet,
  Download,
  AlertTriangle,
  CheckCircle2,
  X,
  RefreshCw,
  Link2,
} from 'lucide-react';
import {
  ParsedExcelSheet,
  SpreadsheetTabInfo,
  UploadPlanItem,
  UploadProgress,
} from '../types/schedule';
import {
  downloadSampleExcelTemplate,
  parseExcelWorkbook,
} from '../lib/scheduleParser';
import { buildUploadPlan, executeUploadPlan } from '../lib/googleSheetsApi';
import { GoogleSignInButton } from './GoogleSignInButton';

type UploadMode = 'gas' | 'oauth';

interface ExcelUploadPanelProps {
  spreadsheetId: string;
  isAuthenticated: boolean;
  accessToken: string | null;
  existingTabs: SpreadsheetTabInfo[];
  onSignIn: () => void;
  signingIn: boolean;
  onLocalPreviewLoaded: (sheets: ParsedExcelSheet[], fileName: string) => void;
  onSheetsUpdated: (summary: { created: number; overwritten: number }) => Promise<void>;
  onToast: (message: string, variant?: 'success' | 'error') => void;
  onOpenGasGuide: () => void;
}

export const ExcelUploadPanel: React.FC<ExcelUploadPanelProps> = ({
  spreadsheetId,
  isAuthenticated,
  accessToken,
  existingTabs,
  onSignIn,
  signingIn,
  onLocalPreviewLoaded,
  onSheetsUpdated,
  onToast,
  onOpenGasGuide,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [uploadMode, setUploadMode] = useState<UploadMode>('gas');
  const [gasUrl, setGasUrl] = useState<string>('');
  const [savingGasUrl, setSavingGasUrl] = useState(false);

  const [selectedFileName, setSelectedFileName] = useState<string>('');
  const [parsedSheets, setParsedSheets] = useState<ParsedExcelSheet[]>([]);
  const [parseError, setParseError] = useState<string | null>(null);
  const [parsing, setParsing] = useState(false);
  const [isDragging, setIsDragging] = useState(false);

  // Mandatory confirmation dialog state before mutating Google Sheets
  const [pendingPlan, setPendingPlan] = useState<UploadPlanItem[] | null>(null);
  const [progress, setProgress] = useState<UploadProgress>({
    current: 0,
    total: 0,
    currentSheetName: '',
    status: 'idle',
  });

  useEffect(() => {
    const savedLocal = window.localStorage.getItem('om_gas_webapp_url');
    if (savedLocal) {
      setGasUrl(savedLocal);
    }
    fetch('./api/gas/config')
      .then((res) => {
        const ct = res.headers.get('content-type') || '';
        return res.ok && ct.includes('application/json') ? res.json() : null;
      })
      .then((data: { gasWebAppUrl?: string } | null) => {
        if (data?.gasWebAppUrl) {
          setGasUrl(data.gasWebAppUrl);
          window.localStorage.setItem('om_gas_webapp_url', data.gasWebAppUrl);
        }
      })
      .catch(() => {
        // Static host: localStorage value is used automatically
      });
  }, []);

  const handleSaveGasUrl = async () => {
    const trimmed = gasUrl.trim();
    if (trimmed && !trimmed.startsWith('https://script.google.com/macros/s/')) {
      onToast(
        'URL ของ Google Apps Script Web App ต้องขึ้นต้นด้วย https://script.google.com/macros/s/',
        'error'
      );
      return;
    }

    setSavingGasUrl(true);
    try {
      if (trimmed) {
        window.localStorage.setItem('om_gas_webapp_url', trimmed);
      } else {
        window.localStorage.removeItem('om_gas_webapp_url');
      }

      try {
        const res = await fetch('./api/gas/config', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ gasWebAppUrl: trimmed }),
        });
        const ct = res.headers.get('content-type') || '';
        if (ct.includes('application/json')) {
          const data = (await res.json()) as { error?: string };
          if (!res.ok) {
            onToast(data.error || 'ไม่สามารถบันทึก URL ได้', 'error');
            return;
          }
        }
      } catch {
        // Static host fallback: already saved in localStorage
      }

      onToast(
        trimmed
          ? 'บันทึก Apps Script Web App URL เรียบร้อยแล้ว'
          : 'ล้าง Apps Script Web App URL แล้ว'
      );
    } finally {
      setSavingGasUrl(false);
    }
  };

  const handleFile = async (file: File) => {
    if (!/\.(xlsx|xls)$/i.test(file.name)) {
      setParseError('กรุณาเลือกไฟล์ Excel นามสกุล .xlsx หรือ .xls เท่านั้น');
      return;
    }

    setParsing(true);
    setParseError(null);
    setSelectedFileName(file.name);
    setProgress({ current: 0, total: 0, currentSheetName: '', status: 'idle' });

    try {
      const sheets = await parseExcelWorkbook(file);
      if (sheets.length === 0) {
        setParseError(
          'ไม่พบชีทตารางงานเดือนที่รองรับในไฟล์นี้ (ตรวจสอบชื่อชีทและแถววันที่ในแถวที่ 4)'
        );
        setParsedSheets([]);
        return;
      }
      setParsedSheets(sheets);
      onLocalPreviewLoaded(sheets, file.name);
      onToast(`อ่านไฟล์สำเร็จ พบ ${sheets.length} ชีทเดือน พร้อมตรวจสอบและอัปเดต`);
    } catch (err) {
      setParseError(
        err instanceof Error
          ? `ไม่สามารถอ่านไฟล์ Excel ได้: ${err.message}`
          : 'เกิดข้อผิดพลาดในการอ่านไฟล์ Excel'
      );
      setParsedSheets([]);
    } finally {
      setParsing(false);
    }
  };

  const handleInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      void handleFile(file);
    }
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      void handleFile(file);
    }
  };

  const openConfirmModal = () => {
    if (parsedSheets.length === 0) {
      onToast('กรุณาเลือกไฟล์ Excel (.xlsx) ก่อนกดอัปโหลด', 'error');
      return;
    }
    if (uploadMode === 'gas' && !gasUrl.trim()) {
      onToast(
        'กรุณาวาง Google Apps Script Web App URL ก่อน หรือสลับไปใช้โหมดลงชื่อเข้าใช้ Google',
        'error'
      );
      return;
    }
    if (uploadMode === 'oauth' && (!isAuthenticated || !accessToken)) {
      onToast('กรุณาลงชื่อเข้าใช้ Google ก่อนอัปเดตข้อมูลไปยัง Google Sheets', 'error');
      return;
    }

    const plan = buildUploadPlan(existingTabs, parsedSheets);
    setPendingPlan(plan);
  };

  const handleConfirmUpload = async () => {
    if (!pendingPlan) return;
    const planToRun = pendingPlan;
    setPendingPlan(null);
    setProgress({
      current: 0,
      total: planToRun.length,
      currentSheetName: planToRun[0]?.targetTitle ?? '',
      status: 'uploading',
    });

    try {
      if (uploadMode === 'gas') {
        setProgress({
          current: 1,
          total: planToRun.length,
          currentSheetName: 'กำลังส่งข้อมูลผ่าน Google Apps Script...',
          status: 'uploading',
        });

        const payloadSheets = planToRun.map((item) => ({
          name: item.targetTitle,
          rows: item.sheet.rows,
        }));

        interface GasUploadResponse {
          error?: string;
          updatedCount?: number;
          updatedSheets?: string[];
        }

        let data: GasUploadResponse | null = null;

        // Try backend proxy first (AI Studio / Node server), then direct browser POST (GitHub Pages)
        try {
          const proxyRes = await fetch('./api/gas/upload', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              gasWebAppUrl: gasUrl.trim(),
              sheets: payloadSheets,
            }),
          });
          const ct = proxyRes.headers.get('content-type') || '';
          if (ct.includes('application/json')) {
            const parsed = (await proxyRes.json()) as GasUploadResponse;
            if (!proxyRes.ok || parsed.error) {
              throw new Error(parsed.error || 'อัปเดตผ่าน Apps Script ไม่สำเร็จ');
            }
            data = parsed;
          }
        } catch (proxyErr) {
          if (proxyErr instanceof Error && proxyErr.message.includes('Apps Script')) {
            throw proxyErr;
          }
        }

        if (!data) {
          const directRes = await fetch(gasUrl.trim(), {
            method: 'POST',
            headers: { 'Content-Type': 'text/plain;charset=utf-8' },
            body: JSON.stringify({
              action: 'uploadExcelSheets',
              sheets: payloadSheets,
            }),
          });
          const text = await directRes.text();
          let parsed: GasUploadResponse;
          try {
            parsed = JSON.parse(text) as GasUploadResponse;
          } catch {
            throw new Error(
              'Apps Script ไม่ได้ส่งผลลัพธ์เป็น JSON กรุณาตรวจสอบการ Deploy ด้วยสิทธิ์ "Who has access: Anyone"'
            );
          }
          if (!directRes.ok || parsed.error) {
            throw new Error(parsed.error || 'อัปเดตผ่าน Apps Script ไม่สำเร็จ');
          }
          data = parsed;
        }

        const overwritten = planToRun.filter((p) => p.action === 'overwrite').length;
        const created = planToRun.filter((p) => p.action === 'create').length;

        setProgress({
          current: planToRun.length,
          total: planToRun.length,
          currentSheetName: '',
          status: 'done',
          message: `อัปเดตตารางงานลง Google Sheets สำเร็จ ${data.updatedCount ?? planToRun.length} ชีท (${(data.updatedSheets ?? []).join(', ')})`,
        });
        await onSheetsUpdated({ created, overwritten });
        return;
      }

      if (!accessToken) {
        throw new Error('กรุณาลงชื่อเข้าใช้ Google ใหม่อีกครั้ง');
      }

      const result = await executeUploadPlan(
        accessToken,
        spreadsheetId,
        planToRun,
        (current, total, sheetName) => {
          setProgress({
            current,
            total,
            currentSheetName: sheetName,
            status: 'uploading',
          });
        }
      );

      setProgress({
        current: planToRun.length,
        total: planToRun.length,
        currentSheetName: '',
        status: 'done',
        message: `อัปเดตตารางงานลง Google Sheets สำเร็จ (เขียนทับ ${result.overwritten} ชีท, สร้างใหม่ ${result.created} ชีท)`,
      });
      await onSheetsUpdated(result);
    } catch (err) {
      const msg =
        err instanceof Error ? err.message : 'ไม่สามารถอัปเดต Google Sheets ได้';
      setProgress({
        current: 0,
        total: planToRun.length,
        currentSheetName: '',
        status: 'error',
        message: msg,
      });
      onToast(msg, 'error');
    }
  };

  const totalTyposFixed = parsedSheets.reduce(
    (sum, s) => sum + s.cleanedTypos.length,
    0
  );

  return (
    <div className="space-y-6">
      <section className="rounded-xl border border-slate-200 bg-white p-6">
        <div className="flex flex-wrap items-start justify-between gap-4 border-b border-slate-200 pb-5">
          <div>
            <h2 className="text-lg font-semibold tracking-tight text-slate-900">
              อัปโหลดไฟล์ตารางงาน Excel ไปยัง Google Sheets
            </h2>
            <p className="mt-1 text-sm text-slate-500">
              อ่านไฟล์ <span className="font-mono text-slate-700">.xlsx</span> ด้วย SheetJS แยกทุกชีทเดือน ทำความสะอาดชื่อพนักงานอัตโนมัติ (เช่น พี่ี่โอม → พี่โอม) และอัปเดตทับลง Google Sheet ปลายทาง
            </p>
          </div>
          <button
            type="button"
            onClick={downloadSampleExcelTemplate}
            className="inline-flex h-10 items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 text-sm font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="h-4 w-4 text-slate-500" />
            <span>ดาวน์โหลดไฟล์ตัวอย่าง (.xlsx)</span>
          </button>
        </div>

        {/* Upload Method Selector */}
        <div className="mt-5 flex flex-wrap items-center justify-between gap-4">
          <div className="flex items-center gap-1 rounded-lg bg-slate-100 p-1">
            <button
              type="button"
              onClick={() => setUploadMode('gas')}
              className={`rounded-md px-3.5 py-1.5 text-xs font-medium transition-colors whitespace-nowrap cursor-pointer ${
                uploadMode === 'gas'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              ผ่าน Apps Script (ไม่ต้องล็อกอิน)
            </button>
            <button
              type="button"
              onClick={() => setUploadMode('oauth')}
              className={`rounded-md px-3.5 py-1.5 text-xs font-medium transition-colors whitespace-nowrap cursor-pointer ${
                uploadMode === 'oauth'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              ผ่านบัญชี Google (สำหรับผู้ดูแล)
            </button>
          </div>
        </div>

        {/* Apps Script URL input when in zero-login GAS mode */}
        {uploadMode === 'gas' && (
          <div className="mt-4 border-t border-slate-100 pt-4">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <label
                htmlFor="gas-webapp-url"
                className="text-xs font-medium text-slate-700"
              >
                Google Apps Script Web App URL (ตั้งค่าครั้งเดียว พนักงานทุกคนอัปโหลดได้โดยไม่ต้องล็อกอิน)
              </label>
              <button
                type="button"
                onClick={onOpenGasGuide}
                className="text-xs font-medium text-emerald-700 underline underline-offset-2 hover:text-emerald-800 cursor-pointer whitespace-nowrap"
              >
                ดูวิธี Deploy Code.gs →
              </button>
            </div>
            <div className="mt-2 flex flex-wrap items-center gap-2">
              <div className="relative flex-1 min-w-[240px]">
                <Link2 className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400" />
                <input
                  id="gas-webapp-url"
                  type="url"
                  value={gasUrl}
                  onChange={(e) => setGasUrl(e.target.value)}
                  placeholder="https://script.google.com/macros/s/.../exec"
                  className="h-10 w-full rounded-lg border border-slate-300 bg-white pl-9 pr-3 font-mono text-xs text-slate-900 focus:border-emerald-600 focus:outline-none focus:ring-2 focus:ring-emerald-600/20"
                />
              </div>
              <button
                type="button"
                onClick={() => void handleSaveGasUrl()}
                disabled={savingGasUrl}
                className="inline-flex h-10 items-center rounded-lg border border-slate-300 bg-white px-4 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap cursor-pointer"
              >
                {savingGasUrl ? 'กำลังบันทึก...' : 'บันทึก URL'}
              </button>
            </div>
          </div>
        )}

        {/* Dropzone */}
        <div
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={handleDrop}
          className={`mt-5 flex flex-col items-center justify-center rounded-xl border border-dashed px-6 py-10 text-center transition-colors ${
            isDragging
              ? 'border-emerald-500 bg-emerald-50/40'
              : 'border-slate-300 bg-slate-50/60 hover:border-slate-400'
          }`}
        >
          <FileSpreadsheet className="h-9 w-9 text-slate-400" />
          <p className="mt-3 text-sm font-medium text-slate-800">
            {selectedFileName
              ? `ไฟล์ที่เลือก: ${selectedFileName}`
              : 'ลากไฟล์ Work schedule_Order Management.xlsx มาวางที่นี่'}
          </p>
          <p className="mt-1 text-xs text-slate-500">
            รองรับไฟล์ .xlsx ที่มีหลายชีทเดือน (JAN – DEC) · อ่านข้อมูลฝั่งเบราว์เซอร์ทันที
          </p>

          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls"
            onChange={handleInputChange}
            className="hidden"
          />

          <div className="mt-5 flex flex-wrap items-center justify-center gap-3">
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              disabled={parsing || progress.status === 'uploading'}
              className="inline-flex h-10 items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 text-sm font-medium text-slate-800 transition-colors hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap cursor-pointer"
            >
              <Upload className="h-4 w-4 text-slate-500" />
              <span>{selectedFileName ? 'เปลี่ยนไฟล์ .xlsx' : 'เลือกไฟล์ .xlsx'}</span>
            </button>

            {uploadMode === 'oauth' && !isAuthenticated ? (
              <GoogleSignInButton
                onClick={onSignIn}
                loading={signingIn}
                label="ลงชื่อเข้าใช้ Google เพื่ออัปเดต Sheet"
              />
            ) : (
              <button
                type="button"
                onClick={openConfirmModal}
                disabled={
                  parsedSheets.length === 0 ||
                  parsing ||
                  progress.status === 'uploading'
                }
                className="inline-flex h-10 items-center gap-2 rounded-lg bg-emerald-600 px-5 text-sm font-medium text-white transition-colors hover:bg-emerald-700 disabled:cursor-not-allowed disabled:opacity-45 whitespace-nowrap cursor-pointer"
              >
                {progress.status === 'uploading' ? (
                  <>
                    <RefreshCw className="h-4 w-4 animate-spin" />
                    <span>
                      กำลังอัปเดต ({progress.current}/{progress.total})...
                    </span>
                  </>
                ) : (
                  <span>อัปโหลดและอัปเดตตารางงาน</span>
                )}
              </button>
            )}
          </div>
        </div>

        {/* Parse Error */}
        {parseError && (
          <div className="mt-4 flex items-start gap-2.5 rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800">
            <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-red-600" />
            <span>{parseError}</span>
          </div>
        )}

        {/* Upload Progress / Success Banner */}
        {progress.status === 'uploading' && (
          <div className="mt-4 rounded-lg border border-slate-200 bg-slate-50 px-4 py-3 text-sm text-slate-700">
            <div className="flex items-center justify-between gap-2 tabular-nums">
              <span>
                กำลังเขียนข้อมูล: <strong>{progress.currentSheetName}</strong>
              </span>
              <span className="font-mono text-xs text-slate-500">
                {progress.current} / {progress.total}
              </span>
            </div>
            <div className="mt-2 h-1.5 w-full overflow-hidden rounded-full bg-slate-200">
              <div
                className="h-full bg-emerald-600 transition-all duration-200"
                style={{
                  width: `${
                    progress.total > 0
                      ? Math.round((progress.current / progress.total) * 100)
                      : 0
                  }%`,
                }}
              />
            </div>
          </div>
        )}

        {progress.status === 'done' && progress.message && (
          <div className="mt-4 flex items-start gap-2.5 rounded-lg border border-emerald-200 bg-emerald-50 px-4 py-3 text-sm text-emerald-900">
            <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" />
            <span>{progress.message}</span>
          </div>
        )}

        {progress.status === 'error' && progress.message && (
          <div className="mt-4 flex flex-wrap items-center justify-between gap-3 rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800">
            <div className="flex items-start gap-2.5">
              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-red-600" />
              <span>{progress.message}</span>
            </div>
            {uploadMode === 'oauth' && (
              <button
                type="button"
                onClick={onSignIn}
                disabled={signingIn}
                className="inline-flex h-9 items-center rounded-lg border border-red-300 bg-white px-3.5 text-xs font-medium text-red-800 hover:bg-red-100/60 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
              >
                {signingIn ? 'กำลังขอสิทธิ์...' : 'ขอสิทธิ์ Google Sheets ใหม่'}
              </button>
            )}
          </div>
        )}

        {/* Parsed Sheet Preview Table */}
        {parsedSheets.length > 0 && (
          <div className="mt-6">
            <div className="mb-3 flex flex-wrap items-baseline justify-between gap-2">
              <h3 className="text-sm font-semibold text-slate-900">
                ตรวจสอบชีทที่อ่านได้จากไฟล์ ({parsedSheets.length} ชีท)
              </h3>
              {totalTyposFixed > 0 && (
                <span className="text-xs text-emerald-700 tabular-nums">
                  ทำความสะอาดชื่อพนักงานอัตโนมัติ {totalTyposFixed} รายการ
                </span>
              )}
            </div>

            <div className="overflow-x-auto rounded-lg border border-slate-200">
              <table className="w-full border-collapse text-left text-sm">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="px-4 py-2.5">ชื่อชีทต้นฉบับ</th>
                    <th className="px-4 py-2.5">ชื่อชีทที่จะบันทึก</th>
                    <th className="px-4 py-2.5 text-right">จำนวนวัน</th>
                    <th className="px-4 py-2.5 text-right">พนักงานที่ตรวจพบ</th>
                    <th className="px-4 py-2.5 text-right">ขนาดตาราง</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {parsedSheets.map((s) => (
                    <tr key={s.originalName} className="hover:bg-slate-50/70">
                      <td className="px-4 py-2.5 font-mono text-xs text-slate-600">
                        {s.originalName}
                      </td>
                      <td className="px-4 py-2.5 font-medium text-slate-900">
                        {s.cleanName}
                        {s.cleanedTypos.length > 0 && (
                          <div className="mt-0.5 text-xs font-normal text-emerald-700">
                            แก้คำผิด:{' '}
                            {s.cleanedTypos
                              .map((t) => `${t.before} → ${t.after}`)
                              .join(', ')}
                          </div>
                        )}
                      </td>
                      <td className="px-4 py-2.5 text-right tabular-nums text-slate-700">
                        {s.detectedDays} วัน
                      </td>
                      <td className="px-4 py-2.5 text-right tabular-nums text-slate-700">
                        {s.detectedEmployees} คน
                      </td>
                      <td className="px-4 py-2.5 text-right font-mono text-xs tabular-nums text-slate-500">
                        {s.rowCount} × {s.colCount}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </section>

      {/* Mandatory Confirmation Dialog for Mutating Google Sheets */}
      {pendingPlan && (
        <div
          role="dialog"
          aria-modal="true"
          aria-labelledby="confirm-upload-title"
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/50 p-4"
        >
          <div className="w-full max-w-lg rounded-xl border border-slate-200 bg-white p-6 shadow-xl">
            <div className="flex items-start justify-between gap-4">
              <div>
                <h3
                  id="confirm-upload-title"
                  className="text-base font-semibold text-slate-900"
                >
                  ยืนยันการอัปเดตข้อมูลไปยัง Google Sheets
                </h3>
                <p className="mt-1 text-sm text-slate-600">
                  ระบบจะดำเนินการเขียนทับและสร้างชีทรวม{' '}
                  <strong className="tabular-nums">{pendingPlan.length}</strong> ชีทในตารางงาน Order Management
                </p>
              </div>
              <button
                type="button"
                onClick={() => setPendingPlan(null)}
                aria-label="ปิดหน้าต่างยืนยัน"
                className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-600 cursor-pointer"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="mt-4 max-h-60 overflow-y-auto rounded-lg border border-slate-200 divide-y divide-slate-100">
              {pendingPlan.map((item) => (
                <div
                  key={item.sheet.originalName}
                  className="flex items-center justify-between gap-3 px-3.5 py-2.5 text-sm"
                >
                  <div className="min-w-0">
                    <div className="truncate font-medium text-slate-900">
                      {item.targetTitle}
                    </div>
                    <div className="text-xs text-slate-500 tabular-nums">
                      {item.sheet.rowCount} แถว · {item.sheet.detectedEmployees} พนักงาน
                    </div>
                  </div>
                  <span
                    className={`text-xs font-medium whitespace-nowrap ${
                      item.action === 'overwrite'
                        ? 'text-amber-700'
                        : 'text-emerald-700'
                    }`}
                  >
                    {item.action === 'overwrite' ? 'เขียนทับชีทเดิม' : 'สร้างชีทใหม่'}
                  </span>
                </div>
              ))}
            </div>

            <p className="mt-3 text-xs text-amber-800">
              หมายเหตุ: ข้อมูลเดิมในชีทที่ระบุว่า &ldquo;เขียนทับชีทเดิม&rdquo; จะถูกแทนที่ด้วยข้อมูลจากไฟล์ Excel นี้
            </p>

            <div className="mt-6 flex items-center justify-end gap-3">
              <button
                type="button"
                onClick={() => setPendingPlan(null)}
                className="inline-flex h-10 items-center rounded-lg border border-slate-300 bg-white px-4 text-sm font-medium text-slate-700 hover:bg-slate-50 cursor-pointer whitespace-nowrap"
              >
                ยกเลิก
              </button>
              <button
                type="button"
                onClick={handleConfirmUpload}
                className="inline-flex h-10 items-center rounded-lg bg-emerald-600 px-5 text-sm font-medium text-white hover:bg-emerald-700 cursor-pointer whitespace-nowrap"
              >
                ยืนยันการอัปเดต Google Sheets
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
