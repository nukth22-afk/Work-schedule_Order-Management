import React, { useMemo, useState } from 'react';
import { Copy, Check, Download, MessageSquare } from 'lucide-react';
import { DaySchedule, DEFAULT_SPREADSHEET_ID } from '../types/schedule';
import { copyToClipboard, formatLineMessage } from '../lib/scheduleParser';
import { generateCodeGs, generateIndexHtml } from '../lib/gasTemplates';

interface GasLineBotPanelProps {
  spreadsheetId?: string;
  previewSchedule: DaySchedule | null;
  onToast: (message: string) => void;
}

export const GasLineBotPanel: React.FC<GasLineBotPanelProps> = ({
  spreadsheetId = DEFAULT_SPREADSHEET_ID,
  previewSchedule,
  onToast,
}) => {
  const [activeFile, setActiveFile] = useState<'code' | 'html'>('code');
  const [copiedFile, setCopiedFile] = useState<'code' | 'html' | 'line' | null>(null);

  const codeGs = useMemo(() => generateCodeGs(spreadsheetId), [spreadsheetId]);
  const indexHtml = useMemo(() => generateIndexHtml(), []);

  const lineSampleText = useMemo(() => {
    if (previewSchedule && previewSchedule.found) {
      return formatLineMessage(previewSchedule);
    }
    return [
      '📢 ทีม Order Management',
      '📅 (30/11/2026)',
      '━━━━━━━━━━━━━━━━━━━',
      '👥 ทีม Oursource',
      '🌅 กะเช้า: นุ๊ก, เอิร์ธ, พี่โอม',
      '🌤️ กะสาย: มายด์, แพรว',
      '',
      '⭐ ทีม 3BB Tier1',
      '🌅 กะเช้า: ต้น, บีม',
      '🌤️ กะสาย: ฟ้า, ปอนด์',
      '',
      '🌐 ทีม Oursource Dotline',
      '🌅 กะเช้า: เจมส์, แนท',
      '🌤️ กะสาย: กิ๊ฟ',
      '',
      '📡 ทีม 3BB Dotline',
      '🌅 กะเช้า: แบงค์, น้ำ',
      '🌤️ กะสาย: เตย',
      '━━━━━━━━━━━━━━━━━━━',
    ].join('\n');
  }, [previewSchedule]);

  const handleCopy = async (content: string, key: 'code' | 'html' | 'line', toastMsg: string) => {
    const ok = await copyToClipboard(content);
    if (ok) {
      setCopiedFile(key);
      onToast(toastMsg);
      window.setTimeout(() => setCopiedFile(null), 1800);
    }
  };

  const handleDownloadFile = (filename: string, content: string) => {
    const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    onToast(`ดาวน์โหลดไฟล์ ${filename} เรียบร้อยแล้ว`);
  };

  const activeContent = activeFile === 'code' ? codeGs : indexHtml;
  const activeFilename = activeFile === 'code' ? 'Code.gs' : 'Index.html';

  return (
    <div className="space-y-6">
      {/* LINE Bot Preview + Setup Steps */}
      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12 items-stretch">
        <section className="lg:col-span-5 flex flex-col rounded-xl border border-slate-200 bg-white p-6">
          <div className="flex items-center justify-between gap-3 border-b border-slate-200 pb-4">
            <div className="flex items-center gap-2">
              <MessageSquare className="h-4 w-4 text-emerald-600" />
              <h2 className="text-base font-semibold text-slate-900">
                ตัวอย่างข้อความบอท LINE
              </h2>
            </div>
            <button
              type="button"
              onClick={() => handleCopy(lineSampleText, 'line', 'คัดลอกเรียบร้อยแล้ว')}
              className="inline-flex h-9 items-center gap-1.5 rounded-lg bg-emerald-600 px-3 text-xs font-medium text-white hover:bg-emerald-700 whitespace-nowrap cursor-pointer"
            >
              {copiedFile === 'line' ? (
                <>
                  <Check className="h-3.5 w-3.5" />
                  <span>คัดลอกแล้ว</span>
                </>
              ) : (
                <span>📋 คัดลอกตารางงาน</span>
              )}
            </button>
          </div>

          <p className="mt-3 text-xs text-slate-500">
            {previewSchedule?.found
              ? `แสดงข้อมูลจริงจากวันที่ ${previewSchedule.displayDate} (${previewSchedule.sheetName})`
              : 'ตัวอย่างรูปแบบมาตรฐานที่จะส่งเข้าห้องแชท LINE ทุกวัน'}
          </p>

          {/* Clean LINE Chat Canvas */}
          <div className="mt-4 flex-1 rounded-xl bg-[#8cabd9]/35 p-4">
            <div className="max-w-full rounded-xl bg-white p-4 text-xs leading-relaxed text-slate-900 shadow-xs whitespace-pre-wrap font-sans">
              {lineSampleText}
            </div>
            <div className="mt-2 text-right text-[11px] text-slate-500 tabular-nums">
              Order Management Bot · 15:50
            </div>
          </div>
        </section>

        <section className="lg:col-span-7 flex flex-col rounded-xl border border-slate-200 bg-white p-6">
          <h2 className="text-base font-semibold text-slate-900 border-b border-slate-200 pb-4">
            ขั้นตอนติดตั้ง Google Apps Script &amp; ตั้งเวลาแจ้งเตือน LINE อัตโนมัติ
          </h2>

          <ol className="mt-4 flex-1 divide-y divide-slate-100 text-sm">
            <li className="py-3.5">
              <div className="font-semibold text-slate-900">
                01. เปิด Google Apps Script จากไฟล์ Google Sheet ของคุณ
              </div>
              <p className="mt-1 text-slate-600 leading-relaxed">
                เข้าไปที่ไฟล์ Google Sheet ตารางงานของคุณ เลือกเมนู <strong>Extensions → Apps Script</strong>
              </p>
            </li>
            <li className="py-3.5">
              <div className="font-semibold text-slate-900">
                02. วางโค้ด Code.gs และ Index.html
              </div>
              <p className="mt-1 text-slate-600 leading-relaxed">
                คัดลอกไฟล์ <span className="font-mono text-xs">Code.gs</span> วางทับไฟล์หลัก และกดเครื่องหมาย <span className="font-mono text-xs">+</span> สร้างไฟล์ HTML ชื่อ <span className="font-mono text-xs">Index</span> แล้ววางโค้ด <span className="font-mono text-xs">Index.html</span>
              </p>
            </li>
            <li className="py-3.5">
              <div className="font-semibold text-slate-900">
                03. เปิดสิทธิ์เข้ากลุ่มและตั้งค่า Messaging API ใน LINE
              </div>
              <p className="mt-1 text-slate-600 leading-relaxed">
                ใน LINE Official Account Manager ไปที่ <strong>ตั้งค่า → ตั้งค่าบัญชี → ฟีเจอร์แชท</strong> เปิด <strong>อนุญาตให้เข้าร่วมแชทกลุ่ม</strong> และเปิด <strong>Messaging API</strong> จากนั้นคัดลอก <span className="font-mono text-xs">Channel access token</span> จาก LINE Developers มาใส่ใน Apps Script (<strong>Project Settings → Script Properties</strong> ชื่อ <span className="font-mono text-xs">LINE_CHANNEL_ACCESS_TOKEN</span>)
              </p>
            </li>
            <li className="py-3.5">
              <div className="font-semibold text-slate-900">
                04. Deploy Web App, เชื่อม Webhook แล้วเชิญบอทเข้ากลุ่ม LINE
              </div>
              <p className="mt-1 text-slate-600 leading-relaxed">
                กด <strong>Deploy → New deployment → Web app</strong> (ตั้ง <em>Execute as: Me</em>, <em>Who has access: Anyone</em>) นำ URL ไปวางใน <strong>Webhook URL</strong> ของ LINE Developers แล้วเปิด <strong>Use webhook</strong> จากนั้นเชิญบอทเข้ากลุ่ม LINE — ระบบจะบันทึก Group ID ให้อัตโนมัติ พร้อมพิมพ์ <strong>วันนี้</strong> / <strong>พรุ่งนี้</strong> ในกลุ่มได้ทันที และรัน <span className="font-mono text-xs">setupDailyLineTriggers</span> 1 ครั้งเพื่อให้ส่งตารางงานวันถัดไปอัตโนมัติทุกวัน เวลา 15:50 น.
              </p>
            </li>
          </ol>
        </section>
      </div>

      {/* Code Viewer for Code.gs & Index.html */}
      <section className="rounded-xl border border-slate-200 bg-white overflow-hidden">
        <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 px-6 py-4">
          <div className="flex items-center gap-1 rounded-lg bg-slate-100 p-1">
            <button
              type="button"
              onClick={() => setActiveFile('code')}
              className={`rounded-md px-3.5 py-1.5 text-xs font-medium transition-colors whitespace-nowrap cursor-pointer ${
                activeFile === 'code'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Code.gs (Backend + LINE Bot)
            </button>
            <button
              type="button"
              onClick={() => setActiveFile('html')}
              className={`rounded-md px-3.5 py-1.5 text-xs font-medium transition-colors whitespace-nowrap cursor-pointer ${
                activeFile === 'html'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Index.html (GAS Standalone UI)
            </button>
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => handleDownloadFile(activeFilename, activeContent)}
              className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
            >
              <Download className="h-3.5 w-3.5" />
              <span>ดาวน์โหลด {activeFilename}</span>
            </button>
            <button
              type="button"
              onClick={() =>
                handleCopy(
                  activeContent,
                  activeFile,
                  `คัดลอกโค้ด ${activeFilename} เรียบร้อยแล้ว`
                )
              }
              className="inline-flex h-9 items-center gap-1.5 rounded-lg bg-slate-900 px-3.5 text-xs font-medium text-white hover:bg-slate-800 whitespace-nowrap cursor-pointer"
            >
              {copiedFile === activeFile ? (
                <>
                  <Check className="h-3.5 w-3.5 text-emerald-400" />
                  <span>คัดลอกแล้ว</span>
                </>
              ) : (
                <>
                  <Copy className="h-3.5 w-3.5" />
                  <span>คัดลอก {activeFilename}</span>
                </>
              )}
            </button>
          </div>
        </div>

        <pre className="max-h-[540px] overflow-auto bg-slate-950 p-6 font-mono text-xs leading-relaxed text-slate-100">
          <code>{activeContent}</code>
        </pre>
      </section>
    </div>
  );
};
