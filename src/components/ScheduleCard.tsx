import React, { useState } from 'react';
import { Check, Eye, EyeOff, CalendarX2 } from 'lucide-react';
import { DaySchedule, TEAM_ORDER } from '../types/schedule';
import { copyToClipboard, formatLineMessage } from '../lib/scheduleParser';

interface ScheduleCardProps {
  title: string;
  subtitle?: string;
  schedule: DaySchedule | null;
  loading?: boolean;
  onCopied: (message: string) => void;
  onActionHint?: () => void;
  actionHintLabel?: string;
}

export const ScheduleCard: React.FC<ScheduleCardProps> = ({
  title,
  subtitle,
  schedule,
  loading = false,
  onCopied,
  onActionHint,
  actionHintLabel,
}) => {
  const [justCopied, setJustCopied] = useState(false);
  const [showRawPreview, setShowRawPreview] = useState(false);

  const handleCopy = async () => {
    if (!schedule) return;
    const text = formatLineMessage(schedule);
    const ok = await copyToClipboard(text);
    if (ok) {
      setJustCopied(true);
      onCopied('คัดลอกเรียบร้อยแล้ว');
      window.setTimeout(() => setJustCopied(false), 1800);
    }
  };

  if (loading) {
    return (
      <section className="rounded-xl border border-slate-200 bg-white p-6">
        <div className="flex items-start justify-between gap-4 border-b border-slate-100 pb-4">
          <div className="space-y-2">
            <div className="h-5 w-40 animate-pulse rounded bg-slate-100" />
            <div className="h-4 w-56 animate-pulse rounded bg-slate-100" />
          </div>
          <div className="h-10 w-36 animate-pulse rounded-lg bg-slate-100" />
        </div>
        <div className="divide-y divide-slate-100 pt-2">
          {[0, 1, 2, 3].map((i) => (
            <div key={i} className="space-y-2 py-4">
              <div className="h-4 w-36 animate-pulse rounded bg-slate-100" />
              <div className="h-4 w-full animate-pulse rounded bg-slate-100" />
              <div className="h-4 w-3/4 animate-pulse rounded bg-slate-100" />
            </div>
          ))}
        </div>
      </section>
    );
  }

  const totalWorking = schedule ? schedule.totalMorning + schedule.totalLate : 0;

  return (
    <section className="flex flex-col rounded-xl border border-slate-200 bg-white">
      {/* Card Header */}
      <div className="flex flex-wrap items-start justify-between gap-4 border-b border-slate-200 px-6 py-5">
        <div className="min-w-0">
          <h2 className="text-lg font-semibold tracking-tight text-slate-900">
            {title}
          </h2>
          {schedule ? (
            <div className="mt-1 flex flex-wrap items-center gap-x-2 gap-y-0.5 text-sm text-slate-500 tabular-nums">
              <span className="font-medium text-slate-700">
                {schedule.thaiWeekday}
              </span>
              <span aria-hidden="true">·</span>
              <span className="font-mono text-slate-700">
                {schedule.displayDate}
              </span>
              {schedule.sheetName && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="truncate">{schedule.sheetName}</span>
                </>
              )}
              {schedule.found && (
                <>
                  <span aria-hidden="true">·</span>
                  <span>
                    รวม {totalWorking} คน (เช้า {schedule.totalMorning} / สาย{' '}
                    {schedule.totalLate})
                  </span>
                </>
              )}
            </div>
          ) : subtitle ? (
            <p className="mt-1 text-sm text-slate-500">{subtitle}</p>
          ) : null}
        </div>

        <div className="flex items-center gap-2 shrink-0">
          {schedule && schedule.found && (
            <button
              type="button"
              onClick={() => setShowRawPreview((prev) => !prev)}
              aria-label={
                showRawPreview ? 'ซ่อนตัวอย่างข้อความ LINE' : 'ดูตัวอย่างข้อความ LINE'
              }
              title={
                showRawPreview ? 'ซ่อนตัวอย่างข้อความ LINE' : 'ดูตัวอย่างข้อความ LINE'
              }
              className="inline-flex h-10 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-2 focus-visible:outline-emerald-600 whitespace-nowrap shrink-0 cursor-pointer"
            >
              {showRawPreview ? (
                <>
                  <EyeOff className="h-3.5 w-3.5" />
                  <span>ซ่อนข้อความ</span>
                </>
              ) : (
                <>
                  <Eye className="h-3.5 w-3.5" />
                  <span>ตัวอย่าง LINE</span>
                </>
              )}
            </button>
          )}

          <button
            type="button"
            onClick={handleCopy}
            disabled={!schedule}
            className="inline-flex h-10 items-center gap-1.5 rounded-lg bg-emerald-600 px-4 text-sm font-medium text-white transition-colors hover:bg-emerald-700 disabled:cursor-not-allowed disabled:opacity-45 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-emerald-600 whitespace-nowrap shrink-0 cursor-pointer"
          >
            {justCopied ? (
              <>
                <Check className="h-4 w-4" />
                <span>คัดลอกแล้ว</span>
              </>
            ) : (
              <span>📋 คัดลอกตารางงาน</span>
            )}
          </button>
        </div>
      </div>

      {/* Card Body */}
      {!schedule || !schedule.found ? (
        <div className="flex flex-1 flex-col items-center justify-center px-6 py-12 text-center">
          <CalendarX2 className="h-8 w-8 text-slate-300" />
          <p className="mt-3 text-sm font-medium text-slate-700">
            {schedule?.reason || 'ยังไม่มีข้อมูลตารางงานสำหรับวันนี้'}
          </p>
          <p className="mt-1 max-w-sm text-xs text-slate-500">
            เชื่อมต่อ Google Sheets หรืออัปโหลดไฟล์ Excel (.xlsx) ที่มีชีทของเดือนนี้เพื่อแสดงรายชื่อพนักงานแต่ละกะ
          </p>
          {onActionHint && actionHintLabel && (
            <button
              type="button"
              onClick={onActionHint}
              className="mt-4 inline-flex h-9 items-center rounded-lg border border-slate-300 bg-white px-4 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 cursor-pointer whitespace-nowrap"
            >
              {actionHintLabel}
            </button>
          )}
        </div>
      ) : (
        <div className="flex-1 px-6 py-2">
          <div className="divide-y divide-slate-100">
            {TEAM_ORDER.map((team) => {
              const roster = schedule.teams[team.key];
              const morningText =
                roster.morning.length > 0 ? roster.morning.join(', ') : '-';
              const lateText =
                roster.late.length > 0 ? roster.late.join(', ') : '-';

              return (
                <div key={team.key} className="py-4">
                  <div className="flex items-baseline justify-between gap-2">
                    <h3 className="text-sm font-semibold text-slate-900">
                      {team.lineHeader}
                    </h3>
                    <span className="text-xs text-slate-400 tabular-nums whitespace-nowrap">
                      เช้า {roster.morning.length} · สาย {roster.late.length}
                    </span>
                  </div>

                  <dl className="mt-2.5 space-y-1.5 text-sm">
                    <div className="grid grid-cols-[84px_1fr] items-baseline gap-2">
                      <dt className="font-medium text-amber-800 whitespace-nowrap">
                        🌅 กะเช้า:
                      </dt>
                      <dd
                        className={
                          roster.morning.length > 0
                            ? 'text-slate-800 leading-relaxed'
                            : 'text-slate-400'
                        }
                      >
                        {morningText}
                      </dd>
                    </div>
                    <div className="grid grid-cols-[84px_1fr] items-baseline gap-2">
                      <dt className="font-medium text-sky-800 whitespace-nowrap">
                        🌤️ กะสาย:
                      </dt>
                      <dd
                        className={
                          roster.late.length > 0
                            ? 'text-slate-800 leading-relaxed'
                            : 'text-slate-400'
                        }
                      >
                        {lateText}
                      </dd>
                    </div>
                  </dl>
                </div>
              );
            })}
          </div>

          {showRawPreview && (
            <div className="mb-4 mt-2 border-t border-slate-200 pt-4">
              <div className="mb-2 flex items-center justify-between text-xs text-slate-500">
                <span>รูปแบบข้อความมาตรฐานสำหรับส่งเข้า LINE</span>
                <span className="font-mono tabular-nums">
                  {formatLineMessage(schedule).length} ตัวอักษร
                </span>
              </div>
              <pre className="overflow-x-auto rounded-lg bg-slate-950 p-4 font-mono text-xs leading-relaxed text-slate-100 whitespace-pre-wrap">
                {formatLineMessage(schedule)}
              </pre>
            </div>
          )}
        </div>
      )}
    </section>
  );
};
