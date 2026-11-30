import React from 'react';
import { ArrowRight, Wrench } from 'lucide-react';

interface ExternalProgram {
  index: string;
  title: string;
  description: string;
  url: string;
  accentClass: string;
  diagram: React.ReactNode;
}

const PROGRAMS: ExternalProgram[] = [
  {
    index: '01',
    title: 'จัดแพลนช่าง',
    description:
      'จัดสรรใบงานลง Slot 1–5 ให้ทีมช่างอัตโนมัติ ตรวจสอบ แก้ไข ยืนยัน และส่งออกไฟล์ตารางงาน',
    url: 'https://nukth22-afk.github.io/PlanAFPL3/',
    accentClass: 'bg-emerald-600 hover:bg-emerald-700',
    diagram: (
      <svg
        viewBox="0 0 280 116"
        className="h-full w-full"
        role="img"
        aria-label="แผนภาพตารางจัดแพลนช่าง"
      >
        <rect width="280" height="116" rx="8" fill="#0f172a" />
        {/* Column headers S1-S5 */}
        <g fill="#94a3b8" fontSize="9" fontFamily="monospace" textAnchor="middle">
          <text x="64" y="21">S1</text>
          <text x="110" y="21">S2</text>
          <text x="156" y="21">S3</text>
          <text x="202" y="21">S4</text>
          <text x="246" y="21">S5</text>
        </g>
        <line x1="16" y1="28" x2="264" y2="28" stroke="#1e293b" strokeWidth="1" />
        {/* Row 1 */}
        <circle cx="26" cy="44" r="8" fill="#0284c7" />
        <text x="26" y="47" fill="#ffffff" fontSize="9" fontWeight="600" textAnchor="middle">1</text>
        <rect x="44" y="36" width="164" height="16" rx="4" fill="#38bdf8" fillOpacity="0.9" />
        <line x1="56" y1="44" x2="196" y2="44" stroke="#0c4a6e" strokeWidth="1.5" strokeDasharray="4 4" />
        <circle cx="246" cy="44" r="5" fill="#f97316" />
        {/* Row 2 */}
        <circle cx="26" cy="70" r="8" fill="#ea580c" />
        <text x="26" y="73" fill="#ffffff" fontSize="9" fontWeight="600" textAnchor="middle">2</text>
        <rect x="44" y="62" width="38" height="16" rx="4" fill="#fb923c" />
        <rect x="90" y="62" width="38" height="16" rx="4" fill="#fb923c" />
        <rect x="136" y="62" width="38" height="16" rx="4" fill="#fb923c" />
        <rect x="182" y="62" width="38" height="16" rx="4" fill="#fb923c" />
        <rect x="228" y="62" width="34" height="16" rx="4" fill="#fb923c" />
        {/* Row 3 */}
        <circle cx="26" cy="96" r="8" fill="#10b981" />
        <text x="26" y="99" fill="#ffffff" fontSize="9" fontWeight="600" textAnchor="middle">3</text>
        <rect x="44" y="88" width="218" height="16" rx="4" fill="#1e293b" stroke="#334155" strokeWidth="1" />
        <text x="153" y="99" fill="#cbd5e1" fontSize="9" textAnchor="middle">Slot Ready · Auto Assign</text>
      </svg>
    ),
  },
  {
    index: '02',
    title: 'Area ROM Search',
    description:
      'ค้นหาพื้นที่ ตรวจสอบรหัส Area และข้อมูลโซนรับผิดชอบ ROM เพื่อจ่ายงานให้ถูกพื้นที่อย่างรวดเร็ว',
    url: 'https://nukth22-afk.github.io/Area-ROM/',
    accentClass: 'bg-sky-600 hover:bg-sky-700',
    diagram: (
      <svg
        viewBox="0 0 280 116"
        className="h-full w-full"
        role="img"
        aria-label="แผนภาพระบบค้นหาพื้นที่ Area ROM"
      >
        <rect width="280" height="116" rx="8" fill="#0f172a" />
        {/* Search Input Bar */}
        <rect x="18" y="16" width="244" height="24" rx="6" fill="#1e293b" stroke="#38bdf8" strokeWidth="1.2" />
        <circle cx="32" cy="28" r="4.5" fill="none" stroke="#38bdf8" strokeWidth="1.5" />
        <line x1="35.5" y1="31.5" x2="39" y2="35" stroke="#38bdf8" strokeWidth="1.5" strokeLinecap="round" />
        <rect x="46" y="25" width="96" height="6" rx="3" fill="#e2e8f0" fillOpacity="0.85" />
        <rect x="218" y="21" width="38" height="14" rx="3" fill="#0284c7" />
        <text x="237" y="31" fill="#ffffff" fontSize="8" fontWeight="600" textAnchor="middle">ROM</text>
        {/* Result Rows */}
        <rect x="18" y="49" width="244" height="24" rx="5" fill="#1e293b" />
        <rect x="26" y="55" width="44" height="12" rx="3" fill="#0ea5e9" fillOpacity="0.25" />
        <text x="48" y="64" fill="#38bdf8" fontSize="8.5" fontFamily="monospace" textAnchor="middle">AREA-01</text>
        <rect x="78" y="58" width="112" height="6" rx="3" fill="#cbd5e1" fillOpacity="0.7" />
        <circle cx="248" cy="61" r="4" fill="#10b981" />

        <rect x="18" y="80" width="244" height="24" rx="5" fill="#1e293b" />
        <rect x="26" y="86" width="44" height="12" rx="3" fill="#10b981" fillOpacity="0.22" />
        <text x="48" y="95" fill="#34d399" fontSize="8.5" fontFamily="monospace" textAnchor="middle">AREA-02</text>
        <rect x="78" y="89" width="92" height="6" rx="3" fill="#94a3b8" fillOpacity="0.7" />
        <circle cx="248" cy="92" r="4" fill="#38bdf8" />
      </svg>
    ),
  },
  {
    index: '03',
    title: 'ระบบแปลงและกรองข้อมูลงานดิบจัดงานเพิ่ม',
    description:
      'นำเข้าและแปลงไฟล์ข้อมูลงานดิบ กรองเฉพาะรายการที่ต้องการ เพื่อคัดลอกไปจัดงานเพิ่มได้ทันที',
    url: 'https://nukth22-afk.github.io/Data-Converter/',
    accentClass: 'bg-slate-900 hover:bg-slate-800',
    diagram: (
      <svg
        viewBox="0 0 280 116"
        className="h-full w-full"
        role="img"
        aria-label="แผนภาพระบบแปลงและกรองข้อมูลงานดิบ"
      >
        <rect width="280" height="116" rx="8" fill="#0f172a" />
        {/* Left Raw Table (XLSX) */}
        <rect x="18" y="20" width="76" height="76" rx="6" fill="#1e293b" stroke="#334155" strokeWidth="1.2" />
        <rect x="18" y="20" width="76" height="18" rx="6" fill="#16a34a" />
        <text x="56" y="32" fill="#ffffff" fontSize="9" fontFamily="monospace" fontWeight="700" textAnchor="middle">RAW DATA</text>
        <rect x="26" y="45" width="60" height="7" rx="2" fill="#475569" />
        <rect x="26" y="57" width="44" height="7" rx="2" fill="#38bdf8" fillOpacity="0.85" />
        <rect x="26" y="69" width="54" height="7" rx="2" fill="#475569" />
        <rect x="26" y="81" width="48" height="7" rx="2" fill="#34d399" fillOpacity="0.85" />

        {/* Arrows */}
        <path d="M102 58 L128 58 M122 52 L128 58 L122 64" stroke="#38bdf8" strokeWidth="2" fill="none" strokeLinecap="round" strokeLinejoin="round" />

        {/* Right Filtered Output */}
        <rect x="138" y="20" width="124" height="76" rx="6" fill="#1e293b" stroke="#38bdf8" strokeWidth="1.2" />
        <text x="150" y="35" fill="#38bdf8" fontSize="8.5" fontFamily="monospace" fontWeight="600">FILTERED OUTPUT</text>
        <line x1="148" y1="42" x2="252" y2="42" stroke="#334155" strokeWidth="1" />
        <rect x="148" y="50" width="94" height="7" rx="2.5" fill="#e2e8f0" fillOpacity="0.85" />
        <rect x="148" y="63" width="78" height="7" rx="2.5" fill="#34d399" fillOpacity="0.8" />
        <rect x="148" y="76" width="86" height="7" rx="2.5" fill="#94a3b8" fillOpacity="0.7" />
      </svg>
    ),
  },
];

export const ProgramHubSection: React.FC = () => {
  return (
    <section aria-labelledby="program-hub-heading" className="space-y-5">
      <div>
        <h1
          id="program-hub-heading"
          className="flex items-center gap-3 text-2xl font-bold tracking-tight text-slate-950 sm:text-3xl text-balance"
        >
          <Wrench className="h-7 w-7 shrink-0 text-emerald-600" aria-hidden="true" />
          <span>ศูนย์รวมโปรแกรมงานช่าง</span>
        </h1>
        <p className="mt-1.5 text-sm text-slate-500">
          เลือกโปรแกรมที่ต้องการใช้งาน — แต่ละโปรแกรมเปิดใช้งานแยกหน้าต่างและจัดการข้อมูลแยกจากกัน
        </p>
      </div>

      <div className="grid grid-cols-1 gap-6 md:grid-cols-3 items-stretch">
        {PROGRAMS.map((program) => (
          <article
            key={program.url}
            className="flex flex-col rounded-xl border border-slate-200 bg-white p-5 transition-colors duration-150 hover:border-slate-300"
          >
            {/* Schematic Mini Preview */}
            <div className="aspect-[280/116] w-full overflow-hidden rounded-lg">
              {program.diagram}
            </div>

            {/* Clean Editorial Metadata + Title */}
            <div className="mt-4 flex-1">
              <div className="text-xs font-medium text-slate-500 tabular-nums">
                โปรแกรม {program.index}
              </div>
              <h2 className="mt-1 text-lg font-bold tracking-tight text-slate-950 leading-snug">
                {program.title}
              </h2>
              <p className="mt-2 text-sm leading-relaxed text-slate-600">
                {program.description}
              </p>
            </div>

            {/* External Program Link CTA */}
            <div className="mt-5 pt-4 border-t border-slate-100">
              <a
                href={program.url}
                target="_blank"
                rel="noopener noreferrer"
                className={`inline-flex h-10 w-full items-center justify-center gap-2 rounded-lg px-4 text-sm font-medium text-white transition-colors focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-emerald-600 whitespace-nowrap ${program.accentClass}`}
              >
                <span>เปิดโปรแกรม</span>
                <ArrowRight className="h-4 w-4 shrink-0" />
              </a>
            </div>
          </article>
        ))}
      </div>
    </section>
  );
};
