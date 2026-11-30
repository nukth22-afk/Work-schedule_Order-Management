export type TeamKey =
  | 'Oursource'
  | '3BB Tier1'
  | 'Oursource Dotline'
  | '3BB Dotline';

export interface TeamMeta {
  key: TeamKey;
  label: string;
  lineHeader: string;
  emoji: string;
}

export const TEAM_ORDER: TeamMeta[] = [
  {
    key: 'Oursource',
    label: 'ทีม Oursource',
    lineHeader: '👥 ทีม Oursource',
    emoji: '👥',
  },
  {
    key: '3BB Tier1',
    label: 'ทีม 3BB Tier1',
    lineHeader: '⭐ ทีม 3BB Tier1',
    emoji: '⭐',
  },
  {
    key: 'Oursource Dotline',
    label: 'ทีม Oursource Dotline',
    lineHeader: '🌐 ทีม Oursource Dotline',
    emoji: '🌐',
  },
  {
    key: '3BB Dotline',
    label: 'ทีม 3BB Dotline',
    lineHeader: '📡 ทีม 3BB Dotline',
    emoji: '📡',
  },
];

export const DEFAULT_SPREADSHEET_ID =
  '1c3XsT4AyLpDgh4rbNhopDiW4fcbx4LcT-yoWjeyIFlw';

export const DEFAULT_SPREADSHEET_URL =
  'https://docs.google.com/spreadsheets/d/1c3XsT4AyLpDgh4rbNhopDiW4fcbx4LcT-yoWjeyIFlw/edit?gid=0#gid=0';

export interface TeamShiftRoster {
  morning: string[];
  late: string[];
}

export interface DaySchedule {
  isoDate: string; // YYYY-MM-DD
  displayDate: string; // DD/MM/YYYY
  thaiWeekday: string;
  sheetName: string | null;
  found: boolean;
  reason?: string;
  teams: Record<TeamKey, TeamShiftRoster>;
  totalMorning: number;
  totalLate: number;
}

export interface SpreadsheetTabInfo {
  sheetId: number;
  title: string;
  monthIndex: number | null; // 0-11
  year: number | null;
}

export interface ParsedExcelSheet {
  originalName: string;
  cleanName: string;
  monthIndex: number | null;
  year: number | null;
  rows: string[][];
  rowCount: number;
  colCount: number;
  detectedEmployees: number;
  detectedDays: number;
  cleanedTypos: Array<{ before: string; after: string }>;
}

export interface UploadPlanItem {
  sheet: ParsedExcelSheet;
  targetTitle: string;
  action: 'overwrite' | 'create';
  existingSheetId?: number;
}

export interface UploadProgress {
  current: number;
  total: number;
  currentSheetName: string;
  status: 'idle' | 'uploading' | 'done' | 'error';
  message?: string;
}
