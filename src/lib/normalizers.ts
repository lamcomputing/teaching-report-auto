import { ClassMapping } from '../types';

/**
 * Whole-class absence wording. A bare "holiday" is NOT enough: "Unit 5: Holidays" is a lesson topic.
 */
export const ABSENCE_REGEX =
  /lớp (?:được )?nghỉ|nghỉ học|nghỉ lễ|nghỉ tết|tạm nghỉ|trùng lịch|h[uủ][yỷ] tiết|nghỉ do|^\s*nghỉ(?=\s|$|[.,:;!(-])|\bcancel(?:s|led|ed|lation)?\b|\bno (?:class|lesson|school)\b|\bday off\b|\bclass(?:es)? (?:is |was |are |were )?off\b|\bschool (?:is |was )?closed\b|\b(?:public|national|bank) holiday\b|^\s*(?:(?:christmas|new year(?:['’]?s)?|tet)\s+)?holidays?\s*[.!]?\s*$/i;

/** Whole-class absence: lesson content decides; the comment only counts when there is no content. */
export function isClassAbsent(lessonContent: string, comment: string): boolean {
  if (lessonContent.trim()) return ABSENCE_REGEX.test(lessonContent);
  return ABSENCE_REGEX.test(comment);
}

export function removeDiacritics(input: string): string {
  return input
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D');
}

/**
 * Clean text for SharePoint Grid View pasting:
 * - Replace all \r?\n+ with " | "
 * - Collapse multiple spaces into one
 * - Trim leading/trailing whitespace
 */
export function cleanTextForSharePoint(input: unknown): string {
  if (input === null || input === undefined) return '';
  return String(input)
    .replace(/(?:\r?\n|\r)+/g, ' | ')
    .replace(/\t+/g, ' ')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

/**
 * Normalize EBM / report class name:
 * - Remove prefix 2026LM_ (case-insensitive)
 * - Remove parenthetical notes (...)
 * - Convert (9|12)OEA[- ]?(\d+) -> $1OEA_$2
 * Examples:
 *   "2026LM_9OEA1" -> "9OEA_1"
 *   "2026LM_12OEA-2" -> "12OEA_2"
 *   "A1(7A,8A)" -> "A1"
 */
export function normalizeClassName(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  let s = String(raw).trim();
  if (!s) return '';
  // Strip parenthetical annotations
  s = s.replace(/\([^)]*\)/g, '');
  // Strip year/school prefix like 2026LM_ or 2025LM_
  s = s.replace(/^20\d{2}LM_/i, '');
  // Strip leading "Lớp " / "Lop " / "Class " labels
  s = s.replace(/^(?:l[oớơ]p|class)\s*[:.\-]?\s*/i, '');
  // Also tolerate any whitespace around hyphen/underscore
  s = s.trim().replace(/\s+/g, ' ');
  // Normalize (\d{1,2})OEA[-_\s]?(\d+) -> $1OEA_$2 (supports Primary, THCS 9OEA, THPT 12OEA)
  s = s.replace(/\b(\d{1,2})OEA[-_\s]?(\d+)\b/gi, (_, grade: string, num: string) => `${grade}OEA_${num}`);
  // Normalize common uppercase class format without spaces
  s = s.replace(/\s+/g, '').toUpperCase();
  return s;
}

/**
 * Check if a row in Nhat_Ky_EBM is a continuation row to filter out:
 * Teaching notes (trimmed + lowercase) === "nt" AND empty homework & empty comment.
 */
export function isNtContinuationRow(teachingNotes: unknown, homework: unknown, comment: unknown): boolean {
  const noteNorm = cleanTextForSharePoint(teachingNotes).toLowerCase();
  const hwNorm = cleanTextForSharePoint(homework);
  const cmtNorm = cleanTextForSharePoint(comment);
  return noteNorm === 'nt' && !hwNorm && !cmtNorm;
}

/**
 * Pad helper for date formatting.
 */
function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

function isValidYMD(year: number, month: number, day: number): boolean {
  if (!Number.isInteger(year) || !Number.isInteger(month) || !Number.isInteger(day)) return false;
  if (year < 1990 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) return false;
  const dt = new Date(Date.UTC(year, month - 1, day));
  return dt.getUTCFullYear() === year && dt.getUTCMonth() === month - 1 && dt.getUTCDate() === day;
}

const ENGLISH_MONTHS: Record<string, number> = {
  jan: 1,
  january: 1,
  feb: 2,
  february: 2,
  mar: 3,
  march: 3,
  apr: 4,
  april: 4,
  may: 5,
  jun: 6,
  june: 6,
  jul: 7,
  july: 7,
  aug: 8,
  august: 8,
  sep: 9,
  sept: 9,
  september: 9,
  oct: 10,
  october: 10,
  nov: 11,
  november: 11,
  dec: 12,
  december: 12,
};

function inferAcademicYearForMonth(month: number): number {
  const now = new Date();
  const currentYear = now.getFullYear();
  // Keep dates within reasonable school year around current year
  if (month >= 8 && now.getMonth() + 1 <= 6) return currentYear - 1;
  if (month <= 6 && now.getMonth() + 1 >= 8) return currentYear + 1;
  return currentYear;
}

/**
 * Normalize date values to dd/mm/yyyy.
 * Accepts: Date object, Excel serial number, yyyy-mm-dd, d/m/yyyy, dd/mm/yyyy, dd-mm-yyyy,
 * dd.mm.yyyy, dd/mm/yy, weekday prefixes ("Mon 22/12/2026", "Thứ 2, 22/12"), English month names ("Dec 22, 2026", "22 Dec").
 */
export function normalizeDateDDMMYYYY(input: unknown): string {
  if (input === null || input === undefined || input === '') return '';

  if (input instanceof Date) {
    if (Number.isNaN(input.getTime())) return '';
    // SheetJS can return a few seconds before midnight in Asia/Saigon, which reads as the previous day
    const d = new Date(input.getTime() + 5 * 60_000);
    return `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}/${d.getFullYear()}`;
  }

  // Excel serial date (number of days since 1899-12-30)
  if (typeof input === 'number' && Number.isFinite(input) && input > 20000 && input < 80000) {
    const excelEpochMs = Date.UTC(1899, 11, 30);
    const dt = new Date(excelEpochMs + Math.round(input) * 86400_000);
    return `${pad2(dt.getUTCDate())}/${pad2(dt.getUTCMonth() + 1)}/${dt.getUTCFullYear()}`;
  }

  let s = String(input).trim();
  if (!s) return '';

  // Strip leading weekday prefixes like "Mon, ", "Monday - ", "Thứ 2: ", "T2 "
  s = s
    .replace(
      /^(?:(?:mon|tue|tues|wed|thu|thur|thurs|fri|sat|sun)(?:day)?|th[uứ]\s*[2-7]|ch[uủ]\s*nh[aậ]t|t[2-7]|cn)\s*[,:\-–—()]*\s*/i,
      ''
    )
    .replace(/^\(|\)$/g, '')
    .trim();

  // Match yyyy-mm-dd or yyyy/mm/dd or yyyy.mm.dd (optionally with ISO timestamp)
  const isoMatch = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T\s].*)?$/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    if (isValidYMD(y, m, d)) return `${pad2(d)}/${pad2(m)}/${y}`;
    return '';
  }

  // Match dd/mm/yyyy or d/m/yyyy or dd-mm-yyyy or dd.mm.yyyy (also 2-digit year dd/mm/yy)
  const dmyMatch = s.match(/(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/);
  if (dmyMatch) {
    const d = Number(dmyMatch[1]);
    const m = Number(dmyMatch[2]);
    const rawY = Number(dmyMatch[3]);
    const y = rawY < 100 ? 2000 + rawY : rawY;
    if (isValidYMD(y, m, d)) return `${pad2(d)}/${pad2(m)}/${y}`;
    // Handle US mm/dd/yyyy when first number <= 12 and second > 12
    if (d <= 12 && m > 12 && isValidYMD(y, d, m)) return `${pad2(m)}/${pad2(d)}/${y}`;
    return '';
  }

  // Match English "22 Dec 2026" / "22-Dec-26" / "22 Dec"
  const dayMonMatch = s.match(/^(\d{1,2})(?:st|nd|rd|th)?[\s\-/.,]+([a-zA-Z]+)(?:[\s\-/.,]+(\d{2,4}))?$/);
  if (dayMonMatch) {
    const d = Number(dayMonMatch[1]);
    const m = ENGLISH_MONTHS[dayMonMatch[2].toLowerCase()];
    if (m) {
      const rawY = dayMonMatch[3] ? Number(dayMonMatch[3]) : inferAcademicYearForMonth(m);
      const y = rawY < 100 ? 2000 + rawY : rawY;
      if (isValidYMD(y, m, d)) return `${pad2(d)}/${pad2(m)}/${y}`;
    }
  }

  // Match English "Dec 22, 2026" / "December 22"
  const monDayMatch = s.match(/^([a-zA-Z]+)[\s\-/.,]+(\d{1,2})(?:st|nd|rd|th)?(?:[\s\-/.,]+(\d{2,4}))?$/);
  if (monDayMatch) {
    const m = ENGLISH_MONTHS[monDayMatch[1].toLowerCase()];
    const d = Number(monDayMatch[2]);
    if (m) {
      const rawY = monDayMatch[3] ? Number(monDayMatch[3]) : inferAcademicYearForMonth(m);
      const y = rawY < 100 ? 2000 + rawY : rawY;
      if (isValidYMD(y, m, d)) return `${pad2(d)}/${pad2(m)}/${y}`;
    }
  }

  // Match short dd/mm or d/m without year (only when the whole string is a date token)
  const dmOnly = s.match(/^(\d{1,2})[-/.](\d{1,2})$/);
  if (dmOnly) {
    const d = Number(dmOnly[1]);
    const m = Number(dmOnly[2]);
    const y = inferAcademicYearForMonth(m);
    if (isValidYMD(y, m, d)) return `${pad2(d)}/${pad2(m)}/${y}`;
  }

  // Handle pure numeric string Excel serial
  if (/^\d{5}(?:\.\d+)?$/.test(s)) {
    const num = Number(s);
    if (num > 20000 && num < 80000) {
      return normalizeDateDDMMYYYY(num);
    }
  }

  return '';
}

export function isValidDDMMYYYY(dateStr: string): boolean {
  const m = dateStr.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) return false;
  return isValidYMD(Number(m[3]), Number(m[2]), Number(m[1]));
}

/**
 * Convert dd/mm/yyyy to numeric key YYYYMMDD for real chronological sorting.
 */
export function parseDateSortKey(dateStr: string): number {
  const m = dateStr.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) return 99999999;
  return Number(m[3]) * 10000 + Number(m[2]) * 100 + Number(m[1]);
}

/**
 * Calculate ngaythuchien = Ngay_Thu_2 + (thutrongtuan - 2) formatted dd/mm/yyyy.
 */
export function calculateSessionDate(ngayThu2DDMMYYYY: string, thutrongtuan: number): string {
  const m = ngayThu2DDMMYYYY.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) return '';
  const d = Number(m[1]);
  const mo = Number(m[2]);
  const y = Number(m[3]);
  const dt = new Date(Date.UTC(y, mo - 1, d) + (thutrongtuan - 2) * 86400_000);
  return `${pad2(dt.getUTCDate())}/${pad2(dt.getUTCMonth() + 1)}/${dt.getUTCFullYear()}`;
}

export function buildLookupKey(tenLopBaoCao: string, ngayHocDDMMYYYY: string): string {
  return `${normalizeClassName(tenLopBaoCao)}|${ngayHocDDMMYYYY}`;
}

/**
 * Title = "{namhoc}{tuanhoc}{thutrongtuan}{buoihoc}{tiethoc}{lopday}"
 * buoihoc: 1 = Sáng, 2 = Chiều
 * Example: 2026 + 17 + 2 + 2 + 1 + 7A = "2026172217A"
 */
export function buildTitleId(
  namhoc: number,
  tuanhoc: number,
  thutrongtuan: number,
  buoihoc: 1 | 2,
  tiethoc: number,
  lopday: string
): string {
  return `${namhoc}${tuanhoc}${thutrongtuan}${buoihoc}${tiethoc}${lopday}`;
}

/**
 * Extract week number from Vietnamese or English tab names:
 *   "Tuần 17", "Tuân 17", "Tuan 17", "Week 17", "Wk 17", "W17", "T17"
 */
export function extractWeekNumberFromTabName(tabName: string): number | null {
  const cleaned = removeDiacritics(tabName).trim();
  const m = cleaned.match(/(?:^|[\s_\-(])(?:tuan|week|wk|w|t)[.\s_\-]*(\d{1,2})(?!\d)/i);
  if (!m) return null;
  const num = Number(m[1]);
  return Number.isFinite(num) && num >= 1 && num <= 60 ? num : null;
}

/**
 * Auto-detect week sheet tab matching both Vietnamese ("Tuần 17", "Tuân 17", "T17")
 * and English ("Week 17", "Wk 17", "W17").
 */
export function detectWeekTabName(sheetNames: string[], weekNumber: number): string | null {
  const strictRegex = new RegExp(`(?:^|[\\s_\\-(])(?:tuan|week|wk|w|t)[.\\s_\\-]*${weekNumber}(?!\\d)`, 'i');
  for (const name of sheetNames) {
    if (strictRegex.test(removeDiacritics(name).trim())) return name;
  }
  return null;
}

/**
 * Infer school-year week number (Tuần 1..48) from a dd/mm/yyyy date as a clean fallback
 * when a teacher sheet does not specify a week number in its tab name.
 * Anchors:
 *  - 2026-2027 school year: Tuần 1 starts Monday 03/08/2026 (matches the tab names in the report files)
 *  - Other years: first Monday of August. Confirm each year against the real files.
 */
export function inferWeekNumberFromDate(dateDDMMYYYY: string): number | undefined {
  const m = (dateDDMMYYYY || '').match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) return undefined;
  const d = Number(m[1]);
  const mo = Number(m[2]);
  const y = Number(m[3]);
  if (!isValidYMD(y, mo, d)) return undefined;

  const targetMs = Date.UTC(y, mo - 1, d);
  const firstMondayOfAugust = (year: number): number => {
    const dow = new Date(Date.UTC(year, 7, 1)).getUTCDay();
    return Date.UTC(year, 7, 1 + ((8 - dow) % 7));
  };
  const anchorMs =
    targetMs >= firstMondayOfAugust(y) ? firstMondayOfAugust(y) : firstMondayOfAugust(y - 1);

  const diffDays = Math.floor((targetMs - anchorMs) / 86400_000);
  if (diffDays < 0) return undefined;
  const weekNum = Math.floor(diffDays / 7) + 1;
  return weekNum >= 1 && weekNum <= 52 ? weekNum : undefined;
}

/**
 * Build forward & reverse class mapping lookup helpers.
 */
export function createClassMapper(mappings: ClassMapping[]) {
  const dbToReport = new Map<string, string>();
  const reportToDb = new Map<string, string>();

  for (const m of mappings) {
    const db = m.lopday_DB.trim().toUpperCase();
    const rep = normalizeClassName(m.Ten_Lop_BaoCao);
    if (db && rep) {
      dbToReport.set(db, rep);
      reportToDb.set(rep, db);
    }
  }

  return {
    toReportName: (lopdayDb: string): string => {
      const key = lopdayDb.trim().toUpperCase();
      return dbToReport.get(key) ?? key;
    },
    toDbName: (tenLopBaoCao: string): string => {
      const norm = normalizeClassName(tenLopBaoCao);
      return reportToDb.get(norm) ?? norm;
    },
  };
}

/**
 * Detect absence keyword according to scan scope.
 * Default: only scans tenbaihoc to avoid false positives in nhanxetcuagv.
 */
export function detectAbsenceKeyword(
  tenbaihoc: string,
  nhanxetcuagv: string,
  scanCommentForAbsence: boolean
): string {
  const m1 = tenbaihoc.match(ABSENCE_REGEX);
  if (m1) return m1[0];
  if (scanCommentForAbsence) {
    const m2 = nhanxetcuagv.match(ABSENCE_REGEX);
    if (m2) return m2[0];
  }
  return '';
}

export function formatWeekdayLabel(thu: number): string {
  if (thu === 8) return 'Chủ nhật';
  return `Thứ ${thu}`;
}

export function formatSessionLabel(buoi: 1 | 2): string {
  return buoi === 1 ? 'Sáng' : 'Chiều';
}
