import * as XLSX from 'xlsx';
import {
  ClassSemesterProfile,
  StationSessionRecord,
  StationState,
  StudentRosterEntry,
  TargetReportColumnDef,
  TargetReportColumnKey,
  TargetReportConfig,
  TeacherInputSheetConfig,
} from '../types/station';
import { buildDefaultTkb, DEFAULT_CLASS_MAPPINGS } from '../data/defaults';
import {
  cleanTextForSharePoint,
  createClassMapper,
  normalizeClassName,
  removeDiacritics,
} from './normalizers';

const STATION_STORAGE_KEY = 'oea_translation_station_v2';

export const NON_EXPORT_COLUMN_FIELDS = new Set<TargetReportColumnKey>(['origComment', 'aiComment']);

/**
 * Enforce OEA student pronoun convention on Vietnamese translated comments:
 * 1. NEVER prepend "Con / Bạn / Em" right before a student's proper name (e.g. "Con Khang" -> "Khang").
 * 2. ONLY replace standalone student pronouns ("em", "các em", "bạn", "các bạn", "cậu ấy", "cô ấy", "anh ấy")
 *    with "con" / "các con" (preserving capitalization, e.g. "Em nên cố gắng" -> "Con nên cố gắng"),
 *    while preserving idioms like "bạn bè", "bạn học", "anh em", "trẻ em", "cùng bạn".
 */
export function normalizeStudentPronounsVi(text: string): string {
  if (!text || !text.trim()) return text;
  let out = text;

  const B_START = '(?<=^|[\\s,.;:!?()\\-–—"\'“])';
  const B_END = '(?=$|[\\s,.;:!?()\\-–—"\'”])';

  // 1. Strip "Các con / Con / Bạn / Em / Bé" placed right before a capitalized proper name
  //    e.g., "Con Khánh An và con Quang Huy" -> "Khánh An và Quang Huy"
  //    e.g., "Các con Khánh An và Quang Huy" -> "Khánh An và Quang Huy"
  const stripBeforeName = (s: string) =>
    s.replace(
      new RegExp(
        `${B_START}(?:(?:Các|các)\\s+)?(?:Con|con|Bạn|bạn|Em|em|Bé|bé)\\s+(?=\\p{Lu}\\p{L}+)`,
        'gu'
      ),
      ''
    );

  out = stripBeforeName(out);

  // 2. Replace plural student pronouns: "Các bạn / các bạn / Các em / các em" -> "Các con / các con"
  out = out.replace(new RegExp(`${B_START}Các\\s+(?:bạn|em)${B_END}`, 'gu'), 'Các con');
  out = out.replace(new RegExp(`${B_START}các\\s+(?:bạn|em)${B_END}`, 'gu'), 'các con');

  // 3. Replace third-person translated pronouns ("Cậu ấy / Cô ấy / Anh ấy") -> "Con / con"
  out = out.replace(new RegExp(`${B_START}(?:Cậu|Cô|Anh)\\s+ấy${B_END}`, 'gu'), 'Con');
  out = out.replace(new RegExp(`${B_START}(?:cậu|cô|anh)\\s+ấy${B_END}`, 'gu'), 'con');

  // 4. Replace standalone "Em / em" -> "Con / con" (skip "anh em", "chị em", "trẻ em")
  out = out.replace(
    new RegExp(`(?<!(?:anh|chị|trẻ|các)\\s)${B_START}Em${B_END}`, 'gu'),
    'Con'
  );
  out = out.replace(
    new RegExp(`(?<!(?:anh|chị|trẻ|các|Anh|Chị|Trẻ)\\s)${B_START}em${B_END}`, 'gu'),
    'con'
  );

  // 5. Replace standalone "Bạn / bạn" -> "Con / con" (skip "bạn bè", "bạn học", "bạn cùng", "kết bạn", "cùng bạn", "với bạn")
  out = out.replace(
    new RegExp(
      `(?<!(?:cùng|với|kết|các)\\s)${B_START}Bạn${B_END}(?!\\s+(?:bè|học|cùng|thân))`,
      'gu'
    ),
    'Con'
  );
  out = out.replace(
    new RegExp(
      `(?<!(?:cùng|với|kết|các|Cùng|Với|Kết)\\s)${B_START}bạn${B_END}(?!\\s+(?:bè|học|cùng|thân))`,
      'gu'
    ),
    'con'
  );

  // Final safety pass: ensure no "Con / con / Các con" ever ended up directly before a proper name
  out = stripBeforeName(out);

  return out.replace(/\s{2,}/g, ' ').trim();
}

/**
 * Strictly verify that a URL is an https Google Sheets link before placing it in an <a href>.
 */
export function isSafeGoogleSheetsUrl(url: string | undefined | null): boolean {
  if (!url || typeof url !== 'string') return false;
  try {
    const parsed = new URL(url.trim());
    return (
      parsed.protocol === 'https:' &&
      parsed.hostname === 'docs.google.com' &&
      parsed.pathname.startsWith('/spreadsheets/')
    );
  } catch {
    return false;
  }
}

/**
 * Extract a clean teacher name from a Google Sheet file title:
 * - Strips division prefixes like "Pri", "Pri&Sec", "Pri & Sec", "Pri/Sec", "Sec", "Primary", "Secondary"
 * - Strips school/doc/year tokens like "Teaching Log", "Báo cáo giảng dạy", "OEA", "2026-2027", "Teacher", "Mr."
 */
export function extractTeacherNameFromSheetTitle(docTitle: string, sheetNames?: string[]): string {
  const cleanCandidate = (raw: string): string => {
    if (!raw || !raw.trim()) return '';
    let s = raw
      .trim()
      .replace(/\.(xlsx|xls|csv)$/i, '')
      .replace(/\([^)]*\)/g, ' ')
      .replace(/\[[^\]]*\]/g, ' ')
      // Strip compound grade/division prefixes BEFORE splitting & and separators
      .replace(/\bpri(?:mary)?\s*[&/+\-_]?\s*sec(?:ondary)?\b/gi, ' ')
      .replace(/\bsec(?:ondary)?\s*[&/+\-_]?\s*pri(?:mary)?\b/gi, ' ')
      .replace(/[_\-|/\\·•:&+]+/g, ' ');

    const multiWordNoise = [
      /teaching\s+notes?/gi,
      /teaching\s+log/gi,
      /weekly\s+log/gi,
      /daily\s+log/gi,
      /lesson\s+log/gi,
      /weekly\s+report/gi,
      /class\s+report/gi,
      /oea\s+vietnam/gi,
      /m\.?\s*v\.?\s*lomonoxop/gi,
      /tiểu\s+học/gi,
      /tieu\s+hoc/gi,
      /trung\s+học/gi,
      /trung\s+hoc/gi,
      /báo\s+cáo\s+giảng\s+dạy/gi,
      /bao\s+cao\s+giang\s+day/gi,
      /báo\s+cáo\s+học\s+tập/gi,
      /bao\s+cao\s+hoc\s+tap/gi,
      /báo\s+cáo\s+tuần/gi,
      /bao\s+cao\s+tuan/gi,
      /báo\s+cáo/gi,
      /bao\s+cao/gi,
      /nhật\s+ký\s+giảng\s+dạy/gi,
      /nhat\s+ky\s+giang\s+day/gi,
      /nhật\s+ký/gi,
      /nhat\s+ky/gi,
      /giáo\s+viên/gi,
      /giao\s+vien/gi,
      /sổ\s+báo\s+giảng/gi,
      /so\s+bao\s+giang/gi,
      /năm\s+học/gi,
      /nam\s+hoc/gi,
    ];
    for (const rx of multiWordNoise) {
      s = s.replace(rx, ' ');
    }

    const noiseTokens = new Set([
      'oea',
      'lomonoxop',
      'lm',
      '2025lm',
      '2026lm',
      '2027lm',
      'pri',
      'primary',
      'sec',
      'secondary',
      'prisec',
      'secpri',
      'elem',
      'elementary',
      'middle',
      'high',
      'teacher',
      'gv',
      'mr',
      'mr.',
      'mrs',
      'mrs.',
      'ms',
      'ms.',
      'miss',
      'thay',
      'co',
      'log',
      'logs',
      'report',
      'reports',
      'sheet',
      'sheets',
      'input',
      'file',
      'ebm',
      'c1',
      'c2',
      'c3',
      'c12',
      'c23',
      'thcs',
      'thpt',
      'copy',
      'of',
      'ban',
      'sao',
      'cua',
    ]);

    const tokens = s
      .split(/\s+/)
      .map((t) => t.replace(/^[.,;!?]+|[.,;!?]+$/g, ''))
      .filter((t) => {
        if (!t) return false;
        if (/^\d{4}$/.test(t) || /^\d{4}-\d{4}$/.test(t)) return false;
        if (/^t\d{1,2}$/i.test(t) || /^w\d{1,2}$/i.test(t)) return false;
        const norm = removeDiacritics(t).toLowerCase();
        if (noiseTokens.has(norm)) return false;
        return true;
      });

    const joined = tokens.join(' ').trim();
    if (!joined) return '';
    if (joined === joined.toLowerCase()) {
      return joined.replace(/\b\p{L}/gu, (m) => m.toUpperCase());
    }
    return joined;
  };

  const fromTitle = cleanCandidate(docTitle);
  if (fromTitle) return fromTitle;

  if (Array.isArray(sheetNames)) {
    for (const tab of sheetNames) {
      const fromTab = cleanCandidate(tab);
      if (
        fromTab &&
        !/^sheet\s*\d+$/i.test(fromTab) &&
        !/^tu[aầâ]n\s*\d+$/i.test(removeDiacritics(fromTab))
      ) {
        return fromTab;
      }
    }
  }

  return docTitle.trim();
}

/**
 * Map a detected column or row header from a real Google Sheet to one of our structured data fields.
 * Uses negative guards so "Class comment" maps to comment, "Unit / Lesson" maps to teachingNotes, etc.
 */
export function inferColumnFieldFromHeader(header: string): TargetReportColumnKey {
  const norm = removeDiacritics(header).toLowerCase().trim();
  if (!norm) return 'empty';
  if (norm.includes('nhan xet') || norm.includes('comment') || norm.includes('feedback') || norm.includes('danh gia')) {
    return 'comment';
  }
  if (norm.includes('btvn') || norm.includes('bai tap ve nha') || norm.includes('bai tap') || norm.includes('homework') || /\bhw\b/.test(norm)) {
    return 'homework';
  }
  if (
    norm.includes('noi dung') ||
    norm.includes('teaching') ||
    norm.includes('bai hoc') ||
    norm.includes('bai giang') ||
    norm.includes('lesson') ||
    norm.includes('unit') ||
    norm.includes('topic') ||
    norm.includes('content')
  ) {
    return 'teachingNotes';
  }
  if (
    norm.includes('giao trinh') ||
    norm.includes('material') ||
    norm.includes('textbook') ||
    norm.includes('coursebook') ||
    norm.includes('curriculum') ||
    /\bbooks?\b/.test(norm) ||
    /\bsach\b/.test(norm) ||
    norm.includes('tai lieu')
  ) {
    return 'material';
  }
  if (norm.includes('ghi chu') || /\bnotes?\b/.test(norm)) return 'notes';
  if (norm.includes('giao vien') || norm.includes('teacher') || /\bgv\b/.test(norm)) return 'teacherName';
  if (norm.includes('ngay') || norm.includes('date')) return 'date';
  if (
    !norm.includes('hoat dong') &&
    !norm.includes('in-class') &&
    !norm.includes('classwork') &&
    (norm.includes('lop') || norm.includes('class'))
  ) {
    return 'className';
  }
  return 'empty';
}

export const FIELD_LABELS: Record<TargetReportColumnKey, string> = {
  className: 'Tên lớp',
  date: 'Ngày học',
  material: 'Giáo trình',
  teachingNotes: 'Nội dung bài học (TV)',
  homework: 'BTVN (TV)',
  comment: 'Nhận xét giáo viên',
  origComment: 'Nhận xét gốc (GV)',
  aiComment: 'Gợi ý dịch (AI)',
  notes: 'Ghi chú (TV)',
  teacherName: 'Tên giáo viên',
  empty: '(Để trống)',
};

const DEFAULT_VERTICAL_COLS: TargetReportColumnDef[] = [
  { header: 'Lớp', field: 'className' },
  { header: 'Ngày học', field: 'date' },
  { header: 'Giáo trình', field: 'material' },
  { header: 'Nội dung bài học', field: 'teachingNotes' },
  { header: 'BTVN', field: 'homework' },
  { header: 'Nhận xét giáo viên', field: 'comment' },
  { header: 'Nhận xét gốc', field: 'origComment' },
  { header: 'Gợi ý dịch', field: 'aiComment' },
];

const DEFAULT_BILINGUAL_COLS: TargetReportColumnDef[] = [
  { header: 'Tên lớp/Class', field: 'className' },
  { header: 'Date/ Ngày học', field: 'date' },
  { header: 'Material/ Giáo trình', field: 'material' },
  { header: 'Teaching Notes/ Nội dung giảng dạy', field: 'teachingNotes' },
  { header: 'Homework/ BTVN', field: 'homework' },
  { header: "Teacher's comment/ Nhận xét giáo viên", field: 'comment' },
  { header: 'Notes/ Ghi chú', field: 'notes' },
  { header: 'Nhận xét gốc', field: 'origComment' },
  { header: 'Gợi ý dịch', field: 'aiComment' },
];

const DEFAULT_HORIZONTAL_ROWS: TargetReportColumnDef[] = [
  { header: 'Giáo trình', field: 'material' },
  { header: 'Nội dung bài học', field: 'teachingNotes' },
  { header: 'BTVN', field: 'homework' },
  { header: 'Nhận xét giáo viên', field: 'comment' },
];

/**
 * Ensure scanned report columns always include the editable & reorderable helper columns
 * ("Nhận xét gốc" and "Gợi ý dịch") at the end so users can move/hide/edit them freely.
 */
export function ensureReviewHelperColumns(cols: TargetReportColumnDef[]): TargetReportColumnDef[] {
  const next = cols.map((c) => ({ ...c }));
  if (!next.some((c) => c.field === 'origComment')) {
    next.push({ header: 'Nhận xét gốc', field: 'origComment' });
  }
  if (!next.some((c) => c.field === 'aiComment')) {
    next.push({ header: 'Gợi ý dịch', field: 'aiComment' });
  }
  return next;
}

export function getDefaultReportSchema(reportId: string): {
  columns: TargetReportColumnDef[];
  horizontalRows: TargetReportColumnDef[];
} {
  if (reportId === 'bc_04') {
    return {
      columns: DEFAULT_BILINGUAL_COLS.map((c) => ({ ...c, hidden: false })),
      horizontalRows: DEFAULT_HORIZONTAL_ROWS.map((r) => ({ ...r, hidden: false })),
    };
  }
  return {
    columns: DEFAULT_VERTICAL_COLS.map((c) => ({ ...c, hidden: false })),
    horizontalRows: DEFAULT_HORIZONTAL_ROWS.map((r) => ({ ...r, hidden: false })),
  };
}

/**
 * Dynamic starter list of teacher sheet rows (NO hardcoded fake names like Gavin/Jordan, NO fixed 13 limit).
 * Teachers can be freely added, deleted, or bulk-pasted; real names auto-detect from Google Sheet titles.
 */
export function buildDefaultTeacherInputs(): TeacherInputSheetConfig[] {
  return [1, 2, 3].map((n) => ({
    id: `gv_${String(n).padStart(2, '0')}`,
    code: `GV ${String(n).padStart(2, '0')}`,
    teacherName: '',
    sheetUrl: '',
    sheetName: '',
  }));
}

export function createNewTeacherInput(
  existing: TeacherInputSheetConfig[],
  optionsOrUrl: { sheetUrl?: string; teacherName?: string } | string = '',
  initialName = ''
): TeacherInputSheetConfig {
  const sheetUrl =
    typeof optionsOrUrl === 'string' ? optionsOrUrl : optionsOrUrl?.sheetUrl ?? '';
  const teacherName =
    typeof optionsOrUrl === 'string' ? initialName : optionsOrUrl?.teacherName ?? initialName;

  let maxNum = 0;
  for (const t of existing) {
    const m = t.code.match(/(\d+)/) || t.id.match(/(\d+)/);
    if (m) maxNum = Math.max(maxNum, Number(m[1]));
  }
  const nextNum = Math.max(maxNum + 1, existing.length + 1);
  const suffix = String(nextNum).padStart(2, '0');
  const uniqueId = existing.some((t) => t.id === `gv_${suffix}`)
    ? `gv_${suffix}_${Date.now().toString(36).slice(-4)}`
    : `gv_${suffix}`;
  return {
    id: uniqueId,
    code: `GV ${suffix}`,
    teacherName: teacherName.trim(),
    sheetUrl: sheetUrl.trim(),
    sheetName: '',
  };
}

export function buildDefaultTargetReports(): TargetReportConfig[] {
  return [
    {
      id: 'bc_01',
      code: 'BC 01',
      label: 'THCS 2 tiết',
      sheetUrl: '',
      layout: 'vertical',
      classPatternNote: 'Khối 6, 7, 8, 9 hệ 2 tiết (6A1, 7A1, 8A1...)',
      classPrefixes: ['6', '7', '8', '9'],
      columns: DEFAULT_VERTICAL_COLS.map((c) => ({ ...c })),
      horizontalHeaderLabel: 'Lớp/Ngày học',
      horizontalRows: DEFAULT_HORIZONTAL_ROWS.map((r) => ({ ...r })),
      detectedFromLink: false,
    },
    {
      id: 'bc_02',
      code: 'BC 02',
      label: 'THCS 6 tiết',
      sheetUrl: '',
      layout: 'vertical',
      classPatternNote: 'Lớp chuyên 6 tiết THCS (A1, A2, A3, 9OEA_1, 9OEA_2)',
      classPrefixes: ['A1', 'A2', 'A3', '9OEA'],
      columns: DEFAULT_VERTICAL_COLS.map((c) => ({ ...c })),
      horizontalHeaderLabel: 'Lớp/Ngày học',
      horizontalRows: DEFAULT_HORIZONTAL_ROWS.map((r) => ({ ...r })),
      detectedFromLink: false,
    },
    {
      id: 'bc_03',
      code: 'BC 03',
      label: 'THPT 2 tiết',
      sheetUrl: '',
      layout: 'vertical',
      classPatternNote: 'Khối 10, 11, 12 hệ 2 tiết (10A3, 11A5, 12A8...)',
      classPrefixes: ['10', '11', '12'],
      columns: DEFAULT_VERTICAL_COLS.map((c) => ({ ...c })),
      horizontalHeaderLabel: 'Lớp/Ngày học',
      horizontalRows: DEFAULT_HORIZONTAL_ROWS.map((r) => ({ ...r })),
      detectedFromLink: false,
    },
    {
      id: 'bc_04',
      code: 'BC 04',
      label: 'THPT 6 tiết (Song ngữ 7 cột)',
      sheetUrl: '',
      layout: 'vertical',
      classPatternNote: 'Lớp chuyên 6 tiết THPT (D1, D2, D3, 12OEA_1, 12OEA_2)',
      classPrefixes: ['D1', 'D2', 'D3', 'D4', 'D5', '12OEA'],
      columns: DEFAULT_BILINGUAL_COLS.map((c) => ({ ...c })),
      horizontalHeaderLabel: 'Lớp/Ngày học',
      horizontalRows: DEFAULT_HORIZONTAL_ROWS.map((r) => ({ ...r })),
      detectedFromLink: false,
    },
  ];
}

export function createNewTargetReport(existing: TargetReportConfig[]): TargetReportConfig {
  let maxNum = 0;
  for (const r of existing) {
    const m = r.code.match(/(\d+)/) || r.id.match(/(\d+)/);
    if (m) maxNum = Math.max(maxNum, Number(m[1]));
  }
  const nextNum = Math.max(maxNum + 1, existing.length + 1);
  const suffix = String(nextNum).padStart(2, '0');
  const uniqueId = existing.some((r) => r.id === `bc_${suffix}`)
    ? `bc_${suffix}_${Date.now().toString(36).slice(-4)}`
    : `bc_${suffix}`;
  return {
    id: uniqueId,
    code: `BC ${suffix}`,
    label: `Báo cáo ${suffix}`,
    sheetUrl: '',
    layout: 'vertical',
    classPatternNote: 'Dán link Google Sheet để tự quét tên, cột & danh sách lớp',
    classPrefixes: [],
    columns: DEFAULT_VERTICAL_COLS.map((c) => ({ ...c })),
    horizontalHeaderLabel: 'Lớp/Ngày học',
    horizontalRows: DEFAULT_HORIZONTAL_ROWS.map((r) => ({ ...r })),
    detectedFromLink: false,
  };
}

/**
 * Parse a multiline/bulk paste of Google Sheet URLs, deduplicating and filtering to valid Google Sheets links.
 */
export function parseBulkSheetUrls(rawText: string): string[] {
  const seen = new Set<string>();
  const urls: string[] = [];
  const matches = rawText.match(/https:\/\/docs\.google\.com\/spreadsheets\/d\/[a-zA-Z0-9_-]+[^\s,;]*/g) ?? [];
  for (const m of matches) {
    const clean = m.trim();
    if (!isSafeGoogleSheetsUrl(clean) || seen.has(clean)) continue;
    seen.add(clean);
    urls.push(clean);
  }
  return urls;
}

/**
 * Default roster starts EMPTY so AI never invents or mis-assigns fabricated surnames
 * before the user imports real student rosters per class.
 */
export function buildDefaultRoster(): StudentRosterEntry[] {
  return [];
}

/**
 * Returns true if the teacher name is blank or still a generic placeholder like "Teacher 09" or "GV 01".
 */
export function isPlaceholderTeacherName(name: string | undefined | null): boolean {
  const trimmed = (name ?? '').trim();
  if (!trimmed) return true;
  return /^(?:teacher|gv|gi[aá]o\s*vi[eê]n)\s*\d*$/i.test(trimmed);
}

/**
 * Parse a comma/semicolon-separated list of class names or grade prefixes (max 120 items).
 */
export function parseClassPrefixesInput(raw: string): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const part of raw.split(/[,;\n]+/)) {
    const norm = normalizeClassName(part);
    if (!norm || seen.has(norm)) continue;
    seen.add(norm);
    out.push(norm);
    if (out.length >= 120) break;
  }
  return out;
}

/**
 * Derive exact class list or grade prefixes for a Target Report from:
 * 1) Real class names detected inside the report's own Google Sheet (ground truth), OR
 * 2) The report's title/label when the sheet has no populated class rows yet.
 * Keeps up to 100 exact class names without collapsing into broad single-digit prefixes
 * so Primary 2-period and Primary 6-period reports never collide!
 */
export function deriveClassPrefixesFromReport(
  detectedClasses: string[],
  reportTitle: string
): string[] {
  const uniqueClasses: string[] = [];
  const seen = new Set<string>();
  for (const raw of detectedClasses) {
    const norm = normalizeClassName(raw);
    if (!norm || seen.has(norm)) continue;
    seen.add(norm);
    uniqueClasses.push(norm);
  }

  if (uniqueClasses.length > 0) {
    // Up to 100 unique classes: keep exact ground-truth class names so matching is 100% exact!
    if (uniqueClasses.length <= 100) {
      return uniqueClasses;
    }

    // > 100 classes: collapse dense numeric grade buckets (e.g. 1A1..1A25 -> '1A') while preserving special classes
    const byGrade = new Map<string, string[]>();
    const nonNumeric: string[] = [];
    for (const cls of uniqueClasses) {
      const m = cls.match(/^(\d{1,2}[A-Z])/);
      if (m) {
        const bucket = m[1];
        const list = byGrade.get(bucket) ?? [];
        list.push(cls);
        byGrade.set(bucket, list);
      } else {
        nonNumeric.push(cls);
      }
    }

    const collapsed: string[] = [];
    const added = new Set<string>();
    const pushItem = (item: string) => {
      if (!added.has(item) && collapsed.length < 120) {
        added.add(item);
        collapsed.push(item);
      }
    };

    for (const [bucket, list] of Array.from(byGrade.entries()).sort((a, b) =>
      a[0].localeCompare(b[0], undefined, { numeric: true })
    )) {
      if (list.length >= 6) {
        pushItem(bucket);
      } else {
        for (const cls of list) pushItem(cls);
      }
    }
    for (const cls of nonNumeric) {
      pushItem(cls);
    }
    return collapsed;
  }

  // Fallback when sheet has no class rows yet: infer from report title (accent-insensitive)
  const normTitle = removeDiacritics(reportTitle || '').toLowerCase();
  if (!normTitle) return [];

  // Check explicit grade range in title: e.g. "Khối 1-2", "Khối 1, 2, 3", "Grade 4"
  const rangeMatch = normTitle.match(/(?:khoi|grade|lop)\s*(\d{1,2})\s*[-–~]\s*(\d{1,2})/);
  if (rangeMatch) {
    const start = Number(rangeMatch[1]);
    const end = Number(rangeMatch[2]);
    if (start >= 1 && end >= start && end <= 12) {
      const grades: string[] = [];
      for (let g = start; g <= end; g++) grades.push(String(g));
      return grades;
    }
  }

  const singleGradeMatch = normTitle.match(/(?:khoi|grade)\s*(\d{1,2})\b/);
  if (singleGradeMatch) {
    const g = Number(singleGradeMatch[1]);
    if (g >= 1 && g <= 12) return [String(g)];
  }

  const isPrimary =
    normTitle.includes('tieu hoc') ||
    /\b(?:primary|pri|elementary|elem|c1|cap\s*1)\b/.test(normTitle);
  const isThcs =
    normTitle.includes('thcs') ||
    /\b(?:secondary|sec|middle|c2|cap\s*2)\b/.test(normTitle);
  const isThpt =
    normTitle.includes('thpt') ||
    /\b(?:high\s*school|c3|cap\s*3)\b/.test(normTitle);
  const isIntensive6 =
    /(?:(?:^|\D)6\s*(?:tiet|t|prds?|periods?)(?![a-z])|oea|chuyen|tang\s*cuong|intensive|cambridge)/.test(
      normTitle.replace(/oea\s*viet\s*nam/g, '')
    );

  if (isPrimary && !isThcs && !isThpt) {
    return isIntensive6
      ? ['1E', '2E', '3E', '4E', '5E', '1OEA', '2OEA', '3OEA', '4OEA', '5OEA', 'TA', 'OEA', 'PRI']
      : ['1', '2', '3', '4', '5'];
  }
  if (isThcs && !isThpt) {
    return isIntensive6 ? ['A1', 'A2', 'A3', '9OEA'] : ['6', '7', '8', '9'];
  }
  if (isThpt) {
    return isIntensive6 ? ['D1', 'D2', 'D3', 'D4', 'D5', '12OEA'] : ['10', '11', '12'];
  }

  return [];
}

function compactClassCode(norm: string): string {
  return norm.replace(/[-_.\s]/g, '');
}

/**
 * Check if a normalized class name matches a normalized prefix safely:
 * - Purely numeric prefix (e.g. "1") MUST be followed by a non-digit (so "1" matches "1A1"/"1E2"/"1.1" and NEVER matches "10A1"/"11A2"/"12A3").
 * - Prefix ending in a digit (e.g. "A1", "9OEA1") also enforces a non-digit boundary so "A1" never matches "A10".
 */
function matchesClassPrefix(normClass: string, normPrefix: string): boolean {
  if (!normClass || !normPrefix) return false;
  if (normClass === normPrefix) return true;
  if (compactClassCode(normClass) === compactClassCode(normPrefix)) return true;

  if (normClass.startsWith(normPrefix)) {
    if (/\d$/.test(normPrefix)) {
      const nextChar = normClass.charAt(normPrefix.length);
      return nextChar === '' || !/\d/.test(nextChar);
    }
    return true;
  }

  // Punctuation-tolerant prefix check (e.g. "1OEA_1" matches "1OEA", "TA-1" matches "TA1")
  const cClass = compactClassCode(normClass);
  const cPrefix = compactClassCode(normPrefix);
  if (cPrefix.length >= 2 && cClass.startsWith(cPrefix)) {
    if (/\d$/.test(cPrefix)) {
      const nextChar = cClass.charAt(cPrefix.length);
      return nextChar === '' || !/\d/.test(nextChar);
    }
    return true;
  }

  return false;
}

/**
 * Strictly match a class name to one of the configured Target Reports.
 * - Pass 1: Exact class name match (highest priority, e.g. "1A1" or "TA1" in report's classPrefixes).
 * - Pass 2: Boundary-aware longest prefix match (e.g. "1E" beats "1"; "9OEA" beats "9"; "1" NEVER matches "10A1").
 * - Pass 3: Returns "" (unmatched) rather than dumping into reports[0]!
 */
export function inferTargetReportId(className: string, reports: TargetReportConfig[]): string {
  const norm = normalizeClassName(className);
  if (!norm) return '';
  const compactNorm = compactClassCode(norm);

  // Pass 1: exact match wins unconditionally
  for (const rep of reports) {
    for (const prefix of rep.classPrefixes || []) {
      const p = normalizeClassName(prefix);
      if (p && (p === norm || compactClassCode(p) === compactNorm)) {
        return rep.id;
      }
    }
  }

  // Pass 2: boundary-aware longest prefix match
  let bestId = '';
  let bestLen = -1;
  for (const rep of reports) {
    for (const prefix of rep.classPrefixes || []) {
      const p = normalizeClassName(prefix);
      if (!p) continue;
      if (matchesClassPrefix(norm, p)) {
        const specificity = compactClassCode(p).length;
        if (specificity > bestLen) {
          bestLen = specificity;
          bestId = rep.id;
        }
      }
    }
  }

  return bestId;
}

/**
 * Recompute targetReportId for all sessions whenever target report prefixes change.
 */
export function rerouteSessionsToTargetReports(
  sessions: StationSessionRecord[],
  reports: TargetReportConfig[]
): StationSessionRecord[] {
  return sessions.map((s) => {
    const nextTarget = inferTargetReportId(s.className, reports);
    return nextTarget === s.targetReportId ? s : { ...s, targetReportId: nextTarget };
  });
}

/**
 * Given a date in dd/mm/yyyy format, return scheduled classes from TKB for that weekday
 * that do NOT yet have a matching session in existingSessions.
 * Only includes classes that strictly match one of the configured Target Reports (never dumps into wrong reports).
 */
export function buildScheduledPlaceholderSessionsForDate(
  dateDDMMYYYY: string,
  reports: TargetReportConfig[],
  existingSessions: StationSessionRecord[]
): StationSessionRecord[] {
  const m = dateDDMMYYYY.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) return [];
  const day = Number(m[1]);
  const month = Number(m[2]);
  const year = Number(m[3]);
  const dt = new Date(year, month - 1, day);
  if (Number.isNaN(dt.getTime())) return [];

  const jsDay = dt.getDay(); // 0=Sun, 1=Mon..6=Sat
  if (jsDay === 0) return [];
  const thuTrongTuan = jsDay + 1; // Mon=2..Sat=7

  const mapper = createClassMapper(DEFAULT_CLASS_MAPPINGS);
  const existingKeys = new Set(
    existingSessions
      .filter((s) => s.date === dateDDMMYYYY)
      .map((s) => normalizeClassName(s.className))
  );

  const tkb = buildDefaultTkb().filter((t) => t.thutrongtuan === thuTrongTuan);
  const seenClasses = new Set<string>();
  const placeholders: StationSessionRecord[] = [];

  for (const entry of tkb) {
    const reportClass = mapper.toReportName(entry.lopday);
    const normCls = normalizeClassName(reportClass);
    if (seenClasses.has(normCls) || existingKeys.has(normCls)) continue;
    seenClasses.add(normCls);

    const targetReportId = inferTargetReportId(reportClass, reports);
    if (!targetReportId) continue;

    const emailPrefix = entry.emailgvbaogiang.split('@')[0] || '';
    const teacherName = emailPrefix
      ? emailPrefix.charAt(0).toUpperCase() + emailPrefix.slice(1)
      : '';

    placeholders.push({
      id: `scheduled_${normCls}_${dateDDMMYYYY.replace(/\//g, '')}`,
      sourceSheetId: '',
      sourceSheetUrl: '',
      teacherName,
      className: reportClass,
      date: dateDDMMYYYY,
      targetReportId,
      origMaterial: '',
      origTeachingNotes: '',
      origHomework: '',
      origComment: '',
      origNotes: '',
      aiMaterial: '',
      aiTeachingNotes: '',
      aiHomework: '',
      aiComment: '',
      aiNotes: '',
      finalMaterial: '',
      finalTeachingNotes: '',
      finalHomework: '',
      finalComment: '',
      finalNotes: '',
      matchedStudents: [],
      ambiguousNames: [],
      isAbsent: false,
      needsReview: false,
      reviewNote: '',
      status: 'pending',
    });
  }

  return placeholders;
}

/**
 * Sample demo sessions (explicitly loaded only when user clicks "Nạp dữ liệu mẫu" to preview).
 * Uses neutral example names and demo_ IDs that auto-purge as soon as real Google Sheets are synced.
 */
export function buildDemoStationSessions(): StationSessionRecord[] {
  return [
    {
      id: 'demo_2212_6a1',
      sourceSheetId: 'demo_gv_01',
      sourceSheetUrl: '',
      teacherName: 'Ms. Sarah',
      className: '6A1',
      date: '22/12/2026',
      weekNumber: 17,
      sourceTabName: 'Tuần 17',
      targetReportId: 'bc_01',
      origMaterial: 'Global Success 6 - Unit 4',
      origTeachingNotes: 'Unit 4: My Neighbourhood — Practice asking for and giving directions; pair roleplay.',
      origHomework: 'Workbook p.28 (Ex 1, 2) and learn 8 new direction phrases.',
      origComment: 'Khang and Bao Chau participated actively in roleplay. Minh was a bit quiet today and needs to speak louder.',
      origNotes: '',
      aiMaterial: 'Global Success 6 - Unit 4',
      aiTeachingNotes: 'Unit 4: My Neighbourhood — Luyện hỏi và chỉ đường; thực hành đóng vai theo cặp.',
      aiHomework: 'Làm sách bài tập trang 28 (Bài 1, 2) và học thuộc 8 cụm từ chỉ đường mới.',
      aiComment: 'Khang và Bảo Châu tích cực tham gia đóng vai. Minh hôm nay hơi trầm và con cần phát biểu to rõ hơn.',
      aiNotes: '',
      finalMaterial: 'Global Success 6 - Unit 4',
      finalTeachingNotes: 'Unit 4: My Neighbourhood — Luyện hỏi và chỉ đường; thực hành đóng vai theo cặp.',
      finalHomework: 'Làm sách bài tập trang 28 (Bài 1, 2) và học thuộc 8 cụm từ chỉ đường mới.',
      finalComment: 'Khang và Bảo Châu tích cực tham gia đóng vai. Minh hôm nay hơi trầm và con cần phát biểu to rõ hơn.',
      finalNotes: '',
      matchedStudents: [],
      ambiguousNames: [],
      isAbsent: false,
      needsReview: false,
      reviewNote: '',
      status: 'suggested',
    },
    {
      id: 'demo_2212_9oea1',
      sourceSheetId: 'demo_gv_02',
      sourceSheetUrl: '',
      teacherName: 'Mr. David',
      className: '9OEA_1',
      date: '22/12/2026',
      weekNumber: 17,
      sourceTabName: 'Tuần 17',
      targetReportId: 'bc_02',
      origMaterial: 'IELTS Mindset 1 - Unit 5',
      origTeachingNotes: 'Reading: Matching Headings & True/False/Not Given strategies; timed passage practice.',
      origHomework: 'Complete Reading Passage 2 on pp. 62-63 and underline keywords.',
      origComment: 'Ha Linh showed strong skimming skills. Hoang Nam completed all questions accurately ahead of time.',
      origNotes: '',
      aiMaterial: '',
      aiTeachingNotes: '',
      aiHomework: '',
      aiComment: '',
      aiNotes: '',
      finalMaterial: '',
      finalTeachingNotes: '',
      finalHomework: '',
      finalComment: '',
      finalNotes: '',
      matchedStudents: [],
      ambiguousNames: [],
      isAbsent: false,
      needsReview: false,
      reviewNote: '',
      status: 'pending',
    },
    {
      id: 'demo_2212_a1',
      sourceSheetId: 'demo_gv_03',
      sourceSheetUrl: '',
      teacherName: 'Ms. Hannah',
      className: 'A1',
      date: '22/12/2026',
      weekNumber: 17,
      sourceTabName: 'Tuần 17',
      targetReportId: 'bc_02',
      origMaterial: 'Solutions Pre-Intermediate - Unit 3',
      origTeachingNotes: 'Speaking: Describing films & TV programmes; Pronunciation of -ed endings.',
      origHomework: 'Prepare a 1-minute review of your favourite movie.',
      origComment: 'Khanh An and Quang Huy delivered confident short talks with clear pronunciation.',
      origNotes: '',
      aiMaterial: 'Solutions Pre-Intermediate - Unit 3',
      aiTeachingNotes: 'Kỹ năng Nói: Miêu tả phim và chương trình truyền hình; Luyện phát âm đuôi -ed.',
      aiHomework: 'Chuẩn bị bài giới thiệu ngắn khoảng 1 phút về bộ phim yêu thích.',
      aiComment: 'Khánh An và Quang Huy thuyết trình ngắn tự tin, phát âm rõ ràng.',
      aiNotes: '',
      finalMaterial: 'Solutions Pre-Intermediate - Unit 3',
      finalTeachingNotes: 'Kỹ năng Nói: Miêu tả phim và chương trình truyền hình; Luyện phát âm đuôi -ed.',
      finalHomework: 'Chuẩn bị bài giới thiệu ngắn khoảng 1 phút về bộ phim yêu thích.',
      finalComment: 'Khánh An và Quang Huy thuyết trình ngắn tự tin, phát âm rõ ràng.',
      finalNotes: '',
      matchedStudents: [],
      ambiguousNames: [],
      isAbsent: false,
      needsReview: false,
      reviewNote: '',
      status: 'approved',
      reviewedAt: '2026-12-22T09:15:00.000Z',
    },
    {
      id: 'demo_2212_10a3',
      sourceSheetId: 'demo_gv_02',
      sourceSheetUrl: '',
      teacherName: 'Mr. David',
      className: '10A3',
      date: '22/12/2026',
      weekNumber: 17,
      sourceTabName: 'Tuần 17',
      targetReportId: 'bc_03',
      origMaterial: 'Global Success 10',
      origTeachingNotes: 'No class today due to school mid-term exam schedule.',
      origHomework: '',
      origComment: 'Class cancelled per school exam timetable.',
      origNotes: '',
      aiMaterial: 'Global Success 10',
      aiTeachingNotes: 'Lớp nghỉ do trùng lịch kiểm tra giữa kỳ của trường.',
      aiHomework: '',
      aiComment: 'Hủy tiết theo lịch kiểm tra chung của nhà trường.',
      aiNotes: '',
      finalMaterial: 'Global Success 10',
      finalTeachingNotes: 'Lớp nghỉ do trùng lịch kiểm tra giữa kỳ của trường.',
      finalHomework: '',
      finalComment: 'Hủy tiết theo lịch kiểm tra chung của nhà trường.',
      finalNotes: '',
      matchedStudents: [],
      ambiguousNames: [],
      isAbsent: true,
      needsReview: true,
      reviewNote: 'Phát hiện buổi nghỉ cả lớp (trùng lịch kiểm tra).',
      status: 'suggested',
    },
    {
      id: 'demo_2212_d2',
      sourceSheetId: 'demo_gv_04',
      sourceSheetUrl: '',
      teacherName: 'Mr. Alex',
      className: 'D2',
      date: '22/12/2026',
      weekNumber: 17,
      sourceTabName: 'Tuần 17',
      targetReportId: 'bc_04',
      origMaterial: 'IELTS Mindset 2 - Unit 4',
      origTeachingNotes: 'Writing Task 2: Opinion Essays — Crafting clear thesis statements and topic sentences.',
      origHomework: 'Write 2 body paragraphs for the technology prompt (min. 150 words).',
      origComment: 'Minh Quan and Ngoc Diep structured their arguments logically; encourage Ngoc Diep to vary linking devices.',
      origNotes: 'Follow-up essay check on Friday.',
      aiMaterial: '',
      aiTeachingNotes: '',
      aiHomework: '',
      aiComment: '',
      aiNotes: '',
      finalMaterial: '',
      finalTeachingNotes: '',
      finalHomework: '',
      finalComment: '',
      finalNotes: '',
      matchedStudents: [],
      ambiguousNames: [],
      isAbsent: false,
      needsReview: false,
      reviewNote: '',
      status: 'pending',
    },
  ];
}

export function createDefaultStationState(): StationState {
  return {
    version: 3,
    rosterSheetUrl: '',
    classProfileSheetUrl: '',
    preferSemesterProfile: true,
    teacherInputs: buildDefaultTeacherInputs(),
    targetReports: buildDefaultTargetReports(),
    classProfiles: [],
    roster: buildDefaultRoster(),
    translationRules: [],
    sessions: [],
  };
}

/**
 * Smart merge between a class's fixed Semester Textbook (ClassSemesterProfile.material)
 * and the raw material text pulled from a teacher's daily/weekly sheet:
 * - If sheet cell is empty -> use semester textbook automatically.
 * - If sheet cell only specifies a Unit/Lesson/Page (e.g. "Unit 4", "U5 Lesson 2") -> combine "Textbook - Unit 4".
 * - If sheet cell already starts with / contains semester textbook -> keep sheet cell as-is.
 * - If preferSemesterProfile is true and sheet wrote an unstandardized book title -> use semester textbook.
 */
export function mergeMaterialWithSemesterProfile(
  sheetMaterial: string,
  profileMaterial?: string,
  preferSemesterProfile = true
): string {
  const rawSheet = (sheetMaterial || '').trim();
  const fixedBook = (profileMaterial || '').trim();
  if (!fixedBook) return rawSheet;
  if (!rawSheet) return fixedBook;

  const normSheet = removeDiacritics(rawSheet).toLowerCase();
  const normBook = removeDiacritics(fixedBook).toLowerCase();

  // Already includes the semester textbook name
  if (normSheet.includes(normBook)) return rawSheet;

  // Sheet only wrote a Unit / Lesson / Chapter / Page tag -> prepend the fixed semester textbook
  if (/^(?:unit|u|lesson|l|chapter|ch|module|review|test|page|p\.?|trang|bai)\s*[\d\w]/i.test(normSheet)) {
    return `${fixedBook} - ${rawSheet}`;
  }

  if (preferSemesterProfile) {
    // Preserve trailing Unit/Lesson tag if present in rawSheet (e.g. "GS6 - Unit 5" -> "Global Success 6 - Unit 5")
    const unitMatch = rawSheet.match(/(?:Unit|Lesson|Module|Chapter|Review)\s*[\dA-Za-z][^|]*/i);
    if (unitMatch) {
      return `${fixedBook} - ${unitMatch[0].trim()}`;
    }
    return fixedBook;
  }

  return rawSheet;
}

/**
 * Parse 1-time Semester Master Data (Lớp | Giáo viên | Giáo trình / Sách) from a 2D sheet matrix.
 */
export function parseClassProfilesRows(rows: string[][]): ClassSemesterProfile[] {
  if (!rows.length) return [];
  let classCol = 0;
  let teacherCol = 1;
  let materialCol = 2;
  let startRow = 0;

  for (let r = 0; r < Math.min(8, rows.length); r++) {
    const row = rows[r] ?? [];
    const normRow = row.map((c) => removeDiacritics(String(c ?? '')).toLowerCase().trim());
    const joined = normRow.join(' ');
    if (
      (joined.includes('lop') || joined.includes('class')) &&
      (joined.includes('giao vien') ||
        joined.includes('teacher') ||
        joined.includes('gv') ||
        joined.includes('giao trinh') ||
        joined.includes('sach') ||
        joined.includes('material') ||
        joined.includes('book'))
    ) {
      let foundClass = -1;
      let foundTeacher = -1;
      let foundMaterial = -1;
      normRow.forEach((cell, idx) => {
        if (!cell) return;
        if (foundClass === -1 && (cell.includes('lop') || cell.includes('class'))) {
          foundClass = idx;
        } else if (
          foundTeacher === -1 &&
          (cell.includes('giao vien') || cell.includes('teacher') || /\bgv\b/.test(cell))
        ) {
          foundTeacher = idx;
        } else if (
          foundMaterial === -1 &&
          (cell.includes('giao trinh') ||
            cell.includes('material') ||
            cell.includes('textbook') ||
            cell.includes('coursebook') ||
            cell.includes('curriculum') ||
            /\bbooks?\b/.test(cell) ||
            /\bsach\b/.test(cell))
        ) {
          foundMaterial = idx;
        }
      });
      if (foundClass >= 0) classCol = foundClass;
      if (foundTeacher >= 0) teacherCol = foundTeacher;
      if (foundMaterial >= 0) materialCol = foundMaterial;
      startRow = r + 1;
      break;
    }
  }

  const byClass = new Map<string, ClassSemesterProfile>();
  for (let r = startRow; r < rows.length; r++) {
    const row = rows[r] ?? [];
    const cls = normalizeClassName(row[classCol] ?? '');
    if (!cls) continue;
    const teacherName = teacherCol >= 0 ? cleanTextForSharePoint(row[teacherCol] ?? '') : '';
    const material = materialCol >= 0 ? cleanTextForSharePoint(row[materialCol] ?? '') : '';
    if (!teacherName && !material) continue;

    const existing = byClass.get(cls);
    byClass.set(cls, {
      id: `cls_${cls.replace(/[^a-zA-Z0-9_-]+/g, '_')}`,
      className: cls,
      teacherName: teacherName || existing?.teacherName || '',
      material: material || existing?.material || '',
    });
  }

  return Array.from(byClass.values()).sort((a, b) =>
    a.className.localeCompare(b.className, 'vi', { numeric: true })
  );
}

/**
 * Strip trailing "- Unit 4 / Lesson 2" suffixes to learn the base textbook title for a class across the semester.
 */
function extractBaseTextbookName(rawMaterial: string): string {
  const cleaned = cleanTextForSharePoint(rawMaterial);
  if (!cleaned) return '';
  // If string starts directly with "Unit ..." / "Lesson ...", it's not a textbook title
  if (/^(?:unit|lesson|page|trang|bai)\s*\d/i.test(removeDiacritics(cleaned))) return '';
  return cleaned
    .replace(/\s*[-–—|:]\s*(?:unit|u|lesson|chapter|module|page|p\.?|trang)\b.*$/i, '')
    .trim();
}

/**
 * Auto-learn 1-time Semester Master Data (Lớp -> Giáo viên & Giáo trình) from currently synced sessions,
 * merging with any existing user-edited profiles without overwriting explicit existing entries.
 */
export function extractClassProfilesFromSessions(
  sessions: StationSessionRecord[],
  existingProfiles: ClassSemesterProfile[]
): ClassSemesterProfile[] {
  const existingMap = new Map<string, ClassSemesterProfile>();
  for (const p of existingProfiles) {
    const key = normalizeClassName(p.className);
    if (key) existingMap.set(key, p);
  }

  const teacherVotes = new Map<string, Map<string, number>>();
  const materialVotes = new Map<string, Map<string, number>>();

  for (const s of sessions) {
    const cls = normalizeClassName(s.className);
    if (!cls) continue;
    if (s.teacherName.trim() && !isPlaceholderTeacherName(s.teacherName)) {
      const m = teacherVotes.get(cls) ?? new Map<string, number>();
      const t = s.teacherName.trim();
      m.set(t, (m.get(t) ?? 0) + 1);
      teacherVotes.set(cls, m);
    }
    const baseBook = extractBaseTextbookName(s.finalMaterial || s.origMaterial);
    if (baseBook) {
      const m = materialVotes.get(cls) ?? new Map<string, number>();
      m.set(baseBook, (m.get(baseBook) ?? 0) + 1);
      materialVotes.set(cls, m);
    }
  }

  const pickTop = (m?: Map<string, number>): string => {
    if (!m || m.size === 0) return '';
    return Array.from(m.entries()).sort((a, b) => b[1] - a[1])[0][0];
  };

  const allClasses = new Set<string>([
    ...existingMap.keys(),
    ...teacherVotes.keys(),
    ...materialVotes.keys(),
  ]);

  const merged: ClassSemesterProfile[] = [];
  for (const cls of allClasses) {
    const prev = existingMap.get(cls);
    const teacherName = prev?.teacherName?.trim() || pickTop(teacherVotes.get(cls));
    const material = prev?.material?.trim() || pickTop(materialVotes.get(cls));
    if (!teacherName && !material) continue;
    merged.push({
      id: prev?.id || `cls_${cls.replace(/[^a-zA-Z0-9_-]+/g, '_')}`,
      className: cls,
      teacherName,
      material,
      ...(prev?.targetReportId ? { targetReportId: prev.targetReportId } : {}),
    });
  }

  return merged.sort((a, b) => a.className.localeCompare(b.className, 'vi', { numeric: true }));
}

export function loadStationState(): StationState {
  try {
    const raw = localStorage.getItem(STATION_STORAGE_KEY);
    if (!raw) return createDefaultStationState();
    const parsed = JSON.parse(raw) as StationState;
    if (!parsed || !Array.isArray(parsed.targetReports) || !Array.isArray(parsed.teacherInputs)) {
      return createDefaultStationState();
    }
    // Migrate legacy v2 state: remove old hardcoded unconfigured fake teacher names (Gavin/Jordan/...) if no URL was attached
    const LEGACY_FAKE_NAMES = new Set([
      'Gavin',
      'Jordan',
      'Marcel',
      'Robert',
      'Ham',
      'Jason',
      'Thomas',
      'Michael',
    ]);
    const hasAnyRealSheetUrl = parsed.teacherInputs.some((t) => Boolean(t.sheetUrl?.trim()));
    const migratedTeachers = parsed.teacherInputs.map((t) => {
      if (!t.sheetUrl?.trim() && (LEGACY_FAKE_NAMES.has(t.teacherName) || isPlaceholderTeacherName(t.teacherName))) {
        return { ...t, teacherName: '' };
      }
      return t;
    });

    const rawSessions = Array.isArray(parsed.sessions) ? parsed.sessions : [];
    // If real sheets are configured, never keep stale legacy demo_ sessions mixed in
    const cleanedSessions = (
      hasAnyRealSheetUrl ? rawSessions.filter((s) => !s.id.startsWith('demo_')) : rawSessions
    ).map((s) => ({
      ...s,
      aiComment: s.aiComment ? normalizeStudentPronounsVi(s.aiComment) : s.aiComment,
      finalComment: s.finalComment ? normalizeStudentPronounsVi(s.finalComment) : s.finalComment,
    }));

    return {
      ...parsed,
      version: 3,
      classProfileSheetUrl: parsed.classProfileSheetUrl ?? '',
      preferSemesterProfile: parsed.preferSemesterProfile ?? true,
      classProfiles: Array.isArray(parsed.classProfiles) ? parsed.classProfiles : [],
      translationRules: Array.isArray(parsed.translationRules) ? parsed.translationRules : [],
      teacherInputs: migratedTeachers,
      targetReports: parsed.targetReports.map((r) => ({
        ...r,
        columns: ensureReviewHelperColumns(r.columns || DEFAULT_VERTICAL_COLS),
      })),
      sessions: cleanedSessions,
    };
  } catch {
    return createDefaultStationState();
  }
}

/** Returns false when the browser could not store the state (storage full or blocked). */
export function saveStationState(state: StationState): boolean {
  try {
    localStorage.setItem(STATION_STORAGE_KEY, JSON.stringify(state));
    return true;
  } catch {
    return false;
  }
}

function getFieldValue(session: StationSessionRecord, field: TargetReportColumnKey): string {
  switch (field) {
    case 'className':
      return session.className;
    case 'date':
      return session.date;
    case 'material':
      return session.finalMaterial || session.origMaterial;
    case 'teachingNotes':
      return session.finalTeachingNotes || session.origTeachingNotes;
    case 'homework':
      return session.finalHomework || session.origHomework;
    case 'comment':
      // Never export the untranslated English comment; the screen shows this cell as empty too
      return session.finalComment;
    case 'origComment':
      return session.origComment;
    case 'aiComment':
      return session.aiComment;
    case 'notes':
      return session.finalNotes || session.origNotes;
    case 'teacherName':
      return session.teacherName;
    case 'empty':
    default:
      return '';
  }
}

/**
 * A class can have two lessons on the same day, so class + date + teacher is not unique.
 * The 2nd, 3rd... lesson of a day is marked by a "_p2", "_p3" suffix on the session id.
 */
export function sessionMergeKey(
  className: string,
  date: string,
  teacherId: string,
  occurrence: number
): string {
  return `${className}|${date}|${teacherId}|${occurrence}`;
}

export function sessionOccurrence(sessionId: string): number {
  const m = sessionId.match(/_p(\d+)$/);
  return m ? Number(m[1]) : 1;
}

/** Returns a counter giving 1, 2, 3... for repeated class + date pairs within one sheet. */
export function createOccurrenceCounter(): (className: string, date: string) => number {
  const seen = new Map<string, number>();
  return (className, date) => {
    const n = (seen.get(`${className}|${date}`) ?? 0) + 1;
    seen.set(`${className}|${date}`, n);
    return n;
  };
}

/** Translations of the previous source text: cleared when the teacher changes the source. */
export const CLEARED_TRANSLATION = {
  aiMaterial: '',
  aiTeachingNotes: '',
  aiHomework: '',
  aiComment: '',
  aiNotes: '',
  finalMaterial: '',
  finalTeachingNotes: '',
  finalHomework: '',
  finalComment: '',
  finalNotes: '',
} as const;

/**
 * Generate an exact 2D matrix matching a Target Report's visible columns in exact user-arranged order.
 * Automatically excludes helper review columns (origComment, aiComment) so pasting into Google Sheet
 * lands strictly on the real report columns.
 */
export function buildTargetReportMatrix(
  report: TargetReportConfig,
  sessions: StationSessionRecord[],
  includeHeader: boolean
): string[][] {
  if (report.layout === 'horizontal') {
    const rawRows = report.horizontalRows.length > 0 ? report.horizontalRows : DEFAULT_HORIZONTAL_ROWS;
    const visibleRows = rawRows.filter((r) => !r.hidden && !NON_EXPORT_COLUMN_FIELDS.has(r.field));
    const activeRows = visibleRows.length > 0 ? visibleRows : rawRows;
    const headerRow = [
      report.horizontalHeaderLabel || 'Lớp/Ngày học',
      ...sessions.map((s) => `${s.className}/${s.date}`),
    ];
    const dataRows = activeRows.map((rowDef) => [
      rowDef.header,
      ...sessions.map((s) => cleanTextForSharePoint(getFieldValue(s, rowDef.field))),
    ]);
    return includeHeader ? [headerRow, ...dataRows] : dataRows;
  }

  // Vertical layout — respect exact column order, hidden flags, and exclude helper columns
  const rawCols = report.columns.length > 0 ? report.columns : DEFAULT_VERTICAL_COLS;
  const exportableCols = rawCols.filter(
    (c) => !c.hidden && !NON_EXPORT_COLUMN_FIELDS.has(c.field)
  );
  const activeCols =
    exportableCols.length > 0
      ? exportableCols
      : rawCols.filter((c) => !NON_EXPORT_COLUMN_FIELDS.has(c.field));
  const headerRow = activeCols.map((c) => c.header);
  const dataRows = sessions.map((s) =>
    activeCols.map((c) => cleanTextForSharePoint(getFieldValue(s, c.field)))
  );
  return includeHeader ? [headerRow, ...dataRows] : dataRows;
}

export function matrixToTsv(matrix: string[][]): string {
  return matrix
    .map((row) => row.map((cell) => cleanTextForSharePoint(cell).replace(/\t/g, ' ')).join('\t'))
    .join('\n');
}

export function exportTargetReportExcel(
  report: TargetReportConfig,
  matrix: string[][],
  dateLabel: string
): void {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(matrix);
  const safeSheet = (report.detectedSheetName || report.code)
    .replace(/[\\/?*[\]:]/g, '_')
    .slice(0, 31);
  XLSX.utils.book_append_sheet(wb, ws, safeSheet || 'BaoCao');
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const blob = new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `OEA_${report.code.replace(/\s+/g, '')}_${dateLabel.replace(/\//g, '-')}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/**
 * Parse student roster rows from a 2D sheet matrix (header optional: Lop | Ho va ten | Ten goi khac).
 */
export function parseRosterRows(rows: string[][]): StudentRosterEntry[] {
  if (!rows.length) return [];
  const entries: StudentRosterEntry[] = [];
  let classCol = 0;
  let nameCol = 1;
  let aliasCol = 2;
  let startRow = 0;

  for (let r = 0; r < Math.min(5, rows.length); r++) {
    const joined = rows[r].map((c) => removeDiacritics(c).toLowerCase()).join(' ');
    if (
      (joined.includes('lop') || joined.includes('class')) &&
      (joined.includes('ten') || joined.includes('name'))
    ) {
      rows[r].forEach((cell, idx) => {
        const t = removeDiacritics(cell).toLowerCase();
        if (t.includes('lop') || t.includes('class')) classCol = idx;
        else if (
          t.includes('nickname') ||
          t.includes('goi') ||
          t.includes('khac') ||
          t.includes('alias')
        ) {
          aliasCol = idx;
        } else if (t.includes('ten') || t.includes('name') || t.includes('hoc sinh')) {
          nameCol = idx;
        }
      });
      startRow = r + 1;
      break;
    }
  }

  for (let r = startRow; r < rows.length; r++) {
    const row = rows[r] ?? [];
    const cls = normalizeClassName(row[classCol] ?? '');
    const fullName = cleanTextForSharePoint(row[nameCol] ?? '');
    if (!cls || !fullName) continue;
    const rawAlias = cleanTextForSharePoint(row[aliasCol] ?? '');
    const aliases = rawAlias
      ? rawAlias
          .split(/[,;/|]+/)
          .map((s) => s.trim())
          .filter(Boolean)
      : [];
    entries.push({
      id: `st_${r}_${cls}_${fullName.slice(0, 8)}`,
      className: cls,
      fullName,
      aliases,
    });
  }
  return entries;
}
