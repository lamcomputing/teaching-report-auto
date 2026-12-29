import * as XLSX from 'xlsx';
import {
  EbmParseSummary,
  EbmRawRow,
  LayoutKind,
  ParsedReportRecord,
  ReportSourceKey,
} from '../types';
import {
  buildLookupKey,
  cleanTextForSharePoint,
  detectWeekTabName,
  isNtContinuationRow,
  normalizeClassName,
  normalizeDateDDMMYYYY,
  removeDiacritics,
} from './normalizers';

export type CellMatrix = unknown[][];

function normCell(v: unknown): string {
  return removeDiacritics(cleanTextForSharePoint(v)).toLowerCase();
}

/**
 * Expand merged cells in a SheetJS worksheet into a 2D array matrix so every
 * merged cell carries its top-left anchor value (or lets vertical fill-down handle it).
 */
export function sheetToMatrixWithMerges(ws: XLSX.WorkSheet): CellMatrix {
  const matrix: CellMatrix = XLSX.utils.sheet_to_json(ws, {
    header: 1,
    raw: true,
    defval: '',
    blankrows: true,
  });

  const merges = ws['!merges'] ?? [];
  for (const merge of merges) {
    const val = matrix[merge.s.r]?.[merge.s.c] ?? '';
    for (let r = merge.s.r; r <= merge.e.r; r++) {
      if (!matrix[r]) matrix[r] = [];
      for (let c = merge.s.c; c <= merge.e.c; c++) {
        if (matrix[r][c] === undefined || matrix[r][c] === '') {
          matrix[r][c] = val;
        }
      }
    }
  }

  return matrix;
}

export interface DetectedColumnIndices {
  classCol: number;
  dateCol: number;
  materialCol: number;
  contentCol: number;
  homeworkCol: number;
  commentCol: number;
  noteCol: number;
  teacherCol: number;
  headerRowSpan: number; // 1 for single-row header, 2 for stacked bilingual header
  mappedHeaders: Record<string, string>;
}

/**
 * Check if a normalized string looks like a plausible OEA / school class code
 * (e.g. 1A1, 5E2, 6A1, 9OEA_1, 10D2, 12A8, A1, D2, K1, G3).
 */
export function isPlausibleClassToken(norm: string): boolean {
  if (!norm || norm.length > 20) return false;
  if (
    /^(LOP|CLASS|GROUP|GRADE|STT|NO|NGAY|DATE|TONG|TOTAL|GHI|NOTE|NOTES|DAY|THU|WEEK|TUAN|SHEET|SUMMARY|TONGHOP|TEMPLATE|MAU|DEMO|INFO|ROSTER|DSHS|GV|TEACHER|UNIT|LESSON|PAGE|PART|TEST|TERM|SEM|REVIEW|HOMEWORK|BTVN|COMMENT|MATERIAL|BOOK|TEXTBOOK)$/i.test(
      norm
    )
  ) {
    return false;
  }
  // Reject non-class numbered markers (Week/Tuan, Unit, Lesson, Page, Part, Day, Test, Term, Sem, HK, Ex, Ch, Mod, Sec, Q, P, No, GV, Sheet, Years)
  if (
    /^(?:WEEK|TUAN|WK|W|T|UNIT|U|LESSON|L|PAGE|PG|P|PART|DAY|THU|TEST|TERM|SEM|HK|EX|CH|MOD|MODULE|SEC|ROW|COL|NO|ID|STT|GV|SHEET|SH|Q)\d{1,2}$/i.test(
      norm
    )
  ) {
    return false;
  }
  if (/^20\d{2}$/.test(norm)) return false;

  // Supports:
  // - Standard grade-first codes: 1A1, 5E2, 6A1, 9OEA_1, 10D2, 12A8, 1A, 5E
  // - Dotted primary codes: 1.1, 2.3, 5.2, 1.A1
  // - Letter-first OEA / Primary 6-period codes: A1, D2, B1, TA1, TA2, OEA1, OEA_1, PRI1, CAM1, STA1, MOV1, FLY1, KET1, PET1, TC1, CL1, EN1
  return /^(?:\d{1,2}(?:[A-Z][A-Z0-9_.-]*|\.\d{1,2}[A-Z0-9_-]*)|[A-Z]{1,4}[-_.]?\d{1,2}[A-Z0-9_.-]*)$/.test(
    norm
  );
}

/**
 * Check if a worksheet tab name itself represents a class code (e.g. "6A1", "9OEA_1", "10A3", "A1").
 */
export function isClassTabName(tabName: string): boolean {
  const norm = normalizeClassName(tabName);
  return isPlausibleClassToken(norm);
}

function isHeaderKeywordCell(txt: string): boolean {
  if (!txt) return false;
  return (
    txt.includes('lop') ||
    txt.includes('class') ||
    txt.includes('ngay') ||
    txt.includes('date') ||
    txt.includes('giao trinh') ||
    txt.includes('material') ||
    txt.includes('textbook') ||
    txt.includes('coursebook') ||
    txt.includes('sach') ||
    txt.includes('noi dung') ||
    txt.includes('teaching') ||
    txt.includes('lesson') ||
    txt.includes('bai hoc') ||
    txt.includes('btvn') ||
    txt.includes('homework') ||
    txt.includes('nhan xet') ||
    txt.includes('comment') ||
    txt.includes('feedback') ||
    txt.includes('ghi chu') ||
    txt.includes('giao vien') ||
    txt.includes('teacher')
  );
}

/**
 * Score how well a normalized header label matches a specific semantic role.
 * Negative guards prevent traps like "Class comment" stealing `classCol`,
 * "Unit / Lesson Content" stealing `materialCol`, or "Day of week" stealing `dateCol`.
 */
function scoreHeaderRole(
  txt: string,
  role: 'class' | 'date' | 'material' | 'content' | 'homework' | 'comment' | 'note' | 'teacher'
): number {
  if (!txt) return 0;

  switch (role) {
    case 'class': {
      // Negative guards: never hijack class comments, in-class activities, classwork, or class notes
      if (
        txt.includes('comment') ||
        txt.includes('nhan xet') ||
        txt.includes('feedback') ||
        txt.includes('activity') ||
        txt.includes('activities') ||
        txt.includes('hoat dong') ||
        txt.includes('classwork') ||
        txt.includes('in-class') ||
        txt.includes('in class') ||
        txt.includes('tren lop') ||
        txt.includes('si so') ||
        txt.includes('note') ||
        txt.includes('ghi chu')
      ) {
        return 0;
      }
      if (
        txt === 'lop' ||
        txt === 'ten lop' ||
        txt === 'class' ||
        txt === 'class name' ||
        txt === 'ten lop/class' ||
        txt === 'lop/class' ||
        txt === 'class/lop' ||
        txt === 'lop hoc'
      ) {
        return 100;
      }
      if (txt.includes('ten lop') || txt.includes('class name')) return 95;
      if (/\blop\b/.test(txt) || /\bclass\b/.test(txt)) return 85;
      if (txt === 'group' || txt === 'grade' || txt === 'nhom' || txt === 'khoi') return 60;
      return 0;
    }

    case 'date': {
      // Never hijack "Ngày ghi sổ" or "Updated date" if a real teaching date exists, or "Weekday / Thứ"
      if (txt.includes('thu trong tuan') || txt.includes('weekday') || txt.includes('day of week')) {
        return 0;
      }
      if (
        txt === 'ngay' ||
        txt === 'ngay hoc' ||
        txt === 'ngay day' ||
        txt === 'date' ||
        txt === 'date/ ngay hoc' ||
        txt === 'ngay hoc/ date' ||
        txt === 'teaching date' ||
        txt === 'lesson date'
      ) {
        return 100;
      }
      if (txt.includes('ngay hoc') || txt.includes('ngay day') || txt.includes('teaching date') || txt.includes('lesson date')) {
        return 95;
      }
      if (/\bdate\b/.test(txt) || /\bngay\b/.test(txt)) return 80;
      if (txt === 'day' || txt === 'ngay/thang') return 35;
      return 0;
    }

    case 'material': {
      // Negative guards: never hijack lesson content / teaching notes / homework / comments
      if (
        txt.includes('noi dung') ||
        txt.includes('teaching notes') ||
        txt.includes('lesson content') ||
        txt.includes('bai hoc') ||
        txt.includes('btvn') ||
        txt.includes('homework') ||
        txt.includes('nhan xet') ||
        txt.includes('comment')
      ) {
        return 0;
      }
      if (
        txt === 'giao trinh' ||
        txt === 'material' ||
        txt === 'materials' ||
        txt === 'material/ giao trinh' ||
        txt === 'giao trinh/ material' ||
        txt === 'textbook' ||
        txt === 'coursebook' ||
        txt === 'sach' ||
        txt === 'ten sach' ||
        txt === 'sach giao khoa' ||
        txt === 'curriculum'
      ) {
        return 100;
      }
      if (
        txt.includes('giao trinh') ||
        txt.includes('material') ||
        txt.includes('textbook') ||
        txt.includes('coursebook') ||
        txt.includes('curriculum') ||
        txt.includes('syllabus')
      ) {
        return 92;
      }
      if (/\bbook\b/.test(txt) || /\bbooks\b/.test(txt) || /\bsach\b/.test(txt) || txt.includes('tai lieu')) {
        return 82;
      }
      return 0;
    }

    case 'content': {
      if (txt.includes('btvn') || txt.includes('homework') || txt.includes('ve nha')) return 0;
      if (txt.includes('nhan xet') || txt.includes('comment') || txt.includes('feedback')) return 0;
      if (
        txt === 'noi dung bai hoc' ||
        txt === 'noi dung giang day' ||
        txt === 'noi dung' ||
        txt === 'teaching notes' ||
        txt === 'teaching notes/ noi dung giang day' ||
        txt === 'lesson content' ||
        txt === 'lesson' ||
        txt === 'bai hoc' ||
        txt === 'bai giang'
      ) {
        return 100;
      }
      if (
        txt.includes('noi dung bai hoc') ||
        txt.includes('noi dung giang day') ||
        txt.includes('teaching notes') ||
        txt.includes('lesson content') ||
        txt.includes('lesson notes') ||
        txt.includes('what we learned')
      ) {
        return 95;
      }
      if (
        txt.includes('noi dung') ||
        txt.includes('bai hoc') ||
        txt.includes('bai giang') ||
        txt.includes('teaching') ||
        txt.includes('lesson') ||
        txt.includes('unit') ||
        txt.includes('topic') ||
        txt.includes('chu de') ||
        txt.includes('kien thuc') ||
        txt.includes('content') ||
        txt.includes('objectives') ||
        txt.includes('activities') ||
        txt.includes('activity')
      ) {
        return 78;
      }
      return 0;
    }

    case 'homework': {
      if (
        txt === 'btvn' ||
        txt === 'homework' ||
        txt === 'hw' ||
        txt === 'homework/ btvn' ||
        txt === 'btvn/ homework' ||
        txt === 'bai tap ve nha'
      ) {
        return 100;
      }
      if (
        txt.includes('btvn') ||
        txt.includes('homework') ||
        txt.includes('home work') ||
        txt.includes('bai tap ve nha') ||
        /\bhw\b/.test(txt)
      ) {
        return 92;
      }
      if (txt.includes('bai tap') || txt.includes('assignment') || txt.includes('tu hoc')) {
        return 75;
      }
      return 0;
    }

    case 'comment': {
      if (
        txt === 'nhan xet' ||
        txt === 'nhan xet giao vien' ||
        txt === 'nhan xet cua gv' ||
        txt === 'nhan xet cua giao vien' ||
        txt === "teacher's comment" ||
        txt === 'teacher comment' ||
        txt === 'teachers comment' ||
        txt === 'comment' ||
        txt === 'comments' ||
        txt === "teacher's comment/ nhan xet giao vien"
      ) {
        return 100;
      }
      if (
        txt.includes('nhan xet') ||
        txt.includes('comment') ||
        txt.includes('feedback') ||
        txt.includes('danh gia') ||
        txt.includes('performance')
      ) {
        return 90;
      }
      if (txt.includes('remark')) return 75;
      return 0;
    }

    case 'note': {
      if (txt.includes('teaching') || txt.includes('lesson') || txt.includes('noi dung')) return 0;
      if (
        txt === 'ghi chu' ||
        txt === 'notes' ||
        txt === 'note' ||
        txt === 'notes/ ghi chu' ||
        txt === 'ghi chu/ notes' ||
        txt === 'other notes'
      ) {
        return 95;
      }
      if (txt.includes('ghi chu') || /\bnotes?\b/.test(txt)) return 75;
      return 0;
    }

    case 'teacher': {
      if (txt.includes('comment') || txt.includes('nhan xet') || txt.includes('feedback') || txt.includes('note')) {
        return 0;
      }
      if (
        txt === 'giao vien' ||
        txt === 'ten giao vien' ||
        txt === 'gv' ||
        txt === 'gvnn' ||
        txt === 'teacher' ||
        txt === 'teacher name' ||
        txt === 'foreign teacher'
      ) {
        return 100;
      }
      if (txt.includes('giao vien') || txt.includes('teacher') || /\bgv\b/.test(txt)) {
        return 85;
      }
      return 0;
    }
  }
}

/**
 * Inspect sample data rows under a candidate header to validate which column actually contains
 * valid dates or plausible class names (prevents "Day: Monday" from hijacking "Date: 22/12/2026").
 */
function sampleColumnDateRatio(matrix: CellMatrix, colIdx: number, dataStartRow: number): number {
  let nonEmpty = 0;
  let validDates = 0;
  const endRow = Math.min(matrix.length, dataStartRow + 15);
  for (let r = dataStartRow; r < endRow; r++) {
    const val = matrix[r]?.[colIdx];
    const str = cleanTextForSharePoint(val);
    if (!str) continue;
    nonEmpty++;
    if (normalizeDateDDMMYYYY(val)) validDates++;
  }
  return nonEmpty === 0 ? -1 : validDates / nonEmpty;
}

function sampleColumnClassRatio(matrix: CellMatrix, colIdx: number, dataStartRow: number): number {
  let nonEmpty = 0;
  let validClasses = 0;
  const endRow = Math.min(matrix.length, dataStartRow + 15);
  for (let r = dataStartRow; r < endRow; r++) {
    const str = cleanTextForSharePoint(matrix[r]?.[colIdx]);
    if (!str) continue;
    nonEmpty++;
    if (isPlausibleClassToken(normalizeClassName(str))) validClasses++;
  }
  return nonEmpty === 0 ? -1 : validClasses / nonEmpty;
}

/**
 * Conflict-free, score-based column detection for vertical weekly reports and teacher logs.
 * Also supports 2-row stacked bilingual headers (e.g., English on row R + Vietnamese on row R+1).
 */
export function detectVerticalColumns(
  matrix: CellMatrix,
  headerRowIndex: number
): DetectedColumnIndices {
  const row1 = matrix[headerRowIndex] ?? [];
  const row2 = matrix[headerRowIndex + 1] ?? [];

  // Check if row R+1 is a bilingual sub-header row (no valid dates, multiple header keywords)
  let headerRowSpan = 1;
  if (row2.length > 0) {
    const row2HasAnyDate = row2.some((c) => Boolean(normalizeDateDDMMYYYY(c)));
    const row2KeywordCount = row2.filter((c) => isHeaderKeywordCell(normCell(c))).length;
    if (!row2HasAnyDate && row2KeywordCount >= 2) {
      headerRowSpan = 2;
    }
  }

  const colCount = Math.max(row1.length, headerRowSpan === 2 ? row2.length : 0);
  const combinedNormHeaders: string[] = [];
  const combinedRawHeaders: string[] = [];
  for (let c = 0; c < colCount; c++) {
    const raw1 = cleanTextForSharePoint(row1[c]);
    const raw2 = headerRowSpan === 2 ? cleanTextForSharePoint(row2[c]) : '';
    const joinedRaw = raw1 && raw2 && raw1.toLowerCase() !== raw2.toLowerCase() ? `${raw1} / ${raw2}` : raw1 || raw2;
    combinedRawHeaders.push(joinedRaw);
    combinedNormHeaders.push(normCell(joinedRaw));
  }

  const dataStartRow = headerRowIndex + headerRowSpan;

  type RoleKey = 'class' | 'date' | 'material' | 'content' | 'homework' | 'comment' | 'note' | 'teacher';
  const roles: RoleKey[] = ['date', 'class', 'material', 'content', 'homework', 'comment', 'teacher', 'note'];

  interface Candidate {
    role: RoleKey;
    col: number;
    score: number;
  }

  const candidates: Candidate[] = [];
  for (let c = 0; c < colCount; c++) {
    const txt = combinedNormHeaders[c];
    if (!txt) continue;
    for (const role of roles) {
      let s = scoreHeaderRole(txt, role);
      if (s <= 0) continue;

      // Data-assisted boost/penalty for Date & Class columns
      if (role === 'date') {
        const ratio = sampleColumnDateRatio(matrix, c, dataStartRow);
        if (ratio >= 0.5) s += 40;
        else if (ratio === 0) s -= 60; // e.g., "Day" column with "Monday", "Tuesday" -> demote strongly!
      } else if (role === 'class') {
        const ratio = sampleColumnClassRatio(matrix, c, dataStartRow);
        if (ratio >= 0.5) s += 30;
        else if (ratio === 0 && s < 90) s -= 25;
      }

      if (s > 0) {
        candidates.push({ role, col: c, score: s });
      }
    }
  }

  // Greedy highest-score assignment so the best match ALWAYS wins each column & role (never first-column-wins!)
  candidates.sort((a, b) => b.score - a.score || a.col - b.col);

  const assignedCol = new Map<RoleKey, number>();
  const usedCols = new Set<number>();

  for (const cand of candidates) {
    if (assignedCol.has(cand.role) || usedCols.has(cand.col)) continue;
    assignedCol.set(cand.role, cand.col);
    usedCols.add(cand.col);
  }

  // Fallback: if no `content` column was found, check if an unused `note` column can serve as content?
  // Only if there is no content column AND a column literally named "Lesson Notes" wasn't matched.
  // Also if `date` wasn't found via header, scan unassigned columns for >= 60% valid date values!
  if (!assignedCol.has('date')) {
    for (let c = 0; c < colCount; c++) {
      if (usedCols.has(c)) continue;
      if (sampleColumnDateRatio(matrix, c, dataStartRow) >= 0.6) {
        assignedCol.set('date', c);
        usedCols.add(c);
        break;
      }
    }
  }

  const getCol = (r: RoleKey) => assignedCol.get(r) ?? -1;
  const mappedHeaders: Record<string, string> = {};
  for (const [role, colIdx] of assignedCol.entries()) {
    mappedHeaders[role] = combinedRawHeaders[colIdx] || `Cột ${colIdx + 1}`;
  }

  return {
    classCol: getCol('class'),
    dateCol: getCol('date'),
    materialCol: getCol('material'),
    contentCol: getCol('content'),
    homeworkCol: getCol('homework'),
    commentCol: getCol('comment'),
    noteCol: getCol('note'),
    teacherCol: getCol('teacher'),
    headerRowSpan,
    mappedHeaders,
  };
}

/**
 * Detect whether a weekly report sheet is horizontal or vertical strictly by content:
 * - Horizontal: within first 20 rows, contains a cell with "lop/ngay hoc" (accent-insensitive).
 * - Vertical: within first 35 rows, finds a header row with (class + date) OR (date + content/comment on a class-named tab).
 */
export function detectReportLayout(
  matrix: CellMatrix,
  sheetNameHint?: string
): {
  layout: LayoutKind;
  headerRowIndex: number;
} {
  // Check Horizontal first (first 20 rows)
  const hLimit = Math.min(20, matrix.length);
  for (let r = 0; r < hLimit; r++) {
    const row = matrix[r] ?? [];
    for (let c = 0; c < row.length; c++) {
      const txt = normCell(row[c]).replace(/\s+/g, '');
      if (txt.includes('lop/ngayhoc') || txt.includes('class/date')) {
        return { layout: 'horizontal', headerRowIndex: r };
      }
    }
  }

  // Check Vertical (first 35 rows): prefer rows with BOTH class & date, and highest total recognized columns
  const vLimit = Math.min(35, matrix.length);
  const tabIsClass = Boolean(sheetNameHint && isClassTabName(sheetNameHint));
  let bestRow = -1;
  let bestScore = 0;

  for (let r = 0; r < vLimit; r++) {
    const row = matrix[r] ?? [];
    let hasClass = false;
    let hasDate = false;
    let otherSignals = 0;

    for (let c = 0; c < row.length; c++) {
      const txt = normCell(row[c]);
      if (!txt) continue;
      if (scoreHeaderRole(txt, 'class') >= 60) hasClass = true;
      if (scoreHeaderRole(txt, 'date') >= 35) hasDate = true;
      if (
        scoreHeaderRole(txt, 'material') >= 75 ||
        scoreHeaderRole(txt, 'content') >= 75 ||
        scoreHeaderRole(txt, 'homework') >= 75 ||
        scoreHeaderRole(txt, 'comment') >= 75
      ) {
        otherSignals++;
      }
    }

    if (hasClass && hasDate) {
      const totalScore = 100 + otherSignals * 20;
      if (totalScore > bestScore) {
        bestScore = totalScore;
        bestRow = r;
      }
    } else if (tabIsClass && hasDate && otherSignals >= 1) {
      // Per-class tab (e.g. tab named "6A1") where Class column is omitted!
      const totalScore = 70 + otherSignals * 15;
      if (totalScore > bestScore) {
        bestScore = totalScore;
        bestRow = r;
      }
    }
  }

  if (bestRow >= 0) {
    return { layout: 'vertical', headerRowIndex: bestRow };
  }

  return { layout: 'unknown', headerRowIndex: -1 };
}

/**
 * Parse horizontal header cell like "A3/21/12/2026" or "9OEA_1/21/12/2026" or "A1(7A,8A)/22/12/2026".
 */
function parseHorizontalClassDateHeader(cell: unknown): { tenLopRaw: string; tenLopBaoCao: string; ngayHoc: string } | null {
  const raw = cleanTextForSharePoint(cell);
  if (!raw) return null;
  const match = raw.match(/^(.+?)\s*\/\s*(\d{1,2})\s*\/\s*(\d{1,2})\s*\/\s*(\d{4})$/);
  if (!match) return null;
  const tenLopRaw = match[1].trim();
  const tenLopBaoCao = normalizeClassName(tenLopRaw);
  const ngayHoc = normalizeDateDDMMYYYY(`${match[2]}/${match[3]}/${match[4]}`);
  if (!tenLopBaoCao || !ngayHoc) return null;
  return { tenLopRaw, tenLopBaoCao, ngayHoc };
}

/**
 * Parse horizontal weekly report matrix (e.g. THCS_6 horizontal layout).
 * Supports multiple horizontal blocks stacked vertically if a sheet has Monday..Friday blocks.
 */
export function parseHorizontalReportMatrix(
  matrix: CellMatrix,
  sourceKey: ReportSourceKey,
  sheetName: string
): ParsedReportRecord[] {
  const records: ParsedReportRecord[] = [];

  for (let r = 0; r < matrix.length; r++) {
    const row = matrix[r] ?? [];
    const headerColIdx = row.findIndex((cell) => {
      const txt = normCell(cell).replace(/\s+/g, '');
      return txt.includes('lop/ngayhoc') || txt.includes('class/date');
    });
    if (headerColIdx === -1) continue;

    // Identify subsequent label rows belonging to this block
    let materialRow = -1;
    let contentRow = -1;
    let homeworkRow = -1;
    let commentRow = -1;
    let noteRow = -1;
    let teacherRow = -1;

    for (let k = r + 1; k < Math.min(matrix.length, r + 12); k++) {
      const labelRow = matrix[k] ?? [];
      const firstNonEmpty = normCell(labelRow[headerColIdx] ?? labelRow[0] ?? labelRow[1] ?? '');
      // Stop if another header block begins
      if (firstNonEmpty.replace(/\s+/g, '').includes('lop/ngayhoc')) break;

      if (materialRow === -1 && scoreHeaderRole(firstNonEmpty, 'material') >= 75) {
        materialRow = k;
      } else if (contentRow === -1 && scoreHeaderRole(firstNonEmpty, 'content') >= 75) {
        contentRow = k;
      } else if (homeworkRow === -1 && scoreHeaderRole(firstNonEmpty, 'homework') >= 75) {
        homeworkRow = k;
      } else if (commentRow === -1 && scoreHeaderRole(firstNonEmpty, 'comment') >= 75) {
        commentRow = k;
      } else if (teacherRow === -1 && scoreHeaderRole(firstNonEmpty, 'teacher') >= 75) {
        teacherRow = k;
      } else if (noteRow === -1 && scoreHeaderRole(firstNonEmpty, 'note') >= 75) {
        noteRow = k;
      }
    }

    for (let c = headerColIdx + 1; c < row.length; c++) {
      const parsedHeader = parseHorizontalClassDateHeader(row[c]);
      if (!parsedHeader) continue;

      const giaoTrinh = materialRow >= 0 ? cleanTextForSharePoint(matrix[materialRow]?.[c]) : '';
      const noiDung = contentRow >= 0 ? cleanTextForSharePoint(matrix[contentRow]?.[c]) : '';
      const btvn = homeworkRow >= 0 ? cleanTextForSharePoint(matrix[homeworkRow]?.[c]) : '';
      const nhanXet = commentRow >= 0 ? cleanTextForSharePoint(matrix[commentRow]?.[c]) : '';
      const ghiChu = noteRow >= 0 ? cleanTextForSharePoint(matrix[noteRow]?.[c]) : '';
      const giaoVien = teacherRow >= 0 ? cleanTextForSharePoint(matrix[teacherRow]?.[c]) : '';

      // Skip completely empty column slots
      if (!giaoTrinh && !noiDung && !btvn && !nhanXet && !ghiChu) continue;

      records.push({
        sourceKey,
        sheetName,
        layout: 'horizontal',
        tenLopRaw: parsedHeader.tenLopRaw,
        tenLopBaoCao: parsedHeader.tenLopBaoCao,
        ngayHoc: parsedHeader.ngayHoc,
        lookupKey: buildLookupKey(parsedHeader.tenLopBaoCao, parsedHeader.ngayHoc),
        giaoTrinh,
        noiDung,
        btvn,
        nhanXet,
        ghiChu,
        ...(giaoVien ? { giaoVien } : {}),
      });
    }
  }

  return records;
}

const TEMPLATE_LABEL_RE =
  /^[•\-–\s]*(?:overall comments?|class performance|well-performing students?|students? needing improvement)\s*[:;]?\s*$/i;

/** Drop the unfilled labels of the teacher comment template ("• Well-Performing Student:" with no name). */
export function stripEmptyTemplateLabels(text: string): string {
  const parts = text.split(/\s*\|\s*|(?=•)/).map((p) => p.trim()).filter(Boolean);
  const kept = parts.filter((p) => !TEMPLATE_LABEL_RE.test(p));
  return kept.length === parts.length ? text : kept.join(' | ');
}

/**
 * Parse vertical weekly report matrix with:
 * - Score-based conflict-free column assignment (prevents Unit/Lesson hijacking Material, etc.)
 * - Automatic fill-down for merged/blank class cells, date-grouped daily logs, and per-class textbook
 * - Skipping repeated header rows, summary/total rows, and "nt" continuation rows
 * - Per-class tab fallback when a worksheet tab name is itself a class code (e.g. "6A1")
 */
export function parseVerticalReportMatrix(
  matrix: CellMatrix,
  sourceKey: ReportSourceKey,
  sheetName: string,
  headerRowIndex: number
): ParsedReportRecord[] {
  const cols = detectVerticalColumns(matrix, headerRowIndex);
  const {
    classCol,
    dateCol,
    materialCol,
    contentCol,
    homeworkCol,
    commentCol,
    noteCol,
    teacherCol,
    headerRowSpan,
  } = cols;

  const fallbackClassFromTab = classCol === -1 && isClassTabName(sheetName) ? sheetName.trim() : '';
  if ((classCol === -1 && !fallbackClassFromTab) || dateCol === -1) return [];

  const records: ParsedReportRecord[] = [];
  let lastClassRaw = fallbackClassFromTab;
  let lastDate = '';
  let lastMaterialForClass = '';
  let lastMaterialClassKey = '';

  for (let r = headerRowIndex + headerRowSpan; r < matrix.length; r++) {
    const row = matrix[r] ?? [];
    const rawClassCell = classCol >= 0 ? cleanTextForSharePoint(row[classCol]) : '';
    const rawDateCell = row[dateCol];
    const rawDateStr = cleanTextForSharePoint(rawDateCell);
    const rawMaterial = materialCol >= 0 ? cleanTextForSharePoint(row[materialCol]) : '';
    const noiDung = contentCol >= 0 ? cleanTextForSharePoint(row[contentCol]) : '';
    const btvn = homeworkCol >= 0 ? cleanTextForSharePoint(row[homeworkCol]) : '';
    const nhanXet =
      commentCol >= 0 ? stripEmptyTemplateLabels(cleanTextForSharePoint(row[commentCol])) : '';
    const ghiChu = noteCol >= 0 ? cleanTextForSharePoint(row[noteCol]) : '';
    const giaoVien = teacherCol >= 0 ? cleanTextForSharePoint(row[teacherCol]) : '';

    // Skip fully blank separator lines
    const hasPayload = Boolean(rawMaterial || noiDung || btvn || nhanXet || ghiChu);
    if (!rawClassCell && !rawDateStr && !hasPayload) continue;

    // Skip repeated header rows inside the sheet (e.g. Monday / Tuesday repeated headers)
    if (
      (rawClassCell && scoreHeaderRole(normCell(rawClassCell), 'class') >= 80) ||
      (rawDateStr && scoreHeaderRole(normCell(rawDateStr), 'date') >= 80)
    ) {
      continue;
    }

    // Skip summary/total rows
    const normClsRaw = normCell(rawClassCell);
    if (normClsRaw === 'tong' || normClsRaw === 'total' || normClsRaw.startsWith('tong cong')) {
      continue;
    }

    if (rawClassCell) {
      lastClassRaw = rawClassCell;
    }

    const parsedDate = normalizeDateDDMMYYYY(rawDateCell);
    let ngayHoc = parsedDate;
    if (parsedDate) {
      lastDate = parsedDate;
    } else if (!rawDateStr && rawClassCell && hasPayload && lastDate) {
      // Date-grouped daily sheet: date written on row 1 of the day, blank on subsequent classes that day
      ngayHoc = lastDate;
    }

    if (!ngayHoc || !lastClassRaw) continue;

    const tenLopBaoCao = normalizeClassName(lastClassRaw);
    if (!tenLopBaoCao || !isPlausibleClassToken(tenLopBaoCao)) continue;

    // Filter out "nt" continuation rows (empty BTVN & comment)
    if (isNtContinuationRow(noiDung, btvn, nhanXet)) continue;

    // Smart per-class material fill-down (never leaks across different classes)
    let giaoTrinh = rawMaterial;
    if (giaoTrinh) {
      lastMaterialForClass = giaoTrinh;
      lastMaterialClassKey = tenLopBaoCao;
    } else if (lastMaterialClassKey === tenLopBaoCao && lastMaterialForClass) {
      giaoTrinh = lastMaterialForClass;
    } else {
      lastMaterialForClass = '';
      lastMaterialClassKey = tenLopBaoCao;
    }

    // Skip rows not filled in yet: class, date and textbook are prefilled by the weekly template
    if (!noiDung && !btvn && !nhanXet && !ghiChu) continue;

    records.push({
      sourceKey,
      sheetName,
      layout: 'vertical',
      tenLopRaw: lastClassRaw,
      tenLopBaoCao,
      ngayHoc,
      lookupKey: buildLookupKey(tenLopBaoCao, ngayHoc),
      giaoTrinh,
      noiDung,
      btvn,
      nhanXet,
      ghiChu,
      ...(giaoVien ? { giaoVien } : {}),
    });
  }

  return records;
}

/**
 * Auto-detect layout and parse a weekly report matrix.
 */
export function parseWeeklyReportMatrix(
  matrix: CellMatrix,
  sourceKey: ReportSourceKey,
  sheetName: string
): { layout: LayoutKind; records: ParsedReportRecord[]; detectedColumns?: DetectedColumnIndices } {
  const { layout, headerRowIndex } = detectReportLayout(matrix, sheetName);
  if (layout === 'horizontal') {
    return {
      layout,
      records: parseHorizontalReportMatrix(matrix, sourceKey, sheetName),
    };
  }
  if (layout === 'vertical' && headerRowIndex >= 0) {
    const detectedColumns = detectVerticalColumns(matrix, headerRowIndex);
    return {
      layout,
      records: parseVerticalReportMatrix(matrix, sourceKey, sheetName, headerRowIndex),
      detectedColumns,
    };
  }
  return { layout: 'unknown', records: [] };
}

/**
 * Extract all unique normalized class names listed in a report sheet (works even on empty template rows without dates!).
 */
export function extractClassesFromMatrix(matrix: CellMatrix, sheetNameHint?: string): string[] {
  const found = new Set<string>();
  const { layout, headerRowIndex } = detectReportLayout(matrix, sheetNameHint);

  if (layout === 'horizontal') {
    for (let r = 0; r < matrix.length; r++) {
      const row = matrix[r] ?? [];
      const hIdx = row.findIndex((cell) => {
        const txt = normCell(cell).replace(/\s+/g, '');
        return txt.includes('lop/ngayhoc') || txt.includes('class/date');
      });
      if (hIdx === -1) continue;
      for (let c = hIdx + 1; c < row.length; c++) {
        const raw = cleanTextForSharePoint(row[c]);
        if (!raw) continue;
        const beforeSlash = raw.split('/')[0]?.trim() ?? '';
        const norm = normalizeClassName(beforeSlash);
        if (isPlausibleClassToken(norm)) found.add(norm);
      }
    }
    return Array.from(found).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  }

  if (layout === 'vertical' && headerRowIndex >= 0) {
    const { classCol, headerRowSpan } = detectVerticalColumns(matrix, headerRowIndex);
    if (classCol >= 0) {
      for (let r = headerRowIndex + headerRowSpan; r < matrix.length; r++) {
        const raw = cleanTextForSharePoint(matrix[r]?.[classCol]);
        if (!raw) continue;
        const norm = normalizeClassName(raw);
        if (isPlausibleClassToken(norm)) found.add(norm);
      }
    } else if (sheetNameHint && isClassTabName(sheetNameHint)) {
      found.add(normalizeClassName(sheetNameHint));
    }
  }

  // Fallback for templates where Date column is absent or layout is custom (e.g. Báo cáo Tiểu học 6t):
  // Scan top 25 rows for any explicit "Lớp / Class" column header and harvest plausible class codes beneath it.
  if (found.size === 0) {
    const maxScanRows = Math.min(25, matrix.length);
    for (let r = 0; r < maxScanRows; r++) {
      const row = matrix[r] ?? [];
      let bestClassCol = -1;
      let bestScore = 0;
      for (let c = 0; c < Math.min(18, row.length); c++) {
        const sc = scoreHeaderRole(normCell(row[c]), 'class');
        if (sc > bestScore) {
          bestScore = sc;
          bestClassCol = c;
        }
      }
      if (bestClassCol >= 0 && bestScore >= 55) {
        for (let dr = r + 1; dr < matrix.length; dr++) {
          const raw = cleanTextForSharePoint(matrix[dr]?.[bestClassCol]);
          if (!raw) continue;
          const norm = normalizeClassName(raw);
          if (isPlausibleClassToken(norm)) found.add(norm);
        }
        if (found.size > 0) break;
      }
    }
  }

  // Also check if the tab name itself is a class code
  if (found.size === 0 && sheetNameHint && isClassTabName(sheetNameHint)) {
    found.add(normalizeClassName(sheetNameHint));
  }

  return Array.from(found).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
}

/**
 * Infer target weekly report file (THCS_2, THCS_6, THPT_2, THPT_6) for Stage 1 EBM routing.
 */
export function inferReportSourceForClass(
  tenLopBaoCao: string,
  classToSourceMap?: Map<string, ReportSourceKey>
): ReportSourceKey {
  const norm = normalizeClassName(tenLopBaoCao);
  if (classToSourceMap?.has(norm)) {
    return classToSourceMap.get(norm)!;
  }
  if (/^(9OEA_\d+|A1|A2|A3)$/i.test(norm)) return 'THCS_6';
  if (/^(12OEA_\d+|D1|D2|D3|D4|D5)$/i.test(norm)) return 'THPT_6';
  if (/^[6-9]/.test(norm)) return 'THCS_2';
  if (/^(10|11|12)/.test(norm)) return 'THPT_2';
  return 'THCS_2';
}

/**
 * Stage 1 Parser: Nhat_Ky_EBM matrix
 * - Header is at row 13 (index 12), data starts at row 14 (index 13).
 * - If header isn't strictly at index 12 (e.g. a simplified file), checks index 0..20.
 */
export function parseEbmMatrix(
  matrix: CellMatrix,
  fileName: string,
  sheetName: string,
  classToSourceMap?: Map<string, ReportSourceKey>
): EbmParseSummary {
  let headerIdx = 12; // default Excel row 13
  const expectedRow = matrix[12] ?? [];
  const looksLikeHeader = (row: unknown[]) => {
    const joined = row.map(normCell).join(' ');
    return (joined.includes('lop') || joined.includes('class')) && (joined.includes('ngay') || joined.includes('date'));
  };

  if (!looksLikeHeader(expectedRow)) {
    const found = matrix.slice(0, 20).findIndex((row) => looksLikeHeader(row ?? []));
    headerIdx = found >= 0 ? found : 0;
  }

  const header = matrix[headerIdx] ?? [];
  const findCol = (pred: (txt: string) => boolean, fallback: number): number => {
    const idx = header.findIndex((c) => pred(normCell(c)));
    return idx >= 0 ? idx : fallback;
  };

  const sttCol = findCol((t) => t === 'stt' || t.includes('no.'), 0);
  const lessonCol = findCol((t) => t.includes('lesson') || t.includes('buoi'), 1);
  const classCol = findCol((t) => t.includes('ten lop') || t.includes('class'), 2);
  const dateCol = findCol((t) => t.includes('date') || t.includes('ngay'), 3);
  const materialCol = findCol((t) => t.includes('material') || t.includes('giao trinh'), 4);
  const notesCol = findCol((t) => t.includes('teaching') || t.includes('noi dung'), 5);
  const homeworkCol = findCol((t) => t.includes('homework') || t.includes('btvn'), 6);
  const commentCol = findCol((t) => t.includes('comment') || t.includes('nhan xet'), 7);
  const extraNoteCol = findCol((t) => t.includes('ghi chu') || (t.includes('notes') && !t.includes('teaching')), 8);

  const rows: EbmRawRow[] = [];
  let filteredNtRows = 0;
  let invalidDateRows = 0;

  for (let r = headerIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] ?? [];
    const classNameRaw = cleanTextForSharePoint(row[classCol]);
    const dateRawVal = row[dateCol];
    const teachingNotes = cleanTextForSharePoint(row[notesCol]);
    const homework = cleanTextForSharePoint(row[homeworkCol]);
    const comment = cleanTextForSharePoint(row[commentCol]);

    if (!classNameRaw && !dateRawVal && !teachingNotes && !homework && !comment) continue;

    const classNameNormalized = normalizeClassName(classNameRaw);
    const ngayHoc = normalizeDateDDMMYYYY(dateRawVal);
    const isNt = isNtContinuationRow(teachingNotes, homework, comment);

    let filteredOut = false;
    let filterReason = '';
    if (isNt) {
      filteredOut = true;
      filterReason = 'Dòng nối tiếp "nt" (trống BTVN & nhận xét)';
      filteredNtRows++;
    } else if (!ngayHoc) {
      filteredOut = true;
      filterReason = 'Ngày học không hợp lệ';
      invalidDateRows++;
    }

    const targetSource = inferReportSourceForClass(classNameNormalized, classToSourceMap);

    rows.push({
      rowIndex: r + 1,
      stt: cleanTextForSharePoint(row[sttCol]),
      lesson: cleanTextForSharePoint(row[lessonCol]),
      classNameRaw,
      classNameNormalized,
      dateRaw: String(dateRawVal ?? ''),
      ngayHoc,
      material: cleanTextForSharePoint(row[materialCol]),
      teachingNotes,
      homework,
      comment,
      notes: cleanTextForSharePoint(row[extraNoteCol]),
      filteredOut,
      filterReason,
      targetSource,
      lookupKey: ngayHoc && classNameNormalized ? buildLookupKey(classNameNormalized, ngayHoc) : '',
    });
  }

  return {
    fileName,
    sheetName,
    totalDataRows: rows.length,
    keptRows: rows.filter((x) => !x.filteredOut).length,
    filteredNtRows,
    invalidDateRows,
    rows,
  };
}

/**
 * Group Stage 1 EBM kept rows into weekly report ParsedReportRecord arrays by source bucket.
 */
export function routeEbmToWeeklyReports(
  summary: EbmParseSummary
): Record<ReportSourceKey, ParsedReportRecord[]> {
  const buckets: Record<ReportSourceKey, ParsedReportRecord[]> = {
    THCS_2: [],
    THCS_6: [],
    THPT_2: [],
    THPT_6: [],
  };

  for (const row of summary.rows) {
    if (row.filteredOut) continue;
    const key = row.targetSource || 'THCS_2';
    if (!buckets[key]) buckets[key] = [];
    buckets[key].push({
      sourceKey: key,
      sheetName: summary.sheetName,
      layout: 'vertical',
      tenLopRaw: row.classNameRaw,
      tenLopBaoCao: row.classNameNormalized,
      ngayHoc: row.ngayHoc,
      lookupKey: row.lookupKey,
      giaoTrinh: row.material,
      noiDung: row.teachingNotes,
      btvn: row.homework,
      nhanXet: row.comment,
      ghiChu: row.notes,
    });
  }

  return buckets;
}

/**
 * Read an uploaded Excel/CSV file (ArrayBuffer) into SheetJS workbook and extract best week tab.
 */
export function parseWorkbookBuffer(
  buffer: ArrayBuffer,
  weekNumber: number,
  forcedSheetName?: string
): {
  sheetNames: string[];
  selectedSheet: string;
  matchedByRegex: boolean;
  matrix: CellMatrix;
} {
  const wb = XLSX.read(buffer, { type: 'array', cellDates: true });
  const sheetNames = wb.SheetNames;
  const regexMatch = detectWeekTabName(sheetNames, weekNumber);
  const selectedSheet =
    forcedSheetName && sheetNames.includes(forcedSheetName)
      ? forcedSheetName
      : regexMatch ?? sheetNames[0] ?? '';

  const ws = selectedSheet ? wb.Sheets[selectedSheet] : undefined;
  const matrix = ws ? sheetToMatrixWithMerges(ws) : [];
  return {
    sheetNames,
    selectedSheet,
    matchedByRegex: Boolean(regexMatch && selectedSheet === regexMatch),
    matrix,
  };
}

/**
 * Automatically classify an uploaded Excel/CSV file into EBM or one of the 4 weekly buckets
 * (THCS_2, THCS_6, THPT_2, THPT_6) based on sheet names, filename, and content layout.
 */
export function detectUploadedFileKind(
  fileName: string,
  sheetNames: string[],
  matrix: CellMatrix
): 'EBM' | 'THCS_2' | 'THCS_6' | 'THPT_2' | 'THPT_6' {
  const lowerFile = removeDiacritics(fileName).toLowerCase();
  const hasEbmSheet = sheetNames.some((s) => removeDiacritics(s).toLowerCase().includes('nhat_ky_ebm'));
  if (hasEbmSheet || lowerFile.includes('nhatky') || lowerFile.includes('ebm')) {
    return 'EBM';
  }

  if (lowerFile.includes('thcs_6') || lowerFile.includes('thcs6') || lowerFile.includes('thcs 6')) return 'THCS_6';
  if (lowerFile.includes('thcs_2') || lowerFile.includes('thcs2') || lowerFile.includes('thcs 2')) return 'THCS_2';
  if (lowerFile.includes('thpt_6') || lowerFile.includes('thpt6') || lowerFile.includes('thpt 6')) return 'THPT_6';
  if (lowerFile.includes('thpt_2') || lowerFile.includes('thpt2') || lowerFile.includes('thpt 2')) return 'THPT_2';

  // Fallback to content inspection
  const { layout, headerRowIndex } = detectReportLayout(matrix);
  if (layout === 'horizontal') return 'THCS_6';
  if (layout === 'vertical' && headerRowIndex >= 0) {
    const headerTxt = (matrix[headerRowIndex] ?? []).map(normCell).join(' ');
    if (headerTxt.includes('teaching notes') || headerTxt.includes('class')) {
      return 'THPT_6';
    }
    // Check sample class names in body
    const sampleClasses = matrix
      .slice(headerRowIndex + 1, headerRowIndex + 25)
      .map((row) => normalizeClassName(row?.[0] ?? ''))
      .filter(Boolean);
    if (sampleClasses.some((c) => /^(12OEA_|D[1-5]$)/.test(c))) return 'THPT_6';
    if (sampleClasses.some((c) => /^(9OEA_|A[1-3]$)/.test(c))) return 'THCS_6';
    if (sampleClasses.some((c) => /^(10|11|12)/.test(c))) return 'THPT_2';
  }
  return 'THCS_2';
}

