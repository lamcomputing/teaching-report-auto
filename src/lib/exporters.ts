import * as XLSX from 'xlsx';
import {
  MilestoneRecord,
  ParsedReportRecord,
  ProcessedRow,
  ReportSourceKey,
  SHAREPOINT_CORE_16_COLUMNS,
  SharePointColumnDef,
  SnapshotRecord,
  TeacherAccount,
  TkbEntry,
} from '../types';
import { cleanTextForSharePoint, detectWeekTabName } from './normalizers';
import { CellMatrix, parseWeeklyReportMatrix, sheetToMatrixWithMerges } from './parsers';

function triggerDownload(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function escapeCsvCell(value: unknown): string {
  const s = cleanTextForSharePoint(value);
  if (/[",\n\r]/.test(s)) {
    return `"${s.replace(/"/g, '""')}"`;
  }
  return s;
}

/**
 * Download CSV with UTF-8 BOM so Excel opens Vietnamese diacritics properly.
 * Zero embedded newlines inside any cell.
 */
export function exportRowsToCsv(
  rows: ProcessedRow[],
  columns: SharePointColumnDef[],
  filename: string
) {
  const header = columns.map((c) => escapeCsvCell(c.label)).join(',');
  const lines = rows.map((row) => columns.map((col) => escapeCsvCell(row[col.key])).join(','));
  const content = '\uFEFF' + [header, ...lines].join('\r\n');
  const blob = new Blob([content], { type: 'text/csv;charset=utf-8;' });
  triggerDownload(blob, filename);
}

function rowsToSheetAoA(rows: ProcessedRow[], columns: SharePointColumnDef[]): unknown[][] {
  const header = columns.map((c) => c.label);
  const data = rows.map((row) =>
    columns.map((col) => {
      const val = row[col.key];
      if (typeof val === 'number') return val;
      return cleanTextForSharePoint(val);
    })
  );
  return [header, ...data];
}

function sanitizeSheetName(name: string): string {
  return name.replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || 'Sheet';
}

/**
 * Export full multi-sheet Excel workbook:
 * - Sheet "Summary" (KPIs + breakdown by teacher)
 * - Sheet "Nghỉ_ThiếuBC" (absent & blank rows with reason)
 * - Sheet "Tong_Hop" (all rows matching chosen columns)
 * - 1 sheet per teacher account
 */
export function exportAllTeachersWorkbook(
  allRows: ProcessedRow[],
  teachers: TeacherAccount[],
  columns: SharePointColumnDef[],
  tuanhoc: number,
  filename?: string
) {
  const wb = XLSX.utils.book_new();

  // Summary sheet
  const summaryAoA: unknown[][] = [
    [`TỔNG HỢP BÁO GIẢNG TUẦN ${tuanhoc} — OEA VIETNAM (M.V. LÔMÔNÔXỐP)`],
    [],
    ['Email GV', 'Tên hiển thị GV', 'Tổng tiết', 'Có báo cáo', 'Nghỉ', 'Trống / Chưa có BC'],
  ];

  for (const t of teachers) {
    const tRows = allRows.filter((r) => r.emailgvxeploai.toLowerCase() === t.email.toLowerCase());
    summaryAoA.push([
      t.email,
      t.displayName,
      tRows.length,
      tRows.filter((r) => r.trang_thai_bao_cao === 'Có báo cáo').length,
      tRows.filter((r) => r.trang_thai_bao_cao === 'Nghỉ').length,
      tRows.filter((r) => r.trang_thai_bao_cao === 'Trống / Chưa có BC').length,
    ]);
  }
  summaryAoA.push([
    'TỔNG CỘNG',
    '',
    allRows.length,
    allRows.filter((r) => r.trang_thai_bao_cao === 'Có báo cáo').length,
    allRows.filter((r) => r.trang_thai_bao_cao === 'Nghỉ').length,
    allRows.filter((r) => r.trang_thai_bao_cao === 'Trống / Chưa có BC').length,
  ]);
  const summaryWs = XLSX.utils.aoa_to_sheet(summaryAoA);
  summaryWs['!cols'] = [{ wch: 28 }, { wch: 22 }, { wch: 11 }, { wch: 12 }, { wch: 8 }, { wch: 20 }];
  XLSX.utils.book_append_sheet(wb, summaryWs, 'Summary');

  // Absent / Missing sheet
  const issueRows = allRows.filter((r) => r.trang_thai_bao_cao !== 'Có báo cáo');
  const issueAoA: unknown[][] = [
    ['Title', 'Thứ', 'Ngày học', 'Buổi', 'Tiết', 'Lớp DB', 'Email GV', 'Trạng thái', 'Lý do / Ghi chú'],
    ...issueRows.map((r) => [
      r.Title,
      r.thutrongtuan,
      r.ngayThucHien,
      r.buoihoc === 1 ? 'Sáng' : 'Chiều',
      r.tiethoc,
      r.lopday,
      r.emailgvxeploai,
      r.trang_thai_bao_cao,
      cleanTextForSharePoint(r.ly_do_nghi || r.tenbaihoc),
    ]),
  ];
  const issueWs = XLSX.utils.aoa_to_sheet(issueAoA);
  XLSX.utils.book_append_sheet(wb, issueWs, sanitizeSheetName('Nghỉ_ThiếuBC'));

  // Tong_Hop sheet
  const allWs = XLSX.utils.aoa_to_sheet(rowsToSheetAoA(allRows, columns));
  XLSX.utils.book_append_sheet(wb, allWs, 'Tong_Hop');

  // One sheet per teacher
  for (const t of teachers) {
    const tRows = allRows.filter((r) => r.emailgvxeploai.toLowerCase() === t.email.toLowerCase());
    const shortName = sanitizeSheetName(t.email.split('@')[0] || t.displayName);
    const tWs = XLSX.utils.aoa_to_sheet(rowsToSheetAoA(tRows, columns));
    XLSX.utils.book_append_sheet(wb, tWs, shortName);
  }

  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const blob = new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  triggerDownload(blob, filename ?? `OEA_BaoGiang_Tuan${tuanhoc}_TongHop.xlsx`);
}

export function exportSingleTeacherExcel(
  rows: ProcessedRow[],
  columns: SharePointColumnDef[],
  filename: string
) {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rowsToSheetAoA(rows, columns));
  XLSX.utils.book_append_sheet(wb, ws, 'BaoGiang');
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const blob = new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  triggerDownload(blob, filename);
}

/**
 * Export Stage 1 routed report bucket to a standard vertical weekly report .xlsx file.
 */
export function exportStage1ReportWorkbook(
  sourceKey: ReportSourceKey,
  records: ParsedReportRecord[],
  tuanhoc: number
) {
  const wb = XLSX.utils.book_new();
  const isThpt6 = sourceKey === 'THPT_6';
  const header = isThpt6
    ? [
        'Tên lớp/Class',
        'Date/ Ngày học',
        'Material/ Giáo trình',
        'Teaching Notes/ Nội dung giảng dạy',
        'Homework/ BTVN',
        "Teacher's comment/ Nhận xét giáo viên",
        'Notes/ Ghi chú',
      ]
    : ['Lớp', 'Ngày học', 'Giáo trình', 'Nội dung bài học', 'BTVN', 'Nhận xét giáo viên'];

  const aoa: unknown[][] = [
    header,
    ...records.map((r) =>
      isThpt6
        ? [r.tenLopBaoCao, r.ngayHoc, r.giaoTrinh, r.noiDung, r.btvn, r.nhanXet, r.ghiChu]
        : [r.tenLopBaoCao, r.ngayHoc, r.giaoTrinh, r.noiDung, r.btvn, r.nhanXet]
    ),
  ];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  XLSX.utils.book_append_sheet(wb, ws, sanitizeSheetName(`Tuần ${tuanhoc}`));
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const blob = new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  triggerDownload(blob, `BaoCao_${sourceKey}_T${tuanhoc}_FromEBM.xlsx`);
}

/**
 * Milestones JSON / CSV / Excel export & import helpers.
 */
export function exportMilestonesJson(milestones: MilestoneRecord[], filename = 'moc_tietkhdh.json') {
  const blob = new Blob([JSON.stringify(milestones, null, 2)], { type: 'application/json;charset=utf-8' });
  triggerDownload(blob, filename);
}

export function exportMilestonesCsv(milestones: MilestoneRecord[], filename = 'moc_tietkhdh.csv') {
  const header = 'lopday,tiet_chot_tuan_truoc,tuan_chot,ghi_chu';
  const lines = milestones.map(
    (m) => `${escapeCsvCell(m.lopday)},${m.tiet_chot_tuan_truoc},${m.tuan_chot},${escapeCsvCell(m.ghi_chu)}`
  );
  const blob = new Blob(['\uFEFF' + [header, ...lines].join('\r\n')], { type: 'text/csv;charset=utf-8;' });
  triggerDownload(blob, filename);
}

export function exportMilestonesExcel(milestones: MilestoneRecord[], filename = 'moc_tietkhdh.xlsx') {
  const wb = XLSX.utils.book_new();
  const aoa = [
    ['lopday', 'tiet_chot_tuan_truoc', 'tuan_chot', 'ghi_chu'],
    ...milestones.map((m) => [m.lopday, m.tiet_chot_tuan_truoc, m.tuan_chot, m.ghi_chu]),
  ];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  XLSX.utils.book_append_sheet(wb, ws, 'moc_tietkhdh');
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  triggerDownload(
    new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    filename
  );
}

export async function parseMilestonesFile(file: File): Promise<MilestoneRecord[]> {
  const lower = file.name.toLowerCase();
  if (lower.endsWith('.json')) {
    const text = await file.text();
    const parsed = JSON.parse(text);
    if (!Array.isArray(parsed)) throw new Error('File JSON phải là một mảng đối tượng.');
    return parsed
      .filter((x) => x && (x.lopday || x.Lop))
      .map((x) => ({
        lopday: String(x.lopday ?? x.Lop).trim().toUpperCase(),
        tiet_chot_tuan_truoc: Number(x.tiet_chot_tuan_truoc ?? x.tiet ?? 0) || 0,
        tuan_chot: Number(x.tuan_chot ?? 0) || 0,
        ghi_chu: String(x.ghi_chu ?? ''),
      }));
  }
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: '' });
  return rows
    .filter((r) => r.lopday || r.Lop || r['Lớp'])
    .map((r) => ({
      lopday: String(r.lopday ?? r.Lop ?? r['Lớp'] ?? '').trim().toUpperCase(),
      tiet_chot_tuan_truoc: Number(r.tiet_chot_tuan_truoc ?? r.tiet ?? r['Tiết chốt'] ?? 0) || 0,
      tuan_chot: Number(r.tuan_chot ?? r['Tuần chốt'] ?? 0) || 0,
      ghi_chu: String(r.ghi_chu ?? r['Ghi chú'] ?? ''),
    }));
}

/**
 * TKB Excel/CSV export & import helpers.
 */
export function exportTkbExcel(tkb: TkbEntry[], filename = 'config_tkb_OEA.xlsx') {
  const wb = XLSX.utils.book_new();
  const aoa = [
    ['emailgvbaogiang', 'tengvxeploai', 'thutrongtuan', 'buoihoc', 'tiethoc', 'lopday', 'nguon_mac_dinh'],
    ...tkb.map((t) => [
      t.emailgvbaogiang,
      t.tengvxeploai,
      t.thutrongtuan,
      t.buoihoc,
      t.tiethoc,
      t.lopday,
      t.nguon_mac_dinh,
    ]),
  ];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  XLSX.utils.book_append_sheet(wb, ws, 'config_tkb');
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  triggerDownload(
    new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    filename
  );
}

export async function parseTkbFile(file: File): Promise<TkbEntry[]> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: '' });
  const entries: TkbEntry[] = [];
  rows.forEach((r, idx) => {
    const email = String(r.emailgvbaogiang ?? r.email ?? r['Email GV'] ?? '').trim();
    const lopday = String(r.lopday ?? r.lop ?? r['Lớp'] ?? '').trim().toUpperCase();
    if (!email || !lopday) return;
    const buoiRaw = Number(r.buoihoc ?? r['Buổi'] ?? 1);
    entries.push({
      id: `tkb_imp_${Date.now()}_${idx + 1}`,
      emailgvbaogiang: email,
      tengvxeploai: String(r.tengvxeploai ?? r.teacher ?? r['Tên GV'] ?? email).trim(),
      thutrongtuan: Number(r.thutrongtuan ?? r['Thứ'] ?? 2) || 2,
      buoihoc: buoiRaw === 2 ? 2 : 1,
      tiethoc: Number(r.tiethoc ?? r['Tiết'] ?? 1) || 1,
      lopday,
      nguon_mac_dinh: String(r.nguon_mac_dinh ?? r.source ?? 'THCS_2').trim() || 'THCS_2',
    });
  });
  return entries;
}

/**
 * Export Audit History & Statistics workbook.
 */
export function exportHistoryWorkbook(snapshots: SnapshotRecord[]) {
  const wb = XLSX.utils.book_new();
  const snapAoA: unknown[][] = [
    ['Tuần', 'Năm học', 'Ngày thứ 2', 'Ngày chốt lịch sử', 'Tổng tiết', 'Có BC', 'Nghỉ', 'Trống', 'Lớp cập nhật', 'Ghi chú'],
    ...snapshots.map((s) => [
      s.tuanhoc,
      s.namhoc,
      s.ngayThu2,
      s.ngay_chot_lich_su,
      s.summary.totalPeriods,
      s.summary.reportedCount,
      s.summary.absentCount,
      s.summary.blankCount,
      s.summary.classesUpdated,
      s.ghiChu,
    ]),
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(snapAoA), 'LichSu_ChotTuan');

  const allRows: ProcessedRow[] = snapshots.flatMap((s) => s.rows);
  if (allRows.length > 0) {
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet(rowsToSheetAoA(allRows, SHAREPOINT_CORE_16_COLUMNS)),
      'ChiTiet_TatCaTuan'
    );
  }
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  triggerDownload(
    new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `OEA_LichSu_BaoGiang_2026-2027.xlsx`
  );
}

export function exportHistoryJson(snapshots: SnapshotRecord[]) {
  const blob = new Blob([JSON.stringify(snapshots, null, 2)], { type: 'application/json;charset=utf-8' });
  triggerDownload(blob, 'lich_su_db.json');
}

/**
 * Extract Google Sheets ID from full URL or raw ID.
 */
export function extractGoogleSheetId(input: string): string | null {
  const trimmed = input.trim();
  if (!trimmed) return null;
  const match = trimmed.match(/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  if (match) return match[1];
  if (/^[a-zA-Z0-9_-]{20,}$/.test(trimmed)) return trimmed;
  return null;
}

/**
 * Fetch a public Google Sheet (requires "Anyone with the link" viewer access).
 * Tries XLSX export first (supports auto week-tab detection), falls back to gviz CSV export.
 */
export async function fetchGoogleSheetReport(
  urlOrId: string,
  sourceKey: ReportSourceKey,
  weekNumber: number,
  forcedSheetName?: string
): Promise<{
  fileName: string;
  sheetNames: string[];
  selectedSheet: string;
  matchedByRegex: boolean;
  layout: 'horizontal' | 'vertical' | 'unknown';
  records: ParsedReportRecord[];
}> {
  const sheetId = extractGoogleSheetId(urlOrId);
  if (!sheetId) {
    throw new Error('URL hoặc ID Google Sheets không hợp lệ.');
  }

  // Attempt 1: XLSX export endpoint (preserves tabs & merges)
  try {
    const xlsxUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/export?format=xlsx`;
    const res = await fetch(xlsxUrl);
    if (res.ok) {
      const buf = await res.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array', cellDates: true });
      const sheetNames = wb.SheetNames;
      const regexMatch = detectWeekTabName(sheetNames, weekNumber);
      const selectedSheet =
        forcedSheetName && sheetNames.includes(forcedSheetName)
          ? forcedSheetName
          : regexMatch ?? sheetNames[0] ?? '';
      const ws = selectedSheet ? wb.Sheets[selectedSheet] : undefined;
      const matrix: CellMatrix = ws ? sheetToMatrixWithMerges(ws) : [];
      const parsed = parseWeeklyReportMatrix(matrix, sourceKey, selectedSheet);
      return {
        fileName: `GSheet_${sheetId.slice(0, 8)}`,
        sheetNames,
        selectedSheet,
        matchedByRegex: Boolean(regexMatch && selectedSheet === regexMatch),
        layout: parsed.layout,
        records: parsed.records,
      };
    }
  } catch {
    // Fallback to gviz CSV below
  }

  // Attempt 2: gviz CSV export (typically CORS-friendly for public sheets)
  const sheetParam = forcedSheetName ? `&sheet=${encodeURIComponent(forcedSheetName)}` : '';
  const csvUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq?tqx=out:csv${sheetParam}`;
  const res = await fetch(csvUrl);
  if (!res.ok) {
    throw new Error(
      'Không tải được Google Sheets. Vui lòng bật quyền "Bất kỳ ai có đường liên kết đều xem được" hoặc tải file .xlsx lên trực tiếp.'
    );
  }
  const csvText = await res.text();
  const wb = XLSX.read(csvText, { type: 'string' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const matrix = ws ? sheetToMatrixWithMerges(ws) : [];
  const labelSheet = forcedSheetName || `Tuần ${weekNumber}`;
  const parsed = parseWeeklyReportMatrix(matrix, sourceKey, labelSheet);
  return {
    fileName: `GSheet_${sheetId.slice(0, 8)}.csv`,
    sheetNames: [labelSheet],
    selectedSheet: labelSheet,
    matchedByRegex: false,
    layout: parsed.layout,
    records: parsed.records,
  };
}
