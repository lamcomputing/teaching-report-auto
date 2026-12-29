export type ReportSourceKey = 'THCS_2' | 'THCS_6' | 'THPT_2' | 'THPT_6' | string;

export type OverrideStatus = 'auto' | 'force_off' | 'force_on';

export type ReportStatus = 'Có báo cáo' | 'Nghỉ' | 'Trống / Chưa có BC';

export type LayoutKind = 'horizontal' | 'vertical' | 'unknown';

export type SortMode = 'title_asc' | 'weekday_session_period' | 'date_session_period' | 'class_weekday_period';

export type ExportFilterMode = 'reported_only' | 'exclude_absent' | 'all';

export type AppTab = 'station' | 'config' | 'stage1' | 'review' | 'export' | 'history';

export interface TeacherAccount {
  email: string;
  displayName: string;
  expectedSessions: number;
  expectedPeriods: number;
}

export interface TkbEntry {
  id: string;
  emailgvbaogiang: string;
  tengvxeploai: string;
  thutrongtuan: number; // 2 (Thứ 2) .. 7 (Thứ 7)
  buoihoc: 1 | 2; // 1 = Sáng, 2 = Chiều
  tiethoc: number; // 1..5
  lopday: string; // DB class name (lopday_DB)
  nguon_mac_dinh: ReportSourceKey;
}

export interface ClassMapping {
  lopday_DB: string;
  Ten_Lop_BaoCao: string;
}

export interface WeekSchedule {
  tuanhoc: number;
  namhoc: number;
  ngayThu2: string; // dd/mm/yyyy
  ghiChu?: string;
}

export interface MilestoneRecord {
  lopday: string;
  tiet_chot_tuan_truoc: number;
  tuan_chot: number;
  ghi_chu: string;
}

export interface ReportSourceConfig {
  key: ReportSourceKey;
  label: string;
  description: string;
  googleSheetUrl: string;
  enabled: boolean;
}

export interface ParsedReportRecord {
  sourceKey: ReportSourceKey;
  sheetName: string;
  layout: LayoutKind;
  tenLopRaw: string;
  tenLopBaoCao: string;
  ngayHoc: string; // dd/mm/yyyy
  lookupKey: string; // Ten_Lop_BaoCao|dd/mm/yyyy
  giaoTrinh: string;
  noiDung: string;
  btvn: string;
  nhanXet: string;
  ghiChu: string;
  giaoVien?: string;
}

export interface UploadedSourceState {
  sourceKey: ReportSourceKey;
  fileName: string;
  selectedSheet: string;
  availableSheets: string[];
  detectedLayout: LayoutKind;
  matchedByRegex: boolean;
  records: ParsedReportRecord[];
  lastLoadedAt: string;
  origin: 'sample' | 'file' | 'gsheet' | 'stage1';
  error?: string;
}

export interface ProcessedRow {
  id: string; // stable row key matching TkbEntry.id
  Title: string;
  namhoc: number;
  tuanhoc: number;
  thutrongtuan: number;
  buoihoc: 1 | 2;
  tiethoc: number;
  lopday: string; // DB class name
  Ten_Lop_BaoCao: string;
  nguon_file: string;
  lookupKey: string;
  ngayThucHien: string; // dd/mm/yyyy
  dateSortKey: number; // YYYYMMDD for real chronological sorting
  tietkhdh: number | '';
  tenbaihoc: string;
  nhanxetcuagv: string;
  giaoTrinh: string;
  btvn: string;
  xeploai: string;
  tenhsvang: string;
  tengvxeploai: string;
  emailgvxeploai: string;
  ngayghisodaubai: string;
  diemhoctap: number | '';
  diemkyluat: number | '';
  diemvesinh: number | '';
  diemchuyencan: number | '';
  tongdiem: number | '';
  chot_trang_thai: OverrideStatus;
  trang_thai_bao_cao: ReportStatus;
  ly_do_nghi: string;
  matchedReport: boolean;
  missingMilestone: boolean;
  isDoublePeriodPair: boolean;
  autoMatchedAbsenceKeyword: string;
}

export interface EbmRawRow {
  rowIndex: number; // 1-based Excel row number
  stt: string;
  lesson: string;
  classNameRaw: string;
  classNameNormalized: string;
  dateRaw: string;
  ngayHoc: string; // dd/mm/yyyy
  material: string;
  teachingNotes: string;
  homework: string;
  comment: string;
  notes: string;
  filteredOut: boolean;
  filterReason: string;
  targetSource: ReportSourceKey;
  lookupKey: string;
}

export interface EbmParseSummary {
  fileName: string;
  sheetName: string;
  totalDataRows: number;
  keptRows: number;
  filteredNtRows: number;
  invalidDateRows: number;
  rows: EbmRawRow[];
}

export interface WeekKpis {
  totalPeriods: number;
  totalSessions: number;
  reportedCount: number;
  absentCount: number;
  blankCount: number;
  missingMilestoneClasses: string[];
  reportOnlyClasses: string[]; // in report files (not ignored) but not in TKB
  tkbOnlyClasses: string[]; // in TKB but never found in report files this week
  ignoredMatchesCount: number;
}

export interface PreflightIssue {
  id: string;
  severity: 'error' | 'warning';
  category: 'newline' | 'duplicate_title' | 'tietkhdh' | 'date_format' | 'missing_class' | 'milestone';
  message: string;
  detail: string;
  affectedIds?: string[];
}

export interface SnapshotRecord {
  id: string;
  tuanhoc: number;
  namhoc: number;
  ngay_chot_lich_su: string; // ISO string
  ngayThu2: string;
  ghiChu: string;
  rows: ProcessedRow[];
  previousMilestones: MilestoneRecord[];
  updatedMilestones: MilestoneRecord[];
  summary: {
    totalPeriods: number;
    reportedCount: number;
    absentCount: number;
    blankCount: number;
    classesUpdated: number;
    classesUnchanged: number;
  };
}

export interface SharePointColumnDef {
  key: keyof ProcessedRow;
  label: string;
  inCore16: boolean;
  inPaste13: boolean;
  widthClass?: string;
  align?: 'left' | 'right' | 'center';
  mono?: boolean;
}

export const SHAREPOINT_CORE_16_COLUMNS: SharePointColumnDef[] = [
  { key: 'Title', label: 'Title', inCore16: true, inPaste13: false, mono: true },
  { key: 'thutrongtuan', label: 'thutrongtuan', inCore16: true, inPaste13: false, align: 'center', mono: true },
  { key: 'lopday', label: 'lopday', inCore16: true, inPaste13: false, mono: true },
  { key: 'tietkhdh', label: 'tietkhdh', inCore16: true, inPaste13: true, align: 'right', mono: true },
  { key: 'tenbaihoc', label: 'tenbaihoc', inCore16: true, inPaste13: true },
  { key: 'nhanxetcuagv', label: 'nhanxetcuagv', inCore16: true, inPaste13: true },
  { key: 'xeploai', label: 'xeploai', inCore16: true, inPaste13: true, align: 'center' },
  { key: 'tenhsvang', label: 'tenhsvang', inCore16: true, inPaste13: true },
  { key: 'tengvxeploai', label: 'tengvxeploai', inCore16: true, inPaste13: true },
  { key: 'emailgvxeploai', label: 'emailgvxeploai', inCore16: true, inPaste13: true, mono: true },
  { key: 'ngayghisodaubai', label: 'ngayghisodaubai', inCore16: true, inPaste13: true, align: 'center', mono: true },
  { key: 'diemhoctap', label: 'diemhoctap', inCore16: true, inPaste13: true, align: 'right', mono: true },
  { key: 'diemkyluat', label: 'diemkyluat', inCore16: true, inPaste13: true, align: 'right', mono: true },
  { key: 'diemvesinh', label: 'diemvesinh', inCore16: true, inPaste13: true, align: 'right', mono: true },
  { key: 'diemchuyencan', label: 'diemchuyencan', inCore16: true, inPaste13: true, align: 'right', mono: true },
  { key: 'tongdiem', label: 'tongdiem', inCore16: true, inPaste13: true, align: 'right', mono: true },
];

export const FULL_VIEW_EXTRA_COLUMNS: SharePointColumnDef[] = [
  { key: 'namhoc', label: 'namhoc', inCore16: false, inPaste13: false, align: 'center', mono: true },
  { key: 'tuanhoc', label: 'tuanhoc', inCore16: false, inPaste13: false, align: 'center', mono: true },
  { key: 'buoihoc', label: 'buoihoc', inCore16: false, inPaste13: false, align: 'center', mono: true },
  { key: 'tiethoc', label: 'tiethoc', inCore16: false, inPaste13: false, align: 'center', mono: true },
  { key: 'Ten_Lop_BaoCao', label: 'Ten_Lop_BaoCao', inCore16: false, inPaste13: false, mono: true },
  { key: 'ngayThucHien', label: 'ngayThucHien', inCore16: false, inPaste13: false, align: 'center', mono: true },
  { key: 'trang_thai_bao_cao', label: 'trang_thai_bao_cao', inCore16: false, inPaste13: false },
  { key: 'chot_trang_thai', label: 'chot_trang_thai', inCore16: false, inPaste13: false },
  { key: 'nguon_file', label: 'nguon_file', inCore16: false, inPaste13: false, mono: true },
  { key: 'ly_do_nghi', label: 'ly_do_nghi', inCore16: false, inPaste13: false },
];

export interface AppPersistedState {
  version: number;
  teachers: TeacherAccount[];
  tkb: TkbEntry[];
  classMappings: ClassMapping[];
  ignoredClasses: string[];
  weekSchedules: WeekSchedule[];
  reportSources: ReportSourceConfig[];
  milestones: MilestoneRecord[];
  selectedWeek: number;
  scanCommentForAbsence: boolean;
  overridesByWeek: Record<number, Record<string, OverrideStatus>>;
  uploadedSourcesByWeek: Record<number, Record<string, UploadedSourceState>>;
  ebmSummary: EbmParseSummary | null;
  snapshots: SnapshotRecord[];
}
