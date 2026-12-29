import {
  AppPersistedState,
  ClassMapping,
  MilestoneRecord,
  ReportSourceConfig,
  ReportSourceKey,
  TeacherAccount,
  TkbEntry,
  WeekSchedule,
} from '../types';

export const DEFAULT_TEACHERS: TeacherAccount[] = [
  { email: 'gavin@lomonoxop.edu.vn', displayName: 'teacher gavin c23', expectedSessions: 11, expectedPeriods: 20 },
  { email: 'jordan@lomonoxop.edu.vn', displayName: 'teacher jordan c23', expectedSessions: 14, expectedPeriods: 26 },
  { email: 'marcel@lomonoxop.edu.vn', displayName: 'teacher marcel c23', expectedSessions: 14, expectedPeriods: 26 },
  { email: 'robert@lomonoxop.edu.vn', displayName: 'teacher robert c23', expectedSessions: 11, expectedPeriods: 20 },
  { email: 'ham@lomonoxop.edu.vn', displayName: 'teacher ham c23', expectedSessions: 11, expectedPeriods: 20 },
  { email: 'jason@lomonoxop.edu.vn', displayName: 'teacher jason c23', expectedSessions: 14, expectedPeriods: 26 },
  { email: 'thomas@lomonoxop.edu.vn', displayName: 'teacher thomas c23', expectedSessions: 14, expectedPeriods: 26 },
  { email: 'michael@lomonoxop.edu.vn', displayName: 'teacher michael c23', expectedSessions: 8, expectedPeriods: 14 },
];

export const DEFAULT_CLASS_MAPPINGS: ClassMapping[] = [
  { lopday_DB: '11A', Ten_Lop_BaoCao: 'D1' },
  { lopday_DB: '10A1', Ten_Lop_BaoCao: 'D2' },
  { lopday_DB: '10A2', Ten_Lop_BaoCao: 'D3' },
  { lopday_DB: '12A1', Ten_Lop_BaoCao: '12OEA_1' },
  { lopday_DB: '12A2', Ten_Lop_BaoCao: '12OEA_2' },
  { lopday_DB: '9A1', Ten_Lop_BaoCao: '9OEA_1' },
  { lopday_DB: '9A2', Ten_Lop_BaoCao: '9OEA_2' },
  { lopday_DB: '8A', Ten_Lop_BaoCao: 'A1' },
  { lopday_DB: '7A', Ten_Lop_BaoCao: 'A3' },
];

export const DEFAULT_IGNORED_CLASSES: string[] = ['12OEA_3', '9OEA_3', 'A2', 'D4', 'D5'];

export const DEFAULT_REPORT_SOURCES: ReportSourceConfig[] = [
  {
    key: 'THCS_2',
    label: 'THCS 2 tiết (THCS_2)',
    description: 'Bảng dọc, gộp ô cột Lớp (lớp thường khối 6–9).',
    googleSheetUrl: '',
    enabled: true,
  },
  {
    key: 'THCS_6',
    label: 'THCS 6 tiết (THCS_6)',
    description: 'Bố cục linh hoạt: bảng ngang (Lớp/Ngày học) hoặc bảng dọc.',
    googleSheetUrl: '',
    enabled: true,
  },
  {
    key: 'THPT_2',
    label: 'THPT 2 tiết (THPT_2)',
    description: 'Bảng dọc, gộp ô cột Lớp (lớp thường khối 10–12).',
    googleSheetUrl: '',
    enabled: true,
  },
  {
    key: 'THPT_6',
    label: 'THPT 6 tiết (THPT_6)',
    description: 'Bảng dọc song ngữ (Tên lớp/Class, Date/ Ngày học, ...).',
    googleSheetUrl: '',
    enabled: true,
  },
];

// 71 unique DB classes: 9 special mapped classes + 62 regular classes
export const ALL_71_CLASSES: string[] = [
  // 9 special mapped classes
  '7A', '8A', '9A1', '9A2', '10A1', '10A2', '11A', '12A1', '12A2',
  // Khối 6 (12 classes)
  '6A1', '6A2', '6A3', '6A4', '6A5', '6A6', '6A7', '6A8', '6A9', '6A10', '6A11', '6A12',
  // Khối 7 (11 classes)
  '7A1', '7A2', '7A3', '7A4', '7A5', '7A6', '7A7', '7A8', '7A9', '7A10', '7A11',
  // Khối 8 (11 classes)
  '8A1', '8A2', '8A3', '8A4', '8A5', '8A6', '8A7', '8A8', '8A9', '8A10', '8A11',
  // Khối 9 (8 classes)
  '9A3', '9A4', '9A5', '9A6', '9A7', '9A8', '9A9', '9A10',
  // Khối 10 (7 classes)
  '10A3', '10A4', '10A5', '10A6', '10A7', '10A8', '10A9',
  // Khối 11 (7 classes)
  '11A1', '11A2', '11A3', '11A4', '11A5', '11A6', '11A7',
  // Khối 12 (6 classes)
  '12A3', '12A4', '12A5', '12A6', '12A7', '12A8',
];
// Verify count: 9 + 12 + 11 + 11 + 8 + 7 + 7 + 6 = 71 exact unique DB classes!

function inferDefaultSource(lopday: string): ReportSourceKey {
  if (['7A', '8A', '9A1', '9A2'].includes(lopday)) return 'THCS_6';
  if (['10A1', '10A2', '11A', '12A1', '12A2'].includes(lopday)) return 'THPT_6';
  if (/^[6-9]/.test(lopday)) return 'THCS_2';
  return 'THPT_2';
}

interface SessionSpec {
  email: string;
  thutrongtuan: number;
  buoihoc: 1 | 2;
  startTiet: number;
  count: 1 | 2;
  lopday: string;
}

/**
 * Exactly 97 teaching sessions = 178 periods across 8 teacher accounts & 71 unique DB classes:
 * - gavin:   9 double + 2 single = 11 sessions / 20 periods
 * - jordan: 12 double + 2 single = 14 sessions / 26 periods
 * - marcel: 12 double + 2 single = 14 sessions / 26 periods
 * - robert:  9 double + 2 single = 11 sessions / 20 periods
 * - ham:     9 double + 2 single = 11 sessions / 20 periods
 * - jason:  12 double + 2 single = 14 sessions / 26 periods
 * - thomas: 12 double + 2 single = 14 sessions / 26 periods
 * - michael: 6 double + 2 single =  8 sessions / 14 periods
 * Total: 81 double + 16 single = 97 sessions / 178 periods.
 *
 * Notice several 6-period special classes (7A, 8A, 9A1, 10A1, 11A, 12A1, 9A2, 10A2, 12A2)
 * are shared across two teachers so cross-teacher sequential tietkhdh continuity is real!
 */
const DEFAULT_SESSION_SPECS: SessionSpec[] = [
  // GAVIN (11 sessions / 20 periods) - THCS_6 + THCS_2
  { email: 'gavin@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 1, count: 2, lopday: '7A' },
  { email: 'gavin@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 3, count: 2, lopday: '6A1' },
  { email: 'gavin@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 2, startTiet: 1, count: 2, lopday: '6A2' },
  { email: 'gavin@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 1, startTiet: 1, count: 2, lopday: '8A' },
  { email: 'gavin@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 1, startTiet: 3, count: 2, lopday: '6A3' },
  { email: 'gavin@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 1, startTiet: 1, count: 2, lopday: '6A4' },
  { email: 'gavin@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 2, startTiet: 1, count: 2, lopday: '6A5' },
  { email: 'gavin@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 1, startTiet: 1, count: 2, lopday: '7A' },
  { email: 'gavin@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 1, startTiet: 3, count: 2, lopday: '6A6' },
  { email: 'gavin@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 1, count: 1, lopday: '6A7' },
  { email: 'gavin@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 2, count: 1, lopday: '6A8' },

  // JORDAN (14 sessions / 26 periods) - THPT_6 + THCS_6 + THPT_2
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 1, count: 2, lopday: '10A1' },
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 3, count: 2, lopday: '10A3' },
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 2, startTiet: 1, count: 2, lopday: '10A4' },
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 1, startTiet: 1, count: 2, lopday: '10A5' },
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 1, startTiet: 3, count: 2, lopday: '10A6' },
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 2, startTiet: 1, count: 2, lopday: '10A7' },
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 1, startTiet: 1, count: 2, lopday: '10A1' },
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 1, startTiet: 3, count: 2, lopday: '10A8' },
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 1, startTiet: 1, count: 2, lopday: '10A2' },
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 1, startTiet: 3, count: 2, lopday: '10A9' },
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 2, startTiet: 1, count: 2, lopday: '11A1' },
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 1, count: 2, lopday: '11A2' },
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 3, count: 1, lopday: '11A3' },
  { email: 'jordan@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 4, count: 1, lopday: '11A4' },

  // MARCEL (14 sessions / 26 periods) - THPT_6 + THPT_2 + cross-teacher 10A1/11A
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 1, count: 2, lopday: '11A' },
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 3, count: 2, lopday: '11A5' },
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 2, startTiet: 1, count: 2, lopday: '11A6' },
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 1, startTiet: 1, count: 2, lopday: '11A7' },
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 1, startTiet: 3, count: 2, lopday: '12A1' },
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 2, startTiet: 1, count: 2, lopday: '12A2' },
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 1, startTiet: 1, count: 2, lopday: '12A3' },
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 1, startTiet: 3, count: 2, lopday: '12A4' },
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 1, startTiet: 1, count: 2, lopday: '11A' },
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 1, startTiet: 3, count: 2, lopday: '12A5' },
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 2, startTiet: 1, count: 2, lopday: '10A1' }, // cross-teacher with jordan!
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 1, count: 2, lopday: '12A6' },
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 3, count: 1, lopday: '12A7' },
  { email: 'marcel@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 4, count: 1, lopday: '12A8' },

  // ROBERT (11 sessions / 20 periods) - THCS_2 + cross-teacher 7A
  { email: 'robert@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 1, count: 2, lopday: '6A9' },
  { email: 'robert@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 3, count: 2, lopday: '6A10' },
  { email: 'robert@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 1, startTiet: 1, count: 2, lopday: '6A11' },
  { email: 'robert@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 1, startTiet: 3, count: 2, lopday: '6A12' },
  { email: 'robert@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 1, startTiet: 1, count: 2, lopday: '7A' }, // cross-teacher with gavin!
  { email: 'robert@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 1, startTiet: 3, count: 2, lopday: '7A1' },
  { email: 'robert@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 2, startTiet: 1, count: 2, lopday: '7A2' },
  { email: 'robert@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 1, startTiet: 1, count: 2, lopday: '7A3' },
  { email: 'robert@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 2, startTiet: 1, count: 2, lopday: '7A4' },
  { email: 'robert@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 1, count: 1, lopday: '7A5' },
  { email: 'robert@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 2, count: 1, lopday: '7A6' },

  // HAM (11 sessions / 20 periods) - THCS_2 + cross-teacher 8A
  { email: 'ham@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 1, count: 2, lopday: '7A7' },
  { email: 'ham@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 3, count: 2, lopday: '7A8' },
  { email: 'ham@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 1, startTiet: 1, count: 2, lopday: '7A9' },
  { email: 'ham@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 2, startTiet: 1, count: 2, lopday: '7A10' },
  { email: 'ham@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 1, startTiet: 1, count: 2, lopday: '7A11' },
  { email: 'ham@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 1, startTiet: 3, count: 2, lopday: '8A' }, // cross-teacher with gavin!
  { email: 'ham@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 1, startTiet: 1, count: 2, lopday: '8A1' },
  { email: 'ham@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 1, startTiet: 3, count: 2, lopday: '8A2' },
  { email: 'ham@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 2, startTiet: 1, count: 2, lopday: '8A3' },
  { email: 'ham@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 1, count: 1, lopday: '8A4' },
  { email: 'ham@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 2, count: 1, lopday: '8A5' },

  // JASON (14 sessions / 26 periods) - THCS_6 + THCS_2
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 1, count: 2, lopday: '8A6' },
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 3, count: 2, lopday: '8A7' },
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 2, startTiet: 1, count: 2, lopday: '8A8' },
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 1, startTiet: 1, count: 2, lopday: '8A9' },
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 1, startTiet: 3, count: 2, lopday: '8A10' },
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 2, startTiet: 1, count: 2, lopday: '8A11' },
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 1, startTiet: 1, count: 2, lopday: '9A1' },
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 1, startTiet: 3, count: 2, lopday: '9A2' },
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 1, startTiet: 1, count: 2, lopday: '9A3' },
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 1, startTiet: 3, count: 2, lopday: '9A4' },
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 2, startTiet: 1, count: 2, lopday: '9A5' },
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 1, count: 2, lopday: '9A1' },
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 3, count: 1, lopday: '9A6' },
  { email: 'jason@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 4, count: 1, lopday: '9A7' },

  // THOMAS (14 sessions / 26 periods) - THCS_2 + THPT_6 + cross-teacher 9A1/12A1
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 1, count: 2, lopday: '9A8' },
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 1, startTiet: 3, count: 2, lopday: '9A9' },
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 2, startTiet: 1, count: 2, lopday: '9A10' },
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 1, startTiet: 1, count: 2, lopday: '9A2' }, // cross-teacher with jason
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 2, startTiet: 1, count: 2, lopday: '10A2' }, // cross-teacher with jordan
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 1, startTiet: 1, count: 2, lopday: '12A1' }, // cross-teacher with marcel
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 2, startTiet: 1, count: 2, lopday: '12A2' }, // cross-teacher with marcel
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 1, startTiet: 1, count: 2, lopday: '9A1' }, // cross-teacher with jason
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 2, startTiet: 1, count: 2, lopday: '11A' }, // cross-teacher with marcel
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 1, startTiet: 1, count: 2, lopday: '10A2' },
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 2, startTiet: 1, count: 2, lopday: '12A2' },
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 2, startTiet: 3, count: 2, lopday: '9A2' },
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 7, buoihoc: 1, startTiet: 1, count: 1, lopday: '12A1' },
  { email: 'thomas@lomonoxop.edu.vn', thutrongtuan: 7, buoihoc: 1, startTiet: 2, count: 1, lopday: '8A' },

  // MICHAEL (8 sessions / 14 periods) - THCS_2 + THPT_2 + THCS_6
  { email: 'michael@lomonoxop.edu.vn', thutrongtuan: 2, buoihoc: 2, startTiet: 3, count: 2, lopday: '6A7' },
  { email: 'michael@lomonoxop.edu.vn', thutrongtuan: 3, buoihoc: 2, startTiet: 3, count: 2, lopday: '6A8' },
  { email: 'michael@lomonoxop.edu.vn', thutrongtuan: 4, buoihoc: 2, startTiet: 3, count: 2, lopday: '7A5' },
  { email: 'michael@lomonoxop.edu.vn', thutrongtuan: 5, buoihoc: 2, startTiet: 3, count: 2, lopday: '7A6' },
  { email: 'michael@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 2, startTiet: 3, count: 2, lopday: '8A4' },
  { email: 'michael@lomonoxop.edu.vn', thutrongtuan: 6, buoihoc: 2, startTiet: 5, count: 2, lopday: '8A5' },
  { email: 'michael@lomonoxop.edu.vn', thutrongtuan: 7, buoihoc: 1, startTiet: 3, count: 1, lopday: '11A3' },
  { email: 'michael@lomonoxop.edu.vn', thutrongtuan: 7, buoihoc: 1, startTiet: 4, count: 1, lopday: '12A7' },
];

export function buildDefaultTkb(): TkbEntry[] {
  const teacherMap = new Map(DEFAULT_TEACHERS.map((t) => [t.email, t.displayName]));
  const entries: TkbEntry[] = [];
  let seq = 1;
  for (const spec of DEFAULT_SESSION_SPECS) {
    for (let i = 0; i < spec.count; i++) {
      const tiethoc = spec.startTiet + i;
      entries.push({
        id: `tkb_${String(seq++).padStart(3, '0')}`,
        emailgvbaogiang: spec.email,
        tengvxeploai: teacherMap.get(spec.email) ?? spec.email,
        thutrongtuan: spec.thutrongtuan,
        buoihoc: spec.buoihoc,
        tiethoc,
        lopday: spec.lopday,
        nguon_mac_dinh: inferDefaultSource(spec.lopday),
      });
    }
  }
  return entries;
}

export function getDefaultWeekSchedules(): WeekSchedule[] {
  // Tuần 1 starts Monday 31/08/2026 -> Tuần 17 starts Monday 21/12/2026 -> Tuần 18 starts 28/12/2026
  const startMs = Date.UTC(2026, 7, 31); // 31/08/2026 (Monday)
  const weeks: WeekSchedule[] = [];
  for (let w = 1; w <= 35; w++) {
    const dt = new Date(startMs + (w - 1) * 7 * 86400_000);
    const dd = String(dt.getUTCDate()).padStart(2, '0');
    const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
    const yyyy = dt.getUTCFullYear();
    weeks.push({
      tuanhoc: w,
      namhoc: 2026,
      ngayThu2: `${dd}/${mm}/${yyyy}`,
      ghiChu: w === 17 ? 'Tuần kiểm tra mẫu (có buổi nghỉ & 2 tiết liền)' : w === 18 ? 'Tuần cuối năm 2026 / đầu 2027' : '',
    });
  }
  return weeks;
}

export function buildDefaultMilestones(): MilestoneRecord[] {
  // Realistic milestones chốt hết Tuần 16:
  // 6-period classes ~90-96, 2-period classes ~30-32
  // Intentionally leave '12A8' at 0 so the UI showcases the "lớp thiếu mốc tietkhdh = 0" KPI & preflight alert clearly!
  return ALL_71_CLASSES.map((lopday, idx) => {
    const is6 = ['7A', '8A', '9A1', '9A2', '10A1', '10A2', '11A', '12A1', '12A2'].includes(lopday);
    if (lopday === '12A8') {
      return {
        lopday,
        tiet_chot_tuan_truoc: 0,
        tuan_chot: 0,
        ghi_chu: 'Chưa cập nhật mốc tuần 16',
      };
    }
    return {
      lopday,
      tiet_chot_tuan_truoc: is6 ? 90 + (idx % 5) : 30 + (idx % 3),
      tuan_chot: 16,
      ghi_chu: is6 ? 'Lớp tăng cường 6 tiết/tuần' : 'Lớp tiêu chuẩn 2 tiết/tuần',
    };
  });
}

export function createInitialAppState(): AppPersistedState {
  return {
    version: 1,
    teachers: DEFAULT_TEACHERS.map((t) => ({ ...t })),
    tkb: buildDefaultTkb(),
    classMappings: DEFAULT_CLASS_MAPPINGS.map((m) => ({ ...m })),
    ignoredClasses: [...DEFAULT_IGNORED_CLASSES],
    weekSchedules: getDefaultWeekSchedules(),
    reportSources: DEFAULT_REPORT_SOURCES.map((s) => ({ ...s })),
    milestones: buildDefaultMilestones(),
    selectedWeek: 17,
    scanCommentForAbsence: false,
    overridesByWeek: {},
    uploadedSourcesByWeek: {},
    ebmSummary: null,
    snapshots: [],
  };
}
