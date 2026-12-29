import { buildParentMessage, getBookCode, parseLessonRefs } from './parentMessage';
import { decryptConfig, encryptConfig, pickSharedConfig } from './sharedConfig';
import test from 'node:test';
import assert from 'node:assert/strict';
import {
  ALL_71_CLASSES,
  buildDefaultMilestones,
  buildDefaultTkb,
  DEFAULT_CLASS_MAPPINGS,
  DEFAULT_IGNORED_CLASSES,
  DEFAULT_TEACHERS,
  getDefaultWeekSchedules,
} from '../data/defaults';
import { buildSampleEbmMatrix, buildSampleWeeklySources } from '../data/samples';
import {
  buildTitleId,
  cleanTextForSharePoint,
  createClassMapper,
  detectWeekTabName,
  extractWeekNumberFromTabName,
  inferWeekNumberFromDate,
  isNtContinuationRow,
  isClassAbsent,
  normalizeClassName,
  normalizeDateDDMMYYYY,
} from './normalizers';
import {
  CellMatrix,
  detectReportLayout,
  detectUploadedFileKind,
  extractClassesFromMatrix,
  isPlausibleClassToken,
  parseEbmMatrix,
  parseWeeklyReportMatrix,
} from './parsers';
import { tryTranslateLocally } from './localTranslator';
import {
  buildProcessedWeek,
  buildTsvText,
  filterAndSortExportRows,
  lockWeekSnapshot,
  runPreflightChecks,
} from './engine';
import {
  buildDefaultRoster,
  buildDefaultTargetReports,
  buildDefaultTeacherInputs,
  buildDemoStationSessions,
  buildScheduledPlaceholderSessionsForDate,
  buildTargetReportMatrix,
  createDefaultStationState,
  createNewTargetReport,
  createNewTeacherInput,
  createOccurrenceCounter,
  deriveClassPrefixesFromReport,
  sessionMergeKey,
  sessionOccurrence,
  extractClassProfilesFromSessions,
  extractTeacherNameFromSheetTitle,
  inferColumnFieldFromHeader,
  inferTargetReportId,
  isPlaceholderTeacherName,
  isSafeGoogleSheetsUrl,
  matrixToTsv,
  mergeMaterialWithSemesterProfile,
  normalizeStudentPronounsVi,
  parseBulkSheetUrls,
  parseClassProfilesRows,
} from './stationEngine';
import { auditTietKhdh } from './khdhAudit';
import { SHAREPOINT_CORE_16_COLUMNS } from '../types';

test('Case 1: Class normalization & filtering "nt" continuation rows', () => {
  assert.equal(normalizeClassName('2026LM_9OEA1'), '9OEA_1');
  assert.equal(normalizeClassName('2026LM_12OEA-2'), '12OEA_2');
  assert.equal(normalizeClassName('2026lm_12OEA 1'), '12OEA_1');
  assert.equal(normalizeClassName('A1(7A,8A)'), 'A1');
  assert.equal(normalizeClassName(' 2026LM_9OEA 2 (chiều) '), '9OEA_2');

  assert.equal(isNtContinuationRow('nt', '', ''), true);
  assert.equal(isNtContinuationRow(' NT ', '', ''), true);
  assert.equal(isNtContinuationRow('nt', 'Workbook p.12', ''), false);
  assert.equal(isNtContinuationRow('nt', '', 'Good focus'), false);
  assert.equal(isNtContinuationRow('Unit 4 Speaking', '', ''), false);

  // Full Stage 1 EBM parser test
  const ebmSummary = parseEbmMatrix(buildSampleEbmMatrix('21/12/2026'), 'maunhatky.xlsx', 'Nhat_Ky_EBM');
  assert.equal(ebmSummary.filteredNtRows, 2);
  assert.equal(ebmSummary.totalDataRows, 10);
  assert.equal(ebmSummary.keptRows, 8);
  assert.equal(ebmSummary.rows[0].classNameNormalized, '9OEA_1');
  assert.equal(ebmSummary.rows[2].classNameNormalized, '12OEA_2');
  assert.equal(ebmSummary.rows[4].classNameNormalized, 'A1');
  assert.equal(ebmSummary.rows[5].ngayHoc, '21/12/2026');
});

test('Case 2: Auto-detect THCS_6 horizontal vs vertical with fill-down merged cells & typo tab regex', () => {
  assert.equal(detectWeekTabName(['Tổng hợp', 'Tuân 17', 'Tuần 170'], 17), 'Tuân 17');
  assert.equal(detectWeekTabName(['Summary', 'Tuần 18', 'tuan17'], 17), 'tuan17');
  assert.equal(detectWeekTabName(['Tuần 170'], 17), null);

  const horizontalMatrix: CellMatrix = [
    ['BÁO CÁO TUẦN 17'],
    ['Lớp/Ngày học', 'A3/21/12/2026', '9OEA_1/23/12/2026'],
    ['Giáo trình', 'IELTS Mindset 2', 'IELTS Mindset 2'],
    ['Nội dung bài học', 'Unit 5 Reading', 'Unit 6 Listening'],
    ['BTVN', 'WB p.12', 'WB p.14'],
    ['Nhận xét giáo viên', 'Great participation', 'Needs listening practice'],
  ];
  assert.equal(detectReportLayout(horizontalMatrix).layout, 'horizontal');
  const hRes = parseWeeklyReportMatrix(horizontalMatrix, 'THCS_6', 'Tuân 17');
  assert.equal(hRes.layout, 'horizontal');
  assert.equal(hRes.records.length, 2);
  assert.equal(hRes.records[0].tenLopBaoCao, 'A3');
  assert.equal(hRes.records[0].ngayHoc, '21/12/2026');
  assert.equal(hRes.records[1].lookupKey, '9OEA_1|23/12/2026');

  const verticalMatrix: CellMatrix = [
    ['BÁO CÁO TUẦN 17'],
    ['Lớp', 'Ngày học', 'Giáo trình', 'Nội dung bài học', 'BTVN', 'Nhận xét giáo viên'],
    ['A3', '21/12/2026', 'Mindset 2', 'Lesson 1', 'Ex 1', 'Good'],
    ['', '23/12/2026', 'Mindset 2', 'Lesson 2', 'Ex 2', 'Active'], // blank class cell -> fill-down A3!
    ['A1', '22/12/2026', 'Solutions', 'Speaking', '', 'Nice'],
  ];
  assert.equal(detectReportLayout(verticalMatrix).layout, 'vertical');
  const vRes = parseWeeklyReportMatrix(verticalMatrix, 'THCS_6', 'Tuần 17');
  assert.equal(vRes.layout, 'vertical');
  assert.equal(vRes.records.length, 3);
  assert.equal(vRes.records[1].tenLopBaoCao, 'A3');
  assert.equal(vRes.records[1].lookupKey, 'A3|23/12/2026');
});

test('Case 3: All 9 special class mappings & ignoring 5 external classes', () => {
  const mapper = createClassMapper(DEFAULT_CLASS_MAPPINGS);
  const expectedPairs: Array<[string, string]> = [
    ['11A', 'D1'],
    ['10A1', 'D2'],
    ['10A2', 'D3'],
    ['12A1', '12OEA_1'],
    ['12A2', '12OEA_2'],
    ['9A1', '9OEA_1'],
    ['9A2', '9OEA_2'],
    ['8A', 'A1'],
    ['7A', 'A3'],
  ];
  assert.equal(DEFAULT_CLASS_MAPPINGS.length, 9);
  for (const [db, rep] of expectedPairs) {
    assert.equal(mapper.toReportName(db), rep);
    assert.equal(mapper.toDbName(rep), db);
  }
  assert.equal(mapper.toReportName('6A1'), '6A1');
  assert.deepEqual(DEFAULT_IGNORED_CLASSES, ['12OEA_3', '9OEA_3', 'A2', 'D4', 'D5']);

  const week17 = getDefaultWeekSchedules().find((w) => w.tuanhoc === 17)!;
  const result = buildProcessedWeek({
    tkb: buildDefaultTkb(),
    classMappings: DEFAULT_CLASS_MAPPINGS,
    ignoredClasses: DEFAULT_IGNORED_CLASSES,
    weekSchedule: week17,
    milestones: buildDefaultMilestones(),
    uploadedSources: buildSampleWeeklySources(17, week17.ngayThu2),
    overrides: {},
    scanCommentForAbsence: false,
  });
  // Ignored 12OEA_3 must NOT show up in reportOnlyClasses warning, while extra 10B9 MUST!
  assert.equal(result.kpis.reportOnlyClasses.includes('12OEA_3'), false);
  assert.equal(result.kpis.reportOnlyClasses.includes('10B9'), true);
  assert.equal(result.kpis.ignoredMatchesCount, 1);
});

test('Case 4: Absence regex, comment scope toggle & seamless tietkhdh continuity', () => {
  const week17 = getDefaultWeekSchedules().find((w) => w.tuanhoc === 17)!;
  const sources = buildSampleWeeklySources(17, week17.ngayThu2);
  const tkb = buildDefaultTkb();
  const milestones = buildDefaultMilestones();

  // Default: scan ONLY tenbaihoc
  const resDefault = buildProcessedWeek({
    tkb,
    classMappings: DEFAULT_CLASS_MAPPINGS,
    ignoredClasses: DEFAULT_IGNORED_CLASSES,
    weekSchedule: week17,
    milestones,
    uploadedSources: sources,
    overrides: {},
    scanCommentForAbsence: false,
  });

  // 10A3 has "Lớp nghỉ do trùng lịch kiểm tra giữa HK1" in tenbaihoc -> must be Nghỉ, blank tietkhdh
  const r10A3 = resDefault.rows.filter((r) => r.lopday === '10A3');
  assert.equal(r10A3.length, 2);
  assert.equal(r10A3[0].trang_thai_bao_cao, 'Nghỉ');
  assert.equal(r10A3[0].tietkhdh, '');
  assert.equal(r10A3[0].xeploai, '');
  assert.equal(r10A3[0].tongdiem, '');
  assert.equal(r10A3[0].ngayghisodaubai, '');

  // 6A1 has "Học sinh Nam xin nghỉ ốm" ONLY in nhanxetcuagv -> stays Có báo cáo!
  const r6A1 = resDefault.rows.filter((r) => r.lopday === '6A1');
  assert.equal(r6A1[0].trang_thai_bao_cao, 'Có báo cáo');
  assert.notEqual(r6A1[0].tietkhdh, '');

  // Override 10A3 first period to force_on ("Dạy bù / Vẫn tính") -> becomes Có báo cáo, gets base+1!
  const base10A3 = milestones.find((m) => m.lopday === '10A3')!.tiet_chot_tuan_truoc;
  const resOverride = buildProcessedWeek({
    tkb,
    classMappings: DEFAULT_CLASS_MAPPINGS,
    ignoredClasses: DEFAULT_IGNORED_CLASSES,
    weekSchedule: week17,
    milestones,
    uploadedSources: sources,
    overrides: { [r10A3[0].id]: 'force_on' },
    scanCommentForAbsence: false,
  });
  const r10A3After = resOverride.rows.filter((r) => r.lopday === '10A3');
  assert.equal(r10A3After[0].trang_thai_bao_cao, 'Có báo cáo');
  assert.equal(r10A3After[0].tietkhdh, base10A3 + 1);
  assert.equal(r10A3After[1].trang_thai_bao_cao, 'Nghỉ');
  assert.equal(r10A3After[1].tietkhdh, '');

  // Also check Title formula example: 2026172217A
  assert.equal(buildTitleId(2026, 17, 2, 2, 1, '7A'), '2026172217A');
});

test('Case 5: Double consecutive periods share content & comment, increment tietkhdh +1/+2, cross-teacher continuity', () => {
  const week17 = getDefaultWeekSchedules().find((w) => w.tuanhoc === 17)!;
  const milestones = buildDefaultMilestones();
  const res = buildProcessedWeek({
    tkb: buildDefaultTkb(),
    classMappings: DEFAULT_CLASS_MAPPINGS,
    ignoredClasses: DEFAULT_IGNORED_CLASSES,
    weekSchedule: week17,
    milestones,
    uploadedSources: buildSampleWeeklySources(17, week17.ngayThu2),
    overrides: {},
    scanCommentForAbsence: false,
  });

  // 10A1 Wednesday morning periods 1-2 (jordan)
  const wed10A1 = res.rows.filter((r) => r.lopday === '10A1' && r.thutrongtuan === 4 && r.buoihoc === 1);
  assert.equal(wed10A1.length, 2);
  assert.equal(wed10A1[0].tenbaihoc, wed10A1[1].tenbaihoc);
  assert.equal(wed10A1[0].nhanxetcuagv, wed10A1[1].nhanxetcuagv);
  assert.equal(Number(wed10A1[1].tietkhdh), Number(wed10A1[0].tietkhdh) + 1);

  // Cross-teacher continuity on 10A1: jordan (Mon & Wed -> +1,+2,+3,+4) then marcel (Fri afternoon -> +5,+6)!
  const all10A1 = res.rows.filter((r) => r.lopday === '10A1');
  const base10A1 = milestones.find((m) => m.lopday === '10A1')!.tiet_chot_tuan_truoc;
  assert.equal(all10A1.length, 6);
  assert.deepEqual(
    all10A1.map((r) => r.tietkhdh),
    [base10A1 + 1, base10A1 + 2, base10A1 + 3, base10A1 + 4, base10A1 + 5, base10A1 + 6]
  );
  assert.equal(all10A1[0].emailgvxeploai, 'jordan@lomonoxop.edu.vn');
  assert.equal(all10A1[4].emailgvxeploai, 'marcel@lomonoxop.edu.vn');
});

test('Case 6: All 4 sort modes preserve exact row count & sort real dd/mm/yyyy dates', () => {
  const week17 = getDefaultWeekSchedules().find((w) => w.tuanhoc === 17)!;
  const res = buildProcessedWeek({
    tkb: buildDefaultTkb(),
    classMappings: DEFAULT_CLASS_MAPPINGS,
    ignoredClasses: DEFAULT_IGNORED_CLASSES,
    weekSchedule: week17,
    milestones: buildDefaultMilestones(),
    uploadedSources: buildSampleWeeklySources(17, week17.ngayThu2),
    overrides: {},
    scanCommentForAbsence: false,
  });

  const modes = [
    'title_asc',
    'weekday_session_period',
    'date_session_period',
    'class_weekday_period',
  ] as const;

  for (const mode of modes) {
    const out = filterAndSortExportRows(res.rows, 'ALL', 'all', mode);
    assert.equal(out.length, 178, `Sort mode ${mode} must preserve all 178 rows`);
  }

  // Real date sort check across year boundary (28/12/2026 < 04/01/2027)
  const synthetic = [
    { ...res.rows[0], id: 'd1', ngayThucHien: '04/01/2027', dateSortKey: 20270104 },
    { ...res.rows[1], id: 'd2', ngayThucHien: '28/12/2026', dateSortKey: 20261228 },
  ];
  const sortedByDate = filterAndSortExportRows(synthetic, 'ALL', 'all', 'date_session_period');
  assert.equal(sortedByDate[0].ngayThucHien, '28/12/2026');
  assert.equal(sortedByDate[1].ngayThucHien, '04/01/2027');
});

test('Case 7: Multi-line text cleaning & single-line TSV clipboard export', () => {
  const cleaned = cleanTextForSharePoint('Dòng 1\r\n\r\nDòng 2   thừa\nDòng 3\tTab');
  assert.equal(cleaned, 'Dòng 1 | Dòng 2 thừa | Dòng 3 Tab');
  assert.equal(normalizeDateDDMMYYYY('2026-12-21'), '21/12/2026');
  assert.equal(normalizeDateDDMMYYYY('5/1/2027'), '05/01/2027');

  const week17 = getDefaultWeekSchedules().find((w) => w.tuanhoc === 17)!;
  const res = buildProcessedWeek({
    tkb: buildDefaultTkb(),
    classMappings: DEFAULT_CLASS_MAPPINGS,
    ignoredClasses: DEFAULT_IGNORED_CLASSES,
    weekSchedule: week17,
    milestones: buildDefaultMilestones(),
    uploadedSources: buildSampleWeeklySources(17, week17.ngayThu2),
    overrides: {},
    scanCommentForAbsence: false,
  });

  const reported = filterAndSortExportRows(res.rows, 'gavin@lomonoxop.edu.vn', 'reported_only', 'title_asc');
  const tsv = buildTsvText(reported, SHAREPOINT_CORE_16_COLUMNS);
  assert.equal(tsv.split('\n').length, reported.length);
  assert.equal(tsv.includes('\r'), false);

  const issues = runPreflightChecks(res.rows, res.kpis);
  assert.equal(issues.some((i) => i.category === 'newline'), false);
  assert.equal(issues.some((i) => i.category === 'duplicate_title'), false);
});

test('Case 8: Exact 178 periods / 97 sessions / 71 DB classes across 8 teachers & milestone lock preserves absent classes', () => {
  const tkb = buildDefaultTkb();
  assert.equal(tkb.length, 178);

  const uniqueClasses = new Set(tkb.map((t) => t.lopday));
  assert.equal(uniqueClasses.size, 71);
  for (const cls of ALL_71_CLASSES) {
    assert.equal(uniqueClasses.has(cls), true, `Missing class ${cls} from default TKB`);
  }

  for (const t of DEFAULT_TEACHERS) {
    const tPeriods = tkb.filter((x) => x.emailgvbaogiang === t.email);
    const tSessions = new Set(tPeriods.map((x) => `${x.thutrongtuan}|${x.buoihoc}|${x.lopday}`));
    assert.equal(tPeriods.length, t.expectedPeriods, `${t.email} periods mismatch`);
    assert.equal(tSessions.size, t.expectedSessions, `${t.email} sessions mismatch`);
  }

  const week17 = getDefaultWeekSchedules().find((w) => w.tuanhoc === 17)!;
  const milestones = buildDefaultMilestones();
  const res = buildProcessedWeek({
    tkb,
    classMappings: DEFAULT_CLASS_MAPPINGS,
    ignoredClasses: DEFAULT_IGNORED_CLASSES,
    weekSchedule: week17,
    milestones,
    uploadedSources: buildSampleWeeklySources(17, week17.ngayThu2),
    overrides: {},
    scanCommentForAbsence: false,
  });

  assert.equal(res.kpis.totalPeriods, 178);
  assert.equal(res.kpis.totalSessions, 97);

  const snap = lockWeekSnapshot(res.rows, milestones, week17, 'Test snapshot');
  // 12A6 is absent ALL week -> milestone MUST remain identical to previous!
  const old12A6 = milestones.find((m) => m.lopday === '12A6')!;
  const new12A6 = snap.updatedMilestones.find((m) => m.lopday === '12A6')!;
  assert.equal(new12A6.tiet_chot_tuan_truoc, old12A6.tiet_chot_tuan_truoc);
  assert.equal(new12A6.tuan_chot, old12A6.tuan_chot);

  // 10A1 had 6 reported periods -> milestone increases by exactly 6!
  const old10A1 = milestones.find((m) => m.lopday === '10A1')!;
  const new10A1 = snap.updatedMilestones.find((m) => m.lopday === '10A1')!;
  assert.equal(new10A1.tiet_chot_tuan_truoc, old10A1.tiet_chot_tuan_truoc + 6);
  assert.equal(new10A1.tuan_chot, 17);
});

test('Case 9: KHDH Audit verifies conservation math, multi-teacher continuity, absent blankness & catches missing/corrupted tietkhdh', () => {
  const week17 = getDefaultWeekSchedules().find((w) => w.tuanhoc === 17)!;
  const milestones = buildDefaultMilestones();
  const res = buildProcessedWeek({
    tkb: buildDefaultTkb(),
    classMappings: DEFAULT_CLASS_MAPPINGS,
    ignoredClasses: DEFAULT_IGNORED_CLASSES,
    weekSchedule: week17,
    milestones,
    uploadedSources: buildSampleWeeklySources(17, week17.ngayThu2),
    overrides: {},
    scanCommentForAbsence: false,
  });

  const audit = auditTietKhdh(res.rows, milestones);
  assert.equal(audit.totalClasses, 71);
  assert.equal(audit.errorClasses, 0);
  assert.equal(audit.missingMilestoneClasses, 1); // 12A8 intentionally starts at 0
  assert.equal(audit.validClasses, 70);
  assert.equal(audit.multiTeacherAllContinuous, true);
  assert.equal(audit.absentRowsBlankVerified, true);

  // Verify 10A1 audit trail (2 teachers: jordan + marcel, 6 continuous periods)
  const a10A1 = audit.items.find((i) => i.lopday === '10A1')!;
  assert.equal(a10A1.verdict, 'valid');
  assert.equal(a10A1.isMultiTeacher, true);
  assert.equal(a10A1.mocTuanTruoc + a10A1.reportedCount, a10A1.tietCuoiMoi);
  assert.equal(a10A1.actualSequence.length, 6);

  // Fixing 12A8 milestone to 30 turns all 71/71 classes valid!
  const fixedMs = milestones.map((m) =>
    m.lopday === '12A8' ? { ...m, tiet_chot_tuan_truoc: 30, tuan_chot: 16 } : m
  );
  const resFixed = buildProcessedWeek({
    tkb: buildDefaultTkb(),
    classMappings: DEFAULT_CLASS_MAPPINGS,
    ignoredClasses: DEFAULT_IGNORED_CLASSES,
    weekSchedule: week17,
    milestones: fixedMs,
    uploadedSources: buildSampleWeeklySources(17, week17.ngayThu2),
    overrides: {},
    scanCommentForAbsence: false,
  });
  const auditFixed = auditTietKhdh(resFixed.rows, fixedMs);
  assert.equal(auditFixed.validClasses, 71);
  assert.equal(auditFixed.missingMilestoneClasses, 0);

  // Tampering with one row's tietkhdh MUST be caught as an error!
  const tamperedRows = resFixed.rows.map((r) =>
    r.lopday === '10A1' && r.thutrongtuan === 4 && r.tiethoc === 2 ? { ...r, tietkhdh: 999 } : r
  );
  const auditTampered = auditTietKhdh(tamperedRows, fixedMs);
  assert.equal(auditTampered.errorClasses, 1);
  assert.equal(auditTampered.items[0].lopday, '10A1');
  assert.equal(auditTampered.items[0].verdict, 'error');
});

test('Case 10: Auto-classify uploaded files into EBM / THCS_2 / THCS_6 / THPT_2 / THPT_6', () => {
  assert.equal(detectUploadedFileKind('maunhatky_t17.xlsx', ['Nhat_Ky_EBM'], []), 'EBM');
  assert.equal(detectUploadedFileKind('BaoCao_THCS_6_T17.xlsx', ['Tuần 17'], []), 'THCS_6');
  assert.equal(detectUploadedFileKind('BaoCao_THPT_2_T17.xlsx', ['Tuần 17'], []), 'THPT_2');
  // By content even with generic filename
  assert.equal(
    detectUploadedFileKind('file_a.xlsx', ['Tuần 17'], [['Lớp/Ngày học', 'A3/21/12/2026']]),
    'THCS_6'
  );
  assert.equal(
    detectUploadedFileKind('file_b.xlsx', ['Tuần 17'], [['Tên lớp/Class', 'Date/ Ngày học', 'Teaching Notes']]),
    'THPT_6'
  );
});

test('Case 11: Station exact-format output (excludes helper cols), header inference & safe Google Sheets URL check', () => {
  const reports = buildDefaultTargetReports();
  const sessions = buildDemoStationSessions();

  // Vertical format (BC 01) — displays 8 cols on UI (with origComment & aiComment) but exports ONLY 6 report cols!
  const bc01 = reports.find((r) => r.id === 'bc_01')!;
  assert.equal(bc01.columns.length, 8);
  assert.equal(bc01.columns[5].field, 'comment');
  assert.equal(bc01.columns[6].field, 'origComment');
  assert.equal(bc01.columns[7].field, 'aiComment');

  const s6a1 = sessions.filter((s) => s.className === '6A1');
  const vMatrix = buildTargetReportMatrix(bc01, s6a1, true);
  assert.equal(vMatrix.length, 2);
  assert.deepEqual(vMatrix[0], ['Lớp', 'Ngày học', 'Giáo trình', 'Nội dung bài học', 'BTVN', 'Nhận xét giáo viên']);
  assert.equal(vMatrix[1][0], '6A1');
  assert.equal(vMatrix[1][1], '22/12/2026');

  // Explicit horizontal export still works if a report is configured horizontal
  const bc02Horiz = { ...reports.find((r) => r.id === 'bc_02')!, layout: 'horizontal' as const };
  const sA1 = sessions.filter((s) => s.className === 'A1');
  const hMatrix = buildTargetReportMatrix(bc02Horiz, sA1, true);
  assert.equal(hMatrix[0][0], 'Lớp/Ngày học');
  assert.equal(hMatrix[0][1], 'A1/22/12/2026');
  const tsv = matrixToTsv(hMatrix);
  assert.ok(tsv.includes('Lớp/Ngày học\tA1/22/12/2026'));

  // Default roster starts empty so AI never fabricates surnames
  assert.equal(buildDefaultRoster().length, 0);

  // Header inference
  assert.equal(inferColumnFieldFromHeader('Teaching Notes/ Nội dung giảng dạy'), 'teachingNotes');
  assert.equal(inferColumnFieldFromHeader("Teacher's comment/ Nhận xét giáo viên"), 'comment');
  assert.equal(inferColumnFieldFromHeader('Date/ Ngày học'), 'date');

  // Safe URL validation
  assert.equal(isSafeGoogleSheetsUrl('https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz/edit'), true);
  assert.equal(isSafeGoogleSheetsUrl('javascript:alert(1)'), false);
  assert.equal(isSafeGoogleSheetsUrl('http://127.0.0.1:3000/spreadsheets/d/abc'), false);
  assert.equal(isSafeGoogleSheetsUrl('https://evil.example.com/spreadsheets/d/abc'), false);
});

test('Case 12: Strip Pri/Pri&Sec teacher prefixes, hidden/reordered columns, and scheduled classes per date', () => {
  assert.equal(extractTeacherNameFromSheetTitle('2026-2027_Teaching_Log_Teacher_Gavin'), 'Gavin');
  assert.equal(extractTeacherNameFromSheetTitle('Pri&Sec_Teacher_Jordan'), 'Jordan');
  assert.equal(extractTeacherNameFromSheetTitle('Pri & Sec - Marcel (2026-2027)'), 'Marcel');
  assert.equal(extractTeacherNameFromSheetTitle('Pri - Robert Log'), 'Robert');
  assert.equal(extractTeacherNameFromSheetTitle('Pri/Sec Ham'), 'Ham');

  const reports = buildDefaultTargetReports();
  const sessions = buildDemoStationSessions();

  // Vertical report with hidden column ("Giáo trình") + swapped order ("Ngày học" before "Lớp")
  const bc01 = reports.find((r) => r.id === 'bc_01')!;
  const customVertical = {
    ...bc01,
    columns: [
      bc01.columns[1],
      bc01.columns[0],
      { ...bc01.columns[2], hidden: true },
      bc01.columns[3],
      bc01.columns[5],
      bc01.columns[6], // origComment -> excluded from export
      bc01.columns[7], // aiComment -> excluded from export
    ],
  };
  const s6a1 = sessions.filter((s) => s.className === '6A1');
  const vMat = buildTargetReportMatrix(customVertical, s6a1, true);
  assert.deepEqual(vMat[0], ['Ngày học', 'Lớp', 'Nội dung bài học', 'Nhận xét giáo viên']);
  assert.equal(vMat[1][0], '22/12/2026');
  assert.equal(vMat[1][1], '6A1');

  // Scheduled classes for Tuesday 22/12/2026 include missing classes not yet in demo sessions
  const placeholders = buildScheduledPlaceholderSessionsForDate('22/12/2026', reports, sessions);
  assert.ok(placeholders.length > 0);
  // Already-present classes (like A1, 6A1) must NOT be duplicated in placeholders
  assert.equal(placeholders.some((p) => p.className === '6A1'), false);
});

test('Case 13: Vietnamese student pronoun normalization never prepends Con before names and replaces em/bạn with con', () => {
  // Never prepend Con / Bạn / Em before a student name
  assert.equal(
    normalizeStudentPronounsVi('Con Khang và con Bảo Châu tích cực tham gia.'),
    'Khang và Bảo Châu tích cực tham gia.'
  );
  assert.equal(
    normalizeStudentPronounsVi('Bạn Minh làm bài tốt, em nên phát biểu to hơn.'),
    'Minh làm bài tốt, con nên phát biểu to hơn.'
  );
  // Standalone pronoun replacement preserving capitalization
  assert.equal(normalizeStudentPronounsVi('Em nên cố gắng hơn.'), 'Con nên cố gắng hơn.');
  assert.equal(normalizeStudentPronounsVi('Bạn cần ôn thêm từ vựng.'), 'Con cần ôn thêm từ vựng.');
  assert.equal(
    normalizeStudentPronounsVi('Các bạn tham gia sôi nổi, các em hoàn thành sớm.'),
    'Các con tham gia sôi nổi, các con hoàn thành sớm.'
  );
  assert.equal(
    normalizeStudentPronounsVi('Minh làm bài nhanh và cậu ấy hỗ trợ bạn bè trong nhóm.'),
    'Minh làm bài nhanh và con hỗ trợ bạn bè trong nhóm.'
  );
  assert.equal(
    normalizeStudentPronounsVi('Các con Khánh An và Quang Huy thuyết trình ngắn tự tin.'),
    'Khánh An và Quang Huy thuyết trình ngắn tự tin.'
  );
  assert.equal(
    normalizeStudentPronounsVi('Con Khánh An và con Quang Huy phát âm rõ ràng.'),
    'Khánh An và Quang Huy phát âm rõ ràng.'
  );
});

test('Case 14: Exact class-to-report matching, numeric boundary safety, bilingual week tabs & date formats', () => {
  // 1. Bilingual week tab detection (Vietnamese + English)
  assert.equal(detectWeekTabName(['Summary', 'Week 19', 'Week 20'], 20), 'Week 20');
  assert.equal(detectWeekTabName(['Intro', 'W21', 'W22'], 21), 'W21');
  assert.equal(detectWeekTabName(['Tuần 18', 'Tuân 19', 'Tuần 20'], 19), 'Tuân 19');
  assert.equal(extractWeekNumberFromTabName('Week 24 (22/12 - 27/12)'), 24);
  assert.equal(extractWeekNumberFromTabName('Tuần 18'), 18);
  assert.equal(extractWeekNumberFromTabName('Summary'), null);

  // 2. Expanded date parsing (English months, weekday prefix, dots, 2-digit year)
  assert.equal(normalizeDateDDMMYYYY('22 Dec 2026'), '22/12/2026');
  assert.equal(normalizeDateDDMMYYYY('Dec 22, 2026'), '22/12/2026');
  assert.equal(normalizeDateDDMMYYYY('Mon 22/12/2026'), '22/12/2026');
  assert.equal(normalizeDateDDMMYYYY('22.12.2026'), '22/12/2026');
  assert.equal(normalizeDateDDMMYYYY('22/12/26'), '22/12/2026');

  // 3. Extract classes directly from a Tiểu học target report matrix (even without dates!)
  const primaryMatrix: CellMatrix = [
    ['BÁO CÁO TIỂU HỌC'],
    ['Lớp', 'Ngày học', 'Giáo trình', 'Nội dung bài học', 'BTVN', 'Nhận xét giáo viên'],
    ['1A1', '', '', '', '', ''],
    ['1A2', '', '', '', '', ''],
    ['2A1', '', '', '', '', ''],
    ['5A3', '', '', '', '', ''],
  ];
  const detectedPrimaryClasses = extractClassesFromMatrix(primaryMatrix);
  assert.deepEqual(detectedPrimaryClasses, ['1A1', '1A2', '2A1', '5A3']);

  // 4. Derive class prefixes from detected classes OR from report title
  assert.deepEqual(
    deriveClassPrefixesFromReport(detectedPrimaryClasses, 'Báo cáo Tiểu học'),
    ['1A1', '1A2', '2A1', '5A3']
  );
  assert.deepEqual(
    deriveClassPrefixesFromReport([], 'Báo cáo Tiểu học 2026-2027'),
    ['1', '2', '3', '4', '5']
  );
  assert.deepEqual(
    deriveClassPrefixesFromReport([], 'Primary Grade 1-2 Report'),
    ['1', '2']
  );

  // 5. Strict numeric boundary: primary prefix "1" matches "1A1" and NEVER matches "10A1", "11A2", "12OEA_1"!
  const baseReports = buildDefaultTargetReports();
  const primaryReport = {
    ...createNewTargetReport(baseReports),
    id: 'bc_primary',
    label: 'Báo cáo Tiểu học',
    classPrefixes: ['1', '2', '3', '4', '5'],
  };
  const reportsWithPrimary = [...baseReports, primaryReport];
  assert.equal(inferTargetReportId('1A1', reportsWithPrimary), 'bc_primary');
  assert.equal(inferTargetReportId('5E2', reportsWithPrimary), 'bc_primary');
  assert.equal(inferTargetReportId('10A1', reportsWithPrimary), 'bc_03');
  assert.equal(inferTargetReportId('11A2', reportsWithPrimary), 'bc_03');
  assert.equal(inferTargetReportId('12OEA_1', reportsWithPrimary), 'bc_04');

  // 6. ZERO wrong-report fallback: unmatched classes return "" instead of leaking into bc_01!
  const onlyPrimary = [
    { ...baseReports[0], id: 'bc_01', label: 'Báo cáo Tiểu học', classPrefixes: ['1', '2', '3', '4', '5'] },
  ];
  assert.equal(inferTargetReportId('6A1', onlyPrimary), '');
  assert.equal(inferTargetReportId('10A3', onlyPrimary), '');
  assert.equal(inferTargetReportId('A1', onlyPrimary), '');
  assert.equal(inferTargetReportId('3A4', onlyPrimary), 'bc_01');

  // 7. Scheduled TKB placeholders (THCS/THPT) NEVER leak into a Tiểu học-only report!
  const primaryPlaceholders = buildScheduledPlaceholderSessionsForDate('22/12/2026', onlyPrimary, []);
  assert.equal(primaryPlaceholders.length, 0);

  // 8. Placeholder teacher name helper preserves custom teacher names
  assert.equal(isPlaceholderTeacherName('Teacher 09'), true);
  assert.equal(isPlaceholderTeacherName('GV 01'), true);
  assert.equal(isPlaceholderTeacherName(''), true);
  assert.equal(isPlaceholderTeacherName('Ms. Hannah'), false);
});

test('Case 15: Score-based column detection prevents Giáo trình vs Nội dung mixups, handles 2-row bilingual headers & per-class tabs', () => {
  // Real-world tricky sheet: "Day" (weekday) vs "Date", "Textbook" vs "Unit / Lesson Content", "Class comment" (must NOT hijack Class!), "Teacher"
  const bilingualMatrix: CellMatrix = [
    ['WEEKLY TEACHING LOG — TERM 2'],
    ['Day', 'Date', 'Class', 'Teacher', 'Textbook / Material', 'Unit / Lesson Content', 'Homework', 'Class Comment'],
    ['Thứ', 'Ngày học', 'Lớp', 'Giáo viên', 'Giáo trình', 'Nội dung bài học', 'BTVN', 'Nhận xét lớp'],
    ['Monday', '22/12/2026', '6A1', 'Mr. Daniel', 'Global Success 6', 'Unit 5: Natural Wonders - Vocabulary & Speaking', 'WB p.34', 'All students were active.'],
    ['Monday', '', '6A2', 'Mr. Daniel', '', 'Unit 5: Grammar - Must/Mustn\'t', 'None', 'Minh did well.'],
    ['Tuesday', '23/12/2026', '7A1', 'Ms. Emma', 'Think 2', 'Unit 4: Reading p.42', 'Finish ex 3', 'Quiet class today.'],
    ['Total', '', '', '', '', '3 classes', '', ''],
  ];

  const parsed = parseWeeklyReportMatrix(bilingualMatrix, 'test_bilingual', 'Week 20');
  assert.equal(parsed.records.length, 3);

  assert.equal(parsed.records[0].tenLopBaoCao, '6A1');
  assert.equal(parsed.records[0].ngayHoc, '22/12/2026');
  assert.equal(parsed.records[0].giaoVien, 'Mr. Daniel');
  assert.equal(parsed.records[0].giaoTrinh, 'Global Success 6');
  assert.equal(parsed.records[0].noiDung, 'Unit 5: Natural Wonders - Vocabulary & Speaking');
  assert.equal(parsed.records[0].btvn, 'WB p.34');
  assert.equal(parsed.records[0].nhanXet, 'All students were active.');

  // Row 2 inherits date 22/12/2026 via date-grouped fill-down, does NOT leak 6A1's material into 6A2!
  assert.equal(parsed.records[1].tenLopBaoCao, '6A2');
  assert.equal(parsed.records[1].ngayHoc, '22/12/2026');
  assert.equal(parsed.records[1].giaoTrinh, '');
  assert.equal(parsed.records[1].noiDung, "Unit 5: Grammar - Must/Mustn't");

  // Row 3 has its own date & material
  assert.equal(parsed.records[2].tenLopBaoCao, '7A1');
  assert.equal(parsed.records[2].ngayHoc, '23/12/2026');
  assert.equal(parsed.records[2].giaoVien, 'Ms. Emma');
  assert.equal(parsed.records[2].giaoTrinh, 'Think 2');

  // Per-class tab without a Class column uses tab name fallback ("6A5")
  const perClassTabMatrix: CellMatrix = [
    ['Date', 'Book', 'Lesson taught', 'HW', 'Comments'],
    ['22/12/2026', 'Global Success 6', 'Unit 6: Our Tet Holiday', 'Review vocab', 'Great energy'],
    ['24/12/2026', '', 'Unit 6: A Closer Look 1', 'WB p.40', 'Good pronunciation'],
  ];
  const parsedTab = parseWeeklyReportMatrix(perClassTabMatrix, 'tab_test', '6A5');
  assert.equal(parsedTab.records.length, 2);
  assert.equal(parsedTab.records[0].tenLopBaoCao, '6A5');
  assert.equal(parsedTab.records[0].giaoTrinh, 'Global Success 6');
  // Same class fills down material from previous row of the same class
  assert.equal(parsedTab.records[1].tenLopBaoCao, '6A5');
  assert.equal(parsedTab.records[1].giaoTrinh, 'Global Success 6');
  assert.equal(parsedTab.records[1].noiDung, 'Unit 6: A Closer Look 1');
});

test('Case 16: Semester master data (1-time import), dynamic add/delete, bulk URL parse, and zero fake Gavin/Jordan defaults', () => {
  // 1. Default teacher inputs contain ZERO fabricated Gavin/Jordan names
  const defaultTeachers = buildDefaultTeacherInputs();
  assert.equal(
    defaultTeachers.some((t) => /gavin|jordan|marcel|robert|ham/i.test(t.teacherName)),
    false
  );
  const freshState = createDefaultStationState();
  assert.equal(freshState.sessions.length, 0);
  assert.equal(freshState.classProfiles.length, 0);

  // 2. Dynamic creation increments cleanly without hardcoded 13 / 8 caps
  const addedTeacher = createNewTeacherInput(defaultTeachers, {
    teacherName: 'Ms. Claire',
    sheetUrl: 'https://docs.google.com/spreadsheets/d/abc123456789/edit',
  });
  assert.equal(addedTeacher.code, 'GV 04');
  assert.equal(addedTeacher.teacherName, 'Ms. Claire');

  const defaultReports = buildDefaultTargetReports();
  const addedReport = createNewTargetReport(defaultReports);
  assert.equal(addedReport.code, 'BC 05');
  assert.ok(addedReport.columns.length >= 6);

  // 3. Bulk URL paste extracts unique valid Google Sheets links only
  const bulk = parseBulkSheetUrls(`
    https://docs.google.com/spreadsheets/d/sheetOne123/edit#gid=0
    not a url
    https://docs.google.com/spreadsheets/d/sheetTwo456/edit
    https://docs.google.com/spreadsheets/d/sheetOne123/edit#gid=0
  `);
  assert.deepEqual(bulk, [
    'https://docs.google.com/spreadsheets/d/sheetOne123/edit#gid=0',
    'https://docs.google.com/spreadsheets/d/sheetTwo456/edit',
  ]);

  // 4. Semester master data parsing & merging preserves fixed textbook while keeping dynamic lessons fresh
  const profiles = parseClassProfilesRows([
    ['Lớp', 'Giáo viên', 'Giáo trình / Sách'],
    ['6a1', 'Mr. Daniel', 'Global Success 6'],
    ['10A3', 'Ms. Claire', 'Complete IELTS 5.0-6.5'],
  ]);
  assert.equal(profiles.length, 2);
  assert.equal(profiles[0].className, '6A1');
  assert.equal(profiles[0].teacherName, 'Mr. Daniel');
  assert.equal(profiles[0].material, 'Global Success 6');

  assert.equal(
    mergeMaterialWithSemesterProfile('', 'Global Success 6', true),
    'Global Success 6'
  );
  assert.equal(
    mergeMaterialWithSemesterProfile('Unit 5', 'Global Success 6', true),
    'Global Success 6 - Unit 5'
  );
  assert.equal(
    mergeMaterialWithSemesterProfile('Custom Book', 'Global Success 6', false),
    'Custom Book'
  );

  // 5. Auto-extracting semester profiles from synced sessions
  const demoSessions = buildDemoStationSessions();
  const extracted = extractClassProfilesFromSessions(demoSessions, []);
  assert.ok(extracted.some((p) => p.className === '6A1' && p.material.includes('Global Success')));
});

test('Case 17: Primary 6-period (6t) class detection, routing without collapsing, and week number inference', () => {
  // 1. Normalization handles "Lớp " prefix and Primary/Secondary OEA codes across grades 1-12
  assert.equal(normalizeClassName('Lớp 1OEA1'), '1OEA_1');
  assert.equal(normalizeClassName('Class 3OEA-2'), '3OEA_2');
  assert.equal(normalizeClassName('Lớp 2E1'), '2E1');

  // 2. Plausible class token accepts Primary 6t codes (TA1, OEA1, PRI1, 1.1) and blocks non-class labels
  assert.equal(isPlausibleClassToken('TA1'), true);
  assert.equal(isPlausibleClassToken('OEA1'), true);
  assert.equal(isPlausibleClassToken('PRI1'), true);
  assert.equal(isPlausibleClassToken('1.1'), true);
  assert.equal(isPlausibleClassToken('1E1'), true);
  assert.equal(isPlausibleClassToken('1OEA_1'), true);
  assert.equal(isPlausibleClassToken('UNIT1'), false);
  assert.equal(isPlausibleClassToken('WEEK20'), false);
  assert.equal(isPlausibleClassToken('LESSON3'), false);

  // 3. Date-less template extraction finds Primary 6t classes even without a Date column
  const pri6Template: CellMatrix = [
    ['BÁO CÁO TIỂU HỌC (6 TIẾT)'],
    ['STT', 'Tên lớp', 'Giáo trình', 'Nội dung', 'Nhận xét'],
    ['1', '1E1', '', '', ''],
    ['2', '2OEA_1', '', '', ''],
    ['3', 'TA1', '', '', ''],
    ['4', '3.1', '', '', ''],
  ];
  assert.deepEqual(extractClassesFromMatrix(pri6Template), ['1E1', '2OEA_1', '3.1', 'TA1']);

  // 4. deriveClassPrefixesFromReport distinguishes Primary 2t vs Primary 6t AND preserves >28 classes without collapsing
  const pri2Fallback = deriveClassPrefixesFromReport([], 'Báo cáo Tiểu học (2t)');
  const pri6Fallback = deriveClassPrefixesFromReport([], 'Báo cáo Tiểu học (6t)');
  assert.deepEqual(pri2Fallback, ['1', '2', '3', '4', '5']);
  assert.ok(pri6Fallback.includes('1E') && pri6Fallback.includes('1OEA') && pri6Fallback.includes('TA'));
  assert.equal(pri6Fallback.includes('1'), false);

  const manyPrimary6tClasses = Array.from({ length: 36 }, (_, idx) => `${(idx % 5) + 1}E${Math.floor(idx / 5) + 1}`);
  const derivedMany = deriveClassPrefixesFromReport(manyPrimary6tClasses, 'Báo cáo Tiểu học (6t)');
  assert.equal(derivedMany.length, 36);
  assert.equal(derivedMany.includes('1'), false);

  // 5. Routing routes Primary 6t classes to Primary 6t report and Primary 2t classes to Primary 2t report
  const base = buildDefaultTargetReports();
  const rPri2 = {
    ...createNewTargetReport(base),
    id: 'bc_pri_2t',
    label: 'Báo cáo Tiểu học (2t)',
    classPrefixes: pri2Fallback,
  };
  const rPri6 = {
    ...createNewTargetReport(base),
    id: 'bc_pri_6t',
    label: 'Báo cáo Tiểu học (6t)',
    classPrefixes: pri6Fallback,
  };
  const reports = [...base, rPri2, rPri6];
  assert.equal(inferTargetReportId('1E1', reports), 'bc_pri_6t');
  assert.equal(inferTargetReportId('2OEA1', reports), 'bc_pri_6t');
  assert.equal(inferTargetReportId('TA1', reports), 'bc_pri_6t');
  assert.equal(inferTargetReportId('1A1', reports), 'bc_pri_2t');
  assert.equal(inferTargetReportId('5A3', reports), 'bc_pri_2t');

  // 6. Week numbers match the tab names of the real report files (Mon 03/08/2026 = Week 1)
  assert.equal(inferWeekNumberFromDate('03/08/2026'), 1);
  assert.equal(inferWeekNumberFromDate('31/08/2026'), 5);
  assert.equal(inferWeekNumberFromDate('22/12/2026'), 21);
  assert.equal(inferWeekNumberFromDate('28/12/2026'), 22);
  assert.equal(inferWeekNumberFromDate('01/01/2027'), 22);
  assert.equal(inferWeekNumberFromDate('04/01/2027'), 23);
  assert.equal(inferWeekNumberFromDate('invalid'), undefined);
});

test('Case 18: 3-layer deterministic local translator resolves standard fields with 0 AI and delegates free-form prose to Gemini', () => {
  // 1. Standard textbook + WB homework + common whole-class + student comment -> fullyResolved with 0 AI
  const std = tryTranslateLocally({
    id: 's1',
    className: '6A1',
    material: 'Global Success 6',
    teachingNotes: 'Unit 5 - Lesson 2: Vocabulary & Speaking',
    homework: 'WB p.28 ex 1, 2',
    comment: 'All students were active and participated well. Khanh An did a great job!',
    students: [{ fullName: 'Nguyễn Khánh An', aliases: ['Khánh An', 'Khanh An'] }],
  });
  assert.equal(std.materialVi, 'Global Success 6');
  assert.equal(std.homeworkVi, 'Làm sách bài tập (WB), trang 28, bài 1, 2.');
  assert.ok(std.commentVi && std.commentVi.includes('Khánh An'));
  assert.equal(/\bCon\s+Khánh An/.test(std.commentVi || ''), false);
  assert.equal(std.fullyResolved, true);

  // 2. Absence / cancellation detected deterministically
  const absent = tryTranslateLocally({
    id: 's2',
    className: '7A1',
    material: '',
    teachingNotes: 'Class cancelled due to school event',
    homework: 'None',
    comment: 'No class today',
  });
  assert.equal(absent.isAbsent, true);
  assert.equal(absent.homeworkVi, 'Không có BTVN.');
  assert.equal(absent.fullyResolved, true);

  // 3. Already-Vietnamese text passes through without AI
  const vi = tryTranslateLocally({
    id: 's3',
    className: '10A1',
    material: 'Complete IELTS 5.0-6.5',
    teachingNotes: 'Ôn tập kỹ năng Đọc và Viết Unit 4',
    homework: 'Hoàn thành bài tập trang 32',
    comment: 'Cả lớp học tập tích cực, hoàn thành tốt nhiệm vụ.',
  });
  assert.equal(vi.fullyResolved, true);
  assert.equal(vi.commentVi, 'Cả lớp học tập tích cực, hoàn thành tốt nhiệm vụ.');

  // 4. Custom user phrasebook rule overrides deterministically
  const custom = tryTranslateLocally(
    {
      id: 's4',
      className: '1E1',
      material: 'Academy Stars 1',
      teachingNotes: 'Unit 2 Phonics',
      homework: 'No homework',
      comment: 'Superstar stickers awarded to the blue team.',
    },
    [
      {
        id: 'r1',
        pattern: 'Superstar stickers awarded to the blue team.',
        replacement: 'Đội Xanh được thưởng sticker Ngôi sao xuất sắc.',
      },
    ]
  );
  assert.equal(custom.commentVi, 'Đội Xanh được thưởng sticker Ngôi sao xuất sắc.');
  assert.equal(custom.fullyResolved, true);

  // 5. Novel complex free-form English prose returns commentVi = null so ONLY that field escalates to Gemini
  const complex = tryTranslateLocally({
    id: 's5',
    className: '11A2',
    material: 'IELTS Trainer',
    teachingNotes: 'Unit 3 Reading',
    homework: 'WB p.45',
    comment:
      'Although the debate on renewable infrastructure started slowly, the second group surprised everyone with nuanced economic arguments.',
  });
  assert.equal(complex.materialVi, 'IELTS Trainer');
  assert.ok(complex.homeworkVi && complex.homeworkVi.includes('45'));
  assert.equal(complex.commentVi, null);
  assert.equal(complex.fullyResolved, false);
});







test('Case 19: "6prd" titles, unfilled template rows, two lessons a day, and whole-class absence', () => {
  // 1. The real file titles end in "_6prd" / "_2prd": the two reports must not claim the same classes
  const p6 = deriveClassPrefixesFromReport([], 'Pri - Nhật ký bài giảng năm học 2026-2027_6prd');
  const p2 = deriveClassPrefixesFromReport([], 'Pri - Nhật ký bài giảng năm học 2026-2027_2prd');
  assert.ok(p6.includes('2OEA'));
  assert.deepEqual(p2, ['1', '2', '3', '4', '5']);
  const base = buildDefaultTargetReports();
  const reports = [
    ...base,
    { ...createNewTargetReport(base), id: 'pri2', classPrefixes: p2 },
    { ...createNewTargetReport(base), id: 'pri6', classPrefixes: p6 },
  ];
  assert.equal(inferTargetReportId('2OEA-1', reports), 'pri6');
  assert.equal(inferTargetReportId('2C1', reports), 'pri2');

  // 2. Teacher sheet: prefilled rows are skipped, textbook still fills down, same-day lessons both stay
  const blank = '• Overall Comments:\n• Well-Performing Student: \n• Student Needing Improvement:';
  const { records } = parseWeeklyReportMatrix(
    [
      ['Class', 'Date', 'Book', 'Check attendance', 'Unit & Page', 'Homework', 'Overall Comments'],
      ['2OEA-1', '22/12/2026', 'KB2', 'Attendance:', 'Unit 10', '', '• Overall Comments: Good.\n• Well-Performing Student:'],
      ['2OEA-1', '22/12/2026', '', 'Attendance:', 'Unit 11', '', blank],
      ['2OEA-1', '24/12/2026', '', 'Attendance:', '', '', blank],
      ['4A', '24/12/2026', 'GW4', 'Attendance:', 'Cancel', '', blank],
    ],
    'GV 01',
    'Week 21 (21/12-25/12)'
  );
  assert.deepEqual(
    records.map((r) => [r.tenLopBaoCao, r.noiDung, r.giaoTrinh, r.nhanXet]),
    [
      ['2OEA_1', 'Unit 10', 'KB2', '• Overall Comments: Good.'],
      ['2OEA_1', 'Unit 11', 'KB2', ''],
      ['4A', 'Cancel', 'GW4', ''],
    ]
  );
  const next = createOccurrenceCounter();
  const keys = records.map((r) =>
    sessionMergeKey(r.tenLopBaoCao, r.ngayHoc, 'gv_01', next(r.tenLopBaoCao, r.ngayHoc))
  );
  assert.equal(new Set(keys).size, 3);
  assert.equal(sessionOccurrence('sess_gv_01_2OEA_1_22122026_0'), 1);
  assert.equal(sessionOccurrence('sess_gv_01_2OEA_1_22122026_1_p2'), 2);

  // 3. Whole-class absence
  for (const t of ['Cancel', 'NGHỈ LỄ GIÁNG SINH', "New Year's Day off", 'NGHỈ TẾT', 'Nghỉ', 'No lesson today', 'Class off due to exam', 'Lớp nghỉ', 'Hủy tiết']) {
    assert.equal(isClassAbsent(t, ''), true, t);
  }
  for (const t of ['Unit 5: Holidays', 'Holiday vocabulary, p.32', 'Christmas activities', 'Hoạt động Giáng sinh']) {
    assert.equal(isClassAbsent(t, ''), false, t);
  }
  assert.equal(isClassAbsent('Unit 4', 'Nam nghỉ học hôm nay'), false);
});

test('Case 20: untranslated comments are never exported in English', () => {
  const [session] = buildDemoStationSessions();
  const [report] = buildDefaultTargetReports();
  const row = { ...session, origComment: 'Good class.', finalComment: '' };
  assert.equal(buildTargetReportMatrix(report, [row], false).flat().includes('Good class.'), false);
});

test('Case 21: shared config opens only with the right access code', async () => {
  const config = pickSharedConfig(createDefaultStationState());
  const encrypted = await encryptConfig(config, 'ma-truy-cap-2026');
  assert.deepEqual(
    await decryptConfig(encrypted, ' ma-truy-cap-2026 '),
    JSON.parse(JSON.stringify(config))
  );
  assert.equal(await decryptConfig(encrypted, 'sai-ma-truy-cap'), null);
  await assert.rejects(encryptConfig(config, 'ngan'));
});

test('Case 22: parent messages for primary classes', () => {
  // Pages: both writing styles, and "SGK 74-75 SBT 74-75" without a separator
  assert.deepEqual(parseLessonRefs('Unit 8. SGK tr. 74-75 SBT tr. 74–75: Học 5 từ'), { units: [8], sgk: [74, 75], sbt: [74, 75] });
  assert.deepEqual(parseLessonRefs('Unit 8 | SB p.73(listening)-74 | AB p.74'), { units: [8], sgk: [73, 74], sbt: [74] });
  assert.deepEqual(parseLessonRefs('U5 PB58-59/AB48-49,89'), { units: [5], sgk: [58, 59], sbt: [48, 49, 89] });
  assert.deepEqual(parseLessonRefs('PB unit 4, Page 51 and AB page number 41'), { units: [4], sgk: [51], sbt: [41] });
  assert.deepEqual(parseLessonRefs('SGK và SBT tr. 76–77').sbt, [76, 77]);
  assert.equal(getBookCode("Oxford Phonics World 1 & Kid's Box 1"), 'KB1');
  assert.equal(getBookCode('Guess What 4'), 'GW4');

  const students = ['Nguyễn Duy Khánh', 'Trần Minh Khôi', 'Lê Thế Anh', 'Vũ Thảo Linh', 'Đỗ Duy Anh', 'Phạm Quỳnh Chi'].map(
    (fullName, i) => ({ id: `s${i}`, className: '5OEA-1', fullName, aliases: [] })
  );
  const ta = {
    material: "Kid's Box 5",
    content: 'Unit 8 SGK tr.73-74, SBT tr. 73-74: Thực hành sử dụng thì hiện tại hoàn thành',
    comment:
      'Lớp chú ý bài. Học sinh học tốt: Khánh, Khôi, Thế Anh tích cực phát biểu. Linh, Duy Anh làm bài tập cẩn thận, chính xác. | Học sinh cần cố gắng: Duy Khánh còn mất trật tự',
  };
  const gv = {
    material: 'KB5',
    content: 'Unit 8 SB p.73-74 AB p.74',
    comment: '• Overall Comments: Good | • Well-Performing Student: Khoi, Quynh Chi | • Student Needing Improvement: None',
  };
  const msg = buildParentMessage({ className: '5OEA1', date: '23/12/2026', title: 'Thầy', gv, ta, students });
  assert.equal(
    msg.text,
    [
      '5OEA-1',
      '23/12/2026 - [Tiếng Anh OEA] KB5: Unit 8 SGK tr.73-74, SBT tr. 73-74: Thực hành sử dụng thì hiện tại hoàn thành',
      '. Thầy khen Duy Khánh tích cực phát biểu',
      '. Thầy khen Minh Khôi tích cực phát biểu',
      '. Thầy khen Thế Anh tích cực phát biểu',
      '. Thầy khen Thảo Linh làm bài tập cẩn thận, chính xác',
      '. Thầy khen Duy Anh làm bài tập cẩn thận, chính xác',
      '. Thầy khen Quỳnh Chi tích cực tham gia buổi học',
    ].join('\n')
  );
  assert.deepEqual(msg.warnings, [
    'Lệch SBT trang: GV ghi 74, TA ghi 73-74',
    '"Duy Khánh" vừa được khen vừa cần cố gắng',
  ]);

  // Ambiguous and unknown names are flagged, never guessed
  const anh = buildParentMessage({ className: '5OEA1', date: '23/12/2026', title: 'Cô', gv: null, students, ta: { ...ta, comment: 'Học sinh học tốt: Anh, Bách.' } });
  assert.ok(anh.warnings.some((w) => w.startsWith('"Anh" trùng tên: Lê Thế Anh, Đỗ Duy Anh')));
  assert.ok(anh.warnings.includes('"Bách" không có trong danh sách lớp'));
  assert.ok(anh.text.includes('. Cô khen Bách '));
  assert.equal(buildParentMessage({ className: '5OEA1', date: '24/12/2026', title: 'Cô', gv, students, ta: { ...ta, content: 'NGHỈ LỄ GIÁNG SINH', comment: '' } }).isAbsent, true);
});

test('Case 23: Local translator runs in linear time with zero ReDoS backtracking on long Unit notes and long comments', () => {
  const t0 = performance.now();
  const res = tryTranslateLocally({
    id: 'redos-guard',
    className: '6A1',
    material: 'Global Success 6',
    teachingNotes:
      'Unit 5: Lesson 2 Vocabulary Grammar Reading Writing Listening Speaking Skills Review Practice Exercises 1 2 3 4 5 6 7 8 9 10!',
    homework: 'WB p.28 ex 1, 2',
    comment:
      'Minh and An and Huy and Linh and Bao and Chau and Duc and Nam and Khang and Khoi and Phong and Long and Thu and Ngoc and Quynh and Trang and Ha and Mai and Vy and Nhi did something completely unexpected today!',
  });
  const elapsedMs = performance.now() - t0;
  assert.equal(res.teachingNotesVi, null);
  assert.equal(res.commentVi, null);
  assert.ok(elapsedMs < 100, `Expected linear-time (<100ms), took ${elapsedMs.toFixed(1)}ms`);
});

