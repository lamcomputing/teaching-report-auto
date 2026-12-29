import {
  ClassMapping,
  ExportFilterMode,
  MilestoneRecord,
  OverrideStatus,
  ParsedReportRecord,
  PreflightIssue,
  ProcessedRow,
  ReportStatus,
  SharePointColumnDef,
  SnapshotRecord,
  SortMode,
  TkbEntry,
  UploadedSourceState,
  WeekKpis,
  WeekSchedule,
} from '../types';
import {
  buildLookupKey,
  buildTitleId,
  calculateSessionDate,
  cleanTextForSharePoint,
  createClassMapper,
  detectAbsenceKeyword,
  isValidDDMMYYYY,
  normalizeClassName,
  parseDateSortKey,
} from './normalizers';

export interface BuildWeekParams {
  tkb: TkbEntry[];
  classMappings: ClassMapping[];
  ignoredClasses: string[];
  weekSchedule: WeekSchedule;
  milestones: MilestoneRecord[];
  uploadedSources: Record<string, UploadedSourceState>;
  overrides: Record<string, OverrideStatus>;
  scanCommentForAbsence: boolean;
}

export interface BuildWeekResult {
  rows: ProcessedRow[];
  kpis: WeekKpis;
  allReportRecords: ParsedReportRecord[];
}

/**
 * Core Stage 2 Processing Engine:
 * 1. Merge report records from all loaded weekly sources.
 * 2. Sort the ENTIRE school week schedule by: thutrongtuan -> buoihoc -> tiethoc -> lopday
 *    BEFORE splitting by teacher so multi-teacher classes preserve sequential tietkhdh!
 * 3. Detect double consecutive periods on the same class + date (share tenbaihoc & nhanxetcuagv).
 * 4. Apply 3-state override (auto | force_off | force_on) + absence keyword detection.
 * 5. Compute tietkhdh strictly incrementing +1 ONLY for "Có báo cáo" rows.
 * 6. Blank out tietkhdh, xeploai, scores, and ngayghisodaubai for "Nghỉ" & "Trống / Chưa có BC".
 */
export function buildProcessedWeek(params: BuildWeekParams): BuildWeekResult {
  const {
    tkb,
    classMappings,
    ignoredClasses,
    weekSchedule,
    milestones,
    uploadedSources,
    overrides,
    scanCommentForAbsence,
  } = params;

  const mapper = createClassMapper(classMappings);
  const ignoredSet = new Set(ignoredClasses.map((c) => normalizeClassName(c)));
  const milestoneMap = new Map<string, MilestoneRecord>();
  for (const m of milestones) {
    milestoneMap.set(m.lopday.trim().toUpperCase(), m);
  }

  // Collect all parsed report records across sources
  const allReportRecords: ParsedReportRecord[] = [];
  const reportLookup = new Map<string, ParsedReportRecord[]>();
  const reportClassesNonIgnored = new Set<string>();
  let ignoredMatchesCount = 0;

  for (const srcState of Object.values(uploadedSources)) {
    if (!srcState?.records) continue;
    for (const rec of srcState.records) {
      allReportRecords.push(rec);
      const normClass = normalizeClassName(rec.tenLopBaoCao);
      if (ignoredSet.has(normClass)) {
        ignoredMatchesCount++;
        continue;
      }
      reportClassesNonIgnored.add(normClass);
      const key = buildLookupKey(normClass, rec.ngayHoc);
      const existing = reportLookup.get(key);
      if (existing) {
        existing.push(rec);
      } else {
        reportLookup.set(key, [rec]);
      }
    }
  }

  // Sort school-wide TKB strictly by thutrongtuan -> buoihoc -> tiethoc -> lopday
  const sortedTkb = [...tkb].sort((a, b) => {
    if (a.thutrongtuan !== b.thutrongtuan) return a.thutrongtuan - b.thutrongtuan;
    if (a.buoihoc !== b.buoihoc) return a.buoihoc - b.buoihoc;
    if (a.tiethoc !== b.tiethoc) return a.tiethoc - b.tiethoc;
    return a.lopday.localeCompare(b.lopday, 'vi');
  });

  // Track running period counts per DB class
  const runningTiet = new Map<string, number>();
  // Track distinct sessions (email + date + buoihoc + lopday)
  const sessionKeySet = new Set<string>();
  // Count occurrences of class + date + buoihoc to mark double periods
  const doublePeriodCounter = new Map<string, number>();
  for (const item of sortedTkb) {
    const k = `${item.lopday}|${item.thutrongtuan}|${item.buoihoc}`;
    doublePeriodCounter.set(k, (doublePeriodCounter.get(k) ?? 0) + 1);
  }

  const tkbReportClasses = new Set<string>();
  const tkbClassesFoundInReport = new Set<string>();
  const missingMilestoneSet = new Set<string>();

  const rows: ProcessedRow[] = sortedTkb.map((entry) => {
    const lopday = entry.lopday.trim().toUpperCase();
    const tenLopBaoCao = mapper.toReportName(lopday);
    tkbReportClasses.add(tenLopBaoCao);

    const ngayThucHien = calculateSessionDate(weekSchedule.ngayThu2, entry.thutrongtuan);
    const dateSortKey = parseDateSortKey(ngayThucHien);
    const lookupKey = buildLookupKey(tenLopBaoCao, ngayThucHien);
    sessionKeySet.add(`${entry.emailgvbaogiang}|${ngayThucHien}|${entry.buoihoc}|${lopday}`);

    const matchedList = reportLookup.get(lookupKey) ?? [];
    const matchedReport = matchedList.length > 0;
    if (matchedReport) tkbClassesFoundInReport.add(lopday);

    // Combine if somehow multiple rows exist for same class+date (keeping distinct non-empty parts)
    const joinUnique = (vals: string[]) => {
      const cleaned = vals.map(cleanTextForSharePoint).filter(Boolean);
      return Array.from(new Set(cleaned)).join(' | ');
    };

    const tenbaihoc = matchedReport ? joinUnique(matchedList.map((r) => r.noiDung)) : '';
    const nhanxetcuagv = matchedReport ? joinUnique(matchedList.map((r) => r.nhanXet)) : '';
    const giaoTrinh = matchedReport ? joinUnique(matchedList.map((r) => r.giaoTrinh)) : '';
    const btvn = matchedReport ? joinUnique(matchedList.map((r) => r.btvn)) : '';
    const nguon_file = matchedReport
      ? Array.from(new Set(matchedList.map((r) => r.sourceKey))).join(', ')
      : entry.nguon_mac_dinh;

    const autoMatchedAbsenceKeyword = detectAbsenceKeyword(
      tenbaihoc,
      nhanxetcuagv,
      scanCommentForAbsence
    );

    const chot_trang_thai: OverrideStatus = overrides[entry.id] ?? 'auto';
    let trang_thai_bao_cao: ReportStatus;
    let ly_do_nghi = '';

    if (chot_trang_thai === 'force_off') {
      trang_thai_bao_cao = 'Nghỉ';
      ly_do_nghi = tenbaihoc || 'Chốt tay: Nghỉ (Bỏ qua)';
    } else if (chot_trang_thai === 'force_on') {
      trang_thai_bao_cao = 'Có báo cáo';
      ly_do_nghi = '';
    } else if (autoMatchedAbsenceKeyword) {
      trang_thai_bao_cao = 'Nghỉ';
      ly_do_nghi = tenbaihoc || `Khớp từ khóa nghỉ: "${autoMatchedAbsenceKeyword}"`;
    } else if (tenbaihoc || nhanxetcuagv) {
      trang_thai_bao_cao = 'Có báo cáo';
    } else {
      trang_thai_bao_cao = 'Trống / Chưa có BC';
    }

    const ms = milestoneMap.get(lopday);
    const baseTiet = ms ? ms.tiet_chot_tuan_truoc : 0;
    const missingMilestone = !ms || ms.tiet_chot_tuan_truoc <= 0;
    if (missingMilestone) {
      missingMilestoneSet.add(lopday);
    }

    let tietkhdh: number | '' = '';
    let xeploai = '';
    let ngayghisodaubai = '';
    let diemhoctap: number | '' = '';
    let diemkyluat: number | '' = '';
    let diemvesinh: number | '' = '';
    let diemchuyencan: number | '' = '';
    let tongdiem: number | '' = '';

    if (trang_thai_bao_cao === 'Có báo cáo') {
      const current = runningTiet.get(lopday) ?? baseTiet;
      const next = current + 1;
      runningTiet.set(lopday, next);
      tietkhdh = next;
      xeploai = 'Tốt';
      ngayghisodaubai = ngayThucHien;
      diemhoctap = 4;
      diemkyluat = 3;
      diemvesinh = 2;
      diemchuyencan = 1;
      tongdiem = 10;
    }

    const Title = buildTitleId(
      weekSchedule.namhoc,
      weekSchedule.tuanhoc,
      entry.thutrongtuan,
      entry.buoihoc,
      entry.tiethoc,
      lopday
    );

    return {
      id: entry.id,
      Title,
      namhoc: weekSchedule.namhoc,
      tuanhoc: weekSchedule.tuanhoc,
      thutrongtuan: entry.thutrongtuan,
      buoihoc: entry.buoihoc,
      tiethoc: entry.tiethoc,
      lopday,
      Ten_Lop_BaoCao: tenLopBaoCao,
      nguon_file,
      lookupKey,
      ngayThucHien,
      dateSortKey,
      tietkhdh,
      tenbaihoc,
      nhanxetcuagv,
      giaoTrinh,
      btvn,
      xeploai,
      tenhsvang: '',
      tengvxeploai: entry.tengvxeploai,
      emailgvxeploai: entry.emailgvbaogiang,
      ngayghisodaubai,
      diemhoctap,
      diemkyluat,
      diemvesinh,
      diemchuyencan,
      tongdiem,
      chot_trang_thai,
      trang_thai_bao_cao,
      ly_do_nghi,
      matchedReport,
      missingMilestone,
      isDoublePeriodPair: (doublePeriodCounter.get(`${lopday}|${entry.thutrongtuan}|${entry.buoihoc}`) ?? 0) >= 2,
      autoMatchedAbsenceKeyword,
    };
  });

  // Identify report classes not in TKB (excluding ignored 5 classes)
  const reportOnlyClasses = Array.from(reportClassesNonIgnored)
    .filter((repCls) => !tkbReportClasses.has(repCls))
    .sort((a, b) => a.localeCompare(b, 'vi'));

  // Identify TKB DB classes that had zero matching report rows this week
  const allTkbDbClasses = Array.from(new Set(sortedTkb.map((t) => t.lopday.trim().toUpperCase())));
  const tkbOnlyClasses = allTkbDbClasses
    .filter((dbCls) => !tkbClassesFoundInReport.has(dbCls))
    .sort((a, b) => a.localeCompare(b, 'vi'));

  const kpis: WeekKpis = {
    totalPeriods: rows.length,
    totalSessions: sessionKeySet.size,
    reportedCount: rows.filter((r) => r.trang_thai_bao_cao === 'Có báo cáo').length,
    absentCount: rows.filter((r) => r.trang_thai_bao_cao === 'Nghỉ').length,
    blankCount: rows.filter((r) => r.trang_thai_bao_cao === 'Trống / Chưa có BC').length,
    missingMilestoneClasses: Array.from(missingMilestoneSet).sort((a, b) => a.localeCompare(b, 'vi')),
    reportOnlyClasses,
    tkbOnlyClasses,
    ignoredMatchesCount,
  };

  return { rows, kpis, allReportRecords };
}

/**
 * Filter & sort rows for Export per Teacher view using real numeric/date keys (NEVER dd/mm/yyyy string sort).
 * Guarantees 100% zero dropped rows across all 4 sort modes.
 */
export function filterAndSortExportRows(
  rows: ProcessedRow[],
  teacherEmail: string | 'ALL',
  filterMode: ExportFilterMode,
  sortMode: SortMode
): ProcessedRow[] {
  const filtered = rows.filter((r) => {
    if (teacherEmail !== 'ALL' && r.emailgvxeploai.toLowerCase() !== teacherEmail.toLowerCase()) {
      return false;
    }
    if (filterMode === 'reported_only') return r.trang_thai_bao_cao === 'Có báo cáo';
    if (filterMode === 'exclude_absent') return r.trang_thai_bao_cao !== 'Nghỉ';
    return true;
  });

  return [...filtered].sort((a, b) => {
    if (sortMode === 'title_asc') {
      return a.Title.localeCompare(b.Title, 'en');
    }
    if (sortMode === 'weekday_session_period') {
      if (a.thutrongtuan !== b.thutrongtuan) return a.thutrongtuan - b.thutrongtuan;
      if (a.buoihoc !== b.buoihoc) return a.buoihoc - b.buoihoc;
      if (a.tiethoc !== b.tiethoc) return a.tiethoc - b.tiethoc;
      return a.lopday.localeCompare(b.lopday, 'vi');
    }
    if (sortMode === 'date_session_period') {
      if (a.dateSortKey !== b.dateSortKey) return a.dateSortKey - b.dateSortKey;
      if (a.buoihoc !== b.buoihoc) return a.buoihoc - b.buoihoc;
      if (a.tiethoc !== b.tiethoc) return a.tiethoc - b.tiethoc;
      return a.lopday.localeCompare(b.lopday, 'vi');
    }
    // class_weekday_period
    const clsCmp = a.lopday.localeCompare(b.lopday, 'vi');
    if (clsCmp !== 0) return clsCmp;
    if (a.thutrongtuan !== b.thutrongtuan) return a.thutrongtuan - b.thutrongtuan;
    if (a.buoihoc !== b.buoihoc) return a.buoihoc - b.buoihoc;
    return a.tiethoc - b.tiethoc;
  });
}

/**
 * Build TSV clipboard output with NO header row and strictly NO embedded newlines inside any cell.
 */
export function buildTsvText(rows: ProcessedRow[], columns: SharePointColumnDef[]): string {
  return rows
    .map((row) =>
      columns
        .map((col) => {
          const val = row[col.key];
          if (val === null || val === undefined) return '';
          return cleanTextForSharePoint(val);
        })
        .join('\t')
    )
    .join('\n');
}

/**
 * Safety Preflight Check before pasting into SharePoint bggdb Grid View.
 */
export function runPreflightChecks(
  rows: ProcessedRow[],
  kpis?: WeekKpis
): PreflightIssue[] {
  const issues: PreflightIssue[] = [];

  // 1. Check newlines or tabs inside text fields
  const newlineRows = rows.filter(
    (r) => /[\r\n\t]/.test(r.tenbaihoc) || /[\r\n\t]/.test(r.nhanxetcuagv) || /[\r\n\t]/.test(r.ly_do_nghi)
  );
  if (newlineRows.length > 0) {
    issues.push({
      id: 'pf_newline',
      severity: 'error',
      category: 'newline',
      message: `Phát hiện ${newlineRows.length} dòng chứa ký tự xuống dòng/tab`,
      detail: 'Cần làm sạch trước khi dán TSV vào SharePoint Edit in grid view để tránh vỡ hàng.',
      affectedIds: newlineRows.map((r) => r.id),
    });
  }

  // 2. Check duplicate Title IDs
  const titleCount = new Map<string, string[]>();
  for (const r of rows) {
    const arr = titleCount.get(r.Title) ?? [];
    arr.push(r.id);
    titleCount.set(r.Title, arr);
  }
  const dupTitles = Array.from(titleCount.entries()).filter(([, ids]) => ids.length > 1);
  if (dupTitles.length > 0) {
    issues.push({
      id: 'pf_dup_title',
      severity: 'error',
      category: 'duplicate_title',
      message: `Phát hiện ${dupTitles.length} mã Title bị trùng lặp`,
      detail: `Ví dụ: ${dupTitles.slice(0, 3).map(([t]) => t).join(', ')}. Kiểm tra lại TKB tránh trùng thứ/buổi/tiết/lớp.`,
      affectedIds: dupTitles.flatMap(([, ids]) => ids),
    });
  }

  // 3. Check blank or duplicate tietkhdh within same class for "Có báo cáo" rows
  const reportedBlankTiet = rows.filter(
    (r) => r.trang_thai_bao_cao === 'Có báo cáo' && (r.tietkhdh === '' || Number(r.tietkhdh) <= 0)
  );
  if (reportedBlankTiet.length > 0) {
    issues.push({
      id: 'pf_blank_tiet',
      severity: 'error',
      category: 'tietkhdh',
      message: `${reportedBlankTiet.length} tiết "Có báo cáo" bị trống số tietkhdh`,
      detail: 'Hãy kiểm tra lại mốc tietkhdh ban đầu hoặc quy tắc tính tiết.',
      affectedIds: reportedBlankTiet.map((r) => r.id),
    });
  }

  const classTietMap = new Map<string, number>();
  const dupClassTiet: string[] = [];
  for (const r of rows) {
    if (r.trang_thai_bao_cao !== 'Có báo cáo' || r.tietkhdh === '') continue;
    const k = `${r.lopday}|${r.tietkhdh}`;
    const c = (classTietMap.get(k) ?? 0) + 1;
    classTietMap.set(k, c);
    if (c === 2) dupClassTiet.push(`${r.lopday} (#${r.tietkhdh})`);
  }
  if (dupClassTiet.length > 0) {
    issues.push({
      id: 'pf_dup_tiet',
      severity: 'error',
      category: 'tietkhdh',
      message: `Trùng số tietkhdh trong cùng lớp (${dupClassTiet.length} trường hợp)`,
      detail: dupClassTiet.slice(0, 5).join(', '),
    });
  }

  // 4. Check dd/mm/yyyy date format
  const badDates = rows.filter(
    (r) =>
      !isValidDDMMYYYY(r.ngayThucHien) ||
      (r.trang_thai_bao_cao === 'Có báo cáo' && !isValidDDMMYYYY(r.ngayghisodaubai))
  );
  if (badDates.length > 0) {
    issues.push({
      id: 'pf_bad_date',
      severity: 'error',
      category: 'date_format',
      message: `${badDates.length} dòng sai định dạng ngày dd/mm/yyyy`,
      detail: 'Kiểm tra ngày thứ 2 đầu tuần trong bảng cấu hình lịch tuần.',
      affectedIds: badDates.map((r) => r.id),
    });
  }

  // 5. Missing milestone warning
  if (kpis && kpis.missingMilestoneClasses.length > 0) {
    issues.push({
      id: 'pf_missing_ms',
      severity: 'warning',
      category: 'milestone',
      message: `${kpis.missingMilestoneClasses.length} lớp chưa có mốc tiết tuần trước (= 0)`,
      detail: `Các lớp: ${kpis.missingMilestoneClasses.slice(0, 8).join(', ')}. Số tiết đang tạm tính bắt đầu từ 1.`,
    });
  }

  // 6. Orphan / missing report classes warning
  if (kpis && kpis.reportOnlyClasses.length > 0) {
    issues.push({
      id: 'pf_report_only',
      severity: 'warning',
      category: 'missing_class',
      message: `${kpis.reportOnlyClasses.length} lớp có trong báo cáo nhưng không có trong TKB`,
      detail: `Kiểm tra ánh xạ hoặc danh sách lớp bỏ qua: ${kpis.reportOnlyClasses.join(', ')}.`,
    });
  }

  if (kpis && kpis.tkbOnlyClasses.length > 0) {
    issues.push({
      id: 'pf_tkb_only',
      severity: 'warning',
      category: 'missing_class',
      message: `${kpis.tkbOnlyClasses.length} lớp có trong TKB nhưng chưa có dữ liệu báo cáo tuần này`,
      detail: `Các lớp: ${kpis.tkbOnlyClasses.slice(0, 10).join(', ')}${kpis.tkbOnlyClasses.length > 10 ? '...' : ''}.`,
    });
  }

  return issues;
}

/**
 * Lock week snapshot & compute updated milestones:
 * - Updates moc_tietkhdh ONLY using MAX(tietkhdh) of "Có báo cáo" rows.
 * - Classes that are absent or blank all week KEEP their previous milestone unchanged!
 */
export function lockWeekSnapshot(
  rows: ProcessedRow[],
  currentMilestones: MilestoneRecord[],
  weekSchedule: WeekSchedule,
  ghiChu = ''
): SnapshotRecord {
  const prevCloned = currentMilestones.map((m) => ({ ...m }));
  const maxReportedByClass = new Map<string, number>();

  for (const r of rows) {
    if (r.trang_thai_bao_cao !== 'Có báo cáo' || r.tietkhdh === '') continue;
    const val = Number(r.tietkhdh);
    const cur = maxReportedByClass.get(r.lopday) ?? 0;
    if (val > cur) maxReportedByClass.set(r.lopday, val);
  }

  let classesUpdated = 0;
  let classesUnchanged = 0;
  const seenClasses = new Set<string>();

  const updatedMilestones: MilestoneRecord[] = prevCloned.map((m) => {
    const key = m.lopday.trim().toUpperCase();
    seenClasses.add(key);
    const maxVal = maxReportedByClass.get(key);
    if (maxVal !== undefined && maxVal > 0) {
      classesUpdated++;
      return {
        ...m,
        tiet_chot_tuan_truoc: maxVal,
        tuan_chot: weekSchedule.tuanhoc,
      };
    }
    classesUnchanged++;
    return { ...m };
  });

  // Add any newly encountered DB classes not yet in milestone list
  for (const [cls, maxVal] of maxReportedByClass.entries()) {
    if (!seenClasses.has(cls)) {
      classesUpdated++;
      updatedMilestones.push({
        lopday: cls,
        tiet_chot_tuan_truoc: maxVal,
        tuan_chot: weekSchedule.tuanhoc,
        ghi_chu: 'Tự tạo khi chốt tuần',
      });
    }
  }

  return {
    id: `snap_w${weekSchedule.tuanhoc}_${Date.now()}`,
    tuanhoc: weekSchedule.tuanhoc,
    namhoc: weekSchedule.namhoc,
    ngay_chot_lich_su: new Date().toISOString(),
    ngayThu2: weekSchedule.ngayThu2,
    ghiChu: ghiChu || `Chốt báo giảng tuần ${weekSchedule.tuanhoc}`,
    rows: rows.map((r) => ({ ...r })),
    previousMilestones: prevCloned,
    updatedMilestones,
    summary: {
      totalPeriods: rows.length,
      reportedCount: rows.filter((r) => r.trang_thai_bao_cao === 'Có báo cáo').length,
      absentCount: rows.filter((r) => r.trang_thai_bao_cao === 'Nghỉ').length,
      blankCount: rows.filter((r) => r.trang_thai_bao_cao === 'Trống / Chưa có BC').length,
      classesUpdated,
      classesUnchanged,
    },
  };
}

/**
 * Compute taught/absent/blank statistics grouped by teacher and class across snapshots.
 */
export function computeHistoryStats(snapshots: SnapshotRecord[]) {
  const byTeacher = new Map<
    string,
    { email: string; name: string; reported: number; absent: number; blank: number; total: number }
  >();
  const byClass = new Map<
    string,
    { lopday: string; reported: number; absent: number; blank: number; total: number; lastTiet: number }
  >();
  const absentEntries: Array<{
    tuanhoc: number;
    ngayThucHien: string;
    lopday: string;
    teacher: string;
    email: string;
    tiethoc: number;
    buoihoc: 1 | 2;
    lyDo: string;
  }> = [];

  for (const snap of snapshots) {
    for (const r of snap.rows) {
      const t = byTeacher.get(r.emailgvxeploai) ?? {
        email: r.emailgvxeploai,
        name: r.tengvxeploai,
        reported: 0,
        absent: 0,
        blank: 0,
        total: 0,
      };
      t.total++;
      if (r.trang_thai_bao_cao === 'Có báo cáo') t.reported++;
      else if (r.trang_thai_bao_cao === 'Nghỉ') t.absent++;
      else t.blank++;
      byTeacher.set(r.emailgvxeploai, t);

      const c = byClass.get(r.lopday) ?? {
        lopday: r.lopday,
        reported: 0,
        absent: 0,
        blank: 0,
        total: 0,
        lastTiet: 0,
      };
      c.total++;
      if (r.trang_thai_bao_cao === 'Có báo cáo') {
        c.reported++;
        if (r.tietkhdh !== '' && Number(r.tietkhdh) > c.lastTiet) c.lastTiet = Number(r.tietkhdh);
      } else if (r.trang_thai_bao_cao === 'Nghỉ') {
        c.absent++;
        absentEntries.push({
          tuanhoc: r.tuanhoc,
          ngayThucHien: r.ngayThucHien,
          lopday: r.lopday,
          teacher: r.tengvxeploai,
          email: r.emailgvxeploai,
          tiethoc: r.tiethoc,
          buoihoc: r.buoihoc,
          lyDo: r.ly_do_nghi || r.tenbaihoc || 'Nghỉ',
        });
      } else {
        c.blank++;
      }
      byClass.set(r.lopday, c);
    }
  }

  return {
    byTeacher: Array.from(byTeacher.values()).sort((a, b) => a.email.localeCompare(b.email)),
    byClass: Array.from(byClass.values()).sort((a, b) => a.lopday.localeCompare(b.lopday, 'vi')),
    absentEntries,
  };
}
