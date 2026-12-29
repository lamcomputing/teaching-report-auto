import { MilestoneRecord, ProcessedRow } from '../types';

export type KhdhClassVerdict = 'valid' | 'missing_milestone' | 'error';

export interface KhdhClassAudit {
  lopday: string;
  tenLopBaoCao: string;
  teachers: string[]; // unique short names/emails teaching this class this week
  isMultiTeacher: boolean;
  mocTuanTruoc: number;
  tuanChotCu: number;
  reportedCount: number;
  absentCount: number;
  blankCount: number;
  expectedSequence: number[];
  actualSequence: number[];
  tietCuoiMoi: number;
  verdict: KhdhClassVerdict;
  reasons: string[];
  rows: ProcessedRow[];
}

export interface KhdhAuditSummary {
  totalClasses: number;
  validClasses: number;
  missingMilestoneClasses: number;
  errorClasses: number;
  multiTeacherClasses: number;
  multiTeacherAllContinuous: boolean;
  absentRowsBlankVerified: boolean;
  items: KhdhClassAudit[];
}

/**
 * Audit tietkhdh correctness for every class in the current processed week:
 * 1. Conservation math: moc_tuan_truoc + reportedCount === max(tietkhdh)
 * 2. Strict sequence continuity: [moc+1, moc+2, ..., moc+reportedCount] with zero gaps/duplicates
 * 3. Absent / blank rows MUST leave tietkhdh blank ("")
 * 4. Baseline check: flag moc_tuan_truoc <= 0 so user catches missing initial milestones
 * 5. Multi-teacher continuity check across accounts
 */
export function auditTietKhdh(
  rows: ProcessedRow[],
  milestones: MilestoneRecord[]
): KhdhAuditSummary {
  const milestoneMap = new Map<string, MilestoneRecord>();
  for (const m of milestones) {
    milestoneMap.set(m.lopday.trim().toUpperCase(), m);
  }

  // Group rows by DB class preserving chronological school-wide order
  const byClass = new Map<string, ProcessedRow[]>();
  const sortedRows = [...rows].sort((a, b) => {
    if (a.thutrongtuan !== b.thutrongtuan) return a.thutrongtuan - b.thutrongtuan;
    if (a.buoihoc !== b.buoihoc) return a.buoihoc - b.buoihoc;
    if (a.tiethoc !== b.tiethoc) return a.tiethoc - b.tiethoc;
    return a.lopday.localeCompare(b.lopday, 'vi');
  });

  for (const row of sortedRows) {
    const list = byClass.get(row.lopday) ?? [];
    list.push(row);
    byClass.set(row.lopday, list);
  }

  let absentRowsBlankVerified = true;
  const items: KhdhClassAudit[] = [];

  for (const [lopday, classRows] of byClass.entries()) {
    const ms = milestoneMap.get(lopday);
    const mocTuanTruoc = ms ? ms.tiet_chot_tuan_truoc : 0;
    const tuanChotCu = ms ? ms.tuan_chot : 0;

    const reportedRows = classRows.filter((r) => r.trang_thai_bao_cao === 'Có báo cáo');
    const absentRows = classRows.filter((r) => r.trang_thai_bao_cao === 'Nghỉ');
    const blankRows = classRows.filter((r) => r.trang_thai_bao_cao === 'Trống / Chưa có BC');

    const expectedSequence = reportedRows.map((_, i) => mocTuanTruoc + i + 1);
    const actualSequence = reportedRows.map((r) => (r.tietkhdh === '' ? -1 : Number(r.tietkhdh)));

    const teachers = Array.from(new Set(classRows.map((r) => r.emailgvxeploai.split('@')[0])));
    const isMultiTeacher = teachers.length > 1;

    const reasons: string[] = [];
    let hasError = false;

    // Rule 1 & 2: Exact consecutive sequence check
    const seqMatches =
      expectedSequence.length === actualSequence.length &&
      expectedSequence.every((val, idx) => actualSequence[idx] === val);

    if (!seqMatches) {
      hasError = true;
      reasons.push(
        `Dãy tiết thực tế [${actualSequence.join(', ')}] lệch kỳ vọng [${expectedSequence.join(', ')}].`
      );
    }

    // Rule 3: Absent/blank rows must not consume tietkhdh
    const leakedNonReported = [...absentRows, ...blankRows].filter((r) => r.tietkhdh !== '');
    if (leakedNonReported.length > 0) {
      hasError = true;
      absentRowsBlankVerified = false;
      reasons.push(`${leakedNonReported.length} tiết Nghỉ/Trống vẫn bị gắn số tietkhdh.`);
    }

    // Rule 4: Missing starting milestone (= 0)
    const missingMs = !ms || mocTuanTruoc <= 0;
    if (missingMs) {
      reasons.push('Chưa có mốc tuần trước (= 0), cần nhập mốc thực tế để số tiết khớp sổ đầu bài.');
    }

    const verdict: KhdhClassVerdict = hasError
      ? 'error'
      : missingMs
      ? 'missing_milestone'
      : 'valid';

    const tietCuoiMoi =
      reportedRows.length > 0
        ? Math.max(...actualSequence.filter((n) => n > 0), mocTuanTruoc)
        : mocTuanTruoc;

    items.push({
      lopday,
      tenLopBaoCao: classRows[0]?.Ten_Lop_BaoCao ?? lopday,
      teachers,
      isMultiTeacher,
      mocTuanTruoc,
      tuanChotCu,
      reportedCount: reportedRows.length,
      absentCount: absentRows.length,
      blankCount: blankRows.length,
      expectedSequence,
      actualSequence,
      tietCuoiMoi,
      verdict,
      reasons,
      rows: classRows,
    });
  }

  // Sort: errors first, then missing_milestone, then multi-teacher, then alphabetical class
  const rank: Record<KhdhClassVerdict, number> = { error: 0, missing_milestone: 1, valid: 2 };
  items.sort((a, b) => {
    if (rank[a.verdict] !== rank[b.verdict]) return rank[a.verdict] - rank[b.verdict];
    if (a.isMultiTeacher !== b.isMultiTeacher) return a.isMultiTeacher ? -1 : 1;
    return a.lopday.localeCompare(b.lopday, 'vi');
  });

  const multiItems = items.filter((i) => i.isMultiTeacher);

  return {
    totalClasses: items.length,
    validClasses: items.filter((i) => i.verdict === 'valid').length,
    missingMilestoneClasses: items.filter((i) => i.verdict === 'missing_milestone').length,
    errorClasses: items.filter((i) => i.verdict === 'error').length,
    multiTeacherClasses: multiItems.length,
    multiTeacherAllContinuous: multiItems.every((i) => i.verdict !== 'error'),
    absentRowsBlankVerified,
    items,
  };
}
