import { useMemo, useRef, useState } from 'react';
import {
  BookOpen,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  ExternalLink,
  Link2,
  Plus,
  RefreshCw,
  Sparkles,
  Trash2,
  Upload,
} from 'lucide-react';
import * as XLSX from 'xlsx';
import {
  ClassSemesterProfile,
  StationSessionRecord,
  StationState,
  StudentRosterEntry,
  TargetReportConfig,
  TeacherInputSheetConfig,
} from '../types/station';
import {
  createNewTargetReport,
  createNewTeacherInput,
  deriveClassPrefixesFromReport,
  ensureReviewHelperColumns,
  extractClassProfilesFromSessions,
  extractTeacherNameFromSheetTitle,
  inferColumnFieldFromHeader,
  inferTargetReportId,
  isPlaceholderTeacherName,
  isSafeGoogleSheetsUrl,
  mergeMaterialWithSemesterProfile,
  parseBulkSheetUrls,
  parseClassPrefixesInput,
  parseClassProfilesRows,
  parseRosterRows,
  rerouteSessionsToTargetReports,
  CLEARED_TRANSLATION,
  createOccurrenceCounter,
  sessionMergeKey,
  sessionOccurrence,
} from '../lib/stationEngine';
import {
  extractWeekNumberFromTabName,
  inferWeekNumberFromDate,
  isClassAbsent,
  normalizeClassName,
} from '../lib/normalizers';
import { parseWeeklyReportMatrix, sheetToMatrixWithMerges } from '../lib/parsers';
import { ParsedReportRecord } from '../types';

interface SimpleConfigTabProps {
  state: StationState;
  syncWeek: 'auto' | number;
  onChangeSyncWeek: (w: 'auto' | number) => void;
  onUpdateState: (updater: (prev: StationState) => StationState) => void;
  onSyncAllTeachers: (overrideWeek?: 'auto' | number) => Promise<void>;
  isSyncingAll: boolean;
  onResetDemoData: () => void;
  onGoToResults: () => void;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'error') => void;
}

const WEEK_OPTIONS = Array.from({ length: 40 }, (_, i) => i + 1);

const MAPPED_FIELD_LABELS: Record<string, string> = {
  className: 'Lớp',
  date: 'Ngày',
  teacherName: 'GV',
  material: 'Giáo trình',
  teachingNotes: 'Nội dung',
  homework: 'BTVN',
  comment: 'Nhận xét',
  notes: 'Ghi chú',
};

function formatMappedHeadersSummary(mappedHeaders?: Record<string, string>): string {
  if (!mappedHeaders || typeof mappedHeaders !== 'object') return '';
  const parts: string[] = [];
  for (const [key, label] of Object.entries(MAPPED_FIELD_LABELS)) {
    if (mappedHeaders[key]) {
      parts.push(`${label}: ${mappedHeaders[key]}`);
    }
  }
  return parts.join(' · ');
}

async function runWithConcurrency<T>(
  items: T[],
  limit: number,
  worker: (item: T) => Promise<void>
): Promise<void> {
  let cursor = 0;
  const runners = Array.from({ length: Math.min(limit, items.length) }, async () => {
    while (cursor < items.length) {
      const idx = cursor++;
      await worker(items[idx]);
    }
  });
  await Promise.all(runners);
}

export function SimpleConfigTab({
  state,
  syncWeek,
  onChangeSyncWeek,
  onUpdateState,
  onSyncAllTeachers,
  isSyncingAll,
  onResetDemoData,
  onGoToResults,
  onNotify,
}: SimpleConfigTabProps) {
  const [busyId, setBusyId] = useState<string | null>(null);
  const [isInspectingAll, setIsInspectingAll] = useState(false);
  const [detectingId, setDetectingId] = useState<string | null>(null);

  // Bulk paste teacher sheet links
  const [showBulkPaste, setShowBulkPaste] = useState(false);
  const [bulkLinksText, setBulkLinksText] = useState('');
  const [isAddingBulk, setIsAddingBulk] = useState(false);

  // Semester master data (Class -> Teacher & Material)
  const [showProfilesList, setShowProfilesList] = useState(false);
  const [newProfile, setNewProfile] = useState({ className: '', teacherName: '', material: '' });

  // Student roster
  const [showRosterList, setShowRosterList] = useState(false);
  const [newStudent, setNewStudent] = useState({ className: '', fullName: '', aliases: '' });

  // Custom local translation rules (0-AI phrasebook)
  const [showRulesList, setShowRulesList] = useState(false);
  const [newRule, setNewRule] = useState({ pattern: '', replacement: '' });

  const [prefixDrafts, setPrefixDrafts] = useState<Record<string, string>>({});
  const lastDetectedUrlRef = useRef<Record<string, string>>({});
  const lastAutoNameRef = useRef<Record<string, string>>({});

  const linkedTeacherCount = useMemo(
    () => state.teacherInputs.filter((t) => t.sheetUrl.trim().length > 0).length,
    [state.teacherInputs]
  );

  const autoDetectTeacherMeta = async (
    teacherId: string,
    rawUrl: string,
    silent = false
  ) => {
    const trimmed = rawUrl.trim();
    if (!isSafeGoogleSheetsUrl(trimmed)) return;
    if (lastDetectedUrlRef.current[teacherId] === trimmed) return;
    lastDetectedUrlRef.current[teacherId] = trimmed;

    if (!silent) setDetectingId(teacherId);
    try {
      const resp = await fetch('/api/fetch-sheet', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ urlOrId: trimmed, mode: 'meta' }),
      });
      const data = await resp.json();
      if (!resp.ok || !data.spreadsheetTitle) return;
      const docTitle = String(data.spreadsheetTitle).trim();
      const detectedName = extractTeacherNameFromSheetTitle(
        docTitle,
        Array.isArray(data.sheetNames) ? data.sheetNames : undefined
      );

      onUpdateState((prev) => {
        const nextTeachers = prev.teacherInputs.map((x) => {
          if (x.id !== teacherId) return x;
          const prevAuto = lastAutoNameRef.current[teacherId] ?? '';
          const shouldOverwrite =
            isPlaceholderTeacherName(x.teacherName) ||
            (prevAuto && x.teacherName.trim() === prevAuto);
          const nextName =
            detectedName && shouldOverwrite ? detectedName : x.teacherName || detectedName;
          if (detectedName && shouldOverwrite) {
            lastAutoNameRef.current[teacherId] = detectedName;
          }
          return {
            ...x,
            detectedDocTitle: docTitle,
            teacherName: nextName,
          };
        });
        const updatedTeacher = nextTeachers.find((x) => x.id === teacherId);
        const resolvedName = updatedTeacher?.teacherName || detectedName;
        return {
          ...prev,
          teacherInputs: nextTeachers,
          sessions: resolvedName
            ? prev.sessions.map((s) =>
                s.sourceSheetId === teacherId ? { ...s, teacherName: resolvedName } : s
              )
            : prev.sessions,
        };
      });
      if (detectedName && !silent) {
        onNotify(`Tự nhận tên GV "${detectedName}" từ tên sheet "${docTitle}".`, 'success');
      }
    } catch {
      // Silent fallback on auto-detect so pasting never disrupts typing
    } finally {
      if (!silent) {
        setDetectingId((prev) => (prev === teacherId ? null : prev));
      }
    }
  };

  const handleAddTeacherRow = () => {
    onUpdateState((prev) => ({
      ...prev,
      teacherInputs: [...prev.teacherInputs, createNewTeacherInput(prev.teacherInputs)],
    }));
  };

  const handleDeleteTeacherRow = (teacherId: string) => {
    onUpdateState((prev) => ({
      ...prev,
      teacherInputs: prev.teacherInputs.filter((t) => t.id !== teacherId),
      sessions: prev.sessions.filter((s) => s.sourceSheetId !== teacherId),
    }));
  };

  const handleApplyBulkLinks = async () => {
    const urls = parseBulkSheetUrls(bulkLinksText);
    if (urls.length === 0) {
      onNotify('Chưa tìm thấy link Google Sheet hợp lệ nào trong ô dán.', 'error');
      return;
    }

    setIsAddingBulk(true);
    try {
      const existingUrls = new Set(
        state.teacherInputs.map((t) => t.sheetUrl.trim()).filter(Boolean)
      );
      const freshUrls = urls.filter((u) => !existingUrls.has(u));
      if (freshUrls.length === 0) {
        onNotify('Tất cả các link vừa dán đã có trong danh sách giáo viên.', 'info');
        setBulkLinksText('');
        setShowBulkPaste(false);
        return;
      }

      const targetsToDetect: Array<{ id: string; url: string }> = [];
      onUpdateState((prev) => {
        const nextList = [...prev.teacherInputs];
        for (const url of freshUrls) {
          // Reuse completely blank starter row first, otherwise append a new row
          const emptyIdx = nextList.findIndex(
            (t) => !t.sheetUrl.trim() && isPlaceholderTeacherName(t.teacherName)
          );
          if (emptyIdx >= 0) {
            nextList[emptyIdx] = { ...nextList[emptyIdx], sheetUrl: url };
            targetsToDetect.push({ id: nextList[emptyIdx].id, url });
          } else {
            const created = createNewTeacherInput(nextList, { sheetUrl: url });
            nextList.push(created);
            targetsToDetect.push({ id: created.id, url });
          }
        }
        return { ...prev, teacherInputs: nextList };
      });

      setBulkLinksText('');
      setShowBulkPaste(false);
      onNotify(
        `Đã thêm ${freshUrls.length} link giáo viên — đang tự nhận tên từ Google Sheets...`,
        'info'
      );

      await runWithConcurrency(targetsToDetect, 5, async (item) => {
        await autoDetectTeacherMeta(item.id, item.url, true);
      });
      onNotify(`Đã thêm và tự nhận tên cho ${freshUrls.length} giáo viên.`, 'success');
    } finally {
      setIsAddingBulk(false);
    }
  };

  /**
   * Apply scanned template response (title, headers, detected classes, selected tab) to a target report
   * AND immediately reroute all existing sessions so each report only shows its exact matching classes.
   */
  const applyInspectedReportData = (
    reportId: string,
    data: {
      spreadsheetTitle?: string;
      layout?: string;
      detectedHeaders?: string[];
      horizontalRowLabels?: string[];
      detectedClasses?: string[];
      availableWeeks?: number[];
      selectedSheet?: string;
    }
  ) => {
    const detectedLayout: 'vertical' | 'horizontal' =
      data.layout === 'horizontal' ? 'horizontal' : 'vertical';
    const docTitle = typeof data.spreadsheetTitle === 'string' ? data.spreadsheetTitle.trim() : '';
    const detectedClasses = Array.isArray(data.detectedClasses)
      ? data.detectedClasses.map(String)
      : [];
    const availableWeeks = Array.isArray(data.availableWeeks)
      ? data.availableWeeks
          .map((n) => Math.floor(Number(n)))
          .filter((n) => Number.isFinite(n) && n >= 1 && n <= 60)
      : undefined;

    let appliedPrefixes: string[] = [];

    onUpdateState((prev) => {
      const nextReports = prev.targetReports.map((r) => {
        if (r.id !== reportId) return r;
        const nextLabel = docTitle || r.label;
        const derivedPrefixes = deriveClassPrefixesFromReport(detectedClasses, nextLabel);
        appliedPrefixes = derivedPrefixes.length > 0 ? derivedPrefixes : r.classPrefixes;

        const nextCols =
          detectedLayout === 'vertical' &&
          Array.isArray(data.detectedHeaders) &&
          data.detectedHeaders.length > 0
            ? ensureReviewHelperColumns(
                data.detectedHeaders.map((h: string) => ({
                  header: h,
                  field: inferColumnFieldFromHeader(h),
                }))
              )
            : r.columns;

        const nextHorizRows =
          detectedLayout === 'horizontal' &&
          Array.isArray(data.horizontalRowLabels) &&
          data.horizontalRowLabels.length > 0
            ? data.horizontalRowLabels.map((lbl: string) => ({
                header: lbl,
                field: inferColumnFieldFromHeader(lbl),
              }))
            : r.horizontalRows;

        return {
          ...r,
          label: nextLabel,
          detectedDocTitle: docTitle || r.detectedDocTitle,
          layout: 'vertical' as const,
          classPrefixes: appliedPrefixes,
          columns: nextCols,
          horizontalHeaderLabel:
            detectedLayout === 'horizontal' && data.detectedHeaders?.[0]
              ? data.detectedHeaders[0]
              : r.horizontalHeaderLabel,
          horizontalRows: nextHorizRows,
          detectedFromLink: true,
          detectedSheetName: data.selectedSheet || r.detectedSheetName || '',
          ...(availableWeeks && availableWeeks.length > 0 ? { availableWeeks } : {}),
          lastInspectedAt: new Date().toISOString(),
        };
      });

      return {
        ...prev,
        targetReports: nextReports,
        sessions: rerouteSessionsToTargetReports(prev.sessions, nextReports),
      };
    });

    setPrefixDrafts((prev) => {
      if (!(reportId in prev)) return prev;
      const copy = { ...prev };
      delete copy[reportId];
      return copy;
    });

    return { docTitle, detectedClasses, appliedPrefixes };
  };

  const autoDetectReportMeta = async (reportId: string, rawUrl: string) => {
    const trimmed = rawUrl.trim();
    if (!isSafeGoogleSheetsUrl(trimmed)) return;
    if (lastDetectedUrlRef.current[reportId] === trimmed) return;
    lastDetectedUrlRef.current[reportId] = trimmed;

    setDetectingId(reportId);
    try {
      const resp = await fetch('/api/fetch-sheet', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          urlOrId: trimmed,
          weekNumber: syncWeek === 'auto' ? undefined : syncWeek,
          mode: 'template',
        }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || 'Không quét được file báo cáo.');

      const { docTitle, detectedClasses, appliedPrefixes } = applyInspectedReportData(reportId, data);
      const clsSummary =
        detectedClasses.length > 0
          ? ` (${detectedClasses.length} lớp trong file)`
          : appliedPrefixes.length > 0
          ? ` (khối/nhóm lớp: ${appliedPrefixes.join(', ')})`
          : '';
      if (docTitle) {
        onNotify(`Tự nhận file "${docTitle}"${clsSummary}.`, 'success');
      }
    } catch (err) {
      // Allow a retry with the same link, and say why the class list is missing
      delete lastDetectedUrlRef.current[reportId];
      onNotify(err instanceof Error ? err.message : 'Không quét được file báo cáo.', 'error');
    } finally {
      setDetectingId((prev) => (prev === reportId ? null : prev));
    }
  };

  const mergeParsedRecordsIntoSessions = (
    teacher: TeacherInputSheetConfig,
    records: ParsedReportRecord[],
    detectedDocTitle?: string,
    extractedTeacherName?: string,
    selectedSheet?: string,
    columnSummary?: string,
    detectedWeekNumber?: number | null
  ) => {
    onUpdateState((prev) => {
      const currentTeacher = prev.teacherInputs.find((x) => x.id === teacher.id) ?? teacher;
      const resolvedSheetTeacher = isPlaceholderTeacherName(currentTeacher.teacherName)
        ? extractedTeacherName || currentTeacher.teacherName
        : currentTeacher.teacherName.trim();

      const profileByClass = new Map<string, ClassSemesterProfile>();
      for (const p of prev.classProfiles || []) {
        profileByClass.set(normalizeClassName(p.className), p);
      }
      const preferProfile = prev.preferSemesterProfile !== false;

      // Remove stale demo rows once real teacher data is pulled
      const baseSessions = prev.sessions.filter((s) => !s.id.startsWith('demo_'));
      const existingByKey = new Map<string, StationSessionRecord>();
      baseSessions.forEach((s) =>
        existingByKey.set(
          sessionMergeKey(s.className, s.date, s.sourceSheetId, sessionOccurrence(s.id)),
          s
        )
      );
      const nextSessions = baseSessions.map((s) => {
        if (s.sourceSheetId !== teacher.id) return s;
        const prof = profileByClass.get(normalizeClassName(s.className));
        const expectedTeacher =
          (preferProfile && prof?.teacherName.trim()) ||
          resolvedSheetTeacher ||
          s.teacherName;
        return s.teacherName !== expectedTeacher ? { ...s, teacherName: expectedTeacher } : s;
      });
      let added = 0;

      const sheetWeek =
        detectedWeekNumber ??
        (selectedSheet ? extractWeekNumberFromTabName(selectedSheet) : null) ??
        (syncWeek !== 'auto' ? syncWeek : null);

      const nextOccurrence = createOccurrenceCounter();
      for (const rec of records) {
        if (!rec.tenLopBaoCao || !rec.ngayHoc) continue;
        const occurrence = nextOccurrence(rec.tenLopBaoCao, rec.ngayHoc);
        const key = sessionMergeKey(rec.tenLopBaoCao, rec.ngayHoc, teacher.id, occurrence);
        const isAbsent = isClassAbsent(rec.noiDung, rec.nhanXet);
        const existing = existingByKey.get(key);
        const prof = profileByClass.get(normalizeClassName(rec.tenLopBaoCao));
        const rowTeacherName =
          (preferProfile && prof?.teacherName.trim()) ||
          rec.giaoVien?.trim() ||
          resolvedSheetTeacher ||
          prof?.teacherName.trim() ||
          '';
        const mergedMaterial = mergeMaterialWithSemesterProfile(
          rec.giaoTrinh,
          prof?.material,
          preferProfile
        );
        const targetReportId =
          prof?.targetReportId || inferTargetReportId(rec.tenLopBaoCao, prev.targetReports);
        const resolvedWeekNumber = sheetWeek ?? inferWeekNumberFromDate(rec.ngayHoc);

        if (existing) {
          const origChanged =
            existing.origTeachingNotes !== rec.noiDung ||
            existing.origComment !== rec.nhanXet ||
            existing.origHomework !== rec.btvn ||
            existing.origMaterial !== mergedMaterial ||
            existing.origNotes !== rec.ghiChu;
          const metaChanged =
            existing.teacherName !== rowTeacherName ||
            existing.targetReportId !== targetReportId ||
            existing.sourceSheetUrl !== teacher.sheetUrl ||
            (resolvedWeekNumber !== undefined && existing.weekNumber !== resolvedWeekNumber) ||
            (selectedSheet && existing.sourceTabName !== selectedSheet);

          if (origChanged || metaChanged) {
            const idx = nextSessions.findIndex((s) => s.id === existing.id);
            if (idx >= 0) {
              nextSessions[idx] = {
                ...nextSessions[idx],
                teacherName: rowTeacherName,
                targetReportId,
                sourceSheetUrl: teacher.sheetUrl,
                ...(resolvedWeekNumber !== undefined ? { weekNumber: resolvedWeekNumber } : {}),
                ...(selectedSheet ? { sourceTabName: selectedSheet } : {}),
                ...(origChanged
                  ? {
                      origMaterial: mergedMaterial,
                      origTeachingNotes: rec.noiDung,
                      origHomework: rec.btvn,
                      origComment: rec.nhanXet,
                      origNotes: rec.ghiChu,
                      ...(existing.status === 'edited_approved'
                        ? { status: 'edited_approved' as const }
                        : { ...CLEARED_TRANSLATION, status: 'pending' as const }),
                      isAbsent,
                      needsReview: true,
                    }
                  : {}),
              };
            }
          }
        } else {
          const created: StationSessionRecord = {
            id: `sess_${teacher.id}_${rec.tenLopBaoCao}_${rec.ngayHoc.replace(/\//g, '')}_${Date.now()}_${added}${occurrence > 1 ? `_p${occurrence}` : ''}`,
            sourceSheetId: teacher.id,
            sourceSheetUrl: teacher.sheetUrl,
            teacherName: rowTeacherName,
            className: rec.tenLopBaoCao,
            date: rec.ngayHoc,
            ...(resolvedWeekNumber !== undefined ? { weekNumber: resolvedWeekNumber } : {}),
            ...(selectedSheet ? { sourceTabName: selectedSheet } : {}),
            targetReportId,
            origMaterial: mergedMaterial,
            origTeachingNotes: rec.noiDung,
            origHomework: rec.btvn,
            origComment: rec.nhanXet,
            origNotes: rec.ghiChu,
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
            isAbsent,
            needsReview: isAbsent,
            reviewNote: isAbsent ? 'Phát hiện buổi nghỉ cả lớp.' : '',
            status: 'pending',
          };
          nextSessions.unshift(created);
          existingByKey.set(key, created);
          added++;
        }
      }

      return {
        ...prev,
        teacherInputs: prev.teacherInputs.map((t) =>
          t.id === teacher.id
            ? {
                ...t,
                detectedDocTitle: detectedDocTitle || t.detectedDocTitle,
                teacherName: resolvedSheetTeacher,
                lastPulledTab: selectedSheet || t.lastPulledTab,
                detectedColumnSummary: columnSummary || t.detectedColumnSummary,
                lastSyncedAt: new Date().toISOString(),
                recordCount: records.length,
                error: undefined,
              }
            : t
        ),
        sessions: nextSessions,
      };
    });
  };

  const syncTeacherSheet = async (teacher: TeacherInputSheetConfig) => {
    const url = teacher.sheetUrl.trim();
    if (!url) {
      onNotify(`Chưa dán link Google Sheet cho ${teacher.code}.`, 'error');
      return;
    }
    setBusyId(teacher.id);
    try {
      const resp = await fetch('/api/fetch-sheet', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          urlOrId: url,
          sheetName: teacher.sheetName.trim() || undefined,
          weekNumber: syncWeek === 'auto' ? undefined : syncWeek,
          mode: 'records',
        }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || 'Không kéo được sheet GV.');
      const records: ParsedReportRecord[] = Array.isArray(data.records) ? data.records : [];
      const docTitle = typeof data.spreadsheetTitle === 'string' ? data.spreadsheetTitle.trim() : '';
      const selectedSheet = typeof data.selectedSheet === 'string' ? data.selectedSheet.trim() : '';
      const columnSummary = formatMappedHeadersSummary(data.mappedHeaders);
      const extractedName = docTitle
        ? extractTeacherNameFromSheetTitle(
            docTitle,
            Array.isArray(data.sheetNames) ? data.sheetNames : undefined
          )
        : '';
      const displayTeacherName = isPlaceholderTeacherName(teacher.teacherName)
        ? extractedName || teacher.code
        : teacher.teacherName.trim();

      mergeParsedRecordsIntoSessions(
        teacher,
        records,
        docTitle || undefined,
        extractedName || undefined,
        selectedSheet || undefined,
        columnSummary || undefined,
        typeof data.detectedWeekNumber === 'number' ? data.detectedWeekNumber : null
      );
      onNotify(
        `Đã kéo ${records.length} buổi từ ${displayTeacherName}${selectedSheet ? ` (Tab: ${selectedSheet})` : ''}.`,
        'success'
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Lỗi kéo sheet';
      onUpdateState((prev) => ({
        ...prev,
        teacherInputs: prev.teacherInputs.map((t) => (t.id === teacher.id ? { ...t, error: msg } : t)),
      }));
      onNotify(`${teacher.teacherName || teacher.code}: ${msg}`, 'error');
    } finally {
      setBusyId(null);
    }
  };

  const syncAllTeachers = async () => {
    await onSyncAllTeachers(syncWeek);
    onGoToResults();
  };

  const handleUploadTeacherFile = async (teacher: TeacherInputSheetConfig, file: File) => {
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array', cellDates: true });
      const sheetName = wb.SheetNames[0];
      const matrix = sheetToMatrixWithMerges(wb.Sheets[sheetName]);
      const parsed = parseWeeklyReportMatrix(matrix, teacher.code, sheetName);
      const detectedFromFile = extractTeacherNameFromSheetTitle(file.name, wb.SheetNames);
      mergeParsedRecordsIntoSessions(
        teacher,
        parsed.records,
        file.name,
        detectedFromFile || undefined,
        sheetName
      );
      onNotify(`Đã nạp ${parsed.records.length} buổi từ ${file.name}.`, 'success');
    } catch (err) {
      onNotify(`Lỗi đọc file ${file.name}: ${err instanceof Error ? err.message : ''}`, 'error');
    }
  };

  // --- Semester Class Master Data handlers ---
  const syncClassProfilesSheet = async () => {
    const url = (state.classProfileSheetUrl || '').trim();
    if (!url) {
      onNotify('Hãy dán link Google Sheet danh mục Lớp — Giáo viên — Giáo trình.', 'error');
      return;
    }
    setBusyId('classProfiles');
    try {
      const resp = await fetch('/api/fetch-sheet', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ urlOrId: url, mode: 'classProfiles' }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || 'Không tải được danh mục lớp.');
      const parsed = parseClassProfilesRows(data.rows || []);
      if (parsed.length === 0) {
        onNotify(
          'Không tìm thấy dòng hợp lệ (cần có cột Lớp và ít nhất cột Giáo viên hoặc Giáo trình).',
          'error'
        );
        return;
      }
      onUpdateState((prev) => ({ ...prev, classProfiles: parsed }));
      setShowProfilesList(true);
      onNotify(`Đã lưu cố định ${parsed.length} lớp cho cả học kỳ.`, 'success');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Lỗi tải danh mục lớp.', 'error');
    } finally {
      setBusyId(null);
    }
  };

  const handleUploadClassProfilesFile = async (file: File) => {
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const raw = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
      const parsed = parseClassProfilesRows(
        raw.map((r) => (Array.isArray(r) ? r.map((c) => String(c ?? '')) : []))
      );
      if (parsed.length === 0) {
        onNotify('File không có cột Lớp và Giáo viên/Giáo trình hợp lệ.', 'error');
        return;
      }
      onUpdateState((prev) => ({ ...prev, classProfiles: parsed }));
      setShowProfilesList(true);
      onNotify(`Đã nạp cố định ${parsed.length} lớp từ ${file.name}.`, 'success');
    } catch (err) {
      onNotify(`Lỗi đọc file: ${err instanceof Error ? err.message : ''}`, 'error');
    }
  };

  const handleExtractProfilesFromSessions = () => {
    if (state.sessions.length === 0) {
      onNotify('Chưa có buổi học nào để tự trích danh mục lớp. Hãy kéo dữ liệu giáo viên trước.', 'info');
      return;
    }
    const merged = extractClassProfilesFromSessions(state.sessions, state.classProfiles || []);
    onUpdateState((prev) => ({ ...prev, classProfiles: merged }));
    setShowProfilesList(true);
    onNotify(`Đã trích và lưu cố định ${merged.length} lớp từ dữ liệu hiện có.`, 'success');
  };

  const handleAddClassProfile = () => {
    const cls = normalizeClassName(newProfile.className);
    if (!cls) return;
    const teacherName = newProfile.teacherName.trim();
    const material = newProfile.material.trim();
    if (!teacherName && !material) return;
    const id = `cls_${cls.replace(/[^A-Z0-9]+/g, '_').toLowerCase()}`;
    onUpdateState((prev) => {
      const existsIdx = (prev.classProfiles || []).findIndex(
        (p) => normalizeClassName(p.className) === cls
      );
      if (existsIdx >= 0) {
        const next = [...prev.classProfiles];
        next[existsIdx] = {
          ...next[existsIdx],
          teacherName: teacherName || next[existsIdx].teacherName,
          material: material || next[existsIdx].material,
        };
        return { ...prev, classProfiles: next };
      }
      return {
        ...prev,
        classProfiles: [
          { id, className: cls, teacherName, material },
          ...(prev.classProfiles || []),
        ],
      };
    });
    setNewProfile({ className: '', teacherName, material });
  };

  // --- Target Report handlers ---
  const handleAddTargetReport = () => {
    onUpdateState((prev) => ({
      ...prev,
      targetReports: [...prev.targetReports, createNewTargetReport(prev.targetReports)],
    }));
  };

  const handleDeleteTargetReport = (reportId: string) => {
    onUpdateState((prev) => {
      const nextReports = prev.targetReports.filter((r) => r.id !== reportId);
      return {
        ...prev,
        targetReports: nextReports,
        sessions: rerouteSessionsToTargetReports(prev.sessions, nextReports),
      };
    });
  };

  const inspectTargetReport = async (report: TargetReportConfig, silent = false) => {
    const url = report.sheetUrl.trim();
    if (!url) {
      if (!silent) onNotify(`Hãy dán link cho ${report.code} trước khi quét format.`, 'error');
      return;
    }
    if (!silent) setBusyId(report.id);
    try {
      const resp = await fetch('/api/fetch-sheet', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          urlOrId: url,
          weekNumber: syncWeek === 'auto' ? undefined : syncWeek,
          mode: 'template',
        }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || 'Không quét được format.');

      const { docTitle, detectedClasses, appliedPrefixes } = applyInspectedReportData(
        report.id,
        data
      );
      if (!silent) {
        const clsInfo =
          detectedClasses.length > 0
            ? ` · Nhận ${detectedClasses.length} lớp`
            : appliedPrefixes.length > 0
            ? ` · Áp dụng khối/lớp: ${appliedPrefixes.join(', ')}`
            : '';
        onNotify(`Đã quét cột cho ${docTitle ? `"${docTitle}"` : report.code}${clsInfo}.`, 'success');
      }
    } catch (err) {
      if (!silent) onNotify(err instanceof Error ? err.message : 'Lỗi quét format.', 'error');
    } finally {
      if (!silent) setBusyId(null);
    }
  };

  const inspectAllTargets = async () => {
    const list = state.targetReports.filter((r) => r.sheetUrl.trim());
    if (list.length === 0) {
      onNotify('Chưa dán link nào trong danh sách file báo cáo đích.', 'info');
      return;
    }
    setIsInspectingAll(true);
    try {
      await runWithConcurrency(list, 5, async (rep) => {
        await inspectTargetReport(rep, true);
      });
      onNotify(`Đã quét xong format và danh sách lớp cho ${list.length} file báo cáo đích.`, 'success');
    } finally {
      setIsInspectingAll(false);
    }
  };

  const commitClassPrefixes = (reportId: string, rawText: string) => {
    const parsed = parseClassPrefixesInput(rawText);
    onUpdateState((prev) => {
      const nextReports = prev.targetReports.map((r) =>
        r.id === reportId ? { ...r, classPrefixes: parsed } : r
      );
      return {
        ...prev,
        targetReports: nextReports,
        sessions: rerouteSessionsToTargetReports(prev.sessions, nextReports),
      };
    });
    setPrefixDrafts((prev) => {
      const copy = { ...prev };
      delete copy[reportId];
      return copy;
    });
  };

  // --- Roster handlers ---
  const syncRosterSheet = async () => {
    const url = state.rosterSheetUrl.trim();
    if (!url) {
      onNotify('Hãy dán link Google Sheet danh sách học sinh.', 'error');
      return;
    }
    setBusyId('roster');
    try {
      const resp = await fetch('/api/fetch-sheet', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ urlOrId: url, mode: 'roster' }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || 'Không tải được danh sách HS.');
      const parsed = parseRosterRows(data.rows || []);
      if (parsed.length === 0) {
        onNotify('Không tìm thấy học sinh hợp lệ (cần cột Lớp và Họ tên).', 'error');
        return;
      }
      onUpdateState((prev) => ({ ...prev, roster: parsed }));
      onNotify(`Đã nạp ${parsed.length} học sinh.`, 'success');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Lỗi tải danh sách HS.', 'error');
    } finally {
      setBusyId(null);
    }
  };

  const handleUploadRosterFile = async (file: File) => {
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const raw = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
      const parsed = parseRosterRows(
        raw.map((r) => (Array.isArray(r) ? r.map((c) => String(c ?? '')) : []))
      );
      if (parsed.length === 0) {
        onNotify('File không có cột Lớp và Họ tên hợp lệ.', 'error');
        return;
      }
      onUpdateState((prev) => ({ ...prev, roster: parsed }));
      onNotify(`Đã nạp ${parsed.length} học sinh từ ${file.name}.`, 'success');
    } catch (err) {
      onNotify(`Lỗi đọc file: ${err instanceof Error ? err.message : ''}`, 'error');
    }
  };

  const handleAddStudent = () => {
    const cls = newStudent.className.trim().toUpperCase();
    const fullName = newStudent.fullName.trim();
    if (!cls || !fullName) return;
    const entry: StudentRosterEntry = {
      id: `st_${Date.now()}`,
      className: cls,
      fullName,
      aliases: newStudent.aliases
        .split(/[,;/]+/)
        .map((s) => s.trim())
        .filter(Boolean),
    };
    onUpdateState((prev) => ({ ...prev, roster: [entry, ...prev.roster] }));
    setNewStudent({ className: cls, fullName: '', aliases: '' });
  };

  return (
    <div className="space-y-6">
      {/* Section 1: Dynamic Teacher Input Links */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <h2 className="text-sm font-bold text-slate-900">
                1. Danh sách Google Sheet giáo viên
              </h2>
              <span className="px-2 py-0.5 text-[11px] font-mono font-semibold text-[#1E3A5F] bg-[#E7EEF6] rounded">
                {linkedTeacherCount > 0
                  ? `${linkedTeacherCount} GV đã gắn link`
                  : `${state.teacherInputs.length} dòng cấu hình`}
              </span>
            </div>
            <p className="text-xs text-slate-500 mt-0.5">
              Cấu hình 1 lần — hệ thống tự nhận tên giáo viên và tổng số giáo viên từ các link đã dán, tự động lưu để tái sử dụng cho các tuần sau.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <select
              aria-label="Chọn tuần cần kéo dữ liệu"
              value={syncWeek === 'auto' ? 'auto' : String(syncWeek)}
              onChange={(e) => {
                const v = e.target.value;
                onChangeSyncWeek(v === 'auto' ? 'auto' : Number(v));
              }}
              className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-md cursor-pointer"
            >
              <option value="auto">Tuần mới nhất (Tự động)</option>
              {WEEK_OPTIONS.map((w) => (
                <option key={w} value={w}>
                  Tuần {w} / Week {w}
                </option>
              ))}
            </select>
            <button
              type="button"
              onClick={() => setShowBulkPaste((v) => !v)}
              className={`inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium border rounded-md cursor-pointer ${
                showBulkPaste
                  ? 'border-[#1E3A5F] bg-[#E7EEF6]/60 text-[#1E3A5F]'
                  : 'border-slate-200 text-slate-700 bg-white hover:bg-slate-50'
              }`}
            >
              <Link2 className="w-3.5 h-3.5" aria-hidden="true" />
              Dán nhiều link
            </button>
            <button
              type="button"
              onClick={handleAddTeacherRow}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
            >
              <Plus className="w-3.5 h-3.5" aria-hidden="true" />
              Thêm giáo viên
            </button>
            <button
              type="button"
              onClick={onResetDemoData}
              className="px-2.5 py-1.5 text-xs font-medium text-slate-500 hover:text-slate-900 cursor-pointer"
              title="Nạp dữ liệu buổi học mẫu để xem thử giao diện (không xóa link bạn đã cấu hình)"
            >
              Xem dữ liệu mẫu
            </button>
            <button
              type="button"
              disabled={busyId !== null || isSyncingAll}
              onClick={() => void syncAllTeachers()}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded-md cursor-pointer disabled:opacity-50"
            >
              <RefreshCw
                className={`w-3.5 h-3.5 ${busyId || isSyncingAll ? 'animate-spin' : ''}`}
                aria-hidden="true"
              />
              {isSyncingAll ? 'Đang kéo nhanh...' : 'Kéo dữ liệu tất cả'}
            </button>
          </div>
        </div>

        {showBulkPaste && (
          <div className="px-5 py-3.5 bg-[#F8FAFC] border-b border-slate-200 space-y-2.5">
            <div className="text-xs font-semibold text-slate-800">
              Dán hàng loạt link Google Sheet của các giáo viên (mỗi link 1 dòng — tự động tạo hàng và nhận tên GV):
            </div>
            <textarea
              rows={4}
              value={bulkLinksText}
              onChange={(e) => setBulkLinksText(e.target.value)}
              placeholder={'https://docs.google.com/spreadsheets/d/...\nhttps://docs.google.com/spreadsheets/d/...'}
              className="w-full px-3 py-2 text-xs font-mono border border-slate-300 rounded-md bg-white focus:outline-none focus:ring-2 focus:ring-[#1E3A5F]/20"
            />
            <div className="flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => {
                  setShowBulkPaste(false);
                  setBulkLinksText('');
                }}
                className="px-3 py-1.5 text-xs text-slate-600 hover:text-slate-900 cursor-pointer"
              >
                Hủy
              </button>
              <button
                type="button"
                disabled={isAddingBulk}
                onClick={() => void handleApplyBulkLinks()}
                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded-md cursor-pointer disabled:opacity-50"
              >
                <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                {isAddingBulk ? 'Đang thêm...' : 'Thêm & tự nhận tên GV'}
              </button>
            </div>
          </div>
        )}

        <div className="overflow-x-auto">
          <table className="w-full text-xs">
            <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
              <tr>
                <th className="text-left font-medium px-4 py-2 w-16">Mã</th>
                <th className="text-left font-medium px-3 py-2 w-44">Giáo viên</th>
                <th className="text-left font-medium px-3 py-2">Link Google Sheet</th>
                <th className="text-right font-medium px-4 py-2 w-40">Thao tác</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {state.teacherInputs.length === 0 ? (
                <tr>
                  <td colSpan={4} className="px-5 py-6 text-center text-xs text-slate-500">
                    Chưa có giáo viên nào. Hãy bấm <strong>Thêm giáo viên</strong> hoặc <strong>Dán nhiều link</strong> ở trên.
                  </td>
                </tr>
              ) : (
                state.teacherInputs.map((t) => (
                  <tr key={t.id} className="hover:bg-slate-50/60 align-top">
                    <td className="px-4 py-2 font-mono font-semibold text-[#1E3A5F] whitespace-nowrap">
                      {t.code}
                    </td>
                    <td className="px-3 py-1.5">
                      <input
                        type="text"
                        aria-label={`Tên ${t.code}`}
                        placeholder="Tự nhận từ link hoặc nhập tay..."
                        value={t.teacherName}
                        onChange={(e) => {
                          const nextName = e.target.value;
                          onUpdateState((prev) => ({
                            ...prev,
                            teacherInputs: prev.teacherInputs.map((x) =>
                              x.id === t.id ? { ...x, teacherName: nextName } : x
                            ),
                            sessions: prev.sessions.map((s) =>
                              s.sourceSheetId === t.id ? { ...s, teacherName: nextName } : s
                            ),
                          }));
                        }}
                        className="w-full px-2 py-1 text-xs border border-slate-200 rounded bg-white"
                      />
                    </td>
                    <td className="px-3 py-1.5">
                      <input
                        type="text"
                        aria-label={`Link ${t.code}`}
                        placeholder="Dán link Google Sheet (quyền Viewer) — tự nhận tên GV..."
                        value={t.sheetUrl}
                        onChange={(e) => {
                          const val = e.target.value;
                          onUpdateState((prev) => ({
                            ...prev,
                            teacherInputs: prev.teacherInputs.map((x) =>
                              x.id === t.id ? { ...x, sheetUrl: val } : x
                            ),
                          }));
                          if (isSafeGoogleSheetsUrl(val)) {
                            void autoDetectTeacherMeta(t.id, val);
                          }
                        }}
                        className="w-full px-2 py-1 text-xs border border-slate-200 rounded bg-white"
                      />
                      {detectingId === t.id && (
                        <div className="text-[11px] text-[#1E3A5F] mt-0.5">
                          Đang tự nhận tên giáo viên từ link...
                        </div>
                      )}
                      {t.detectedDocTitle && detectingId !== t.id && (
                        <div
                          className="text-[11px] text-slate-500 mt-0.5 truncate"
                          title={t.detectedDocTitle}
                        >
                          Tên sheet:{' '}
                          <span className="font-medium text-slate-700">{t.detectedDocTitle}</span>
                        </div>
                      )}
                      {t.error && <div className="text-[11px] text-rose-600 mt-0.5">{t.error}</div>}
                      {t.recordCount !== undefined && !t.error && (
                        <div className="text-[11px] text-emerald-700 font-mono mt-0.5">
                          Đã kéo {t.recordCount} buổi
                          {t.lastPulledTab ? ` · Tab: ${t.lastPulledTab}` : ''}
                        </div>
                      )}
                      {t.detectedColumnSummary && !t.error && (
                        <div
                          className="text-[11px] text-slate-500 mt-0.5 truncate"
                          title={t.detectedColumnSummary}
                        >
                          Khớp cột: {t.detectedColumnSummary}
                        </div>
                      )}
                    </td>
                    <td className="px-4 py-1.5 text-right whitespace-nowrap">
                      <div className="inline-flex items-center gap-1.5">
                        <button
                          type="button"
                          disabled={busyId === t.id}
                          onClick={() => void syncTeacherSheet(t)}
                          className="px-2.5 py-1 text-[11px] font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded cursor-pointer disabled:opacity-50"
                        >
                          {busyId === t.id ? '...' : 'Kéo'}
                        </button>
                        <label className="inline-flex items-center gap-1 px-2 py-1 text-[11px] text-slate-600 border border-slate-200 hover:bg-slate-50 rounded cursor-pointer">
                          <Upload className="w-3 h-3" aria-hidden="true" />
                          File
                          <input
                            type="file"
                            accept=".xlsx,.xls,.csv"
                            className="hidden"
                            onChange={(e) => {
                              const f = e.target.files?.[0];
                              if (f) void handleUploadTeacherFile(t, f);
                              e.target.value = '';
                            }}
                          />
                        </label>
                        <button
                          type="button"
                          aria-label={`Xóa ${t.teacherName || t.code}`}
                          title="Xóa giáo viên này"
                          onClick={() => handleDeleteTeacherRow(t.id)}
                          className="p-1 text-slate-400 hover:text-rose-600 rounded cursor-pointer"
                        >
                          <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                        </button>
                      </div>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </section>

      {/* Section 2: Semester Master Data (Fixed Class -> Teacher & Material imported once) */}
      <section className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <h2 className="text-sm font-bold text-slate-900 inline-flex items-center gap-1.5">
                <BookOpen className="w-4 h-4 text-[#1E3A5F]" aria-hidden="true" />
                2. Giáo trình &amp; Giáo viên cố định cả học kỳ
              </h2>
              <span className="px-2 py-0.5 text-[11px] font-mono font-semibold text-emerald-800 bg-emerald-50 rounded">
                {(state.classProfiles || []).length} lớp đã lưu
              </span>
            </div>
            <p className="text-xs text-slate-500 mt-0.5">
              Nhập 1 lần đầu học kỳ và duy trì xuyên suốt. Các tuần sau chỉ cần kéo nội dung bài học, ngày học, BTVN và nhận xét — hệ thống tự gắn đúng tên Giáo viên và Giáo trình cho từng lớp.
            </p>
          </div>
          <button
            type="button"
            onClick={() => setShowProfilesList((v) => !v)}
            className="inline-flex items-center gap-1 text-xs font-medium text-slate-600 hover:text-[#1E3A5F] cursor-pointer"
          >
            {showProfilesList ? (
              <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
            ) : (
              <ChevronRight className="w-3.5 h-3.5" aria-hidden="true" />
            )}
            {showProfilesList ? 'Ẩn danh mục lớp' : 'Xem / sửa danh mục lớp'}
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <input
            type="text"
            aria-label="Link Google Sheet danh mục lớp và giáo trình"
            placeholder="Dán link Google Sheet phân công cố định (cột: Lớp | Giáo viên | Giáo trình/Sách)..."
            value={state.classProfileSheetUrl ?? ''}
            onChange={(e) =>
              onUpdateState((prev) => ({ ...prev, classProfileSheetUrl: e.target.value }))
            }
            className="flex-1 min-w-[240px] px-3 py-1.5 text-xs border border-slate-200 rounded bg-white"
          />
          <button
            type="button"
            disabled={busyId === 'classProfiles'}
            onClick={() => void syncClassProfilesSheet()}
            className="px-3 py-1.5 text-xs font-medium text-slate-800 bg-slate-100 hover:bg-slate-200 rounded cursor-pointer disabled:opacity-50"
          >
            {busyId === 'classProfiles' ? 'Đang tải...' : 'Tải Sheet'}
          </button>
          <label className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-slate-700 border border-slate-200 hover:bg-slate-50 rounded cursor-pointer">
            <Upload className="w-3.5 h-3.5" aria-hidden="true" />
            Excel/CSV
            <input
              type="file"
              accept=".xlsx,.xls,.csv"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) void handleUploadClassProfilesFile(f);
                e.target.value = '';
              }}
            />
          </label>
          <button
            type="button"
            onClick={handleExtractProfilesFromSessions}
            className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-[#1E3A5F] bg-[#E7EEF6] hover:bg-[#d8e4f0] rounded cursor-pointer"
            title="Tự tổng hợp danh sách Lớp → Giáo viên & Giáo trình từ các buổi học đã kéo để lưu cố định cho cả học kỳ"
          >
            <Sparkles className="w-3.5 h-3.5" aria-hidden="true" />
            Lưu từ dữ liệu đã kéo
          </button>
        </div>

        <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer select-none">
          <input
            type="checkbox"
            checked={state.preferSemesterProfile !== false}
            onChange={(e) =>
              onUpdateState((prev) => ({ ...prev, preferSemesterProfile: e.target.checked }))
            }
            className="accent-[#1E3A5F]"
          />
          <span>
            Tự điền &amp; giữ chuẩn Giáo trình, Giáo viên theo danh mục cố định này mỗi khi cập nhật dữ liệu tuần mới
          </span>
        </label>

        {showProfilesList && (
          <div className="pt-3 border-t border-slate-100 space-y-2.5">
            <div className="flex flex-wrap items-center gap-2">
              <input
                type="text"
                placeholder="Lớp (6A1)"
                value={newProfile.className}
                onChange={(e) => setNewProfile((p) => ({ ...p, className: e.target.value }))}
                className="w-24 px-2 py-1 text-xs font-mono border border-slate-200 rounded"
              />
              <input
                type="text"
                placeholder="Tên giáo viên phụ trách"
                value={newProfile.teacherName}
                onChange={(e) => setNewProfile((p) => ({ ...p, teacherName: e.target.value }))}
                className="w-44 px-2 py-1 text-xs border border-slate-200 rounded"
              />
              <input
                type="text"
                placeholder="Tên sách / Giáo trình cố định (VD: Global Success 6)"
                value={newProfile.material}
                onChange={(e) => setNewProfile((p) => ({ ...p, material: e.target.value }))}
                className="flex-1 min-w-[200px] px-2 py-1 text-xs border border-slate-200 rounded"
              />
              <button
                type="button"
                onClick={handleAddClassProfile}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-slate-800 bg-slate-100 hover:bg-slate-200 rounded cursor-pointer"
              >
                <Plus className="w-3 h-3" aria-hidden="true" />
                Lưu lớp
              </button>
            </div>

            {(state.classProfiles || []).length === 0 ? (
              <div className="text-xs text-slate-400 py-3 text-center border border-dashed border-slate-200 rounded">
                Chưa có lớp nào trong danh mục cố định. Hãy tải file/sheet phân công, bấm &ldquo;Lưu từ dữ liệu đã kéo&rdquo;, hoặc thêm tay ở trên.
              </div>
            ) : (
              <div className="max-h-60 overflow-y-auto grid-scroll border border-slate-200 rounded">
                <table className="w-full text-xs">
                  <thead className="bg-slate-50 text-slate-600 border-b border-slate-200 sticky top-0">
                    <tr>
                      <th className="text-left font-medium px-3 py-1.5 w-24">Lớp</th>
                      <th className="text-left font-medium px-3 py-1.5 w-48">Giáo viên cố định</th>
                      <th className="text-left font-medium px-3 py-1.5">Giáo trình / Sách cố định</th>
                      <th className="w-10" />
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {(state.classProfiles || []).map((prof) => (
                      <tr key={prof.id} className="hover:bg-slate-50">
                        <td className="px-3 py-1.5 font-mono font-semibold text-[#1E3A5F]">
                          {prof.className}
                        </td>
                        <td className="px-3 py-1">
                          <input
                            type="text"
                            value={prof.teacherName}
                            onChange={(e) => {
                              const val = e.target.value;
                              onUpdateState((prev) => ({
                                ...prev,
                                classProfiles: (prev.classProfiles || []).map((x) =>
                                  x.id === prof.id ? { ...x, teacherName: val } : x
                                ),
                              }));
                            }}
                            className="w-full px-2 py-0.5 text-xs border border-slate-200 rounded bg-white"
                          />
                        </td>
                        <td className="px-3 py-1">
                          <input
                            type="text"
                            value={prof.material}
                            onChange={(e) => {
                              const val = e.target.value;
                              onUpdateState((prev) => ({
                                ...prev,
                                classProfiles: (prev.classProfiles || []).map((x) =>
                                  x.id === prof.id ? { ...x, material: val } : x
                                ),
                              }));
                            }}
                            className="w-full px-2 py-0.5 text-xs border border-slate-200 rounded bg-white"
                          />
                        </td>
                        <td className="px-2 py-1 text-right">
                          <button
                            type="button"
                            aria-label={`Xóa cấu hình lớp ${prof.className}`}
                            onClick={() =>
                              onUpdateState((prev) => ({
                                ...prev,
                                classProfiles: (prev.classProfiles || []).filter(
                                  (x) => x.id !== prof.id
                                ),
                              }))
                            }
                            className="p-1 text-slate-400 hover:text-rose-600 cursor-pointer"
                          >
                            <Trash2 className="w-3 h-3" aria-hidden="true" />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}
      </section>

      {/* Section 3: Student Roster Link */}
      <section className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="text-sm font-bold text-slate-900">
              3. Link Danh sách học sinh ({state.roster.length} HS)
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Dùng để đối chiếu chuẩn hóa tên học sinh khi AI gợi ý dịch cột Nhận xét giáo viên.
            </p>
          </div>
          <button
            type="button"
            onClick={() => setShowRosterList((v) => !v)}
            className="inline-flex items-center gap-1 text-xs font-medium text-slate-600 hover:text-[#1E3A5F] cursor-pointer"
          >
            {showRosterList ? (
              <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
            ) : (
              <ChevronRight className="w-3.5 h-3.5" aria-hidden="true" />
            )}
            {showRosterList ? 'Ẩn danh sách' : 'Xem / thêm HS'}
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <input
            type="text"
            placeholder="Dán link Google Sheet danh sách HS (cột: Lớp | Họ tên | Tên gọi khác)..."
            value={state.rosterSheetUrl}
            onChange={(e) =>
              onUpdateState((prev) => ({ ...prev, rosterSheetUrl: e.target.value }))
            }
            className="flex-1 min-w-[240px] px-3 py-1.5 text-xs border border-slate-200 rounded bg-white"
          />
          <button
            type="button"
            disabled={busyId === 'roster'}
            onClick={() => void syncRosterSheet()}
            className="px-3 py-1.5 text-xs font-medium text-slate-800 bg-slate-100 hover:bg-slate-200 rounded cursor-pointer disabled:opacity-50"
          >
            {busyId === 'roster' ? 'Đang tải...' : 'Tải Sheet'}
          </button>
          <label className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-slate-700 border border-slate-200 hover:bg-slate-50 rounded cursor-pointer">
            <Upload className="w-3.5 h-3.5" aria-hidden="true" />
            Excel/CSV
            <input
              type="file"
              accept=".xlsx,.xls,.csv"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) void handleUploadRosterFile(f);
                e.target.value = '';
              }}
            />
          </label>
        </div>

        {showRosterList && (
          <div className="pt-3 border-t border-slate-100 space-y-2.5">
            <div className="flex flex-wrap items-center gap-2">
              <input
                type="text"
                placeholder="Lớp (6A1)"
                value={newStudent.className}
                onChange={(e) => setNewStudent((p) => ({ ...p, className: e.target.value }))}
                className="w-24 px-2 py-1 text-xs font-mono border border-slate-200 rounded"
              />
              <input
                type="text"
                placeholder="Họ và tên có dấu"
                value={newStudent.fullName}
                onChange={(e) => setNewStudent((p) => ({ ...p, fullName: e.target.value }))}
                className="flex-1 min-w-[160px] px-2 py-1 text-xs border border-slate-200 rounded"
              />
              <input
                type="text"
                placeholder="Tên gọi khác (cách bởi dấu phẩy)"
                value={newStudent.aliases}
                onChange={(e) => setNewStudent((p) => ({ ...p, aliases: e.target.value }))}
                className="flex-1 min-w-[160px] px-2 py-1 text-xs border border-slate-200 rounded"
              />
              <button
                type="button"
                onClick={handleAddStudent}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-slate-800 bg-slate-100 hover:bg-slate-200 rounded cursor-pointer"
              >
                <Plus className="w-3 h-3" aria-hidden="true" />
                Thêm
              </button>
            </div>
            <div className="max-h-52 overflow-y-auto grid-scroll border border-slate-200 rounded">
              <table className="w-full text-xs">
                <tbody className="divide-y divide-slate-100">
                  {state.roster.map((st) => (
                    <tr key={st.id} className="hover:bg-slate-50">
                      <td className="px-3 py-1.5 font-mono font-semibold text-[#1E3A5F] w-20">
                        {st.className}
                      </td>
                      <td className="px-3 py-1.5 font-medium text-slate-900">{st.fullName}</td>
                      <td className="px-3 py-1.5 text-slate-500">
                        {st.aliases.join(', ') || '—'}
                      </td>
                      <td className="px-2 py-1.5 text-right w-10">
                        <button
                          type="button"
                          onClick={() =>
                            onUpdateState((prev) => ({
                              ...prev,
                              roster: prev.roster.filter((x) => x.id !== st.id),
                            }))
                          }
                          className="p-1 text-slate-400 hover:text-rose-600 cursor-pointer"
                        >
                          <Trash2 className="w-3 h-3" aria-hidden="true" />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </section>

      {/* Section 4: Dynamic Target Report Links */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <h2 className="text-sm font-bold text-slate-900">
                4. Danh sách file báo cáo đích
              </h2>
              <span className="px-2 py-0.5 text-[11px] font-mono font-semibold text-[#1E3A5F] bg-[#E7EEF6] rounded">
                {state.targetReports.length} báo cáo
              </span>
            </div>
            <p className="text-xs text-slate-500 mt-0.5">
              Dán link file báo cáo mục tiêu — hệ thống tự quét tiêu đề cột và danh sách lớp/khối để phân loại chính xác từng lớp vào đúng báo cáo.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handleAddTargetReport}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
            >
              <Plus className="w-3.5 h-3.5" aria-hidden="true" />
              Thêm báo cáo
            </button>
            <button
              type="button"
              disabled={busyId !== null || isInspectingAll}
              onClick={() => void inspectAllTargets()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-800 bg-slate-100 hover:bg-slate-200 rounded-md cursor-pointer disabled:opacity-50"
            >
              <RefreshCw
                className={`w-3.5 h-3.5 ${busyId || isInspectingAll ? 'animate-spin' : ''}`}
                aria-hidden="true"
              />
              {isInspectingAll ? 'Đang quét...' : 'Quét tất cả báo cáo'}
            </button>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-xs">
            <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
              <tr>
                <th className="text-left font-medium px-4 py-2 w-16">Mã</th>
                <th className="text-left font-medium px-3 py-2 w-52">Tên file báo cáo</th>
                <th className="text-left font-medium px-3 py-2 w-56">Lớp / Khối áp dụng</th>
                <th className="text-left font-medium px-3 py-2">Link Google Sheet đích</th>
                <th className="text-right font-medium px-4 py-2 w-28">Thao tác</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {state.targetReports.length === 0 ? (
                <tr>
                  <td colSpan={5} className="px-5 py-6 text-center text-xs text-slate-500">
                    Chưa có file báo cáo đích nào. Hãy bấm <strong>Thêm báo cáo</strong> ở trên.
                  </td>
                </tr>
              ) : (
                state.targetReports.map((rep) => {
                  const safeLink = isSafeGoogleSheetsUrl(rep.sheetUrl);
                  const prefixInputVal =
                    rep.id in prefixDrafts ? prefixDrafts[rep.id] : rep.classPrefixes.join(', ');
                  return (
                    <tr key={rep.id} className="hover:bg-slate-50/60 align-top">
                      <td className="px-4 py-2 font-mono font-semibold text-[#1E3A5F] whitespace-nowrap">
                        {rep.code}
                      </td>
                      <td className="px-3 py-2">
                        <input
                          type="text"
                          aria-label={`Tên ${rep.code}`}
                          value={rep.label}
                          onChange={(e) =>
                            onUpdateState((prev) => ({
                              ...prev,
                              targetReports: prev.targetReports.map((r) =>
                                r.id === rep.id ? { ...r, label: e.target.value } : r
                              ),
                            }))
                          }
                          className="w-full px-2 py-1 text-xs border border-slate-200 rounded bg-white"
                        />
                      </td>
                      <td className="px-3 py-2">
                        <input
                          type="text"
                          aria-label={`Lớp áp dụng ${rep.code}`}
                          placeholder="VD: 1, 2, 3, 4, 5 hoặc 6A1, 6A2..."
                          value={prefixInputVal}
                          onChange={(e) =>
                            setPrefixDrafts((prev) => ({ ...prev, [rep.id]: e.target.value }))
                          }
                          onBlur={() => {
                            if (rep.id in prefixDrafts) {
                              commitClassPrefixes(rep.id, prefixDrafts[rep.id]);
                            }
                          }}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter' && rep.id in prefixDrafts) {
                              e.currentTarget.blur();
                            }
                          }}
                          className="w-full px-2 py-1 text-xs font-mono border border-slate-200 rounded bg-white"
                        />
                        <div className="text-[10px] text-slate-400 mt-0.5">
                          {rep.classPrefixes.length > 0
                            ? `Khớp ${rep.classPrefixes.length} mã lớp/khối`
                            : 'Chưa gán khối/lớp (tự điền khi quét link)'}
                        </div>
                      </td>
                      <td className="px-3 py-2">
                        <div className="flex items-center gap-1.5">
                          <input
                            type="text"
                            aria-label={`Link ${rep.code}`}
                            placeholder="Dán link Google Sheet — tự nhận tên, cột & lớp..."
                            value={rep.sheetUrl}
                            onChange={(e) => {
                              const val = e.target.value;
                              onUpdateState((prev) => ({
                                ...prev,
                                targetReports: prev.targetReports.map((r) =>
                                  r.id === rep.id ? { ...r, sheetUrl: val } : r
                                ),
                              }));
                              if (isSafeGoogleSheetsUrl(val)) {
                                void autoDetectReportMeta(rep.id, val);
                              }
                            }}
                            className="flex-1 px-2 py-1 text-xs border border-slate-200 rounded bg-white"
                          />
                          {safeLink && (
                            <a
                              href={rep.sheetUrl.trim()}
                              target="_blank"
                              rel="noopener noreferrer"
                              className="p-1 text-slate-400 hover:text-[#1E3A5F]"
                              title="Mở Sheet đích"
                            >
                              <ExternalLink className="w-3.5 h-3.5" aria-hidden="true" />
                            </a>
                          )}
                        </div>
                        {detectingId === rep.id && (
                          <div className="text-[11px] text-[#1E3A5F] mt-0.5">
                            Đang tự nhận tên file, cột &amp; lớp từ link...
                          </div>
                        )}
                        {rep.detectedFromLink ? (
                          <div className="inline-flex items-center gap-1 text-[11px] text-emerald-700 mt-0.5">
                            <CheckCircle2 className="w-3 h-3" aria-hidden="true" />
                            Đã khớp{' '}
                            {
                              rep.columns.filter(
                                (c) => c.field !== 'origComment' && c.field !== 'aiComment'
                              ).length
                            }{' '}
                            cột
                            {rep.detectedSheetName ? ` · Tab: ${rep.detectedSheetName}` : ''}
                            {rep.availableWeeks && rep.availableWeeks.length > 0
                              ? ` · ${rep.availableWeeks.length} tuần (${rep.availableWeeks.slice(0, 3).map((w) => `T${w}`).join(', ')}${rep.availableWeeks.length > 3 ? '…' : ''})`
                              : ''}
                          </div>
                        ) : (
                          rep.detectedDocTitle &&
                          detectingId !== rep.id && (
                            <div
                              className="text-[11px] text-slate-500 mt-0.5 truncate"
                              title={rep.detectedDocTitle}
                            >
                              Đã nhận tên sheet:{' '}
                              <span className="font-medium text-slate-700">
                                {rep.detectedDocTitle}
                              </span>
                            </div>
                          )
                        )}
                      </td>
                      <td className="px-4 py-2 text-right whitespace-nowrap">
                        <div className="inline-flex items-center gap-1.5">
                          <button
                            type="button"
                            disabled={busyId === rep.id}
                            onClick={() => void inspectTargetReport(rep)}
                            className="px-2.5 py-1 text-[11px] font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded cursor-pointer disabled:opacity-50"
                          >
                            {busyId === rep.id ? '...' : 'Quét'}
                          </button>
                          <button
                            type="button"
                            aria-label={`Xóa báo cáo ${rep.code}`}
                            title="Xóa báo cáo này"
                            onClick={() => handleDeleteTargetReport(rep.id)}
                            className="p-1 text-slate-400 hover:text-rose-600 rounded cursor-pointer"
                          >
                            <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </section>

      {/* Section 5: Custom Local Translation Phrasebook (0-AI Rules) */}
      <section className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <h2 className="text-sm font-bold text-slate-900 inline-flex items-center gap-1.5">
                <Sparkles className="w-4 h-4 text-[#1E3A5F]" aria-hidden="true" />
                5. Quy tắc dịch nhanh &amp; Mẫu câu cố định (Không cần AI)
              </h2>
              <span className="px-2 py-0.5 text-[11px] font-mono font-semibold text-[#1E3A5F] bg-[#E7EEF6] rounded">
                {(state.translationRules || []).length} quy tắc riêng
              </span>
            </div>
            <p className="text-xs text-slate-500 mt-0.5">
              Hệ thống đã tích hợp sẵn bộ dịch quy tắc + bộ nhớ đệm cho các nhận xét phổ biến, BTVN (WB/SB/Worksheet), giáo trình và buổi nghỉ (0 lượt gọi AI). Bạn có thể thêm thêm các mẫu câu riêng hay lặp lại của giáo viên tại đây.
            </p>
          </div>
          <button
            type="button"
            onClick={() => setShowRulesList((v) => !v)}
            className="inline-flex items-center gap-1 text-xs font-medium text-slate-600 hover:text-[#1E3A5F] cursor-pointer"
          >
            {showRulesList ? (
              <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
            ) : (
              <ChevronRight className="w-3.5 h-3.5" aria-hidden="true" />
            )}
            {showRulesList ? 'Thu gọn' : 'Quản lý mẫu câu'}
          </button>
        </div>

        {showRulesList && (
          <div className="space-y-3 pt-1">
            <div className="grid grid-cols-1 md:grid-cols-[1fr_1fr_auto] gap-2">
              <input
                type="text"
                aria-label="Mẫu câu tiếng Anh"
                placeholder="Câu tiếng Anh GV hay dùng (VD: Good energy today)"
                value={newRule.pattern}
                onChange={(e) => setNewRule((p) => ({ ...p, pattern: e.target.value }))}
                className="px-2.5 py-1.5 text-xs border border-slate-200 rounded bg-white"
              />
              <input
                type="text"
                aria-label="Bản dịch tiếng Việt chuẩn"
                placeholder="Bản dịch tiếng Việt cố định (VD: Cả lớp hôm nay học rất sôi nổi.)"
                value={newRule.replacement}
                onChange={(e) => setNewRule((p) => ({ ...p, replacement: e.target.value }))}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' && newRule.pattern.trim() && newRule.replacement.trim()) {
                    const pat = newRule.pattern.trim();
                    const rep = newRule.replacement.trim();
                    onUpdateState((prev) => ({
                      ...prev,
                      translationRules: [
                        { id: `rule_${Date.now()}`, pattern: pat, replacement: rep },
                        ...(prev.translationRules || []),
                      ],
                    }));
                    setNewRule({ pattern: '', replacement: '' });
                  }
                }}
                className="px-2.5 py-1.5 text-xs border border-slate-200 rounded bg-white"
              />
              <button
                type="button"
                onClick={() => {
                  const pat = newRule.pattern.trim();
                  const rep = newRule.replacement.trim();
                  if (!pat || !rep) return;
                  onUpdateState((prev) => ({
                    ...prev,
                    translationRules: [
                      { id: `rule_${Date.now()}`, pattern: pat, replacement: rep },
                      ...(prev.translationRules || []),
                    ],
                  }));
                  setNewRule({ pattern: '', replacement: '' });
                  onNotify('Đã thêm quy tắc dịch nhanh (0 AI).', 'success');
                }}
                className="inline-flex items-center justify-center gap-1 px-3 py-1.5 text-xs font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                Thêm quy tắc
              </button>
            </div>

            {(state.translationRules || []).length === 0 ? (
              <div className="text-xs text-slate-500 bg-slate-50 border border-slate-200 rounded p-3">
                Chưa có quy tắc riêng nào. Bộ dịch quy tắc mặc định (BTVN Workbook/Worksheet, Lớp nghỉ học, Good class, All students participated well, tên HS...) vẫn đang hoạt động tự động.
              </div>
            ) : (
              <div className="border border-slate-200 rounded-md overflow-hidden">
                <table className="w-full text-xs">
                  <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                    <tr>
                      <th className="text-left font-medium px-3 py-1.5 w-[45%]">Tiếng Anh gốc</th>
                      <th className="text-left font-medium px-3 py-1.5">Bản dịch tiếng Việt cố định</th>
                      <th className="text-right font-medium px-3 py-1.5 w-12">Xóa</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {(state.translationRules || []).map((rule) => (
                      <tr key={rule.id} className="hover:bg-slate-50/60">
                        <td className="px-3 py-1.5 font-mono text-slate-700">{rule.pattern}</td>
                        <td className="px-3 py-1.5 text-slate-900">{rule.replacement}</td>
                        <td className="px-3 py-1.5 text-right">
                          <button
                            type="button"
                            aria-label={`Xóa quy tắc ${rule.pattern}`}
                            onClick={() =>
                              onUpdateState((prev) => ({
                                ...prev,
                                translationRules: (prev.translationRules || []).filter(
                                  (r) => r.id !== rule.id
                                ),
                              }))
                            }
                            className="p-1 text-slate-400 hover:text-rose-600 rounded cursor-pointer"
                          >
                            <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}
      </section>
    </div>
  );
}
