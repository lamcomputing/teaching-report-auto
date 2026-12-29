import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowDown,
  ArrowDownAZ,
  ArrowLeft,
  ArrowUp,
  ArrowUpAZ,
  BookOpen,
  Check,
  ChevronDown,
  Copy,
  Download,
  ExternalLink,
  EyeOff,
  FilterX,
  GripVertical,
  ListFilter,
  RefreshCw,
  RotateCcw,
  Search,
  Settings,
  SlidersHorizontal,
  Sparkles,
  Zap,
} from 'lucide-react';
import {
  ClassSemesterProfile,
  StationSessionRecord,
  StationState,
  TargetReportColumnDef,
  TargetReportColumnKey,
  TargetReportConfig,
} from '../types/station';
import {
  buildTargetReportMatrix,
  exportTargetReportExcel,
  getDefaultReportSchema,
  inferTargetReportId,
  isSafeGoogleSheetsUrl,
  matrixToTsv,
  mergeMaterialWithSemesterProfile,
  NON_EXPORT_COLUMN_FIELDS,
} from '../lib/stationEngine';
import { inferWeekNumberFromDate, normalizeClassName, parseDateSortKey } from '../lib/normalizers';

interface SimpleResultTabProps {
  state: StationState;
  syncWeek: 'auto' | number;
  onChangeSyncWeek: (w: 'auto' | number) => void;
  onUpsertSession: (baseSession: StationSessionRecord, patch: Partial<StationSessionRecord>) => void;
  onUpdateReport: (reportId: string, updater: (r: TargetReportConfig) => TargetReportConfig) => void;
  onAssignClassToReport: (className: string, reportId: string) => void;
  onBatchApplyTranslations: (updates: Array<{ id: string; patch: Partial<StationSessionRecord> }>) => void;
  onRefreshConfiguredSheets: (overrideWeek?: 'auto' | number) => Promise<void>;
  isRefreshing: boolean;
  /** Only given to admins */
  onGoToConfig?: () => void;
  onLoadDemoData: () => void;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'error') => void;
}

const WEEK_OPTIONS = Array.from({ length: 40 }, (_, i) => i + 1);

type TranslateEngine = 'local' | 'fast' | 'ai';
type EmptyMode = 'all' | 'non_empty' | 'empty';

interface CellCoord {
  r: number;
  c: number;
}

interface GridSelection {
  anchor: CellCoord;
  focus: CellCoord;
  mode: 'cell' | 'row' | 'col' | 'all';
}

const EDITABLE_FIELDS = new Set<TargetReportColumnKey>([
  'material',
  'teachingNotes',
  'homework',
  'notes',
  'comment',
  'origComment',
  'aiComment',
]);

function colIndexToLetter(index: number): string {
  let n = index;
  let s = '';
  while (n >= 0) {
    s = String.fromCharCode((n % 26) + 65) + s;
    n = Math.floor(n / 26) - 1;
  }
  return s;
}

function getNormalizedRange(sel: GridSelection | null): {
  r1: number;
  r2: number;
  c1: number;
  c2: number;
} | null {
  if (!sel) return null;
  return {
    r1: Math.min(sel.anchor.r, sel.focus.r),
    r2: Math.max(sel.anchor.r, sel.focus.r),
    c1: Math.min(sel.anchor.c, sel.focus.c),
    c2: Math.max(sel.anchor.c, sel.focus.c),
  };
}

interface ColumnFilterState {
  emptyMode: EmptyMode;
  /** When set, ONLY rows whose cell value (or EMPTY_TOKEN) is in this set pass */
  selectedValues: string[] | null;
}

interface SortState {
  field: TargetReportColumnKey;
  direction: 'asc' | 'desc';
}

const EMPTY_TOKEN = '__EMPTY__';

const DEFAULT_ALL_REPORT: TargetReportConfig = {
  id: 'all',
  code: 'TongHop',
  label: 'Tổng hợp báo cáo',
  sheetUrl: '',
  layout: 'vertical',
  classPatternNote: '',
  classPrefixes: [],
  columns: [
    { header: 'Lớp', field: 'className' },
    { header: 'Ngày học', field: 'date' },
    { header: 'Giáo trình', field: 'material' },
    { header: 'Nội dung bài học', field: 'teachingNotes' },
    { header: 'BTVN', field: 'homework' },
    { header: 'Nhận xét giáo viên', field: 'comment' },
    { header: 'Nhận xét gốc', field: 'origComment' },
    { header: 'Gợi ý dịch', field: 'aiComment' },
  ],
  horizontalHeaderLabel: 'Lớp/Ngày học',
  horizontalRows: [],
  detectedFromLink: false,
};

function getColWidthWeight(field: TargetReportColumnKey): number {
  switch (field) {
    case 'className':
      return 8;
    case 'date':
      return 8.5;
    case 'teacherName':
      return 9;
    case 'material':
      return 11;
    case 'teachingNotes':
      return 16.5;
    case 'homework':
      return 12;
    case 'comment':
      return 16;
    case 'origComment':
      return 13;
    case 'aiComment':
      return 14;
    case 'notes':
      return 11;
    default:
      return 8;
  }
}

function reorderList<T>(list: T[], fromIdx: number, toIdx: number): T[] {
  if (fromIdx === toIdx || fromIdx < 0 || toIdx < 0 || fromIdx >= list.length || toIdx >= list.length) {
    return list;
  }
  const next = [...list];
  const [moved] = next.splice(fromIdx, 1);
  next.splice(toIdx, 0, moved);
  return next;
}

function sessionHasData(s: StationSessionRecord): boolean {
  return Boolean(
    s.origMaterial.trim() ||
      s.origTeachingNotes.trim() ||
      s.origHomework.trim() ||
      s.origComment.trim() ||
      s.finalMaterial.trim() ||
      s.finalTeachingNotes.trim() ||
      s.finalHomework.trim() ||
      s.finalComment.trim()
  );
}

function getDisplayCellValue(s: StationSessionRecord, field: TargetReportColumnKey): string {
  switch (field) {
    case 'className':
      return s.className.trim();
    case 'date':
      return s.date.trim();
    case 'teacherName':
      return s.teacherName.trim();
    case 'material':
      return (s.finalMaterial || s.origMaterial).trim();
    case 'teachingNotes':
      return (s.finalTeachingNotes || s.origTeachingNotes).trim();
    case 'homework':
      return (s.finalHomework || s.origHomework).trim();
    case 'comment':
      return s.finalComment.trim();
    case 'origComment':
      return s.origComment.trim();
    case 'aiComment':
      return s.aiComment.trim();
    case 'notes':
      return (s.finalNotes || s.origNotes).trim();
    default:
      return '';
  }
}

function isFilterActive(f?: ColumnFilterState): boolean {
  if (!f) return false;
  return f.emptyMode !== 'all' || f.selectedValues !== null;
}

export function SimpleResultTab({
  state,
  syncWeek,
  onChangeSyncWeek,
  onUpsertSession,
  onUpdateReport,
  onAssignClassToReport,
  onBatchApplyTranslations,
  onRefreshConfiguredSheets,
  isRefreshing,
  onGoToConfig,
  onLoadDemoData,
  onNotify,
}: SimpleResultTabProps) {
  const [selectedReportId, setSelectedReportId] = useState<string>('ALL');
  const [selectedWeek, setSelectedWeek] = useState<'ALL' | number>('ALL');
  const [allReportConfig, setAllReportConfig] = useState<TargetReportConfig>(DEFAULT_ALL_REPORT);
  const [query, setQuery] = useState('');
  const [showCopyMenu, setShowCopyMenu] = useState(false);
  const [translateEngine, setTranslateEngine] = useState<TranslateEngine>('fast');
  const [isBatchTranslating, setIsBatchTranslating] = useState(false);
  const [busyRowId, setBusyRowId] = useState<string | null>(null);
  const [copiedJustNow, setCopiedJustNow] = useState(false);

  // Per-column Google Sheets-style Sort & Filter state (rendered as fixed overlay so never clipped!)
  const [sortState, setSortState] = useState<SortState | null>({ field: 'date', direction: 'desc' });
  const [colFilters, setColFilters] = useState<Partial<Record<TargetReportColumnKey, ColumnFilterState>>>({});
  const [openFilterCol, setOpenFilterCol] = useState<TargetReportColumnKey | null>(null);
  const [openFilterFullIdx, setOpenFilterFullIdx] = useState<number | null>(null);
  const [filterPopoverPos, setFilterPopoverPos] = useState<{ top: number; left: number } | null>(null);
  const [filterSearch, setFilterSearch] = useState('');

  // Column customization popover & drag-reorder state
  const [showColMenu, setShowColMenu] = useState(false);
  const [dragIndex, setDragIndex] = useState<number | null>(null);
  const [dragOverIndex, setDragOverIndex] = useState<number | null>(null);
  const colMenuRef = useRef<HTMLDivElement | null>(null);
  const copyMenuRef = useRef<HTMLDivElement | null>(null);
  const filterPopoverRef = useRef<HTMLDivElement | null>(null);

  // Google Sheets-style cell / range / row / column selection & inline editing
  const [selection, setSelection] = useState<GridSelection | null>(null);
  const [editingCell, setEditingCell] = useState<CellCoord | null>(null);
  const [isDraggingSelect, setIsDraggingSelect] = useState(false);
  const gridContainerRef = useRef<HTMLDivElement | null>(null);

  // Reset selectedReportId if the report was deleted in Config
  useEffect(() => {
    if (selectedReportId === 'ALL' || selectedReportId === 'UNMATCHED') return;
    if (!state.targetReports.some((r) => r.id === selectedReportId)) {
      setSelectedReportId('ALL');
    }
  }, [selectedReportId, state.targetReports]);

  useEffect(() => {
    if (!showColMenu && !openFilterCol && !showCopyMenu) return;
    const handleOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      if (showColMenu && colMenuRef.current && !colMenuRef.current.contains(target)) {
        setShowColMenu(false);
      }
      if (showCopyMenu && copyMenuRef.current && !copyMenuRef.current.contains(target)) {
        setShowCopyMenu(false);
      }
      if (openFilterCol && filterPopoverRef.current && !filterPopoverRef.current.contains(target)) {
        setOpenFilterCol(null);
        setOpenFilterFullIdx(null);
        setFilterPopoverPos(null);
        setFilterSearch('');
      }
    };
    const handleResize = () => {
      if (openFilterCol) {
        setOpenFilterCol(null);
        setOpenFilterFullIdx(null);
        setFilterPopoverPos(null);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    window.addEventListener('resize', handleResize);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      window.removeEventListener('resize', handleResize);
    };
  }, [showColMenu, openFilterCol, showCopyMenu]);

  // Live map of teacher names and semester class profiles from Config tab
  const teacherNameById = useMemo(() => {
    const map = new Map<string, string>();
    for (const t of state.teacherInputs) {
      if (t.teacherName.trim()) {
        map.set(t.id, t.teacherName.trim());
      }
    }
    return map;
  }, [state.teacherInputs]);

  const classProfileByClass = useMemo(() => {
    const map = new Map<string, ClassSemesterProfile>();
    for (const p of state.classProfiles || []) {
      map.set(normalizeClassName(p.className), p);
    }
    return map;
  }, [state.classProfiles]);

  // Resolve live teacher names, fixed semester textbook/teacher, weekNumber, and exact targetReportId
  const resolvedSessions = useMemo(() => {
    const preferProfile = state.preferSemesterProfile !== false;
    return state.sessions.map((s) => {
      const prof = classProfileByClass.get(normalizeClassName(s.className));
      const liveTeacher =
        (preferProfile && prof?.teacherName.trim()) ||
        (s.sourceSheetId && teacherNameById.get(s.sourceSheetId)) ||
        s.teacherName ||
        prof?.teacherName.trim() ||
        '';
      const liveOrigMaterial = mergeMaterialWithSemesterProfile(
        s.origMaterial,
        prof?.material,
        preferProfile
      );
      const liveTargetId =
        prof?.targetReportId || inferTargetReportId(s.className, state.targetReports);
      const liveWeekNumber = s.weekNumber ?? inferWeekNumberFromDate(s.date);
      if (
        liveTeacher === s.teacherName &&
        liveOrigMaterial === s.origMaterial &&
        liveTargetId === s.targetReportId &&
        liveWeekNumber === s.weekNumber
      ) {
        return s;
      }
      return {
        ...s,
        teacherName: liveTeacher,
        origMaterial: liveOrigMaterial,
        targetReportId: liveTargetId,
        weekNumber: liveWeekNumber,
      };
    });
  }, [
    state.sessions,
    state.targetReports,
    state.preferSemesterProfile,
    teacherNameById,
    classProfileByClass,
  ]);

  // Available week numbers from both synced sessions AND target report tabs (e.g. "Tuần 17", "Tuần 19")
  const weekFilterOptions = useMemo(() => {
    const counts = new Map<number, number>();
    for (const s of resolvedSessions) {
      if (typeof s.weekNumber === 'number' && s.weekNumber >= 1) {
        counts.set(s.weekNumber, (counts.get(s.weekNumber) ?? 0) + 1);
      }
    }
    for (const rep of state.targetReports) {
      for (const w of rep.availableWeeks || []) {
        if (!counts.has(w)) counts.set(w, 0);
      }
    }
    return Array.from(counts.entries())
      .map(([week, count]) => ({ week, count }))
      .sort((a, b) => b.week - a.week);
  }, [resolvedSessions, state.targetReports]);

  // Week-scoped sessions so report dropdown counts stay accurate for the active week
  const weekScopedSessions = useMemo(() => {
    if (selectedWeek === 'ALL') return resolvedSessions;
    return resolvedSessions.filter((s) => s.weekNumber === selectedWeek);
  }, [resolvedSessions, selectedWeek]);

  const sessionCountByReport = useMemo(() => {
    const counts = new Map<string, number>();
    let unmatched = 0;
    for (const s of weekScopedSessions) {
      if (!s.targetReportId) {
        unmatched++;
      } else {
        counts.set(s.targetReportId, (counts.get(s.targetReportId) ?? 0) + 1);
      }
    }
    return { counts, unmatched };
  }, [weekScopedSessions]);

  const rosterByClass = useMemo(() => {
    const map = new Map<string, Array<{ fullName: string; aliases: string[] }>>();
    for (const st of state.roster) {
      const key = normalizeClassName(st.className);
      const list = map.get(key) ?? [];
      list.push({ fullName: st.fullName, aliases: st.aliases });
      map.set(key, list);
    }
    return map;
  }, [state.roster]);

  const activeReport = useMemo(
    () =>
      selectedReportId === 'ALL' || selectedReportId === 'UNMATCHED'
        ? allReportConfig
        : state.targetReports.find((r) => r.id === selectedReportId) ?? allReportConfig,
    [selectedReportId, state.targetReports, allReportConfig]
  );

  // Strictly scoped REAL rows only — never injects fake TKB/Gavin/Jordan placeholder sessions!
  const reportScopedRows = useMemo(() => {
    if (selectedReportId === 'ALL') return weekScopedSessions;
    if (selectedReportId === 'UNMATCHED') {
      return weekScopedSessions.filter((s) => !s.targetReportId);
    }
    return weekScopedSessions.filter((s) => s.targetReportId === selectedReportId);
  }, [weekScopedSessions, selectedReportId]);

  const activeFilterCount = useMemo(
    () => Object.values(colFilters).filter((f) => isFilterActive(f)).length,
    [colFilters]
  );

  const visibleRows = useMemo(() => {
    const q = query.trim().toLowerCase();
    const filtered = reportScopedRows.filter((row) => {
      // Apply per-column filters
      for (const [fieldKey, fState] of Object.entries(colFilters) as Array<
        [TargetReportColumnKey, ColumnFilterState | undefined]
      >) {
        if (!fState || !isFilterActive(fState)) continue;
        const val = getDisplayCellValue(row, fieldKey);
        if (fState.emptyMode === 'non_empty' && !val) return false;
        if (fState.emptyMode === 'empty' && val) return false;
        if (fState.selectedValues !== null) {
          const token = val || EMPTY_TOKEN;
          if (!fState.selectedValues.includes(token)) return false;
        }
      }

      if (q) {
        const hay = `${row.className} ${row.date} ${row.teacherName} ${row.origMaterial} ${row.finalTeachingNotes} ${row.origComment} ${row.aiComment} ${row.finalComment}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    // Apply active sort
    const sorted = [...filtered].sort((a, b) => {
      if (sortState) {
        const dir = sortState.direction === 'asc' ? 1 : -1;
        if (sortState.field === 'date') {
          const cmp = parseDateSortKey(a.date) - parseDateSortKey(b.date);
          if (cmp !== 0) return cmp * dir;
        } else {
          const va = getDisplayCellValue(a, sortState.field);
          const vb = getDisplayCellValue(b, sortState.field);
          // Push empty strings to bottom regardless of direction
          if (!va && vb) return 1;
          if (va && !vb) return -1;
          const cmp = va.localeCompare(vb, 'vi', { numeric: true });
          if (cmp !== 0) return cmp * dir;
        }
      }
      // Stable tie-breaker: rows with data first, then class name
      const hasA = sessionHasData(a) ? 0 : 1;
      const hasB = sessionHasData(b) ? 0 : 1;
      if (hasA !== hasB) return hasA - hasB;
      return a.className.localeCompare(b.className, 'vi', { numeric: true });
    });

    return sorted;
  }, [reportScopedRows, colFilters, query, sortState]);

  const pendingTranslateRows = useMemo(
    () => visibleRows.filter((r) => sessionHasData(r) && !r.aiComment && r.status === 'pending'),
    [visibleRows]
  );

  const missingDataCount = useMemo(
    () => visibleRows.filter((r) => !sessionHasData(r)).length,
    [visibleRows]
  );

  const activeColumns: TargetReportColumnDef[] = useMemo(
    () => activeReport.columns,
    [activeReport.columns]
  );

  const visibleColumns = useMemo(() => {
    const items = activeColumns
      .map((item, fullIndex) => ({ item, fullIndex }))
      .filter((entry) => !entry.item.hidden);
    return items.length > 0
      ? items
      : activeColumns.map((item, fullIndex) => ({ item, fullIndex }));
  }, [activeColumns]);

  const hiddenCount = useMemo(
    () => activeColumns.filter((c) => c.hidden).length,
    [activeColumns]
  );

  // Compute unique value options for the currently opened column filter popover
  const openColValueOptions = useMemo(() => {
    if (!openFilterCol) return [];
    const counts = new Map<string, number>();
    // Count across rows filtered by OTHER columns (classic Google Sheets cascading filter behavior!)
    for (const row of reportScopedRows) {
      let passesOthers = true;
      for (const [fieldKey, fState] of Object.entries(colFilters) as Array<
        [TargetReportColumnKey, ColumnFilterState | undefined]
      >) {
        if (fieldKey === openFilterCol || !fState || !isFilterActive(fState)) continue;
        const v = getDisplayCellValue(row, fieldKey);
        if (fState.emptyMode === 'non_empty' && !v) {
          passesOthers = false;
          break;
        }
        if (fState.emptyMode === 'empty' && v) {
          passesOthers = false;
          break;
        }
        if (fState.selectedValues !== null) {
          const t = v || EMPTY_TOKEN;
          if (!fState.selectedValues.includes(t)) {
            passesOthers = false;
            break;
          }
        }
      }
      if (!passesOthers) continue;
      const val = getDisplayCellValue(row, openFilterCol);
      const token = val || EMPTY_TOKEN;
      counts.set(token, (counts.get(token) ?? 0) + 1);
    }

    const entries = Array.from(counts.entries()).map(([token, count]) => ({
      token,
      label: token === EMPTY_TOKEN ? '(Ô trống)' : token,
      count,
    }));

    entries.sort((a, b) => {
      if (a.token === EMPTY_TOKEN) return 1;
      if (b.token === EMPTY_TOKEN) return -1;
      if (openFilterCol === 'date') {
        return parseDateSortKey(b.token) - parseDateSortKey(a.token);
      }
      return a.label.localeCompare(b.label, 'vi', { numeric: true });
    });

    return entries;
  }, [openFilterCol, reportScopedRows, colFilters]);

  const updateColFilter = (
    field: TargetReportColumnKey,
    updater: (prev: ColumnFilterState) => ColumnFilterState
  ) => {
    setColFilters((prev) => {
      const current: ColumnFilterState = prev[field] ?? { emptyMode: 'all', selectedValues: null };
      const next = updater(current);
      if (!isFilterActive(next)) {
        const copy = { ...prev };
        delete copy[field];
        return copy;
      }
      return { ...prev, [field]: next };
    });
  };

  const clearAllFilters = () => {
    setColFilters({});
    setSelectedWeek('ALL');
    setQuery('');
    setSortState({ field: 'date', direction: 'desc' });
    setOpenFilterCol(null);
    setOpenFilterFullIdx(null);
    setFilterPopoverPos(null);
  };

  const visibleColWidths = useMemo(() => {
    const weights = visibleColumns.map((c) => getColWidthWeight(c.item.field));
    const total = weights.reduce((sum, w) => sum + w, 0) || 1;
    return weights.map((w) => `${((w / total) * 100).toFixed(2)}%`);
  }, [visibleColumns]);

  const mutateColumns = (updater: (list: TargetReportColumnDef[]) => TargetReportColumnDef[]) => {
    if (selectedReportId === 'ALL') {
      setAllReportConfig((prev) => ({ ...prev, columns: updater(prev.columns) }));
      return;
    }
    onUpdateReport(activeReport.id, (rep) => ({ ...rep, columns: updater(rep.columns) }));
  };

  const toggleColumnHidden = (fullIndex: number) => {
    mutateColumns((list) => {
      const target = list[fullIndex];
      if (!target) return list;
      const visibleNow = list.filter((x) => !x.hidden).length;
      if (!target.hidden && visibleNow <= 1) {
        onNotify('Cần giữ lại ít nhất 1 cột hiển thị.', 'info');
        return list;
      }
      return list.map((item, idx) => (idx === fullIndex ? { ...item, hidden: !item.hidden } : item));
    });
  };

  const moveColumn = (fromIdx: number, toIdx: number) => {
    mutateColumns((list) => reorderList(list, fromIdx, toIdx));
  };

  const resetColumns = () => {
    const defaults = getDefaultReportSchema(activeReport.id);
    if (selectedReportId === 'ALL') {
      setAllReportConfig(DEFAULT_ALL_REPORT);
    } else {
      onUpdateReport(activeReport.id, (rep) => ({ ...rep, columns: defaults.columns }));
    }
    onNotify(`Đã đặt lại thứ tự cột mặc định cho ${activeReport.code}.`, 'info');
  };

  const runTranslate = async (targets: StationSessionRecord[], forcedEngine?: TranslateEngine) => {
    const engine = forcedEngine ?? translateEngine;
    const withContent = targets.filter((t) => sessionHasData(t));
    if (withContent.length === 0) {
      onNotify('Không có dòng nào có nội dung để dịch.', 'info');
      return;
    }

    if (withContent.length > 1) setIsBatchTranslating(true);
    else setBusyRowId(withContent[0].id);

    const t0 = performance.now();
    try {
      const payloadItems = withContent.map((s) => ({
        id: s.id,
        className: s.className,
        date: s.date,
        teacherName: s.teacherName,
        material: s.origMaterial,
        teachingNotes: s.origTeachingNotes,
        homework: s.origHomework,
        comment: s.origComment,
        notes: s.origNotes,
        students: rosterByClass.get(normalizeClassName(s.className)) ?? [],
      }));

      // Auto-chunk large weekly batches (60 rows per request) so full-week bulk translation never hits batch limits
      const CHUNK_SIZE = 60;
      const allResults: Array<Record<string, unknown>> = [];
      let totalLocal = 0;
      let totalCache = 0;
      let totalAi = 0;
      let failedCount = 0;
      let lastError = '';

      for (let i = 0; i < payloadItems.length; i += CHUNK_SIZE) {
        const slice = payloadItems.slice(i, i + CHUNK_SIZE);
        let data;
        try {
          const resp = await fetch('/api/translate', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              engine,
              items: slice,
              customRules: state.translationRules ?? [],
            }),
          });
          data = await resp.json().catch(() => {
            throw new Error(`Máy chủ của app không phản hồi đúng (mã ${resp.status}). Hãy kiểm tra bản publish.`);
          });
          if (!resp.ok) throw new Error(data.error || 'Không dịch được tự động.');
        } catch (err) {
          // Keep the results of the other requests
          failedCount += slice.length;
          lastError = err instanceof Error ? err.message : 'Lỗi dịch thuật.';
          continue;
        }
        failedCount += Array.isArray(data.failedIds) ? data.failedIds.length : 0;
        if (data.failureReason) lastError = String(data.failureReason);
        if (Array.isArray(data.results)) {
          allResults.push(...(data.results as Array<Record<string, unknown>>));
        }
        if (data.stats) {
          totalLocal += Number(data.stats.localCount ?? 0);
          totalCache += Number(data.stats.cacheCount ?? 0);
          totalAi += Number(data.stats.aiCount ?? 0);
        }
      }

      const updates: Array<{ id: string; patch: Partial<StationSessionRecord> }> = allResults.map(
        (res: Record<string, unknown>) => {
          const hasAmb = Array.isArray(res.ambiguousNames) && res.ambiguousNames.length > 0;
          const commentVi = String(res.commentVi ?? '');
          return {
            id: String(res.id),
            patch: {
              aiMaterial: String(res.materialVi ?? ''),
              aiTeachingNotes: String(res.teachingNotesVi ?? ''),
              aiHomework: String(res.homeworkVi ?? ''),
              aiNotes: String(res.notesVi ?? ''),
              finalMaterial: String(res.materialVi ?? ''),
              finalTeachingNotes: String(res.teachingNotesVi ?? ''),
              finalHomework: String(res.homeworkVi ?? ''),
              finalNotes: String(res.notesVi ?? ''),
              aiComment: commentVi,
              finalComment: hasAmb ? '' : commentVi,
              matchedStudents: Array.isArray(res.matchedStudents) ? (res.matchedStudents as string[]) : [],
              ambiguousNames: Array.isArray(res.ambiguousNames)
                ? (res.ambiguousNames as Array<{ mentioned: string; candidates: string[] }>)
                : [],
              isAbsent: Boolean(res.isAbsent),
              needsReview: Boolean(res.needsReview),
              reviewNote: String(res.reviewNote ?? ''),
              status: 'suggested',
            },
          };
        }
      );

      onBatchApplyTranslations(updates);
      if (failedCount > 0) {
        onNotify(
          `Đã dịch ${updates.length} buổi, ${failedCount} buổi chưa dịch được. Bấm dịch lại để thử tiếp.${lastError ? ` (${lastError})` : ''}`,
          'error'
        );
        return;
      }
      const sec = ((performance.now() - t0) / 1000).toFixed(1);
      const noAiCount = totalLocal + totalCache;
      const modelLabel =
        engine === 'local'
          ? 'Quy tắc (0 AI)'
          : engine === 'fast'
            ? 'Gemini Flash Lite'
            : 'Gemini Helium';
      const breakdown =
        engine === 'local'
          ? `100% quy tắc nhanh — không dùng AI`
          : noAiCount > 0 && totalAi > 0
            ? `${noAiCount} lớp dùng quy tắc/bộ nhớ (0 AI), ${totalAi} lớp dùng ${modelLabel}`
            : noAiCount > 0
              ? `100% dùng quy tắc/bộ nhớ — 0 lượt gọi AI`
              : `${modelLabel}`;
      onNotify(`Đã dịch ${updates.length} lớp (${breakdown} · ${sec}s).`, 'success');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Lỗi dịch thuật.', 'error');
    } finally {
      setIsBatchTranslating(false);
      setBusyRowId(null);
    }
  };

  const handleResolveAmbiguous = (
    row: StationSessionRecord,
    mentioned: string,
    fullName: string
  ) => {
    const escaped = mentioned.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(`\\b${escaped}\\b`, 'gi');
    const nextAi = row.aiComment.replace(regex, fullName);
    const nextFinal = (row.finalComment || nextAi).replace(regex, fullName);
    const remaining = row.ambiguousNames.filter((a) => a.mentioned !== mentioned);

    onUpsertSession(row, {
      aiComment: nextAi,
      finalComment: nextFinal,
      matchedStudents: Array.from(new Set([...row.matchedStudents, fullName])),
      ambiguousNames: remaining,
      needsReview: remaining.length > 0 || row.isAbsent,
      reviewNote: remaining.length > 0 ? row.reviewNote : '',
    });
    onNotify(`Đã chọn "${fullName}" cho lớp ${row.className}.`, 'success');
  };

  const handleUseSuggestion = (row: StationSessionRecord) => {
    if (!row.aiComment) return;
    onUpsertSession(row, {
      finalComment: row.aiComment,
      status: 'approved',
      reviewedAt: new Date().toISOString(),
    });
  };

  const exportableReport: TargetReportConfig = useMemo(
    () => ({
      ...activeReport,
      layout: 'vertical',
    }),
    [activeReport]
  );

  const exportableColCount = useMemo(
    () => visibleColumns.filter((c) => !NON_EXPORT_COLUMN_FIELDS.has(c.item.field)).length,
    [visibleColumns]
  );

  const writeTextToClipboard = async (text: string) => {
    try {
      await navigator.clipboard.writeText(text);
    } catch {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      document.execCommand('copy');
      document.body.removeChild(ta);
    }
  };

  const untranslatedNote = (rows: StationSessionRecord[]) => {
    const n = rows.filter((r) => r.origComment.trim() && !r.finalComment.trim()).length;
    return n > 0 ? ` Lưu ý: ${n} hàng chưa có nhận xét tiếng Việt nên cột nhận xét để trống.` : '';
  };

  const triggerCopiedFlash = () => {
    setCopiedJustNow(true);
    window.setTimeout(() => setCopiedJustNow(false), 2000);
  };

  const normalizedRange = useMemo(() => getNormalizedRange(selection), [selection]);

  // Clear selection/edit if rows or columns shrink below selected indices
  useEffect(() => {
    if (!selection) return;
    if (
      selection.anchor.r >= visibleRows.length ||
      selection.focus.r >= visibleRows.length ||
      selection.anchor.c >= visibleColumns.length ||
      selection.focus.c >= visibleColumns.length
    ) {
      setSelection(null);
      setEditingCell(null);
    }
  }, [selection, visibleRows.length, visibleColumns.length]);

  useEffect(() => {
    if (!isDraggingSelect) return;
    const stopDrag = () => setIsDraggingSelect(false);
    window.addEventListener('mouseup', stopDrag);
    return () => window.removeEventListener('mouseup', stopDrag);
  }, [isDraggingSelect]);

  const handleCopySingleCell = async (r: number, c: number) => {
    const row = visibleRows[r];
    const colDef = visibleColumns[c];
    if (!row || !colDef) return;
    const val = getDisplayCellValue(row, colDef.item.field);
    await writeTextToClipboard(val);
    triggerCopiedFlash();
    onNotify(`Đã copy ô ${colIndexToLetter(c)}${r + 1} (${colDef.item.header}).`, 'success');
  };

  const handleCopySingleRow = async (r: number, withHeader = false) => {
    const row = visibleRows[r];
    if (!row) return;
    const matrix = buildTargetReportMatrix(exportableReport, [row], withHeader);
    await writeTextToClipboard(matrixToTsv(matrix));
    triggerCopiedFlash();
    onNotify(
      `Đã copy hàng ${r + 1} (lớp ${row.className} · ${exportableColCount} cột báo cáo). Dán Ctrl+V vào Google Sheet!${untranslatedNote([row])}`,
      'success'
    );
  };

  const handleCopySelection = async (withHeader = false) => {
    if (!selection || !normalizedRange) {
      await handleCopyReport(withHeader);
      return;
    }

    const { r1, r2, c1, c2 } = normalizedRange;
    const rowSlice = visibleRows.slice(r1, r2 + 1);
    if (rowSlice.length === 0) return;

    // Whole row(s) or whole table selected -> copy report columns cleanly (excluding helper columns)
    if (selection.mode === 'row' || selection.mode === 'all') {
      const matrix = buildTargetReportMatrix(exportableReport, rowSlice, withHeader);
      await writeTextToClipboard(matrixToTsv(matrix));
      triggerCopiedFlash();
      const label =
        selection.mode === 'all'
          ? `cả bảng (${rowSlice.length} hàng)`
          : rowSlice.length === 1
          ? `hàng ${r1 + 1} (lớp ${rowSlice[0].className})`
          : `${rowSlice.length} hàng (${r1 + 1}–${r2 + 1})`;
      onNotify(
        `Đã copy ${label}${withHeader ? ' kèm dòng tiêu đề cột' : ''} (${exportableColCount} cột báo cáo).${untranslatedNote(rowSlice)}`,
        'success'
      );
      return;
    }

    // Single cell -> copy raw cell text (no extra tab/newline)
    if (r1 === r2 && c1 === c2) {
      await handleCopySingleCell(r1, c1);
      return;
    }

    // Rectangular range or column(s) -> build exact TSV of selected cells
    const colSlice = visibleColumns.slice(c1, c2 + 1);
    const matrix: string[][] = [];
    if (withHeader) {
      matrix.push(colSlice.map((col) => col.item.header));
    }
    for (const row of rowSlice) {
      matrix.push(colSlice.map((col) => getDisplayCellValue(row, col.item.field)));
    }
    await writeTextToClipboard(matrixToTsv(matrix));
    triggerCopiedFlash();
    const cellCount = rowSlice.length * colSlice.length;
    const rangeRef = `${colIndexToLetter(c1)}${r1 + 1}:${colIndexToLetter(c2)}${r2 + 1}`;
    onNotify(`Đã copy vùng ${rangeRef} (${cellCount} ô). Dán Ctrl+V thẳng vào Google Sheet!`, 'success');
  };

  const handleCopyReport = async (withHeader = false) => {
    if (visibleRows.length === 0) {
      onNotify('Không có dòng dữ liệu nào để copy.', 'info');
      return;
    }
    const matrix = buildTargetReportMatrix(exportableReport, visibleRows, withHeader);
    await writeTextToClipboard(matrixToTsv(matrix));
    triggerCopiedFlash();
    onNotify(
      `Đã copy ${visibleRows.length} hàng${withHeader ? ' kèm dòng tiêu đề cột' : ''} (${exportableColCount} cột báo cáo của ${activeReport.code}). Dán Ctrl+V thẳng vào Google Sheet!${untranslatedNote(visibleRows)}`,
      'success'
    );
  };

  // Keyboard navigation & Ctrl+C / Cmd+C just like Google Sheets
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (!selection) return;
      const activeEl = document.activeElement;
      const isInInput =
        activeEl instanceof HTMLInputElement ||
        activeEl instanceof HTMLTextAreaElement ||
        activeEl instanceof HTMLSelectElement;

      if (e.key === 'Escape') {
        if (editingCell) {
          setEditingCell(null);
        } else {
          setSelection(null);
        }
        return;
      }

      // If currently typing inside a cell textarea or toolbar input, don't hijack keys
      if (editingCell || isInInput) return;

      const isCopyCombo = (e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c';
      if (isCopyCombo) {
        const nativeTextSel = window.getSelection()?.toString();
        if (nativeTextSel && nativeTextSel.length > 0) return;
        e.preventDefault();
        void handleCopySelection();
        return;
      }

      if (e.key === 'Enter' || e.key === 'F2') {
        const colDef = visibleColumns[selection.anchor.c];
        if (colDef && EDITABLE_FIELDS.has(colDef.item.field)) {
          e.preventDefault();
          setEditingCell({ r: selection.anchor.r, c: selection.anchor.c });
        }
        return;
      }

      const maxR = visibleRows.length - 1;
      const maxC = visibleColumns.length - 1;
      if (maxR < 0 || maxC < 0) return;

      let dr = 0;
      let dc = 0;
      if (e.key === 'ArrowUp') dr = -1;
      else if (e.key === 'ArrowDown') dr = 1;
      else if (e.key === 'ArrowLeft') dc = -1;
      else if (e.key === 'ArrowRight') dc = 1;
      else return;

      e.preventDefault();
      if (e.shiftKey) {
        setSelection((prev) =>
          prev
            ? {
                ...prev,
                mode: 'cell',
                focus: {
                  r: Math.max(0, Math.min(maxR, prev.focus.r + dr)),
                  c: Math.max(0, Math.min(maxC, prev.focus.c + dc)),
                },
              }
            : null
        );
      } else {
        const nextR = Math.max(0, Math.min(maxR, selection.anchor.r + dr));
        const nextC = Math.max(0, Math.min(maxC, selection.anchor.c + dc));
        setSelection({
          anchor: { r: nextR, c: nextC },
          focus: { r: nextR, c: nextC },
          mode: 'cell',
        });
      }
    };

    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  });

  const selectionMeta = useMemo(() => {
    if (!selection || !normalizedRange) return null;
    const { r1, r2, c1, c2 } = normalizedRange;
    const rowCount = r2 - r1 + 1;
    const colCount = c2 - c1 + 1;
    const singleCell = r1 === r2 && c1 === c2 && selection.mode === 'cell';

    if (selection.mode === 'all') {
      return {
        refBadge: `A1:${colIndexToLetter(c2)}${r2 + 1}`,
        buttonLabel: `Copy cả bảng (${rowCount})`,
        previewText: `Đang chọn toàn bộ ${rowCount} hàng`,
      };
    }
    if (selection.mode === 'row') {
      return {
        refBadge: rowCount === 1 ? `Hàng ${r1 + 1}` : `Hàng ${r1 + 1}:${r2 + 1}`,
        buttonLabel: rowCount === 1 ? `Copy hàng ${r1 + 1}` : `Copy ${rowCount} hàng`,
        previewText:
          rowCount === 1
            ? `Đang chọn hàng ${r1 + 1} (lớp ${visibleRows[r1]?.className ?? ''})`
            : `Đang chọn ${rowCount} hàng (${r1 + 1}–${r2 + 1})`,
      };
    }
    if (selection.mode === 'col') {
      const colRef =
        colCount === 1
          ? `Cột ${colIndexToLetter(c1)}`
          : `Cột ${colIndexToLetter(c1)}:${colIndexToLetter(c2)}`;
      return {
        refBadge: colRef,
        buttonLabel: `Copy ${colRef}`,
        previewText: `Đang chọn ${colRef} (${rowCount * colCount} ô)`,
      };
    }
    if (singleCell) {
      const cellRef = `${colIndexToLetter(c1)}${r1 + 1}`;
      const colDef = visibleColumns[c1];
      const row = visibleRows[r1];
      const val = row && colDef ? getDisplayCellValue(row, colDef.item.field) : '';
      return {
        refBadge: cellRef,
        buttonLabel: `Copy ô ${cellRef}`,
        previewText: val || '(Ô trống)',
      };
    }
    const rangeRef = `${colIndexToLetter(c1)}${r1 + 1}:${colIndexToLetter(c2)}${r2 + 1}`;
    return {
      refBadge: rangeRef,
      buttonLabel: `Copy vùng (${rowCount}×${colCount})`,
      previewText: `Đang chọn ${rowCount} hàng × ${colCount} cột (${rowCount * colCount} ô)`,
    };
  }, [selection, normalizedRange, visibleRows, visibleColumns]);

  const handleDownloadExcel = () => {
    if (visibleRows.length === 0) return;
    const matrix = buildTargetReportMatrix(exportableReport, visibleRows, true);
    const dateTag =
      selectedWeek !== 'ALL'
        ? `Tuan_${selectedWeek}`
        : colFilters.date?.selectedValues?.length === 1
          ? colFilters.date.selectedValues[0]
          : 'BaoCao';
    exportTargetReportExcel(exportableReport, matrix, dateTag);
    onNotify(`Đã tải Excel ${activeReport.code}${selectedWeek !== 'ALL' ? ` (Tuần ${selectedWeek})` : ''}.${untranslatedNote(visibleRows)}`, 'success');
  };

  const renderEditableTextOrView = (
    isEditing: boolean,
    value: string,
    placeholder: string,
    ariaLabel: string,
    onChange: (nextVal: string) => void,
    toneClass = 'text-slate-800',
    rows = 4
  ) => {
    if (isEditing) {
      return (
        <textarea
          autoFocus
          rows={rows}
          aria-label={ariaLabel}
          placeholder={placeholder}
          value={value}
          onChange={(e) => onChange(e.target.value)}
          onBlur={() => setEditingCell(null)}
          className={`w-full px-2.5 py-2 text-xs ${toneClass} bg-white focus:outline-none focus:ring-2 focus:ring-inset focus:ring-[#1A73E8] resize-y leading-relaxed block placeholder:text-slate-300`}
        />
      );
    }
    return (
      <div className={`px-2.5 py-2 text-xs leading-relaxed whitespace-pre-wrap break-words min-h-[54px] ${value ? toneClass : 'text-slate-300 italic'}`}>
        {value || placeholder}
      </div>
    );
  };

  const renderCell = (
    row: StationSessionRecord,
    field: TargetReportColumnKey,
    headerLabel: string,
    hasData: boolean,
    isEditing: boolean
  ) => {
    const isBusy = busyRowId === row.id || isBatchTranslating;

    switch (field) {
      case 'className': {
        const safeSrc = isSafeGoogleSheetsUrl(row.sourceSheetUrl);
        return (
          <div className="px-2.5 py-2 whitespace-nowrap">
            <div className="flex items-center gap-1.5">
              <span className="font-mono font-bold text-[#1E3A5F]">{row.className}</span>
              {safeSrc && (
                <a
                  href={row.sourceSheetUrl.trim()}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="text-slate-400 hover:text-[#1E3A5F]"
                  title="Mở sheet gốc của GV"
                >
                  <ExternalLink className="w-3 h-3" aria-hidden="true" />
                </a>
              )}
            </div>
            {row.teacherName && (
              <div className="text-[11px] text-slate-400 mt-0.5">{row.teacherName}</div>
            )}
            {!hasData && (
              <div className="text-[11px] font-medium text-slate-400 italic mt-0.5">Chưa có DL</div>
            )}
            {row.isAbsent && (
              <div className="text-[11px] font-semibold text-amber-800 mt-0.5">Nghỉ học</div>
            )}
            {!row.targetReportId && state.targetReports.length > 0 && (
              <div className="mt-1" onMouseDown={(e) => e.stopPropagation()}>
                <select
                  aria-label={`Gán lớp ${row.className} vào báo cáo`}
                  defaultValue=""
                  onChange={(e) => {
                    const targetId = e.target.value;
                    if (targetId) onAssignClassToReport(row.className, targetId);
                  }}
                  className="max-w-[120px] px-1.5 py-0.5 text-[10px] font-medium text-amber-900 bg-amber-50 border border-amber-300 rounded cursor-pointer"
                >
                  <option value="">+ Gán báo cáo...</option>
                  {state.targetReports.map((rep) => (
                    <option key={rep.id} value={rep.id}>
                      {rep.code}: {rep.label}
                    </option>
                  ))}
                </select>
              </div>
            )}
          </div>
        );
      }

      case 'date':
        return (
          <div className="px-2.5 py-2 whitespace-nowrap tabular-nums">
            <div className="font-mono text-slate-700">{row.date}</div>
            {row.weekNumber && (
              <div className="text-[10px] font-mono text-slate-400 mt-0.5">
                Tuần {row.weekNumber}
              </div>
            )}
          </div>
        );

      case 'teacherName':
        return <div className="px-2.5 py-2 text-slate-700 whitespace-nowrap">{row.teacherName || '—'}</div>;

      case 'material':
        return renderEditableTextOrView(
          isEditing,
          row.finalMaterial || row.origMaterial,
          hasData ? '—' : 'Chưa có dữ liệu...',
          `${headerLabel} lớp ${row.className}`,
          (v) => onUpsertSession(row, { finalMaterial: v }),
          'text-slate-800',
          3
        );

      case 'teachingNotes':
        return renderEditableTextOrView(
          isEditing,
          row.finalTeachingNotes || row.origTeachingNotes,
          hasData ? '—' : 'Chưa có dữ liệu...',
          `${headerLabel} lớp ${row.className}`,
          (v) => onUpsertSession(row, { finalTeachingNotes: v }),
          'text-slate-800',
          4
        );

      case 'homework':
        return renderEditableTextOrView(
          isEditing,
          row.finalHomework || row.origHomework,
          '—',
          `${headerLabel} lớp ${row.className}`,
          (v) => onUpsertSession(row, { finalHomework: v }),
          'text-slate-800',
          3
        );

      case 'notes':
        return renderEditableTextOrView(
          isEditing,
          row.finalNotes || row.origNotes,
          '—',
          `${headerLabel} lớp ${row.className}`,
          (v) => onUpsertSession(row, { finalNotes: v }),
          'text-slate-800',
          3
        );

      case 'comment':
        return (
          <div className="bg-emerald-50/20 h-full">
            {renderEditableTextOrView(
              isEditing,
              row.finalComment,
              "Nhấp đúp để nhập hoặc bấm 'Dùng gợi ý'...",
              `${headerLabel} lớp ${row.className}`,
              (v) =>
                onUpsertSession(row, {
                  finalComment: v,
                  status: v.trim() ? 'edited_approved' : 'suggested',
                }),
              'text-slate-900',
              5
            )}
          </div>
        );

      case 'origComment':
        return (
          <div className="bg-slate-50/60 h-full">
            {renderEditableTextOrView(
              isEditing,
              row.origComment,
              'Nhận xét tiếng Anh gốc...',
              `Nhận xét gốc lớp ${row.className}`,
              (v) => onUpsertSession(row, { origComment: v }),
              'text-slate-700',
              5
            )}
            {row.matchedStudents.length > 0 && (
              <div className="px-2.5 pb-1.5 text-[11px] text-emerald-700">
                HS: {row.matchedStudents.join(', ')}
              </div>
            )}
          </div>
        );

      case 'aiComment': {
        const hasAmbiguity = row.ambiguousNames.length > 0;
        const isUsingSuggestion = Boolean(row.finalComment) && row.finalComment === row.aiComment;

        return (
          <div className="bg-[#E7EEF6]/15 h-full flex flex-col justify-between">
            {renderEditableTextOrView(
              isEditing,
              row.aiComment,
              hasData ? 'Bấm Dịch để tạo gợi ý...' : 'Chưa có nội dung gốc',
              `Gợi ý dịch lớp ${row.className}`,
              (v) => onUpsertSession(row, { aiComment: v }),
              'text-slate-800',
              4
            )}

            {hasAmbiguity && (
              <div className="mx-2 mb-1.5 p-2 rounded bg-amber-50 border border-amber-200 space-y-1">
                {row.ambiguousNames.map((amb) => (
                  <div key={amb.mentioned} className="space-y-1">
                    <div className="flex items-center gap-1 text-[11px] font-semibold text-amber-900">
                      <AlertTriangle className="w-3 h-3 shrink-0" aria-hidden="true" />
                      Trùng tên &ldquo;{amb.mentioned}&rdquo;:
                    </div>
                    <div className="flex flex-wrap gap-1">
                      {amb.candidates.map((cand) => (
                        <button
                          key={cand}
                          type="button"
                          onClick={() => handleResolveAmbiguous(row, amb.mentioned, cand)}
                          className="px-2 py-0.5 text-[11px] font-medium text-[#1E3A5F] bg-white border border-amber-300 hover:bg-[#E7EEF6] rounded cursor-pointer"
                        >
                          {cand}
                        </button>
                      ))}
                    </div>
                  </div>
                ))}
              </div>
            )}

            <div className="px-2.5 pb-2 pt-0.5 flex items-center justify-between gap-2">
              {row.aiComment ? (
                <>
                  <button
                    type="button"
                    onClick={() => handleUseSuggestion(row)}
                    className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded cursor-pointer ${
                      isUsingSuggestion
                        ? 'text-emerald-700 bg-emerald-50 border border-emerald-200'
                        : 'text-[#1E3A5F] bg-white border border-slate-300 hover:bg-[#E7EEF6]'
                    }`}
                  >
                    {isUsingSuggestion ? (
                      <>
                        <Check className="w-3 h-3" aria-hidden="true" />
                        Đang dùng
                      </>
                    ) : (
                      <>
                        <ArrowLeft className="w-3 h-3" aria-hidden="true" />
                        Dùng gợi ý
                      </>
                    )}
                  </button>
                  <button
                    type="button"
                    disabled={isBusy || !hasData}
                    onClick={() => void runTranslate([row])}
                    className="text-[11px] text-slate-500 hover:text-[#1E3A5F] cursor-pointer disabled:opacity-40"
                  >
                    {isBusy ? '...' : 'Dịch lại'}
                  </button>
                </>
              ) : (
                <button
                  type="button"
                  disabled={isBusy || !hasData}
                  onClick={() => void runTranslate([row])}
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#1E3A5F] bg-white border border-slate-300 hover:bg-[#E7EEF6] rounded cursor-pointer disabled:opacity-40"
                >
                  {translateEngine === 'local' ? (
                    <BookOpen className="w-3 h-3" aria-hidden="true" />
                  ) : translateEngine === 'fast' ? (
                    <Zap className="w-3 h-3" aria-hidden="true" />
                  ) : (
                    <Sparkles className="w-3 h-3" aria-hidden="true" />
                  )}
                  {isBusy
                    ? 'Đang dịch...'
                    : translateEngine === 'local'
                      ? 'Dịch quy tắc'
                      : translateEngine === 'fast'
                        ? 'Dịch nhanh'
                        : 'Dịch chi tiết'}
                </button>
              )}
            </div>
          </div>
        );
      }

      case 'empty':
      default:
        return <div className="px-2.5 py-2 text-slate-300">—</div>;
    }
  };

  const safeTargetLink = isSafeGoogleSheetsUrl(activeReport.sheetUrl);

  return (
    <div className="space-y-3.5">
      {/* Compact Single-Row Toolbar (filtering & sorting live directly inside each column header like Google Sheets!) */}
      <div className="bg-white border border-slate-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-2">
          <select
            aria-label="Chọn file báo cáo"
            value={selectedReportId}
            onChange={(e) => {
              setSelectedReportId(e.target.value);
              // A class or teacher filter from another report would hide every row of this one
              setColFilters({});
              setShowColMenu(false);
              setOpenFilterCol(null);
            }}
            className="px-2.5 py-1.5 text-xs font-semibold text-[#1E3A5F] bg-white border border-slate-300 rounded-md cursor-pointer max-w-[260px] truncate"
          >
            <option value="ALL">
              Tất cả báo cáo ({state.targetReports.length})
            </option>
            {state.targetReports.map((r) => {
              const cnt = sessionCountByReport.counts.get(r.id) ?? 0;
              return (
                <option key={r.id} value={r.id}>
                  {r.code}: {r.label} ({cnt})
                </option>
              );
            })}
            {sessionCountByReport.unmatched > 0 && (
              <option value="UNMATCHED">
                Chưa phân báo cáo ({sessionCountByReport.unmatched})
              </option>
            )}
          </select>

          <select
            aria-label="Lọc theo tuần học"
            value={selectedWeek === 'ALL' ? 'ALL' : String(selectedWeek)}
            onChange={(e) => {
              const v = e.target.value;
              setSelectedWeek(v === 'ALL' ? 'ALL' : Number(v));
              setOpenFilterCol(null);
            }}
            className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-md cursor-pointer"
            title="Lọc danh sách buổi học theo số tuần (Tuần 1, Tuần 2...)"
          >
            <option value="ALL">
              Tất cả tuần ({resolvedSessions.length})
            </option>
            {weekFilterOptions.map((opt) => (
              <option key={opt.week} value={opt.week}>
                Tuần {opt.week} ({opt.count})
              </option>
            ))}
          </select>

          <div className="relative">
            <Search
              className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2"
              aria-hidden="true"
            />
            <input
              type="text"
              placeholder="Tìm nhanh..."
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              className="pl-8 pr-2.5 py-1.5 text-xs border border-slate-200 rounded-md w-32 sm:w-36"
            />
          </div>

          {/* Column Visibility & Order Popover */}
          <div className="relative" ref={colMenuRef}>
            <button
              type="button"
              onClick={() => setShowColMenu((v) => !v)}
              className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium border rounded-md cursor-pointer ${
                showColMenu || hiddenCount > 0
                  ? 'border-[#1E3A5F] bg-[#E7EEF6]/60 text-[#1E3A5F]'
                  : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
              }`}
            >
              <SlidersHorizontal className="w-3.5 h-3.5" aria-hidden="true" />
              <span>Cột &amp; thứ tự</span>
              {hiddenCount > 0 && (
                <span className="font-mono text-[11px] text-[#1E3A5F]">(-{hiddenCount})</span>
              )}
            </button>

            {showColMenu && (
              <div className="absolute left-0 mt-1.5 w-76 bg-white border border-slate-200 rounded-lg shadow-lg z-40 p-3 space-y-2.5">
                <div className="flex items-center justify-between border-b border-slate-100 pb-2">
                  <span className="text-xs font-bold text-slate-900">
                    Ẩn/hiện &amp; đảo cột ({activeReport.code})
                  </span>
                  <button
                    type="button"
                    onClick={resetColumns}
                    className="inline-flex items-center gap-1 text-[11px] text-slate-500 hover:text-[#1E3A5F] cursor-pointer"
                  >
                    <RotateCcw className="w-3 h-3" aria-hidden="true" />
                    Mặc định
                  </button>
                </div>

                <div className="space-y-1 max-h-64 overflow-y-auto grid-scroll">
                  {activeColumns.map((col, idx) => {
                    const isHelper = NON_EXPORT_COLUMN_FIELDS.has(col.field);
                    return (
                      <div
                        key={`${col.field}_${idx}`}
                        className="flex items-center justify-between gap-2 px-2 py-1 rounded hover:bg-slate-50 text-xs"
                      >
                        <label className="flex items-center gap-2 min-w-0 flex-1 cursor-pointer">
                          <input
                            type="checkbox"
                            checked={!col.hidden}
                            onChange={() => toggleColumnHidden(idx)}
                            className="accent-[#1E3A5F]"
                          />
                          <span
                            className={`truncate ${
                              col.hidden ? 'text-slate-400 line-through' : 'text-slate-800 font-medium'
                            }`}
                            title={col.header}
                          >
                            {col.header}
                            {isHelper && (
                              <span className="ml-1 text-[10px] font-normal text-slate-400">
                                (hỗ trợ)
                              </span>
                            )}
                          </span>
                        </label>
                        <div className="flex items-center gap-0.5 shrink-0">
                          <button
                            type="button"
                            disabled={idx === 0}
                            aria-label={`Đưa ${col.header} lên`}
                            onClick={() => moveColumn(idx, idx - 1)}
                            className="p-1 text-slate-400 hover:text-[#1E3A5F] disabled:opacity-25 cursor-pointer"
                          >
                            <ArrowUp className="w-3 h-3" aria-hidden="true" />
                          </button>
                          <button
                            type="button"
                            disabled={idx === activeColumns.length - 1}
                            aria-label={`Đưa ${col.header} xuống`}
                            onClick={() => moveColumn(idx, idx + 1)}
                            className="p-1 text-slate-400 hover:text-[#1E3A5F] disabled:opacity-25 cursor-pointer"
                          >
                            <ArrowDown className="w-3 h-3" aria-hidden="true" />
                          </button>
                        </div>
                      </div>
                    );
                  })}
                </div>
                <div className="text-[11px] text-slate-400 border-t border-slate-100 pt-2">
                  Cột &ldquo;Nhận xét gốc&rdquo; và &ldquo;Gợi ý dịch&rdquo; dùng để đối chiếu, không bị dán đè khi bấm Copy dán Sheet.
                </div>
              </div>
            )}
          </div>

          {(activeFilterCount > 0 || query.trim() || selectedWeek !== 'ALL') && (
            <button
              type="button"
              onClick={clearAllFilters}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-rose-700 bg-rose-50 hover:bg-rose-100 border border-rose-200 rounded-md cursor-pointer"
            >
              <FilterX className="w-3.5 h-3.5" aria-hidden="true" />
              <span>
                Xóa lọc ({activeFilterCount + (query.trim() ? 1 : 0) + (selectedWeek !== 'ALL' ? 1 : 0)})
              </span>
            </button>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="inline-flex items-center border border-slate-200 rounded-md overflow-hidden bg-white">
            <select
              aria-label="Tuần cần cập nhật"
              value={syncWeek === 'auto' ? 'auto' : String(syncWeek)}
              onChange={(e) => {
                const val = e.target.value;
                onChangeSyncWeek(val === 'auto' ? 'auto' : Number(val));
              }}
              className="px-2 py-1.5 text-xs font-medium text-slate-600 bg-slate-50 border-r border-slate-200 cursor-pointer focus:outline-none"
              title="Chọn tuần muốn kéo dữ liệu từ Google Sheets giáo viên"
            >
              <option value="auto">Tuần mới nhất</option>
              {WEEK_OPTIONS.map((w) => (
                <option key={w} value={w}>
                  Tuần {w}
                </option>
              ))}
            </select>
            <button
              type="button"
              disabled={isRefreshing}
              onClick={() => void onRefreshConfiguredSheets(syncWeek)}
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer disabled:opacity-50"
              title="Kéo lại dữ liệu mới nhất từ các link Google Sheet giáo viên đã cấu hình"
            >
              <RefreshCw
                className={`w-3.5 h-3.5 ${isRefreshing ? 'animate-spin' : ''}`}
                aria-hidden="true"
              />
              <span>{isRefreshing ? 'Đang cập nhật...' : 'Cập nhật'}</span>
            </button>
          </div>

          {/* 3-Mode Translation Engine Toggle: Local Rules (0 AI) / Fast Hybrid (Rules + Flash Lite) / Detailed AI (Helium) */}
          <div
            className="inline-flex items-center border border-slate-200 rounded-md overflow-hidden text-xs"
            role="group"
            aria-label="Chọn chế độ dịch"
          >
            <button
              type="button"
              onClick={() => setTranslateEngine('local')}
              className={`inline-flex items-center gap-1 px-2 py-1.5 font-medium cursor-pointer ${
                translateEngine === 'local'
                  ? 'bg-emerald-50 text-emerald-800'
                  : 'bg-white text-slate-500 hover:bg-slate-50'
              }`}
              title="Chỉ dùng bộ quy tắc mẫu câu + bộ nhớ đệm (0 lượt gọi AI)"
            >
              Quy tắc
            </button>
            <button
              type="button"
              onClick={() => setTranslateEngine('fast')}
              className={`inline-flex items-center gap-1 px-2 py-1.5 font-medium border-l border-slate-200 cursor-pointer ${
                translateEngine === 'fast'
                  ? 'bg-[#E7EEF6] text-[#1E3A5F]'
                  : 'bg-white text-slate-500 hover:bg-slate-50'
              }`}
              title="Tối ưu: Ưu tiên bộ quy tắc & bộ nhớ đệm (0 AI), chỉ gửi câu tự do qua Gemini Flash Lite"
            >
              <Zap className="w-3 h-3" aria-hidden="true" />
              Nhanh
            </button>
            <button
              type="button"
              onClick={() => setTranslateEngine('ai')}
              className={`inline-flex items-center gap-1 px-2 py-1.5 font-medium border-l border-slate-200 cursor-pointer ${
                translateEngine === 'ai'
                  ? 'bg-[#E7EEF6] text-[#1E3A5F]'
                  : 'bg-white text-slate-500 hover:bg-slate-50'
              }`}
              title="Dịch chi tiết theo ngữ cảnh & đối chiếu danh sách học sinh (Gemini Helium)"
            >
              <Sparkles className="w-3 h-3" aria-hidden="true" />
              Chi tiết
            </button>
          </div>

          {pendingTranslateRows.length > 0 && (
            <button
              type="button"
              disabled={isBatchTranslating}
              onClick={() => void runTranslate(pendingTranslateRows)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-[#1E3A5F] bg-[#E7EEF6] hover:bg-[#d8e4f0] rounded-md cursor-pointer disabled:opacity-50"
            >
              {translateEngine === 'ai' ? (
                <Sparkles className="w-3.5 h-3.5" aria-hidden="true" />
              ) : (
                <Zap className="w-3.5 h-3.5" aria-hidden="true" />
              )}
              {isBatchTranslating
                ? 'Đang dịch...'
                : `Dịch (${pendingTranslateRows.length})`}
            </button>
          )}

          {/* Clear Split Copy Button (replaces confusing standalone "Kèm tiêu đề" checkbox) */}
          <div className="relative inline-flex items-center" ref={copyMenuRef}>
            {selectionMeta ? (
              <div className="inline-flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => void handleCopySelection(false)}
                  className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white rounded-md cursor-pointer transition-colors ${
                    copiedJustNow ? 'bg-emerald-700' : 'bg-[#1A73E8] hover:bg-[#1557B0]'
                  }`}
                  title="Copy vùng đang chọn (hoặc nhấn Ctrl+C)"
                >
                  {copiedJustNow ? (
                    <>
                      <Check className="w-3.5 h-3.5" aria-hidden="true" />
                      Đã copy
                    </>
                  ) : (
                    <>
                      <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                      {selectionMeta.buttonLabel}
                    </>
                  )}
                </button>
                <div className="inline-flex rounded-md overflow-hidden border border-slate-200 bg-white">
                  <button
                    type="button"
                    disabled={visibleRows.length === 0}
                    onClick={() => void handleCopyReport(false)}
                    className="px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer disabled:opacity-45"
                    title="Copy các dòng dữ liệu để dán thẳng vào báo cáo có sẵn"
                  >
                    Copy cả bảng
                  </button>
                  <button
                    type="button"
                    disabled={visibleRows.length === 0}
                    aria-label="Tùy chọn copy bảng"
                    onClick={() => setShowCopyMenu((v) => !v)}
                    className="px-1.5 py-1.5 text-slate-500 hover:bg-slate-100 border-l border-slate-200 cursor-pointer disabled:opacity-45"
                  >
                    <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                </div>
              </div>
            ) : (
              <div className="inline-flex rounded-md overflow-hidden">
                <button
                  type="button"
                  disabled={visibleRows.length === 0}
                  onClick={() => void handleCopyReport(false)}
                  className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white cursor-pointer transition-colors disabled:opacity-45 ${
                    copiedJustNow ? 'bg-emerald-700' : 'bg-[#1E3A5F] hover:bg-[#162B47]'
                  }`}
                  title="Copy dữ liệu để dán thẳng vào Google Sheet báo cáo có sẵn"
                >
                  {copiedJustNow ? (
                    <>
                      <Check className="w-3.5 h-3.5" aria-hidden="true" />
                      Đã copy
                    </>
                  ) : (
                    <>
                      <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                      Copy dán Sheet
                    </>
                  )}
                </button>
                <button
                  type="button"
                  disabled={visibleRows.length === 0}
                  aria-label="Chọn kiểu copy"
                  onClick={() => setShowCopyMenu((v) => !v)}
                  className={`px-1.5 py-1.5 text-white border-l border-white/20 cursor-pointer transition-colors disabled:opacity-45 ${
                    copiedJustNow ? 'bg-emerald-700' : 'bg-[#1E3A5F] hover:bg-[#162B47]'
                  }`}
                  title="Tùy chọn Copy dữ liệu hoặc Copy kèm dòng tiêu đề cột"
                >
                  <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
              </div>
            )}

            {showCopyMenu && (
              <div className="absolute right-0 top-full mt-1.5 w-72 bg-white border border-slate-200 rounded-lg shadow-lg z-40 py-1 text-left">
                <button
                  type="button"
                  onClick={() => {
                    setShowCopyMenu(false);
                    void handleCopyReport(false);
                  }}
                  className="w-full px-3 py-2 text-left hover:bg-slate-50 cursor-pointer"
                >
                  <div className="text-xs font-semibold text-slate-900">
                    Copy chỉ dữ liệu (Mặc định)
                  </div>
                  <div className="text-[11px] text-slate-500 mt-0.5">
                    Dán thẳng vào file báo cáo đã có sẵn dòng tiêu đề cột.
                  </div>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setShowCopyMenu(false);
                    void handleCopyReport(true);
                  }}
                  className="w-full px-3 py-2 text-left hover:bg-slate-50 border-t border-slate-100 cursor-pointer"
                >
                  <div className="text-xs font-semibold text-slate-900">
                    Copy kèm dòng tiêu đề cột
                  </div>
                  <div className="text-[11px] text-slate-500 mt-0.5">
                    Dùng khi tạo sheet trắng mới cần cả tên các cột ở hàng đầu.
                  </div>
                </button>
              </div>
            )}
          </div>

          <button
            type="button"
            disabled={visibleRows.length === 0}
            onClick={handleDownloadExcel}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer disabled:opacity-45"
            title="Tải file Excel đúng format"
          >
            <Download className="w-3.5 h-3.5" aria-hidden="true" />
            .xlsx
          </button>

          {safeTargetLink && (
            <a
              href={activeReport.sheetUrl.trim()}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-[#1E3A5F] border border-slate-200 hover:bg-slate-50 rounded-md"
              title="Mở Google Sheet đích"
            >
              Mở Sheet
              <ExternalLink className="w-3 h-3" aria-hidden="true" />
            </a>
          )}
        </div>
      </div>

      {/* Main Excel / Google Sheets Table with Fixed Desktop Layout (no horizontal scrollbar) & Unclipped Filter Popover */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        {/* Google Sheets-style Formula / Selection Bar */}
        <div className="px-3.5 py-1.5 bg-slate-50/95 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-600">
          <div className="flex items-center gap-2 min-w-0 flex-1">
            {selectionMeta ? (
              <>
                <span className="px-2 py-0.5 font-mono font-bold text-[#1A73E8] bg-[#E8F0FE] border border-[#1A73E8]/30 rounded shrink-0">
                  {selectionMeta.refBadge}
                </span>
                <span className="text-slate-700 truncate">{selectionMeta.previewText}</span>
                <button
                  type="button"
                  onClick={() => {
                    setSelection(null);
                    setEditingCell(null);
                  }}
                  className="text-slate-400 hover:text-slate-700 underline shrink-0 cursor-pointer"
                >
                  Bỏ chọn
                </button>
              </>
            ) : (
              <>
                <span className="font-mono font-bold text-[#1E3A5F]">{activeReport.code}</span>
                <span className="font-semibold text-slate-800 truncate">{activeReport.label}</span>
                <span className="text-slate-400">·</span>
                <span className="shrink-0">
                  {visibleRows.length} lớp ({visibleRows.length - missingDataCount} có dữ liệu
                  {missingDataCount > 0 ? `, ${missingDataCount} chưa có DL` : ''})
                </span>
                {selectedReportId !== 'ALL' && activeReport.classPrefixes.length > 0 && (
                  <span
                    className="hidden xl:inline text-slate-400 truncate max-w-[260px]"
                    title={`Lớp áp dụng: ${activeReport.classPrefixes.join(', ')}`}
                  >
                    · Khớp: {activeReport.classPrefixes.slice(0, 6).join(', ')}
                    {activeReport.classPrefixes.length > 6 ? '…' : ''}
                  </span>
                )}
              </>
            )}
          </div>
          <span className="text-slate-400 hidden lg:inline shrink-0">
            Click chọn ô · Kéo chuột/Shift+Click chọn nhiều ô · Bấm số hàng để chọn cả hàng · Nhấp đúp để sửa · Ctrl+C để copy
          </span>
        </div>

        <div
          ref={gridContainerRef}
          className={`overflow-x-auto lg:overflow-x-visible grid-scroll min-h-[440px] ${
            isDraggingSelect ? 'select-none' : ''
          }`}
        >
          <table className="w-full min-w-[960px] lg:min-w-0 lg:table-fixed text-xs border-collapse">
            <colgroup>
              <col className="w-10" />
              {visibleColumns.map(({ item: col, fullIndex }, visIdx) => (
                <col
                  key={`col_${col.field}_${fullIndex}`}
                  style={{ width: visibleColWidths[visIdx] }}
                />
              ))}
            </colgroup>
            <thead>
              {/* Slim Google Sheets Column Letter Bar (A, B, C...) */}
              <tr className="bg-[#F8F9FA] text-[10px] font-mono text-slate-500 border-b border-slate-200 select-none">
                <th
                  onClick={() => {
                    if (visibleRows.length === 0 || visibleColumns.length === 0) return;
                    setEditingCell(null);
                    setSelection({
                      anchor: { r: 0, c: 0 },
                      focus: { r: visibleRows.length - 1, c: visibleColumns.length - 1 },
                      mode: 'all',
                    });
                  }}
                  title="Chọn toàn bộ bảng (như góc trên trái Google Sheets)"
                  className={`w-10 px-1 py-1 text-center border-r border-slate-200 cursor-pointer hover:bg-slate-200/70 ${
                    selection?.mode === 'all' ? 'bg-[#D2E3FC] text-[#1A73E8]' : ''
                  }`}
                >
                  ⊞
                </th>
                {visibleColumns.map(({ item: col, fullIndex }, visIdx) => {
                  const isColSelected =
                    normalizedRange !== null &&
                    visIdx >= normalizedRange.c1 &&
                    visIdx <= normalizedRange.c2 &&
                    (selection?.mode === 'col' || selection?.mode === 'all');
                  return (
                    <th
                      key={`letter_${col.field}_${fullIndex}`}
                      onClick={(e) => {
                        if (visibleRows.length === 0) return;
                        setEditingCell(null);
                        if (e.shiftKey && selection) {
                          setSelection({
                            anchor: { r: 0, c: selection.anchor.c },
                            focus: { r: visibleRows.length - 1, c: visIdx },
                            mode: 'col',
                          });
                        } else {
                          setSelection({
                            anchor: { r: 0, c: visIdx },
                            focus: { r: visibleRows.length - 1, c: visIdx },
                            mode: 'col',
                          });
                        }
                      }}
                      title={`Bấm để chọn cả cột ${colIndexToLetter(visIdx)} (${col.header})`}
                      className={`py-1 text-center font-semibold border-r border-slate-200 last:border-r-0 cursor-pointer transition-colors ${
                        isColSelected
                          ? 'bg-[#D2E3FC] text-[#1A73E8]'
                          : 'hover:bg-slate-200/60 text-slate-500'
                      }`}
                    >
                      {colIndexToLetter(visIdx)}
                    </th>
                  );
                })}
              </tr>

              <tr className="bg-slate-100/80 text-slate-700 border-b border-slate-300">
                <th className="w-10 px-1.5 py-2 text-center font-mono text-[11px] text-slate-400 border-r border-slate-200 select-none">
                  #
                </th>
                {visibleColumns.map(({ item: col, fullIndex }) => {
                  const isComment = col.field === 'comment';
                  const isOrig = col.field === 'origComment';
                  const isAi = col.field === 'aiComment';
                  const isDragOver =
                    dragOverIndex === fullIndex && dragIndex !== null && dragIndex !== fullIndex;

                  const colFilter = colFilters[col.field];
                  const hasFilter = isFilterActive(colFilter);
                  const isSorted = sortState?.field === col.field;
                  const isOpen = openFilterCol === col.field;

                  const headerTone = isComment
                    ? 'bg-emerald-50/60 text-emerald-950'
                    : isOrig
                    ? 'bg-slate-100 text-slate-600'
                    : isAi
                    ? 'bg-[#E7EEF6]/60 text-[#1E3A5F]'
                    : '';

                  return (
                    <th
                      key={`${col.field}_${fullIndex}`}
                      draggable={!isOpen}
                      onDragStart={() => setDragIndex(fullIndex)}
                      onDragOver={(e) => {
                        e.preventDefault();
                        setDragOverIndex(fullIndex);
                      }}
                      onDrop={(e) => {
                        e.preventDefault();
                        if (dragIndex !== null && dragIndex !== fullIndex) {
                          moveColumn(dragIndex, fullIndex);
                        }
                        setDragIndex(null);
                        setDragOverIndex(null);
                      }}
                      onDragEnd={() => {
                        setDragIndex(null);
                        setDragOverIndex(null);
                      }}
                      className={`text-left font-semibold px-2 py-2 border-r border-slate-200 last:border-r-0 select-none ${headerTone} ${
                        isDragOver ? 'border-l-2 border-l-[#1E3A5F] bg-[#E7EEF6]/50' : ''
                      }`}
                    >
                      <div className="flex items-center justify-between gap-1 min-w-0">
                        <span
                          className="inline-flex items-center gap-1 min-w-0 cursor-grab active:cursor-grabbing"
                          title={`${col.header} — Kéo thả để đổi thứ tự cột`}
                        >
                          <GripVertical
                            className="w-3 h-3 text-slate-400 shrink-0"
                            aria-hidden="true"
                          />
                          <span className="truncate">{col.header}</span>
                        </span>

                        <button
                          type="button"
                          aria-label={`Lọc và sắp xếp cột ${col.header}`}
                          onClick={(e) => {
                            e.stopPropagation();
                            if (openFilterCol === col.field) {
                              setOpenFilterCol(null);
                              setOpenFilterFullIdx(null);
                              setFilterPopoverPos(null);
                              setFilterSearch('');
                              return;
                            }
                            const rect = e.currentTarget.getBoundingClientRect();
                            const popW = 264;
                            const popH = 365;
                            const left = Math.max(
                              8,
                              Math.min(rect.right - popW, window.innerWidth - popW - 8)
                            );
                            const top =
                              rect.bottom + popH + 10 > window.innerHeight
                                ? Math.max(8, window.innerHeight - popH - 10)
                                : rect.bottom + 6;
                            setFilterSearch('');
                            setOpenFilterCol(col.field);
                            setOpenFilterFullIdx(fullIndex);
                            setFilterPopoverPos({ top, left });
                          }}
                          className={`inline-flex items-center gap-0.5 p-1 rounded cursor-pointer shrink-0 transition-colors ${
                            hasFilter || isSorted || isOpen
                              ? 'bg-[#1E3A5F] text-white'
                              : 'text-slate-400 hover:text-[#1E3A5F] hover:bg-slate-200/70'
                          }`}
                          title="Sắp xếp / Lọc theo cột"
                        >
                          {isSorted && !hasFilter ? (
                            sortState.direction === 'asc' ? (
                              <ArrowUp className="w-3 h-3" aria-hidden="true" />
                            ) : (
                              <ArrowDown className="w-3 h-3" aria-hidden="true" />
                            )
                          ) : (
                            <ListFilter className="w-3 h-3" aria-hidden="true" />
                          )}
                        </button>
                      </div>
                    </th>
                  );
                })}
              </tr>
            </thead>

            <tbody>
              {visibleRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={visibleColumns.length + 1}
                    className="h-[340px] align-middle text-center text-xs text-slate-500 px-6"
                  >
                    <div className="max-w-md mx-auto space-y-2">
                      {activeFilterCount > 0 || query.trim() || selectedWeek !== 'ALL' ? (
                        <>
                          <p className="font-medium text-slate-700">
                            Không có dòng nào khớp điều kiện lọc hiện tại
                            {selectedWeek !== 'ALL' ? ` (Tuần ${selectedWeek})` : ''}.
                          </p>
                          <button
                            type="button"
                            onClick={clearAllFilters}
                            className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded-md cursor-pointer"
                          >
                            <FilterX className="w-3.5 h-3.5" aria-hidden="true" />
                            Xóa toàn bộ bộ lọc
                          </button>
                        </>
                      ) : state.sessions.length === 0 ? (
                        <div className="space-y-3">
                          <p className="font-medium text-slate-700">
                            Chưa có dữ liệu buổi học nào được kéo về.
                          </p>
                          <p className="text-slate-500">
                            Chọn tuần rồi bấm nút kéo dữ liệu ở góc trên để lấy ghi chép từ các file của giáo viên.
                          </p>
                          <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
                            {onGoToConfig && (
                              <button
                                type="button"
                                onClick={onGoToConfig}
                                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded-md cursor-pointer"
                              >
                                <Settings className="w-3.5 h-3.5" aria-hidden="true" />
                                Mở tab Cấu hình
                              </button>
                            )}
                            <button
                              type="button"
                              onClick={onLoadDemoData}
                              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
                            >
                              Xem thử dữ liệu mẫu
                            </button>
                          </div>
                        </div>
                      ) : (
                        <div className="space-y-2.5">
                          <p>
                            Chưa có buổi học nào khớp với{' '}
                            <strong>
                              {selectedReportId === 'UNMATCHED'
                                ? 'nhóm chưa phân báo cáo'
                                : activeReport.label}
                            </strong>
                            .
                            {selectedReportId !== 'ALL' &&
                              selectedReportId !== 'UNMATCHED' &&
                              activeReport.classPrefixes.length === 0 && (
                                <>
                                  {' '}
                                  Hãy vào tab <strong>Cấu hình</strong> → bấm <strong>Quét</strong> link báo cáo để tự nhận danh sách lớp.
                                </>
                              )}
                          </p>
                          {selectedReportId !== 'UNMATCHED' && sessionCountByReport.unmatched > 0 && (
                            <button
                              type="button"
                              onClick={() => setSelectedReportId('UNMATCHED')}
                              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-amber-900 bg-amber-50 hover:bg-amber-100 border border-amber-300 rounded-md cursor-pointer"
                            >
                              Xem {sessionCountByReport.unmatched} lớp chưa phân báo cáo để gán vào {activeReport.code}
                            </button>
                          )}
                        </div>
                      )}
                    </div>
                  </td>
                </tr>
              ) : (
                visibleRows.map((row, rowIdx) => {
                  const hasData = sessionHasData(row);
                  const isRowSelected =
                    normalizedRange !== null &&
                    rowIdx >= normalizedRange.r1 &&
                    rowIdx <= normalizedRange.r2 &&
                    (selection?.mode === 'row' || selection?.mode === 'all');

                  return (
                    <tr
                      key={row.id}
                      className={`border-b border-slate-200 last:border-b-0 align-top ${
                        row.isAbsent
                          ? 'bg-amber-50/35'
                          : !hasData
                          ? 'bg-slate-50/45'
                          : 'hover:bg-slate-50/35'
                      }`}
                    >
                      {/* Row Number Gutter: click to select entire row, hover button to copy 1 row */}
                      <td
                        onClick={(e) => {
                          setEditingCell(null);
                          if (e.shiftKey && selection) {
                            setSelection({
                              anchor: { r: selection.anchor.r, c: 0 },
                              focus: { r: rowIdx, c: Math.max(0, visibleColumns.length - 1) },
                              mode: 'row',
                            });
                          } else {
                            setSelection({
                              anchor: { r: rowIdx, c: 0 },
                              focus: { r: rowIdx, c: Math.max(0, visibleColumns.length - 1) },
                              mode: 'row',
                            });
                          }
                        }}
                        title={`Bấm để chọn cả hàng ${rowIdx + 1} (lớp ${row.className}) · Shift+Click chọn nhiều hàng`}
                        className={`group/row relative px-1.5 py-2 text-center font-mono text-[11px] border-r border-slate-200 select-none cursor-pointer transition-colors ${
                          isRowSelected
                            ? 'bg-[#D2E3FC] text-[#1A73E8] font-bold'
                            : 'bg-[#F8F9FA] text-slate-500 hover:bg-slate-200/70'
                        }`}
                      >
                        <div className="flex flex-col items-center gap-1">
                          <span>{rowIdx + 1}</span>
                          <button
                            type="button"
                            aria-label={`Copy hàng ${rowIdx + 1} lớp ${row.className}`}
                            title={`Copy nhanh hàng ${rowIdx + 1} (lớp ${row.className})`}
                            onClick={(e) => {
                              e.stopPropagation();
                              void handleCopySingleRow(rowIdx);
                            }}
                            className={`p-1 rounded transition-opacity cursor-pointer ${
                              isRowSelected
                                ? 'opacity-100 text-[#1A73E8] hover:bg-white/70'
                                : 'opacity-0 group-hover/row:opacity-100 text-slate-500 hover:text-[#1A73E8] hover:bg-white'
                            }`}
                          >
                            <Copy className="w-3 h-3" aria-hidden="true" />
                          </button>
                        </div>
                      </td>

                      {visibleColumns.map(({ item: col, fullIndex }, colVisIdx) => {
                        const isEditing =
                          editingCell?.r === rowIdx && editingCell?.c === colVisIdx;
                        const isInSelection =
                          normalizedRange !== null &&
                          rowIdx >= normalizedRange.r1 &&
                          rowIdx <= normalizedRange.r2 &&
                          colVisIdx >= normalizedRange.c1 &&
                          colVisIdx <= normalizedRange.c2;
                        const isAnchor =
                          selection?.anchor.r === rowIdx && selection?.anchor.c === colVisIdx;
                        const isTopEdge = isInSelection && rowIdx === normalizedRange.r1;
                        const isBottomEdge = isInSelection && rowIdx === normalizedRange.r2;
                        const isLeftEdge = isInSelection && colVisIdx === normalizedRange.c1;
                        const isRightEdge = isInSelection && colVisIdx === normalizedRange.c2;

                        const perimeterClasses = isInSelection
                          ? [
                              isTopEdge ? 'border-t-2 border-t-[#1A73E8]' : '',
                              isBottomEdge ? 'border-b-2 border-b-[#1A73E8]' : '',
                              isLeftEdge ? 'border-l-2 border-l-[#1A73E8]' : '',
                              isRightEdge ? 'border-r-2 border-r-[#1A73E8]' : '',
                            ].join(' ')
                          : '';

                        return (
                          <td
                            key={`${col.field}_${fullIndex}`}
                            onMouseDown={(e) => {
                              if (isEditing) return;
                              const target = e.target as HTMLElement;
                              if (target.closest('button, a, input, textarea')) return;
                              if (e.button !== 0) return;

                              setEditingCell(null);
                              if (e.shiftKey && selection) {
                                setSelection({
                                  ...selection,
                                  mode: 'cell',
                                  focus: { r: rowIdx, c: colVisIdx },
                                });
                              } else {
                                setSelection({
                                  anchor: { r: rowIdx, c: colVisIdx },
                                  focus: { r: rowIdx, c: colVisIdx },
                                  mode: 'cell',
                                });
                                setIsDraggingSelect(true);
                              }
                            }}
                            onMouseEnter={() => {
                              if (!isDraggingSelect) return;
                              setSelection((prev) =>
                                prev
                                  ? {
                                      ...prev,
                                      mode: 'cell',
                                      focus: { r: rowIdx, c: colVisIdx },
                                    }
                                  : null
                              );
                            }}
                            onDoubleClick={(e) => {
                              const target = e.target as HTMLElement;
                              if (target.closest('button, a')) return;
                              if (EDITABLE_FIELDS.has(col.field)) {
                                setSelection({
                                  anchor: { r: rowIdx, c: colVisIdx },
                                  focus: { r: rowIdx, c: colVisIdx },
                                  mode: 'cell',
                                });
                                setEditingCell({ r: rowIdx, c: colVisIdx });
                              }
                            }}
                            className={`group/cell relative p-0 border-r border-slate-200 last:border-r-0 align-top transition-colors ${
                              isInSelection && !isEditing
                                ? isAnchor && normalizedRange.r1 === normalizedRange.r2 && normalizedRange.c1 === normalizedRange.c2
                                  ? 'bg-[#E8F0FE]/25'
                                  : 'bg-[#E8F0FE]/55'
                                : ''
                            } ${perimeterClasses}`}
                          >
                            {renderCell(row, col.field, col.header, hasData, isEditing)}

                            {/* Discreet 1-click Copy Cell Icon on hover or active cell */}
                            {!isEditing && (
                              <button
                                type="button"
                                aria-label={`Copy ô ${colIndexToLetter(colVisIdx)}${rowIdx + 1}`}
                                title={`Copy ô ${colIndexToLetter(colVisIdx)}${rowIdx + 1} (hoặc Ctrl+C)`}
                                onClick={(e) => {
                                  e.stopPropagation();
                                  void handleCopySingleCell(rowIdx, colVisIdx);
                                }}
                                className={`absolute top-1 right-1 p-1 rounded bg-white/95 border border-slate-200 shadow-xs text-slate-500 hover:text-[#1A73E8] hover:border-[#1A73E8]/40 transition-opacity cursor-pointer z-10 ${
                                  isAnchor && !isDraggingSelect
                                    ? 'opacity-90'
                                    : 'opacity-0 group-hover/cell:opacity-100'
                                }`}
                              >
                                <Copy className="w-2.5 h-2.5" aria-hidden="true" />
                              </button>
                            )}
                          </td>
                        );
                      })}
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </section>

      {/* Fixed-position Column Sort & Filter Popover (floats cleanly over table — never clipped even at 0 rows!) */}
      {openFilterCol && filterPopoverPos && (() => {
        const colFilter = colFilters[openFilterCol];
        const hasFilter = isFilterActive(colFilter);
        const filteredOptions = openColValueOptions.filter((opt) =>
          opt.label.toLowerCase().includes(filterSearch.trim().toLowerCase())
        );
        const currentSelectedSet =
          colFilter?.selectedValues !== null && colFilter?.selectedValues !== undefined
            ? new Set(colFilter.selectedValues)
            : null;
        return (
          <div
            ref={filterPopoverRef}
            onClick={(e) => e.stopPropagation()}
            style={{ top: filterPopoverPos.top, left: filterPopoverPos.left }}
            className="fixed w-[264px] bg-white border border-slate-300 rounded-lg shadow-2xl z-50 p-2.5 font-normal text-slate-800 space-y-2"
          >
            {/* Sort Controls */}
            <div className="space-y-1 border-b border-slate-100 pb-2">
              <button
                type="button"
                onClick={() =>
                  setSortState((prev) =>
                    prev?.field === openFilterCol && prev.direction === 'asc'
                      ? null
                      : { field: openFilterCol, direction: 'asc' }
                  )
                }
                className={`w-full flex items-center gap-2 px-2 py-1.5 rounded text-xs cursor-pointer ${
                  sortState?.field === openFilterCol && sortState.direction === 'asc'
                    ? 'bg-[#E7EEF6] text-[#1E3A5F] font-semibold'
                    : 'hover:bg-slate-50 text-slate-700'
                }`}
              >
                <ArrowUpAZ className="w-3.5 h-3.5" aria-hidden="true" />
                <span>{openFilterCol === 'date' ? 'Sắp xếp Cũ → Mới' : 'Sắp xếp A → Z'}</span>
              </button>
              <button
                type="button"
                onClick={() =>
                  setSortState((prev) =>
                    prev?.field === openFilterCol && prev.direction === 'desc'
                      ? null
                      : { field: openFilterCol, direction: 'desc' }
                  )
                }
                className={`w-full flex items-center gap-2 px-2 py-1.5 rounded text-xs cursor-pointer ${
                  sortState?.field === openFilterCol && sortState.direction === 'desc'
                    ? 'bg-[#E7EEF6] text-[#1E3A5F] font-semibold'
                    : 'hover:bg-slate-50 text-slate-700'
                }`}
              >
                <ArrowDownAZ className="w-3.5 h-3.5" aria-hidden="true" />
                <span>{openFilterCol === 'date' ? 'Sắp xếp Mới → Cũ' : 'Sắp xếp Z → A'}</span>
              </button>
            </div>

            {/* Emptiness Quick Filter */}
            <div className="grid grid-cols-3 gap-1 border-b border-slate-100 pb-2">
              {(
                [
                  ['all', 'Tất cả'],
                  ['non_empty', 'Có dữ liệu'],
                  ['empty', 'Ô trống'],
                ] as Array<[EmptyMode, string]>
              ).map(([modeKey, label]) => {
                const active = (colFilter?.emptyMode ?? 'all') === modeKey;
                return (
                  <button
                    key={modeKey}
                    type="button"
                    onClick={() =>
                      updateColFilter(openFilterCol, (prev) => ({
                        ...prev,
                        emptyMode: modeKey,
                      }))
                    }
                    className={`px-1.5 py-1 text-[11px] rounded border cursor-pointer ${
                      active
                        ? 'border-[#1E3A5F] bg-[#E7EEF6] text-[#1E3A5F] font-semibold'
                        : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                    }`}
                  >
                    {label}
                  </button>
                );
              })}
            </div>

            {/* Filter by Value Checklist */}
            <div className="space-y-1.5">
              <div className="flex items-center justify-between text-[11px] text-slate-500">
                <span className="font-semibold">Lọc theo giá trị</span>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() =>
                      updateColFilter(openFilterCol, (prev) => ({
                        ...prev,
                        selectedValues: null,
                      }))
                    }
                    className="text-[#1E3A5F] hover:underline cursor-pointer"
                  >
                    Chọn hết
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      updateColFilter(openFilterCol, (prev) => ({
                        ...prev,
                        selectedValues: [],
                      }))
                    }
                    className="text-slate-500 hover:underline cursor-pointer"
                  >
                    Bỏ chọn
                  </button>
                </div>
              </div>

              <input
                type="text"
                placeholder="Tìm giá trị..."
                value={filterSearch}
                onChange={(e) => setFilterSearch(e.target.value)}
                className="w-full px-2 py-1 text-xs border border-slate-200 rounded bg-white"
              />

              <div className="max-h-40 overflow-y-auto grid-scroll space-y-0.5 pr-1">
                {filteredOptions.length === 0 ? (
                  <div className="text-[11px] text-slate-400 py-2 text-center">
                    Không có giá trị phù hợp
                  </div>
                ) : (
                  filteredOptions.map((opt) => {
                    const checked =
                      currentSelectedSet === null ? true : currentSelectedSet.has(opt.token);
                    return (
                      <label
                        key={opt.token}
                        className="flex items-center justify-between gap-2 px-1.5 py-1 rounded hover:bg-slate-50 text-xs cursor-pointer"
                      >
                        <span className="flex items-center gap-1.5 min-w-0">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => {
                              const allTokens = openColValueOptions.map((o) => o.token);
                              updateColFilter(openFilterCol, (prev) => {
                                const base = new Set(
                                  prev.selectedValues === null ? allTokens : prev.selectedValues
                                );
                                if (base.has(opt.token)) base.delete(opt.token);
                                else base.add(opt.token);
                                const nextArr = Array.from(base);
                                return {
                                  ...prev,
                                  selectedValues:
                                    nextArr.length === allTokens.length ? null : nextArr,
                                };
                              });
                            }}
                            className="accent-[#1E3A5F] shrink-0"
                          />
                          <span
                            className={`truncate ${
                              opt.token === EMPTY_TOKEN
                                ? 'italic text-slate-400'
                                : 'text-slate-700'
                            }`}
                            title={opt.label}
                          >
                            {opt.label}
                          </span>
                        </span>
                        <span className="text-[10px] font-mono text-slate-400 shrink-0">
                          {opt.count}
                        </span>
                      </label>
                    );
                  })
                )}
              </div>
            </div>

            {/* Popover Footer */}
            <div className="flex items-center justify-between pt-2 border-t border-slate-100 text-[11px]">
              {openFilterFullIdx !== null ? (
                <button
                  type="button"
                  onClick={() => {
                    toggleColumnHidden(openFilterFullIdx);
                    setOpenFilterCol(null);
                    setOpenFilterFullIdx(null);
                    setFilterPopoverPos(null);
                  }}
                  className="inline-flex items-center gap-1 text-slate-500 hover:text-slate-800 cursor-pointer"
                >
                  <EyeOff className="w-3 h-3" aria-hidden="true" />
                  Ẩn cột này
                </button>
              ) : (
                <span />
              )}
              <div className="flex items-center gap-2">
                {hasFilter && (
                  <button
                    type="button"
                    onClick={() =>
                      setColFilters((prev) => {
                        const copy = { ...prev };
                        delete copy[openFilterCol];
                        return copy;
                      })
                    }
                    className="text-rose-600 hover:underline cursor-pointer"
                  >
                    Xóa lọc
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => {
                    setOpenFilterCol(null);
                    setOpenFilterFullIdx(null);
                    setFilterPopoverPos(null);
                    setFilterSearch('');
                  }}
                  className="px-2 py-0.5 font-semibold text-white bg-[#1E3A5F] rounded cursor-pointer"
                >
                  Xong
                </button>
              </div>
            </div>
          </div>
        );
      })()}
    </div>
  );
}
