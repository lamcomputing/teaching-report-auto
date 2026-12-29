import { useEffect, useMemo, useRef, useState } from 'react';
import { onAuthStateChanged, User } from 'firebase/auth';
import {
  ClassSemesterProfile,
  StationSessionRecord,
  StationState,
} from './types/station';
import {
  buildDefaultTargetReports,
  buildDemoStationSessions,
  extractTeacherNameFromSheetTitle,
  inferTargetReportId,
  isPlaceholderTeacherName,
  loadStationState,
  mergeMaterialWithSemesterProfile,
  rerouteSessionsToTargetReports,
  saveStationState,
  CLEARED_TRANSLATION,
  createOccurrenceCounter,
  sessionMergeKey,
  sessionOccurrence,
} from './lib/stationEngine';
import {
  extractWeekNumberFromTabName,
  inferWeekNumberFromDate,
  isClassAbsent,
  normalizeClassName,
} from './lib/normalizers';
import { ParsedReportRecord } from './types';
import { SimpleTab, TopBar } from './components/TopBar';
import { SimpleConfigTab } from './components/SimpleConfigTab';
import { SimpleResultTab } from './components/SimpleResultTab';
import { auth, signInWithGoogle, signOutUser } from './firebase';
import { AccessGate } from './components/AccessGate';
import { MessagesTab } from './components/MessagesTab';
import { SharedConfigPanel } from './components/SharedConfigPanel';
import {
  checkIsAdmin,
  ConfigConflictError,
  fetchPublishedConfig,
  loadLegacyConfig,
  publishConfig,
  sanitizeFirestoreId,
} from './lib/cloudSync';
import {
  applySharedConfig,
  decryptConfig,
  encryptConfig,
  pickSharedConfig,
} from './lib/sharedConfig';

const ACCESS_CODE_KEY = 'oea_access_code';
const CONFIG_VERSION_KEY = 'oea_config_version';
const LEGACY_LOADED_KEY = 'oea_legacy_config_loaded';

function readLocal(key: string): string {
  try {
    return localStorage.getItem(key) ?? '';
  } catch {
    return '';
  }
}

function writeLocal(key: string, value: string): void {
  try {
    localStorage.setItem(key, value);
  } catch {
    // Storage blocked: the code is asked again next time
  }
}

interface ToastState {
  message: string;
  tone: 'info' | 'success' | 'error';
}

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

interface TeacherSyncResult {
  teacherId: string;
  sheetUrl: string;
  ok: boolean;
  error?: string;
  records: ParsedReportRecord[];
  selectedSheet: string;
  detectedWeekNumber: number | null;
  docTitle: string;
  extractedName: string;
  columnSummary: string;
}

export default function App() {
  const [stationState, setStationState] = useState<StationState>(() => loadStationState());
  const [activeTab, setActiveTab] = useState<SimpleTab>('results');
  const [toast, setToast] = useState<ToastState | null>(null);
  const [isRefreshingAll, setIsRefreshingAll] = useState(false);
  const [syncWeek, setSyncWeek] = useState<'auto' | number>('auto');

  // Firebase Auth & Shared Cloud Workspace state
  const [authReady, setAuthReady] = useState(false);
  const [user, setUser] = useState<User | null>(null);
  const [isSigningIn, setIsSigningIn] = useState(false);

  // Shared configuration: opened with the access code, published by admins only
  const [isAdmin, setIsAdmin] = useState(false);
  const [accessCode, setAccessCode] = useState(() => readLocal(ACCESS_CODE_KEY));
  const [configVersion, setConfigVersion] = useState(() => Number(readLocal(CONFIG_VERSION_KEY)) || 0);
  const [publishedSig, setPublishedSig] = useState('');

  const latestStateRef = useRef<StationState>(stationState);
  latestStateRef.current = stationState;

  useEffect(() => {
    if (saveStationState(stationState)) return;
    // Storage full: drop the oldest weeks so new work is still saved
    const newest = Math.max(0, ...stationState.sessions.map((s) => s.weekNumber ?? 0));
    const kept = stationState.sessions.filter((s) => (s.weekNumber ?? newest) > newest - 8);
    if (kept.length < stationState.sessions.length) {
      setStationState((prev) => ({ ...prev, sessions: kept }));
      notify('Bộ nhớ trình duyệt đầy, app đã bỏ các buổi cũ hơn 8 tuần.', 'info');
    } else {
      notify('Không lưu được trên trình duyệt này. Hãy tải Excel trước khi đóng trang.', 'error');
    }
  }, [stationState]);

  const notify = (message: string, tone: 'info' | 'success' | 'error' = 'info') => {
    setToast({ message, tone });
    window.setTimeout(() => {
      setToast((prev) => (prev?.message === message ? null : prev));
    }, 3400);
  };

  useEffect(() => {
    return onAuthStateChanged(auth, (firebaseUser) => {
      setUser(firebaseUser);
      setAuthReady(true);
      setIsAdmin(false);
      if (firebaseUser) void checkIsAdmin(firebaseUser).then(setIsAdmin);
    });
  }, []);

  const userName = user?.displayName || user?.email?.split('@')[0] || null;

  const rememberConfig = (code: string, version: number) => {
    setAccessCode(code);
    setConfigVersion(version);
    writeLocal(ACCESS_CODE_KEY, code);
    writeLocal(CONFIG_VERSION_KEY, String(version));
  };

  /** Loads the shared configuration. Returns an error message, or null when it is up to date. */
  const openSharedConfig = async (code: string): Promise<string | null> => {
    try {
      const published = await fetchPublishedConfig();
      if (!published) return 'Quản trị viên chưa lưu cấu hình chung.';
      const config = await decryptConfig(published.encrypted, code);
      if (!config) return 'Mã truy cập không đúng.';
      setPublishedSig(JSON.stringify(config));
      // Same version as last time: keep this browser's own column and class changes
      if (published.version !== configVersion) {
        setStationState((prev) => applySharedConfig(prev, config));
      }
      rememberConfig(code, published.version);
      return null;
    } catch {
      return 'Không tải được cấu hình chung. Hãy kiểm tra mạng rồi thử lại.';
    }
  };

  // Refresh with the remembered code on every visit
  useEffect(() => {
    if (!accessCode) return;
    void openSharedConfig(accessCode).then((error) => {
      if (error === 'Mã truy cập không đúng.') {
        setAccessCode('');
        writeLocal(ACCESS_CODE_KEY, '');
        notify('Mã truy cập đã đổi. Hãy hỏi quản trị viên mã mới.', 'error');
      } else if (error) {
        notify(`${error} Đang dùng cấu hình đã lưu trên máy.`, 'error');
      }
    });
  }, []);

  // First run after the upgrade: bring over the configuration of the previous version
  useEffect(() => {
    if (!isAdmin || accessCode || readLocal(LEGACY_LOADED_KEY)) return;
    void (async () => {
      try {
        if (await fetchPublishedConfig()) return;
        const legacy = await loadLegacyConfig();
        if (!legacy) return;
        setStationState((prev) => applySharedConfig(prev, legacy));
        writeLocal(LEGACY_LOADED_KEY, '1');
        notify('Đã nạp cấu hình cũ. Hãy đặt mã truy cập ở tab Cấu hình để chia sẻ.', 'success');
      } catch (err) {
        console.error('Could not load the previous configuration:', err);
        notify('Không nạp được cấu hình cũ trên Cloud.', 'error');
      }
    })();
  }, [isAdmin]);

  const handleSaveSharedConfig = async (newCode?: string): Promise<boolean> => {
    if (!user) return false;
    const code = newCode?.trim() || accessCode;
    try {
      const existing = accessCode ? null : await fetchPublishedConfig();
      if (
        existing &&
        !window.confirm(
          'Đã có cấu hình chung mà máy này chưa mở. Lưu bây giờ sẽ thay toàn bộ cấu hình đó. Tiếp tục?'
        )
      ) {
        return false;
      }
      const config = pickSharedConfig(latestStateRef.current);
      const encrypted = await encryptConfig(config, code);
      const version = await publishConfig(encrypted, user.uid, accessCode ? configVersion : null);
      rememberConfig(code, version);
      setPublishedSig(JSON.stringify(config));
      notify('Đã lưu cấu hình chung.', 'success');
      return true;
    } catch (err) {
      console.error('Could not publish the shared configuration:', err);
      notify(
        err instanceof ConfigConflictError
          ? `${err.message} Hãy tải lại trang để lấy bản mới rồi sửa lại.`
          : `Không lưu được cấu hình chung: ${err instanceof Error ? err.message : 'lỗi không rõ'}`,
        'error'
      );
      return false;
    }
  };

  const hasUnsavedConfig = useMemo(
    () => isAdmin && JSON.stringify(pickSharedConfig(stationState)) !== publishedSig,
    [isAdmin, stationState, publishedSig]
  );

  const handleSignIn = async () => {
    setIsSigningIn(true);
    try {
      await signInWithGoogle();
      notify('Đăng nhập thành công.', 'success');
    } catch (err) {
      const msg = err instanceof Error ? err.message : '';
      if (!msg.includes('popup-closed-by-user')) {
        notify('Không thể đăng nhập Google. Vui lòng thử lại.', 'error');
      }
    } finally {
      setIsSigningIn(false);
    }
  };

  const handleSignOut = async () => {
    try {
      await signOutUser();
      notify('Đã đăng xuất tài khoản Google.', 'info');
    } catch {
      notify('Không thể đăng xuất lúc này.', 'error');
    }
  };

  const handleUpsertSession = (
    baseSession: StationSessionRecord,
    patch: Partial<StationSessionRecord>
  ) => {
    setStationState((prev) => {
      const safeId = sanitizeFirestoreId(baseSession.id, 'sess');
      const exists = prev.sessions.some((s) => s.id === baseSession.id || s.id === safeId);
      if (exists) {
        return {
          ...prev,
          sessions: prev.sessions.map((s) =>
            s.id === baseSession.id || s.id === safeId ? { ...s, ...patch } : s
          ),
        };
      }
      return {
        ...prev,
        sessions: [{ ...baseSession, id: safeId, ...patch }, ...prev.sessions],
      };
    });
  };

  const handleBatchApplyTranslations = (
    updates: Array<{ id: string; patch: Partial<StationSessionRecord> }>
  ) => {
    const patchMap = new Map(updates.map((u) => [u.id, u.patch]));
    setStationState((prev) => ({
      ...prev,
      sessions: prev.sessions.map((s) => {
        const p = patchMap.get(s.id);
        return p ? { ...s, ...p } : s;
      }),
    }));
  };

  const handleUpdateReport = (
    reportId: string,
    updater: (r: StationState['targetReports'][number]) => StationState['targetReports'][number]
  ) => {
    setStationState((prev) => ({
      ...prev,
      targetReports: prev.targetReports.map((r) => (r.id === reportId ? updater(r) : r)),
    }));
  };

  const handleAssignClassToReport = (className: string, reportId: string) => {
    const normCls = normalizeClassName(className);
    if (!normCls || !reportId) return;
    let targetLabel = reportId;
    setStationState((prev) => {
      const nextReports = prev.targetReports.map((r) => {
        if (r.id === reportId) {
          targetLabel = `${r.code}: ${r.label}`;
          const existing = r.classPrefixes || [];
          if (existing.some((p) => normalizeClassName(p) === normCls)) return r;
          return { ...r, classPrefixes: [...existing, normCls].slice(0, 120) };
        }
        return r;
      });
      return {
        ...prev,
        targetReports: nextReports,
        sessions: rerouteSessionsToTargetReports(prev.sessions, nextReports),
      };
    });
    notify(`Đã gán lớp ${normCls} vào ${targetLabel} (đã tự động lưu).`, 'success');
  };

  /**
   * Fast parallel sync (concurrency = 5) across all configured teacher Google Sheets.
   * Automatically purges demo rows and applies fixed semester ClassProfiles (teacher & textbook).
   */
  const handleSyncAllConfiguredTeachers = async (overrideWeek?: 'auto' | number) => {
    const activeWeek = overrideWeek !== undefined ? overrideWeek : syncWeek;
    const configured = latestStateRef.current.teacherInputs.filter((t) => t.sheetUrl.trim());
    if (configured.length === 0) {
      notify('Chưa có link Google Sheet giáo viên nào trong tab Cấu hình.', 'info');
      return;
    }

    setIsRefreshingAll(true);
    const t0 = performance.now();

    try {
      const results: TeacherSyncResult[] = new Array(configured.length);
      let cursor = 0;
      const concurrency = Math.min(5, configured.length);

      const workers = Array.from({ length: concurrency }, async () => {
        while (cursor < configured.length) {
          const idx = cursor++;
          const teacher = configured[idx];
          try {
            const resp = await fetch('/api/fetch-sheet', {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                urlOrId: teacher.sheetUrl.trim(),
                sheetName: teacher.sheetName.trim() || undefined,
                weekNumber: activeWeek === 'auto' ? undefined : activeWeek,
                mode: 'records',
              }),
            });
            const data = await resp.json();
            if (!resp.ok) throw new Error(data.error || 'Không đọc được sheet GV.');

            const records: ParsedReportRecord[] = Array.isArray(data.records) ? data.records : [];
            const selectedSheet =
              typeof data.selectedSheet === 'string' ? data.selectedSheet.trim() : '';
            const detectedWeekNumber =
              typeof data.detectedWeekNumber === 'number' && Number.isFinite(data.detectedWeekNumber)
                ? data.detectedWeekNumber
                : activeWeek !== 'auto'
                  ? activeWeek
                  : extractWeekNumberFromTabName(selectedSheet);
            const docTitle =
              typeof data.spreadsheetTitle === 'string' ? data.spreadsheetTitle.trim() : '';
            const extractedName = docTitle
              ? extractTeacherNameFromSheetTitle(
                  docTitle,
                  Array.isArray(data.sheetNames) ? data.sheetNames : undefined
                )
              : '';
            const columnSummary = formatMappedHeadersSummary(data.mappedHeaders);

            results[idx] = {
              teacherId: teacher.id,
              sheetUrl: teacher.sheetUrl,
              ok: true,
              records,
              selectedSheet,
              detectedWeekNumber,
              docTitle,
              extractedName,
              columnSummary,
            };
          } catch (err) {
            results[idx] = {
              teacherId: teacher.id,
              sheetUrl: teacher.sheetUrl,
              ok: false,
              error: err instanceof Error ? err.message : 'Lỗi kéo sheet',
              records: [],
              selectedSheet: '',
              detectedWeekNumber: null,
              docTitle: '',
              extractedName: '',
              columnSummary: '',
            };
          }
        }
      });

      await Promise.all(workers);

      let totalFetched = 0;
      let failedCount = 0;
      const pulledTabs = new Set<string>();
      const resultByTeacherId = new Map<string, TeacherSyncResult>();
      for (const res of results) {
        if (!res) continue;
        resultByTeacherId.set(res.teacherId, res);
        if (res.ok) {
          totalFetched += res.records.length;
          if (res.selectedSheet) pulledTabs.add(res.selectedSheet);
        } else {
          failedCount++;
        }
      }

      const nowIso = new Date().toISOString();

      setStationState((prev) => {
        const profileByClass = new Map<string, ClassSemesterProfile>();
        for (const p of prev.classProfiles || []) {
          profileByClass.set(normalizeClassName(p.className), p);
        }
        const preferProfile = prev.preferSemesterProfile !== false;

        // Remove stale demo rows whenever real teacher sheets are synced
        const baseSessions = prev.sessions.filter((s) => !s.id.startsWith('demo_'));
        const existingByKey = new Map<string, StationSessionRecord>();
        baseSessions.forEach((s) =>
          existingByKey.set(
            sessionMergeKey(s.className, s.date, s.sourceSheetId, sessionOccurrence(s.id)),
            s
          )
        );
        const nextSessions = [...baseSessions];

        const nextTeacherInputs = prev.teacherInputs.map((t) => {
          const res = resultByTeacherId.get(t.id);
          if (!res) return t;
          if (!res.ok) {
            return { ...t, error: res.error };
          }
          const resolvedSheetTeacher = isPlaceholderTeacherName(t.teacherName)
            ? res.extractedName || t.teacherName
            : t.teacherName.trim();

          return {
            ...t,
            detectedDocTitle: res.docTitle || t.detectedDocTitle,
            teacherName: resolvedSheetTeacher,
            lastPulledTab: res.selectedSheet || t.lastPulledTab,
            detectedColumnSummary: res.columnSummary || t.detectedColumnSummary,
            lastSyncedAt: nowIso,
            recordCount: res.records.length,
            error: undefined,
          };
        });

        const resolvedTeacherNameById = new Map<string, string>();
        for (const t of nextTeacherInputs) {
          resolvedTeacherNameById.set(t.id, t.teacherName.trim());
        }

        // Update existing sessions' teacherName if teacher row name changed
        for (let i = 0; i < nextSessions.length; i++) {
          const s = nextSessions[i];
          const res = resultByTeacherId.get(s.sourceSheetId);
          if (!res || !res.ok) continue;
          const prof = profileByClass.get(normalizeClassName(s.className));
          const resolvedName =
            (preferProfile && prof?.teacherName.trim()) ||
            resolvedTeacherNameById.get(s.sourceSheetId) ||
            s.teacherName;
          if (resolvedName && s.teacherName !== resolvedName) {
            nextSessions[i] = { ...s, teacherName: resolvedName };
          }
        }

        let addedCounter = 0;
        for (const res of results) {
          if (!res || !res.ok) continue;
          const sheetTeacherName = resolvedTeacherNameById.get(res.teacherId) || res.extractedName;

          const nextOccurrence = createOccurrenceCounter();
          for (const rec of res.records) {
            if (!rec.tenLopBaoCao || !rec.ngayHoc) continue;
            const occurrence = nextOccurrence(rec.tenLopBaoCao, rec.ngayHoc);
            const key = sessionMergeKey(rec.tenLopBaoCao, rec.ngayHoc, res.teacherId, occurrence);
            const isAbsent = isClassAbsent(rec.noiDung, rec.nhanXet);
            const existing = existingByKey.get(key);
            const prof = profileByClass.get(normalizeClassName(rec.tenLopBaoCao));
            const rowTeacherName =
              (preferProfile && prof?.teacherName.trim()) ||
              rec.giaoVien?.trim() ||
              sheetTeacherName ||
              prof?.teacherName.trim() ||
              '';
            const mergedMaterial = mergeMaterialWithSemesterProfile(
              rec.giaoTrinh,
              prof?.material,
              preferProfile
            );
            const targetReportId =
              prof?.targetReportId || inferTargetReportId(rec.tenLopBaoCao, prev.targetReports);
            const resolvedWeekNumber =
              res.detectedWeekNumber ?? inferWeekNumberFromDate(rec.ngayHoc);
            const resolvedTabName = res.selectedSheet || undefined;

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
                existing.sourceSheetUrl !== res.sheetUrl ||
                (resolvedWeekNumber !== undefined && existing.weekNumber !== resolvedWeekNumber) ||
                (resolvedTabName && existing.sourceTabName !== resolvedTabName);

              if (origChanged || metaChanged) {
                const idx = nextSessions.findIndex((s) => s.id === existing.id);
                if (idx >= 0) {
                  nextSessions[idx] = {
                    ...nextSessions[idx],
                    teacherName: rowTeacherName,
                    targetReportId,
                    sourceSheetUrl: res.sheetUrl,
                    ...(resolvedWeekNumber !== undefined ? { weekNumber: resolvedWeekNumber } : {}),
                    ...(resolvedTabName ? { sourceTabName: resolvedTabName } : {}),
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
              const safeId = sanitizeFirestoreId(
                `sess_${res.teacherId}_${rec.tenLopBaoCao}_${rec.ngayHoc.replace(/\//g, '')}_${addedCounter}${occurrence > 1 ? `_p${occurrence}` : ''}`,
                'sess'
              );
              const created: StationSessionRecord = {
                id: safeId,
                sourceSheetId: res.teacherId,
                sourceSheetUrl: res.sheetUrl,
                teacherName: rowTeacherName,
                className: rec.tenLopBaoCao,
                date: rec.ngayHoc,
                ...(resolvedWeekNumber !== undefined ? { weekNumber: resolvedWeekNumber } : {}),
                ...(resolvedTabName ? { sourceTabName: resolvedTabName } : {}),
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
              addedCounter++;
            }
          }
        }

        return {
          ...prev,
          teacherInputs: nextTeacherInputs,
          sessions: nextSessions,
        };
      });

      const sec = ((performance.now() - t0) / 1000).toFixed(1);
      const tabSummary =
        pulledTabs.size > 0
          ? ` (tab: ${Array.from(pulledTabs).slice(0, 3).join(', ')})`
          : '';
      if (failedCount === 0) {
        notify(
          `Đã cập nhật ${totalFetched} buổi học từ ${configured.length} sheet GV trong ${sec}s${tabSummary}.`,
          'success'
        );
      } else {
        notify(
          `Đã cập nhật ${totalFetched} buổi trong ${sec}s (${failedCount}/${configured.length} link lỗi — kiểm tra quyền Viewer ở tab Cấu hình).`,
          'error'
        );
      }
    } finally {
      setIsRefreshingAll(false);
    }
  };

  // Load sample sessions for preview WITHOUT erasing the user's configured teacher/report links
  const handleLoadDemoSessions = () => {
    setStationState((prev) => {
      const nextReports =
        prev.targetReports.length > 0 ? prev.targetReports : buildDefaultTargetReports();
      const demoRows = rerouteSessionsToTargetReports(buildDemoStationSessions(), nextReports);
      return {
        ...prev,
        targetReports: nextReports,
        sessions: demoRows,
      };
    });
    setActiveTab('results');
    notify('Đã nạp dữ liệu buổi học mẫu (không ảnh hưởng link bạn đã cấu hình).', 'success');
  };

  const visibleTab: SimpleTab = activeTab === 'config' && !isAdmin ? 'results' : activeTab;

  return (
    <div className="min-h-screen bg-[#F7F8FA] text-[#0F172A] flex flex-col">
      <TopBar
        activeTab={visibleTab}
        onSelectTab={setActiveTab}
        totalSessions={stationState.sessions.length}
        userDisplayName={userName}
        authReady={authReady}
        isSigningIn={isSigningIn}
        isAdmin={isAdmin}
        onSignIn={() => void handleSignIn()}
        onSignOut={() => void handleSignOut()}
      />

      <main className="flex-1 max-w-[1520px] w-full mx-auto px-4 md:px-6 py-5">
        {!accessCode && !isAdmin ? (
          <AccessGate
            onSubmit={openSharedConfig}
            onAdminSignIn={() => void handleSignIn()}
            isSigningIn={isSigningIn}
          />
        ) : visibleTab === 'messages' ? (
          <MessagesTab
            state={stationState}
            onSetTeacherTitle={(teacherId, title) =>
              setStationState((prev) => ({
                ...prev,
                teacherTitles: { ...prev.teacherTitles, [teacherId]: title },
              }))
            }
            onNotify={notify}
          />
        ) : visibleTab === 'results' ? (
          <SimpleResultTab
            state={stationState}
            syncWeek={syncWeek}
            onChangeSyncWeek={setSyncWeek}
            onUpsertSession={handleUpsertSession}
            onUpdateReport={handleUpdateReport}
            onAssignClassToReport={handleAssignClassToReport}
            onBatchApplyTranslations={handleBatchApplyTranslations}
            onRefreshConfiguredSheets={handleSyncAllConfiguredTeachers}
            isRefreshing={isRefreshingAll}
            onGoToConfig={isAdmin ? () => setActiveTab('config') : undefined}
            onLoadDemoData={handleLoadDemoSessions}
            onNotify={notify}
          />
        ) : (
          <>
            <SharedConfigPanel
              key={accessCode ? 'has-code' : 'no-code'}
              hasCode={Boolean(accessCode)}
              hasUnsavedChanges={hasUnsavedConfig}
              onSave={handleSaveSharedConfig}
            />
            <SimpleConfigTab
              state={stationState}
              syncWeek={syncWeek}
              onChangeSyncWeek={setSyncWeek}
              onUpdateState={setStationState}
              onSyncAllTeachers={handleSyncAllConfiguredTeachers}
              isSyncingAll={isRefreshingAll}
              onResetDemoData={handleLoadDemoSessions}
              onGoToResults={() => setActiveTab('results')}
              onNotify={notify}
            />
          </>
        )}
      </main>

      {toast && (
        <div
          role="status"
          aria-live="polite"
          className={`fixed bottom-5 right-5 z-50 px-4 py-2.5 rounded-md shadow-md border text-xs font-medium max-w-md ${
            toast.tone === 'success'
              ? 'bg-emerald-900 text-white border-emerald-800'
              : toast.tone === 'error'
              ? 'bg-rose-900 text-white border-rose-800'
              : 'bg-slate-900 text-white border-slate-800'
          }`}
        >
          {toast.message}
        </div>
      )}
    </div>
  );
}
