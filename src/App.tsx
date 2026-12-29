import { useEffect, useRef, useState } from 'react';
import { onAuthStateChanged, User } from 'firebase/auth';
import { Cloud, LogIn } from 'lucide-react';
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
import {
  ensureWorkspaceInitialized,
  sanitizeFirestoreId,
  subscribeWorkspaceState,
  syncStateDiffToCloud,
} from './lib/cloudSync';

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
  const [isCloudSynced, setIsCloudSynced] = useState(false);
  const [dismissedAuthBanner, setDismissedAuthBanner] = useState(false);

  // Refs for loop-free, quota-efficient diff syncing
  const latestStateRef = useRef<StationState>(stationState);
  latestStateRef.current = stationState;
  const lastCloudStateRef = useRef<StationState | null>(null);
  const applyingRemoteRef = useRef(false);
  const syncTimerRef = useRef<number | null>(null);

  useEffect(() => {
    saveStationState(stationState);
  }, [stationState]);

  const notify = (message: string, tone: 'info' | 'success' | 'error' = 'info') => {
    setToast({ message, tone });
    window.setTimeout(() => {
      setToast((prev) => (prev?.message === message ? null : prev));
    }, 3400);
  };

  // 1. Auth readiness gate
  useEffect(() => {
    const unsub = onAuthStateChanged(auth, (firebaseUser) => {
      setUser(firebaseUser);
      setAuthReady(true);
      if (!firebaseUser) {
        setIsCloudSynced(false);
        lastCloudStateRef.current = null;
      }
    });
    return unsub;
  }, []);

  // 2. Connect to shared OEA Firestore workspace when signed in
  const uid = user?.uid ?? null;
  const userName = user?.displayName || user?.email?.split('@')[0] || null;

  useEffect(() => {
    if (!authReady || !uid) return;
    let cancelled = false;
    let unsubscribe: (() => void) | null = null;

    const connect = async () => {
      try {
        const init = await ensureWorkspaceInitialized(
          uid,
          userName || 'Thành viên OEA',
          latestStateRef.current
        );
        if (cancelled) return;

        if (init.createdNew) {
          lastCloudStateRef.current = latestStateRef.current;
          notify('Đã khởi tạo cấu hình dùng chung trên Cloud cho team OEA.', 'success');
        }

        unsubscribe = subscribeWorkspaceState(
          (patch) => {
            applyingRemoteRef.current = true;
            setStationState((prev) => {
              const next: StationState = {
                ...prev,
                ...(patch.rosterSheetUrl !== undefined
                  ? { rosterSheetUrl: patch.rosterSheetUrl }
                  : {}),
                ...(patch.classProfileSheetUrl !== undefined
                  ? { classProfileSheetUrl: patch.classProfileSheetUrl }
                  : {}),
                ...(patch.preferSemesterProfile !== undefined
                  ? { preferSemesterProfile: patch.preferSemesterProfile }
                  : {}),
                ...(patch.teacherInputs !== undefined
                  ? { teacherInputs: patch.teacherInputs }
                  : {}),
                ...(patch.targetReports !== undefined
                  ? { targetReports: patch.targetReports }
                  : {}),
                ...(patch.classProfiles !== undefined
                  ? { classProfiles: patch.classProfiles }
                  : {}),
                ...(patch.sessions !== undefined ? { sessions: patch.sessions } : {}),
              };
              lastCloudStateRef.current = next;
              return next;
            });
            setIsCloudSynced(true);
            window.setTimeout(() => {
              applyingRemoteRef.current = false;
            }, 50);
          },
          (err) => {
            console.error('Workspace sync error:', err);
            notify('Không đồng bộ được dữ liệu Cloud. Vui lòng kiểm tra đăng nhập.', 'error');
          }
        );
      } catch (err) {
        if (!cancelled) {
          console.error('Failed to connect shared workspace:', err);
          notify('Không kết nối được kho cấu hình dùng chung trên Cloud.', 'error');
        }
      }
    };

    void connect();

    return () => {
      cancelled = true;
      if (unsubscribe) unsubscribe();
      if (syncTimerRef.current !== null) {
        window.clearTimeout(syncTimerRef.current);
        syncTimerRef.current = null;
      }
    };
  }, [authReady, uid, userName]);

  // 3. Debounced diff-only sync back to Firestore (>= 1.2s, skips no-op writes & remote echoes)
  useEffect(() => {
    if (!authReady || !uid || !isCloudSynced || applyingRemoteRef.current) return;
    if (!lastCloudStateRef.current) return;

    if (syncTimerRef.current !== null) {
      window.clearTimeout(syncTimerRef.current);
    }

    syncTimerRef.current = window.setTimeout(() => {
      const prevCloud = lastCloudStateRef.current;
      const current = latestStateRef.current;
      if (!prevCloud || applyingRemoteRef.current) return;

      void syncStateDiffToCloud(uid, userName || 'Thành viên OEA', prevCloud, current)
        .then((writes) => {
          if (writes > 0) {
            lastCloudStateRef.current = current;
          }
        })
        .catch((err) => {
          console.error('Cloud save failed:', err);
        });
    }, 1200);

    return () => {
      if (syncTimerRef.current !== null) {
        window.clearTimeout(syncTimerRef.current);
        syncTimerRef.current = null;
      }
    };
  }, [stationState, authReady, uid, userName, isCloudSynced]);

  const handleSignIn = async () => {
    setIsSigningIn(true);
    try {
      await signInWithGoogle();
      notify('Đăng nhập thành công — đang đồng bộ cấu hình dùng chung của team.', 'success');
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

  return (
    <div className="min-h-screen bg-[#F7F8FA] text-[#0F172A] flex flex-col">
      <TopBar
        activeTab={activeTab}
        onSelectTab={setActiveTab}
        totalSessions={stationState.sessions.length}
        userDisplayName={userName}
        authReady={authReady}
        isSigningIn={isSigningIn}
        isCloudSynced={isCloudSynced}
        onSignIn={() => void handleSignIn()}
        onSignOut={() => void handleSignOut()}
      />

      {authReady && !user && !dismissedAuthBanner && (
        <div className="bg-[#E7EEF6]/80 border-b border-slate-200 px-4 py-2">
          <div className="max-w-[1520px] mx-auto flex flex-wrap items-center justify-between gap-2 text-xs text-[#1E3A5F]">
            <div className="flex items-center gap-2">
              <Cloud className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
              <span>
                Đăng nhập Google để tải ngay bộ link đã cài sẵn dùng chung của team OEA và tự động lưu mọi chỉnh sửa.
              </span>
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                disabled={isSigningIn}
                onClick={() => void handleSignIn()}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded cursor-pointer disabled:opacity-50"
              >
                <LogIn className="w-3 h-3" aria-hidden="true" />
                Đăng nhập ngay
              </button>
              <button
                type="button"
                onClick={() => setDismissedAuthBanner(true)}
                className="text-[11px] text-slate-500 hover:text-slate-800 cursor-pointer"
              >
                Ẩn
              </button>
            </div>
          </div>
        </div>
      )}

      <main className="flex-1 max-w-[1520px] w-full mx-auto px-4 md:px-6 py-5">
        {activeTab === 'results' ? (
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
            onGoToConfig={() => setActiveTab('config')}
            onLoadDemoData={handleLoadDemoSessions}
            onNotify={notify}
          />
        ) : (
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
