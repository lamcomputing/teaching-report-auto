import {
  collection,
  deleteDoc,
  doc,
  getDoc,
  limit,
  onSnapshot,
  query,
  serverTimestamp,
  setDoc,
  Timestamp,
  updateDoc,
  where,
  writeBatch,
} from 'firebase/firestore';
import { db, handleFirestoreError, OperationType } from '../firebase';
import {
  ClassSemesterProfile,
  StationSessionRecord,
  StationState,
  TargetReportColumnDef,
  TargetReportConfig,
  TeacherInputSheetConfig,
} from '../types/station';
import {
  ensureReviewHelperColumns,
  normalizeStudentPronounsVi,
} from './stationEngine';

export const WORKSPACE_ID = 'oea_main';

export interface CloudMeta {
  initialized: boolean;
  updatedByName: string;
}

export interface RemoteWorkspacePatch {
  rosterSheetUrl?: string;
  classProfileSheetUrl?: string;
  preferSemesterProfile?: boolean;
  updatedByName?: string;
  teacherInputs?: TeacherInputSheetConfig[];
  targetReports?: TargetReportConfig[];
  classProfiles?: ClassSemesterProfile[];
  sessions?: StationSessionRecord[];
}

/**
 * Strictly sanitize any ID to match firebase-blueprint.json & firestore.rules (`^[a-zA-Z0-9_\-]+$`, max 128).
 */
export function sanitizeFirestoreId(raw: string, fallbackPrefix = 'doc'): string {
  const cleaned = raw
    .trim()
    .replace(/[^a-zA-Z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 120);
  return cleaned || `${fallbackPrefix}_${Date.now()}`;
}

function clamp(val: unknown, max: number): string {
  if (typeof val !== 'string') return '';
  return val.slice(0, max);
}

function clampColumns(cols: TargetReportColumnDef[]): TargetReportColumnDef[] {
  return ensureReviewHelperColumns(cols)
    .slice(0, 16)
    .map((c) => ({
      header: clamp(c.header, 80) || 'Cột',
      field: c.field,
      ...(c.hidden ? { hidden: true } : {}),
    }));
}

function clampPrefixes(prefixes: string[]): string[] {
  return (Array.isArray(prefixes) ? prefixes : [])
    .map((p) => clamp(String(p), 30).trim())
    .filter(Boolean)
    .slice(0, 120);
}

function clampWeeks(weeks?: number[]): number[] {
  if (!Array.isArray(weeks)) return [];
  return Array.from(
    new Set(
      weeks
        .map((n) => Math.floor(Number(n)))
        .filter((n) => Number.isFinite(n) && n >= 1 && n <= 60)
    )
  )
    .sort((a, b) => b - a)
    .slice(0, 60);
}

// Track original Firestore createdAt Timestamps so updates preserve immutability (`incoming().createdAt == existing().createdAt`)
const createdAtRegistry = new Map<string, Timestamp>();

function regKey(kind: string, id: string): string {
  return `${kind}:${id}`;
}

function buildTeacherInputPayload(
  t: TeacherInputSheetConfig,
  uid: string,
  existingCreatedAt?: Timestamp
) {
  const id = sanitizeFirestoreId(t.id, 'gv');
  return {
    id,
    workspaceId: WORKSPACE_ID,
    teacherName: clamp(t.teacherName, 100),
    sheetUrl: clamp(t.sheetUrl, 500),
    sheetName: clamp(t.sheetName ?? '', 120),
    detectedDocTitle: clamp(t.detectedDocTitle ?? '', 200),
    recordCount: Math.max(0, Math.min(10000, Math.floor(Number(t.recordCount) || 0))),
    lastSyncedAt: clamp(t.lastSyncedAt ?? '', 40),
    updatedBy: uid,
    createdAt: existingCreatedAt ?? serverTimestamp(),
    updatedAt: serverTimestamp(),
  };
}

function buildTargetReportPayload(
  r: TargetReportConfig,
  uid: string,
  existingCreatedAt?: Timestamp
) {
  const id = sanitizeFirestoreId(r.id, 'bc');
  return {
    id,
    workspaceId: WORKSPACE_ID,
    code: clamp(r.code, 40) || 'BC',
    label: clamp(r.label, 160) || 'Báo cáo',
    sheetUrl: clamp(r.sheetUrl, 500),
    detectedDocTitle: clamp(r.detectedDocTitle ?? '', 200),
    detectedSheetName: clamp(r.detectedSheetName ?? '', 120),
    layout: r.layout === 'horizontal' ? 'horizontal' : 'vertical',
    columns: clampColumns(r.columns || []),
    classPrefixes: clampPrefixes(r.classPrefixes || []),
    ...(r.availableWeeks && r.availableWeeks.length > 0
      ? { availableWeeks: clampWeeks(r.availableWeeks) }
      : {}),
    updatedBy: uid,
    createdAt: existingCreatedAt ?? serverTimestamp(),
    updatedAt: serverTimestamp(),
  };
}

function buildClassProfilePayload(
  p: ClassSemesterProfile,
  uid: string,
  existingCreatedAt?: Timestamp
) {
  const id = sanitizeFirestoreId(p.id || `cls_${p.className}`, 'cls');
  return {
    id,
    workspaceId: WORKSPACE_ID,
    className: clamp(p.className, 40) || 'N/A',
    teacherName: clamp(p.teacherName, 100),
    material: clamp(p.material, 500),
    targetReportId: clamp(p.targetReportId ?? '', 128),
    updatedBy: uid,
    createdAt: existingCreatedAt ?? serverTimestamp(),
    updatedAt: serverTimestamp(),
  };
}

function buildSessionPayload(
  s: StationSessionRecord,
  uid: string,
  existingCreatedAt?: Timestamp
) {
  const id = sanitizeFirestoreId(s.id, 'sess');
  const allowedStatus = ['pending', 'suggested', 'approved', 'edited_approved'];
  const status = allowedStatus.includes(s.status) ? s.status : 'pending';
  return {
    id,
    workspaceId: WORKSPACE_ID,
    sourceSheetId: clamp(s.sourceSheetId, 128),
    sourceSheetUrl: clamp(s.sourceSheetUrl, 500),
    teacherName: clamp(s.teacherName, 100),
    className: clamp(s.className, 40) || 'N/A',
    date: clamp(s.date, 20) || '01/01/2026',
    ...(typeof s.weekNumber === 'number' && Number.isFinite(s.weekNumber) && s.weekNumber >= 1 && s.weekNumber <= 60
      ? { weekNumber: Math.floor(s.weekNumber) }
      : {}),
    ...(s.sourceTabName ? { sourceTabName: clamp(s.sourceTabName, 120) } : {}),
    targetReportId: clamp(s.targetReportId, 128),
    origMaterial: clamp(s.origMaterial, 500),
    origTeachingNotes: clamp(s.origTeachingNotes, 2500),
    origHomework: clamp(s.origHomework, 1500),
    origComment: clamp(s.origComment, 2500),
    origNotes: clamp(s.origNotes, 1000),
    aiMaterial: clamp(s.aiMaterial, 500),
    aiTeachingNotes: clamp(s.aiTeachingNotes, 2500),
    aiHomework: clamp(s.aiHomework, 1500),
    aiComment: clamp(normalizeStudentPronounsVi(s.aiComment), 2500),
    aiNotes: clamp(s.aiNotes, 1000),
    finalMaterial: clamp(s.finalMaterial, 500),
    finalTeachingNotes: clamp(s.finalTeachingNotes, 2500),
    finalHomework: clamp(s.finalHomework, 1500),
    finalComment: clamp(normalizeStudentPronounsVi(s.finalComment), 2500),
    finalNotes: clamp(s.finalNotes, 1000),
    isAbsent: Boolean(s.isAbsent),
    needsReview: Boolean(s.needsReview),
    reviewNote: clamp(s.reviewNote, 400),
    status,
    updatedBy: uid,
    createdAt: existingCreatedAt ?? serverTimestamp(),
    updatedAt: serverTimestamp(),
  };
}

/**
 * Checks once on login whether the shared workspace `/workspaces/oea_main` exists.
 * If it does NOT exist yet, initializes it once with the user's current preset config so the whole team immediately shares it.
 * If it ALREADY exists, does NOT overwrite anything — remote team preset wins!
 */
export async function ensureWorkspaceInitialized(
  uid: string,
  displayName: string,
  seedState: StationState
): Promise<{ createdNew: boolean }> {
  const wsPath = `workspaces/${WORKSPACE_ID}`;
  const wsRef = doc(db, 'workspaces', WORKSPACE_ID);

  let wsSnap;
  try {
    wsSnap = await getDoc(wsRef);
  } catch (err) {
    handleFirestoreError(err, OperationType.GET, wsPath);
  }

  if (wsSnap.exists()) {
    const data = wsSnap.data();
    if (data.createdAt instanceof Timestamp) {
      createdAtRegistry.set(regKey('ws', WORKSPACE_ID), data.createdAt);
    }
    return { createdNew: false };
  }

  // First-time bootstrap: create workspace doc first so subcollection exists() checks succeed
  try {
    await setDoc(wsRef, {
      id: WORKSPACE_ID,
      name: 'OEA Vietnam — Lômônôxốp 2026-2027',
      ownerId: uid,
      rosterSheetUrl: clamp(seedState.rosterSheetUrl ?? '', 500),
      classProfileSheetUrl: clamp(seedState.classProfileSheetUrl ?? '', 500),
      preferSemesterProfile: seedState.preferSemesterProfile !== false,
      isPublicTeamPreset: true,
      updatedBy: uid,
      updatedByName: clamp(displayName || 'Quản trị viên', 100),
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
  } catch (err) {
    handleFirestoreError(err, OperationType.CREATE, wsPath);
  }

  // Seed initial teacherInputs, targetReports, classProfiles, and sessions in one atomic batch
  try {
    const batch = writeBatch(db);
    for (const t of seedState.teacherInputs.slice(0, 60)) {
      const payload = buildTeacherInputPayload(t, uid);
      batch.set(doc(db, 'workspaces', WORKSPACE_ID, 'teacherInputs', payload.id), payload);
    }
    for (const r of seedState.targetReports.slice(0, 30)) {
      const payload = buildTargetReportPayload(r, uid);
      batch.set(doc(db, 'workspaces', WORKSPACE_ID, 'targetReports', payload.id), payload);
    }
    for (const p of (seedState.classProfiles || []).slice(0, 100)) {
      const payload = buildClassProfilePayload(p, uid);
      batch.set(doc(db, 'workspaces', WORKSPACE_ID, 'classProfiles', payload.id), payload);
    }
    for (const s of seedState.sessions.slice(0, 10)) {
      const payload = buildSessionPayload(s, uid);
      batch.set(doc(db, 'workspaces', WORKSPACE_ID, 'sessions', payload.id), payload);
    }
    await batch.commit();
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, `${wsPath}/*`);
  }

  return { createdNew: true };
}

/**
 * Subscribe to real-time updates for the shared OEA workspace (bounded queries with workspaceId filter).
 */
export function subscribeWorkspaceState(
  onPatch: (patch: RemoteWorkspacePatch) => void,
  onSyncError: (err: Error) => void
): () => void {
  const unsubs: Array<() => void> = [];

  const handleErr = (op: OperationType, path: string) => (err: unknown) => {
    try {
      handleFirestoreError(err, op, path);
    } catch (wrapped) {
      onSyncError(wrapped instanceof Error ? wrapped : new Error(String(wrapped)));
    }
  };

  // 1. Workspace doc
  const wsRef = doc(db, 'workspaces', WORKSPACE_ID);
  unsubs.push(
    onSnapshot(
      wsRef,
      (snap) => {
        if (!snap.exists()) return;
        const d = snap.data();
        if (d.createdAt instanceof Timestamp) {
          createdAtRegistry.set(regKey('ws', WORKSPACE_ID), d.createdAt);
        }
        onPatch({
          rosterSheetUrl: typeof d.rosterSheetUrl === 'string' ? d.rosterSheetUrl : '',
          classProfileSheetUrl:
            typeof d.classProfileSheetUrl === 'string' ? d.classProfileSheetUrl : '',
          preferSemesterProfile:
            typeof d.preferSemesterProfile === 'boolean' ? d.preferSemesterProfile : true,
          updatedByName: typeof d.updatedByName === 'string' ? d.updatedByName : '',
        });
      },
      handleErr(OperationType.GET, `workspaces/${WORKSPACE_ID}`)
    )
  );

  // 2. Teacher Inputs
  const tiPath = `workspaces/${WORKSPACE_ID}/teacherInputs`;
  const tiQuery = query(
    collection(db, tiPath),
    where('workspaceId', '==', WORKSPACE_ID),
    limit(60)
  );
  unsubs.push(
    onSnapshot(
      tiQuery,
      (snap) => {
        const list: TeacherInputSheetConfig[] = snap.docs
          .map((docSnap) => {
            const d = docSnap.data();
            if (d.createdAt instanceof Timestamp) {
              createdAtRegistry.set(regKey('ti', docSnap.id), d.createdAt);
            }
            return {
              id: docSnap.id,
              code: docSnap.id.toUpperCase(),
              teacherName: String(d.teacherName ?? ''),
              sheetUrl: String(d.sheetUrl ?? ''),
              sheetName: String(d.sheetName ?? ''),
              detectedDocTitle: String(d.detectedDocTitle ?? ''),
              recordCount: Number(d.recordCount ?? 0),
              lastSyncedAt: String(d.lastSyncedAt ?? ''),
            };
          })
          .sort((a, b) => a.id.localeCompare(b.id));
        onPatch({ teacherInputs: list });
      },
      handleErr(OperationType.LIST, tiPath)
    )
  );

  // 3. Target Reports
  const trPath = `workspaces/${WORKSPACE_ID}/targetReports`;
  const trQuery = query(
    collection(db, trPath),
    where('workspaceId', '==', WORKSPACE_ID),
    limit(30)
  );
  unsubs.push(
    onSnapshot(
      trQuery,
      (snap) => {
        const list: TargetReportConfig[] = snap.docs
          .map((docSnap) => {
            const d = docSnap.data();
            if (d.createdAt instanceof Timestamp) {
              createdAtRegistry.set(regKey('tr', docSnap.id), d.createdAt);
            }
            const rawCols = Array.isArray(d.columns) ? (d.columns as TargetReportColumnDef[]) : [];
            const layout: 'vertical' | 'horizontal' =
              d.layout === 'horizontal' ? 'horizontal' : 'vertical';
            const sheetUrl = String(d.sheetUrl ?? '');
            return {
              id: docSnap.id,
              code: String(d.code ?? ''),
              label: String(d.label ?? ''),
              sheetUrl,
              detectedDocTitle: String(d.detectedDocTitle ?? ''),
              detectedSheetName: String(d.detectedSheetName ?? ''),
              layout,
              columns: ensureReviewHelperColumns(rawCols),
              horizontalHeaderLabel: 'Lớp/Ngày học',
              horizontalRows: [],
              classPrefixes: Array.isArray(d.classPrefixes)
                ? (d.classPrefixes as string[]).map(String)
                : [],
              availableWeeks: Array.isArray(d.availableWeeks)
                ? clampWeeks(d.availableWeeks as number[])
                : undefined,
              classPatternNote: '',
              detectedFromLink: Boolean(sheetUrl),
            };
          })
          .sort((a, b) => a.id.localeCompare(b.id));
        onPatch({ targetReports: list });
      },
      handleErr(OperationType.LIST, trPath)
    )
  );

  // 4. Class Semester Profiles
  const cpPath = `workspaces/${WORKSPACE_ID}/classProfiles`;
  const cpQuery = query(
    collection(db, cpPath),
    where('workspaceId', '==', WORKSPACE_ID),
    limit(200)
  );
  unsubs.push(
    onSnapshot(
      cpQuery,
      (snap) => {
        const list: ClassSemesterProfile[] = snap.docs
          .map((docSnap) => {
            const d = docSnap.data();
            if (d.createdAt instanceof Timestamp) {
              createdAtRegistry.set(regKey('cp', docSnap.id), d.createdAt);
            }
            return {
              id: docSnap.id,
              className: String(d.className ?? ''),
              teacherName: String(d.teacherName ?? ''),
              material: String(d.material ?? ''),
              targetReportId: String(d.targetReportId ?? ''),
            };
          })
          .sort((a, b) => a.className.localeCompare(b.className));
        onPatch({ classProfiles: list });
      },
      handleErr(OperationType.LIST, cpPath)
    )
  );

  // 5. Sessions
  const sessPath = `workspaces/${WORKSPACE_ID}/sessions`;
  const sessQuery = query(
    collection(db, sessPath),
    where('workspaceId', '==', WORKSPACE_ID),
    limit(300)
  );
  unsubs.push(
    onSnapshot(
      sessQuery,
      (snap) => {
        const list: StationSessionRecord[] = snap.docs.map((docSnap) => {
          const d = docSnap.data();
          if (d.createdAt instanceof Timestamp) {
            createdAtRegistry.set(regKey('sess', docSnap.id), d.createdAt);
          }
          const aiComment = normalizeStudentPronounsVi(String(d.aiComment ?? ''));
          const finalComment = normalizeStudentPronounsVi(String(d.finalComment ?? ''));
          return {
            id: docSnap.id,
            sourceSheetId: String(d.sourceSheetId ?? ''),
            sourceSheetUrl: String(d.sourceSheetUrl ?? ''),
            teacherName: String(d.teacherName ?? ''),
            className: String(d.className ?? ''),
            date: String(d.date ?? ''),
            weekNumber:
              typeof d.weekNumber === 'number' && d.weekNumber >= 1 && d.weekNumber <= 60
                ? Math.floor(d.weekNumber)
                : undefined,
            sourceTabName: typeof d.sourceTabName === 'string' && d.sourceTabName ? d.sourceTabName : undefined,
            targetReportId: String(d.targetReportId ?? ''),
            origMaterial: String(d.origMaterial ?? ''),
            origTeachingNotes: String(d.origTeachingNotes ?? ''),
            origHomework: String(d.origHomework ?? ''),
            origComment: String(d.origComment ?? ''),
            origNotes: String(d.origNotes ?? ''),
            aiMaterial: String(d.aiMaterial ?? ''),
            aiTeachingNotes: String(d.aiTeachingNotes ?? ''),
            aiHomework: String(d.aiHomework ?? ''),
            aiComment,
            aiNotes: String(d.aiNotes ?? ''),
            finalMaterial: String(d.finalMaterial ?? ''),
            finalTeachingNotes: String(d.finalTeachingNotes ?? ''),
            finalHomework: String(d.finalHomework ?? ''),
            finalComment,
            finalNotes: String(d.finalNotes ?? ''),
            matchedStudents: [],
            ambiguousNames: [],
            isAbsent: Boolean(d.isAbsent),
            needsReview: Boolean(d.needsReview),
            reviewNote: String(d.reviewNote ?? ''),
            status: (d.status as StationSessionRecord['status']) || 'pending',
          };
        });
        onPatch({ sessions: list });
      },
      handleErr(OperationType.LIST, sessPath)
    )
  );

  return () => {
    unsubs.forEach((fn) => fn());
  };
}

function stableTeacherSig(t: TeacherInputSheetConfig): string {
  return JSON.stringify([
    t.id,
    t.teacherName,
    t.sheetUrl,
    t.sheetName ?? '',
    t.detectedDocTitle ?? '',
    t.recordCount ?? 0,
    t.lastSyncedAt ?? '',
  ]);
}

function stableReportSig(r: TargetReportConfig): string {
  return JSON.stringify([
    r.id,
    r.code,
    r.label,
    r.sheetUrl,
    r.detectedDocTitle ?? '',
    r.detectedSheetName ?? '',
    r.layout,
    r.columns,
    r.classPrefixes,
    r.availableWeeks ?? [],
  ]);
}

function stableClassProfileSig(p: ClassSemesterProfile): string {
  return JSON.stringify([
    p.id,
    p.className,
    p.teacherName,
    p.material,
    p.targetReportId ?? '',
  ]);
}

function stableSessionSig(s: StationSessionRecord): string {
  return JSON.stringify([
    s.id,
    s.sourceSheetId,
    s.sourceSheetUrl,
    s.teacherName,
    s.className,
    s.date,
    s.weekNumber ?? 0,
    s.sourceTabName ?? '',
    s.targetReportId,
    s.origMaterial,
    s.origTeachingNotes,
    s.origHomework,
    s.origComment,
    s.origNotes,
    s.aiMaterial,
    s.aiTeachingNotes,
    s.aiHomework,
    s.aiComment,
    s.aiNotes,
    s.finalMaterial,
    s.finalTeachingNotes,
    s.finalHomework,
    s.finalComment,
    s.finalNotes,
    s.isAbsent,
    s.needsReview,
    s.reviewNote,
    s.status,
  ]);
}

/**
 * Diff-only cloud sync: writes ONLY documents whose content actually changed compared to lastSyncedState.
 * Skips no-op writes to minimize Firestore quota usage.
 */
export async function syncStateDiffToCloud(
  uid: string,
  displayName: string,
  prev: StationState,
  next: StationState
): Promise<number> {
  let writeCount = 0;

  // 1. Workspace metadata (rosterSheetUrl, classProfileSheetUrl, preferSemesterProfile)
  const wsMetaChanged =
    (prev.rosterSheetUrl ?? '') !== (next.rosterSheetUrl ?? '') ||
    (prev.classProfileSheetUrl ?? '') !== (next.classProfileSheetUrl ?? '') ||
    Boolean(prev.preferSemesterProfile ?? true) !== Boolean(next.preferSemesterProfile ?? true);

  if (wsMetaChanged) {
    const wsPath = `workspaces/${WORKSPACE_ID}`;
    try {
      await updateDoc(doc(db, 'workspaces', WORKSPACE_ID), {
        rosterSheetUrl: clamp(next.rosterSheetUrl ?? '', 500),
        classProfileSheetUrl: clamp(next.classProfileSheetUrl ?? '', 500),
        preferSemesterProfile: next.preferSemesterProfile !== false,
        updatedBy: uid,
        updatedByName: clamp(displayName || 'Thành viên OEA', 100),
        updatedAt: serverTimestamp(),
      });
      writeCount++;
    } catch (err) {
      handleFirestoreError(err, OperationType.UPDATE, wsPath);
    }
  }

  // 2. Teacher Inputs (create / update / delete)
  const prevTiMap = new Map(prev.teacherInputs.map((t) => [t.id, stableTeacherSig(t)]));
  const nextTiIds = new Set(next.teacherInputs.map((t) => t.id));

  for (const t of next.teacherInputs.slice(0, 60)) {
    if (prevTiMap.get(t.id) === stableTeacherSig(t)) continue;
    const docId = sanitizeFirestoreId(t.id, 'gv');
    const path = `workspaces/${WORKSPACE_ID}/teacherInputs/${docId}`;
    try {
      const payload = buildTeacherInputPayload(t, uid, createdAtRegistry.get(regKey('ti', docId)));
      await setDoc(doc(db, 'workspaces', WORKSPACE_ID, 'teacherInputs', docId), payload);
      writeCount++;
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, path);
    }
  }

  for (const oldT of prev.teacherInputs) {
    if (!nextTiIds.has(oldT.id)) {
      const docId = sanitizeFirestoreId(oldT.id, 'gv');
      const path = `workspaces/${WORKSPACE_ID}/teacherInputs/${docId}`;
      try {
        await deleteDoc(doc(db, 'workspaces', WORKSPACE_ID, 'teacherInputs', docId));
        createdAtRegistry.delete(regKey('ti', docId));
        writeCount++;
      } catch (err) {
        handleFirestoreError(err, OperationType.DELETE, path);
      }
    }
  }

  // 3. Target Reports (create / update / delete)
  const prevTrMap = new Map(prev.targetReports.map((r) => [r.id, stableReportSig(r)]));
  const nextTrIds = new Set(next.targetReports.map((r) => r.id));

  for (const r of next.targetReports.slice(0, 30)) {
    if (prevTrMap.get(r.id) === stableReportSig(r)) continue;
    const docId = sanitizeFirestoreId(r.id, 'bc');
    const path = `workspaces/${WORKSPACE_ID}/targetReports/${docId}`;
    try {
      const payload = buildTargetReportPayload(r, uid, createdAtRegistry.get(regKey('tr', docId)));
      await setDoc(doc(db, 'workspaces', WORKSPACE_ID, 'targetReports', docId), payload);
      writeCount++;
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, path);
    }
  }

  for (const oldR of prev.targetReports) {
    if (!nextTrIds.has(oldR.id)) {
      const docId = sanitizeFirestoreId(oldR.id, 'bc');
      const path = `workspaces/${WORKSPACE_ID}/targetReports/${docId}`;
      try {
        await deleteDoc(doc(db, 'workspaces', WORKSPACE_ID, 'targetReports', docId));
        createdAtRegistry.delete(regKey('tr', docId));
        writeCount++;
      } catch (err) {
        handleFirestoreError(err, OperationType.DELETE, path);
      }
    }
  }

  // 4. Class Semester Profiles (create / update / delete in batches of up to 40)
  const prevProfiles = prev.classProfiles || [];
  const nextProfiles = next.classProfiles || [];
  const prevCpMap = new Map(prevProfiles.map((p) => [p.id, stableClassProfileSig(p)]));
  const nextCpIds = new Set(nextProfiles.map((p) => p.id));

  const changedProfiles = nextProfiles
    .slice(0, 200)
    .filter((p) => prevCpMap.get(p.id) !== stableClassProfileSig(p));

  for (let i = 0; i < changedProfiles.length; i += 40) {
    const chunk = changedProfiles.slice(i, i + 40);
    const batch = writeBatch(db);
    for (const p of chunk) {
      const docId = sanitizeFirestoreId(p.id, 'cls');
      const payload = buildClassProfilePayload(p, uid, createdAtRegistry.get(regKey('cp', docId)));
      batch.set(doc(db, 'workspaces', WORKSPACE_ID, 'classProfiles', docId), payload);
    }
    try {
      await batch.commit();
      writeCount += chunk.length;
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, `workspaces/${WORKSPACE_ID}/classProfiles`);
    }
  }

  const deletedProfiles = prevProfiles.filter((p) => !nextCpIds.has(p.id));
  for (let i = 0; i < deletedProfiles.length; i += 40) {
    const chunk = deletedProfiles.slice(i, i + 40);
    const batch = writeBatch(db);
    for (const oldP of chunk) {
      const docId = sanitizeFirestoreId(oldP.id, 'cls');
      batch.delete(doc(db, 'workspaces', WORKSPACE_ID, 'classProfiles', docId));
      createdAtRegistry.delete(regKey('cp', docId));
    }
    try {
      await batch.commit();
      writeCount += chunk.length;
    } catch (err) {
      handleFirestoreError(err, OperationType.DELETE, `workspaces/${WORKSPACE_ID}/classProfiles`);
    }
  }

  // 5. Sessions (create / update / delete in batches of up to 40)
  const prevSessMap = new Map(prev.sessions.map((s) => [s.id, stableSessionSig(s)]));
  const nextSessIds = new Set(next.sessions.map((s) => s.id));
  const changedSessions = next.sessions
    .slice(0, 300)
    .filter((s) => prevSessMap.get(s.id) !== stableSessionSig(s));

  for (let i = 0; i < changedSessions.length; i += 40) {
    const chunk = changedSessions.slice(i, i + 40);
    const batch = writeBatch(db);
    for (const s of chunk) {
      const docId = sanitizeFirestoreId(s.id, 'sess');
      const payload = buildSessionPayload(s, uid, createdAtRegistry.get(regKey('sess', docId)));
      batch.set(doc(db, 'workspaces', WORKSPACE_ID, 'sessions', docId), payload);
    }
    try {
      await batch.commit();
      writeCount += chunk.length;
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, `workspaces/${WORKSPACE_ID}/sessions`);
    }
  }

  const deletedSessions = prev.sessions.filter((s) => !nextSessIds.has(s.id));
  for (let i = 0; i < deletedSessions.length; i += 40) {
    const chunk = deletedSessions.slice(i, i + 40);
    const batch = writeBatch(db);
    for (const oldS of chunk) {
      const docId = sanitizeFirestoreId(oldS.id, 'sess');
      batch.delete(doc(db, 'workspaces', WORKSPACE_ID, 'sessions', docId));
      createdAtRegistry.delete(regKey('sess', docId));
    }
    try {
      await batch.commit();
      writeCount += chunk.length;
    } catch (err) {
      handleFirestoreError(err, OperationType.DELETE, `workspaces/${WORKSPACE_ID}/sessions`);
    }
  }

  return writeCount;
}
