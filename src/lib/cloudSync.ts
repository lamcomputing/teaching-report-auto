import {
  collection,
  doc,
  getDoc,
  getDocs,
  limit,
  query,
  runTransaction,
  serverTimestamp,
  Timestamp,
  where,
} from 'firebase/firestore';
import type { User } from 'firebase/auth';
import { db } from '../firebase';
import type { StationState } from '../types/station';
import type { EncryptedConfig, SharedConfig } from './sharedConfig';

const WORKSPACE_ID = 'oea_main';
/** Keep in step with isAdmin() in firestore.rules, which is what actually enforces it. */
const OWNER_EMAIL = 'hieult.oeavietnam@gmail.com';

/** Matches the id rule in firestore.rules (`^[a-zA-Z0-9_\-]+$`, max 128). */
export function sanitizeFirestoreId(raw: string, fallbackPrefix = 'doc'): string {
  const cleaned = raw
    .trim()
    .replace(/[^a-zA-Z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 120);
  return cleaned || `${fallbackPrefix}_${Date.now()}`;
}

export async function checkIsAdmin(user: User): Promise<boolean> {
  if (user.emailVerified && user.email === OWNER_EMAIL) return true;
  try {
    return (await getDoc(doc(db, 'admins', user.uid))).exists();
  } catch {
    return false;
  }
}

export interface PublishedConfig {
  encrypted: EncryptedConfig;
  /** Changes on every publish; used to skip re-applying and to detect concurrent edits. */
  version: number;
}

const publishedRef = () => doc(db, 'publicConfigs', WORKSPACE_ID);

function toVersion(value: unknown): number {
  return value instanceof Timestamp ? value.toMillis() : 0;
}

export async function fetchPublishedConfig(): Promise<PublishedConfig | null> {
  const snap = await getDoc(publishedRef());
  if (!snap.exists()) return null;
  const d = snap.data();
  return {
    encrypted: { salt: String(d.salt), iv: String(d.iv), data: String(d.data) },
    version: toVersion(d.updatedAt),
  };
}

export class ConfigConflictError extends Error {
  constructor() {
    super('Cấu hình chung vừa được người khác thay đổi.');
    this.name = 'ConfigConflictError';
  }
}

/** `expectedVersion`: the version this browser last loaded, or null to overwrite whatever is there. */
export async function publishConfig(
  encrypted: EncryptedConfig,
  uid: string,
  expectedVersion: number | null
): Promise<number> {
  await runTransaction(db, async (tx) => {
    const snap = await tx.get(publishedRef());
    if (expectedVersion !== null && snap.exists() && toVersion(snap.data().updatedAt) !== expectedVersion) {
      throw new ConfigConflictError();
    }
    tx.set(publishedRef(), { ...encrypted, updatedBy: uid, updatedAt: serverTimestamp() });
  });
  return toVersion((await getDoc(publishedRef())).data()?.updatedAt);
}

/** Configuration saved by the previous, login-only version of the app. Admins only. */
export async function loadLegacyConfig(): Promise<Partial<SharedConfig> | null> {
  const ws = await getDoc(doc(db, 'workspaces', WORKSPACE_ID));
  if (!ws.exists()) return null;
  const list = async (name: string, max: number) =>
    (
      await getDocs(
        query(
          collection(db, 'workspaces', WORKSPACE_ID, name),
          where('workspaceId', '==', WORKSPACE_ID),
          limit(max)
        )
      )
    ).docs
      .map((d) => ({ ...d.data(), id: d.id }) as Record<string, unknown> & { id: string })
      .sort((a, b) => a.id.localeCompare(b.id));
  const [teachers, reports, profiles] = await Promise.all([
    list('teacherInputs', 60),
    list('targetReports', 30),
    list('classProfiles', 200),
  ]);
  const w = ws.data();
  const str = (v: unknown) => (typeof v === 'string' ? v : '');
  return {
    rosterSheetUrl: str(w.rosterSheetUrl),
    classProfileSheetUrl: str(w.classProfileSheetUrl),
    preferSemesterProfile: w.preferSemesterProfile !== false,
    teacherInputs: teachers.map((t) => ({
      id: t.id,
      code: t.id.toUpperCase(),
      teacherName: str(t.teacherName),
      sheetUrl: str(t.sheetUrl),
      sheetName: str(t.sheetName),
      detectedDocTitle: str(t.detectedDocTitle),
    })),
    targetReports: reports.map((r) => ({
      id: r.id,
      code: str(r.code),
      label: str(r.label),
      sheetUrl: str(r.sheetUrl),
      detectedDocTitle: str(r.detectedDocTitle),
      detectedSheetName: str(r.detectedSheetName),
      layout: r.layout === 'horizontal' ? 'horizontal' : 'vertical',
      columns: Array.isArray(r.columns) ? r.columns : [],
      classPrefixes: Array.isArray(r.classPrefixes) ? r.classPrefixes.map(String) : [],
      availableWeeks: Array.isArray(r.availableWeeks) ? r.availableWeeks.map(Number) : undefined,
      classPatternNote: '',
      horizontalHeaderLabel: 'Lớp/Ngày học',
      horizontalRows: [],
      detectedFromLink: Boolean(r.sheetUrl),
    })) as StationState['targetReports'],
    classProfiles: profiles.map((p) => ({
      id: p.id,
      className: str(p.className),
      teacherName: str(p.teacherName),
      material: str(p.material),
      targetReportId: str(p.targetReportId),
    })),
  };
}
