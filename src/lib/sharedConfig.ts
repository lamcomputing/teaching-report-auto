import type { StationState } from '../types/station';
import { ensureReviewHelperColumns, rerouteSessionsToTargetReports } from './stationEngine';

/**
 * The shared configuration is encrypted in the admin's browser with the team access code and
 * stored in a document anyone can read. Without the code it cannot be opened, so users need
 * no Google account and the sheet links and student names are not exposed.
 */
export const MIN_ACCESS_CODE_LENGTH = 10;
const PBKDF2_ITERATIONS = 600_000;
/** Firestore documents are capped at 1 MiB */
const MAX_ENCRYPTED_CHARS = 900_000;

export interface EncryptedConfig {
  salt: string;
  iv: string;
  data: string;
}

export type SharedConfig = Pick<
  StationState,
  | 'rosterSheetUrl'
  | 'classProfileSheetUrl'
  | 'preferSemesterProfile'
  | 'teacherInputs'
  | 'targetReports'
  | 'classProfiles'
  | 'roster'
  | 'translationRules'
  | 'teacherTitles'
>;

/** Shared fields only: sync times, row counts and errors belong to each browser. */
export function pickSharedConfig(state: StationState): SharedConfig {
  return {
    rosterSheetUrl: state.rosterSheetUrl,
    classProfileSheetUrl: state.classProfileSheetUrl ?? '',
    preferSemesterProfile: state.preferSemesterProfile !== false,
    teacherInputs: state.teacherInputs.map((t) => ({
      id: t.id,
      code: t.code,
      teacherName: t.teacherName,
      sheetUrl: t.sheetUrl,
      sheetName: t.sheetName,
      detectedDocTitle: t.detectedDocTitle ?? '',
    })),
    targetReports: state.targetReports,
    classProfiles: state.classProfiles,
    roster: state.roster,
    translationRules: state.translationRules ?? [],
    teacherTitles: state.teacherTitles ?? {},
  };
}

export function applySharedConfig(prev: StationState, config: Partial<SharedConfig>): StationState {
  const localById = new Map(prev.teacherInputs.map((t) => [t.id, t]));
  const targetReports = (config.targetReports ?? prev.targetReports).map((r) => ({
    ...r,
    columns: ensureReviewHelperColumns(r.columns),
  }));
  return {
    ...prev,
    ...config,
    teacherInputs: (config.teacherInputs ?? prev.teacherInputs).map((t) => {
      const local = localById.get(t.id);
      return local && local.sheetUrl === t.sheetUrl ? { ...local, ...t } : t;
    }),
    targetReports,
    sessions: rerouteSessionsToTargetReports(prev.sessions, targetReports),
  };
}

function toBase64(bytes: Uint8Array): string {
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  }
  return btoa(bin);
}

function fromBase64(text: string): Uint8Array<ArrayBuffer> {
  const bin = atob(text);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

async function deriveKey(code: string, salt: Uint8Array<ArrayBuffer>): Promise<CryptoKey> {
  const base = await crypto.subtle.importKey(
    'raw',
    new TextEncoder().encode(code.trim().normalize('NFC')),
    'PBKDF2',
    false,
    ['deriveKey']
  );
  return crypto.subtle.deriveKey(
    { name: 'PBKDF2', hash: 'SHA-256', salt, iterations: PBKDF2_ITERATIONS },
    base,
    { name: 'AES-GCM', length: 256 },
    false,
    ['encrypt', 'decrypt']
  );
}

export async function encryptConfig(config: SharedConfig, code: string): Promise<EncryptedConfig> {
  if (code.trim().length < MIN_ACCESS_CODE_LENGTH) {
    throw new Error(`Mã truy cập cần ít nhất ${MIN_ACCESS_CODE_LENGTH} ký tự.`);
  }
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const cipher = await crypto.subtle.encrypt(
    { name: 'AES-GCM', iv },
    await deriveKey(code, salt),
    new TextEncoder().encode(JSON.stringify(config))
  );
  const data = toBase64(new Uint8Array(cipher));
  if (data.length > MAX_ENCRYPTED_CHARS) {
    throw new Error('Cấu hình quá lớn để lưu chung. Hãy rút gọn danh sách học sinh.');
  }
  return { salt: toBase64(salt), iv: toBase64(iv), data };
}

/** Returns null when the access code is wrong. */
export async function decryptConfig(
  encrypted: EncryptedConfig,
  code: string
): Promise<SharedConfig | null> {
  const key = await deriveKey(code, fromBase64(encrypted.salt));
  let plain: ArrayBuffer;
  try {
    plain = await crypto.subtle.decrypt(
      { name: 'AES-GCM', iv: fromBase64(encrypted.iv) },
      key,
      fromBase64(encrypted.data)
    );
  } catch {
    return null;
  }
  return JSON.parse(new TextDecoder().decode(plain)) as SharedConfig;
}
