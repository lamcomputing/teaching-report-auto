import { AppPersistedState } from '../types';
import { createInitialAppState } from '../data/defaults';
import { buildSampleWeeklySources } from '../data/samples';

const STORAGE_KEY = 'oea_baogiang_state_v1';

export function loadPersistedState(): AppPersistedState {
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (!raw) {
      const initial = createInitialAppState();
      // Pre-load deterministic sample Tuần 17 reports so the app opens populated and ready to review/test immediately
      const w17 = initial.weekSchedules.find((w) => w.tuanhoc === 17);
      if (w17) {
        initial.uploadedSourcesByWeek[17] = buildSampleWeeklySources(17, w17.ngayThu2);
      }
      return initial;
    }
    const parsed = JSON.parse(raw) as Partial<AppPersistedState>;
    const fallback = createInitialAppState();
    return {
      ...fallback,
      ...parsed,
      teachers: Array.isArray(parsed.teachers) && parsed.teachers.length > 0 ? parsed.teachers : fallback.teachers,
      tkb: Array.isArray(parsed.tkb) && parsed.tkb.length > 0 ? parsed.tkb : fallback.tkb,
      classMappings:
        Array.isArray(parsed.classMappings) && parsed.classMappings.length > 0
          ? parsed.classMappings
          : fallback.classMappings,
      ignoredClasses: Array.isArray(parsed.ignoredClasses) ? parsed.ignoredClasses : fallback.ignoredClasses,
      weekSchedules:
        Array.isArray(parsed.weekSchedules) && parsed.weekSchedules.length > 0
          ? parsed.weekSchedules
          : fallback.weekSchedules,
      reportSources:
        Array.isArray(parsed.reportSources) && parsed.reportSources.length > 0
          ? parsed.reportSources
          : fallback.reportSources,
      milestones:
        Array.isArray(parsed.milestones) && parsed.milestones.length > 0 ? parsed.milestones : fallback.milestones,
      overridesByWeek: parsed.overridesByWeek ?? {},
      uploadedSourcesByWeek: parsed.uploadedSourcesByWeek ?? {},
      snapshots: Array.isArray(parsed.snapshots) ? parsed.snapshots : [],
    };
  } catch {
    const initial = createInitialAppState();
    const w17 = initial.weekSchedules.find((w) => w.tuanhoc === 17);
    if (w17) {
      initial.uploadedSourcesByWeek[17] = buildSampleWeeklySources(17, w17.ngayThu2);
    }
    return initial;
  }
}

export function savePersistedState(state: AppPersistedState): void {
  try {
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  } catch {
    // Ignore storage quota errors gracefully
  }
}

export function clearPersistedState(): AppPersistedState {
  window.localStorage.removeItem(STORAGE_KEY);
  const fresh = createInitialAppState();
  const w17 = fresh.weekSchedules.find((w) => w.tuanhoc === 17);
  if (w17) {
    fresh.uploadedSourcesByWeek[17] = buildSampleWeeklySources(17, w17.ngayThu2);
  }
  return fresh;
}
