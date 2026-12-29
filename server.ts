import 'dotenv/config';
import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import { GoogleGenAI } from '@google/genai';
import * as XLSX from 'xlsx';
import {
  detectReportLayout,
  extractClassesFromMatrix,
  isClassTabName,
  parseWeeklyReportMatrix,
  sheetToMatrixWithMerges,
} from './src/lib/parsers.ts';
import {
  ABSENCE_REGEX,
  cleanTextForSharePoint,
  detectWeekTabName,
  extractWeekNumberFromTabName,
  parseDateSortKey,
  removeDiacritics,
} from './src/lib/normalizers.ts';
import { normalizeStudentPronounsVi } from './src/lib/stationEngine.ts';
import { tryTranslateLocally } from './src/lib/localTranslator.ts';
import type { TranslationRule } from './src/types/station.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT) || 3000;
const MAX_SHEET_BYTES = 15 * 1024 * 1024; // 15 MB safety cap
const MAX_TRANSLATE_BATCH = 120;
const MAX_TM_CACHE_SIZE = 2500;

// Layer 2: In-memory Translation Memory (TM) LRU cache to eliminate redundant Gemini calls on repeated phrases
const translationMemoryCache = new Map<string, string>();

function tmCacheGet(key: string): string | undefined {
  const hit = translationMemoryCache.get(key);
  if (hit !== undefined) {
    // Refresh LRU order
    translationMemoryCache.delete(key);
    translationMemoryCache.set(key, hit);
  }
  return hit;
}

function tmCacheSet(key: string, value: string): void {
  if (!key || !value) return;
  if (translationMemoryCache.has(key)) {
    translationMemoryCache.delete(key);
  } else if (translationMemoryCache.size >= MAX_TM_CACHE_SIZE) {
    const oldest = translationMemoryCache.keys().next().value;
    if (oldest !== undefined) translationMemoryCache.delete(oldest);
  }
  translationMemoryCache.set(key, value);
}

function buildTmKey(engine: string, field: string, text: string): string {
  return `${engine}|${field}|${text.trim().replace(/\s+/g, ' ').toLowerCase()}`;
}

/** One failed chunk (rate limit, malformed JSON) must not discard the others: retry it once, then skip it. */
async function runTranslateChunks<T>(
  chunks: T[],
  run: (chunk: T) => Promise<Array<Record<string, unknown>>>,
  onError: (err: unknown) => void
): Promise<Array<Array<Record<string, unknown>>>> {
  return Promise.all(
    chunks.map(async (chunk) => {
      try {
        return await run(chunk);
      } catch {
        await new Promise((resolve) => setTimeout(resolve, 1500));
        try {
          return await run(chunk);
        } catch (err) {
          console.error('Translate chunk failed:', describeGeminiError(err));
          onError(err);
          return [];
        }
      }
    })
  );
}

/** Turns a Gemini error into a short reason the user can act on. */
function describeGeminiError(err: unknown): string {
  // The SDK keeps Google's explanation in `body`; `message` only has the status code
  const body = String((err as { body?: unknown } | null)?.body ?? '');
  const googleMessage = body.match(/"message"\s*:\s*"([^"]+)"/)?.[1];
  const raw = googleMessage ?? (err instanceof Error ? err.message : String(err));
  const status = Number((err as { status?: unknown } | null)?.status) || 0;
  if (/api[ _]?key/i.test(raw)) {
    return 'Khóa Gemini không hợp lệ hoặc đã hết hạn. Hãy kiểm tra GEMINI_API_KEY trong Secrets.';
  }
  if (status === 429 || /RESOURCE_EXHAUSTED|quota|rate limit/i.test(raw)) {
    return 'Khóa Gemini đã hết lượt dùng hoặc gọi quá nhanh. Hãy đợi rồi thử lại, hoặc kiểm tra hạn mức trong AI Studio.';
  }
  if (status === 401 || status === 403) {
    return 'Khóa Gemini không có quyền gọi mô hình dịch. Hãy kiểm tra GEMINI_API_KEY trong Secrets.';
  }
  return `Gemini báo lỗi${status ? ` ${status}` : ''}: ${raw.slice(0, 200)}`;
}

function getGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY?.trim();
  if (!apiKey || apiKey === 'MY_GEMINI_API_KEY') {
    throw new Error('GEMINI_API_KEY_MISSING');
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
  });
}

/**
 * Strictly extract a Google Sheets document ID from a docs.google.com URL or raw ID.
 * Prevents SSRF by never fetching arbitrary user-supplied hosts or paths.
 */
function extractSafeGoogleSheetId(input: unknown): string | null {
  if (typeof input !== 'string') return null;
  const trimmed = input.trim();
  if (!trimmed || trimmed.length > 500) return null;

  if (trimmed.startsWith('http://') || trimmed.startsWith('https://')) {
    try {
      const parsed = new URL(trimmed);
      if (parsed.protocol !== 'https:' || parsed.hostname !== 'docs.google.com') {
        return null;
      }
      const match = parsed.pathname.match(/^\/spreadsheets\/d\/([a-zA-Z0-9_-]{15,80})(?:\/|$)/);
      return match ? match[1] : null;
    } catch {
      return null;
    }
  }

  if (/^[a-zA-Z0-9_-]{15,80}$/.test(trimmed)) {
    return trimmed;
  }
  return null;
}

function parseFilenameFromContentDisposition(headerVal: string | null): string {
  if (!headerVal) return '';
  // Prefer RFC 5987 UTF-8 filename*=UTF-8''...
  const starMatch = headerVal.match(/filename\*\s*=\s*(?:UTF-8''|utf-8'')([^;]+)/i);
  if (starMatch?.[1]) {
    try {
      return decodeURIComponent(starMatch[1].trim().replace(/^["']|["']$/g, '')).replace(/\.(xlsx|xls|csv)$/i, '').trim();
    } catch {
      // fall through
    }
  }
  const plainMatch = headerVal.match(/filename\s*=\s*"([^"]+)"|filename\s*=\s*([^;]+)/i);
  const raw = (plainMatch?.[1] || plainMatch?.[2] || '').trim();
  return raw.replace(/\.(xlsx|xls|csv)$/i, '').trim();
}

function decodeHtmlEntities(str: string): string {
  return str
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&#x27;/g, "'")
    .replace(/&nbsp;/g, ' ');
}

async function fetchGoogleSheetHtmlTitle(sheetId: string): Promise<string> {
  try {
    const htmlUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/edit`;
    const resp = await fetchBoundedBuffer(htmlUrl, 10000);
    if (!resp.ok) return '';
    // Read only first 32KB to find <title>
    const snippet = new TextDecoder('utf-8').decode(resp.buffer.slice(0, 32768));
    const match = snippet.match(/<title[^>]*>([^<]+)<\/title>/i);
    if (!match?.[1]) return '';
    return decodeHtmlEntities(match[1])
      .replace(/\s*[-–—]\s*Google\s*(Sheets|Trang tính|Spreadsheets).*$/i, '')
      .trim();
  } catch {
    return '';
  }
}

async function fetchBoundedBuffer(
  url: string,
  timeoutMs = 15000
): Promise<{ ok: boolean; status: number; buffer: ArrayBuffer; contentType: string; contentDisposition: string | null }> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const res = await fetch(url, {
      method: 'GET',
      redirect: 'follow',
      signal: controller.signal,
      headers: {
        'User-Agent': 'OEA-BaoGiang-SheetReader/1.0',
      },
    });
    const contentLength = Number(res.headers.get('content-length') || 0);
    if (contentLength > MAX_SHEET_BYTES) {
      throw new Error('File vượt quá giới hạn 15MB.');
    }
    const buffer = await res.arrayBuffer();
    if (buffer.byteLength > MAX_SHEET_BYTES) {
      throw new Error('File vượt quá giới hạn 15MB.');
    }
    return {
      ok: res.ok,
      status: res.status,
      buffer,
      contentType: res.headers.get('content-type') || '',
      contentDisposition: res.headers.get('content-disposition'),
    };
  } finally {
    clearTimeout(timer);
  }
}

interface TranslateItemInput {
  id: string;
  className: string;
  date: string;
  teacherName: string;
  material: string;
  teachingNotes: string;
  homework: string;
  comment: string;
  notes?: string;
  students?: Array<{ fullName: string; aliases: string[] }>;
  targetFormatHint?: string;
}

function clampString(val: unknown, maxLen = 2000): string {
  if (typeof val !== 'string') return '';
  return val.trim().slice(0, maxLen);
}

async function startServer() {
  const app = express();
  app.use(express.json({ limit: '2mb' }));

  /**
   * POST /api/fetch-sheet
   * Server-side proxy to read a public Google Sheet (XLSX export with gviz CSV fallback).
   * Extracts real spreadsheet document title, sheet tab names, layout, headers, and records.
   */
  app.post('/api/fetch-sheet', async (req, res) => {
    try {
      const { urlOrId, weekNumber, sheetName, mode } = req.body ?? {};
      const sheetId = extractSafeGoogleSheetId(urlOrId);
      if (!sheetId) {
        res.status(400).json({
          error: 'Link hoặc ID Google Sheets không hợp lệ. Chỉ chấp nhận đường dẫn https://docs.google.com/spreadsheets/d/...',
        });
        return;
      }

      const requestedWeek =
        typeof weekNumber === 'number' && Number.isFinite(weekNumber) && weekNumber >= 1 && weekNumber <= 60
          ? Math.floor(weekNumber)
          : null;
      const forcedSheet = typeof sheetName === 'string' ? sheetName.trim().slice(0, 120) : undefined;

      // Fast metadata-only title detection (used on link paste)
      if (mode === 'meta') {
        const htmlTitle = await fetchGoogleSheetHtmlTitle(sheetId);
        res.json({
          sheetId,
          spreadsheetTitle: htmlTitle,
        });
        return;
      }

      // Attempt 1: XLSX export (preserves all tabs + merged cells + Content-Disposition filename)
      const xlsxUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/export?format=xlsx`;
      let wb: XLSX.WorkBook | null = null;
      let usedCsvFallback = false;
      let spreadsheetTitle = '';

      try {
        const resp = await fetchBoundedBuffer(xlsxUrl);
        if (resp.ok && !resp.contentType.includes('text/html')) {
          spreadsheetTitle = parseFilenameFromContentDisposition(resp.contentDisposition);
          wb = XLSX.read(new Uint8Array(resp.buffer), { type: 'array', cellDates: true });
        }
      } catch {
        // Fall through to CSV attempt
      }

      // Attempt 2: gviz CSV fallback
      if (!wb) {
        const sheetParam = forcedSheet ? `&sheet=${encodeURIComponent(forcedSheet)}` : '';
        const csvUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq?tqx=out:csv${sheetParam}`;
        const resp = await fetchBoundedBuffer(csvUrl);
        if (!resp.ok || resp.contentType.includes('text/html')) {
          res.status(403).json({
            error:
              'Không đọc được Google Sheet này. Hãy đảm bảo file đã bật quyền "Bất kỳ ai có đường liên kết đều xem được" (Viewer).',
          });
          return;
        }
        if (!spreadsheetTitle) {
          spreadsheetTitle = parseFilenameFromContentDisposition(resp.contentDisposition);
        }
        const csvText = new TextDecoder('utf-8').decode(resp.buffer);
        wb = XLSX.read(csvText, { type: 'string' });
        usedCsvFallback = true;
      }

      if (!spreadsheetTitle || /^export$/i.test(spreadsheetTitle)) {
        const htmlTitle = await fetchGoogleSheetHtmlTitle(sheetId);
        if (htmlTitle) spreadsheetTitle = htmlTitle;
      }

      const sheetNames = wb.SheetNames;

      if (mode === 'roster' || mode === 'classProfiles') {
        const targetSheet =
          forcedSheet && sheetNames.includes(forcedSheet) ? forcedSheet : sheetNames[0] ?? '';
        const ws = targetSheet ? wb.Sheets[targetSheet] : undefined;
        const matrix = ws ? sheetToMatrixWithMerges(ws) : [];
        const rows = matrix
          .slice(0, 2500)
          .map((r) => r.map((c) => cleanTextForSharePoint(c)));
        res.json({
          sheetId,
          spreadsheetTitle,
          sheetNames,
          selectedSheet: targetSheet,
          usedCsvFallback,
          rows,
        });
        return;
      }

      // Smart weekly / multi-class tab selection:
      // 1. Explicit forcedSheet if chosen by user
      // 2. Explicit requestedWeek (matches Tuần N, Tuân N, Week N, Wk N, W N, T N)
      // 3. Multi-class-tab teacher workbook (e.g. tabs named "6A1", "6A2", "7A1", "A1" with no week tabs) -> read ALL class tabs!
      // 4. Auto mode (default): inspect weekly tabs from highest week # down (or newest dates) and pick the latest populated tab!
      let selectedSheet = '';
      let matchedByRegex = false;
      let selectedMatrix: unknown[][] = [];
      let selectedParsed: ReturnType<typeof parseWeeklyReportMatrix> = {
        layout: 'unknown',
        records: [],
      };
      let pulledClassTabs: string[] = [];

      const evaluateTab = (tabName: string) => {
        const ws = wb!.Sheets[tabName];
        if (!ws) return null;
        const matrix = sheetToMatrixWithMerges(ws);
        const parsed = parseWeeklyReportMatrix(matrix, 'GSHEET', tabName);
        const maxDateKey = parsed.records.reduce((acc, rec) => {
          const k = parseDateSortKey(rec.ngayHoc);
          return k < 99999999 && k > acc ? k : acc;
        }, 0);
        return { tabName, matrix, parsed, maxDateKey, weekNum: extractWeekNumberFromTabName(tabName) };
      };

      if (forcedSheet && sheetNames.includes(forcedSheet)) {
        const resTab = evaluateTab(forcedSheet);
        if (resTab) {
          selectedSheet = resTab.tabName;
          selectedMatrix = resTab.matrix;
          selectedParsed = resTab.parsed;
        }
      } else if (requestedWeek !== null) {
        const regexMatch = detectWeekTabName(sheetNames, requestedWeek);
        if (regexMatch) {
          const resTab = evaluateTab(regexMatch);
          if (resTab) {
            selectedSheet = resTab.tabName;
            selectedMatrix = resTab.matrix;
            selectedParsed = resTab.parsed;
            matchedByRegex = true;
          }
        } else if (
          mode !== 'template' &&
          sheetNames.some((n) => extractWeekNumberFromTabName(n) !== null)
        ) {
          // Never substitute another week's data for the week that was asked for
          res.status(404).json({ error: `File này chưa có tab Tuần ${requestedWeek}.` });
          return;
        }
      }

      // Check if this is a multi-class-tab teacher workbook (mode === 'records', >= 2 class-named tabs, no week tabs)
      if (!selectedSheet && mode !== 'template' && sheetNames.length >= 2) {
        const hasWeekTabs = sheetNames.some((n) => extractWeekNumberFromTabName(n) !== null);
        const classTabNames = sheetNames.filter((n) => isClassTabName(n));
        if (!hasWeekTabs && classTabNames.length >= 2) {
          const combinedRecords: ReturnType<typeof parseWeeklyReportMatrix>['records'] = [];
          let firstValidTab: ReturnType<typeof evaluateTab> | null = null;
          for (const tabName of classTabNames.slice(0, 35)) {
            const ev = evaluateTab(tabName);
            if (!ev || ev.parsed.records.length === 0) continue;
            if (!firstValidTab) firstValidTab = ev;
            combinedRecords.push(...ev.parsed.records);
            pulledClassTabs.push(tabName);
          }
          if (firstValidTab && combinedRecords.length > 0) {
            selectedSheet =
              pulledClassTabs.length <= 4
                ? pulledClassTabs.join(', ')
                : `${pulledClassTabs.length} tab lớp (${pulledClassTabs.slice(0, 3).join(', ')}…)`;
            selectedMatrix = firstValidTab.matrix;
            selectedParsed = {
              layout: firstValidTab.parsed.layout,
              records: combinedRecords,
              detectedColumns: firstValidTab.parsed.detectedColumns,
            };
          }
        }
      }

      // Auto-select latest populated tab when no specific sheet/week matched
      if (!selectedSheet && sheetNames.length > 0) {
        const weekTabs = sheetNames
          .map((name, idx) => ({ name, idx, wk: extractWeekNumberFromTabName(name) }))
          .filter((x) => x.wk !== null)
          .sort((a, b) => (b.wk! - a.wk!) || (b.idx - a.idx));

        const otherTabs = sheetNames
          .map((name, idx) => ({ name, idx, wk: extractWeekNumberFromTabName(name) }))
          .filter((x) => x.wk === null)
          .reverse();

        const orderedCandidates = [...weekTabs, ...otherTabs].slice(0, 18);
        let bestPopulated: ReturnType<typeof evaluateTab> | null = null;
        let bestLayoutOnly: ReturnType<typeof evaluateTab> | null = null;

        for (const cand of orderedCandidates) {
          const ev = evaluateTab(cand.name);
          if (!ev) continue;
          if (!bestLayoutOnly && ev.parsed.layout !== 'unknown') {
            bestLayoutOnly = ev;
          }
          if (ev.parsed.records.length > 0) {
            if (
              !bestPopulated ||
              ev.maxDateKey > bestPopulated.maxDateKey ||
              (ev.maxDateKey === bestPopulated.maxDateKey &&
                (ev.weekNum ?? -1) > (bestPopulated.weekNum ?? -1))
            ) {
              bestPopulated = ev;
            }
          }
        }

        const chosen = bestPopulated ?? bestLayoutOnly ?? evaluateTab(sheetNames[0]);
        if (chosen) {
          selectedSheet = chosen.tabName;
          selectedMatrix = chosen.matrix;
          selectedParsed = chosen.parsed;
          matchedByRegex = chosen.weekNum !== null;
        }
      }

      const matrix = selectedMatrix;
      const layoutInfo = detectReportLayout(matrix, pulledClassTabs[0] || selectedSheet);
      let detectedHeaders: string[] = [];
      let horizontalRowLabels: string[] = [];

      if (layoutInfo.layout === 'vertical' && layoutInfo.headerRowIndex >= 0) {
        const span = selectedParsed.detectedColumns?.headerRowSpan ?? 1;
        const r1 = matrix[layoutInfo.headerRowIndex] ?? [];
        const r2 = span === 2 ? matrix[layoutInfo.headerRowIndex + 1] ?? [] : [];
        const maxLen = Math.max(r1.length, r2.length);
        for (let c = 0; c < maxLen; c++) {
          const a = cleanTextForSharePoint(r1[c]);
          const b = cleanTextForSharePoint(r2[c]);
          const label = a && b && a.toLowerCase() !== b.toLowerCase() ? `${a} / ${b}` : a || b;
          if (label) detectedHeaders.push(label);
        }
      } else if (layoutInfo.layout === 'horizontal' && layoutInfo.headerRowIndex >= 0) {
        const headerRow = matrix[layoutInfo.headerRowIndex] ?? [];
        const labelColIdx = headerRow.findIndex((cell) => {
          const t = cleanTextForSharePoint(cell).toLowerCase().replace(/\s+/g, '');
          return t.includes('lop/ngay') || t.includes('lớp/ngày') || t.includes('class/date');
        });
        const colIdx = labelColIdx >= 0 ? labelColIdx : 0;
        detectedHeaders = [cleanTextForSharePoint(headerRow[colIdx]) || 'Lớp/Ngày học'];
        for (let r = layoutInfo.headerRowIndex + 1; r < Math.min(matrix.length, layoutInfo.headerRowIndex + 10); r++) {
          const lbl = cleanTextForSharePoint(matrix[r]?.[colIdx]);
          if (!lbl) continue;
          if (lbl.toLowerCase().replace(/\s+/g, '').includes('lớp/ngày')) break;
          horizontalRowLabels.push(lbl);
        }
      }

      // Extract all unique week numbers present across the workbook's tab names (sorted descending)
      const availableWeeks = Array.from(
        new Set(
          sheetNames
            .map((name) => extractWeekNumberFromTabName(name))
            .filter((n): n is number => n !== null)
        )
      ).sort((a, b) => b - a);

      // For template inspection, collect all real class names from the selected tab, recent tabs, and class-named tabs
      let detectedClasses: string[] = [];
      if (mode === 'template') {
        const classSet = new Set<string>(extractClassesFromMatrix(matrix, selectedSheet));
        // Directly capture any tabs named after classes (e.g. "1E1", "TA1", "9OEA_1")
        for (const tabName of sheetNames) {
          if (isClassTabName(tabName)) {
            for (const cls of extractClassesFromMatrix([], tabName)) {
              classSet.add(cls);
            }
          }
        }
        const recentTabs = [...sheetNames]
          .filter((n) => n !== selectedSheet)
          .sort((a, b) => (extractWeekNumberFromTabName(b) ?? -1) - (extractWeekNumberFromTabName(a) ?? -1))
          .slice(0, 12);
        for (const tabName of recentTabs) {
          const ws = wb.Sheets[tabName];
          if (!ws) continue;
          const tabMatrix = sheetToMatrixWithMerges(ws);
          for (const cls of extractClassesFromMatrix(tabMatrix, tabName)) {
            classSet.add(cls);
          }
        }
        detectedClasses = Array.from(classSet).sort((a, b) =>
          a.localeCompare(b, undefined, { numeric: true })
        );
      }

      const samplePreviewRows = matrix
        .slice(Math.max(0, layoutInfo.headerRowIndex), Math.max(0, layoutInfo.headerRowIndex) + 6)
        .map((r) => r.slice(0, 10).map((c) => cleanTextForSharePoint(c)));

      const detectedWeekNumber = selectedSheet ? extractWeekNumberFromTabName(selectedSheet) : null;
      const mappedHeaders = selectedParsed.detectedColumns?.mappedHeaders ?? {};

      res.json({
        sheetId,
        spreadsheetTitle,
        sheetNames,
        availableWeeks,
        selectedSheet,
        detectedWeekNumber,
        matchedByRegex,
        usedCsvFallback,
        layout: layoutInfo.layout,
        headerRowIndex: layoutInfo.headerRowIndex,
        detectedHeaders,
        mappedHeaders,
        horizontalRowLabels,
        detectedClasses,
        recordCount: selectedParsed.records.length,
        records: mode === 'template' ? [] : selectedParsed.records,
        samplePreviewRows,
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Lỗi đọc Google Sheets';
      res.status(500).json({ error: msg });
    }
  });

  /**
   * POST /api/translate
   * 3-Layer Hybrid Bulk Translation Pipeline:
   * - Layer 1: Deterministic rule/template engine + custom OEA phrasebook (0 AI calls)
   * - Layer 2: Translation Memory (TM) LRU cache + in-batch deduplication (0 AI calls for repeated phrases)
   * - Layer 3: Gemini selective fallback ONLY for unresolved free-form English fields:
   *     - engine: 'fast' (default: gemini-3.5-flash-lite, chunks of 10 in parallel)
   *     - engine: 'ai' (detailed: gemini-helium with minimal thinking & student roster disambiguation)
   *     - engine: 'local' (100% offline rule + cache only, zero Gemini calls)
   */
  app.post('/api/translate', async (req, res) => {
    try {
      const rawItems = req.body?.items;
      const requestedEngine =
        req.body?.engine === 'ai' ? 'ai' : req.body?.engine === 'local' ? 'local' : 'fast';
      if (!Array.isArray(rawItems) || rawItems.length === 0) {
        res.status(400).json({ error: 'Danh sách dòng cần dịch không được để trống.' });
        return;
      }
      if (rawItems.length > MAX_TRANSLATE_BATCH) {
        res.status(400).json({ error: `Mỗi lượt dịch tối đa ${MAX_TRANSLATE_BATCH} buổi học.` });
        return;
      }

      const customRules: TranslationRule[] = Array.isArray(req.body?.customRules)
        ? req.body.customRules
            .slice(0, 200)
            .map((r: Record<string, unknown>, i: number) => ({
              id: clampString(r?.id, 60) || `rule_${i}`,
              pattern: clampString(r?.pattern, 300),
              replacement: clampString(r?.replacement, 400),
            }))
            .filter((r: TranslationRule) => r.pattern && r.replacement)
        : [];

      const items: TranslateItemInput[] = rawItems.map((raw: Record<string, unknown>, idx: number) => ({
        id: clampString(raw.id, 120) || `item_${idx}`,
        className: clampString(raw.className, 40),
        date: clampString(raw.date, 20),
        teacherName: clampString(raw.teacherName, 80),
        material: clampString(raw.material, 400),
        teachingNotes: clampString(raw.teachingNotes, 2000),
        homework: clampString(raw.homework, 1200),
        comment: clampString(raw.comment, 2000),
        notes: clampString(raw.notes, 800),
        targetFormatHint: clampString(raw.targetFormatHint, 200),
        students: Array.isArray(raw.students)
          ? raw.students.slice(0, 60).map((s: Record<string, unknown>) => ({
              fullName: clampString(s?.fullName, 100),
              aliases: Array.isArray(s?.aliases)
                ? s.aliases.slice(0, 8).map((a) => clampString(a, 60)).filter(Boolean)
                : [],
            }))
          : [],
      }));

      type ResolvedEntry = {
        id: string;
        materialVi: string | null;
        teachingNotesVi: string | null;
        homeworkVi: string | null;
        commentVi: string | null;
        notesVi: string | null;
        matchedStudents: string[];
        ambiguousNames: Array<{ mentioned: string; candidates: string[] }>;
        isAbsent: boolean;
        needsReview: boolean;
        reviewNote: string;
        usedCache: boolean;
        usedAi: boolean;
        failed: boolean;
      };

      const resolvedMap = new Map<string, ResolvedEntry>();
      let failureReason = '';
      const noteFailure = (err: unknown) => {
        failureReason = failureReason || describeGeminiError(err);
      };
      let localCount = 0;
      let cacheCount = 0;
      let aiCount = 0;

      // Layer 1 + Layer 2 (TM Cache) pre-pass
      const itemsNeedingAi: TranslateItemInput[] = [];
      for (const item of items) {
        const local = tryTranslateLocally(item, customRules);
        let materialVi = local.materialVi;
        let teachingNotesVi = local.teachingNotesVi;
        let homeworkVi = local.homeworkVi;
        let commentVi = local.commentVi;
        let notesVi = local.notesVi;
        let usedCache = false;

        // Check Layer 2 TM cache for any unresolved field (skip comment cache if AI roster disambiguation requested with student list)
        const canUseCommentCache =
          requestedEngine !== 'ai' || !item.students || item.students.length === 0;

        if (materialVi === null) {
          const hit = tmCacheGet(buildTmKey('shared', 'material', item.material));
          if (hit !== undefined) {
            materialVi = hit;
            usedCache = true;
          }
        }
        if (teachingNotesVi === null) {
          const hit = tmCacheGet(buildTmKey(requestedEngine, 'teachingNotes', item.teachingNotes));
          if (hit !== undefined) {
            teachingNotesVi = hit;
            usedCache = true;
          }
        }
        if (homeworkVi === null) {
          const hit = tmCacheGet(buildTmKey('shared', 'homework', item.homework));
          if (hit !== undefined) {
            homeworkVi = hit;
            usedCache = true;
          }
        }
        if (commentVi === null && canUseCommentCache) {
          const hit = tmCacheGet(buildTmKey(requestedEngine, 'comment', item.comment));
          if (hit !== undefined) {
            commentVi = hit;
            usedCache = true;
          }
        }
        if (notesVi === null) {
          const hit = tmCacheGet(buildTmKey('shared', 'notes', item.notes ?? ''));
          if (hit !== undefined) {
            notesVi = hit;
            usedCache = true;
          }
        }

        const entry: ResolvedEntry = {
          id: item.id,
          materialVi,
          teachingNotesVi,
          homeworkVi,
          commentVi,
          notesVi,
          matchedStudents: local.matchedStudents,
          ambiguousNames: [],
          isAbsent: local.isAbsent,
          needsReview: local.isAbsent,
          reviewNote: local.isAbsent ? 'Phát hiện buổi nghỉ cả lớp.' : '',
          usedCache,
          usedAi: false,
          failed: false,
        };
        resolvedMap.set(item.id, entry);

        const stillNeedsAi =
          materialVi === null ||
          teachingNotesVi === null ||
          homeworkVi === null ||
          commentVi === null ||
          notesVi === null;

        if (!stillNeedsAi) {
          if (usedCache) cacheCount++;
          else localCount++;
        } else if (requestedEngine === 'local') {
          // Local-only mode: keep unresolved fields as original and flag for manual review
          entry.materialVi = materialVi ?? item.material;
          entry.teachingNotesVi = teachingNotesVi ?? item.teachingNotes;
          entry.homeworkVi = homeworkVi ?? item.homework;
          entry.commentVi = commentVi ?? item.comment;
          entry.notesVi = notesVi ?? (item.notes ?? '');
          entry.needsReview = true;
          entry.reviewNote = entry.reviewNote || 'Chế độ Quy tắc (0 AI): còn câu tự do cần duyệt tay hoặc dịch AI.';
          localCount++;
        } else {
          itemsNeedingAi.push(item);
        }
      }

      // Layer 3: Call Gemini ONLY for unresolved items (and only send unresolved fields + deduplicate identical payloads!)
      const modelUsed =
        requestedEngine === 'local'
          ? 'local-rules'
          : requestedEngine === 'ai'
            ? 'gemini-helium'
            : 'gemini-3.5-flash-lite';

      if (itemsNeedingAi.length > 0 && requestedEngine !== 'local') {
        const ai = getGeminiClient();

        // Deduplicate identical unresolved payloads within this batch (e.g. teacher copy-pasted same lesson/comment across 6 classes)
        const dedupeGroups = new Map<string, { representative: TranslateItemInput; members: TranslateItemInput[] }>();
        for (const item of itemsNeedingAi) {
          const entry = resolvedMap.get(item.id)!;
          const rosterSig =
            requestedEngine === 'ai' && item.students && item.students.length > 0
              ? item.className
              : '';
          const payloadSig = JSON.stringify({
            m: entry.materialVi === null ? item.material : '',
            t: entry.teachingNotesVi === null ? item.teachingNotes : '',
            h: entry.homeworkVi === null ? item.homework : '',
            c: entry.commentVi === null ? item.comment : '',
            n: entry.notesVi === null ? item.notes ?? '' : '',
            r: rosterSig,
          });
          const grp = dedupeGroups.get(payloadSig);
          if (grp) {
            grp.members.push(item);
          } else {
            dedupeGroups.set(payloadSig, { representative: item, members: [item] });
          }
        }

        const uniqueRepresentatives = Array.from(dedupeGroups.values());
        aiCount = itemsNeedingAi.length;

        if (requestedEngine === 'fast') {
          const fastInstruction = `Dịch báo cáo giảng dạy OEA từ tiếng Anh sang tiếng Việt tự nhiên, ngắn gọn, lịch sự.
QUY TẮC BẮT BUỘC:
1. GIỮ NGUYÊN tên giáo trình, Unit/Lesson/Page, thuật ngữ tiếng Anh học thuật quan trọng.
2. TÊN HỌC SINH (PHỔ DẤU TIẾNG VIỆT, KHÔNG TỰ BỊA HỌ):
   - Khi giáo viên viết tên học sinh Việt Nam không dấu (ví dụ: Khanh An, Bao Chau, Quang Huy, Gia Bao, Phuong Thao, Duc Anh, Hoang Nam, Minh Chau, Thao Nhi...), HÃY tự động thêm dấu tiếng Việt chuẩn xác và viết hoa đúng chữ cái đầu mỗi tiếng.
   - Giữ nguyên tên tiếng Anh/biệt danh nước ngoài (Tom, Alex, Jenny...).
   - TUYỆT ĐỐI KHÔNG tự thêm họ (Nguyễn, Trần, Lê...) nếu giáo viên không ghi.
3. XƯNG HÔ (TUYỆT ĐỐI KHÔNG THÊM "Con" TRƯỚC TÊN RIÊNG):
   - TUYỆT ĐỐI KHÔNG viết chữ "Con", "Các con", "Bạn" hay "Em" ngay trước tên riêng học sinh.
     ĐÚNG: "Khánh An và Quang Huy thuyết trình ngắn tự tin."
     SAI: "Con Khánh An và con Quang Huy..." / "Bạn Khánh An..."
   - CHỈ KHI trong câu cần đại từ thay thế độc lập (dịch từ he/she/they hoặc thay cho em/bạn) thì dùng "con" / "các con".
4. isAbsent = true chỉ khi cả lớp nghỉ/hủy tiết. Trường đầu vào trống -> trả về "". Trả đúng JSON.`;

          const fastSchema = {
            type: 'object',
            properties: {
              results: {
                type: 'array',
                items: {
                  type: 'object',
                  properties: {
                    id: { type: 'string' },
                    materialVi: { type: 'string' },
                    teachingNotesVi: { type: 'string' },
                    homeworkVi: { type: 'string' },
                    commentVi: { type: 'string' },
                    notesVi: { type: 'string' },
                    isAbsent: { type: 'boolean' },
                  },
                  required: [
                    'id',
                    'materialVi',
                    'teachingNotesVi',
                    'homeworkVi',
                    'commentVi',
                    'notesVi',
                    'isAbsent',
                  ],
                },
              },
            },
            required: ['results'],
          };

          const chunks: Array<Array<Record<string, string>>> = [];
          for (let i = 0; i < uniqueRepresentatives.length; i += 10) {
            chunks.push(
              uniqueRepresentatives.slice(i, i + 10).map(({ representative }) => {
                const entry = resolvedMap.get(representative.id)!;
                // Only send unresolved fields to save prompt & output tokens!
                return {
                  id: representative.id,
                  material: entry.materialVi === null ? representative.material : '',
                  teachingNotes: entry.teachingNotesVi === null ? representative.teachingNotes : '',
                  homework: entry.homeworkVi === null ? representative.homework : '',
                  comment: entry.commentVi === null ? representative.comment : '',
                  notes: entry.notesVi === null ? representative.notes ?? '' : '',
                };
              })
            );
          }

          const chunkOutputs = await runTranslateChunks(chunks, async (chunk) => {
            const interaction = await ai.interactions.create({
              model: 'gemini-3.5-flash-lite',
              system_instruction: fastInstruction,
              input: JSON.stringify({ items: chunk }),
              store: false,
              response_format: {
                type: 'text',
                mime_type: 'application/json',
                schema: fastSchema,
              },
            });
            const rawText = interaction.output_text?.trim();
            if (!rawText) return [];
            const parsed = JSON.parse(rawText);
            return Array.isArray(parsed.results) ? parsed.results : [];
          }, noteFailure);

          const repResultMap = new Map<string, Record<string, unknown>>();
          for (const r of chunkOutputs.flat()) {
            repResultMap.set(String(r.id ?? ''), r);
          }

          for (const { representative, members } of uniqueRepresentatives) {
            const aiOut = repResultMap.get(representative.id);
            const repEntry = resolvedMap.get(representative.id)!;

            // Populate TM cache from representative output
            if (aiOut) {
              if (repEntry.materialVi === null && representative.material && aiOut.materialVi) {
                tmCacheSet(buildTmKey('shared', 'material', representative.material), String(aiOut.materialVi));
              }
              if (repEntry.teachingNotesVi === null && representative.teachingNotes && aiOut.teachingNotesVi) {
                tmCacheSet(buildTmKey('fast', 'teachingNotes', representative.teachingNotes), String(aiOut.teachingNotesVi));
              }
              if (repEntry.homeworkVi === null && representative.homework && aiOut.homeworkVi) {
                tmCacheSet(buildTmKey('shared', 'homework', representative.homework), String(aiOut.homeworkVi));
              }
              if (repEntry.commentVi === null && representative.comment && aiOut.commentVi) {
                tmCacheSet(
                  buildTmKey('fast', 'comment', representative.comment),
                  normalizeStudentPronounsVi(String(aiOut.commentVi))
                );
              }
              if (repEntry.notesVi === null && representative.notes && aiOut.notesVi) {
                tmCacheSet(buildTmKey('shared', 'notes', representative.notes), String(aiOut.notesVi));
              }
            }

            for (const member of members) {
              const entry = resolvedMap.get(member.id)!;
              entry.usedAi = true;
              if (!aiOut) {
                entry.failed = true;
                continue;
              }
              if (entry.materialVi === null) entry.materialVi = String(aiOut?.materialVi ?? member.material);
              if (entry.teachingNotesVi === null) entry.teachingNotesVi = String(aiOut?.teachingNotesVi ?? member.teachingNotes);
              if (entry.homeworkVi === null) entry.homeworkVi = String(aiOut?.homeworkVi ?? member.homework);
              if (entry.commentVi === null) {
                entry.commentVi = normalizeStudentPronounsVi(String(aiOut?.commentVi ?? member.comment));
              }
              if (entry.notesVi === null) entry.notesVi = String(aiOut?.notesVi ?? (member.notes ?? ''));
              entry.isAbsent =
                entry.isAbsent ||
                Boolean(aiOut?.isAbsent) ||
                ABSENCE_REGEX.test(entry.teachingNotesVi || '');
              if (entry.isAbsent) {
                entry.needsReview = true;
                entry.reviewNote = entry.reviewNote || 'Phát hiện buổi nghỉ cả lớp.';
              }
            }
          }
        } else {
          // Contextual AI Engine: Gemini Helium with student roster matching & ambiguity resolution
          const systemInstruction = `Bạn là chuyên viên học vụ kiêm biên dịch báo cáo giảng dạy tiếng Anh tại Trường THCS & THPT M.V. Lômônôxốp (OEA Vietnam).
Nhiệm vụ của bạn: Dịch các nhật ký giảng dạy từ tiếng Anh của giáo viên nước ngoài sang tiếng Việt chuẩn mực, tự nhiên, lịch sự để gửi phụ huynh và đưa vào báo cáo tuần.

QUY TẮC BẮT BUỘC:
1. GIỮ NGUYÊN thuật ngữ học thuật tiếng Anh quan trọng: tên giáo trình (ví dụ: Global Success, IELTS Mindset, Solutions...), số Unit/Lesson/Page, tên cấu trúc ngữ pháp hoặc từ vựng ví dụ (ví dụ: Present Perfect, Reading Task 2, Speaking Part 3) nhưng giải thích mạch lạc bằng tiếng Việt.
2. QUY TẮC TÊN HỌC SINH (PHỔ DẤU TIẾNG VIỆT, TUYỆT ĐỐI KHÔNG TỰ BỊA HỌ):
   - CHỈ viết đầy đủ Họ và tên học sinh KHI mảng students của lớp đó CÓ DỮ LIỆU và khớp duy nhất 1 học sinh.
   - NẾU mảng students trống HOẶC tên học sinh không nằm trong mảng students: TUYỆT ĐỐI KHÔNG tự bịa thêm họ (Nguyễn, Trần, Lê...), NHƯNG HÃY tự động thêm dấu tiếng Việt chuẩn xác và viết hoa đúng chữ cái đầu mỗi tiếng cho tên Việt Nam không dấu (ví dụ: Khanh An -> Khánh An, Bao Chau -> Bảo Châu, Quang Huy -> Quang Huy, Gia Bao -> Gia Bảo, Phuong Thao -> Phương Thảo). Giữ nguyên tên tiếng Anh/biệt danh nước ngoài.
   - Nếu mảng students CÓ DỮ LIỆU nhưng có từ 2 học sinh trùng tên: giữ tên có dấu chuẩn đó, đặt needsReview = true, liệt kê ứng viên vào ambiguousNames.
3. QUY TẮC XƯNG HÔ (CỰC KỲ QUAN TRỌNG):
   - TUYỆT ĐỐI KHÔNG thêm chữ "Con", "Các con", "Bạn" hay "Em" vào ngay trước tên riêng học sinh (Ví dụ ĐÚNG: "Khánh An và Quang Huy thuyết trình ngắn tự tin." — KHÔNG viết "Con Khánh An và con Quang Huy...").
   - CHỈ KHI trong câu dịch cần dùng đại từ xưng hô độc lập thay cho học sinh (ví dụ dịch từ he/she/they, hoặc thay cho "em / các em / bạn / các bạn", như "em nên cố gắng" -> "con nên cố gắng") thì mới dùng "con" / "các con" (viết hoa "Con" / "Các con" nếu đứng đầu câu).
4. PHÁT HIỆN BUỔI NGHỈ (isAbsent):
   - Đặt isAbsent = true CHỈ KHI cả lớp nghỉ / hủy tiết / trùng lịch kiểm tra trường / nghỉ lễ.
   - Đặt isAbsent = false nếu chỉ 1 vài học sinh cá nhân xin nghỉ ốm.
5. Nếu trường nào đầu vào trống thì trả về chuỗi rỗng "". Trả về đúng JSON schema, giữ chính xác id.`;

          const responseSchema = {
            type: 'object',
            properties: {
              results: {
                type: 'array',
                items: {
                  type: 'object',
                  properties: {
                    id: { type: 'string' },
                    materialVi: { type: 'string' },
                    teachingNotesVi: { type: 'string' },
                    homeworkVi: { type: 'string' },
                    commentVi: { type: 'string' },
                    notesVi: { type: 'string' },
                    matchedStudents: { type: 'array', items: { type: 'string' } },
                    ambiguousNames: {
                      type: 'array',
                      items: {
                        type: 'object',
                        properties: {
                          mentioned: { type: 'string' },
                          candidates: { type: 'array', items: { type: 'string' } },
                        },
                        required: ['mentioned', 'candidates'],
                      },
                    },
                    isAbsent: { type: 'boolean' },
                    needsReview: { type: 'boolean' },
                    reviewNote: { type: 'string' },
                  },
                  required: [
                    'id',
                    'materialVi',
                    'teachingNotesVi',
                    'homeworkVi',
                    'commentVi',
                    'notesVi',
                    'matchedStudents',
                    'ambiguousNames',
                    'isAbsent',
                    'needsReview',
                    'reviewNote',
                  ],
                },
              },
            },
            required: ['results'],
          };

          const chunks: TranslateItemInput[][] = [];
          for (let i = 0; i < uniqueRepresentatives.length; i += 8) {
            chunks.push(
              uniqueRepresentatives.slice(i, i + 8).map(({ representative }) => {
                const entry = resolvedMap.get(representative.id)!;
                return {
                  ...representative,
                  material: entry.materialVi === null ? representative.material : '',
                  teachingNotes: entry.teachingNotesVi === null ? representative.teachingNotes : '',
                  homework: entry.homeworkVi === null ? representative.homework : '',
                  comment: entry.commentVi === null ? representative.comment : '',
                  notes: entry.notesVi === null ? representative.notes ?? '' : '',
                };
              })
            );
          }

          const chunkOutputs = await runTranslateChunks(chunks, async (chunk) => {
            const interaction = await ai.interactions.create({
              model: 'gemini-helium',
              system_instruction: systemInstruction,
              input: JSON.stringify({ items: chunk }),
              generation_config: {
                thinking_level: 'minimal',
              },
              store: false,
              response_format: {
                type: 'text',
                mime_type: 'application/json',
                schema: responseSchema,
              },
            });
            const rawText = interaction.output_text?.trim();
            if (!rawText) return [];
            const parsed = JSON.parse(rawText);
            return Array.isArray(parsed.results) ? parsed.results : [];
          }, noteFailure);

          const repResultMap = new Map<string, Record<string, unknown>>();
          for (const r of chunkOutputs.flat()) {
            repResultMap.set(String(r.id ?? ''), r);
          }

          for (const { representative, members } of uniqueRepresentatives) {
            const aiOut = repResultMap.get(representative.id);
            const repEntry = resolvedMap.get(representative.id)!;
            const hasRoster = Boolean(representative.students && representative.students.length > 0);

            if (aiOut) {
              if (repEntry.materialVi === null && representative.material && aiOut.materialVi) {
                tmCacheSet(buildTmKey('shared', 'material', representative.material), String(aiOut.materialVi));
              }
              if (repEntry.teachingNotesVi === null && representative.teachingNotes && aiOut.teachingNotesVi) {
                tmCacheSet(buildTmKey('ai', 'teachingNotes', representative.teachingNotes), String(aiOut.teachingNotesVi));
              }
              if (repEntry.homeworkVi === null && representative.homework && aiOut.homeworkVi) {
                tmCacheSet(buildTmKey('shared', 'homework', representative.homework), String(aiOut.homeworkVi));
              }
              if (!hasRoster && repEntry.commentVi === null && representative.comment && aiOut.commentVi) {
                tmCacheSet(
                  buildTmKey('ai', 'comment', representative.comment),
                  normalizeStudentPronounsVi(String(aiOut.commentVi))
                );
              }
              if (repEntry.notesVi === null && representative.notes && aiOut.notesVi) {
                tmCacheSet(buildTmKey('shared', 'notes', representative.notes), String(aiOut.notesVi));
              }
            }

            for (const member of members) {
              const entry = resolvedMap.get(member.id)!;
              entry.usedAi = true;
              if (!aiOut) {
                entry.failed = true;
                continue;
              }
              if (entry.materialVi === null) entry.materialVi = String(aiOut?.materialVi ?? member.material);
              if (entry.teachingNotesVi === null) entry.teachingNotesVi = String(aiOut?.teachingNotesVi ?? member.teachingNotes);
              if (entry.homeworkVi === null) entry.homeworkVi = String(aiOut?.homeworkVi ?? member.homework);
              if (entry.commentVi === null) {
                entry.commentVi = normalizeStudentPronounsVi(String(aiOut?.commentVi ?? member.comment));
              }
              if (entry.notesVi === null) entry.notesVi = String(aiOut?.notesVi ?? (member.notes ?? ''));
              if (Array.isArray(aiOut?.matchedStudents)) {
                entry.matchedStudents = Array.from(
                  new Set([...entry.matchedStudents, ...aiOut.matchedStudents.map(String)])
                );
              }
              if (Array.isArray(aiOut?.ambiguousNames)) {
                entry.ambiguousNames = aiOut.ambiguousNames as Array<{
                  mentioned: string;
                  candidates: string[];
                }>;
              }
              entry.isAbsent =
                entry.isAbsent ||
                Boolean(aiOut?.isAbsent) ||
                ABSENCE_REGEX.test(entry.teachingNotesVi || '');
              entry.needsReview = entry.needsReview || Boolean(aiOut?.needsReview) || entry.isAbsent;
              entry.reviewNote = String(aiOut?.reviewNote ?? '') || entry.reviewNote;
            }
          }
        }
      }

      const failedIds = items.filter((it) => resolvedMap.get(it.id)!.failed).map((it) => it.id);
      const finalResults = items.filter((it) => !resolvedMap.get(it.id)!.failed).map((item) => {
        const entry = resolvedMap.get(item.id)!;
        return {
          id: entry.id,
          materialVi: entry.materialVi ?? item.material,
          teachingNotesVi: entry.teachingNotesVi ?? item.teachingNotes,
          homeworkVi: entry.homeworkVi ?? item.homework,
          commentVi: normalizeStudentPronounsVi(entry.commentVi ?? item.comment),
          notesVi: entry.notesVi ?? (item.notes ?? ''),
          matchedStudents: entry.matchedStudents,
          ambiguousNames: entry.ambiguousNames,
          isAbsent: entry.isAbsent,
          needsReview: entry.needsReview,
          reviewNote: entry.reviewNote,
        };
      });

      res.json({
        engine: requestedEngine,
        modelUsed,
        stats: {
          total: items.length,
          localCount,
          cacheCount,
          aiCount,
        },
        results: finalResults,
        failedIds,
        failureReason,
      });
    } catch (err) {
      const message = err instanceof Error ? err.message : 'Lỗi khi gọi dịch thuật';
      if (message === 'GEMINI_API_KEY_MISSING') {
        res.status(503).json({
          error: 'Chưa cấu hình GEMINI_API_KEY trên máy chủ. Hãy thêm khóa vào biến môi trường.',
        });
        return;
      }
      res.status(500).json({ error: `Không thể dịch tự động: ${message}` });
    }
  });

  // Mount Vite middleware in dev, or serve static dist in production
  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`OEA Server running at http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
