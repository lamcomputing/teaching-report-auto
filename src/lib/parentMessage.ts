import type { StudentRosterEntry } from '../types/station';
import { isClassAbsent, normalizeClassName, removeDiacritics } from './normalizers';

export type TeacherTitle = 'Thầy' | 'Cô';

/** One lesson as written by the foreign teacher (GV) or the teaching assistant (TA). */
export interface LessonNote {
  material: string;
  content: string;
  comment: string;
}

export interface ParentMessage {
  text: string;
  isAbsent: boolean;
  warnings: string[];
}

const DEFAULT_PRAISE = 'tích cực tham gia buổi học';

const plain = (s: string) => removeDiacritics(s).toLowerCase().replace(/\s+/g, ' ').trim();
const toLines = (s: string) => s.replace(/\s*\|\s*/g, '\n');

export function isPrimaryClass(className: string): boolean {
  return /^[1-5](?!\d)/.test(normalizeClassName(className));
}

export function getBookCode(material: string): string {
  const books: Array<[RegExp, string]> = [
    [/(?:kid['’`]?s?\s*box|\bkb)\s*(\d)/i, 'KB'],
    [/(?:guess\s*what!?|\bgw)\s*(\d)/i, 'GW'],
    [/(?:oxford\s*phonics(?:\s*world)?|\bopw)\s*(\d)/i, 'OPW'],
  ];
  for (const [re, code] of books) {
    const m = material.match(re);
    if (m) return `${code}${m[1]}`;
  }
  return material.trim();
}

// ---------------------------------------------------------------------------
// Unit and page comparison
// ---------------------------------------------------------------------------

export interface LessonRefs {
  units: number[];
  sgk: number[];
  sbt: number[];
}

const BOOK = '(?:sgk|sbt|pb|sb|ab|wb)';
const NUM = '\\d{1,3}(?:\\s*\\([^)]*\\))?';
const PAGE_WORD = '(?:tr(?:ang)?|pp?|pages?|number)';
const PAGE_REF_RE = new RegExp(
  `(?<![a-z])(${BOOK}(?:\\s*(?:/|&|,|and|va)\\s*${BOOK})*)(?![a-z]{2})` +
    `\\s*[:,]?\\s*(?:unit\\s*\\d+\\s*,?\\s*)?(?:${PAGE_WORD}\\s*[.,:]?\\s*)*` +
    `(${NUM}(?:\\s*(?:-|,|&|and|va)\\s*(?:${PAGE_WORD}\\s*\\.?\\s*)?${NUM})*)`,
  'g'
);

export function parseLessonRefs(text: string): LessonRefs {
  const t = plain(text).replace(/[–—]/g, '-');
  const units = new Set<number>();
  for (const m of t.matchAll(/(?<![a-z])(?:unit|u)\s*(\d{1,2})(?!\d)/g)) units.add(Number(m[1]));
  const pages = { sgk: new Set<number>(), sbt: new Set<number>() };
  for (const m of t.matchAll(PAGE_REF_RE)) {
    const nums = m[2].replace(/\([^)]*\)/g, '').replace(/[a-z.]+/g, ' ');
    const found = new Set<number>();
    for (const r of nums.matchAll(/(\d+)(?:\s*-\s*(\d+))?/g)) {
      const from = Number(r[1]);
      const to = r[2] ? Number(r[2]) : from;
      if (to >= from && to - from <= 30) for (let p = from; p <= to; p++) found.add(p);
      else [from, to].forEach((p) => found.add(p));
    }
    const isSgk = /sgk|pb|(?<![a-z])sb(?!t)/.test(m[1]);
    const isSbt = /sbt|ab|wb/.test(m[1]);
    found.forEach((p) => {
      if (isSgk) pages.sgk.add(p);
      if (isSbt) pages.sbt.add(p);
    });
  }
  const sorted = (s: Set<number>) => [...s].sort((a, b) => a - b);
  return { units: sorted(units), sgk: sorted(pages.sgk), sbt: sorted(pages.sbt) };
}

function formatPages(nums: number[]): string {
  const out: string[] = [];
  for (let i = 0; i < nums.length; i++) {
    const start = nums[i];
    while (nums[i + 1] === nums[i] + 1) i++;
    out.push(start === nums[i] ? `${start}` : `${start}-${nums[i]}`);
  }
  return out.join(', ');
}

/** Differences between the two notes. Only compares what both of them wrote. */
export function compareLessons(gvContent: string, taContent: string): string[] {
  const gv = parseLessonRefs(gvContent);
  const ta = parseLessonRefs(taContent);
  const rows: Array<[string, number[], number[]]> = [
    ['Unit', gv.units, ta.units],
    ['SGK trang', gv.sgk, ta.sgk],
    ['SBT trang', gv.sbt, ta.sbt],
  ];
  const out: string[] = [];
  for (const [label, a, b] of rows) {
    if (a.length && b.length && a.join() !== b.join()) {
      out.push(`Lệch ${label}: GV ghi ${formatPages(a)}, TA ghi ${formatPages(b)}`);
    }
  }
  const comparable = rows.some(([, a, b]) => a.length > 0 && b.length > 0);
  if (!comparable) out.push('Không đối chiếu được Unit/trang giữa GV và TA');
  return out;
}

// ---------------------------------------------------------------------------
// Student praise
// ---------------------------------------------------------------------------

export interface Praise {
  name: string;
  /** Empty when the note only lists the name */
  reason: string;
}

const NOT_A_NAME = /^(lớp|cả|các|bạn|học|con|thầy|cô|em|một|nhiều|buổi|hôm|tất)$/i;

function takeLeadingName(part: string): { name: string; rest: string } {
  const words = part.split(/\s+/);
  let n = 0;
  while (n < words.length && n < 5 && /^\p{Lu}[\p{L}'’]*$/u.test(words[n])) n++;
  if (n === 0 || NOT_A_NAME.test(words[0])) return { name: '', rest: part };
  return { name: words.slice(0, n).join(' '), rest: words.slice(n).join(' ') };
}

function parsePraiseText(text: string): Praise[] {
  const out: Praise[] = [];
  for (const raw of text.split(/\n|;|\.(?=\s|$)/)) {
    const sentence = raw
      .replace(/^[\s.•\-–:]+/, '')
      .replace(/[\]\s]+$/, '')
      .replace(/^(?:thầy|cô)\s+(?:khen\s+)?/i, '')
      .replace(/^(?:học sinh mới|học sinh|bạn|em)\s+(?=\p{Lu})/iu, '');
    if (!sentence) continue;
    let names: string[] = [];
    let reason = '';
    const flush = () => {
      names.forEach((name) => out.push({ name, reason: reason.trim() }));
      names = [];
      reason = '';
    };
    // Keep the separators, so ", chính xác" and " và giơ tay" stay part of the reason
    const parts = sentence.split(/(\s*,\s*|\s+và\s+)/);
    for (let i = 0; i < parts.length; i += 2) {
      const sep = i > 0 ? (parts[i - 1].includes(',') ? ', ' : ' và ') : '';
      const { name, rest } = takeLeadingName(parts[i].trim());
      if (!name) {
        if (reason) reason += sep + rest;
        else if (names.length) reason = rest;
        continue;
      }
      if (reason) flush();
      names.push(name);
      if (rest) reason = rest;
    }
    flush();
  }
  return out;
}

/** Reads the Vietnamese comment of the TA. */
export function parseTaComment(comment: string): { praised: Praise[]; needsWork: string[] } {
  const heading = /học sinh\s+(?:cần|chưa)[^:.\n]*[:.]?|học sinh\s+(?:(?:học\s+)?tốt|tích cực|tiêu biểu|nổi bật|xuất sắc)\s*[:.]/giu;
  const text = toLines(comment);
  const marks = [...text.matchAll(heading)];
  const praised: Praise[] = [];
  const needsWork: string[] = [];
  marks.forEach((m, i) => {
    const isNeeds = /^học sinh\s+(?:cần|chưa)/iu.test(m[0]);
    const body = text.slice(m.index! + m[0].length, marks[i + 1]?.index ?? text.length);
    const items = parsePraiseText(body);
    if (isNeeds) needsWork.push(...items.map((p) => p.name));
    else praised.push(...items);
  });
  return { praised, needsWork };
}

/** Reads the name lists in the English comment template of the foreign teacher. */
export function parseGvComment(comment: string): { praised: string[]; needsWork: string[] } {
  const text = toLines(comment);
  const names = (re: RegExp) => {
    const body = text.match(re)?.[1] ?? '';
    return body
      .split(/[\n,;&•]|\band\b|\.(?=\s|$)/)
      .map((p) => takeLeadingName(p.trim().replace(/^[-–:\s]+/, '')).name)
      .filter((n) => n && !/^(none|no|all|n|na|everyone|class|the|most|student|students)$/i.test(n.split(' ')[0]));
  };
  return {
    praised: names(/well-performing students?\s*:?([\s\S]*?)(?=students? needing|$)/i),
    needsWork: names(/students? needing improvement\s*:?([\s\S]*)$/i),
  };
}

// ---------------------------------------------------------------------------
// Matching short names to the class roster
// ---------------------------------------------------------------------------

interface ResolvedName {
  key: string;
  display: string;
  warning?: string;
}

/** "Khánh" and "Duy Khánh" match "Nguyễn Duy Khánh"; so do "Nguyễn Khánh" and "D Khánh". */
function matchesFullName(nameWords: string[], fullWords: string[]): boolean {
  if (nameWords.length === 0 || nameWords.length > fullWords.length) return false;
  if (nameWords[nameWords.length - 1] !== fullWords[fullWords.length - 1]) return false;
  let f = 0;
  return nameWords.every((w) => {
    while (f < fullWords.length && !(fullWords[f] === w || (w.length === 1 && fullWords[f][0] === w))) f++;
    return f++ < fullWords.length;
  });
}

function shortName(full: string, students: StudentRosterEntry[]): string {
  const two = (s: string) => s.trim().split(/\s+/).slice(-2).join(' ');
  const short = two(full);
  return students.filter((s) => two(s.fullName) === short).length > 1 ? full : short;
}

export function resolveStudentName(name: string, students: StudentRosterEntry[]): ResolvedName {
  const typed = name.trim().replace(/\s+/g, ' ');
  if (students.length === 0) return { key: plain(typed), display: typed };

  const search = (fold: (s: string) => string) =>
    students.filter(
      (s) =>
        s.aliases.some((a) => fold(a) === fold(typed)) ||
        matchesFullName(fold(typed).split(' '), fold(s.fullName).split(' '))
    );
  const exact = search((s) => s.toLowerCase().normalize('NFC').replace(/\s+/g, ' ').trim());
  const found = exact.length > 0 ? exact : search(plain);

  if (found.length === 1) {
    const full = found[0].fullName.trim();
    const words = typed.split(' ');
    const keepsSurname = words.length > 1 && plain(full).split(' ')[0] === plain(words[0]);
    return { key: plain(full), display: keepsSurname ? full : shortName(full, students) };
  }
  return {
    key: plain(typed),
    display: typed,
    warning:
      found.length > 1
        ? `"${typed}" trùng tên: ${found.map((s) => s.fullName).join(', ')}`
        : `"${typed}" không có trong danh sách lớp`,
  };
}

// ---------------------------------------------------------------------------
// Message
// ---------------------------------------------------------------------------

const hasDiacritics = (s: string) => removeDiacritics(s) !== s;

export function buildParentMessage(input: {
  className: string;
  date: string;
  title: TeacherTitle;
  gv: LessonNote | null;
  ta: LessonNote | null;
  students: StudentRosterEntry[];
}): ParentMessage {
  const { className, date, title, gv, ta, students } = input;
  const absent = [ta, gv].some((n) => n && isClassAbsent(n.content, n.comment));
  if (absent) return { text: '', isAbsent: true, warnings: [] };

  const warnings: string[] = [];
  if (!ta) warnings.push('Chưa có ghi chép của TA');
  if (!gv) warnings.push('Chưa có ghi chép của GV');
  if (gv && ta) warnings.push(...compareLessons(gv.content, ta.content));

  const taNames = ta ? parseTaComment(ta.comment) : { praised: [], needsWork: [] };
  const gvNames = gv ? parseGvComment(gv.comment) : { praised: [], needsWork: [] };

  const praised = new Map<string, { display: string; reason: string }>();
  const add = (p: Praise, from: 'TA' | 'GV') => {
    // "Bảo ngọc": the second word of a name typed in lower case
    const [next, ...others] = p.reason.split(' ');
    const joined = next ? resolveStudentName(`${p.name} ${next}`, students) : null;
    const r = joined && students.length > 0 && !joined.warning ? joined : resolveStudentName(p.name, students);
    const reason = r === joined ? others.join(' ') : p.reason;

    let key = r.key;
    if (from === 'GV' && !praised.has(key)) {
      const isTail = (a: string, b: string) => a === b || a.endsWith(` ${b}`);
      const same = [...praised.keys()].filter((k) => isTail(k, key) || isTail(key, k));
      if (same.length === 1) key = same[0];
    }
    const existing = praised.get(key);
    if (existing) {
      if (from === 'TA') warnings.push(`TA ghi "${existing.display}" hai lần`);
      return;
    }
    if (r.warning) warnings.push(r.warning);
    else if (from === 'GV' && students.length === 0 && !hasDiacritics(r.display)) {
      warnings.push(`"${r.display}" do GV ghi, cần kiểm tra dấu`);
    }
    praised.set(key, { display: r.display, reason: reason || DEFAULT_PRAISE });
  };
  taNames.praised.forEach((p) => add(p, 'TA'));
  gvNames.praised.forEach((name) => add({ name, reason: '' }, 'GV'));

  for (const name of [...taNames.needsWork, ...gvNames.needsWork]) {
    const hit = praised.get(resolveStudentName(name, students).key);
    if (hit) warnings.push(`"${hit.display}" vừa được khen vừa cần cố gắng`);
  }

  const material = getBookCode(ta?.material || gv?.material || '');
  const content = toLines(ta?.content || gv?.content || '').replace(/\s+/g, ' ').trim();
  if (!content) warnings.push('Chưa có nội dung bài học');
  const text = [
    normalizeClassName(className).replace('_', '-'),
    `${date} - [Tiếng Anh OEA] ${[material, content].filter(Boolean).join(': ')}`,
    ...[...praised.values()].map((p) => `. ${title} khen ${p.display} ${p.reason}`),
  ].join('\n');
  return { text, isAbsent: false, warnings: [...new Set(warnings)] };
}
