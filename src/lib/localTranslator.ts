import { ABSENCE_REGEX, isClassAbsent, removeDiacritics } from './normalizers.ts';
import { normalizeStudentPronounsVi } from './stationEngine.ts';
import { TranslationRule } from '../types/station.ts';

export interface LocalTranslateInput {
  id: string;
  className: string;
  material: string;
  teachingNotes: string;
  homework: string;
  comment: string;
  notes?: string;
  students?: Array<{ fullName: string; aliases: string[] }>;
}

export interface LocalTranslateResult {
  materialVi: string | null;
  teachingNotesVi: string | null;
  homeworkVi: string | null;
  commentVi: string | null;
  notesVi: string | null;
  isAbsent: boolean;
  matchedStudents: string[];
  fullyResolved: boolean;
}

const VIETNAMESE_DIACRITICS_RE =
  /[ăâđêôơưáàảãạắằẳẵặấầẩẫậéèẻẽẹếềểễệíìỉĩịóòỏõọốồổỗộớờởỡợúùủũụứừửữựýỳỷỹỵ]/i;

const COMMON_ENGLISH_WORDS_RE =
  /\b(?:the|and|with|today|students?|class|good|great|very|needs?|should|work|homework|finish|complete|practice|review|speaking|reading|writing|listening|grammar|vocabulary|participated|quiet|active|absent|cancelled|canceled|lesson|page|pages|workbook|worksheet|everyone|all|some|more|well|better|focused|attentive)\b/i;

/**
 * Common Vietnamese 2-word given names (unaccented -> accented) used when teachers omit diacritics.
 * Never fabricates surnames.
 */
const COMMON_VI_COMPOUND_NAMES: Record<string, string> = {
  'khanh an': 'Khánh An',
  'bao chau': 'Bảo Châu',
  'minh chau': 'Minh Châu',
  'quang huy': 'Quang Huy',
  'gia bao': 'Gia Bảo',
  'phuong thao': 'Phương Thảo',
  'duc anh': 'Đức Anh',
  'hoang nam': 'Hoàng Nam',
  'thao nhi': 'Thảo Nhi',
  'ha linh': 'Hà Linh',
  'khanh linh': 'Khánh Linh',
  'ngoc linh': 'Ngọc Linh',
  'phuong linh': 'Phương Linh',
  'thuy linh': 'Thùy Linh',
  'gia linh': 'Gia Linh',
  'minh anh': 'Minh Anh',
  'ngoc anh': 'Ngọc Anh',
  'phuong anh': 'Phương Anh',
  'tuan anh': 'Tuấn Anh',
  'quoc anh': 'Quốc Anh',
  'viet anh': 'Việt Anh',
  'hoang anh': 'Hoàng Anh',
  'bao an': 'Bảo An',
  'minh an': 'Minh An',
  'gia han': 'Gia Hân',
  'ngoc han': 'Ngọc Hân',
  'bao ngoc': 'Bảo Ngọc',
  'minh ngoc': 'Minh Ngọc',
  'khanh ngoc': 'Khánh Ngọc',
  'minh quan': 'Minh Quân',
  'anh quan': 'Anh Quân',
  'ngoc diep': 'Ngọc Diệp',
  'minh duc': 'Minh Đức',
  'anh duc': 'Anh Đức',
  'quang minh': 'Quang Minh',
  'nhat minh': 'Nhật Minh',
  'gia minh': 'Gia Minh',
  'tuan minh': 'Tuấn Minh',
  'minh khang': 'Minh Khang',
  'gia khang': 'Gia Khang',
  'minh khoi': 'Minh Khôi',
  'anh khoi': 'Anh Khôi',
  'bao khanh': 'Bảo Khánh',
  'gia khanh': 'Gia Khánh',
  'nam khanh': 'Nam Khánh',
  'hoang long': 'Hoàng Long',
  'thanh phong': 'Thanh Phong',
  'hai phong': 'Hải Phong',
  'minh tri': 'Minh Trí',
  'minh thu': 'Minh Thư',
  'anh thu': 'Anh Thư',
  'bao tram': 'Bảo Trâm',
  'quynh anh': 'Quỳnh Anh',
  'quynh chi': 'Quỳnh Chi',
  'khanh chi': 'Khánh Chi',
  'lan chi': 'Lan Chi',
  'mai chi': 'Mai Chi',
  'linh chi': 'Linh Chi',
  'ha my': 'Hà My',
  'tra my': 'Trà My',
  'thao vy': 'Thảo Vy',
  'khanh vy': 'Khánh Vy',
  'tuong vy': 'Tường Vy',
  'tuan kiet': 'Tuấn Kiệt',
  'gia huy': 'Gia Huy',
  'hoang bach': 'Hoàng Bách',
  'xuan bach': 'Xuân Bách',
  'hai dang': 'Hải Đăng',
  'minh dang': 'Minh Đăng',
  'tien dat': 'Tiến Đạt',
  'thanh dat': 'Thành Đạt',
  'trung kien': 'Trung Kiên',
  'duc manh': 'Đức Mạnh',
  'ngoc minh': 'Ngọc Minh',
  'thien an': 'Thiện Ân',
  'an nhien': 'An Nhiên',
};

/**
 * Returns true when text already contains Vietnamese diacritics and is primarily Vietnamese
 * (not an English sentence with one Vietnamese name inside).
 */
export function isAlreadyVietnamese(text: string): boolean {
  const trimmed = text.trim();
  if (!trimmed) return true;
  if (!VIETNAMESE_DIACRITICS_RE.test(trimmed)) return false;

  const words = trimmed.split(/\s+/).filter(Boolean);
  if (words.length <= 2) return true;

  let viWordCount = 0;
  let enWordCount = 0;
  for (const w of words) {
    const clean = w.replace(/[^a-zA-ZÀ-ỹ]/g, '');
    if (!clean) continue;
    if (VIETNAMESE_DIACRITICS_RE.test(clean)) {
      viWordCount++;
    } else if (COMMON_ENGLISH_WORDS_RE.test(clean)) {
      enWordCount++;
    }
  }
  return viWordCount >= 1 && enWordCount <= 1;
}

/**
 * Apply custom user-defined translation rules (exact match first, then phrase replacements).
 * Returns `{ matchedExact, text }`.
 */
export function applyCustomTranslationRules(
  rawText: string,
  rules?: TranslationRule[]
): { matchedExact: boolean; text: string } {
  const trimmed = rawText.trim();
  if (!trimmed || !rules || rules.length === 0) {
    return { matchedExact: false, text: trimmed };
  }

  const normInput = trimmed.toLowerCase().replace(/\s+/g, ' ').replace(/[.!?]+$/, '');
  for (const rule of rules) {
    const pat = (rule.pattern || '').trim();
    const rep = (rule.replacement || '').trim();
    if (!pat || !rep) continue;
    const normPat = pat.toLowerCase().replace(/\s+/g, ' ').replace(/[.!?]+$/, '');
    if (normInput === normPat) {
      return { matchedExact: true, text: rep };
    }
  }

  return { matchedExact: false, text: trimmed };
}

/**
 * Normalize a list of student names like "Khanh An and Bao Chau" -> "Khánh An và Bảo Châu"
 * using class roster first (unique exact/alias match), then common Vietnamese compound names.
 */
function formatStudentNamesVi(
  rawNames: string,
  students?: Array<{ fullName: string; aliases: string[] }>
): { formatted: string; matched: string[] } {
  const matched: string[] = [];
  // Split by comma or "and" / "&"
  const parts = rawNames
    .split(/\s*(?:,|&|\band\b)\s*/i)
    .map((p) => p.trim())
    .filter(Boolean);

  if (parts.length === 0) return { formatted: rawNames.trim(), matched };

  const resolveSingleName = (part: string): string => {
    const normPart = removeDiacritics(part).toLowerCase().replace(/\s+/g, ' ').trim();
    if (students && students.length > 0) {
      const hits = students.filter((st) => {
        const normFull = removeDiacritics(st.fullName).toLowerCase().trim();
        if (normFull === normPart) return true;
        if (st.aliases.some((al) => removeDiacritics(al).toLowerCase().trim() === normPart)) return true;
        const fullTokens = normFull.split(/\s+/);
        const last2 = fullTokens.slice(-2).join(' ');
        const last1 = fullTokens[fullTokens.length - 1];
        return normPart === last2 || normPart === last1;
      });
      if (hits.length === 1) {
        matched.push(hits[0].fullName);
        return hits[0].fullName;
      }
    }
    if (COMMON_VI_COMPOUND_NAMES[normPart]) {
      return COMMON_VI_COMPOUND_NAMES[normPart];
    }
    // Preserve original capitalization (or title-case lowercase single/double word names)
    return part.replace(/\b[a-z]/g, (ch) => ch.toUpperCase());
  };

  const resolved = parts.map(resolveSingleName);
  if (resolved.length === 1) return { formatted: resolved[0], matched };
  if (resolved.length === 2) return { formatted: `${resolved[0]} và ${resolved[1]}`, matched };
  return {
    formatted: `${resolved.slice(0, -1).join(', ')} và ${resolved[resolved.length - 1]}`,
    matched,
  };
}

/**
 * Determine if the material field is a standard textbook/unit reference that should stay as-is
 * without wasting AI tokens (e.g. "Global Success 6 - Unit 4", "IELTS Mindset 1", "Family & Friends 3").
 */
export function tryTranslateMaterialLocally(
  rawMaterial: string,
  customRules?: TranslationRule[]
): string | null {
  const trimmed = rawMaterial.trim();
  if (!trimmed || /^[-–—]+$|^n\/a$|^none$/i.test(trimmed)) return '';

  const custom = applyCustomTranslationRules(trimmed, customRules);
  if (custom.matchedExact) return custom.text;

  if (isAlreadyVietnamese(trimmed)) return trimmed;

  // Textbook / coursebook names with optional Unit/Lesson/Module/Page should be preserved verbatim!
  if (trimmed.length <= 120 && !/[.!?]\s+[A-Z]/.test(trimmed)) {
    const words = trimmed.split(/\s+/);
    // If it's a compact book/unit title (<= 14 words) and not a full English feedback sentence
    if (words.length <= 14 && !/\b(?:students?|participated|today|homework|should|needs?)\b/i.test(trimmed)) {
      return trimmed;
    }
  }
  return null;
}

/**
 * Deterministically translate standard class cancellation / absence messages.
 */
export function tryTranslateAbsenceLocally(rawText: string): string | null {
  const trimmed = rawText.trim();
  if (!trimmed) return '';
  if (isAlreadyVietnamese(trimmed)) return trimmed;

  const lower = trimmed.toLowerCase().replace(/[.!?]+$/, '').trim();

  if (/^(?:no class|no lesson|class cancelled|class canceled|cancelled|canceled)(?:\s+today)?$/.test(lower)) {
    return 'Lớp nghỉ học / hủy tiết.';
  }
  if (/^(?:public\s+)?holiday(?:\s+today)?$/.test(lower) || /no class.*holiday/.test(lower)) {
    return 'Lớp nghỉ lễ theo lịch chung.';
  }
  if (/(?:no class|class cancel(?:led|ed)?|cancel(?:led|ed)?).*(?:mid-?term|final|school)?\s*(?:exam|test)/.test(lower)) {
    return 'Lớp nghỉ do trùng lịch kiểm tra của nhà trường.';
  }
  if (/(?:no class|class cancel(?:led|ed)?).*(?:field trip|school trip|excursion|picnic)/.test(lower)) {
    return 'Lớp nghỉ do lịch dã ngoại / hoạt động ngoại khóa của trường.';
  }
  if (/(?:no class|class cancel(?:led|ed)?).*(?:school event|activity|activities|ceremony|festival|sports day)/.test(lower)) {
    return 'Lớp nghỉ do trùng sự kiện / hoạt động chung của nhà trường.';
  }
  if (/^class cancel(?:led|ed)?\s+by\s+school$/.test(lower)) {
    return 'Hủy tiết theo lịch điều chỉnh của nhà trường.';
  }
  return null;
}

/**
 * Deterministically translate standard OEA homework instructions.
 */
export function tryTranslateHomeworkLocally(
  rawHomework: string,
  customRules?: TranslationRule[]
): string | null {
  const trimmed = rawHomework.trim();
  if (!trimmed) return '';

  const custom = applyCustomTranslationRules(trimmed, customRules);
  if (custom.matchedExact) return custom.text;

  if (isAlreadyVietnamese(trimmed)) return trimmed;

  const lower = trimmed.toLowerCase().replace(/[.!?]+$/, '').trim();

  // No homework variants
  if (/^(?:none|nil|n\/a|-+|–+|no\s+hw|no\s+homework|no\s+homework\s+today|nothing|no\s+assignment)$/.test(lower)) {
    return 'Không có BTVN.';
  }

  // Standard workbook pattern: "(Finish/Complete/Do) WB/Workbook p. 28 (ex 1, 2)"
  const wbMatch = trimmed.match(
    /^(?:(?:finish|complete|do)\s+)?(?:the\s+)?(?:wb|workbook)\s*(?:,?\s*(?:unit|u)\s*([0-9a-z]+))?\s*(?:,?\s*(?:pp?\.?|pages?)\s*([0-9,\s\-–&]+))?(?:\s*[\(,]?\s*(?:ex(?:ercises?)?|activities?|act\.?|part|q)\s*([0-9a-z,\s\-–&]+)\)?)?\.?$/i
  );
  if (wbMatch && (wbMatch[1] || wbMatch[2] || wbMatch[3])) {
    const parts: string[] = ['Làm sách bài tập (WB)'];
    if (wbMatch[1]) parts.push(`Unit ${wbMatch[1].trim()}`);
    if (wbMatch[2]) parts.push(`trang ${wbMatch[2].trim()}`);
    if (wbMatch[3]) parts.push(`bài ${wbMatch[3].trim()}`);
    return `${parts.join(', ')}.`;
  }

  // Standard Student Book pattern: "(Finish/Complete/Do) SB/Student Book p. 22 (ex 1-3)"
  const sbMatch = trimmed.match(
    /^(?:(?:finish|complete|do)\s+)?(?:the\s+)?(?:sb|student'?s?\s+book)\s*(?:,?\s*(?:unit|u)\s*([0-9a-z]+))?\s*(?:,?\s*(?:pp?\.?|pages?)\s*([0-9,\s\-–&]+))?(?:\s*[\(,]?\s*(?:ex(?:ercises?)?|activities?|act\.?|part)\s*([0-9a-z,\s\-–&]+)\)?)?\.?$/i
  );
  if (sbMatch && (sbMatch[1] || sbMatch[2] || sbMatch[3])) {
    const parts: string[] = ['Làm sách học sinh (SB)'];
    if (sbMatch[1]) parts.push(`Unit ${sbMatch[1].trim()}`);
    if (sbMatch[2]) parts.push(`trang ${sbMatch[2].trim()}`);
    if (sbMatch[3]) parts.push(`bài ${sbMatch[3].trim()}`);
    return `${parts.join(', ')}.`;
  }

  // Worksheet patterns
  if (/^(?:(?:finish|complete|do)\s+)?(?:the\s+)?worksheets?(?:\s+given\s+in\s+class)?$/.test(lower)) {
    return 'Hoàn thành phiếu bài tập đã phát trên lớp.';
  }
  if (/^(?:(?:finish|complete|do)\s+)?(?:the\s+)?handout$/.test(lower)) {
    return 'Hoàn thành tài liệu bài tập đã phát trên lớp.';
  }

  // Review / study vocabulary / unit patterns
  const reviewUnitMatch = trimmed.match(
    /^(?:review|revise|study)\s+(?:unit|u)\s*([0-9a-z]+)(?:\s+(vocab(?:ulary)?|grammar|words|new\s+words))?\.?$/i
  );
  if (reviewUnitMatch) {
    const unit = reviewUnitMatch[1].trim();
    const focus = (reviewUnitMatch[2] || '').toLowerCase();
    if (focus.includes('vocab') || focus.includes('word')) {
      return `Ôn tập từ vựng Unit ${unit}.`;
    }
    if (focus.includes('grammar')) {
      return `Ôn tập ngữ pháp Unit ${unit}.`;
    }
    return `Ôn tập kiến thức Unit ${unit}.`;
  }

  if (/^(?:review|revise|study|learn|memorize|memorise)\s+(?:the\s+)?(?:new\s+)?(?:vocab(?:ulary)?|words)(?:\s+from\s+today(?:'s\s+lesson)?)?$/.test(lower)) {
    return 'Học thuộc và ôn tập từ vựng mới của bài học hôm nay.';
  }

  if (/^(?:review|revise|prepare)\s+(?:for\s+)?(?:the\s+)?(?:upcoming\s+|next\s+)?(?:unit\s+|mid-?term\s+|final\s+|progress\s+)?(?:test|exam|quiz)$/.test(lower)) {
    return 'Ôn tập kiến thức chuẩn bị cho bài kiểm tra sắp tới.';
  }

  return null;
}

const WHOLE_CLASS_COMMENT_TEMPLATES: Array<{ re: RegExp; vi: string }> = [
  { re: /^(?:good|great|nice|wonderful|excellent|lovely|fantastic|awesome)\s+(?:class|lesson|session)(?:\s+today)?$/, vi: 'Tiết học hôm nay diễn ra rất tốt.' },
  { re: /^(?:very\s+)?good\s+(?:job|work)(?:\s+(?:everyone|class|today|all))?$/, vi: 'Cả lớp hôm nay học rất tốt.' },
  { re: /^well\s+done(?:\s+(?:everyone|class|today|all))?$/, vi: 'Cả lớp hôm nay hoàn thành bài rất tốt.' },
  { re: /^(?:all\s+)?(?:the\s+)?(?:students?|ss|kids|class|everyone)\s+(?:was|were)\s+(?:very\s+)?(?:active|engaged|enthusiastic|energetic|attentive|focused)\s+and\s+(?:participated|worked|engaged)\s+(?:very\s+)?(?:well|actively|enthusiastically)(?:\s+(?:today|in\s+class))?$/, vi: 'Các con học tập sôi nổi, tích cực tham gia phát biểu và hợp tác tốt trong giờ học.' },
  { re: /^(?:all\s+)?(?:the\s+)?(?:students?|ss|kids|class|everyone)\s+(?:participated|engaged|worked)\s+(?:very\s+)?(?:well|actively|enthusiastically|great)(?:\s+(?:today|in\s+class))?$/, vi: 'Các con tích cực tham gia phát biểu và hợp tác tốt trong giờ học.' },
  { re: /^(?:all\s+)?(?:the\s+)?(?:students?|ss|kids|class|everyone)\s+(?:was|were)\s+(?:very\s+)?(?:active|engaged|enthusiastic|energetic)(?:\s+(?:today|in\s+class))?$/, vi: 'Cả lớp hôm nay học tập rất sôi nổi và tích cực.' },
  { re: /^(?:all\s+)?(?:the\s+)?(?:students?|ss|kids|class|everyone)\s+(?:was|were)\s+(?:very\s+)?(?:attentive|focused|well-?behaved|cooperative|polite)(?:\s+and\s+(?:attentive|focused|well-?behaved|cooperative|polite))?(?:\s+(?:today|in\s+class))?$/, vi: 'Các con tập trung chú ý nghe giảng và giữ nề nếp tốt.' },
  { re: /^(?:all\s+)?(?:the\s+)?(?:students?|ss|kids|class|everyone)\s+(?:did|performed)\s+(?:a\s+)?(?:very\s+)?(?:good|great|excellent)\s*(?:job)?(?:\s+today)?$/, vi: 'Các con hôm nay thực hiện bài học rất tốt.' },
  { re: /^(?:all\s+)?(?:the\s+)?(?:students?|ss|kids|class|everyone)\s+(?:finished|completed)\s+(?:all\s+)?(?:their\s+|the\s+)?(?:work|tasks?|exercises?|activities|worksheet)(?:\s+on\s+time)?(?:\s+today)?$/, vi: 'Cả lớp hoàn thành đầy đủ các bài tập đúng thời gian quy định.' },
  { re: /^(?:good|great|strong|excellent)\s+participation(?:\s+(?:from\s+(?:all\s+students|everyone|the\s+class)|today))?$/, vi: 'Các con tích cực giơ tay phát biểu và tham gia hoạt động trên lớp.' },
  { re: /^(?:good|great|excellent)\s+(?:behavior|behaviour|discipline)(?:\s+today)?$/, vi: 'Ý thức kỷ luật và thái độ học tập của lớp rất tốt.' },
  { re: /^(?:good|great|excellent)\s+teamwork(?:\s+today)?$/, vi: 'Các con phối hợp làm việc nhóm rất hiệu quả.' },
  { re: /^(?:good|great|clear)\s+pronunciation(?:\s+today)?$/, vi: 'Các con luyện phát âm rõ ràng, tiến bộ tốt.' },
  { re: /^(?:good|great|high|positive)\s+energy(?:\s+today)?$/, vi: 'Không khí lớp học sôi nổi, các con hào hứng tham gia bài học.' },
  { re: /^(?:good|great|steady)\s+progress(?:\s+today)?$/, vi: 'Các con có sự tiến bộ tốt trong buổi học hôm nay.' },
  { re: /^(?:the\s+)?(?:class|students?|ss|kids)\s+(?:was|were)\s+(?:a\s+bit|a\s+little|slightly|quite|very)?\s*(?:noisy|talkative|chatty|loud)(?:\s+today)?$/, vi: 'Lớp hôm nay hơi ồn và nói chuyện riêng, các con cần giữ trật tự hơn.' },
  { re: /^(?:the\s+)?(?:class|students?|ss|kids)\s+(?:was|were)\s+(?:a\s+bit|a\s+little|slightly|quite)?\s*(?:quiet|shy|sleepy|tired)(?:\s+today)?$/, vi: 'Lớp hôm nay hơi trầm, các con cần mạnh dạn phát biểu nhiều hơn.' },
  { re: /^(?:the\s+)?(?:class|students?|ss|kids)\s+(?:need|needs)\s+to\s+(?:focus|concentrate|pay\s+attention)\s+more(?:\s+in\s+class)?$/, vi: 'Các con cần tập trung và chú ý nghe giảng nhiều hơn trong giờ học.' },
  { re: /^(?:the\s+)?(?:class|students?|ss|kids)\s+(?:need|needs)\s+to\s+speak\s+(?:louder|more\s+english)(?:\s+in\s+class)?$/, vi: 'Các con cần mạnh dạn nói to rõ ràng và sử dụng tiếng Anh nhiều hơn trên lớp.' },
  { re: /^(?:no\s+issues|no\s+problems|everything\s+went\s+well|all\s+good)(?:\s+today)?$/, vi: 'Buổi học diễn ra thuận lợi, không có vấn đề phát sinh.' },
];

const NON_STUDENT_SUBJECT_RE =
  /^(?:the\s+class|class|students?|all\s+students|everyone|kids|they|we|he|she|it|this|that|today|lesson|unit|homework|all|some|most|many|few)$/i;

const NAME_WORD_RE = /^[A-Za-zÀ-ỹ][A-Za-zÀ-ỹ'-]*$/;

/**
 * Linear-time O(n) validator for a comma/"and"-separated list of student names
 * (prevents regex backtracking on long free-form comments).
 */
function isPlausibleStudentNameList(raw: string): boolean {
  const trimmed = raw.trim();
  if (!trimmed || trimmed.length > 140) return false;
  if (NON_STUDENT_SUBJECT_RE.test(trimmed)) return false;

  const parts = trimmed
    .split(/\s*(?:,|&|\band\b)\s*/i)
    .map((p) => p.trim())
    .filter(Boolean);

  if (parts.length === 0 || parts.length > 8) return false;

  for (const part of parts) {
    if (NON_STUDENT_SUBJECT_RE.test(part)) return false;
    const words = part.split(/\s+/);
    if (words.length < 1 || words.length > 3) return false;
    for (const w of words) {
      if (!NAME_WORD_RE.test(w)) return false;
    }
  }
  return true;
}

const STUDENT_COMMENT_TEMPLATES: Array<{
  re: RegExp;
  format: (namesVi: string) => string;
}> = [
  {
    re: /^(.+?)\s+participated\s+(?:very\s+)?(?:well|actively|enthusiastically)(?:\s+(?:today|in\s+class))?$/i,
    format: (n) => `${n} tích cực tham gia phát biểu và xây dựng bài.`,
  },
  {
    re: /^(.+?)\s+did\s+(?:a\s+)?(?:very\s+)?(?:good|great|excellent|wonderful)\s+job(?:\s+today)?$/i,
    format: (n) => `${n} hôm nay thể hiện rất tốt trong giờ học.`,
  },
  {
    re: /^(.+?)\s+(?:was|were)\s+(?:very\s+)?(?:active|engaged|enthusiastic|attentive|focused|helpful)(?:\s+(?:today|in\s+class))?$/i,
    format: (n) => `${n} học tập rất tập trung và tích cực tham gia các hoạt động.`,
  },
  {
    re: /^(.+?)\s+(?:was|were)\s+(?:(?:a\s+bit|a\s+little|slightly|quite)\s+)?(?:quiet|shy)(?:\s+(?:today|in\s+class))?$/i,
    format: (n) => `${n} hôm nay hơi trầm, cần mạnh dạn phát biểu hơn.`,
  },
  {
    re: /^(.+?)\s+(?:was|were)\s+(?:(?:a\s+bit|a\s+little|slightly|quite)\s+)?(?:noisy|talkative|distracted)(?:\s+(?:today|in\s+class))?$/i,
    format: (n) => `${n} hôm nay hơi mất tập trung, cần chú ý nghe giảng hơn.`,
  },
  {
    re: /^(.+?)\s+needs?\s+to\s+(?:focus|concentrate|pay\s+more\s+attention)(?:\s+more)?(?:\s+in\s+class)?$/i,
    format: (n) => `${n} cần tập trung chú ý nghe giảng hơn trong giờ học.`,
  },
  {
    re: /^(.+?)\s+needs?\s+to\s+speak\s+louder(?:\s+in\s+class)?$/i,
    format: (n) => `${n} cần phát biểu to và rõ ràng hơn.`,
  },
  {
    re: /^(.+?)\s+needs?\s+to\s+(?:practice|practise)\s+more$/i,
    format: (n) => `${n} cần luyện tập thêm ở nhà để nắm chắc bài hơn.`,
  },
  {
    re: /^(.+?)\s+(?:was|were)\s+absent(?:\s+today)?$/i,
    format: (n) => `${n} nghỉ học hôm nay.`,
  },
  {
    re: /^(.+?)\s+(?:was|were)\s+late(?:\s+(?:today|to\s+class))?$/i,
    format: (n) => `${n} vào lớp muộn.`,
  },
  {
    re: /^(.+?)\s+(?:forgot|didn't\s+do|did\s+not\s+do)\s+(?:their\s+|his\s+|her\s+)?(?:homework|hw)$/i,
    format: (n) => `${n} chưa hoàn thành BTVN.`,
  },
  {
    re: /^(.+?)\s+(?:finished|completed)\s+(?:all\s+)?(?:tasks?|work|exercises?)(?:\s+(?:early|quickly|accurately|on\s+time))?$/i,
    format: (n) => `${n} hoàn thành đầy đủ và nhanh chóng các bài tập trên lớp.`,
  },
];

function translateCommentSentenceLocally(
  sentence: string,
  students?: Array<{ fullName: string; aliases: string[] }>,
  customRules?: TranslationRule[]
): { vi: string; matched: string[] } | null {
  const trimmed = sentence.trim();
  if (!trimmed) return { vi: '', matched: [] };

  const custom = applyCustomTranslationRules(trimmed, customRules);
  if (custom.matchedExact) return { vi: custom.text, matched: [] };

  if (isAlreadyVietnamese(trimmed)) {
    return { vi: trimmed, matched: [] };
  }

  const absenceVi = tryTranslateAbsenceLocally(trimmed);
  if (absenceVi) return { vi: absenceVi, matched: [] };

  const cleanLower = trimmed.toLowerCase().replace(/[.!?]+$/, '').trim();
  for (const tpl of WHOLE_CLASS_COMMENT_TEMPLATES) {
    if (tpl.re.test(cleanLower)) {
      return { vi: tpl.vi, matched: [] };
    }
  }

  const cleanOriginal = trimmed.replace(/[.!?]+$/, '').trim();
  if (cleanOriginal.length <= 220) {
    for (const tpl of STUDENT_COMMENT_TEMPLATES) {
      const m = cleanOriginal.match(tpl.re);
      if (m && m[1] && isPlausibleStudentNameList(m[1])) {
        const { formatted, matched } = formatStudentNamesVi(m[1], students);
        return { vi: tpl.format(formatted), matched };
      }
    }
  }

  return null;
}

/**
 * Translate a teacher comment deterministically if every clause matches a known rule/template.
 * Returns null if any clause is free-form English requiring Gemini AI.
 */
export function tryTranslateCommentLocally(
  rawComment: string,
  students?: Array<{ fullName: string; aliases: string[] }>,
  customRules?: TranslationRule[]
): { vi: string; matched: string[] } | null {
  const trimmed = rawComment.trim();
  if (!trimmed || /^[-–—]+$|^n\/a$|^none$/i.test(trimmed)) {
    return { vi: '', matched: [] };
  }

  const customFull = applyCustomTranslationRules(trimmed, customRules);
  if (customFull.matchedExact) {
    return { vi: normalizeStudentPronounsVi(customFull.text), matched: [] };
  }

  if (isAlreadyVietnamese(trimmed)) {
    return { vi: normalizeStudentPronounsVi(trimmed), matched: [] };
  }

  const clauses = trimmed
    .split(/(?<=[.!?])\s+|\s*[;|]\s*/)
    .map((c) => c.trim())
    .filter(Boolean);

  if (clauses.length === 0) return { vi: '', matched: [] };

  const translatedParts: string[] = [];
  const allMatched = new Set<string>();

  for (const clause of clauses) {
    const res = translateCommentSentenceLocally(clause, students, customRules);
    if (!res) return null; // Free-form clause -> delegate whole comment to Gemini for fluent phrasing
    if (res.vi) translatedParts.push(res.vi);
    for (const st of res.matched) allMatched.add(st);
  }

  return {
    vi: normalizeStudentPronounsVi(translatedParts.join(' ')),
    matched: Array.from(allMatched),
  };
}

const CURRICULUM_TAG_TOKENS = new Set([
  'unit',
  'u',
  'lesson',
  'l',
  'module',
  'chapter',
  'part',
  'page',
  'p',
  'pp',
  'review',
  'revision',
  'test',
  'vocab',
  'vocabulary',
  'grammar',
  'phonics',
  'speaking',
  'listening',
  'reading',
  'writing',
  'skills',
  'story',
  'song',
  'songs',
  'project',
  'communication',
  'closer',
  'look',
  'getting',
  'started',
  'practice',
  'practise',
  'exercise',
  'exercises',
  'ex',
  'and',
  'a',
]);

/**
 * Linear-time check for compact curriculum tags like
 * "Unit 5 - Lesson 2: Vocabulary & Speaking" or "Unit 2 Phonics".
 */
function isShortCurriculumTag(trimmed: string): boolean {
  if (trimmed.length === 0 || trimmed.length > 90) return false;
  const startMatch = trimmed.match(/^(?:unit|u|lesson|l|module|chapter)\s*[0-9]+[a-z]?\b/i);
  if (!startMatch) return false;

  const rest = trimmed.slice(startMatch[0].length).replace(/\.$/, '').trim();
  if (!rest) return true;

  // Reject any unexpected punctuation (sentences, quotes, parens, exclamations, questions)
  if (/[^a-z0-9\s\-–—:,/&+.]/i.test(rest)) return false;

  const tokens = rest
    .split(/[\s\-–—:,/&+]+/)
    .map((t) => t.replace(/\.$/, '').toLowerCase())
    .filter(Boolean);

  if (tokens.length > 14) return false;
  return tokens.every((tok) => CURRICULUM_TAG_TOKENS.has(tok) || /^[0-9]{1,3}[a-z]?$/.test(tok));
}

/**
 * Translate simple Teaching Notes deterministically (empty, already Vietnamese, custom rule,
 * absence/cancelled, or pure "Review Unit X" / "Unit X - Lesson Y" tags).
 */
export function tryTranslateTeachingNotesLocally(
  rawNotes: string,
  customRules?: TranslationRule[]
): string | null {
  const trimmed = rawNotes.trim();
  if (!trimmed || /^[-–—]+$|^n\/a$|^none$/i.test(trimmed)) return '';

  const custom = applyCustomTranslationRules(trimmed, customRules);
  if (custom.matchedExact) return custom.text;

  if (isAlreadyVietnamese(trimmed)) return trimmed;

  const absence = tryTranslateAbsenceLocally(trimmed);
  if (absence) return absence;

  // Pure Unit / Lesson / Page / Skill short tags (linear-time token check; zero regex backtracking)
  if (isShortCurriculumTag(trimmed)) {
    return trimmed;
  }

  const reviewOnly = trimmed.match(/^(?:review|revision)\s+(?:unit|u)\s*([0-9a-z]+)\.?$/i);
  if (reviewOnly) {
    return `Ôn tập Unit ${reviewOnly[1].trim()}.`;
  }

  if (/^(?:mid-?term|final|unit|progress|speaking|writing|reading|listening)\s+(?:test|exam|assessment)\.?$/i.test(trimmed)) {
    const lower = trimmed.toLowerCase();
    if (lower.includes('mid')) return 'Kiểm tra giữa kỳ.';
    if (lower.includes('final')) return 'Kiểm tra cuối kỳ.';
    if (lower.includes('speaking')) return 'Kiểm tra kỹ năng Nói (Speaking Test).';
    if (lower.includes('writing')) return 'Kiểm tra kỹ năng Viết (Writing Test).';
    if (lower.includes('reading')) return 'Kiểm tra kỹ năng Đọc (Reading Test).';
    if (lower.includes('listening')) return 'Kiểm tra kỹ năng Nghe (Listening Test).';
    return 'Kiểm tra đánh giá định kỳ (Unit / Progress Test).';
  }

  return null;
}

/**
 * Run Layer 1 deterministic translation across all 5 fields of a session item.
 * Any field returning `null` will be passed selectively to Layer 2 (TM cache) / Layer 3 (Gemini AI).
 */
export function tryTranslateLocally(
  item: LocalTranslateInput,
  customRules?: TranslationRule[]
): LocalTranslateResult {
  const materialVi = tryTranslateMaterialLocally(item.material, customRules);
  const teachingNotesVi = tryTranslateTeachingNotesLocally(item.teachingNotes, customRules);
  const homeworkVi = tryTranslateHomeworkLocally(item.homework, customRules);
  const commentRes = tryTranslateCommentLocally(item.comment, item.students, customRules);
  const notesRes = item.notes?.trim()
    ? tryTranslateCommentLocally(item.notes, item.students, customRules)
    : { vi: '', matched: [] };

  const isAbsent =
    isClassAbsent(item.teachingNotes, item.comment) ||
    Boolean(teachingNotesVi && ABSENCE_REGEX.test(teachingNotesVi));

  const matchedStudents = Array.from(
    new Set([...(commentRes?.matched ?? []), ...(notesRes?.matched ?? [])])
  );

  const fullyResolved =
    materialVi !== null &&
    teachingNotesVi !== null &&
    homeworkVi !== null &&
    commentRes !== null &&
    notesRes !== null;

  return {
    materialVi,
    teachingNotesVi,
    homeworkVi,
    commentVi: commentRes ? commentRes.vi : null,
    notesVi: notesRes ? notesRes.vi : null,
    isAbsent,
    matchedStudents,
    fullyResolved,
  };
}
