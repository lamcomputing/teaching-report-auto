import { useEffect, useMemo, useState } from 'react';
import type { ParsedReportRecord } from '../types';
import type { StationSessionRecord, StationState } from '../types/station';
import { normalizeClassName, parseDateSortKey } from '../lib/normalizers';
import {
  buildParentMessage,
  isPrimaryClass,
  LessonNote,
  TeacherTitle,
} from '../lib/parentMessage';
import { createOccurrenceCounter, sessionOccurrence } from '../lib/stationEngine';

interface MessagesTabProps {
  state: StationState;
  onSetTeacherTitle: (teacherId: string, title: TeacherTitle) => void;
  onNotify: (message: string, tone?: 'info' | 'success' | 'error') => void;
}

type TaNote = LessonNote & { className: string; date: string; week: number };

interface SavedMessages {
  taNotes: TaNote[];
  /** Hand-edited messages, by lesson key */
  edits: Record<string, string>;
}

const STORAGE_KEY = 'oea_parent_messages_v1';
const WEEKS_KEPT = 4;

function loadSaved(): SavedMessages {
  try {
    const d = JSON.parse(localStorage.getItem(STORAGE_KEY) ?? '') as SavedMessages;
    if (Array.isArray(d.taNotes) && d.edits && typeof d.edits === 'object') return d;
  } catch {
    // Nothing saved yet, or unreadable
  }
  return { taNotes: [], edits: {} };
}

function groupByLesson<T extends { className: string; date: string }>(
  items: T[],
  occurrenceOf?: (item: T) => number
): Map<string, T> {
  const next = createOccurrenceCounter();
  return new Map(
    items.map((it) => {
      const cls = normalizeClassName(it.className);
      return [`${cls}|${it.date}|${occurrenceOf ? occurrenceOf(it) : next(cls, it.date)}`, it];
    })
  );
}

function sessionToNote(s: StationSessionRecord): LessonNote {
  return {
    material: s.origMaterial,
    content: s.finalTeachingNotes || s.origTeachingNotes,
    // The English original keeps the "Well-Performing Student" heading
    comment: s.origComment,
  };
}

export function MessagesTab({ state, onSetTeacherTitle, onNotify }: MessagesTabProps) {
  const [saved, setSaved] = useState<SavedMessages>(loadSaved);
  const [isLoading, setIsLoading] = useState(false);
  const [classFilter, setClassFilter] = useState('ALL');
  const [dateFilter, setDateFilter] = useState('ALL');

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(saved));
    } catch {
      onNotify('Trình duyệt đầy bộ nhớ, tin nhắn đã sửa có thể mất khi tải lại trang.', 'error');
    }
  }, [saved]);

  const primaryReports = useMemo(
    () =>
      state.targetReports.filter(
        (r) => r.sheetUrl.trim() && r.classPrefixes.length > 0 && r.classPrefixes.some(isPrimaryClass)
      ),
    [state.targetReports]
  );
  const primarySessions = useMemo(
    () => state.sessions.filter((s) => isPrimaryClass(s.className)),
    [state.sessions]
  );
  const weeks = useMemo(() => {
    const all = [
      ...primaryReports.flatMap((r) => r.availableWeeks ?? []),
      ...primarySessions.flatMap((s) => (s.weekNumber ? [s.weekNumber] : [])),
      ...saved.taNotes.map((n) => n.week),
    ];
    return [...new Set(all)].sort((a, b) => b - a);
  }, [primaryReports, primarySessions, saved.taNotes]);

  const latestSessionWeek = Math.max(0, ...primarySessions.map((s) => s.weekNumber ?? 0));
  const [pickedWeek, setPickedWeek] = useState<number | null>(null);
  const week = pickedWeek ?? (latestSessionWeek || weeks[0] || 0);

  const loadTaNotes = async () => {
    setIsLoading(true);
    const results = await Promise.allSettled(
      primaryReports.map(async (r) => {
        const resp = await fetch('/api/fetch-sheet', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ urlOrId: r.sheetUrl.trim(), weekNumber: week, mode: 'records' }),
        });
        const data = await resp.json();
        if (!resp.ok) throw new Error(`${r.label}: ${data.error || 'không đọc được file'}`);
        return (data.records as ParsedReportRecord[])
          .filter((rec) => isPrimaryClass(rec.tenLopBaoCao))
          .map<TaNote>((rec) => ({
            className: rec.tenLopBaoCao,
            date: rec.ngayHoc,
            week,
            material: rec.giaoTrinh,
            content: rec.noiDung,
            comment: rec.nhanXet,
          }));
      })
    );
    const notes = results.flatMap((r) => (r.status === 'fulfilled' ? r.value : []));
    const errors = results.flatMap((r) =>
      r.status === 'rejected' ? [r.reason instanceof Error ? r.reason.message : 'Lỗi đọc file'] : []
    );
    if (notes.length > 0) {
      setSaved((prev) => {
        const loaded = new Set(notes.map((n) => normalizeClassName(n.className)));
        return {
          ...prev,
          taNotes: [
            ...prev.taNotes.filter(
              (n) =>
                n.week > week - WEEKS_KEPT &&
                !(n.week === week && loaded.has(normalizeClassName(n.className)))
            ),
            ...notes,
          ],
        };
      });
    }
    setIsLoading(false);
    if (errors.length > 0) onNotify(errors.join(' · '), 'error');
    else onNotify(`Đã lấy ${notes.length} buổi do TA ghi ở Tuần ${week}.`, 'success');
  };

  const lessons = useMemo(() => {
    const ta = groupByLesson(saved.taNotes.filter((n) => n.week === week));
    const gv = groupByLesson(
      primarySessions.filter((s) => s.weekNumber === week),
      (s) => sessionOccurrence(s.id)
    );
    return [...new Set([...ta.keys(), ...gv.keys()])]
      .map((key) => {
        const session = gv.get(key) ?? null;
        const taNote = ta.get(key) ?? null;
        const { className, date } = (taNote ?? session)!;
        const cls = normalizeClassName(className);
        // Without a GV note for this lesson, fall back to whoever teaches the class
        const teacher = session ?? primarySessions.find((s) => normalizeClassName(s.className) === cls);
        const teacherId = teacher?.sourceSheetId ?? '';
        const savedTitle = state.teacherTitles?.[teacherId];
        const writtenTitle = taNote?.comment.match(/(thầy|cô)\s+khen/i)?.[1].toLowerCase();
        const title: TeacherTitle = savedTitle ?? (writtenTitle === 'cô' ? 'Cô' : 'Thầy');
        const message = buildParentMessage({
          className,
          date,
          title,
          gv: session ? sessionToNote(session) : null,
          ta: taNote,
          students: state.roster.filter((s) => normalizeClassName(s.className) === cls),
        });
        const warnings = [...message.warnings];
        if (!message.isAbsent && !savedTitle && !writtenTitle) {
          warnings.push('Chưa chọn Thầy/Cô cho giáo viên này, đang tạm dùng "Thầy"');
        }
        return { key, cls, date, session, taNote, teacher, teacherId, title, ...message, warnings };
      })
      .sort(
        (a, b) =>
          a.cls.localeCompare(b.cls, undefined, { numeric: true }) ||
          parseDateSortKey(a.date) - parseDateSortKey(b.date) ||
          a.key.localeCompare(b.key)
      );
  }, [saved.taNotes, primarySessions, state.roster, state.teacherTitles, week]);

  const classes = [...new Set(lessons.map((l) => l.cls))];
  const dates = [...new Set(lessons.map((l) => l.date))].sort(
    (a, b) => parseDateSortKey(a) - parseDateSortKey(b)
  );
  const visible = lessons.filter(
    (l) =>
      (classFilter === 'ALL' || l.cls === classFilter) && (dateFilter === 'ALL' || l.date === dateFilter)
  );
  const messages = visible.filter((l) => !l.isAbsent);
  const absentCount = visible.length - messages.length;
  const textOf = (l: (typeof lessons)[number]) => saved.edits[l.key] ?? l.text;

  const setEdit = (key: string, text: string | null) =>
    setSaved((prev) => {
      const edits = { ...prev.edits };
      if (text === null) delete edits[key];
      else edits[key] = text;
      return { ...prev, edits };
    });

  const copy = async (text: string, label: string) => {
    try {
      await navigator.clipboard.writeText(text);
      onNotify(label, 'success');
    } catch {
      onNotify('Trình duyệt chặn copy. Hãy chọn chữ trong ô rồi bấm Ctrl+C.', 'error');
    }
  };

  const selectClass =
    'px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-md cursor-pointer';

  return (
    <div className="space-y-4">
      <section className="bg-white border border-slate-200 rounded-lg px-5 py-4 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="text-sm font-bold text-slate-900">Tin nhắn phụ huynh (Tiểu học)</h2>
          <p className="text-xs text-slate-500 mt-0.5">
            GV lấy từ tab Kết quả, TA lấy từ file báo cáo tiểu học. Hãy xem các cảnh báo trước khi gửi.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <select
            aria-label="Tuần"
            value={week}
            onChange={(e) => {
              setPickedWeek(Number(e.target.value));
              setClassFilter('ALL');
              setDateFilter('ALL');
            }}
            className={selectClass}
          >
            {weeks.length === 0 && <option value={0}>Chưa có tuần nào</option>}
            {weeks.map((w) => (
              <option key={w} value={w}>
                Tuần {w}
              </option>
            ))}
          </select>
          <select
            aria-label="Lớp"
            value={classFilter}
            onChange={(e) => setClassFilter(e.target.value)}
            className={selectClass}
          >
            <option value="ALL">Tất cả lớp</option>
            {classes.map((c) => (
              <option key={c} value={c}>
                {c.replace('_', '-')}
              </option>
            ))}
          </select>
          <select
            aria-label="Ngày"
            value={dateFilter}
            onChange={(e) => setDateFilter(e.target.value)}
            className={selectClass}
          >
            <option value="ALL">Tất cả ngày</option>
            {dates.map((d) => (
              <option key={d} value={d}>
                {d}
              </option>
            ))}
          </select>
          <button
            type="button"
            disabled={isLoading || week === 0 || primaryReports.length === 0}
            onClick={() => void loadTaNotes()}
            className="px-3 py-1.5 text-xs font-semibold text-[#1E3A5F] border border-[#1E3A5F] rounded-md cursor-pointer disabled:opacity-50"
          >
            {isLoading ? 'Đang lấy...' : 'Lấy ghi chép TA'}
          </button>
          <button
            type="button"
            disabled={messages.length === 0}
            onClick={() =>
              void copy(messages.map(textOf).join('\n\n'), `Đã copy ${messages.length} tin nhắn.`)
            }
            className="px-3 py-1.5 text-xs font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded-md cursor-pointer disabled:opacity-50"
          >
            Copy tất cả ({messages.length})
          </button>
        </div>
      </section>

      {primaryReports.length === 0 && (
        <p className="text-xs text-slate-600">Chưa có file báo cáo tiểu học nào trong cấu hình.</p>
      )}
      {absentCount > 0 && (
        <p className="text-xs text-slate-600">{absentCount} buổi nghỉ không tạo tin nhắn.</p>
      )}

      {messages.map((l) => {
        const text = textOf(l);
        const isEdited = saved.edits[l.key] !== undefined;
        return (
          <article
            key={l.key}
            data-testid="parent-message"
            className="bg-white border border-slate-200 rounded-lg p-4 grid gap-4 md:grid-cols-2"
          >
            <div className="space-y-3 text-xs text-slate-700">
              <div className="flex flex-wrap items-center gap-2">
                <h3 className="text-sm font-bold text-slate-900">
                  {l.cls.replace('_', '-')} · {l.date}
                </h3>
                {l.teacherId && (
                  <label className="flex items-center gap-1.5">
                    <select
                      aria-label={`Cách gọi giáo viên lớp ${l.cls}`}
                      value={l.title}
                      onChange={(e) => onSetTeacherTitle(l.teacherId, e.target.value as TeacherTitle)}
                      className="px-1.5 py-0.5 border border-slate-300 rounded bg-white"
                    >
                      <option value="Thầy">Thầy</option>
                      <option value="Cô">Cô</option>
                    </select>
                    {l.teacher?.teacherName}
                  </label>
                )}
              </div>
              {l.warnings.length > 0 && (
                <ul className="list-disc pl-4 text-amber-800 space-y-0.5">
                  {l.warnings.map((w) => (
                    <li key={w}>{w}</li>
                  ))}
                </ul>
              )}
              {(
                [
                  ['GV', l.session && [l.session.origTeachingNotes, l.session.origComment]],
                  ['TA', l.taNote && [l.taNote.content, l.taNote.comment]],
                ] as const
              ).map(([who, parts]) => (
                <div key={who}>
                  <p className="font-semibold text-slate-500">{who} ghi</p>
                  <p className="whitespace-pre-line">
                    {parts ? parts.filter(Boolean).join('\n').replace(/\s*\|\s*/g, '\n') : 'Chưa có'}
                  </p>
                </div>
              ))}
            </div>
            <div className="flex flex-col gap-2">
              <textarea
                aria-label={`Tin nhắn lớp ${l.cls} ngày ${l.date}`}
                value={text}
                onChange={(e) => setEdit(l.key, e.target.value)}
                rows={Math.max(6, text.split('\n').length + 2)}
                className="w-full px-3 py-2 text-xs leading-relaxed border border-slate-300 rounded-md"
              />
              <div className="flex items-center justify-end gap-2">
                {isEdited && (
                  <button
                    type="button"
                    onClick={() => setEdit(l.key, null)}
                    className="px-2.5 py-1.5 text-xs font-medium text-slate-600 border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
                  >
                    Bỏ phần sửa tay
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => void copy(text, `Đã copy tin nhắn lớp ${l.cls.replace('_', '-')}.`)}
                  className="px-3 py-1.5 text-xs font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded-md cursor-pointer"
                >
                  Copy
                </button>
              </div>
            </div>
          </article>
        );
      })}
    </div>
  );
}
