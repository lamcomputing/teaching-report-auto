import { useMemo, useState } from 'react';
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Copy,
  Download,
  Eye,
  Lock,
} from 'lucide-react';
import {
  ExportFilterMode,
  FULL_VIEW_EXTRA_COLUMNS,
  ProcessedRow,
  SHAREPOINT_CORE_16_COLUMNS,
  SortMode,
  TeacherAccount,
  WeekKpis,
} from '../types';
import { buildTsvText, filterAndSortExportRows, runPreflightChecks } from '../lib/engine';
import { exportRowsToCsv, exportSingleTeacherExcel } from '../lib/exporters';

interface Step3CopyAndLockProps {
  selectedWeek: number;
  teachers: TeacherAccount[];
  processedRows: ProcessedRow[];
  kpis: WeekKpis;
  isWeekLocked: boolean;
  onLockCurrentWeek: (ghiChu: string) => void;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'error') => void;
}

const SORT_OPTIONS: Array<{ value: SortMode; label: string }> = [
  { value: 'weekday_session_period', label: 'Thứ → Buổi → Tiết (mặc định)' },
  { value: 'title_asc', label: 'Mã Title tăng dần (A → Z)' },
  { value: 'date_session_period', label: 'Ngày thực hiện → Buổi → Tiết' },
  { value: 'class_weekday_period', label: 'Lớp → Thứ → Tiết' },
];

const ALL_COLUMNS = [...SHAREPOINT_CORE_16_COLUMNS, ...FULL_VIEW_EXTRA_COLUMNS];

export function Step3CopyAndLock({
  selectedWeek,
  teachers,
  processedRows,
  kpis,
  isWeekLocked,
  onLockCurrentWeek,
  onNotify,
}: Step3CopyAndLockProps) {
  const [sortMode, setSortMode] = useState<SortMode>('weekday_session_period');
  const [filterMode, setFilterMode] = useState<ExportFilterMode>('reported_only');
  const [copiedTeachers, setCopiedTeachers] = useState<Record<string, boolean>>({});
  const [previewEmail, setPreviewEmail] = useState<string | null>(null);
  const [showColumnPicker, setShowColumnPicker] = useState(false);
  const [selectedCols, setSelectedCols] = useState<string[]>(
    SHAREPOINT_CORE_16_COLUMNS.filter((c) => c.inPaste13).map((c) => String(c.key))
  );
  const [lockNote, setLockNote] = useState('');
  const [confirmRelock, setConfirmRelock] = useState(false);

  const preflightIssues = useMemo(
    () => runPreflightChecks(processedRows, kpis),
    [processedRows, kpis]
  );
  const blockingErrors = preflightIssues.filter((i) => i.severity === 'error');
  const warnings = preflightIssues.filter((i) => i.severity === 'warning');

  const paste13Columns = useMemo(
    () => SHAREPOINT_CORE_16_COLUMNS.filter((c) => c.inPaste13),
    []
  );

  const customColumns = useMemo(
    () => ALL_COLUMNS.filter((c) => selectedCols.includes(String(c.key))),
    [selectedCols]
  );

  const teacherRowsMap = useMemo(() => {
    const map = new Map<string, ProcessedRow[]>();
    for (const t of teachers) {
      map.set(t.email, filterAndSortExportRows(processedRows, t.email, filterMode, sortMode));
    }
    return map;
  }, [teachers, processedRows, filterMode, sortMode]);

  const copiedCount = teachers.filter((t) => copiedTeachers[t.email]).length;

  const copyTsvForTeacher = async (teacher: TeacherAccount, mode: '13' | '16' | 'custom') => {
    const rows = teacherRowsMap.get(teacher.email) ?? [];
    if (rows.length === 0) {
      onNotify(`${teacher.email} không có dòng nào để copy với bộ lọc hiện tại.`, 'info');
      return;
    }
    const cols =
      mode === '13' ? paste13Columns : mode === '16' ? SHAREPOINT_CORE_16_COLUMNS : customColumns;
    if (cols.length === 0) {
      onNotify('Hãy chọn ít nhất 1 cột để copy.', 'error');
      return;
    }
    const tsv = buildTsvText(rows, cols);
    try {
      await navigator.clipboard.writeText(tsv);
    } catch {
      const ta = document.createElement('textarea');
      ta.value = tsv;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      document.execCommand('copy');
      document.body.removeChild(ta);
    }
    setCopiedTeachers((prev) => ({ ...prev, [teacher.email]: true }));
    const shortName = teacher.email.split('@')[0];
    onNotify(
      `Đã copy ${rows.length} dòng × ${cols.length} cột của ${shortName} (không header). Dán trực tiếp vào SharePoint!`,
      'success'
    );
  };

  const previewRows = previewEmail ? teacherRowsMap.get(previewEmail) ?? [] : [];
  const previewCols = showColumnPicker && customColumns.length > 0 ? customColumns : SHAREPOINT_CORE_16_COLUMNS;

  const handleTriggerLock = () => {
    if (isWeekLocked && !confirmRelock) {
      setConfirmRelock(true);
      return;
    }
    onLockCurrentWeek(lockNote.trim() || `Chốt báo giảng tuần ${selectedWeek}`);
    setLockNote('');
    setConfirmRelock(false);
  };

  return (
    <div className="space-y-5">
      {/* Compact 1-line Preflight status bar */}
      <div
        className={`rounded-lg border px-4 py-3 flex flex-wrap items-center justify-between gap-2 text-xs ${
          blockingErrors.length > 0
            ? 'bg-rose-50 border-rose-200 text-rose-900'
            : 'bg-emerald-50 border-emerald-200 text-emerald-900'
        }`}
      >
        <div className="flex items-center gap-2">
          {blockingErrors.length > 0 ? (
            <AlertTriangle className="w-4 h-4 text-rose-700 shrink-0" aria-hidden="true" />
          ) : (
            <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" aria-hidden="true" />
          )}
          <span className="font-semibold">
            {blockingErrors.length > 0
              ? `Có ${blockingErrors.length} lỗi chặn cần sửa trước khi dán: ${blockingErrors[0].message}`
              : 'Kiểm tra an toàn đạt chuẩn SharePoint · Không xuống dòng, không trùng mã, đúng dd/mm/yyyy'}
          </span>
        </div>
        {warnings.length > 0 && blockingErrors.length === 0 && (
          <span className="text-amber-800 font-medium">
            ({warnings.length} lưu ý nhẹ: {warnings[0].message})
          </span>
        )}
      </div>

      {/* 8-Teacher Copy Checklist */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-base font-bold text-slate-900">Copy từng giáo viên vào SharePoint</h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Mở Personal View của GV trong SharePoint <span className="font-mono">bggdb</span> → <strong>Edit in grid view</strong> → đặt con trỏ tại cột <span className="font-mono">tietkhdh</span> → bấm <strong>Copy 13 cột</strong> rồi <strong>Ctrl+V</strong>.
            </p>
          </div>
          <div className="text-xs font-mono tabular-nums font-semibold text-[#1E3A5F]">
            Đã copy: {copiedCount}/{teachers.length} GV
          </div>
        </div>

        {/* Clean 1-row controls */}
        <div className="px-5 py-3 bg-slate-50/70 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 text-xs">
          <div className="flex flex-wrap items-center gap-3">
            <label className="flex items-center gap-2 text-slate-600">
              <span>Sắp xếp:</span>
              <select
                aria-label="Sắp xếp dòng xuất SharePoint"
                value={sortMode}
                onChange={(e) => setSortMode(e.target.value as SortMode)}
                className="px-2.5 py-1 text-xs border border-slate-300 rounded bg-white text-slate-800"
              >
                {SORT_OPTIONS.map((opt) => (
                  <option key={opt.value} value={opt.value}>
                    {opt.label}
                  </option>
                ))}
              </select>
            </label>

            <label className="flex items-center gap-2 text-slate-600">
              <span>Lọc dòng:</span>
              <select
                aria-label="Chế độ lọc dòng xuất"
                value={filterMode}
                onChange={(e) => setFilterMode(e.target.value as ExportFilterMode)}
                className="px-2.5 py-1 text-xs border border-slate-300 rounded bg-white text-slate-800"
              >
                <option value="reported_only">Chỉ tiết Có báo cáo</option>
                <option value="exclude_absent">Tất cả trừ Nghỉ</option>
                <option value="all">Toàn bộ tiết TKB</option>
              </select>
            </label>
          </div>

          <button
            type="button"
            aria-expanded={showColumnPicker}
            onClick={() => setShowColumnPicker((v) => !v)}
            className="inline-flex items-center gap-1 text-xs font-medium text-slate-600 hover:text-slate-900 cursor-pointer"
          >
            {showColumnPicker ? (
              <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
            ) : (
              <ChevronRight className="w-3.5 h-3.5" aria-hidden="true" />
            )}
            Tùy chọn cột ({selectedCols.length})
          </button>
        </div>

        {/* Optional custom column checkboxes */}
        {showColumnPicker && (
          <div className="px-5 py-3 bg-slate-50 border-b border-slate-200 space-y-2 text-xs">
            <div className="flex flex-wrap items-center gap-3">
              <span className="font-medium text-slate-700">Chọn nhanh:</span>
              <button
                type="button"
                onClick={() =>
                  setSelectedCols(
                    SHAREPOINT_CORE_16_COLUMNS.filter((c) => c.inPaste13).map((c) => String(c.key))
                  )
                }
                className="text-[#1E3A5F] hover:underline cursor-pointer"
              >
                13 cột dán trực tiếp
              </button>
              <button
                type="button"
                onClick={() => setSelectedCols(SHAREPOINT_CORE_16_COLUMNS.map((c) => String(c.key)))}
                className="text-[#1E3A5F] hover:underline cursor-pointer"
              >
                16 cột chuẩn
              </button>
              <button
                type="button"
                onClick={() => setSelectedCols(ALL_COLUMNS.map((c) => String(c.key)))}
                className="text-[#1E3A5F] hover:underline cursor-pointer"
              >
                Đầy đủ ({ALL_COLUMNS.length} cột)
              </button>
            </div>
            <div className="flex flex-wrap gap-x-4 gap-y-1.5">
              {ALL_COLUMNS.map((col) => {
                const key = String(col.key);
                const checked = selectedCols.includes(key);
                return (
                  <label key={key} className="inline-flex items-center gap-1.5 cursor-pointer text-slate-700">
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() =>
                        setSelectedCols((prev) =>
                          prev.includes(key) ? prev.filter((k) => k !== key) : [...prev, key]
                        )
                      }
                      className="accent-[#1E3A5F]"
                    />
                    <span className="font-mono text-[11px]">{col.label}</span>
                  </label>
                );
              })}
            </div>
          </div>
        )}

        {/* Teacher checklist rows */}
        <div className="divide-y divide-slate-100">
          {teachers.map((t) => {
            const rows = teacherRowsMap.get(t.email) ?? [];
            const allTeacherRows = processedRows.filter(
              (r) => r.emailgvxeploai.toLowerCase() === t.email.toLowerCase()
            );
            const offCount = allTeacherRows.filter((r) => r.trang_thai_bao_cao !== 'Có báo cáo').length;
            const isCopied = Boolean(copiedTeachers[t.email]);
            const isPreviewing = previewEmail === t.email;
            const shortName = t.email.split('@')[0];

            return (
              <div
                key={t.email}
                className={`px-5 py-3 flex flex-wrap items-center justify-between gap-3 ${
                  isCopied ? 'bg-emerald-50/35' : 'hover:bg-slate-50/70'
                }`}
              >
                <div className="min-w-[210px]">
                  <div className="flex items-center gap-2">
                    <span className="text-sm font-semibold text-slate-900">{t.displayName}</span>
                    <span className="font-mono text-xs text-slate-500">{t.email}</span>
                  </div>
                  <div className="text-xs font-mono tabular-nums text-slate-500 mt-0.5">
                    {rows.length} tiết sẵn sàng
                    {offCount > 0 ? ` · ${offCount} tiết nghỉ/trống` : ''}
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={() => void copyTsvForTeacher(t, '13')}
                    className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold rounded-md cursor-pointer transition-colors ${
                      isCopied
                        ? 'bg-emerald-700 hover:bg-emerald-800 text-white'
                        : 'bg-[#1E3A5F] hover:bg-[#162B47] text-white'
                    }`}
                  >
                    {isCopied ? (
                      <>
                        <Check className="w-3.5 h-3.5" aria-hidden="true" />
                        Đã copy (13 cột)
                      </>
                    ) : (
                      <>
                        <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                        Copy 13 cột
                      </>
                    )}
                  </button>

                  <button
                    type="button"
                    onClick={() => void copyTsvForTeacher(t, showColumnPicker ? 'custom' : '16')}
                    className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
                  >
                    {showColumnPicker ? `Copy ${customColumns.length} cột` : '16 cột'}
                  </button>

                  <button
                    type="button"
                    onClick={() => setPreviewEmail(isPreviewing ? null : t.email)}
                    className={`inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium rounded-md border cursor-pointer ${
                      isPreviewing
                        ? 'bg-[#E7EEF6] border-[#1E3A5F]/30 text-[#1E3A5F]'
                        : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                    }`}
                  >
                    <Eye className="w-3.5 h-3.5" aria-hidden="true" />
                    Xem
                  </button>

                  <button
                    type="button"
                    title={`Tải Excel của ${shortName}`}
                    onClick={() => {
                      exportSingleTeacherExcel(
                        rows,
                        SHAREPOINT_CORE_16_COLUMNS,
                        `OEA_T${selectedWeek}_${shortName}.xlsx`
                      );
                      onNotify(`Đã tải Excel của ${shortName}.`, 'success');
                    }}
                    className="inline-flex items-center gap-1 px-2 py-1.5 text-xs text-slate-600 hover:text-slate-900 cursor-pointer"
                  >
                    <Download className="w-3.5 h-3.5" aria-hidden="true" />
                    .xlsx
                  </button>

                  <button
                    type="button"
                    title={`Tải CSV UTF-8 của ${shortName}`}
                    onClick={() => {
                      exportRowsToCsv(
                        rows,
                        SHAREPOINT_CORE_16_COLUMNS,
                        `OEA_T${selectedWeek}_${shortName}.csv`
                      );
                      onNotify(`Đã tải CSV của ${shortName}.`, 'success');
                    }}
                    className="px-1.5 py-1.5 text-xs text-slate-500 hover:text-slate-900 cursor-pointer"
                  >
                    .csv
                  </button>
                </div>
              </div>
            );
          })}
        </div>

        {/* Inline teacher preview table when user clicks "Xem" */}
        {previewEmail && (
          <div className="border-t border-slate-200 bg-slate-50/60 p-4 space-y-2.5">
            <div className="flex items-center justify-between text-xs">
              <span className="font-semibold text-slate-800">
                Xem trước bảng dán của <span className="font-mono text-[#1E3A5F]">{previewEmail}</span> ({previewRows.length} dòng)
              </span>
              <button
                type="button"
                onClick={() => setPreviewEmail(null)}
                className="text-slate-500 hover:text-slate-900 cursor-pointer"
              >
                Đóng xem trước
              </button>
            </div>
            <div className="overflow-x-auto max-h-[320px] grid-scroll bg-white border border-slate-200 rounded">
              <table className="w-full text-xs">
                <thead className="sticky top-0 bg-slate-50 text-slate-600 border-b border-slate-200">
                  <tr>
                    {previewCols.map((c) => (
                      <th key={String(c.key)} className="text-left font-mono font-medium px-2.5 py-2 whitespace-nowrap">
                        {c.label}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {previewRows.map((row) => (
                    <tr key={row.id} className="hover:bg-slate-50">
                      {previewCols.map((c) => (
                        <td
                          key={String(c.key)}
                          className={`px-2.5 py-1.5 whitespace-nowrap max-w-[260px] truncate ${
                            c.mono ? 'font-mono tabular-nums' : ''
                          }`}
                          title={String(row[c.key] ?? '')}
                        >
                          {String(row[c.key] ?? '')}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </section>

      {/* Finish & Lock Week Box */}
      <section className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div>
            <h3 className="text-sm font-bold text-slate-900">
              Hoàn tất: Chốt Tuần {selectedWeek} &amp; Lưu mốc KHDH cho tuần sau
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Lưu lịch sử Tuần {selectedWeek} và cập nhật mốc tiết mới từ các tiết Có báo cáo. Lớp nghỉ cả tuần sẽ giữ nguyên mốc cũ.
              {isWeekLocked && (
                <span className="text-emerald-700 font-semibold ml-1.5">
                  (Tuần {selectedWeek} đã được chốt trước đó)
                </span>
              )}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <input
              type="text"
              aria-label="Ghi chú chốt tuần"
              placeholder="Ghi chú ngắn (tùy chọn)..."
              value={lockNote}
              onChange={(e) => setLockNote(e.target.value)}
              className="px-3 py-2 text-xs border border-slate-200 rounded-md w-52 bg-white"
            />
            <button
              type="button"
              onClick={handleTriggerLock}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md cursor-pointer transition-colors"
            >
              <Lock className="w-3.5 h-3.5" aria-hidden="true" />
              {isWeekLocked ? `Chốt lại Tuần ${selectedWeek}` : `Chốt Tuần ${selectedWeek}`}
            </button>
          </div>
        </div>

        {confirmRelock && (
          <div className="rounded-md border border-amber-200 bg-amber-50 px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-900">
            <span>
              Tuần {selectedWeek} đã từng chốt. Bạn có chắc chắn muốn chốt lại bản ghi mới và cập nhật mốc tiết?
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => setConfirmRelock(false)}
                className="px-2.5 py-1 text-xs text-slate-700 bg-white border border-slate-300 rounded cursor-pointer"
              >
                Hủy
              </button>
              <button
                type="button"
                onClick={handleTriggerLock}
                className="px-3 py-1 text-xs font-semibold text-white bg-amber-700 hover:bg-amber-800 rounded cursor-pointer"
              >
                Xác nhận chốt lại
              </button>
            </div>
          </div>
        )}
      </section>
    </div>
  );
}
