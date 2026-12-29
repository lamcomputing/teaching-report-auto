import { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Search,
} from 'lucide-react';
import { OverrideStatus, ProcessedRow, WeekKpis } from '../types';
import { KhdhAuditSummary } from '../lib/khdhAudit';
import { formatSessionLabel, formatWeekdayLabel } from '../lib/normalizers';
import { KhdhAuditPanel } from './KhdhAuditPanel';

interface Step2AutoCheckProps {
  selectedWeek: number;
  processedRows: ProcessedRow[];
  kpis: WeekKpis;
  khdhAudit: KhdhAuditSummary;
  scanCommentForAbsence: boolean;
  onToggleScanComment: (val: boolean) => void;
  onSetRowOverride: (rowId: string, status: OverrideStatus) => void;
  onUpdateClassMilestone: (lopday: string, newBaseTiet: number) => void;
  onNextStep: () => void;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'error') => void;
}

export function Step2AutoCheck({
  selectedWeek,
  processedRows,
  kpis,
  khdhAudit,
  scanCommentForAbsence,
  onToggleScanComment,
  onSetRowOverride,
  onUpdateClassMilestone,
  onNextStep,
  onNotify,
}: Step2AutoCheckProps) {
  // Draft inputs for missing-milestone classes so the row doesn't vanish mid-typing
  const [milestoneDrafts, setMilestoneDrafts] = useState<Record<string, string>>({});
  const [spotQuery, setSpotQuery] = useState('');
  const [showAllClasses, setShowAllClasses] = useState(false);
  const [showAllPeriods, setShowAllPeriods] = useState(false);
  const [allPeriodsQuery, setAllPeriodsQuery] = useState('');

  const classesNeedingAttention = useMemo(
    () => khdhAudit.items.filter((i) => i.verdict !== 'valid'),
    [khdhAudit.items]
  );

  // Exception-first: show ONLY absent, blank, or manually overridden rows
  const exceptionRows = useMemo(
    () =>
      processedRows.filter(
        (r) => r.trang_thai_bao_cao !== 'Có báo cáo' || r.chot_trang_thai !== 'auto'
      ),
    [processedRows]
  );

  const spotMatches = useMemo(() => {
    const q = spotQuery.trim().toLowerCase();
    if (!q) return [];
    return khdhAudit.items
      .filter((item) =>
        `${item.lopday} ${item.tenLopBaoCao} ${item.teachers.join(' ')}`.toLowerCase().includes(q)
      )
      .slice(0, 5);
  }, [khdhAudit.items, spotQuery]);

  const filteredAllPeriods = useMemo(() => {
    const q = allPeriodsQuery.trim().toLowerCase();
    if (!q) return processedRows;
    return processedRows.filter((r) =>
      `${r.lopday} ${r.Ten_Lop_BaoCao} ${r.emailgvxeploai} ${r.tenbaihoc}`.toLowerCase().includes(q)
    );
  }, [processedRows, allPeriodsQuery]);

  const allKhdhValid = khdhAudit.errorClasses === 0 && khdhAudit.missingMilestoneClasses === 0;

  const handleSaveInlineMilestone = (lopday: string) => {
    const raw = (milestoneDrafts[lopday] ?? '').trim();
    const num = Number(raw);
    if (!raw || Number.isNaN(num) || num <= 0) {
      onNotify(`Vui lòng nhập mốc tiết hợp lệ (> 0) cho lớp ${lopday}.`, 'error');
      return;
    }
    onUpdateClassMilestone(lopday, Math.floor(num));
    setMilestoneDrafts((prev) => {
      const next = { ...prev };
      delete next[lopday];
      return next;
    });
    onNotify(`Đã lưu mốc tuần trước của lớp ${lopday} = ${Math.floor(num)}.`, 'success');
  };

  return (
    <div className="space-y-5">
      {/* 1. Automatic KHDH Verdict Card (Exception-First) */}
      <section
        className={`rounded-lg border p-5 space-y-4 ${
          khdhAudit.errorClasses > 0
            ? 'bg-rose-50/70 border-rose-200'
            : khdhAudit.missingMilestoneClasses > 0
            ? 'bg-amber-50/70 border-amber-200'
            : 'bg-emerald-50/70 border-emerald-200'
        }`}
      >
        <div className="flex flex-col sm:flex-row sm:items-start justify-between gap-3">
          <div className="flex items-start gap-3">
            {allKhdhValid ? (
              <CheckCircle2 className="w-5 h-5 text-emerald-700 shrink-0 mt-0.5" aria-hidden="true" />
            ) : (
              <AlertTriangle
                className={`w-5 h-5 shrink-0 mt-0.5 ${
                  khdhAudit.errorClasses > 0 ? 'text-rose-700' : 'text-amber-700'
                }`}
                aria-hidden="true"
              />
            )}
            <div>
              <h2 className="text-base font-bold text-slate-900">
                {allKhdhValid
                  ? `Tự động kiểm tra xong: Tất cả ${khdhAudit.validClasses}/${khdhAudit.totalClasses} lớp đúng tiết KHDH`
                  : khdhAudit.errorClasses > 0
                  ? `Phát hiện ${khdhAudit.errorClasses} lớp lệch dãy tiết KHDH`
                  : `Cần nhập mốc tiết tuần trước cho ${khdhAudit.missingMilestoneClasses} lớp`}
              </h2>
              <p className="text-xs text-slate-700 mt-1 font-mono tabular-nums">
                Tuần {selectedWeek}: {kpis.reportedCount} tiết có báo cáo · {kpis.absentCount} tiết nghỉ · {kpis.blankCount} tiết chưa có BC · {khdhAudit.multiTeacherClasses} lớp nhiều GV nối tiếp {khdhAudit.multiTeacherAllContinuous ? 'đúng' : 'lỗi'}
              </p>
            </div>
          </div>
        </div>

        {/* Inline fix box ONLY for classes needing action (e.g., 12A8) */}
        {classesNeedingAttention.length > 0 && (
          <div className="bg-white border border-amber-200/90 rounded-md divide-y divide-slate-100">
            {classesNeedingAttention.map((item) => {
              const draft = milestoneDrafts[item.lopday] ?? '';
              const previewBase = Number(draft) > 0 ? Math.floor(Number(draft)) : 0;
              return (
                <div
                  key={item.lopday}
                  className="p-3.5 flex flex-wrap items-center justify-between gap-3"
                >
                  <div className="space-y-0.5">
                    <div className="flex items-center gap-2">
                      <span className="font-mono text-sm font-bold text-[#1E3A5F]">{item.lopday}</span>
                      <span className="text-xs text-slate-500">
                        GV: {item.teachers.join(', ')} · Tuần {selectedWeek} có +{item.reportedCount} tiết dạy
                      </span>
                    </div>
                    <p className="text-xs text-slate-600">
                      {previewBase > 0
                        ? `Tiết tuần ${selectedWeek} sẽ là: ${Array.from(
                            { length: item.reportedCount },
                            (_, idx) => previewBase + idx + 1
                          ).join(' → ')}`
                        : 'Chưa có mốc tuần trước (= 0), hệ thống đang tạm đếm từ 1.'}
                    </p>
                  </div>

                  <div className="flex items-center gap-2">
                    <label className="text-xs text-slate-600 whitespace-nowrap" htmlFor={`ms-${item.lopday}`}>
                      Mốc tuần {Math.max(1, selectedWeek - 1)}:
                    </label>
                    <input
                      id={`ms-${item.lopday}`}
                      type="number"
                      min={1}
                      placeholder="vd: 30"
                      value={draft}
                      onChange={(e) =>
                        setMilestoneDrafts((p) => ({ ...p, [item.lopday]: e.target.value }))
                      }
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') handleSaveInlineMilestone(item.lopday);
                      }}
                      className="w-24 px-2.5 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded bg-white focus:outline-none focus:ring-2 focus:ring-[#1E3A5F]"
                    />
                    <button
                      type="button"
                      onClick={() => handleSaveInlineMilestone(item.lopday)}
                      className="px-3 py-1.5 text-xs font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded cursor-pointer"
                    >
                      Lưu mốc
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </section>

      {/* 2. Exceptions-Only Table (Absent / Missing / Manually Overridden) */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h3 className="text-sm font-bold text-slate-900">
              Các tiết nghỉ &amp; chưa có báo cáo ({exceptionRows.length} tiết)
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Chỉ hiển thị những tiết ngoại lệ để bạn xác nhận nhanh. Các tiết nghỉ/trống sẽ tự bỏ qua khi đánh số tiết KHDH.
            </p>
          </div>
          <label className="inline-flex items-center gap-2 text-xs text-slate-600 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={scanCommentForAbsence}
              onChange={(e) => onToggleScanComment(e.target.checked)}
              className="rounded border-slate-300 accent-[#1E3A5F]"
            />
            <span>Quét từ khóa nghỉ cả trong nhận xét GV</span>
          </label>
        </div>

        {exceptionRows.length === 0 ? (
          <div className="px-5 py-6 text-xs text-emerald-700 font-medium">
            Không có tiết nghỉ hoặc thiếu báo cáo nào trong Tuần {selectedWeek}.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-xs">
              <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                <tr>
                  <th className="text-left font-medium px-4 py-2.5">Thời gian</th>
                  <th className="text-left font-medium px-3 py-2.5">Lớp &amp; GV</th>
                  <th className="text-left font-medium px-3 py-2.5">Trạng thái &amp; Lý do</th>
                  <th className="text-right font-medium px-4 py-2.5">Xử lý</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {exceptionRows.map((row) => {
                  const isAbsent = row.trang_thai_bao_cao === 'Nghỉ';
                  const isBlank = row.trang_thai_bao_cao === 'Trống / Chưa có BC';
                  return (
                    <tr
                      key={row.id}
                      className={
                        isAbsent ? 'bg-amber-50/40' : isBlank ? 'bg-rose-50/35' : 'bg-emerald-50/30'
                      }
                    >
                      <td className="px-4 py-2.5 whitespace-nowrap font-mono tabular-nums text-slate-700">
                        {formatWeekdayLabel(row.thutrongtuan)} · {row.ngayThucHien} ·{' '}
                        {formatSessionLabel(row.buoihoc)} T{row.tiethoc}
                      </td>
                      <td className="px-3 py-2.5 whitespace-nowrap">
                        <span className="font-mono font-semibold text-[#1E3A5F]">{row.lopday}</span>
                        <span className="text-slate-500 ml-2">{row.emailgvxeploai.split('@')[0]}</span>
                      </td>
                      <td className="px-3 py-2.5">
                        <span
                          className={`font-semibold ${
                            isAbsent
                              ? 'text-amber-800'
                              : isBlank
                              ? 'text-rose-700'
                              : 'text-emerald-700'
                          }`}
                        >
                          {row.trang_thai_bao_cao}
                        </span>
                        {(row.ly_do_nghi || row.tenbaihoc) && (
                          <span className="text-slate-600 ml-2">
                            — {row.ly_do_nghi || row.tenbaihoc}
                          </span>
                        )}
                      </td>
                      <td className="px-4 py-2.5 text-right whitespace-nowrap">
                        <div className="inline-flex items-center gap-1.5">
                          {row.trang_thai_bao_cao !== 'Có báo cáo' ? (
                            <button
                              type="button"
                              onClick={() => onSetRowOverride(row.id, 'force_on')}
                              className="px-2.5 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded cursor-pointer"
                            >
                              Vẫn tính tiết
                            </button>
                          ) : (
                            <button
                              type="button"
                              onClick={() => onSetRowOverride(row.id, 'force_off')}
                              className="px-2.5 py-1 text-[11px] font-medium text-amber-800 bg-white border border-amber-300 hover:bg-amber-50 rounded cursor-pointer"
                            >
                              Đánh dấu Nghỉ
                            </button>
                          )}
                          {row.chot_trang_thai !== 'auto' && (
                            <button
                              type="button"
                              onClick={() => onSetRowOverride(row.id, 'auto')}
                              className="px-2 py-1 text-[11px] text-slate-500 hover:text-slate-800 cursor-pointer"
                            >
                              Hoàn tác
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}

        {kpis.reportOnlyClasses.length > 0 && (
          <div className="px-5 py-2.5 bg-slate-50 border-t border-slate-100 text-xs text-slate-600">
            Lưu ý: File báo cáo có lớp chưa nằm trong TKB:{' '}
            <span className="font-mono font-semibold text-slate-800">
              {kpis.reportOnlyClasses.join(', ')}
            </span>{' '}
            (đã bỏ qua, bạn có thể kiểm tra lại trong mục Cài đặt nếu cần).
          </div>
        )}
      </section>

      {/* 3. Quick Spot-Check & Collapsed Power Disclosures */}
      <section className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="relative flex-1 max-w-md">
            <Search
              className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2"
              aria-hidden="true"
            />
            <input
              type="text"
              aria-label="Tra nhanh số tiết 1 lớp"
              placeholder="Tra nhanh 1 lớp bất kỳ (vd: 10A1, 12A8, 6A1)..."
              value={spotQuery}
              onChange={(e) => setSpotQuery(e.target.value)}
              className="w-full pl-8 pr-3 py-1.5 text-xs border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-[#1E3A5F]"
            />
          </div>

          <div className="flex flex-wrap items-center gap-4 text-xs">
            <button
              type="button"
              aria-expanded={showAllClasses}
              onClick={() => {
                setShowAllClasses((v) => !v);
                if (!showAllClasses) setShowAllPeriods(false);
              }}
              className="inline-flex items-center gap-1 font-medium text-slate-600 hover:text-[#1E3A5F] cursor-pointer"
            >
              {showAllClasses ? (
                <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
              ) : (
                <ChevronRight className="w-3.5 h-3.5" aria-hidden="true" />
              )}
              Xem cả {khdhAudit.totalClasses} lớp
            </button>
            <button
              type="button"
              aria-expanded={showAllPeriods}
              onClick={() => {
                setShowAllPeriods((v) => !v);
                if (!showAllPeriods) setShowAllClasses(false);
              }}
              className="inline-flex items-center gap-1 font-medium text-slate-600 hover:text-[#1E3A5F] cursor-pointer"
            >
              {showAllPeriods ? (
                <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
              ) : (
                <ChevronRight className="w-3.5 h-3.5" aria-hidden="true" />
              )}
              Xem toàn bộ {processedRows.length} tiết
            </button>
          </div>
        </div>

        {/* Instant spot-check results */}
        {spotQuery.trim() && (
          <div className="border-t border-slate-100 pt-3 space-y-2.5">
            {spotMatches.length === 0 ? (
              <p className="text-xs text-slate-500">Không tìm thấy lớp khớp &ldquo;{spotQuery}&rdquo;.</p>
            ) : (
              spotMatches.map((item) => (
                <div
                  key={item.lopday}
                  className="rounded-md border border-slate-200 bg-slate-50/60 p-3 space-y-2"
                >
                  <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="font-mono font-bold text-[#1E3A5F]">{item.lopday}</span>
                      {item.tenLopBaoCao !== item.lopday && (
                        <span className="font-mono text-slate-400">({item.tenLopBaoCao})</span>
                      )}
                      <span className="text-slate-500">· {item.teachers.join(', ')}</span>
                    </div>
                    <div className="font-mono tabular-nums">
                      <span className="text-slate-600">
                        Mốc {item.mocTuanTruoc} + {item.reportedCount} = <strong>{item.tietCuoiMoi}</strong>
                      </span>
                      <span
                        className={`ml-2 font-sans font-semibold ${
                          item.verdict === 'valid'
                            ? 'text-emerald-700'
                            : item.verdict === 'missing_milestone'
                            ? 'text-amber-700'
                            : 'text-rose-700'
                        }`}
                      >
                        {item.verdict === 'valid'
                          ? '· Đúng'
                          : item.verdict === 'missing_milestone'
                          ? '· Chưa có mốc cũ'
                          : '· Lệch'}
                      </span>
                    </div>
                  </div>
                  <div className="divide-y divide-slate-200/70 bg-white border border-slate-200 rounded text-xs">
                    {item.rows.map((r) => (
                      <div key={r.id} className="px-3 py-1.5 flex flex-wrap items-center justify-between gap-2">
                        <span className="font-mono text-slate-600">
                          {formatWeekdayLabel(r.thutrongtuan)} ({r.ngayThucHien}) · {formatSessionLabel(r.buoihoc)} T{r.tiethoc} · {r.emailgvxeploai.split('@')[0]}
                        </span>
                        <span className="font-mono tabular-nums font-semibold text-slate-900">
                          {r.tietkhdh === '' ? r.trang_thai_bao_cao : `Tiết ${r.tietkhdh}`}
                        </span>
                      </div>
                    ))}
                  </div>
                </div>
              ))
            )}
          </div>
        )}

        {/* Optional full 71-class KHDH audit table */}
        {showAllClasses && (
          <div className="pt-3 border-t border-slate-200">
            <KhdhAuditPanel
              audit={khdhAudit}
              selectedWeek={selectedWeek}
              onUpdateClassMilestone={onUpdateClassMilestone}
            />
          </div>
        )}

        {/* Optional full 178-period table for manual override on any row */}
        {showAllPeriods && (
          <div className="pt-3 border-t border-slate-200 space-y-2.5">
            <div className="flex items-center justify-between gap-3">
              <span className="text-xs font-semibold text-slate-700">
                Toàn bộ tiết Tuần {selectedWeek} ({filteredAllPeriods.length} tiết)
              </span>
              <input
                type="text"
                placeholder="Lọc lớp, GV, tên bài..."
                value={allPeriodsQuery}
                onChange={(e) => setAllPeriodsQuery(e.target.value)}
                className="px-2.5 py-1 text-xs border border-slate-200 rounded w-56"
              />
            </div>
            <div className="overflow-x-auto max-h-[420px] grid-scroll border border-slate-200 rounded">
              <table className="w-full text-xs">
                <thead className="sticky top-0 bg-slate-50 text-slate-600 border-b border-slate-200">
                  <tr>
                    <th className="text-left font-medium px-3 py-2">Thời gian</th>
                    <th className="text-left font-medium px-3 py-2">Lớp</th>
                    <th className="text-left font-medium px-3 py-2">GV</th>
                    <th className="text-right font-medium px-3 py-2">Tiết KHDH</th>
                    <th className="text-left font-medium px-3 py-2">Nội dung bài học</th>
                    <th className="text-left font-medium px-3 py-2">Chốt tay</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredAllPeriods.map((r) => (
                    <tr key={r.id} className="hover:bg-slate-50">
                      <td className="px-3 py-1.5 whitespace-nowrap font-mono tabular-nums text-slate-600">
                        T{r.thutrongtuan} · {r.ngayThucHien} · {r.buoihoc === 1 ? 'S' : 'C'}T{r.tiethoc}
                      </td>
                      <td className="px-3 py-1.5 font-mono font-semibold text-[#1E3A5F] whitespace-nowrap">
                        {r.lopday}
                      </td>
                      <td className="px-3 py-1.5 text-slate-600 whitespace-nowrap">
                        {r.emailgvxeploai.split('@')[0]}
                      </td>
                      <td className="px-3 py-1.5 text-right font-mono tabular-nums font-bold text-slate-900">
                        {r.tietkhdh === '' ? '—' : r.tietkhdh}
                      </td>
                      <td className="px-3 py-1.5 text-slate-700 max-w-[300px] truncate" title={r.tenbaihoc}>
                        {r.tenbaihoc || '—'}
                      </td>
                      <td className="px-3 py-1.5 whitespace-nowrap">
                        <select
                          aria-label={`Chốt trạng thái ${r.Title}`}
                          value={r.chot_trang_thai}
                          onChange={(e) => onSetRowOverride(r.id, e.target.value as OverrideStatus)}
                          className="text-[11px] border border-slate-200 rounded px-1.5 py-0.5 bg-white"
                        >
                          <option value="auto">Tự động</option>
                          <option value="force_off">Nghỉ</option>
                          <option value="force_on">Tính tiết</option>
                        </select>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </section>

      {/* Single clear primary CTA */}
      <div className="flex items-center justify-end">
        <button
          type="button"
          onClick={onNextStep}
          className="inline-flex items-center gap-2 px-5 py-2.5 text-sm font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded-md cursor-pointer transition-colors"
        >
          Tiếp tục: Copy cho 8 GV
          <ArrowRight className="w-4 h-4" aria-hidden="true" />
        </button>
      </div>
    </div>
  );
}
