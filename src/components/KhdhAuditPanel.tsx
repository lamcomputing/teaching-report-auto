import React, { useMemo, useState } from 'react';
import { AlertTriangle, CheckCircle2, ChevronDown, ChevronRight, Search } from 'lucide-react';
import { KhdhAuditSummary } from '../lib/khdhAudit';
import { formatSessionLabel, formatWeekdayLabel } from '../lib/normalizers';

interface KhdhAuditPanelProps {
  audit: KhdhAuditSummary;
  selectedWeek: number;
  onUpdateClassMilestone: (lopday: string, newBaseTiet: number) => void;
}

export function KhdhAuditPanel({
  audit,
  selectedWeek,
  onUpdateClassMilestone,
}: KhdhAuditPanelProps) {
  const [filter, setFilter] = useState<'all' | 'attention' | 'multi'>('all');
  const [search, setSearch] = useState('');
  const [expandedClass, setExpandedClass] = useState<string | null>(null);

  const visibleItems = useMemo(() => {
    const q = search.trim().toLowerCase();
    return audit.items.filter((item) => {
      if (filter === 'attention' && item.verdict === 'valid') return false;
      if (filter === 'multi' && !item.isMultiTeacher) return false;
      if (q) {
        const hay = `${item.lopday} ${item.tenLopBaoCao} ${item.teachers.join(' ')}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [audit.items, filter, search]);

  const allValid = audit.errorClasses === 0 && audit.missingMilestoneClasses === 0;

  return (
    <div className="space-y-4">
      {/* Clear verdict banner */}
      <div
        className={`rounded-lg border p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-4 ${
          audit.errorClasses > 0
            ? 'bg-rose-50 border-rose-200 text-rose-950'
            : audit.missingMilestoneClasses > 0
            ? 'bg-amber-50 border-amber-200 text-amber-950'
            : 'bg-emerald-50 border-emerald-200 text-emerald-950'
        }`}
      >
        <div className="flex items-start gap-3">
          {allValid ? (
            <CheckCircle2 className="w-5 h-5 text-emerald-700 shrink-0 mt-0.5" aria-hidden="true" />
          ) : (
            <AlertTriangle className="w-5 h-5 text-amber-700 shrink-0 mt-0.5" aria-hidden="true" />
          )}
          <div className="space-y-1">
            <div className="text-sm font-semibold">
              {allValid
                ? `Tất cả ${audit.validClasses}/${audit.totalClasses} lớp có số tiết KHDH ĐÚNG hoàn toàn`
                : `${audit.validClasses}/${audit.totalClasses} lớp ĐÚNG · ${
                    audit.missingMilestoneClasses > 0
                      ? `${audit.missingMilestoneClasses} lớp cần nhập mốc tuần trước`
                      : `${audit.errorClasses} lớp lệch dãy số`
                  }`}
            </div>
            <p className="text-xs opacity-90">
              Hệ thống tự đối chiếu 3 quy tắc cho mọi lớp: (1) Mốc tuần trước + Số tiết dạy = Tiết cuối tuần {selectedWeek}; (2) Dãy số liên tục không trùng/nhảy cóc kể cả {audit.multiTeacherClasses} lớp có nhiều GV dạy chung; (3) Tiết Nghỉ/Trống không tiêu hao số tiết.
            </p>
          </div>
        </div>
        <div className="flex items-center gap-4 text-xs font-mono tabular-nums shrink-0">
          <div>
            <span className="opacity-70">Lỗi dãy số:</span>{' '}
            <strong className={audit.errorClasses === 0 ? 'text-emerald-800' : 'text-rose-800'}>
              {audit.errorClasses}
            </strong>
          </div>
          <div>
            <span className="opacity-70">Nhiều GV nối tiếp:</span>{' '}
            <strong className="text-emerald-800">
              {audit.multiTeacherAllContinuous ? 'Đúng' : 'Lỗi'} ({audit.multiTeacherClasses})
            </strong>
          </div>
        </div>
      </div>

      {/* Simple filter bar */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="p-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-md" role="tablist">
            <button
              type="button"
              role="tab"
              aria-selected={filter === 'all'}
              onClick={() => setFilter('all')}
              className={`px-3 py-1 text-xs font-medium rounded cursor-pointer ${
                filter === 'all' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
              }`}
            >
              Tất cả ({audit.totalClasses} lớp)
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={filter === 'attention'}
              onClick={() => setFilter('attention')}
              className={`px-3 py-1 text-xs font-medium rounded cursor-pointer ${
                filter === 'attention' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
              }`}
            >
              Cần xử lý ({audit.missingMilestoneClasses + audit.errorClasses})
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={filter === 'multi'}
              onClick={() => setFilter('multi')}
              className={`px-3 py-1 text-xs font-medium rounded cursor-pointer ${
                filter === 'multi' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
              }`}
            >
              Lớp nhiều GV ({audit.multiTeacherClasses})
            </button>
          </div>

          <div className="relative">
            <Search
              className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2"
              aria-hidden="true"
            />
            <input
              type="text"
              aria-label="Tìm lớp cần kiểm tra KHDH"
              placeholder="Tìm lớp hoặc GV..."
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              className="pl-8 pr-3 py-1.5 text-xs border border-slate-200 rounded-md w-52"
            />
          </div>
        </div>

        <div className="overflow-x-auto max-h-[540px] grid-scroll">
          <table className="w-full text-xs">
            <thead className="sticky top-0 z-10 bg-slate-50 text-slate-600 border-b border-slate-200">
              <tr>
                <th className="w-8 px-2 py-2.5" aria-label="Mở rộng" />
                <th className="text-left font-medium px-3 py-2.5">Lớp &amp; Giáo viên</th>
                <th className="text-right font-medium px-3 py-2.5 whitespace-nowrap">Mốc tuần trước</th>
                <th className="text-right font-medium px-3 py-2.5 whitespace-nowrap">+ Tiết dạy</th>
                <th className="text-left font-medium px-3 py-2.5">Dãy tiết KHDH tuần {selectedWeek}</th>
                <th className="text-right font-medium px-3 py-2.5 whitespace-nowrap">Mốc mới</th>
                <th className="text-left font-medium px-4 py-2.5 whitespace-nowrap">Kết luận</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {visibleItems.map((item) => {
                const isExpanded = expandedClass === item.lopday;
                const rowBg =
                  item.verdict === 'error'
                    ? 'bg-rose-50/50'
                    : item.verdict === 'missing_milestone'
                    ? 'bg-amber-50/50'
                    : 'hover:bg-slate-50/70';

                return (
                  <React.Fragment key={item.lopday}>
                    <tr className={rowBg}>
                      <td className="px-2 py-2 text-center">
                        <button
                          type="button"
                          aria-expanded={isExpanded}
                          aria-label={`Xem chi tiết từng tiết của lớp ${item.lopday}`}
                          onClick={() => setExpandedClass(isExpanded ? null : item.lopday)}
                          className="p-1 text-slate-500 hover:text-slate-900 cursor-pointer rounded"
                        >
                          {isExpanded ? (
                            <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
                          ) : (
                            <ChevronRight className="w-3.5 h-3.5" aria-hidden="true" />
                          )}
                        </button>
                      </td>
                      <td className="px-3 py-2 whitespace-nowrap">
                        <div className="flex items-center gap-1.5">
                          <span className="font-mono font-semibold text-[#1E3A5F]">{item.lopday}</span>
                          {item.tenLopBaoCao !== item.lopday && (
                            <span className="text-[11px] font-mono text-slate-400">({item.tenLopBaoCao})</span>
                          )}
                        </div>
                        <div className="text-[11px] text-slate-500">
                          {item.teachers.join(', ')}
                          {item.isMultiTeacher ? ' · nhiều GV' : ''}
                        </div>
                      </td>
                      <td className="px-3 py-2 text-right whitespace-nowrap">
                        <input
                          type="number"
                          min={0}
                          aria-label={`Sửa mốc tuần trước lớp ${item.lopday}`}
                          value={item.mocTuanTruoc}
                          onChange={(e) =>
                            onUpdateClassMilestone(item.lopday, Math.max(0, Number(e.target.value) || 0))
                          }
                          className={`w-16 text-right px-2 py-1 font-mono tabular-nums rounded border bg-white ${
                            item.mocTuanTruoc <= 0
                              ? 'border-amber-400 text-amber-800 font-semibold'
                              : 'border-slate-200 text-slate-800'
                          }`}
                        />
                      </td>
                      <td className="px-3 py-2 text-right font-mono tabular-nums whitespace-nowrap">
                        <span className="text-emerald-700 font-semibold">+{item.reportedCount}</span>
                        {item.absentCount > 0 && (
                          <span className="text-amber-700 ml-1.5">({item.absentCount} nghỉ)</span>
                        )}
                        {item.blankCount > 0 && (
                          <span className="text-rose-700 ml-1.5">({item.blankCount} trống)</span>
                        )}
                      </td>
                      <td className="px-3 py-2 font-mono tabular-nums text-slate-800">
                        {item.actualSequence.length > 0 ? (
                          <span>{item.actualSequence.join(' → ')}</span>
                        ) : (
                          <span className="text-slate-400 font-sans">Không tăng tiết (giữ nguyên mốc cũ)</span>
                        )}
                      </td>
                      <td className="px-3 py-2 text-right font-mono tabular-nums font-bold text-slate-900 whitespace-nowrap">
                        {item.tietCuoiMoi}
                      </td>
                      <td className="px-4 py-2 whitespace-nowrap">
                        {item.verdict === 'valid' && (
                          <span className="text-emerald-700 font-medium">
                            Đúng ({item.mocTuanTruoc} + {item.reportedCount} = {item.tietCuoiMoi})
                          </span>
                        )}
                        {item.verdict === 'missing_milestone' && (
                          <span className="text-amber-800 font-semibold">Nhập mốc cũ bên trái</span>
                        )}
                        {item.verdict === 'error' && (
                          <span className="text-rose-700 font-semibold">{item.reasons[0]}</span>
                        )}
                      </td>
                    </tr>

                    {isExpanded && (
                      <tr className="bg-slate-50/80">
                        <td colSpan={7} className="px-10 py-3">
                          <div className="text-[11px] font-semibold text-slate-700 mb-2">
                            Lịch trình chạy số tiết lớp {item.lopday} trong Tuần {selectedWeek} (sắp theo Thứ → Buổi → Tiết):
                          </div>
                          <div className="divide-y divide-slate-200/70 border border-slate-200 rounded bg-white">
                            {item.rows.map((r) => (
                              <div
                                key={r.id}
                                className="px-3 py-2 flex flex-wrap items-center justify-between gap-2 text-xs"
                              >
                                <div className="flex items-center gap-3">
                                  <span className="font-mono text-slate-600">
                                    {formatWeekdayLabel(r.thutrongtuan)} ({r.ngayThucHien}) ·{' '}
                                    {formatSessionLabel(r.buoihoc)} T{r.tiethoc}
                                  </span>
                                  <span className="font-mono text-slate-500">{r.emailgvxeploai.split('@')[0]}</span>
                                  <span className="text-slate-700 truncate max-w-[340px]">
                                    {r.tenbaihoc || '—'}
                                  </span>
                                </div>
                                <div className="flex items-center gap-3 font-mono tabular-nums">
                                  <span
                                    className={
                                      r.trang_thai_bao_cao === 'Có báo cáo'
                                        ? 'text-emerald-700 font-medium font-sans'
                                        : r.trang_thai_bao_cao === 'Nghỉ'
                                        ? 'text-amber-700 font-medium font-sans'
                                        : 'text-rose-700 font-medium font-sans'
                                    }
                                  >
                                    {r.trang_thai_bao_cao}
                                  </span>
                                  <span className="font-bold text-slate-900 min-w-[54px] text-right">
                                    {r.tietkhdh === '' ? 'Trống' : `Tiết ${r.tietkhdh}`}
                                  </span>
                                </div>
                              </div>
                            ))}
                          </div>
                        </td>
                      </tr>
                    )}
                  </React.Fragment>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}
