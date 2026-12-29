import { useMemo, useState } from 'react';
import { AlertTriangle, Download, Lock, RotateCcw } from 'lucide-react';
import { SnapshotRecord, WeekKpis } from '../types';
import { computeHistoryStats } from '../lib/engine';
import { exportHistoryJson, exportHistoryWorkbook } from '../lib/exporters';
import { formatSessionLabel } from '../lib/normalizers';

interface HistoryViewProps {
  selectedWeek: number;
  kpis: WeekKpis;
  snapshots: SnapshotRecord[];
  onLockCurrentWeek: (ghiChu: string) => void;
  onRollbackSnapshot: (snapshotId: string) => void;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'error') => void;
}

type HistoryTab = 'snapshots' | 'absences' | 'stats';

export function HistoryView({
  selectedWeek,
  kpis,
  snapshots,
  onLockCurrentWeek,
  onRollbackSnapshot,
}: HistoryViewProps) {
  const [subTab, setSubTab] = useState<HistoryTab>('snapshots');
  const [noteInput, setNoteInput] = useState('');
  const [confirmDuplicateModal, setConfirmDuplicateModal] = useState(false);
  const [absenceSearch, setAbsenceSearch] = useState('');

  const alreadyLockedWeek = snapshots.some((s) => s.tuanhoc === selectedWeek);
  const stats = useMemo(() => computeHistoryStats(snapshots), [snapshots]);

  const filteredAbsences = useMemo(() => {
    const q = absenceSearch.trim().toLowerCase();
    return stats.absentEntries.filter((item) =>
      q
        ? `${item.lopday} ${item.email} ${item.lyDo} ${item.ngayThucHien}`.toLowerCase().includes(q)
        : true
    );
  }, [stats.absentEntries, absenceSearch]);

  const handleLockClick = () => {
    if (alreadyLockedWeek) {
      setConfirmDuplicateModal(true);
      return;
    }
    onLockCurrentWeek(noteInput.trim());
    setNoteInput('');
  };

  const handleConfirmRelock = () => {
    onLockCurrentWeek(noteInput.trim() || `Chốt lại tuần ${selectedWeek}`);
    setNoteInput('');
    setConfirmDuplicateModal(false);
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row md:items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">
            Lịch sử &amp; Chốt mốc tiết KHDH
          </h1>
          <p className="text-sm text-slate-600 mt-1">
            Lưu vết kiểm toán (<span className="font-mono">lich_su_db</span>), cập nhật{' '}
            <span className="font-mono">moc_tietkhdh</span> bằng MAX(tietkhdh) của tiết Có báo cáo; lớp nghỉ cả tuần giữ nguyên mốc cũ.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            disabled={snapshots.length === 0}
            onClick={() => exportHistoryWorkbook(snapshots)}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md disabled:opacity-40 cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" aria-hidden="true" />
            Xuất Excel lịch sử
          </button>
          <button
            type="button"
            disabled={snapshots.length === 0}
            onClick={() => exportHistoryJson(snapshots)}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md disabled:opacity-40 cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" aria-hidden="true" />
            Xuất JSON
          </button>
        </div>
      </div>

      {/* Lock Current Week Box */}
      <div className="bg-white border border-slate-200 rounded-lg p-5">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="space-y-1">
            <h2 className="text-sm font-semibold text-slate-900">
              Chốt dữ liệu Tuần {selectedWeek} &amp; cập nhật mốc <span className="font-mono">moc_tietkhdh</span>
            </h2>
            <p className="text-xs text-slate-600 font-mono tabular-nums">
              {kpis.totalPeriods} tiết · {kpis.reportedCount} Có báo cáo · {kpis.absentCount} Nghỉ · {kpis.blankCount} Trống
            </p>
            {alreadyLockedWeek && (
              <p className="text-xs text-amber-800 flex items-center gap-1.5 font-medium">
                <AlertTriangle className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                Tuần {selectedWeek} đã từng được chốt. Hệ thống sẽ yêu cầu xác nhận trước khi chốt lại để tránh cộng đè mốc.
              </p>
            )}
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <input
              type="text"
              aria-label="Ghi chú khi chốt tuần"
              placeholder="Ghi chú đợt chốt (tùy chọn)..."
              value={noteInput}
              onChange={(e) => setNoteInput(e.target.value)}
              className="px-3 py-2 text-xs border border-slate-200 rounded-md w-60 bg-white"
            />
            <button
              type="button"
              onClick={handleLockClick}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded-md cursor-pointer whitespace-nowrap"
            >
              <Lock className="w-3.5 h-3.5" aria-hidden="true" />
              Chốt tuần {selectedWeek}
            </button>
          </div>
        </div>
      </div>

      {/* Sub Tabs */}
      <div className="flex items-center gap-1 p-1 bg-slate-200/70 rounded-lg w-fit" role="tablist">
        {[
          { id: 'snapshots', label: `Lịch sử chốt (${snapshots.length})` },
          { id: 'absences', label: `Buổi nghỉ cả năm (${stats.absentEntries.length})` },
          { id: 'stats', label: 'Thống kê GV & Lớp' },
        ].map((t) => (
          <button
            key={t.id}
            type="button"
            role="tab"
            aria-selected={subTab === t.id}
            onClick={() => setSubTab(t.id as HistoryTab)}
            className={`px-3.5 py-1.5 text-xs font-medium rounded-md whitespace-nowrap cursor-pointer ${
              subTab === t.id ? 'bg-white text-[#1E3A5F] shadow-sm' : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            {t.label}
          </button>
        ))}
      </div>

      {/* SNAPSHOTS */}
      {subTab === 'snapshots' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          {snapshots.length === 0 ? (
            <div className="p-10 text-center text-sm text-slate-500">
              Chưa có bản chốt tuần nào. Bấm <strong>Chốt tuần {selectedWeek}</strong> ở trên để lưu snapshot đầu tiên và cập nhật <span className="font-mono">moc_tietkhdh</span>.
            </div>
          ) : (
            <div className="overflow-x-auto grid-scroll">
              <table className="w-full text-xs">
                <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                  <tr>
                    <th className="text-left font-medium px-4 py-2.5">Tuần</th>
                    <th className="text-left font-medium px-3 py-2.5">Thời điểm chốt</th>
                    <th className="text-right font-medium px-3 py-2.5">Tổng tiết</th>
                    <th className="text-right font-medium px-3 py-2.5">Có BC</th>
                    <th className="text-right font-medium px-3 py-2.5">Nghỉ</th>
                    <th className="text-right font-medium px-3 py-2.5">Trống</th>
                    <th className="text-right font-medium px-3 py-2.5">Lớp tăng mốc</th>
                    <th className="text-right font-medium px-3 py-2.5">Giữ mốc cũ</th>
                    <th className="text-left font-medium px-3 py-2.5">Ghi chú</th>
                    <th className="text-right font-medium px-4 py-2.5">Khôi phục</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {[...snapshots].reverse().map((snap) => (
                    <tr key={snap.id} className="hover:bg-slate-50/70">
                      <td className="px-4 py-2.5 font-mono font-semibold text-slate-900">
                        Tuần {snap.tuanhoc}
                      </td>
                      <td className="px-3 py-2.5 font-mono text-slate-600 whitespace-nowrap">
                        {new Date(snap.ngay_chot_lich_su).toLocaleString('vi-VN')}
                      </td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums">{snap.summary.totalPeriods}</td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums text-emerald-700 font-medium">
                        {snap.summary.reportedCount}
                      </td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums text-amber-700">
                        {snap.summary.absentCount}
                      </td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums text-rose-700">
                        {snap.summary.blankCount}
                      </td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums text-slate-900">
                        {snap.summary.classesUpdated}
                      </td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums text-slate-600">
                        {snap.summary.classesUnchanged}
                      </td>
                      <td className="px-3 py-2.5 text-slate-700 max-w-[200px] truncate">{snap.ghiChu}</td>
                      <td className="px-4 py-2.5 text-right whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => onRollbackSnapshot(snap.id)}
                          className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-rose-700 bg-rose-50 hover:bg-rose-100 rounded cursor-pointer"
                        >
                          <RotateCcw className="w-3 h-3" aria-hidden="true" />
                          Rollback
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}

      {/* ABSENCES */}
      {subTab === 'absences' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="p-3 border-b border-slate-200 flex items-center justify-between gap-3">
            <input
              type="text"
              placeholder="Lọc theo lớp, GV, lý do nghỉ..."
              value={absenceSearch}
              onChange={(e) => setAbsenceSearch(e.target.value)}
              className="px-3 py-1.5 text-xs border border-slate-200 rounded-md w-72"
            />
            <span className="text-xs text-slate-500 font-mono tabular-nums">
              {filteredAbsences.length} tiết nghỉ
            </span>
          </div>
          {filteredAbsences.length === 0 ? (
            <div className="p-10 text-center text-sm text-slate-500">
              Chưa có bản ghi buổi nghỉ trong lịch sử đã chốt.
            </div>
          ) : (
            <div className="overflow-x-auto grid-scroll">
              <table className="w-full text-xs">
                <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                  <tr>
                    <th className="text-left font-medium px-4 py-2">Tuần</th>
                    <th className="text-left font-medium px-3 py-2">Ngày</th>
                    <th className="text-left font-medium px-3 py-2">Buổi / Tiết</th>
                    <th className="text-left font-medium px-3 py-2">Lớp</th>
                    <th className="text-left font-medium px-3 py-2">GV</th>
                    <th className="text-left font-medium px-4 py-2">Lý do nghỉ</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredAbsences.map((a, idx) => (
                    <tr key={`${a.tuanhoc}_${a.lopday}_${a.ngayThucHien}_${a.tiethoc}_${idx}`}>
                      <td className="px-4 py-2 font-mono">T{a.tuanhoc}</td>
                      <td className="px-3 py-2 font-mono tabular-nums">{a.ngayThucHien}</td>
                      <td className="px-3 py-2">
                        {formatSessionLabel(a.buoihoc)} · T{a.tiethoc}
                      </td>
                      <td className="px-3 py-2 font-mono font-semibold text-[#1E3A5F]">{a.lopday}</td>
                      <td className="px-3 py-2 font-mono text-slate-600">{a.email.split('@')[0]}</td>
                      <td className="px-4 py-2 text-amber-900">{a.lyDo}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}

      {/* STATS */}
      {subTab === 'stats' && (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 items-start">
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 font-semibold text-sm text-slate-900">
              Thống kê theo Giáo viên (từ lịch sử đã chốt)
            </div>
            <table className="w-full text-xs">
              <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                <tr>
                  <th className="text-left font-medium px-4 py-2">Email GV</th>
                  <th className="text-right font-medium px-3 py-2">Thực dạy</th>
                  <th className="text-right font-medium px-3 py-2">Nghỉ</th>
                  <th className="text-right font-medium px-4 py-2">Trống</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {stats.byTeacher.length === 0 ? (
                  <tr>
                    <td colSpan={4} className="px-4 py-8 text-center text-slate-500">
                      Chốt ít nhất 1 tuần để xem thống kê.
                    </td>
                  </tr>
                ) : (
                  stats.byTeacher.map((t) => (
                    <tr key={t.email}>
                      <td className="px-4 py-2 font-mono">{t.email}</td>
                      <td className="px-3 py-2 text-right font-mono tabular-nums text-emerald-700 font-medium">
                        {t.reported}
                      </td>
                      <td className="px-3 py-2 text-right font-mono tabular-nums text-amber-700">{t.absent}</td>
                      <td className="px-4 py-2 text-right font-mono tabular-nums text-rose-700">{t.blank}</td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>

          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 font-semibold text-sm text-slate-900">
              Thống kê theo Lớp DB (từ lịch sử đã chốt)
            </div>
            <div className="max-h-[420px] overflow-y-auto grid-scroll">
              <table className="w-full text-xs">
                <thead className="sticky top-0 bg-slate-50 text-slate-600 border-b border-slate-200">
                  <tr>
                    <th className="text-left font-medium px-4 py-2">Lớp DB</th>
                    <th className="text-right font-medium px-3 py-2">Thực dạy</th>
                    <th className="text-right font-medium px-3 py-2">Nghỉ</th>
                    <th className="text-right font-medium px-4 py-2">Mốc cuối</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {stats.byClass.length === 0 ? (
                    <tr>
                      <td colSpan={4} className="px-4 py-8 text-center text-slate-500">
                        Chốt ít nhất 1 tuần để xem thống kê.
                      </td>
                    </tr>
                  ) : (
                    stats.byClass.map((c) => (
                      <tr key={c.lopday}>
                        <td className="px-4 py-1.5 font-mono font-semibold text-[#1E3A5F]">{c.lopday}</td>
                        <td className="px-3 py-1.5 text-right font-mono tabular-nums text-emerald-700">
                          {c.reported}
                        </td>
                        <td className="px-3 py-1.5 text-right font-mono tabular-nums text-amber-700">
                          {c.absent}
                        </td>
                        <td className="px-4 py-1.5 text-right font-mono tabular-nums text-slate-900 font-medium">
                          {c.lastTiet || '—'}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* Confirm duplicate lock dialog */}
      {confirmDuplicateModal && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/40 flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="dup-lock-title"
        >
          <div className="bg-white rounded-lg border border-slate-200 shadow-lg max-w-md w-full p-5 space-y-4">
            <div className="flex items-start gap-3">
              <AlertTriangle className="w-5 h-5 text-amber-600 shrink-0 mt-0.5" aria-hidden="true" />
              <div>
                <h3 id="dup-lock-title" className="text-sm font-bold text-slate-900">
                  Tuần {selectedWeek} đã từng được chốt
                </h3>
                <p className="text-xs text-slate-600 mt-1">
                  Việc chốt lại sẽ ghi thêm 1 snapshot mới và cập nhật lại{' '}
                  <span className="font-mono">moc_tietkhdh</span>. Bạn có chắc muốn tiếp tục? (Khuyến nghị Rollback bản cũ nếu muốn tính lại từ đầu.)
                </p>
              </div>
            </div>
            <div className="flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setConfirmDuplicateModal(false)}
                className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
              >
                Hủy
              </button>
              <button
                type="button"
                onClick={handleConfirmRelock}
                className="px-3 py-1.5 text-xs font-semibold text-white bg-amber-700 hover:bg-amber-800 rounded-md cursor-pointer"
              >
                Vẫn chốt lại
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
