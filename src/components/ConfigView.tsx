import React, { useMemo, useRef, useState } from 'react';
import { Download, Plus, RotateCcw, Trash2, Upload } from 'lucide-react';
import {
  ClassMapping,
  MilestoneRecord,
  ReportSourceConfig,
  TeacherAccount,
  TkbEntry,
  WeekSchedule,
} from '../types';
import {
  exportMilestonesCsv,
  exportMilestonesExcel,
  exportMilestonesJson,
  exportTkbExcel,
  parseMilestonesFile,
  parseTkbFile,
} from '../lib/exporters';
import { formatSessionLabel, formatWeekdayLabel, normalizeClassName, normalizeDateDDMMYYYY } from '../lib/normalizers';

interface ConfigViewProps {
  teachers: TeacherAccount[];
  tkb: TkbEntry[];
  classMappings: ClassMapping[];
  ignoredClasses: string[];
  weekSchedules: WeekSchedule[];
  reportSources: ReportSourceConfig[];
  milestones: MilestoneRecord[];
  onUpdateTkb: (tkb: TkbEntry[]) => void;
  onUpdateMappings: (mappings: ClassMapping[]) => void;
  onUpdateIgnored: (ignored: string[]) => void;
  onUpdateWeeks: (weeks: WeekSchedule[]) => void;
  onUpdateSources: (sources: ReportSourceConfig[]) => void;
  onUpdateMilestones: (milestones: MilestoneRecord[]) => void;
  onResetDefaults: () => void;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'error') => void;
}

type ConfigSection = 'tkb' | 'mapping' | 'weeks' | 'sources' | 'milestones';

export function ConfigView({
  teachers,
  tkb,
  classMappings,
  ignoredClasses,
  weekSchedules,
  reportSources,
  milestones,
  onUpdateTkb,
  onUpdateMappings,
  onUpdateIgnored,
  onUpdateWeeks,
  onUpdateSources,
  onUpdateMilestones,
  onResetDefaults,
  onNotify,
}: ConfigViewProps) {
  const [section, setSection] = useState<ConfigSection>('tkb');
  const [tkbTeacherFilter, setTkbTeacherFilter] = useState<string>('ALL');
  const [tkbSearch, setTkbSearch] = useState('');
  const [milestoneSearch, setMilestoneSearch] = useState('');
  const [newIgnored, setNewIgnored] = useState('');
  const [newMapDb, setNewMapDb] = useState('');
  const [newMapRep, setNewMapRep] = useState('');
  const [newSourceKey, setNewSourceKey] = useState('');
  const [newSourceLabel, setNewSourceLabel] = useState('');
  const [newWeekNum, setNewWeekNum] = useState('');
  const [newWeekDate, setNewWeekDate] = useState('');
  const [newTkbRow, setNewTkbRow] = useState({
    email: teachers[0]?.email ?? '',
    thutrongtuan: 2,
    buoihoc: 1 as 1 | 2,
    tiethoc: 1,
    lopday: '',
    nguon_mac_dinh: 'THCS_2',
  });

  const tkbFileRef = useRef<HTMLInputElement>(null);
  const msFileRef = useRef<HTMLInputElement>(null);

  const teacherStats = useMemo(() => {
    return teachers.map((t) => {
      const periods = tkb.filter((x) => x.emailgvbaogiang.toLowerCase() === t.email.toLowerCase());
      const sessions = new Set(periods.map((x) => `${x.thutrongtuan}|${x.buoihoc}|${x.lopday}`));
      return {
        ...t,
        actualSessions: sessions.size,
        actualPeriods: periods.length,
      };
    });
  }, [teachers, tkb]);

  const totalUniqueClasses = useMemo(() => new Set(tkb.map((x) => x.lopday.toUpperCase())).size, [tkb]);
  const totalSessions = useMemo(
    () => new Set(tkb.map((x) => `${x.emailgvbaogiang}|${x.thutrongtuan}|${x.buoihoc}|${x.lopday}`)).size,
    [tkb]
  );

  const filteredTkb = useMemo(() => {
    const q = tkbSearch.trim().toLowerCase();
    return tkb
      .filter((x) => (tkbTeacherFilter === 'ALL' ? true : x.emailgvbaogiang === tkbTeacherFilter))
      .filter((x) =>
        q ? x.lopday.toLowerCase().includes(q) || x.emailgvbaogiang.toLowerCase().includes(q) : true
      )
      .sort((a, b) => a.thutrongtuan - b.thutrongtuan || a.buoihoc - b.buoihoc || a.tiethoc - b.tiethoc);
  }, [tkb, tkbTeacherFilter, tkbSearch]);

  const filteredMilestones = useMemo(() => {
    const q = milestoneSearch.trim().toLowerCase();
    return milestones
      .filter((m) => (q ? m.lopday.toLowerCase().includes(q) || m.ghi_chu.toLowerCase().includes(q) : true))
      .sort((a, b) => a.lopday.localeCompare(b.lopday, 'vi'));
  }, [milestones, milestoneSearch]);

  const handleImportTkb = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const entries = await parseTkbFile(file);
      if (entries.length === 0) {
        onNotify('Không tìm thấy dòng TKB hợp lệ trong file.', 'error');
        return;
      }
      onUpdateTkb(entries);
      onNotify(`Đã nhập ${entries.length} dòng TKB từ ${file.name}.`, 'success');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Lỗi đọc file TKB.', 'error');
    }
  };

  const handleImportMilestones = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const list = await parseMilestonesFile(file);
      if (list.length === 0) {
        onNotify('Không tìm thấy mốc tietkhdh hợp lệ.', 'error');
        return;
      }
      onUpdateMilestones(list);
      onNotify(`Đã nhập ${list.length} mốc tietkhdh từ ${file.name}.`, 'success');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Lỗi đọc file mốc tietkhdh.', 'error');
    }
  };

  const handleAddTkb = () => {
    const lop = newTkbRow.lopday.trim().toUpperCase();
    if (!lop) {
      onNotify('Vui lòng nhập mã lớp DB.', 'error');
      return;
    }
    const teacher = teachers.find((t) => t.email === newTkbRow.email);
    const entry: TkbEntry = {
      id: `tkb_${Date.now()}`,
      emailgvbaogiang: newTkbRow.email,
      tengvxeploai: teacher?.displayName ?? newTkbRow.email,
      thutrongtuan: newTkbRow.thutrongtuan,
      buoihoc: newTkbRow.buoihoc,
      tiethoc: newTkbRow.tiethoc,
      lopday: lop,
      nguon_mac_dinh: newTkbRow.nguon_mac_dinh,
    };
    onUpdateTkb([...tkb, entry]);
    setNewTkbRow((p) => ({ ...p, lopday: '' }));
    onNotify(`Đã thêm tiết ${lop} vào TKB.`, 'success');
  };

  const handleAddMapping = () => {
    const db = newMapDb.trim().toUpperCase();
    const rep = normalizeClassName(newMapRep);
    if (!db || !rep) {
      onNotify('Vui lòng nhập đủ lớp DB và tên lớp báo cáo.', 'error');
      return;
    }
    const filtered = classMappings.filter((m) => m.lopday_DB.toUpperCase() !== db);
    onUpdateMappings([...filtered, { lopday_DB: db, Ten_Lop_BaoCao: rep }]);
    setNewMapDb('');
    setNewMapRep('');
    onNotify(`Đã lưu ánh xạ ${db} ↔ ${rep}.`, 'success');
  };

  const handleAddIgnored = () => {
    const cls = normalizeClassName(newIgnored);
    if (!cls) return;
    if (ignoredClasses.includes(cls)) {
      onNotify(`Lớp ${cls} đã có trong danh sách bỏ qua.`, 'info');
      return;
    }
    onUpdateIgnored([...ignoredClasses, cls]);
    setNewIgnored('');
    onNotify(`Đã thêm lớp bỏ qua ${cls}.`, 'success');
  };

  const handleAddSource = () => {
    const key = newSourceKey.trim().toUpperCase().replace(/\s+/g, '_');
    const label = newSourceLabel.trim() || key;
    if (!key) return;
    if (reportSources.some((s) => s.key === key)) {
      onNotify(`Nguồn ${key} đã tồn tại.`, 'error');
      return;
    }
    onUpdateSources([
      ...reportSources,
      {
        key,
        label,
        description: 'Nguồn báo cáo mở rộng do người dùng thêm.',
        googleSheetUrl: '',
        enabled: true,
      },
    ]);
    setNewSourceKey('');
    setNewSourceLabel('');
    onNotify(`Đã thêm nguồn báo cáo ${key}.`, 'success');
  };

  const handleAddWeek = () => {
    const wNum = Number(newWeekNum);
    const normDate = normalizeDateDDMMYYYY(newWeekDate);
    if (!wNum || wNum < 1 || !normDate) {
      onNotify('Nhập số tuần hợp lệ và ngày Thứ 2 (dd/mm/yyyy hoặc yyyy-mm-dd).', 'error');
      return;
    }
    const filtered = weekSchedules.filter((w) => w.tuanhoc !== wNum);
    onUpdateWeeks(
      [...filtered, { tuanhoc: wNum, namhoc: 2026, ngayThu2: normDate, ghiChu: '' }].sort(
        (a, b) => a.tuanhoc - b.tuanhoc
      )
    );
    setNewWeekNum('');
    setNewWeekDate('');
    onNotify(`Đã lưu lịch tuần ${wNum} (${normDate}).`, 'success');
  };

  const sections: Array<{ id: ConfigSection; label: string }> = [
    { id: 'tkb', label: `TKB & 8 GV (${tkb.length})` },
    { id: 'mapping', label: `Ánh xạ (${classMappings.length}) & Bỏ qua (${ignoredClasses.length})` },
    { id: 'weeks', label: `Lịch tuần (${weekSchedules.length})` },
    { id: 'sources', label: `Nguồn BC (${reportSources.length})` },
    { id: 'milestones', label: `Mốc KHDH (${milestones.length})` },
  ];

  return (
    <div className="space-y-6">
      {/* Header row */}
      <div className="flex flex-col md:flex-row md:items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">Cấu hình hệ thống</h1>
          <p className="text-sm text-slate-600 mt-1">
            Trường THCS &amp; THPT M.V. Lômônôxốp · Năm học 2026–2027 · {teachers.length} giáo viên · {totalSessions}{' '}
            buổi · {tkb.length} tiết · {totalUniqueClasses} lớp DB
          </p>
        </div>
        <button
          type="button"
          onClick={onResetDefaults}
          className="inline-flex items-center gap-2 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
        >
          <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
          Khôi phục mặc định
        </button>
      </div>

      {/* Sub-section segmented bar */}
      <div className="flex items-center gap-1 p-1 bg-slate-200/70 rounded-lg overflow-x-auto" role="tablist">
        {sections.map((s) => (
          <button
            key={s.id}
            type="button"
            role="tab"
            aria-selected={section === s.id}
            onClick={() => setSection(s.id)}
            className={`px-3.5 py-2 text-xs font-medium rounded-md whitespace-nowrap shrink-0 transition-colors cursor-pointer ${
              section === s.id ? 'bg-white text-[#1E3A5F] shadow-sm' : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            {s.label}
          </button>
        ))}
      </div>

      {/* SECTION 1: TKB & TEACHERS */}
      {section === 'tkb' && (
        <div className="space-y-6">
          {/* Summary strip for 8 teachers */}
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between gap-4">
              <h2 className="text-sm font-semibold text-slate-900">Tổng hợp định mức 8 tài khoản giáo viên</h2>
              <span className="text-xs text-slate-500 font-mono tabular-nums">
                {totalSessions} buổi / {tkb.length} tiết / {totalUniqueClasses} lớp
              </span>
            </div>
            <div className="overflow-x-auto grid-scroll">
              <table className="w-full text-sm">
                <thead className="bg-slate-50 text-slate-600 text-xs border-b border-slate-200">
                  <tr>
                    <th className="text-left font-medium px-4 py-2.5">Email giáo viên</th>
                    <th className="text-left font-medium px-4 py-2.5">Tên hiển thị</th>
                    <th className="text-right font-medium px-4 py-2.5">Số buổi</th>
                    <th className="text-right font-medium px-4 py-2.5">Số tiết</th>
                    <th className="text-right font-medium px-4 py-2.5">Định mức chuẩn</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {teacherStats.map((t) => {
                    const matched =
                      t.actualSessions === t.expectedSessions && t.actualPeriods === t.expectedPeriods;
                    return (
                      <tr key={t.email} className="hover:bg-slate-50/70">
                        <td className="px-4 py-2 font-mono text-xs text-slate-800">{t.email}</td>
                        <td className="px-4 py-2 text-slate-700">{t.displayName}</td>
                        <td className="px-4 py-2 text-right font-mono tabular-nums text-slate-900">
                          {t.actualSessions}
                        </td>
                        <td className="px-4 py-2 text-right font-mono tabular-nums font-medium text-slate-900">
                          {t.actualPeriods}
                        </td>
                        <td className="px-4 py-2 text-right text-xs font-mono tabular-nums">
                          <span className={matched ? 'text-emerald-700' : 'text-amber-700'}>
                            {t.expectedSessions} buổi / {t.expectedPeriods} tiết
                          </span>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>

          {/* TKB Table & Controls */}
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="p-4 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-2">
                <select
                  aria-label="Lọc TKB theo giáo viên"
                  value={tkbTeacherFilter}
                  onChange={(e) => setTkbTeacherFilter(e.target.value)}
                  className="px-3 py-1.5 text-xs border border-slate-200 rounded-md bg-white text-slate-800"
                >
                  <option value="ALL">Tất cả giáo viên ({tkb.length} tiết)</option>
                  {teachers.map((t) => (
                    <option key={t.email} value={t.email}>
                      {t.email}
                    </option>
                  ))}
                </select>
                <input
                  type="text"
                  aria-label="Tìm lớp trong TKB"
                  placeholder="Tìm mã lớp..."
                  value={tkbSearch}
                  onChange={(e) => setTkbSearch(e.target.value)}
                  className="px-3 py-1.5 text-xs border border-slate-200 rounded-md w-44"
                />
              </div>
              <div className="flex items-center gap-2">
                <input
                  ref={tkbFileRef}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  className="hidden"
                  onChange={handleImportTkb}
                />
                <button
                  type="button"
                  onClick={() => tkbFileRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
                >
                  <Upload className="w-3.5 h-3.5" aria-hidden="true" />
                  Import Excel/CSV
                </button>
                <button
                  type="button"
                  onClick={() => exportTkbExcel(tkb)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
                >
                  <Download className="w-3.5 h-3.5" aria-hidden="true" />
                  Xuất TKB
                </button>
              </div>
            </div>

            {/* Quick Add Row */}
            <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-end gap-2">
              <div>
                <label className="block text-[11px] text-slate-500 mb-1">Email GV</label>
                <select
                  value={newTkbRow.email}
                  onChange={(e) => setNewTkbRow((p) => ({ ...p, email: e.target.value }))}
                  className="px-2 py-1.5 text-xs border border-slate-200 rounded bg-white"
                >
                  {teachers.map((t) => (
                    <option key={t.email} value={t.email}>
                      {t.email.split('@')[0]}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block text-[11px] text-slate-500 mb-1">Thứ</label>
                <select
                  value={newTkbRow.thutrongtuan}
                  onChange={(e) => setNewTkbRow((p) => ({ ...p, thutrongtuan: Number(e.target.value) }))}
                  className="px-2 py-1.5 text-xs border border-slate-200 rounded bg-white"
                >
                  {[2, 3, 4, 5, 6, 7].map((d) => (
                    <option key={d} value={d}>
                      Thứ {d}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block text-[11px] text-slate-500 mb-1">Buổi</label>
                <select
                  value={newTkbRow.buoihoc}
                  onChange={(e) => setNewTkbRow((p) => ({ ...p, buoihoc: Number(e.target.value) === 2 ? 2 : 1 }))}
                  className="px-2 py-1.5 text-xs border border-slate-200 rounded bg-white"
                >
                  <option value={1}>Sáng (1)</option>
                  <option value={2}>Chiều (2)</option>
                </select>
              </div>
              <div>
                <label className="block text-[11px] text-slate-500 mb-1">Tiết</label>
                <input
                  type="number"
                  min={1}
                  max={6}
                  value={newTkbRow.tiethoc}
                  onChange={(e) => setNewTkbRow((p) => ({ ...p, tiethoc: Number(e.target.value) || 1 }))}
                  className="px-2 py-1.5 text-xs border border-slate-200 rounded bg-white w-16 font-mono tabular-nums"
                />
              </div>
              <div>
                <label className="block text-[11px] text-slate-500 mb-1">Lớp DB</label>
                <input
                  type="text"
                  placeholder="vd: 10A1"
                  value={newTkbRow.lopday}
                  onChange={(e) => setNewTkbRow((p) => ({ ...p, lopday: e.target.value }))}
                  className="px-2 py-1.5 text-xs border border-slate-200 rounded bg-white w-24 font-mono"
                />
              </div>
              <div>
                <label className="block text-[11px] text-slate-500 mb-1">Nguồn mặc định</label>
                <select
                  value={newTkbRow.nguon_mac_dinh}
                  onChange={(e) => setNewTkbRow((p) => ({ ...p, nguon_mac_dinh: e.target.value }))}
                  className="px-2 py-1.5 text-xs border border-slate-200 rounded bg-white"
                >
                  {reportSources.map((s) => (
                    <option key={s.key} value={s.key}>
                      {s.key}
                    </option>
                  ))}
                </select>
              </div>
              <button
                type="button"
                onClick={handleAddTkb}
                className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                Thêm tiết
              </button>
            </div>

            <div className="overflow-x-auto max-h-[420px] grid-scroll">
              <table className="w-full text-xs">
                <thead className="sticky top-0 bg-slate-50 text-slate-600 border-b border-slate-200">
                  <tr>
                    <th className="text-left font-medium px-4 py-2">Email GV</th>
                    <th className="text-left font-medium px-3 py-2">Thứ</th>
                    <th className="text-left font-medium px-3 py-2">Buổi</th>
                    <th className="text-right font-medium px-3 py-2">Tiết</th>
                    <th className="text-left font-medium px-3 py-2">Lớp DB</th>
                    <th className="text-left font-medium px-3 py-2">Nguồn BC</th>
                    <th className="text-right font-medium px-4 py-2">Xóa</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredTkb.map((item) => (
                    <tr key={item.id} className="hover:bg-slate-50/70">
                      <td className="px-4 py-1.5 font-mono text-slate-700">{item.emailgvbaogiang}</td>
                      <td className="px-3 py-1.5 text-slate-800">{formatWeekdayLabel(item.thutrongtuan)}</td>
                      <td className="px-3 py-1.5 text-slate-700">{formatSessionLabel(item.buoihoc)}</td>
                      <td className="px-3 py-1.5 text-right font-mono tabular-nums text-slate-900">
                        {item.tiethoc}
                      </td>
                      <td className="px-3 py-1.5 font-mono font-medium text-[#1E3A5F]">{item.lopday}</td>
                      <td className="px-3 py-1.5 font-mono text-slate-600">{item.nguon_mac_dinh}</td>
                      <td className="px-4 py-1.5 text-right">
                        <button
                          type="button"
                          aria-label={`Xóa tiết ${item.lopday} thứ ${item.thutrongtuan} tiết ${item.tiethoc}`}
                          onClick={() => onUpdateTkb(tkb.filter((x) => x.id !== item.id))}
                          className="p-1 text-slate-400 hover:text-rose-600 cursor-pointer"
                        >
                          <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* SECTION 2: MAPPING & IGNORED */}
      {section === 'mapping' && (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 items-start">
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200">
              <h2 className="text-sm font-semibold text-slate-900">Ánh xạ lớp đặc biệt (lopday_DB ↔ Ten_Lop_BaoCao)</h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Các lớp thường khác tự động giữ nguyên Ten_Lop_BaoCao = lopday_DB.
              </p>
            </div>
            <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex items-center gap-2">
              <input
                type="text"
                placeholder="Lớp DB (vd: 11A)"
                value={newMapDb}
                onChange={(e) => setNewMapDb(e.target.value)}
                className="px-2.5 py-1.5 text-xs border border-slate-200 rounded bg-white w-36 font-mono"
              />
              <span className="text-slate-400 text-xs">↔</span>
              <input
                type="text"
                placeholder="Tên BC (vd: D1)"
                value={newMapRep}
                onChange={(e) => setNewMapRep(e.target.value)}
                className="px-2.5 py-1.5 text-xs border border-slate-200 rounded bg-white w-36 font-mono"
              />
              <button
                type="button"
                onClick={handleAddMapping}
                className="px-3 py-1.5 text-xs font-medium text-white bg-[#1E3A5F] rounded hover:bg-[#162B47] cursor-pointer"
              >
                Thêm
              </button>
            </div>
            <table className="w-full text-sm">
              <thead className="bg-slate-50 text-xs text-slate-600 border-b border-slate-200">
                <tr>
                  <th className="text-left font-medium px-4 py-2">lopday_DB</th>
                  <th className="text-left font-medium px-4 py-2">Ten_Lop_BaoCao</th>
                  <th className="text-right font-medium px-4 py-2">Thao tác</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {classMappings.map((m) => (
                  <tr key={m.lopday_DB}>
                    <td className="px-4 py-2 font-mono font-medium text-slate-900">{m.lopday_DB}</td>
                    <td className="px-4 py-2 font-mono text-[#1E3A5F]">{m.Ten_Lop_BaoCao}</td>
                    <td className="px-4 py-2 text-right">
                      <button
                        type="button"
                        aria-label={`Xóa ánh xạ ${m.lopday_DB}`}
                        onClick={() => onUpdateMappings(classMappings.filter((x) => x.lopday_DB !== m.lopday_DB))}
                        className="p-1 text-slate-400 hover:text-rose-600 cursor-pointer"
                      >
                        <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200">
              <h2 className="text-sm font-semibold text-slate-900">Danh sách lớp ngoại lệ bỏ qua không báo giảng</h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Các lớp này sẽ tự động loại bỏ khi đọc báo cáo tuần và không phát sinh cảnh báo.
              </p>
            </div>
            <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex items-center gap-2">
              <input
                type="text"
                placeholder="Tên lớp bỏ qua (vd: D5)"
                value={newIgnored}
                onChange={(e) => setNewIgnored(e.target.value)}
                className="px-2.5 py-1.5 text-xs border border-slate-200 rounded bg-white flex-1 font-mono"
              />
              <button
                type="button"
                onClick={handleAddIgnored}
                className="px-3 py-1.5 text-xs font-medium text-white bg-[#1E3A5F] rounded hover:bg-[#162B47] cursor-pointer"
              >
                Thêm
              </button>
            </div>
            <ul className="divide-y divide-slate-100">
              {ignoredClasses.map((cls) => (
                <li key={cls} className="px-4 py-2.5 flex items-center justify-between text-sm">
                  <span className="font-mono text-slate-800">{cls}</span>
                  <button
                    type="button"
                    aria-label={`Xóa lớp bỏ qua ${cls}`}
                    onClick={() => onUpdateIgnored(ignoredClasses.filter((x) => x !== cls))}
                    className="p-1 text-slate-400 hover:text-rose-600 cursor-pointer"
                  >
                    <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                </li>
              ))}
            </ul>
          </div>
        </div>
      )}

      {/* SECTION 3: WEEK SCHEDULE */}
      {section === 'weeks' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-200">
            <h2 className="text-sm font-semibold text-slate-900">Bảng lịch tuần (tuanhoc → Ngay_Thu_2)</h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Dùng để tính ngaythuchien = Ngay_Thu_2 + (thutrongtuan - 2) định dạng dd/mm/yyyy.
            </p>
          </div>
          <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center gap-2">
            <input
              type="number"
              min={1}
              max={52}
              placeholder="Số tuần"
              value={newWeekNum}
              onChange={(e) => setNewWeekNum(e.target.value)}
              className="px-2.5 py-1.5 text-xs border border-slate-200 rounded bg-white w-24 font-mono"
            />
            <input
              type="text"
              placeholder="Thứ 2 (dd/mm/yyyy)"
              value={newWeekDate}
              onChange={(e) => setNewWeekDate(e.target.value)}
              className="px-2.5 py-1.5 text-xs border border-slate-200 rounded bg-white w-44 font-mono"
            />
            <button
              type="button"
              onClick={handleAddWeek}
              className="px-3 py-1.5 text-xs font-medium text-white bg-[#1E3A5F] rounded hover:bg-[#162B47] cursor-pointer"
            >
              Cập nhật tuần
            </button>
          </div>
          <div className="overflow-x-auto max-h-[440px] grid-scroll">
            <table className="w-full text-sm">
              <thead className="sticky top-0 bg-slate-50 text-xs text-slate-600 border-b border-slate-200">
                <tr>
                  <th className="text-left font-medium px-4 py-2">Tuần</th>
                  <th className="text-left font-medium px-4 py-2">Năm học</th>
                  <th className="text-left font-medium px-4 py-2">Ngày Thứ 2 (dd/mm/yyyy)</th>
                  <th className="text-left font-medium px-4 py-2">Ghi chú</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {weekSchedules.map((w) => (
                  <tr key={w.tuanhoc} className="hover:bg-slate-50/70">
                    <td className="px-4 py-2 font-mono font-medium text-slate-900">Tuần {w.tuanhoc}</td>
                    <td className="px-4 py-2 font-mono text-slate-600">{w.namhoc}</td>
                    <td className="px-4 py-2 font-mono tabular-nums text-slate-800">{w.ngayThu2}</td>
                    <td className="px-4 py-2 text-xs text-slate-500">{w.ghiChu || '—'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* SECTION 4: REPORT SOURCES */}
      {section === 'sources' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-200">
            <h2 className="text-sm font-semibold text-slate-900">Nguồn báo cáo tuần (4 file chuẩn + mở rộng Pri)</h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Lưu sẵn Google Sheets URL/ID công khai để lấy dữ liệu nhanh trong tab Kiểm duyệt.
            </p>
          </div>
          <div className="divide-y divide-slate-100">
            {reportSources.map((src) => (
              <div key={src.key} className="p-4 flex flex-col md:flex-row md:items-center gap-4">
                <div className="md:w-64 shrink-0">
                  <div className="text-sm font-semibold text-slate-900">{src.label}</div>
                  <div className="text-xs text-slate-500 mt-0.5">{src.description}</div>
                </div>
                <input
                  type="text"
                  aria-label={`URL Google Sheets cho ${src.key}`}
                  placeholder="https://docs.google.com/spreadsheets/d/..."
                  value={src.googleSheetUrl}
                  onChange={(e) =>
                    onUpdateSources(
                      reportSources.map((s) =>
                        s.key === src.key ? { ...s, googleSheetUrl: e.target.value } : s
                      )
                    )
                  }
                  className="flex-1 px-3 py-2 text-xs font-mono border border-slate-200 rounded-md bg-white"
                />
                {!['THCS_2', 'THCS_6', 'THPT_2', 'THPT_6'].includes(src.key) && (
                  <button
                    type="button"
                    aria-label={`Xóa nguồn ${src.key}`}
                    onClick={() => onUpdateSources(reportSources.filter((s) => s.key !== src.key))}
                    className="p-2 text-slate-400 hover:text-rose-600 cursor-pointer"
                  >
                    <Trash2 className="w-4 h-4" aria-hidden="true" />
                  </button>
                )}
              </div>
            ))}
          </div>
          <div className="px-4 py-3 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center gap-2">
            <input
              type="text"
              placeholder="Mã nguồn mới (vd: PRI)"
              value={newSourceKey}
              onChange={(e) => setNewSourceKey(e.target.value)}
              className="px-2.5 py-1.5 text-xs font-mono border border-slate-200 rounded bg-white w-44"
            />
            <input
              type="text"
              placeholder="Tên hiển thị (vd: Tiểu học Pri)"
              value={newSourceLabel}
              onChange={(e) => setNewSourceLabel(e.target.value)}
              className="px-2.5 py-1.5 text-xs border border-slate-200 rounded bg-white w-60"
            />
            <button
              type="button"
              onClick={handleAddSource}
              className="px-3 py-1.5 text-xs font-medium text-white bg-[#1E3A5F] rounded hover:bg-[#162B47] cursor-pointer"
            >
              Thêm nguồn mở rộng
            </button>
          </div>
        </div>
      )}

      {/* SECTION 5: MILESTONES */}
      {section === 'milestones' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="p-4 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-3">
              <input
                type="text"
                placeholder="Tìm mã lớp..."
                value={milestoneSearch}
                onChange={(e) => setMilestoneSearch(e.target.value)}
                className="px-3 py-1.5 text-xs border border-slate-200 rounded-md w-44"
              />
              <span className="text-xs text-slate-500 font-mono tabular-nums">
                {milestones.filter((m) => m.tiet_chot_tuan_truoc <= 0).length} lớp thiếu mốc (= 0)
              </span>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <input
                ref={msFileRef}
                type="file"
                accept=".json,.csv,.xlsx,.xls"
                className="hidden"
                onChange={handleImportMilestones}
              />
              <button
                type="button"
                onClick={() => msFileRef.current?.click()}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
              >
                <Upload className="w-3.5 h-3.5" aria-hidden="true" />
                Import JSON/CSV/Excel
              </button>
              <button
                type="button"
                onClick={() => exportMilestonesJson(milestones)}
                className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
              >
                Xuất JSON
              </button>
              <button
                type="button"
                onClick={() => exportMilestonesCsv(milestones)}
                className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
              >
                Xuất CSV
              </button>
              <button
                type="button"
                onClick={() => exportMilestonesExcel(milestones)}
                className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
              >
                Xuất Excel
              </button>
            </div>
          </div>

          <div className="overflow-x-auto max-h-[460px] grid-scroll">
            <table className="w-full text-xs">
              <thead className="sticky top-0 bg-slate-50 text-slate-600 border-b border-slate-200">
                <tr>
                  <th className="text-left font-medium px-4 py-2">lopday</th>
                  <th className="text-right font-medium px-4 py-2">tiet_chot_tuan_truoc</th>
                  <th className="text-right font-medium px-4 py-2">tuan_chot</th>
                  <th className="text-left font-medium px-4 py-2">ghi_chu</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredMilestones.map((m) => (
                  <tr key={m.lopday} className={m.tiet_chot_tuan_truoc <= 0 ? 'bg-amber-50/50' : 'hover:bg-slate-50/70'}>
                    <td className="px-4 py-1.5 font-mono font-semibold text-slate-900">{m.lopday}</td>
                    <td className="px-4 py-1.5 text-right">
                      <input
                        type="number"
                        min={0}
                        aria-label={`Mốc tiết lớp ${m.lopday}`}
                        value={m.tiet_chot_tuan_truoc}
                        onChange={(e) => {
                          const val = Math.max(0, Number(e.target.value) || 0);
                          onUpdateMilestones(
                            milestones.map((x) =>
                              x.lopday === m.lopday ? { ...x, tiet_chot_tuan_truoc: val } : x
                            )
                          );
                        }}
                        className="w-20 text-right px-2 py-1 font-mono tabular-nums border border-slate-200 rounded bg-white"
                      />
                    </td>
                    <td className="px-4 py-1.5 text-right">
                      <input
                        type="number"
                        min={0}
                        aria-label={`Tuần chốt lớp ${m.lopday}`}
                        value={m.tuan_chot}
                        onChange={(e) => {
                          const val = Math.max(0, Number(e.target.value) || 0);
                          onUpdateMilestones(
                            milestones.map((x) => (x.lopday === m.lopday ? { ...x, tuan_chot: val } : x))
                          );
                        }}
                        className="w-16 text-right px-2 py-1 font-mono tabular-nums border border-slate-200 rounded bg-white"
                      />
                    </td>
                    <td className="px-4 py-1.5">
                      <input
                        type="text"
                        aria-label={`Ghi chú mốc lớp ${m.lopday}`}
                        value={m.ghi_chu}
                        onChange={(e) =>
                          onUpdateMilestones(
                            milestones.map((x) =>
                              x.lopday === m.lopday ? { ...x, ghi_chu: e.target.value } : x
                            )
                          )
                        }
                        className="w-full px-2 py-1 border border-transparent hover:border-slate-200 focus:border-slate-300 rounded bg-transparent text-slate-700"
                      />
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}
