import React, { useMemo, useRef, useState } from 'react';
import {
  ArrowRight,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Download,
  FileSpreadsheet,
  Link2,
  Upload,
} from 'lucide-react';
import {
  ClassMapping,
  EbmParseSummary,
  ReportSourceConfig,
  ReportSourceKey,
  TkbEntry,
  UploadedSourceState,
  WeekSchedule,
} from '../types';
import {
  detectUploadedFileKind,
  parseEbmMatrix,
  parseWeeklyReportMatrix,
  parseWorkbookBuffer,
  routeEbmToWeeklyReports,
} from '../lib/parsers';
import { createClassMapper } from '../lib/normalizers';
import { exportStage1ReportWorkbook, fetchGoogleSheetReport } from '../lib/exporters';
import { buildSampleEbmSummary } from '../data/samples';

interface Step1UploadProps {
  selectedWeek: number;
  weekSchedules: WeekSchedule[];
  reportSources: ReportSourceConfig[];
  uploadedSources: Record<string, UploadedSourceState>;
  ebmSummary: EbmParseSummary | null;
  tkb: TkbEntry[];
  classMappings: ClassMapping[];
  onSetSourceState: (sourceKey: string, state: UploadedSourceState) => void;
  onPushStage1ToStage2: (patch: Record<string, UploadedSourceState>) => void;
  onUpdateEbmSummary: (summary: EbmParseSummary | null) => void;
  onLoadSampleWeek: () => void;
  onNextStep: () => void;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'error') => void;
}

export function Step1Upload({
  selectedWeek,
  weekSchedules,
  reportSources,
  uploadedSources,
  ebmSummary,
  tkb,
  classMappings,
  onSetSourceState,
  onPushStage1ToStage2,
  onUpdateEbmSummary,
  onLoadSampleWeek,
  onNextStep,
  onNotify,
}: Step1UploadProps) {
  const fileBuffersRef = useRef<Record<string, { buffer: ArrayBuffer; fileName: string }>>({});
  const multiInputRef = useRef<HTMLInputElement | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [showAdvanced, setShowAdvanced] = useState(false);
  const [gsheetUrls, setGsheetUrls] = useState<Record<string, string>>({});
  const [loadingKey, setLoadingKey] = useState<string | null>(null);

  const selectedSchedule = useMemo(
    () =>
      weekSchedules.find((w) => w.tuanhoc === selectedWeek) ??
      weekSchedules[0] ?? { tuanhoc: selectedWeek, namhoc: 2026, ngayThu2: '21/12/2026' },
    [weekSchedules, selectedWeek]
  );

  const classToSourceMap = useMemo(() => {
    const mapper = createClassMapper(classMappings);
    const map = new Map<string, ReportSourceKey>();
    for (const entry of tkb) {
      map.set(mapper.toReportName(entry.lopday), entry.nguon_mac_dinh);
      map.set(entry.lopday.trim().toUpperCase(), entry.nguon_mac_dinh);
    }
    return map;
  }, [tkb, classMappings]);

  const ebmRoutedBuckets = useMemo(
    () => (ebmSummary ? routeEbmToWeeklyReports(ebmSummary) : null),
    [ebmSummary]
  );

  const loadedCount = reportSources.filter((s) => (uploadedSources[s.key]?.records.length ?? 0) > 0).length;

  const pushEbmSummaryToStage2 = (summary: EbmParseSummary) => {
    const buckets = routeEbmToWeeklyReports(summary);
    const patch: Record<string, UploadedSourceState> = {};
    (['THCS_2', 'THCS_6', 'THPT_2', 'THPT_6'] as const).forEach((key) => {
      const recs = buckets[key] ?? [];
      if (recs.length === 0) return;
      patch[key] = {
        sourceKey: key,
        fileName: summary.fileName,
        selectedSheet: summary.sheetName,
        availableSheets: [summary.sheetName],
        detectedLayout: 'vertical',
        matchedByRegex: false,
        records: recs,
        lastLoadedAt: new Date().toISOString(),
        origin: 'stage1',
      };
    });
    if (Object.keys(patch).length > 0) {
      onPushStage1ToStage2(patch);
    }
  };

  const processFiles = async (files: FileList | File[], forcedBucket?: string) => {
    const list = Array.from(files);
    if (list.length === 0) return;

    let successCount = 0;
    const summaryLabels: string[] = [];

    for (const file of list) {
      try {
        const buffer = await file.arrayBuffer();
        const wbInfo = parseWorkbookBuffer(buffer, selectedWeek);
        const detectedKind = forcedBucket
          ? forcedBucket
          : detectUploadedFileKind(file.name, wbInfo.sheetNames, wbInfo.matrix);

        if (detectedKind === 'EBM') {
          const ebmSheet =
            wbInfo.sheetNames.find((s) => s.toLowerCase().includes('nhat_ky_ebm')) ??
            wbInfo.selectedSheet;
          const ebmInfo = parseWorkbookBuffer(buffer, selectedWeek, ebmSheet);
          const summary = parseEbmMatrix(ebmInfo.matrix, file.name, ebmInfo.selectedSheet, classToSourceMap);
          onUpdateEbmSummary(summary);
          pushEbmSummaryToStage2(summary);
          successCount++;
          summaryLabels.push(`EBM (${summary.keptRows} dòng hợp lệ)`);
        } else {
          fileBuffersRef.current[detectedKind] = { buffer, fileName: file.name };
          const parsed = parseWeeklyReportMatrix(wbInfo.matrix, detectedKind, wbInfo.selectedSheet);
          onSetSourceState(detectedKind, {
            sourceKey: detectedKind,
            fileName: file.name,
            selectedSheet: wbInfo.selectedSheet,
            availableSheets: wbInfo.sheetNames,
            detectedLayout: parsed.layout,
            matchedByRegex: wbInfo.matchedByRegex,
            records: parsed.records,
            lastLoadedAt: new Date().toISOString(),
            origin: 'file',
          });
          successCount++;
          summaryLabels.push(`${detectedKind} (${parsed.records.length} dòng)`);
        }
      } catch (err) {
        onNotify(
          `Không đọc được file ${file.name}: ${err instanceof Error ? err.message : 'Lỗi định dạng'}`,
          'error'
        );
      }
    }

    if (successCount > 0) {
      onNotify(`Đã nạp ${summaryLabels.join(' · ')}.`, 'success');
    }
  };

  const handleSheetChange = (sourceKey: string, newSheet: string) => {
    const cached = fileBuffersRef.current[sourceKey];
    if (!cached) {
      onNotify('Hãy chọn lại file để đổi tab sheet.', 'info');
      return;
    }
    const wbInfo = parseWorkbookBuffer(cached.buffer, selectedWeek, newSheet);
    const parsed = parseWeeklyReportMatrix(wbInfo.matrix, sourceKey, wbInfo.selectedSheet);
    onSetSourceState(sourceKey, {
      sourceKey,
      fileName: cached.fileName,
      selectedSheet: wbInfo.selectedSheet,
      availableSheets: wbInfo.sheetNames,
      detectedLayout: parsed.layout,
      matchedByRegex: wbInfo.matchedByRegex,
      records: parsed.records,
      lastLoadedAt: new Date().toISOString(),
      origin: 'file',
    });
    onNotify(`Đã chuyển ${sourceKey} sang tab "${newSheet}" (${parsed.records.length} dòng).`, 'info');
  };

  const handleLoadGoogleSheet = async (source: ReportSourceConfig) => {
    const url = (gsheetUrls[source.key] ?? source.googleSheetUrl).trim();
    if (!url) {
      onNotify(`Vui lòng dán link hoặc ID Google Sheets cho ${source.label}.`, 'error');
      return;
    }
    setLoadingKey(source.key);
    try {
      const res = await fetchGoogleSheetReport(url, source.key, selectedWeek);
      onSetSourceState(source.key, {
        sourceKey: source.key,
        fileName: res.fileName,
        selectedSheet: res.selectedSheet,
        availableSheets: res.sheetNames,
        detectedLayout: res.layout,
        matchedByRegex: res.matchedByRegex,
        records: res.records,
        lastLoadedAt: new Date().toISOString(),
        origin: 'gsheet',
      });
      onNotify(`Đã tải ${source.label} từ Google Sheets (${res.records.length} dòng).`, 'success');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Không tải được Google Sheets.', 'error');
    } finally {
      setLoadingKey(null);
    }
  };

  const handleLoadSampleEbm = () => {
    const summary = buildSampleEbmSummary(selectedSchedule.ngayThu2);
    onUpdateEbmSummary(summary);
    pushEbmSummaryToStage2(summary);
    onNotify(
      `Đã nạp EBM mẫu: giữ ${summary.keptRows} dòng, lọc bỏ ${summary.filteredNtRows} dòng "nt" và đẩy sang báo cáo tuần.`,
      'success'
    );
  };

  return (
    <div className="space-y-5">
      {/* Unified drop zone */}
      <section className="bg-white border border-slate-200 rounded-lg p-5 space-y-5">
        <div>
          <h2 className="text-base font-bold text-slate-900">Nạp file báo cáo tuần</h2>
          <p className="text-xs text-slate-500 mt-0.5">
            Chọn 1 hoặc nhiều file cùng lúc (4 file báo cáo tuần hoặc file nhật ký EBM). Hệ thống tự phân loại và tự tìm tab Tuần {selectedWeek}.
          </p>
        </div>

        {/* Single multi-file drag-and-drop area */}
        <div
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            if (e.dataTransfer.files?.length) {
              void processFiles(e.dataTransfer.files);
            }
          }}
          className={`rounded-lg border-2 border-dashed p-6 text-center transition-colors ${
            isDragging
              ? 'border-[#1E3A5F] bg-[#E7EEF6]/40'
              : 'border-slate-300 bg-slate-50/70 hover:border-slate-400'
          }`}
        >
          <Upload className="w-7 h-7 text-[#1E3A5F] mx-auto mb-2.5" aria-hidden="true" />
          <p className="text-sm font-semibold text-slate-900">
            Kéo thả file Excel / CSV vào đây hoặc chọn từ máy
          </p>
          <p className="text-xs text-slate-500 mt-1">
            Hỗ trợ <span className="font-mono">.xlsx, .xls, .csv</span> — tự nhận <span className="font-medium text-slate-700">THCS 2, THCS 6 (ngang/dọc), THPT 2, THPT 6</span> hoặc <span className="font-medium text-slate-700">maunhatky*.xlsx (EBM)</span>.
          </p>
          <div className="mt-4 flex flex-wrap items-center justify-center gap-3">
            <button
              type="button"
              onClick={() => multiInputRef.current?.click()}
              className="px-4 py-2 text-xs font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded-md cursor-pointer transition-colors"
            >
              Chọn file từ máy
            </button>
            <button
              type="button"
              onClick={onLoadSampleWeek}
              className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md cursor-pointer transition-colors"
            >
              Nạp dữ liệu mẫu Tuần {selectedWeek}
            </button>
          </div>
          <input
            ref={multiInputRef}
            type="file"
            multiple
            accept=".xlsx,.xls,.csv"
            className="hidden"
            onChange={(e) => {
              if (e.target.files?.length) {
                void processFiles(e.target.files);
              }
              e.target.value = '';
            }}
          />
        </div>

        {/* Compact 4-source status list */}
        <div>
          <div className="flex items-center justify-between mb-2">
            <span className="text-xs font-semibold text-slate-700">
              Trạng thái 4 file báo cáo ({loadedCount}/{reportSources.length} đã nạp)
            </span>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            {reportSources.map((src) => {
              const loaded = uploadedSources[src.key];
              const count = loaded?.records.length ?? 0;
              return (
                <div
                  key={src.key}
                  className={`rounded-md border p-3 flex flex-col justify-between gap-2.5 ${
                    count > 0 ? 'border-slate-200 bg-white' : 'border-dashed border-slate-200 bg-slate-50/50'
                  }`}
                >
                  <div>
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-xs font-semibold text-slate-900">{src.label}</span>
                      {count > 0 ? (
                        <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" aria-hidden="true" />
                      ) : (
                        <span className="text-[11px] text-slate-400">Chưa nạp</span>
                      )}
                    </div>
                    {loaded ? (
                      <div className="mt-1 space-y-0.5 text-[11px] text-slate-500">
                        <div className="font-mono text-slate-700 truncate" title={loaded.fileName}>
                          {loaded.fileName}
                        </div>
                        <div className="font-mono tabular-nums">
                          {count} dòng · {loaded.detectedLayout === 'horizontal' ? 'Bảng ngang' : 'Bảng dọc'} · Tab {loaded.selectedSheet}
                        </div>
                      </div>
                    ) : (
                      <p className="mt-1 text-[11px] text-slate-400">Tự nhận khi tải file lên</p>
                    )}
                  </div>

                  <div className="flex items-center justify-between gap-2 pt-2 border-t border-slate-100">
                    {loaded && loaded.availableSheets.length > 1 ? (
                      <select
                        aria-label={`Chọn tab cho ${src.label}`}
                        value={loaded.selectedSheet}
                        onChange={(e) => handleSheetChange(src.key, e.target.value)}
                        className="text-[11px] border border-slate-200 rounded px-1.5 py-0.5 bg-white max-w-[120px] truncate"
                      >
                        {loaded.availableSheets.map((sh) => (
                          <option key={sh} value={sh}>
                            {sh}
                          </option>
                        ))}
                      </select>
                    ) : (
                      <span className="text-[11px] font-mono text-slate-400">{src.key}</span>
                    )}
                    <label className="text-[11px] font-medium text-[#1E3A5F] hover:underline cursor-pointer">
                      {count > 0 ? 'Đổi file' : 'Chọn riêng'}
                      <input
                        type="file"
                        accept=".xlsx,.xls,.csv"
                        className="hidden"
                        onChange={(e) => {
                          if (e.target.files?.length) {
                            void processFiles(e.target.files, src.key);
                          }
                          e.target.value = '';
                        }}
                      />
                    </label>
                  </div>
                </div>
              );
            })}
          </div>
        </div>

        {/* Compact EBM summary if an EBM file was processed */}
        {ebmSummary && ebmRoutedBuckets && (
          <div className="rounded-md border border-slate-200 bg-slate-50/70 p-3.5 flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-start gap-2.5">
              <FileSpreadsheet className="w-4 h-4 text-[#1E3A5F] mt-0.5 shrink-0" aria-hidden="true" />
              <div className="text-xs">
                <div className="font-semibold text-slate-900">
                  Nhật ký EBM: <span className="font-mono">{ebmSummary.fileName}</span>
                </div>
                <div className="text-slate-600 mt-0.5 font-mono tabular-nums">
                  Giữ {ebmSummary.keptRows}/{ebmSummary.totalDataRows} dòng · Đã lọc {ebmSummary.filteredNtRows} dòng &ldquo;nt&rdquo; · Đã tự đẩy sang báo cáo tuần
                </div>
              </div>
            </div>
            <div className="flex flex-wrap items-center gap-1.5">
              {(['THCS_2', 'THCS_6', 'THPT_2', 'THPT_6'] as const).map((k) => {
                const count = ebmRoutedBuckets[k]?.length ?? 0;
                if (count === 0) return null;
                return (
                  <button
                    key={k}
                    type="button"
                    onClick={() => exportStage1ReportWorkbook(k, ebmRoutedBuckets[k], selectedWeek)}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-100 rounded cursor-pointer"
                  >
                    <Download className="w-3 h-3" aria-hidden="true" />
                    {k} ({count})
                  </button>
                );
              })}
            </div>
          </div>
        )}

        {/* Quiet disclosure for Google Sheets / EBM sample */}
        <div className="pt-2 border-t border-slate-100">
          <button
            type="button"
            aria-expanded={showAdvanced}
            onClick={() => setShowAdvanced((v) => !v)}
            className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 cursor-pointer"
          >
            {showAdvanced ? (
              <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
            ) : (
              <ChevronRight className="w-3.5 h-3.5" aria-hidden="true" />
            )}
            Tùy chọn khác: Dán link Google Sheets hoặc thử file EBM mẫu
          </button>

          {showAdvanced && (
            <div className="mt-3 pt-3 border-t border-slate-100 space-y-3">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5">
                {reportSources.map((src) => (
                  <div key={src.key} className="flex items-center gap-2">
                    <span className="text-[11px] font-mono text-slate-600 w-16 shrink-0">{src.key}</span>
                    <input
                      type="text"
                      placeholder="Link hoặc ID Google Sheets (chế độ công khai)"
                      value={gsheetUrls[src.key] ?? src.googleSheetUrl}
                      onChange={(e) => setGsheetUrls((p) => ({ ...p, [src.key]: e.target.value }))}
                      className="flex-1 text-xs px-2.5 py-1.5 border border-slate-200 rounded bg-white"
                    />
                    <button
                      type="button"
                      disabled={loadingKey === src.key}
                      onClick={() => void handleLoadGoogleSheet(src)}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded cursor-pointer disabled:opacity-50"
                    >
                      <Link2 className="w-3 h-3" aria-hidden="true" />
                      {loadingKey === src.key ? '...' : 'Tải'}
                    </button>
                  </div>
                ))}
              </div>
              <div className="flex items-center justify-between pt-2">
                <span className="text-[11px] text-slate-500">
                  Cần thử quy trình Chặng 1 từ nhật ký hệ thống EBM?
                </span>
                <button
                  type="button"
                  onClick={handleLoadSampleEbm}
                  className="text-xs font-medium text-[#1E3A5F] hover:underline cursor-pointer"
                >
                  Nạp thử maunhatky_tuan{selectedWeek}.xlsx (mẫu)
                </button>
              </div>
            </div>
          )}
        </div>
      </section>

      {/* Single clear primary CTA */}
      <div className="flex items-center justify-end">
        <button
          type="button"
          onClick={onNextStep}
          className="inline-flex items-center gap-2 px-5 py-2.5 text-sm font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded-md cursor-pointer transition-colors"
        >
          Tiếp tục: Kiểm tra tự động
          <ArrowRight className="w-4 h-4" aria-hidden="true" />
        </button>
      </div>
    </div>
  );
}
