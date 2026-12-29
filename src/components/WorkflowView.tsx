import { useState } from 'react';
import { Check } from 'lucide-react';
import {
  ClassMapping,
  EbmParseSummary,
  OverrideStatus,
  ProcessedRow,
  ReportSourceConfig,
  TeacherAccount,
  TkbEntry,
  UploadedSourceState,
  WeekKpis,
  WeekSchedule,
} from '../types';
import { KhdhAuditSummary } from '../lib/khdhAudit';
import { Step1Upload } from './Step1Upload';
import { Step2AutoCheck } from './Step2AutoCheck';
import { Step3CopyAndLock } from './Step3CopyAndLock';

type WorkflowStep = 1 | 2 | 3;

interface WorkflowViewProps {
  selectedWeek: number;
  weekSchedules: WeekSchedule[];
  reportSources: ReportSourceConfig[];
  uploadedSources: Record<string, UploadedSourceState>;
  teachers: TeacherAccount[];
  processedRows: ProcessedRow[];
  kpis: WeekKpis;
  khdhAudit: KhdhAuditSummary;
  scanCommentForAbsence: boolean;
  isWeekLocked: boolean;
  ebmSummary: EbmParseSummary | null;
  tkb: TkbEntry[];
  classMappings: ClassMapping[];
  onSelectWeek: (week: number) => void;
  onToggleScanComment: (val: boolean) => void;
  onSetSourceState: (sourceKey: string, state: UploadedSourceState) => void;
  onSetRowOverride: (rowId: string, status: OverrideStatus) => void;
  onUpdateClassMilestone: (lopday: string, newBaseTiet: number) => void;
  onUpdateEbmSummary: (summary: EbmParseSummary | null) => void;
  onPushStage1ToStage2: (patch: Record<string, UploadedSourceState>) => void;
  onLoadSampleWeek: () => void;
  onLockCurrentWeek: (ghiChu: string) => void;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'error') => void;
}

export function WorkflowView(props: WorkflowViewProps) {
  const hasAnyUploaded = Object.values(props.uploadedSources).some((s) => (s?.records?.length ?? 0) > 0);
  const [step, setStep] = useState<WorkflowStep>(hasAnyUploaded ? 2 : 1);

  const loadedCount = props.reportSources.filter(
    (s) => (props.uploadedSources[s.key]?.records.length ?? 0) > 0
  ).length;
  const allKhdhValid =
    props.khdhAudit.errorClasses === 0 && props.khdhAudit.missingMilestoneClasses === 0;

  const steps: Array<{ id: WorkflowStep; title: string; subtitle: string; done: boolean }> = [
    {
      id: 1,
      title: '1. Nạp file tuần',
      subtitle: `${loadedCount}/${props.reportSources.length} file đã nạp`,
      done: loadedCount > 0,
    },
    {
      id: 2,
      title: '2. Kiểm tra tự động',
      subtitle: allKhdhValid
        ? `${props.khdhAudit.validClasses}/${props.khdhAudit.totalClasses} lớp đúng`
        : `${props.khdhAudit.missingMilestoneClasses + props.khdhAudit.errorClasses} lớp cần xem`,
      done: allKhdhValid && loadedCount > 0,
    },
    {
      id: 3,
      title: '3. Copy 8 GV & Chốt tuần',
      subtitle: props.isWeekLocked ? `Đã chốt Tuần ${props.selectedWeek}` : `${props.kpis.reportedCount} tiết sẵn sàng`,
      done: props.isWeekLocked,
    },
  ];

  return (
    <div className="space-y-5">
      {/* Clean 3-step horizontal stepper + week context */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div>
          <h1 className="text-xl font-bold tracking-tight text-slate-900">
            Báo giảng Tuần {props.selectedWeek}
          </h1>
          <p className="text-xs text-slate-500 mt-0.5">
            Quy trình 3 bước gọn nhẹ cho SharePoint <span className="font-mono">bggdb</span>
          </p>
        </div>

        <label className="flex items-center gap-2 text-xs text-slate-600 self-start sm:self-auto">
          <span>Đổi tuần:</span>
          <select
            aria-label="Chọn tuần báo giảng"
            value={props.selectedWeek}
            onChange={(e) => props.onSelectWeek(Number(e.target.value))}
            className="px-2.5 py-1.5 text-xs font-semibold text-[#1E3A5F] bg-white border border-slate-300 rounded-md cursor-pointer"
          >
            {props.weekSchedules.map((w) => (
              <option key={w.tuanhoc} value={w.tuanhoc}>
                Tuần {w.tuanhoc} ({w.ngayThu2})
              </option>
            ))}
          </select>
        </label>
      </div>

      <nav aria-label="3 bước báo giảng tuần" className="grid grid-cols-1 md:grid-cols-3 gap-2.5">
        {steps.map((s) => {
          const isCurrent = step === s.id;
          return (
            <button
              key={s.id}
              type="button"
              aria-current={isCurrent ? 'step' : undefined}
              onClick={() => setStep(s.id)}
              className={`text-left rounded-lg border px-4 py-3 transition-colors cursor-pointer flex items-center justify-between gap-3 ${
                isCurrent
                  ? 'bg-white border-[#1E3A5F] ring-1 ring-[#1E3A5F]/20'
                  : 'bg-white border-slate-200 hover:border-slate-300'
              }`}
            >
              <div>
                <div
                  className={`text-sm font-semibold ${
                    isCurrent ? 'text-[#1E3A5F]' : 'text-slate-800'
                  }`}
                >
                  {s.title}
                </div>
                <div className="text-xs text-slate-500 mt-0.5 font-mono tabular-nums">{s.subtitle}</div>
              </div>
              {s.done && (
                <Check className="w-4 h-4 text-emerald-600 shrink-0" aria-hidden="true" />
              )}
            </button>
          );
        })}
      </nav>

      {/* Active step panel */}
      {step === 1 && (
        <Step1Upload
          selectedWeek={props.selectedWeek}
          weekSchedules={props.weekSchedules}
          reportSources={props.reportSources}
          uploadedSources={props.uploadedSources}
          ebmSummary={props.ebmSummary}
          tkb={props.tkb}
          classMappings={props.classMappings}
          onSetSourceState={props.onSetSourceState}
          onPushStage1ToStage2={props.onPushStage1ToStage2}
          onUpdateEbmSummary={props.onUpdateEbmSummary}
          onLoadSampleWeek={props.onLoadSampleWeek}
          onNextStep={() => setStep(2)}
          onNotify={props.onNotify}
        />
      )}

      {step === 2 && (
        <Step2AutoCheck
          selectedWeek={props.selectedWeek}
          processedRows={props.processedRows}
          kpis={props.kpis}
          khdhAudit={props.khdhAudit}
          scanCommentForAbsence={props.scanCommentForAbsence}
          onToggleScanComment={props.onToggleScanComment}
          onSetRowOverride={props.onSetRowOverride}
          onUpdateClassMilestone={props.onUpdateClassMilestone}
          onNextStep={() => setStep(3)}
          onNotify={props.onNotify}
        />
      )}

      {step === 3 && (
        <Step3CopyAndLock
          selectedWeek={props.selectedWeek}
          teachers={props.teachers}
          processedRows={props.processedRows}
          kpis={props.kpis}
          isWeekLocked={props.isWeekLocked}
          onLockCurrentWeek={props.onLockCurrentWeek}
          onNotify={props.onNotify}
        />
      )}
    </div>
  );
}
