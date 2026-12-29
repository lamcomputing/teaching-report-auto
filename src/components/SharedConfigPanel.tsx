import { useState } from 'react';
import { MIN_ACCESS_CODE_LENGTH } from '../lib/sharedConfig';

interface SharedConfigPanelProps {
  hasCode: boolean;
  hasUnsavedChanges: boolean;
  /** `newCode` is set only when the access code changes. Resolves to true when saved. */
  onSave: (newCode?: string) => Promise<boolean>;
}

export function SharedConfigPanel({ hasCode, hasUnsavedChanges, onSave }: SharedConfigPanelProps) {
  const [newCode, setNewCode] = useState('');
  const [showCodeForm, setShowCodeForm] = useState(!hasCode);
  const [busy, setBusy] = useState(false);

  const save = async (code?: string) => {
    setBusy(true);
    const ok = await onSave(code);
    setBusy(false);
    if (ok && code) {
      setNewCode('');
      setShowCodeForm(false);
    }
  };

  return (
    <section className="mb-6 bg-white border border-slate-200 rounded-lg px-5 py-4 space-y-3">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="text-sm font-bold text-slate-900">Cấu hình dùng chung</h2>
          <p className="text-xs text-slate-500 mt-0.5">
            {!hasCode
              ? 'Đặt mã truy cập để chia sẻ cấu hình bên dưới cho cả nhóm.'
              : hasUnsavedChanges
                ? 'Có thay đổi chưa lưu. Người dùng khác chưa thấy các thay đổi này.'
                : 'Đã lưu. Người dùng nhận cấu hình mới khi mở lại app.'}
          </p>
        </div>
        {hasCode && (
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => setShowCodeForm((v) => !v)}
              className="px-2.5 py-1.5 text-xs font-medium text-slate-700 border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
            >
              Đổi mã truy cập
            </button>
            <button
              type="button"
              disabled={busy || !hasUnsavedChanges}
              onClick={() => void save()}
              className="px-3.5 py-1.5 text-xs font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded-md cursor-pointer disabled:opacity-50"
            >
              {busy ? 'Đang lưu...' : 'Lưu cấu hình chung'}
            </button>
          </div>
        )}
      </div>
      {showCodeForm && (
        <div className="flex flex-wrap items-center gap-2">
          <input
            type="text"
            autoComplete="off"
            aria-label="Mã truy cập mới"
            placeholder={`Mã mới, ít nhất ${MIN_ACCESS_CODE_LENGTH} ký tự`}
            value={newCode}
            onChange={(e) => setNewCode(e.target.value)}
            className="w-72 px-3 py-1.5 text-xs border border-slate-300 rounded-md"
          />
          <button
            type="button"
            disabled={busy || newCode.trim().length < MIN_ACCESS_CODE_LENGTH}
            onClick={() => void save(newCode)}
            className="px-3 py-1.5 text-xs font-semibold text-white bg-[#1E3A5F] rounded-md cursor-pointer disabled:opacity-50"
          >
            {hasCode ? 'Đổi mã và lưu' : 'Đặt mã và lưu'}
          </button>
          {hasCode && (
            <span className="text-xs text-slate-500">Mọi người sẽ phải nhập lại mã mới.</span>
          )}
        </div>
      )}
    </section>
  );
}
