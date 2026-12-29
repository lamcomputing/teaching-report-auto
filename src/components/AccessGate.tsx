import { FormEvent, useState } from 'react';

interface AccessGateProps {
  onSubmit: (code: string) => Promise<string | null>;
  onAdminSignIn?: () => void;
  isSigningIn?: boolean;
}

/** Asks for the team access code. `onSubmit` returns an error message, or null when the code works. */
export function AccessGate({ onSubmit, onAdminSignIn, isSigningIn }: AccessGateProps) {
  const [code, setCode] = useState('');
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);

  const handleSubmit = async (e: FormEvent) => {
    e.preventDefault();
    if (!code.trim() || busy) return;
    setBusy(true);
    setError('');
    const message = await onSubmit(code);
    setBusy(false);
    if (message) setError(message);
  };

  return (
    <form
      onSubmit={(e) => void handleSubmit(e)}
      className="max-w-sm mx-auto mt-16 bg-white border border-slate-200 rounded-lg p-6 space-y-4"
    >
      <div>
        <h1 className="text-base font-bold text-slate-900">Nhập mã truy cập</h1>
        <p className="text-xs text-slate-500 mt-1">
          Mỗi máy chỉ cần nhập một lần. Chưa có mã thì hỏi quản trị viên.
        </p>
      </div>
      <input
        type="password"
        autoComplete="off"
        aria-label="Mã truy cập"
        value={code}
        onChange={(e) => setCode(e.target.value)}
        className="w-full px-3 py-2 text-sm border border-slate-300 rounded-md"
      />
      {error && (
        <p role="alert" className="text-xs font-medium text-rose-700">
          {error}
        </p>
      )}
      <button
        type="submit"
        disabled={busy || !code.trim()}
        className="w-full px-3 py-2 text-sm font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded-md cursor-pointer disabled:opacity-50"
      >
        {busy ? 'Đang mở...' : 'Vào app'}
      </button>
      {onAdminSignIn && (
        <div className="pt-3 border-t border-slate-100 text-center">
          <button
            type="button"
            disabled={isSigningIn}
            onClick={onAdminSignIn}
            className="text-xs font-medium text-[#1E3A5F] hover:underline cursor-pointer disabled:opacity-50"
          >
            {isSigningIn ? 'Đang đăng nhập Google...' : 'Quản trị viên? Đăng nhập Google để vào Cấu hình'}
          </button>
        </div>
      )}
    </form>
  );
}
