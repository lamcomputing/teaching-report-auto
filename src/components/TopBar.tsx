import { Cloud, LogIn, LogOut } from 'lucide-react';

export type SimpleTab = 'results' | 'messages' | 'config';

interface TopBarProps {
  activeTab: SimpleTab;
  onSelectTab: (tab: SimpleTab) => void;
  totalSessions: number;
  userDisplayName: string | null;
  authReady: boolean;
  isSigningIn: boolean;
  isAdmin: boolean;
  onSignIn: () => void;
  onSignOut: () => void;
}

const NAV_ITEMS: Array<{ id: SimpleTab; label: string }> = [
  { id: 'results', label: 'Kết quả' },
  { id: 'messages', label: 'Tin nhắn' },
  { id: 'config', label: 'Cấu hình' },
];

export function TopBar({
  activeTab,
  onSelectTab,
  totalSessions,
  userDisplayName,
  authReady,
  isSigningIn,
  isAdmin,
  onSignIn,
  onSignOut,
}: TopBarProps) {
  return (
    <header className="sticky top-0 z-30 bg-white border-b border-slate-200">
      <div className="max-w-[1520px] mx-auto px-4 md:px-6 h-14 flex items-center justify-between gap-4">
        {/* Zone 1: Brand wordmark */}
        <button
          type="button"
          onClick={() => onSelectTab('results')}
          className="text-[16px] font-bold tracking-tight text-[#1E3A5F] whitespace-nowrap shrink-0 cursor-pointer"
        >
          OEA Báo Cáo
        </button>

        {/* Zone 2: Tabs (configuration is for admins) */}
        <nav aria-label="Điều hướng chính" className="flex items-center gap-8">
          {NAV_ITEMS.filter((item) => item.id !== 'config' || isAdmin).map((item) => {
            const isActive = activeTab === item.id;
            return (
              <button
                key={item.id}
                type="button"
                aria-current={isActive ? 'page' : undefined}
                onClick={() => onSelectTab(item.id)}
                className={`relative py-4 text-sm font-semibold whitespace-nowrap shrink-0 transition-colors cursor-pointer ${
                  isActive ? 'text-[#1E3A5F]' : 'text-slate-500 hover:text-slate-900'
                }`}
              >
                {item.label}
                {isActive && (
                  <span className="absolute bottom-0 left-0 right-0 h-[2px] bg-[#1E3A5F]" aria-hidden="true" />
                )}
              </button>
            );
          })}
        </nav>

        {/* Zone 3: Session count + Shared Cloud Google Account */}
        <div className="flex items-center gap-3 shrink-0">
          <span className="hidden md:inline text-xs font-mono tabular-nums text-slate-500">
            {totalSessions} buổi học
          </span>

          {authReady && (
            userDisplayName ? (
              <div className="flex items-center gap-2 pl-2 border-l border-slate-200">
                <span
                  className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-700 max-w-[140px] truncate"
                  title={isAdmin ? 'Quản trị viên' : 'Tài khoản này không có quyền sửa cấu hình'}
                >
                  <Cloud
                    className={`w-3.5 h-3.5 shrink-0 ${
                      isAdmin ? 'text-emerald-600' : 'text-slate-400'
                    }`}
                    aria-hidden="true"
                  />
                  <span className="truncate">{userDisplayName}</span>
                </span>
                <button
                  type="button"
                  onClick={onSignOut}
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-500 hover:text-slate-800 border border-slate-200 hover:bg-slate-50 rounded cursor-pointer"
                  title="Đăng xuất"
                >
                  <LogOut className="w-3 h-3" aria-hidden="true" />
                  <span className="hidden sm:inline">Thoát</span>
                </button>
              </div>
            ) : (
              <button
                type="button"
                disabled={isSigningIn}
                onClick={onSignIn}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-[#1E3A5F] hover:bg-[#162B47] rounded-md cursor-pointer disabled:opacity-50"
              >
                <LogIn className="w-3.5 h-3.5" aria-hidden="true" />
                <span>{isSigningIn ? 'Đang đăng nhập...' : 'Quản trị'}</span>
              </button>
            )
          )}
        </div>
      </div>
    </header>
  );
}
