import { Menu, ShieldCheck } from 'lucide-react';

interface HeaderProps {
  onLogoClick: () => void;
  onToggleMobileSidebar: () => void;
}

export function Header({ onLogoClick, onToggleMobileSidebar }: HeaderProps) {
  return (
    <header className="sticky top-0 z-30 flex h-16 shrink-0 items-center justify-between border-b border-[#1E293B] bg-[#0B0F19]/95 px-4 backdrop-blur sm:px-6">
      <div className="flex items-center gap-3">
        <button
          type="button"
          onClick={onToggleMobileSidebar}
          className="inline-flex h-9 w-9 items-center justify-center rounded-lg border border-[#1E293B] bg-[#131A2A] text-slate-300 transition hover:border-slate-600 hover:text-white lg:hidden"
          aria-label="Toggle navigation"
        >
          <Menu className="h-4 w-4" />
        </button>

        <button
          type="button"
          onClick={onLogoClick}
          className="group flex items-center gap-2.5 rounded-lg py-1 pr-2 text-left transition focus:outline-none focus-visible:ring-2 focus-visible:ring-[#6366F1]"
          title="Return to LocalForge workspace"
        >
          <span className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#6366F1] text-white shadow-sm shadow-[#6366F1]/30 transition group-hover:bg-[#5558E8]">
            <svg
              viewBox="0 0 24 24"
              fill="none"
              className="h-4 w-4"
              stroke="currentColor"
              strokeWidth="2.2"
              strokeLinecap="round"
              strokeLinejoin="round"
              aria-hidden="true"
            >
              <path d="M4 17h16" />
              <path d="M6 17V9l6-4 6 4v8" />
              <path d="M10 17v-5h4v5" />
            </svg>
          </span>
          <span className="text-base font-semibold tracking-tight text-slate-100">
            Local<span className="text-[#6366F1]">Forge</span>
          </span>
        </button>
      </div>

      <div className="flex items-center gap-2 rounded-full border border-emerald-500/25 bg-emerald-950/35 px-3 py-1.5 text-xs font-medium text-emerald-300">
        <ShieldCheck className="h-3.5 w-3.5 shrink-0 text-emerald-400" />
        <span className="hidden sm:inline">
          100% Local &amp; Private — Files Never Leave Your Browser
        </span>
        <span className="sm:hidden">100% Local &amp; Private</span>
      </div>
    </header>
  );
}
