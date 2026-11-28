import {
  FileArchive,
  FilePlus2,
  ImageDown,
  QrCode,
  RefreshCw,
  X,
} from 'lucide-react';
import type { ComponentType } from 'react';

export type ToolId =
  | 'compress-office'
  | 'merge-pdf'
  | 'compress-image'
  | 'convert-format'
  | 'qr-code';

interface NavItem {
  id: ToolId;
  label: string;
  icon: ComponentType<{ className?: string }>;
  comingSoon?: boolean;
}

interface NavGroup {
  title: string;
  items: NavItem[];
}

const NAV_GROUPS: NavGroup[] = [
  {
    title: 'Documents',
    items: [
      { id: 'compress-office', label: 'Compress PPTX / DOCX', icon: FileArchive },
      {
        id: 'merge-pdf',
        label: 'Merge PDF',
        icon: FilePlus2,
        comingSoon: true,
      },
    ],
  },
  {
    title: 'Image & Media',
    items: [
      {
        id: 'compress-image',
        label: 'Compress Image',
        icon: ImageDown,
        comingSoon: true,
      },
      {
        id: 'convert-format',
        label: 'Convert Format',
        icon: RefreshCw,
        comingSoon: true,
      },
    ],
  },
  {
    title: 'Generators',
    items: [
      { id: 'qr-code', label: 'QR Code', icon: QrCode, comingSoon: true },
    ],
  },
];

interface SidebarProps {
  activeTool: ToolId;
  onSelectTool: (tool: ToolId) => void;
  mobileOpen: boolean;
  onCloseMobile: () => void;
}

export function Sidebar({
  activeTool,
  onSelectTool,
  mobileOpen,
  onCloseMobile,
}: SidebarProps) {
  const navContent = (
    <nav className="flex flex-1 flex-col gap-6 p-4" aria-label="Tool navigation">
      {NAV_GROUPS.map((group) => (
        <div key={group.title}>
          <h2 className="mb-2 px-2.5 text-[11px] font-semibold uppercase tracking-wider text-slate-400">
            {group.title}
          </h2>
          <ul className="space-y-1">
            {group.items.map((item) => {
              const Icon = item.icon;
              const isActive = activeTool === item.id;
              return (
                <li key={item.id}>
                  <button
                    type="button"
                    onClick={() => {
                      onSelectTool(item.id);
                      onCloseMobile();
                    }}
                    className={`flex w-full items-center justify-between rounded-lg px-2.5 py-2 text-sm font-medium transition ${
                      isActive
                        ? 'bg-[#6366F1]/15 text-white ring-1 ring-inset ring-[#6366F1]/40'
                        : 'text-slate-300 hover:bg-[#131A2A] hover:text-white'
                    }`}
                  >
                    <span className="flex items-center gap-2.5">
                      <Icon
                        className={`h-4 w-4 shrink-0 ${
                          isActive ? 'text-[#6366F1]' : 'text-slate-400'
                        }`}
                      />
                      <span>{item.label}</span>
                    </span>
                    {item.comingSoon && (
                      <span className="rounded-md border border-[#1E293B] bg-[#0B0F19] px-1.5 py-0.5 text-[10px] font-medium text-slate-400">
                        Soon
                      </span>
                    )}
                  </button>
                </li>
              );
            })}
          </ul>
        </div>
      ))}
    </nav>
  );

  return (
    <>
      {/* Desktop sidebar */}
      <aside className="hidden w-64 shrink-0 border-r border-[#1E293B] bg-[#0B0F19] lg:flex lg:flex-col">
        {navContent}
      </aside>

      {/* Mobile drawer */}
      {mobileOpen && (
        <div className="fixed inset-0 z-40 flex lg:hidden">
          <div
            className="fixed inset-0 bg-black/60 backdrop-blur-xs"
            onClick={onCloseMobile}
            aria-hidden="true"
          />
          <aside className="relative z-10 flex w-64 max-w-[80vw] flex-col border-r border-[#1E293B] bg-[#0B0F19]">
            <div className="flex h-16 items-center justify-between border-b border-[#1E293B] px-4">
              <span className="text-sm font-semibold text-slate-200">Tools</span>
              <button
                type="button"
                onClick={onCloseMobile}
                className="inline-flex h-8 w-8 items-center justify-center rounded-lg text-slate-400 hover:bg-[#131A2A] hover:text-white"
                aria-label="Close navigation"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            {navContent}
          </aside>
        </div>
      )}
    </>
  );
}
