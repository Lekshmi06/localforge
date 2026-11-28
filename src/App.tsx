import { useState } from 'react';
import { ComingSoonTool } from './components/ComingSoonTool';
import { CompressOfficeTool } from './components/CompressOfficeTool';
import { ConvertFormatTool } from './components/ConvertFormatTool';
import { Header } from './components/Header';
import { Sidebar } from './components/Sidebar';
import { NAV_GROUPS, type ToolId } from './types/navigation';

const ALL_TOOLS = NAV_GROUPS.flatMap((group) => group.items);

export function App() {
  const [activeTool, setActiveTool] = useState<ToolId>('compress-office');
  const [mobileSidebarOpen, setMobileSidebarOpen] = useState(false);

  const returnToMainWorkspace = () => {
    setActiveTool('compress-office');
    setMobileSidebarOpen(false);
  };

  return (
    <div className="flex min-h-screen flex-col bg-[#0B0F19] text-slate-100 antialiased">
      <Header
        onLogoClick={returnToMainWorkspace}
        onToggleMobileSidebar={() => setMobileSidebarOpen((open) => !open)}
      />

      {/* Mobile-only Quick-Tool Switcher Bar */}
      <div className="border-b border-[#1E293B] bg-[#0B0F19] px-4 py-2.5 lg:hidden">
        <nav
          aria-label="Quick tool switcher"
          className="flex items-center gap-2 overflow-x-auto pb-0.5 [scrollbar-width:none] [&::-webkit-scrollbar]:hidden"
        >
          {ALL_TOOLS.map((tool) => {
            const Icon = tool.icon;
            const isActive = activeTool === tool.id;
            return (
              <button
                key={tool.id}
                type="button"
                onClick={() => setActiveTool(tool.id)}
                className={`inline-flex shrink-0 items-center gap-1.5 rounded-full border px-3 py-1.5 text-xs font-medium transition ${
                  isActive
                    ? 'border-[#6366F1] bg-[#6366F1]/15 text-white'
                    : 'border-[#1E293B] bg-[#131A2A] text-slate-300 hover:border-slate-600 hover:text-white'
                }`}
              >
                <Icon
                  className={`h-3.5 w-3.5 shrink-0 ${
                    isActive ? 'text-[#6366F1]' : 'text-slate-400'
                  }`}
                />
                <span>{tool.label}</span>
                {tool.comingSoon && (
                  <span className="rounded bg-[#0B0F19] px-1 py-0.2 text-[9px] font-medium text-slate-400">
                    Soon
                  </span>
                )}
              </button>
            );
          })}
        </nav>
      </div>

      <div className="flex flex-1">
        <Sidebar
          activeTool={activeTool}
          onSelectTool={setActiveTool}
          mobileOpen={mobileSidebarOpen}
          onCloseMobile={() => setMobileSidebarOpen(false)}
        />

        <main className="flex-1 overflow-y-auto px-4 py-6 sm:px-8 sm:py-8 lg:px-10">
          {activeTool === 'compress-office' ? (
            <CompressOfficeTool />
          ) : activeTool === 'convert-format' ? (
            <ConvertFormatTool />
          ) : (
            <ComingSoonTool
              toolId={activeTool}
              onReturnToWorkspace={returnToMainWorkspace}
            />
          )}
        </main>
      </div>
    </div>
  );
}

export default App;
