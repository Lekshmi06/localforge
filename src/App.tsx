import { useState } from 'react';
import { ComingSoonTool } from './components/ComingSoonTool';
import { CompressOfficeTool } from './components/CompressOfficeTool';
import { ConvertFormatTool } from './components/ConvertFormatTool';
import { Header } from './components/Header';
import { Sidebar, type ToolId } from './components/Sidebar';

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

      <div className="flex flex-1">
        <Sidebar
          activeTool={activeTool}
          onSelectTool={setActiveTool}
          mobileOpen={mobileSidebarOpen}
          onCloseMobile={() => setMobileSidebarOpen(false)}
        />

        <main className="flex-1 overflow-y-auto px-4 py-8 sm:px-8 lg:px-10">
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
