import React from 'react';
import { Download, Moon, Sun, Layers } from 'lucide-react';

export type StudioViewTab = 'studio' | 'explorer' | 'diff' | 'architecture';

interface TopNavHeaderProps {
  activeTab: StudioViewTab;
  onSelectTab: (tab: StudioViewTab) => void;
  hasPresentation: boolean;
  diffPassesCount: number;
  darkMode: boolean;
  onToggleDarkMode: () => void;
  onDownloadPptx: () => void;
}

export const TopNavHeader: React.FC<TopNavHeaderProps> = ({
  activeTab,
  onSelectTab,
  hasPresentation,
  diffPassesCount,
  darkMode,
  onToggleDarkMode,
  onDownloadPptx,
}) => {
  const navItems: Array<{ id: StudioViewTab; label: string }> = [
    { id: 'studio', label: 'Studio' },
    { id: 'explorer', label: 'AST Explorer' },
    {
      id: 'diff',
      label: diffPassesCount > 0 ? `Diff Log (${diffPassesCount})` : 'Diff Log',
    },
    { id: 'architecture', label: 'Architecture' },
  ];

  return (
    <header className="sticky top-0 z-30 flex items-center justify-between gap-8 px-6 h-14 border-b border-slate-200 dark:border-slate-800 bg-white/95 dark:bg-slate-900/95 backdrop-blur-xs">
      {/* Left Zone: Wordmark */}
      <div className="flex items-center gap-2.5 shrink-0">
        <div className="w-7 h-7 rounded-md bg-blue-600 text-white flex items-center justify-center shrink-0">
          <Layers className="w-4 h-4" />
        </div>
        <span className="text-sm font-bold tracking-tight text-slate-900 dark:text-slate-100 whitespace-nowrap">
          Surgical PPTX Studio
        </span>
      </div>

      {/* Center Zone: 4 Navigation Tabs */}
      <nav
        aria-label="Primary Workspace Views"
        className="flex items-center gap-6 overflow-x-auto h-full"
      >
        {navItems.map((item) => {
          const isActive = activeTab === item.id;
          return (
            <button
              key={item.id}
              type="button"
              onClick={() => onSelectTab(item.id)}
              data-testid={`nav-tab-${item.id}`}
              className={`h-full inline-flex items-center text-xs whitespace-nowrap transition-colors cursor-pointer border-b-2 ${
                isActive
                  ? 'border-blue-600 text-blue-600 dark:border-blue-400 dark:text-blue-400 font-semibold'
                  : 'border-transparent text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100 font-medium'
              }`}
            >
              {item.label}
            </button>
          );
        })}
      </nav>

      {/* Right Zone: Theme Toggle + Single Primary CTA */}
      <div className="flex items-center gap-3 shrink-0">
        <button
          type="button"
          onClick={onToggleDarkMode}
          aria-label={darkMode ? 'Switch to light theme' : 'Switch to dark theme'}
          className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100 rounded-md transition-colors cursor-pointer whitespace-nowrap"
        >
          {darkMode ? <Sun className="w-3.5 h-3.5" /> : <Moon className="w-3.5 h-3.5" />}
          <span className="hidden sm:inline">{darkMode ? 'Light' : 'Dark'}</span>
        </button>

        {hasPresentation && (
          <button
            type="button"
            onClick={onDownloadPptx}
            data-testid="header-download-btn"
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-blue-600 hover:bg-blue-500 rounded-lg transition-colors cursor-pointer whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Download Final .pptx</span>
          </button>
        )}
      </div>
    </header>
  );
};
