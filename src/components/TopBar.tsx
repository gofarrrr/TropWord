import {
  ChevronDown,
  Download,
  FileText,
  GitCompareArrows,
  PanelRightClose,
  PanelRightOpen,
  Plug,
  Save,
} from 'lucide-react';
import type { WorkMode } from '../core/types';

interface TopBarProps {
  fileName: string;
  mode: WorkMode;
  wsConnected: boolean;
  isSaving: boolean;
  isComparing?: boolean;
  isRedlinePreview?: boolean;
  sidebarOpen: boolean;
  onOpenDocPicker: () => void;
  onChangeMode: (mode: WorkMode) => void;
  onOpenMcpModal: () => void;
  onOpenCompareModal?: () => void;
  onSaveWorkingCopy: () => void;
  onOpenExportModal: () => void;
  onToggleSidebar: () => void;
}

export function TopBar({
  fileName,
  mode,
  wsConnected,
  isSaving,
  isComparing = false,
  isRedlinePreview = false,
  sidebarOpen,
  onOpenDocPicker,
  onChangeMode,
  onOpenMcpModal,
  onOpenCompareModal,
  onSaveWorkingCopy,
  onOpenExportModal,
  onToggleSidebar,
}: TopBarProps) {
  return (
    <header className="min-h-14 xl:h-14 shrink-0 bg-paper border-b border-rule px-3 sm:px-4 2xl:px-6 py-1.5 xl:py-0 flex flex-wrap xl:flex-nowrap items-center justify-between gap-x-2 gap-y-1.5 2xl:gap-x-4 z-20">
      {/* Left zone: Brand + Document switcher + quiet live local connection state */}
      <div className="flex items-center gap-1.5 sm:gap-2.5 min-w-0">
        <span className="text-base font-medium tracking-tight text-heading whitespace-nowrap shrink-0">
          TropWord
        </span>
        <span className="hidden sm:inline text-control select-none shrink-0" aria-hidden="true">
          /
        </span>
        <button
          type="button"
          onClick={onOpenDocPicker}
          className="inline-flex items-center gap-1.5 min-h-8 px-1.5 xl:px-2 rounded-ui text-label 2xl:text-ui font-medium text-ink hover:bg-selected transition-colors min-w-0 max-w-[250px] 2xl:max-w-[340px]"
          title="Zmień lub wgraj plik .docx"
        >
          <FileText className="w-4 h-4 text-muted shrink-0" aria-hidden="true" />
          <span className="truncate">{fileName}</span>
          <ChevronDown className="w-3.5 h-3.5 text-control shrink-0" aria-hidden="true" />
        </button>

        <div className="hidden md:flex flex-col min-[1420px]:flex-row min-[1420px]:items-center min-[1420px]:gap-1.5 text-meta leading-[15px] text-muted whitespace-nowrap shrink-0 pl-2 min-[1420px]:pl-2.5 border-l border-rule">
          <span>Połączenie lokalne</span>
          <span className="hidden min-[1420px]:inline text-control" aria-hidden="true">
            ·
          </span>
          <span className="inline-flex items-center gap-1.5">
            <span
              className={`trop-dot ${wsConnected ? 'bg-confirm-dot' : 'bg-check-dot'}`}
              aria-hidden="true"
            />
            <span className={wsConnected ? 'text-confirm font-medium' : 'text-check font-medium'}>
              {wsConnected ? 'aktywne' : 'łączenie…'}
            </span>
          </span>
        </div>
      </div>

      {/* Middle zone: Work mode segmented selector (Recenzja umowy / Własny projekt) */}
      <div
        role="group"
        aria-label="Tryb pracy dokumentu"
        className="hidden md:flex items-center gap-0.5 p-0.5 bg-surface rounded-ui border border-rule shrink-0"
      >
        <button
          type="button"
          disabled={isRedlinePreview}
          title={isRedlinePreview ? 'Niedostępne w podglądzie porównania — wróć do dokumentu roboczego' : undefined}
          onClick={() => onChangeMode('review')}
          aria-pressed={!isRedlinePreview && mode === 'review'}
          className={`min-h-7 px-2 min-[1420px]:px-2.5 text-meta min-[1420px]:text-label font-medium rounded-ui transition-colors whitespace-nowrap shrink-0 disabled:opacity-45 disabled:cursor-not-allowed ${
            !isRedlinePreview && mode === 'review'
              ? 'bg-selected text-ink'
              : 'text-muted hover:text-ink hover:bg-selected/50'
          }`}
        >
          Recenzja umowy
        </button>
        <button
          type="button"
          disabled={isRedlinePreview}
          title={isRedlinePreview ? 'Niedostępne w podglądzie porównania — wróć do dokumentu roboczego' : undefined}
          onClick={() => onChangeMode('draft')}
          aria-pressed={!isRedlinePreview && mode === 'draft'}
          className={`min-h-7 px-2 min-[1420px]:px-2.5 text-meta min-[1420px]:text-label font-medium rounded-ui transition-colors whitespace-nowrap shrink-0 disabled:opacity-45 disabled:cursor-not-allowed ${
            !isRedlinePreview && mode === 'draft'
              ? 'bg-selected text-ink'
              : 'text-muted hover:text-ink hover:bg-selected/50'
          }`}
        >
          Własny projekt
        </button>
      </div>

      {/* Right zone: Actions */}
      <div className="flex items-center gap-1.5 2xl:gap-2 shrink-0 ml-auto xl:ml-0">
        <button
          type="button"
          onClick={onOpenMcpModal}
          className="hidden sm:inline-flex items-center gap-1.5 min-h-8 px-2 2xl:px-2.5 text-meta min-[1420px]:text-label font-medium text-ink hover:bg-selected rounded-ui transition-colors whitespace-nowrap shrink-0"
        >
          <Plug className="w-3.5 h-3.5 text-muted shrink-0 xl:hidden min-[1420px]:inline" aria-hidden="true" />
          <span>Połączenie z asystentem</span>
        </button>

        {onOpenCompareModal && (
          <button
            type="button"
            onClick={onOpenCompareModal}
            className="inline-flex items-center gap-1.5 min-h-8 px-2 min-[1420px]:px-2.5 2xl:px-3 text-meta min-[1420px]:text-label font-medium action-secondary transition-colors whitespace-nowrap shrink-0"
          >
            <GitCompareArrows className="w-3.5 h-3.5 text-muted shrink-0 xl:hidden min-[1420px]:inline" aria-hidden="true" />
            <span>{isComparing ? 'Porównywanie…' : 'Porównaj wersje'}</span>
          </button>
        )}

        <button
          type="button"
          onClick={onSaveWorkingCopy}
          disabled={isSaving || isRedlinePreview}
          title={isRedlinePreview ? 'Niedostępne w podglądzie porównania — wróć do dokumentu roboczego' : undefined}
          className="inline-flex items-center gap-1.5 min-h-8 px-2 min-[1420px]:px-2.5 2xl:px-3 text-meta min-[1420px]:text-label font-medium action-secondary transition-colors whitespace-nowrap shrink-0 disabled:opacity-45 disabled:cursor-not-allowed"
        >
          <Save className="w-3.5 h-3.5 text-muted shrink-0 xl:hidden min-[1420px]:inline" aria-hidden="true" />
          <span>{isSaving ? 'Zapisywanie…' : 'Zapisz kopię'}</span>
        </button>

        <button
          type="button"
          onClick={onOpenExportModal}
          disabled={isRedlinePreview}
          title={isRedlinePreview ? 'Niedostępne w podglądzie porównania — wróć do dokumentu roboczego' : undefined}
          className="inline-flex items-center gap-1.5 min-h-8 px-2.5 2xl:px-3 text-meta min-[1420px]:text-label font-medium action-primary transition-colors whitespace-nowrap shrink-0 disabled:opacity-45 disabled:cursor-not-allowed"
        >
          <Download className="w-3.5 h-3.5 shrink-0 xl:hidden min-[1420px]:inline" aria-hidden="true" />
          <span>Eksportuj dla klienta</span>
        </button>

        <button
          type="button"
          onClick={onToggleSidebar}
          aria-label={sidebarOpen ? 'Zwiń panel boczny' : 'Rozwiń panel boczny'}
          title={sidebarOpen ? 'Zwiń panel boczny' : 'Rozwiń panel boczny'}
          className="p-2 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors shrink-0"
        >
          {sidebarOpen ? (
            <PanelRightClose className="w-4 h-4" aria-hidden="true" />
          ) : (
            <PanelRightOpen className="w-4 h-4" aria-hidden="true" />
          )}
        </button>
      </div>
    </header>
  );
}
