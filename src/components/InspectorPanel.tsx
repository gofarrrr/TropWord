import { type CSSProperties, memo, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowUpRight,
  Check,
  CheckCheck,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Keyboard,
  MessageSquare,
  MoreHorizontal,
  RefreshCw,
  Scale,
  Search,
  X,
} from 'lucide-react';
import {
  isChangeActionAvailable,
  isCleanExportBlockedByChange,
  type AuditCheckType,
  type CommentThread,
  type DocumentSnapshot,
  type LegalAuditOptions,
  type LegalAuditReport,
  type TrackedChangeSummary,
  type VerificationCheck,
} from '../core/types';
import { formatVerificationDisplay, trackedChangePlaceholder } from '../core/legal-audit';
import { polishCount } from '../core/polish';
import {
  collapseCompanionParagraphMarks,
  collectReviewAuthors,
  filterAuditFindings,
  filterCommentThreads,
  filterTrackedChanges,
  isAuditFindingNeedsAttention,
  isChangeNeedsAttention,
  isCommentNeedsAttention,
  normalizeSearchQuery,
  type ReviewScope,
} from './review-flow';

function formatCheckBadge(check: VerificationCheck): string {
  if (check.check === 'register') return `${check.registry}: ${check.status}`;
  if (check.check === 'quotation') return `cytat: ${check.status}`;
  if (check.check === 'in_force') return `obowiązywanie: ${check.status}`;
  return 'Nierozpoznany rodzaj sprawdzenia.';
}

export interface ReviewHandoffExportInfo {
  ready: boolean;
  clientExportBlockers?: readonly string[];
  cleanExportBlockers?: readonly string[];
  openVerificationFlags: number;
  hiddenText?: DocumentSnapshot['hiddenText'];
  missingFonts?: DocumentSnapshot['missingFonts'];
}

interface InspectorPanelProps {
  trackedChanges: TrackedChangeSummary[];
  comments: CommentThread[];
  audit: LegalAuditReport | null;
  activeTab: 'changes' | 'audit';
  activeChangeId: string | null;
  isAuditing: boolean;
  onChangeTab: (tab: 'changes' | 'audit') => void;
  onJumpToAnchor: (anchorId: string, changeId?: string) => void;
  onAcceptChange: (changeId: string) => void;
  onRejectChange: (changeId: string) => void;
  onAcceptAllAi: (changeIds: string[]) => void;
  isAcceptingAllAi?: boolean;
  onRunAudit: (options?: LegalAuditOptions) => void;
  onResolveComment: (commentId: string, resolved: boolean) => void;
  /** R4g D9: deletes the whole thread of the assistant (the caller asks for the confirmation). */
  onDeleteAssistantThread?: (comment: CommentThread) => void;
  /** R4g B5: marks a comment of the lawyer internal, or takes the mark off. */
  onSetCommentInternal?: (commentId: string, internal: boolean) => void;
  /** The name of the lawyer: only comments under it can be marked internal. */
  lawyerAuthor?: string;
  /** R-WC5 (G4): confirmed own-author aliases for this document (allows marking their comments internal too). */
  confirmedAuthorAliases?: readonly string[];
  /** R4j C: marks "internal" whose comment is not in the file any more; they block the export for the other side until the lawyer takes them off. */
  lostInternalMarks?: Array<{ stableId: string; preview: string }>;
  /** R-UX1 optional controlled review flow props (standalone renders fall back to internal state). */
  reviewScope?: ReviewScope;
  onChangeReviewScope?: (scope: ReviewScope) => void;
  reviewAuthor?: string;
  onChangeReviewAuthor?: (author: string) => void;
  reviewSearch?: string;
  onChangeReviewSearch?: (query: string) => void;
  onClearReviewFilters?: () => void;
  autoAdvance?: boolean;
  onChangeAutoAdvance?: (enabled: boolean) => void;
  onOpenShortcutsHelp?: () => void;
  onStepChange?: (direction: 'next' | 'prev') => void;
  /** Incremented by the `/` shortcut in App to open & focus the filter drawer. */
  filterFocusNonce?: number;
  /** Desktop panel width in px (resizable via splitter in App). */
  width?: number;
  /** Stage 3 #3: live export readiness summary for the calm "Gotowe -> Audyt -> Eksport" hand-off card. */
  exportInfo?: ReviewHandoffExportInfo;
  /** Stage 3 #3: opens ExportClientModal directly from the hand-off card. */
  onOpenExportModal?: () => void;
  /** Stage 3 #1b: true while focus is inside the ProseMirror document editor (review shortcuts A/R/J/K paused). */
  editorHasFocus?: boolean;
}

function InspectorPanelImpl({
  trackedChanges: rawTrackedChanges,
  comments,
  audit,
  activeTab,
  activeChangeId,
  isAuditing,
  onChangeTab,
  onJumpToAnchor,
  onAcceptChange,
  onRejectChange,
  onAcceptAllAi,
  isAcceptingAllAi = false,
  onRunAudit,
  onResolveComment,
  onDeleteAssistantThread,
  onSetCommentInternal,
  lostInternalMarks,
  lawyerAuthor,
  confirmedAuthorAliases,
  reviewScope: controlledScope,
  onChangeReviewScope,
  reviewAuthor: controlledAuthor,
  onChangeReviewAuthor,
  reviewSearch: controlledSearch,
  onChangeReviewSearch,
  onClearReviewFilters,
  autoAdvance: controlledAutoAdvance,
  onChangeAutoAdvance,
  onOpenShortcutsHelp,
  onStepChange,
  filterFocusNonce = 0,
  width,
  exportInfo,
  onOpenExportModal,
  editorHasFocus = false,
}: InspectorPanelProps) {
  const trackedChanges = useMemo(
    () => collapseCompanionParagraphMarks(rawTrackedChanges),
    [rawTrackedChanges],
  );
  const [uncontrolledScope, setUncontrolledScope] = useState<ReviewScope>('assistant');
  const [uncontrolledAuthor, setUncontrolledAuthor] = useState<string>('');
  const [uncontrolledSearch, setUncontrolledSearch] = useState<string>('');
  const [uncontrolledAutoAdvance, setUncontrolledAutoAdvance] = useState<boolean>(true);
  const [auditFilter, setAuditFilter] = useState<'all' | AuditCheckType>('all');
  const [auditOnlyNeedsAttention, setAuditOnlyNeedsAttention] = useState<boolean>(false);
  const [auditIncludeOrphanSpaces, setAuditIncludeOrphanSpaces] = useState<boolean>(false);
  const [filterDrawerOpen, setFilterDrawerOpen] = useState<boolean>(
    () => normalizeSearchQuery(controlledSearch ?? '').length > 0 || (controlledAuthor ?? '').length > 0,
  );
  const [panelMenuOpen, setPanelMenuOpen] = useState<boolean>(false);
  const [authorMenuOpen, setAuthorMenuOpen] = useState<boolean>(false);

  const scrollContainerRef = useRef<HTMLDivElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);
  const panelMenuRef = useRef<HTMLDivElement>(null);
  const authorMenuRef = useRef<HTMLDivElement>(null);
  const lastFocusNonceRef = useRef(filterFocusNonce);
  const pendingSearchFocusRef = useRef(false);

  useEffect(() => {
    if (filterFocusNonce === lastFocusNonceRef.current) return;
    lastFocusNonceRef.current = filterFocusNonce;
    pendingSearchFocusRef.current = true;
    setFilterDrawerOpen(true);
  }, [filterFocusNonce]);

  useEffect(() => {
    if (!authorMenuOpen && !panelMenuOpen) return;
    const onPointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      if (authorMenuOpen && authorMenuRef.current && !authorMenuRef.current.contains(target)) {
        setAuthorMenuOpen(false);
      }
      if (panelMenuOpen && panelMenuRef.current && !panelMenuRef.current.contains(target)) {
        setPanelMenuOpen(false);
      }
    };
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.stopPropagation();
        setAuthorMenuOpen(false);
        setPanelMenuOpen(false);
      }
    };
    document.addEventListener('pointerdown', onPointerDown);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [authorMenuOpen, panelMenuOpen]);

  const scope = controlledScope ?? uncontrolledScope;
  const author = controlledAuthor ?? uncontrolledAuthor;
  const search = controlledSearch ?? uncontrolledSearch;
  const autoAdvance = controlledAutoAdvance ?? uncontrolledAutoAdvance;

  const setScope = (next: ReviewScope) => {
    if (onChangeReviewScope) {
      onChangeReviewScope(next);
    } else {
      setUncontrolledScope(next);
      setUncontrolledAuthor('');
    }
  };

  const setAuthor = (next: string) => {
    if (onChangeReviewAuthor) {
      onChangeReviewAuthor(next);
    } else {
      setUncontrolledAuthor(next);
      if (next && next !== 'Asystent' && uncontrolledScope === 'assistant') {
        setUncontrolledScope('all');
      }
    }
  };

  const setSearch = (next: string) => {
    if (onChangeReviewSearch) {
      onChangeReviewSearch(next);
    } else {
      setUncontrolledSearch(next);
    }
  };

  const clearFilters = () => {
    if (onClearReviewFilters) {
      onClearReviewFilters();
    } else {
      setUncontrolledSearch('');
      setUncontrolledAuthor('');
    }
  };

  const setAutoAdvance = (next: boolean) => {
    if (onChangeAutoAdvance) {
      onChangeAutoAdvance(next);
    } else {
      setUncontrolledAutoAdvance(next);
    }
  };

  const filterOpts = useMemo(
    () => ({ scope, author, query: search }),
    [scope, author, search],
  );

  const assistantChanges = trackedChanges.filter((c) => c.author === 'Asystent');
  const eligibleAssistantIds = [...new Set(assistantChanges
    .filter((change) => !change.needsVerification && isChangeActionAvailable(change, 'accept'))
    .map((change) => change.changeId))];

  const allAuditFindings = audit?.findings ?? [];
  const attentionChangesCount = trackedChanges.filter(isChangeNeedsAttention).length;
  const attentionCommentsCount = comments.filter(isCommentNeedsAttention).length;
  const attentionAuditAll = allAuditFindings.filter(isAuditFindingNeedsAttention);
  const attentionTotalCount = attentionChangesCount + attentionCommentsCount + attentionAuditAll.length;

  const availableAuthors = useMemo(
    () => collectReviewAuthors(trackedChanges, comments),
    [trackedChanges, comments],
  );

  const visibleChanges = useMemo(
    () => filterTrackedChanges(trackedChanges, filterOpts),
    [trackedChanges, filterOpts],
  );
  const visibleComments = useMemo(
    () => filterCommentThreads(comments, filterOpts),
    [comments, filterOpts],
  );
  const visibleAttentionAuditFindings = useMemo(
    () =>
      scope === 'needs_attention' && !author
        ? filterAuditFindings(allAuditFindings, { onlyNeedsAttention: true, query: search })
        : [],
    [scope, author, allAuditFindings, search],
  );

  const openComments = comments.filter((c) => !c.resolved);
  const hasTextOrAuthorFilter = normalizeSearchQuery(search).length > 0 || author.length > 0;
  const isFilterDrawerOpen = filterDrawerOpen;

  useEffect(() => {
    if (!isFilterDrawerOpen || !pendingSearchFocusRef.current) return;
    pendingSearchFocusRef.current = false;
    searchInputRef.current?.focus();
    searchInputRef.current?.select();
  }, [isFilterDrawerOpen, filterFocusNonce]);

  const activeChangeIndex = activeChangeId
    ? visibleChanges.findIndex((c) => c.changeId === activeChangeId)
    : -1;
  const activeChange = activeChangeIndex >= 0 ? visibleChanges[activeChangeIndex] : null;

  // Scroll the selected change card into view inside the panel whenever activeChangeId updates.
  useEffect(() => {
    if (activeTab !== 'changes' || !activeChangeId || !scrollContainerRef.current) return;
    const escaped =
      typeof CSS !== 'undefined' && typeof CSS.escape === 'function'
        ? CSS.escape(activeChangeId)
        : activeChangeId.replace(/["\\]/g, '\\$&');
    const card = scrollContainerRef.current.querySelector<HTMLElement>(`[data-change-id="${escaped}"]`);
    if (card && typeof card.scrollIntoView === 'function') {
      card.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
    }
  }, [activeChangeId, activeTab, scope]);

  const visibleFindings = useMemo(() => {
    const byCategory = allAuditFindings.filter((f) =>
      auditFilter === 'all' ? true : f.category === auditFilter,
    );
    return filterAuditFindings(byCategory, {
      onlyNeedsAttention: auditOnlyNeedsAttention,
      query: search,
    });
  }, [allAuditFindings, auditFilter, auditOnlyNeedsAttention, search]);

  const auditTotalCount = audit?.summary.total ?? 0;
  const auditPreSendCount =
    audit?.summary.preSend ??
    allAuditFindings.filter((f) => f.category === 'pre_send').length;

  const ownAuthors = useMemo(
    () => new Set(['Asystent', ...(lawyerAuthor ? [lawyerAuthor] : []), ...(confirmedAuthorAliases ?? [])]),
    [lawyerAuthor, confirmedAuthorAliases],
  );
  const cleanBlockedByChange = useMemo(
    () => trackedChanges.some((change) => isCleanExportBlockedByChange(change, lawyerAuthor ?? '', ownAuthors)),
    [trackedChanges, lawyerAuthor, ownAuthors],
  );
  const handoffExportNotices = useMemo(() => {
    const notices: string[] = [];
    const clientBlockers = exportInfo?.clientExportBlockers ?? [];
    const cleanBlockers = exportInfo?.cleanExportBlockers ?? [];
    const openFlags = exportInfo?.openVerificationFlags ?? audit?.summary.openVerificationFlags ?? 0;
    const hiddenMsg = exportInfo?.hiddenText?.message;
    const nonHiddenClientBlockers = hiddenMsg
      ? clientBlockers.filter((msg) => msg !== hiddenMsg)
      : clientBlockers;
    if (nonHiddenClientBlockers.length > 0) {
      notices.push('Eksport dla drugiej strony zablokowany');
    }
    if (cleanBlockedByChange) {
      notices.push('Eksport czysty zablokowany (zmiany innych autorów)');
    } else if (cleanBlockers.length > 0 && (!hiddenMsg || cleanBlockers.some((msg) => msg !== hiddenMsg))) {
      notices.push('Eksport czysty zablokowany');
    }
    if (openFlags > 0) {
      notices.push(`Wymaga potwierdzenia: do sprawdzenia (${openFlags})`);
    }
    if (exportInfo?.hiddenText) {
      notices.push(`Ukryty tekst w dokumencie (${exportInfo.hiddenText.places})`);
    }
    if ((exportInfo?.missingFonts?.length ?? 0) > 0) {
      notices.push(`Czcionki spoza zestawu PDF (${exportInfo!.missingFonts!.length})`);
    }
    return notices;
  }, [exportInfo, audit?.summary.openVerificationFlags, cleanBlockedByChange]);

  return (
    <aside
      aria-label="Panel zmian i audytu prawniczego"
      data-testid="inspector-panel"
      style={width ? ({ '--inspector-width': `${width}px` } as CSSProperties) : undefined}
      className="inspector-pane shrink-0 bg-bar border-t lg:border-t-0 lg:border-l border-rule flex flex-col overflow-hidden"
    >
      {/* Row 1 (~40px): Underline tabs + 🔍 filter toggle / ↻ audit refresh + ⋯ panel menu */}
      <div className="h-10 shrink-0 bg-bar border-b border-rule px-3 flex items-center justify-between gap-2">
        <div
          role="tablist"
          aria-label="Zakładki inspektora"
          className="flex items-center gap-3.5 h-full min-w-0"
        >
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'changes'}
            onClick={() => onChangeTab('changes')}
            className={`h-full -mb-px text-label font-medium border-b-2 transition-colors whitespace-nowrap shrink-0 inline-flex items-center gap-1 ${
              activeTab === 'changes'
                ? 'border-heading text-heading'
                : 'border-transparent text-muted hover:text-ink'
            }`}
          >
            <span>Zmiany</span>
            <span className="font-mono text-meta text-muted tabular-nums">
              ({trackedChanges.length})
            </span>
          </button>

          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'audit'}
            aria-label={`Audyt prawniczy (${auditTotalCount})`}
            onClick={() => onChangeTab('audit')}
            className={`h-full -mb-px text-label font-medium border-b-2 transition-colors whitespace-nowrap shrink-0 inline-flex items-center gap-1 ${
              activeTab === 'audit'
                ? 'border-heading text-heading'
                : 'border-transparent text-muted hover:text-ink'
            }`}
          >
            <span>Audyt</span>
            <span className="font-mono text-meta text-muted tabular-nums">
              ({auditTotalCount})
            </span>
          </button>
        </div>

        <div className="flex items-center gap-0.5 shrink-0">
          {activeTab === 'changes' ? (
            <button
              type="button"
              data-testid="inspector-filter-toggle"
              aria-label="Szukaj i filtruj (/)"
              aria-pressed={isFilterDrawerOpen}
              aria-expanded={isFilterDrawerOpen}
              title={
                !isFilterDrawerOpen && hasTextOrAuthorFilter
                  ? 'Aktywny filtr zmian — kliknij, aby rozwinąć (/)'
                  : 'Szukaj i filtruj zmiany (/)'
              }
              onClick={() => {
                if (isFilterDrawerOpen) {
                  setFilterDrawerOpen(false);
                } else {
                  pendingSearchFocusRef.current = true;
                  setFilterDrawerOpen(true);
                }
              }}
              className={`relative inline-flex items-center justify-center w-7 h-7 action-ghost transition-colors ${
                !isFilterDrawerOpen && hasTextOrAuthorFilter ? 'bg-check-soft/75 text-heading' : ''
              }`}
            >
              <Search className="w-3.5 h-3.5" aria-hidden="true" />
              {hasTextOrAuthorFilter && (
                <span
                  data-testid="inspector-filter-active-dot"
                  className="absolute top-1 right-1 w-1.5 h-1.5 rounded-full bg-check-dot"
                  aria-hidden="true"
                />
              )}
            </button>
          ) : (
            <button
              type="button"
              onClick={() => onRunAudit({ includeOrphanSpaces: auditIncludeOrphanSpaces })}
              disabled={isAuditing}
              aria-label="Uruchom audyt"
              title="Uruchom ponownie lokalny audyt deterministyczny"
              className="inline-flex items-center gap-1 h-7 px-2 text-meta font-medium action-ghost transition-colors whitespace-nowrap shrink-0"
            >
              <RefreshCw
                className={`w-3 h-3 ${isAuditing ? 'animate-spin' : ''}`}
                aria-hidden="true"
              />
              <span>Odśwież</span>
            </button>
          )}

          {/* Panel options overflow menu (⋯) */}
          <div ref={panelMenuRef} className="relative">
            <button
              type="button"
              data-testid="inspector-more-btn"
              aria-label="Opcje panelu"
              aria-haspopup="menu"
              aria-expanded={panelMenuOpen}
              title="Opcje panelu i skróty"
              onClick={() => setPanelMenuOpen((open) => !open)}
              className={`inline-flex items-center justify-center w-7 h-7 action-ghost transition-colors ${
                panelMenuOpen ? 'bg-selected text-heading' : ''
              }`}
            >
              <MoreHorizontal className="w-3.5 h-3.5" aria-hidden="true" />
            </button>

            {panelMenuOpen && (
              <div
                role="menu"
                aria-label="Opcje panelu zmian"
                className="absolute right-0 mt-1.5 w-64 bg-card border border-edge rounded-[12px] shadow-dialog p-1 z-40"
              >
                <label className="w-full px-2.5 py-1.5 rounded-ui text-meta text-ink hover:bg-surface flex items-center gap-2 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={autoAdvance}
                    onChange={(e) => setAutoAdvance(e.target.checked)}
                    data-testid="auto-advance-toggle"
                    className="w-3.5 h-3.5 rounded-ui accent-[var(--primary)] shrink-0"
                  />
                  <span>Po decyzji przejdź do następnej</span>
                </label>

                {onOpenShortcutsHelp && (
                  <button
                    type="button"
                    role="menuitem"
                    data-testid="shortcuts-help-trigger"
                    onClick={() => {
                      setPanelMenuOpen(false);
                      onOpenShortcutsHelp();
                    }}
                    className="w-full text-left px-2.5 py-1.5 rounded-ui text-meta text-ink hover:bg-surface flex items-center justify-between gap-2 transition-colors"
                  >
                    <span className="inline-flex items-center gap-2 min-w-0">
                      <Keyboard className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                      <span>Skróty klawiaturowe</span>
                    </span>
                    <kbd className="font-mono text-[11px] text-muted bg-surface px-1.5 py-0.5 rounded-ui shrink-0">
                      ?
                    </kbd>
                  </button>
                )}

                {hasTextOrAuthorFilter && (
                  <>
                    <div className="my-1 border-t border-rule" role="separator" />
                    <button
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        clearFilters();
                        setFilterDrawerOpen(false);
                        setPanelMenuOpen(false);
                      }}
                      className="w-full text-left px-2.5 py-1.5 rounded-ui text-meta text-danger hover:bg-danger-soft transition-colors"
                    >
                      Wyczyść filtry
                    </button>
                  </>
                )}
              </div>
            )}
          </div>
        </div>
      </div>

      {/* TAB 1: ZMIANY (Karty Co / Gdzie / Dlaczego) */}
      {activeTab === 'changes' && (
        <div role="tabpanel" className="flex-1 flex flex-col overflow-hidden">
          {/* Row 2 (~40px): Single-line non-wrapping scope pill + right-aligned < 1 / N > stepper */}
          <div className="shrink-0 px-2.5 xl:px-3 py-1.5 bg-bar border-b border-rule flex items-center justify-between gap-1.5">
            <div
              role="group"
              aria-label="Zakres przeglądu"
              className="inline-flex flex-nowrap items-center gap-0.5 p-0.5 bg-surface rounded-ui min-w-0"
            >
              <button
                type="button"
                aria-pressed={scope === 'assistant'}
                aria-label={`Asystent (${assistantChanges.length})`}
                onClick={() => setScope('assistant')}
                className={`px-1.5 py-0.5 text-[10.5px] xl:text-[11px] leading-4 font-medium rounded-ui transition-colors whitespace-nowrap inline-flex items-center gap-1 tabular-nums ${
                  scope === 'assistant'
                    ? 'bg-paper text-heading'
                    : 'text-muted hover:text-ink'
                }`}
              >
                {assistantChanges.length > 0 && (
                  <span className="w-1.5 h-1.5 rounded-full bg-check-dot shrink-0" aria-hidden="true" />
                )}
                <span>Asystent</span>
                <span className="opacity-75">{assistantChanges.length}</span>
              </button>
              <button
                type="button"
                aria-pressed={scope === 'needs_attention'}
                aria-label={`Do sprawdzenia (${attentionTotalCount})`}
                title={`Do sprawdzenia (${attentionTotalCount})`}
                onClick={() => setScope('needs_attention')}
                data-testid="filter-needs-attention"
                className={`px-1.5 py-0.5 text-[10.5px] xl:text-[11px] leading-4 font-medium rounded-ui transition-colors whitespace-nowrap inline-flex items-center gap-1 tabular-nums ${
                  scope === 'needs_attention'
                    ? 'bg-paper text-heading'
                    : 'text-muted hover:text-ink'
                }`}
              >
                <span>Uwaga</span>
                <span className="opacity-75">{attentionTotalCount}</span>
              </button>
              <button
                type="button"
                aria-pressed={scope === 'all'}
                aria-label={`Wszystkie (${trackedChanges.length})`}
                onClick={() => setScope('all')}
                className={`px-1.5 py-0.5 text-[10.5px] xl:text-[11px] leading-4 font-medium rounded-ui transition-colors whitespace-nowrap inline-flex items-center gap-1 tabular-nums ${
                  scope === 'all'
                    ? 'bg-paper text-heading'
                    : 'text-muted hover:text-ink'
                }`}
              >
                <span>Wszystkie</span>
                <span className="opacity-75">{trackedChanges.length}</span>
              </button>
            </div>

            {visibleChanges.length > 0 && (
              <div className="inline-flex items-center gap-0.5 shrink-0">
                {onStepChange && (
                  <button
                    type="button"
                    onClick={() => onStepChange('prev')}
                    aria-label="Poprzednia zmiana (K)"
                    title="Poprzednia zmiana (K)"
                    className="p-0.5 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors"
                  >
                    <ChevronLeft className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                )}
                <span
                  data-testid="active-change-counter"
                  className="font-mono text-[11px] text-muted tabular-nums whitespace-nowrap px-0.5"
                >
                  {activeChangeIndex >= 0 ? `${activeChangeIndex + 1} / ${visibleChanges.length}` : `0 / ${visibleChanges.length}`}
                </span>
                {onStepChange && (
                  <button
                    type="button"
                    onClick={() => onStepChange('next')}
                    aria-label="Następna zmiana (J)"
                    title="Następna zmiana (J)"
                    className="p-0.5 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors"
                  >
                    <ChevronRight className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                )}
              </div>
            )}
          </div>

          {/* Collapsible Filter Drawer (Search + Author) */}
          {isFilterDrawerOpen && (
            <div
              data-testid="inspector-filter-drawer"
              className="shrink-0 px-3 py-2 bg-chrome/60 border-b border-rule space-y-1.5"
            >
              <div className="relative">
                <Search
                  className="w-3.5 h-3.5 text-muted pointer-events-none absolute left-2.5 top-1/2 -translate-y-1/2"
                  aria-hidden="true"
                />
                <input
                  ref={searchInputRef}
                  type="text"
                  value={search}
                  onChange={(e) => setSearch(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Escape') {
                      e.preventDefault();
                      e.stopPropagation();
                      setFilterDrawerOpen(false);
                    }
                  }}
                  placeholder="Szukaj w zmianach i komentarzach…"
                  aria-label="Szukaj w zmianach i komentarzach"
                  data-testid="review-search-input"
                  className="field w-full pl-8 pr-7 py-1 text-meta"
                />
                {search && (
                  <button
                    type="button"
                    onClick={() => setSearch('')}
                    aria-label="Wyczyść wyszukiwanie"
                    className="p-0.5 text-muted hover:text-ink rounded-ui absolute right-1.5 top-1/2 -translate-y-1/2"
                  >
                    <X className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                )}
              </div>

              <div className="flex items-center gap-1.5">
                <div ref={authorMenuRef} className="relative flex-1 min-w-0">
                  <button
                    type="button"
                    onClick={() => setAuthorMenuOpen((open) => !open)}
                    aria-label="Filtruj według autora"
                    aria-haspopup="menu"
                    aria-expanded={authorMenuOpen}
                    data-testid="review-author-filter"
                    className="field w-full px-2 py-1 text-meta flex items-center justify-between gap-1.5 text-left"
                  >
                    <span className="truncate">{author || 'Wszyscy autorzy'}</span>
                    <ChevronDown className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                  </button>
                  {authorMenuOpen && (
                    <div
                      role="menu"
                      aria-label="Wybierz autora"
                      className="absolute left-0 right-0 mt-1 z-30 bg-card border border-edge rounded-[12px] shadow-dialog py-1 max-h-48 overflow-y-auto"
                    >
                      <button
                        type="button"
                        role="menuitemradio"
                        aria-checked={author === ''}
                        onClick={() => {
                          setAuthor('');
                          setAuthorMenuOpen(false);
                        }}
                        className={`w-full px-2.5 py-1.5 text-left text-meta flex items-center justify-between gap-2 transition-colors ${
                          author === '' ? 'bg-selected text-ink font-medium' : 'text-ink hover:bg-surface'
                        }`}
                      >
                        <span className="truncate">Wszyscy autorzy</span>
                        {author === '' && <Check className="w-3.5 h-3.5 shrink-0 text-ink" aria-hidden="true" />}
                      </button>
                      {availableAuthors.map((name) => (
                        <button
                          key={name}
                          type="button"
                          role="menuitemradio"
                          aria-checked={author === name}
                          onClick={() => {
                            setAuthor(name);
                            setAuthorMenuOpen(false);
                          }}
                          className={`w-full px-2.5 py-1.5 text-left text-meta flex items-center justify-between gap-2 transition-colors ${
                            author === name ? 'bg-selected text-ink font-medium' : 'text-ink hover:bg-surface'
                          }`}
                        >
                          <span className="truncate">{name}</span>
                          {author === name && <Check className="w-3.5 h-3.5 shrink-0 text-ink" aria-hidden="true" />}
                        </button>
                      ))}
                    </div>
                  )}
                </div>

                {hasTextOrAuthorFilter && (
                  <button
                    type="button"
                    onClick={() => {
                      clearFilters();
                      setFilterDrawerOpen(false);
                    }}
                    className="px-2 py-1 text-meta text-muted hover:text-ink hover:bg-selected rounded-ui shrink-0 transition-colors"
                  >
                    Wyczyść
                  </button>
                )}
              </div>
            </div>
          )}

          {/* Screen-reader status for active change selection */}
          <div className="sr-only" aria-live="polite" aria-atomic="true">
            {activeChange
              ? `Wybrana zmiana ${activeChangeIndex + 1} z ${visibleChanges.length}: ${activeChange.locationLabel}, ${activeChange.author}.`
              : ''}
          </div>

          <div ref={scrollContainerRef} className="flex-1 overflow-y-auto px-2.5 py-2 space-y-2">
            {/* Pinned lostInternalMarks alert at TOP of Changes stream so export blockers are never buried */}
            {lostInternalMarks && lostInternalMarks.length > 0 && onSetCommentInternal && (
              <div
                id="lost-internal-marks"
                role="alert"
                className="p-3 bg-gap-soft border border-gap-strong rounded-ui space-y-2 text-label"
              >
                <p className="font-medium text-gap flex items-start gap-2">
                  <span className="trop-dot bg-gap-dot mt-1.5" aria-hidden="true" />
                  <span>{`Nie znaleziono w pliku komentarzy oznaczonych jako wewnętrzne (liczba: ${lostInternalMarks.length}). Eksport dla drugiej strony jest zablokowany, dopóki nie zdejmiesz starego oznaczenia i nie oznaczysz komentarza jeszcze raz.`}</span>
                </p>
                {lostInternalMarks.map((mark) => (
                  <div key={mark.stableId} className="flex items-center justify-between gap-3">
                    <span className="text-muted truncate">{`„${mark.preview || '(bez tekstu)'}”`}</span>
                    <button
                      type="button"
                      onClick={() => onSetCommentInternal(mark.stableId, false)}
                      className="text-ink font-medium hover:underline shrink-0"
                    >
                      Zdejmij oznaczenie
                    </button>
                  </div>
                ))}
              </div>
            )}

            {visibleChanges.length === 0 ? (
              hasTextOrAuthorFilter ? (
                <div className="px-4 py-8 text-center space-y-2">
                  <p className="text-ui font-medium text-heading">
                    Brak zmian pasujących do filtrów
                  </p>
                  <p className="text-label text-muted leading-relaxed">
                    Zmień szukaną frazę albo wybór autora, aby zobaczyć pozostałe zmiany.
                  </p>
                  <button
                    type="button"
                    onClick={clearFilters}
                    className="px-2.5 py-1 text-meta font-medium action-secondary transition-colors"
                  >
                    Wyczyść filtry
                  </button>
                </div>
              ) : scope === 'assistant' ? (
                <div
                  data-testid="review-handoff-card"
                  className="bg-paper border border-rule rounded-ui p-3 space-y-2.5 text-label"
                >
                  {/* Step 1: Zmiany Asystenta */}
                  <div className="space-y-1">
                    <div className="flex items-start gap-2">
                      <span className="font-mono text-meta text-muted shrink-0 leading-5" aria-hidden="true">
                        ✓
                      </span>
                      <div className="min-w-0 flex-1 space-y-1">
                        <p className="font-medium text-heading">
                          {trackedChanges.length > 0
                            ? 'Brak otwartych zmian Asystenta'
                            : 'Brak otwartych propozycji zmian'}
                        </p>
                        <p className="text-meta text-muted leading-relaxed">
                          {trackedChanges.length > 0
                            ? `Zmiany Asystenta rozstrzygnięte · zostało: ${polishCount(trackedChanges.length, 'zmiana innego autora', 'zmiany innych autorów', 'zmian innych autorów')}. Wybierz „Wszystkie”, aby zobaczyć zmiany pozostałych autorów.`
                            : 'Wszystkie zmiany zostały rozstrzygnięte.'}
                        </p>
                        {trackedChanges.length > 0 && (
                          <button
                            type="button"
                            onClick={() => setScope('all')}
                            className="inline-flex items-center px-2 py-0.5 text-meta font-medium action-secondary transition-colors"
                          >
                            {`Pokaż Wszystkie (${trackedChanges.length})`}
                          </button>
                        )}
                      </div>
                    </div>
                  </div>

                  {/* Step 2: Audyt przed wysłaniem */}
                  <div className="pt-2.5 border-t border-rule flex items-start justify-between gap-2">
                    <div className="min-w-0 space-y-0.5">
                      <p className="font-medium text-heading">Audyt przed wysłaniem</p>
                      <p className="text-meta text-muted tabular-nums">
                        {auditTotalCount === 0
                          ? 'Uwagi audytu: 0'
                          : auditPreSendCount > 0
                            ? `Uwagi audytu: ${auditTotalCount} (przed wysłaniem: ${auditPreSendCount})`
                            : `Uwagi audytu: ${auditTotalCount}`}
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() => {
                        setAuditFilter(auditPreSendCount > 0 ? 'pre_send' : 'all');
                        onChangeTab('audit');
                      }}
                      className="px-2.5 py-1 text-meta font-medium action-secondary transition-colors shrink-0"
                    >
                      Otwórz audyt
                    </button>
                  </div>

                  {/* Step 3: Eksport */}
                  <div className="pt-2.5 border-t border-rule space-y-1.5">
                    <p className="font-medium text-heading">Eksport</p>
                    {exportInfo && !exportInfo.ready ? (
                      <p className="text-meta text-muted">Sprawdzam warunki eksportu…</p>
                    ) : handoffExportNotices.length > 0 ? (
                      <ul className="space-y-0.5 text-meta text-muted">
                        {handoffExportNotices.map((item) => (
                          <li key={item}>· {item}</li>
                        ))}
                      </ul>
                    ) : (
                      <p className="text-meta text-muted">
                        Gotowe do wygenerowania pliku .klient.docx lub .final.docx.
                      </p>
                    )}
                    {onOpenExportModal && (
                      <button
                        type="button"
                        data-testid="handoff-export-btn"
                        aria-label="Otwórz okno eksportu"
                        onClick={onOpenExportModal}
                        className="px-2.5 py-1 text-meta font-medium action-secondary transition-colors"
                      >
                        Eksportuj dla klienta
                      </button>
                    )}
                  </div>
                </div>
              ) : scope === 'needs_attention' && visibleAttentionAuditFindings.length > 0 ? (
                <div className="px-4 py-5 text-center space-y-1">
                  <p className="text-label font-medium text-heading">
                    Brak otwartych propozycji zmian do sprawdzenia
                  </p>
                  <p className="text-meta text-muted leading-relaxed">
                    Poniżej pozostały nierozstrzygnięte uwagi audytu prawniczego.
                  </p>
                </div>
              ) : (
                <div className="px-4 py-10 text-center space-y-2">
                  <p className="text-ui font-medium text-heading">
                    {trackedChanges.length > 0 ? 'Brak otwartych zmian Asystenta' : 'Brak otwartych propozycji zmian'}
                  </p>
                  <p className="text-label text-muted leading-relaxed">
                    {trackedChanges.length > 0
                      ? 'Wybierz „Wszystkie”, aby zobaczyć zmiany pozostałych autorów.'
                      : 'Wszystkie zmiany zostały rozstrzygnięte albo nowa propozycja jeszcze nie wpłynęła.'}
                  </p>
                </div>
              )
            ) : (
              visibleChanges.map((change) => {
                const isSelected = activeChangeId === change.changeId;
                const isAssistant = change.author === 'Asystent';
                const placeholder = trackedChangePlaceholder(change);
                return (
                  <div
                    key={change.changeId}
                    data-change-id={change.changeId}
                    data-selected={isSelected ? 'true' : 'false'}
                    aria-current={isSelected ? 'true' : undefined}
                    onClick={(e) => {
                      if ((e.target as HTMLElement).closest('button, a, input, select, textarea')) return;
                      onJumpToAnchor(change.anchorId, change.changeId);
                    }}
                    className={`px-3 py-2.5 rounded-ui border transition-colors cursor-pointer ${
                      isSelected
                        ? 'bg-surface border-edge'
                        : 'bg-paper hover:bg-surface border-rule'
                    }`}
                  >
                    {/* Gdzie + Autor + Flag */}
                    <div className="flex items-start justify-between gap-2">
                      <button
                        type="button"
                        disabled={!change.anchorId}
                        onClick={() => onJumpToAnchor(change.anchorId, change.changeId)}
                        className="text-left group flex-1 min-w-0 rounded-ui"
                      >
                        <div className="flex items-center flex-wrap gap-x-1.5 gap-y-0.5 text-meta text-muted">
                          <span
                            className={`trop-dot ${isAssistant ? 'bg-check-dot' : 'bg-neutral-dot'}`}
                            aria-hidden="true"
                          />
                          <span className="font-medium text-heading group-enabled:group-hover:underline">
                            {change.locationLabel}
                          </span>
                          <span aria-hidden="true">·</span>
                          <span className={isAssistant ? 'text-check font-medium' : ''}>
                            {change.author}
                          </span>
                          {change.needsVerification && (
                            <>
                              <span aria-hidden="true">·</span>
                              <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-ui bg-check-soft text-check border border-check-strong/70 font-medium">
                                <AlertTriangle className="w-3 h-3 shrink-0" aria-hidden="true" />
                                do sprawdzenia
                              </span>
                            </>
                          )}
                        </div>
                      </button>
                      {change.anchorId && (
                        <button
                          type="button"
                          onClick={() => onJumpToAnchor(change.anchorId, change.changeId)}
                          aria-label={`Przejdź do kotwicy ${change.anchorId}`}
                          title="Przewiń dokument do tego miejsca"
                          className="p-1 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors shrink-0"
                        >
                          <ArrowUpRight className="w-3.5 h-3.5" aria-hidden="true" />
                        </button>
                      )}
                    </div>

                    {/* Co (Diff preview) */}
                    <div className="mt-1.5 space-y-1 text-label doc-prose leading-[1.5]">
                      {change.oldText && (
                        <p className={`text-danger px-2 py-0.5 rounded-ui line-through ${isSelected ? 'bg-danger-soft' : 'bg-danger-soft/75'}`}>
                          {change.oldText}
                        </p>
                      )}
                      {change.newText ? (
                        <p className={`text-confirm px-2 py-0.5 rounded-ui ${isSelected ? 'bg-confirm-soft' : 'bg-confirm-soft/75'}`}>
                          {change.kind === 'insert_paragraph' && (
                            <span className="font-sans text-meta font-medium text-confirm mr-1.5">
                              Nowy akapit:
                            </span>
                          )}
                          {change.newText}
                        </p>
                      ) : placeholder ? (
                        <p className="font-sans text-meta text-danger italic">
                          {placeholder}
                        </p>
                      ) : null}
                    </div>

                    {/* Dlaczego + podstawa prawna */}
                    {change.reason && (
                      <p className="mt-1.5 text-meta text-muted leading-relaxed">
                        <span className="font-medium text-ink">Dlaczego: </span>
                        {change.reason}
                      </p>
                    )}

                    {(change.legalBasis.length > 0 || change.detectedCitations.length > 0) && (
                      <p className="mt-1 text-meta text-check font-mono break-words leading-relaxed">
                        Podstawa:{' '}
                        {Array.from(
                          new Set([...change.legalBasis, ...change.detectedCitations])
                        ).join(' · ')}
                      </p>
                    )}

                    {change.verifications && change.verifications.length > 0 && (
                      <div className="mt-1 space-y-1">
                        {change.verifications.map((v, idx) => (
                          <p
                            key={`${change.changeId}_v_${idx}`}
                            className="text-meta text-muted leading-relaxed"
                          >
                            <span className="font-mono text-ink">{v.citation.text}:</span>{' '}
                            <span className="whitespace-break-spaces">{formatVerificationDisplay(v)}</span>
                          </p>
                        ))}
                      </div>
                    )}

                    {/* Przyjmij / Odrzuć — prominent with keyboard hints on active card; calmer but ALWAYS visible on inactive cards */}
                    {change.resolutionMessage ? (
                      <p className="mt-2 text-meta text-danger">{change.resolutionMessage}</p>
                    ) : isSelected ? (
                      <>
                        <div className="mt-2.5 flex items-center gap-1.5">
                          {isChangeActionAvailable(change, 'accept') && (
                            <button
                              type="button"
                              onClick={() => onAcceptChange(change.changeId)}
                              className="flex-1 inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 text-label font-medium text-confirm bg-confirm-soft hover:bg-confirm-strong border border-confirm-strong rounded-ui transition-colors"
                            >
                              <Check className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                              <span>Przyjmij</span>
                              <kbd className="ml-0.5 font-mono text-[10px] opacity-65">A</kbd>
                            </button>
                          )}
                          {isChangeActionAvailable(change, 'reject') && (
                            <button
                              type="button"
                              onClick={() => onRejectChange(change.changeId)}
                              className="flex-1 inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 text-label font-medium text-danger bg-card hover:bg-danger-soft border border-edge hover:border-danger-strong rounded-ui transition-colors"
                            >
                              <X className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                              <span>Odrzuć</span>
                              <kbd className="ml-0.5 font-mono text-[10px] opacity-65">R</kbd>
                            </button>
                          )}
                        </div>
                        {editorHasFocus && (
                          <p
                            data-testid="editor-focus-hint"
                            className="mt-1.5 text-[11px] leading-4 text-muted"
                          >
                            Kursor w dokumencie — kliknij panel lub naciśnij Esc, aby używać skrótów A / R
                          </p>
                        )}
                      </>
                    ) : (
                      <div className="mt-2 flex items-center gap-2 pt-0.5">
                        {isChangeActionAvailable(change, 'accept') && (
                          <button
                            type="button"
                            onClick={() => onAcceptChange(change.changeId)}
                            className="inline-flex items-center gap-1 px-2 py-0.5 text-meta font-medium text-confirm hover:bg-confirm-soft rounded-ui transition-colors"
                          >
                            <Check className="w-3 h-3 shrink-0" aria-hidden="true" />
                            <span>Przyjmij</span>
                          </button>
                        )}
                        {isChangeActionAvailable(change, 'reject') && (
                          <button
                            type="button"
                            onClick={() => onRejectChange(change.changeId)}
                            className="inline-flex items-center gap-1 px-2 py-0.5 text-meta font-medium text-danger hover:bg-danger-soft rounded-ui transition-colors"
                          >
                            <X className="w-3 h-3 shrink-0" aria-hidden="true" />
                            <span>Odrzuć</span>
                          </button>
                        )}
                      </div>
                    )}
                  </div>
                );
              })
            )}

            {/* Open Comments Summary inside Changes tab */}
            {comments.length > 0 && (
              <div data-testid="comments-section" className="pt-2 space-y-2">
                <div className="px-1 flex items-center justify-between gap-2">
                  <span className="text-meta font-medium text-heading flex items-center gap-1.5">
                    <MessageSquare className="w-3.5 h-3.5 text-muted" aria-hidden="true" />
                    <span>
                      {hasTextOrAuthorFilter || scope === 'needs_attention'
                        ? `Komentarze (${visibleComments.length} z ${comments.length})`
                        : `Komentarze (${polishCount(openComments.length, 'otwarty', 'otwarte', 'otwartych')})`}
                    </span>
                  </span>
                </div>
                {visibleComments.length === 0 ? (
                  <p className="text-meta text-muted px-1 py-1">
                    {hasTextOrAuthorFilter
                      ? 'Brak komentarzy pasujących do filtrów.'
                      : 'Brak otwartych komentarzy wymagających sprawdzenia.'}
                  </p>
                ) : (
                  <div className="space-y-2">
                    {visibleComments.map((comment) => (
                      <div
                        key={comment.id}
                        data-testid="inspector-comment-card"
                        data-comment-id={comment.id}
                        className="p-2.5 bg-card border border-rule rounded-ui text-label space-y-1.5"
                      >
                        <div className="flex items-center justify-between gap-2">
                          <button
                            type="button"
                            onClick={() => onJumpToAnchor(comment.anchorId)}
                            className="text-left font-medium text-ink hover:underline truncate"
                          >
                            {comment.author}
                          </button>
                          <span className="font-mono text-meta text-muted shrink-0">
                            {comment.anchorId}
                          </span>
                        </div>
                        <p className={`text-muted leading-relaxed ${comment.resolved ? 'line-through' : ''}`}>
                          {comment.body}
                        </p>
                        <div className="flex items-center justify-between pt-0.5 text-meta">
                          <span className={comment.needsVerification ? 'text-check font-medium' : 'text-muted'}>
                            {comment.replies.length > 0
                              ? `Odpowiedzi: ${comment.replies.length}`
                              : comment.needsVerification
                                ? 'Cytowanie: do sprawdzenia'
                                : 'Wątek otwarty'}
                          </span>
                          <button
                            type="button"
                            onClick={() => onResolveComment(comment.id, !comment.resolved)}
                            className="text-ink font-medium hover:underline"
                          >
                            {comment.resolved ? 'Wznów' : 'Rozwiąż'}
                          </button>
                        </div>
                        {comment.internal && (
                          <p className="text-meta text-check">Komentarz wewnętrzny: nie trafi do wersji dla drugiej strony.</p>
                        )}
                        {(onDeleteAssistantThread && comment.author === 'Asystent') || (onSetCommentInternal && ((lawyerAuthor && comment.author === lawyerAuthor) || Boolean(confirmedAuthorAliases?.includes(comment.author)))) ? (
                          <div className="flex items-center gap-3 text-meta">
                            {onDeleteAssistantThread && comment.author === 'Asystent' && (
                              <button type="button" onClick={() => onDeleteAssistantThread(comment)} className="text-danger font-medium hover:underline">
                                Usuń wątek
                              </button>
                            )}
                            {onSetCommentInternal && ((lawyerAuthor && comment.author === lawyerAuthor) || Boolean(confirmedAuthorAliases?.includes(comment.author))) && (
                              <button type="button" onClick={() => onSetCommentInternal(comment.stableId ?? comment.id, !comment.internal)} className="text-ink font-medium hover:underline">
                                {comment.internal ? 'Zdejmij oznaczenie „wewnętrzny”' : 'Oznacz jako wewnętrzny'}
                              </button>
                            )}
                          </div>
                        ) : null}
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}

            {/* Unhandled audit findings inside "Do sprawdzenia" scope */}
            {scope === 'needs_attention' && visibleAttentionAuditFindings.length > 0 && (
              <div data-testid="attention-audit-section" className="pt-2 space-y-2">
                <div className="px-1 flex items-center justify-between gap-2">
                  <span className="text-meta font-medium text-heading flex items-center gap-1.5">
                    <Scale className="w-3.5 h-3.5 text-muted" aria-hidden="true" />
                    <span>Uwagi audytu do sprawdzenia ({visibleAttentionAuditFindings.length})</span>
                  </span>
                  <button
                    type="button"
                    onClick={() => onChangeTab('audit')}
                    className="text-meta font-medium text-ink hover:underline shrink-0"
                  >
                    Otwórz audyt
                  </button>
                </div>
                <div className="space-y-1.5">
                  {visibleAttentionAuditFindings.map((finding) => {
                    const isGap = Boolean(finding.isAutoNumberedUnchecked) || finding.id.startsWith('def_undef_');
                    const isProblem = !isGap && finding.severity === 'error';
                    const dotClass = isGap ? 'bg-gap-dot' : isProblem ? 'bg-danger-dot' : 'bg-check-dot';
                    return (
                      <button
                        key={finding.id}
                        type="button"
                        data-attention-finding-id={finding.id}
                        onClick={() => onJumpToAnchor(finding.anchorId)}
                        className="w-full text-left p-2.5 bg-card hover:bg-selected border border-rule rounded-ui text-label space-y-1 transition-colors block"
                      >
                        <div className="flex items-center justify-between gap-2 text-meta">
                          <span className="inline-flex items-center gap-1.5 min-w-0">
                            <span className={`trop-dot ${dotClass}`} aria-hidden="true" />
                            <span className="font-mono text-muted truncate">{finding.locationLabel}</span>
                          </span>
                          <ArrowUpRight className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                        </div>
                        <p className="font-medium text-heading leading-snug">{finding.title}</p>
                        <p className="text-meta text-muted leading-relaxed line-clamp-2">{finding.description}</p>
                      </button>
                    );
                  })}
                </div>
              </div>
            )}
          </div>

          {/* Sticky bottom footer bar for Bulk Assistant Accept (rendered only when eligibleAssistantIds > 0) */}
          {eligibleAssistantIds.length > 0 && (
            <div
              data-testid="bulk-accept-footer"
              className="shrink-0 px-3 py-2 bg-bar border-t border-rule"
            >
              <button
                type="button"
                onClick={() => onAcceptAllAi(eligibleAssistantIds)}
                disabled={isAcceptingAllAi}
                title="Zmiany oznaczone jako „do sprawdzenia” rozstrzygnij osobno."
                className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-1.5 text-meta font-medium action-secondary transition-colors whitespace-nowrap"
              >
                <CheckCheck className="w-3.5 h-3.5 text-confirm shrink-0" aria-hidden="true" />
                <span>Przyjmij zmiany Asystenta ({eligibleAssistantIds.length})</span>
              </button>
              {assistantChanges.length > eligibleAssistantIds.length && (
                <p
                  data-testid="bulk-accept-caption"
                  className="mt-1 text-center text-[11px] leading-4 text-muted tabular-nums"
                >
                  {eligibleAssistantIds.length} z {assistantChanges.length} gotowych ·{' '}
                  {assistantChanges.length - eligibleAssistantIds.length} wymaga ręcznej decyzji
                </p>
              )}
            </div>
          )}
        </div>
      )}

      {/* TAB 2: AUDYT PRAWNICZY (Deterministyczny, zero AI) */}
      {activeTab === 'audit' && (
        <div role="tabpanel" className="flex-1 flex flex-col overflow-hidden">
          {/* Slim Row 2: All 5 category pills always visible (clean 2-row wrap, zero off-screen clipping) + inline options */}
          <div className="shrink-0 px-3 py-2 bg-bar border-b border-rule space-y-1.5">
            <div className="flex flex-wrap items-center gap-1">
              {[
                { key: 'all', label: 'Wszystkie', count: audit?.summary.total ?? 0 },
                { key: 'definitions', label: 'Definicje', count: audit?.summary.definitions ?? 0 },
                { key: 'cross_refs', label: 'Odesłania', count: audit?.summary.crossRefs ?? 0 },
                { key: 'citations', label: 'Cytowania', count: audit?.summary.citations ?? 0 },
                {
                  key: 'pre_send',
                  label: 'Przed wysłaniem',
                  count:
                    audit?.summary.preSend ??
                    allAuditFindings.filter((f) => f.category === 'pre_send').length,
                },
              ].map((tab) => (
                <button
                  key={tab.key}
                  type="button"
                  data-testid={`audit-filter-${tab.key}`}
                  onClick={() => setAuditFilter(tab.key as 'all' | AuditCheckType)}
                  className={`px-2 py-0.5 text-[11px] leading-4 font-medium rounded-full border transition-colors tabular-nums whitespace-nowrap ${
                    auditFilter === tab.key
                      ? 'bg-primary text-on-primary border-primary'
                      : 'bg-paper text-muted border-rule hover:bg-surface hover:text-ink'
                  }`}
                >
                  {tab.label} ({tab.count})
                </button>
              ))}
            </div>

            <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[11px] text-muted">
              <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={auditOnlyNeedsAttention}
                  onChange={(e) => setAuditOnlyNeedsAttention(e.target.checked)}
                  data-testid="audit-needs-attention-toggle"
                  className="w-3.5 h-3.5 rounded-ui accent-[var(--primary)] shrink-0"
                />
                <span>Tylko do sprawdzenia ({attentionAuditAll.length})</span>
              </label>

              <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={auditIncludeOrphanSpaces}
                  onChange={(e) => {
                    const next = e.target.checked;
                    setAuditIncludeOrphanSpaces(next);
                    onRunAudit({ includeOrphanSpaces: next });
                  }}
                  data-testid="audit-orphan-spaces-toggle"
                  className="w-3.5 h-3.5 rounded-ui accent-[var(--primary)] shrink-0"
                />
                <span>Sprawdzaj spójniki (twarde spacje)</span>
              </label>
            </div>
          </div>

          <div className="flex-1 overflow-y-auto px-2.5 py-2 space-y-2">
            {/* ADR-043 factual cross-reference coverage sentence */}
            {audit?.crossRefSummary &&
              (auditFilter === 'all' || auditFilter === 'cross_refs') && (
                <div className="px-3 py-2 bg-surface border border-rule rounded-ui text-meta text-ink leading-relaxed">
                  <span className="font-medium text-heading">Odesłania: </span>
                  <span>{audit.crossRefSummary.summarySentence}</span>
                </div>
              )}

            {visibleFindings.length === 0 ? (
              <div className="px-4 py-10 text-center space-y-2">
                <Scale className="w-6 h-6 text-confirm mx-auto" aria-hidden="true" />
                <p className="text-ui font-medium text-heading">Brak wykrytych uwag</p>
                <p className="text-label text-muted">
                  W wybranej kategorii nie znaleziono niespójności w aktualnej rewizji dokumentu.
                </p>
              </div>
            ) : (
              visibleFindings.map((finding) => {
                // Trop status mapping: audit problem -> unc, gap/missing -> gap, check -> chk, neutral -> cli
                const isGap = Boolean(finding.isAutoNumberedUnchecked) || finding.id.startsWith('def_undef_');
                const isProblem = !isGap && finding.severity === 'error';
                const isCheck = !isGap && !isProblem && finding.severity === 'warning';

                const severityLabel = finding.isAutoNumberedUnchecked
                  ? 'Niesprawdzone · numeracja automatyczna'
                  : finding.severity === 'error'
                    ? 'Błąd'
                    : finding.severity === 'warning'
                      ? 'Ostrzeżenie'
                      : 'Informacja';

                const severityClass = isGap
                  ? 'text-gap'
                  : isProblem
                    ? 'text-danger'
                    : isCheck
                      ? 'text-check'
                      : 'text-neutral';

                const dotClass = isGap
                  ? 'bg-gap-dot'
                  : isProblem
                    ? 'bg-danger-dot'
                    : isCheck
                      ? 'bg-check-dot'
                      : 'bg-neutral-dot';

                return (
                  <button
                    key={finding.id}
                    type="button"
                    data-audit-finding-id={finding.id}
                    data-audit-category={finding.category}
                    onClick={() => onJumpToAnchor(finding.anchorId)}
                    className="w-full text-left px-3 py-2.5 border border-rule rounded-ui bg-paper hover:bg-surface transition-colors block"
                  >
                    <div className="flex items-center justify-between gap-2 text-meta">
                      <div className="flex items-center gap-1.5 min-w-0">
                        <span className={`trop-dot ${dotClass}`} aria-hidden="true" />
                        <span className={`font-medium shrink-0 ${severityClass}`}>
                          {severityLabel}
                        </span>
                        <span className="text-control" aria-hidden="true">
                          ·
                        </span>
                        <span className="font-mono text-muted truncate">
                          {finding.locationLabel}
                        </span>
                      </div>
                      <ArrowUpRight className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                    </div>

                    <p className="mt-1 text-label font-medium text-heading leading-snug">
                      {finding.title}
                    </p>
                    <p className="mt-0.5 text-meta text-muted leading-relaxed whitespace-break-spaces">
                      {finding.description}
                    </p>
                    {finding.why && (
                      <p className="mt-1 text-meta text-muted leading-relaxed">
                        <span className="font-medium text-ink">Dlaczego: </span>
                        {finding.why}
                      </p>
                    )}
                    {finding.excerpt && (
                      <p className="mt-1 text-meta text-muted doc-prose italic line-clamp-2">
                        {finding.excerpt}
                      </p>
                    )}
                    {finding.verification && finding.verification.checks.length > 0 && (
                      <p className="mt-1 font-mono text-meta text-muted">
                        {finding.verification.checks.map(formatCheckBadge).join(' · ')}
                      </p>
                    )}
                    {!finding.verification && finding.needsVerification && (
                      <p className="mt-1 inline-flex items-center gap-1.5 text-meta text-gap font-medium">
                        <span className="trop-dot bg-gap-dot" aria-hidden="true" />
                        <span>do sprawdzenia: nic nie sprawdzono</span>
                      </p>
                    )}
                  </button>
                );
              })
            )}
          </div>
        </div>
      )}
    </aside>
  );
}

export const InspectorPanel = memo(InspectorPanelImpl);
