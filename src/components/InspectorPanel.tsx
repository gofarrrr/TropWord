import { useEffect, useMemo, useRef, useState } from 'react';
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
  RefreshCw,
  Scale,
  Search,
  X,
} from 'lucide-react';
import {
  isChangeActionAvailable,
  type AuditCheckType,
  type CommentThread,
  type LegalAuditOptions,
  type LegalAuditReport,
  type TrackedChangeSummary,
  type VerificationCheck,
} from '../core/types';
import { formatVerificationDisplay, trackedChangePlaceholder } from '../core/legal-audit';
import { polishCount } from '../core/polish';
import {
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
}

export function InspectorPanel({
  trackedChanges,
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
}: InspectorPanelProps) {
  const [uncontrolledScope, setUncontrolledScope] = useState<ReviewScope>('assistant');
  const [uncontrolledAuthor, setUncontrolledAuthor] = useState<string>('');
  const [uncontrolledSearch, setUncontrolledSearch] = useState<string>('');
  const [uncontrolledAutoAdvance, setUncontrolledAutoAdvance] = useState<boolean>(true);
  const [auditFilter, setAuditFilter] = useState<'all' | AuditCheckType>('all');
  const [auditOnlyNeedsAttention, setAuditOnlyNeedsAttention] = useState<boolean>(false);
  const [auditIncludeOrphanSpaces, setAuditIncludeOrphanSpaces] = useState<boolean>(false);
  const [authorMenuOpen, setAuthorMenuOpen] = useState<boolean>(false);

  const scrollContainerRef = useRef<HTMLDivElement>(null);
  const authorMenuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!authorMenuOpen) return;
    const onPointerDown = (event: PointerEvent) => {
      if (authorMenuRef.current && !authorMenuRef.current.contains(event.target as Node)) {
        setAuthorMenuOpen(false);
      }
    };
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.stopPropagation();
        setAuthorMenuOpen(false);
      }
    };
    document.addEventListener('pointerdown', onPointerDown);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [authorMenuOpen]);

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
  }, [activeChangeId, activeTab]);

  const visibleFindings = useMemo(() => {
    const byCategory = allAuditFindings.filter((f) =>
      auditFilter === 'all' ? true : f.category === auditFilter,
    );
    return filterAuditFindings(byCategory, {
      onlyNeedsAttention: auditOnlyNeedsAttention,
      query: search,
    });
  }, [allAuditFindings, auditFilter, auditOnlyNeedsAttention, search]);

  return (
    <aside
      aria-label="Panel zmian i audytu prawniczego"
      className="w-full lg:w-[324px] xl:w-[340px] 2xl:w-[380px] shrink-0 bg-paper border-t lg:border-t-0 lg:border-l border-rule flex flex-col overflow-hidden"
    >
      {/* 2-Tab Navigation Header (Trop underline tab bar) + shortcuts help button */}
      <div className="shrink-0 bg-paper border-b border-rule px-4 flex items-center justify-between gap-2">
        <div
          role="tablist"
          aria-label="Zakładki inspektora"
          className="flex items-center gap-4 min-w-0"
        >
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'changes'}
            onClick={() => onChangeTab('changes')}
            className={`py-2.5 -mb-px text-ui font-medium border-b-2 transition-colors whitespace-nowrap shrink-0 flex items-center gap-1.5 ${
              activeTab === 'changes'
                ? 'border-ink text-heading'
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
            onClick={() => onChangeTab('audit')}
            className={`py-2.5 -mb-px text-ui font-medium border-b-2 transition-colors whitespace-nowrap shrink-0 flex items-center gap-1.5 ${
              activeTab === 'audit'
                ? 'border-ink text-heading'
                : 'border-transparent text-muted hover:text-ink'
            }`}
          >
            <span>Audyt prawniczy</span>
            <span className="font-mono text-meta text-muted tabular-nums">
              ({audit?.summary.total ?? 0})
            </span>
          </button>
        </div>

        {onOpenShortcutsHelp && (
          <button
            type="button"
            onClick={onOpenShortcutsHelp}
            aria-label="Skróty klawiaturowe (?)"
            title="Skróty klawiaturowe (?)"
            data-testid="shortcuts-help-trigger"
            className="inline-flex items-center gap-1 px-1.5 py-1 text-meta font-mono text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors shrink-0"
          >
            <Keyboard className="w-3.5 h-3.5" aria-hidden="true" />
            <span>?</span>
          </button>
        )}
      </div>

      {/* TAB 1: ZMIANY (Karty Co / Gdzie / Dlaczego) */}
      {activeTab === 'changes' && (
        <div role="tabpanel" className="flex-1 flex flex-col overflow-hidden">
          {/* Sub-header controls */}
          <div className="shrink-0 px-4 py-2.5 bg-paper border-b border-rule space-y-2">
            {/* Scope segmented control: Asystent / Do sprawdzenia / Wszystkie */}
            <div
              role="group"
              aria-label="Zakres przeglądu"
              className="flex flex-wrap items-center gap-0.5 p-0.5 bg-surface border border-rule rounded-ui"
            >
              <button
                type="button"
                aria-pressed={scope === 'assistant'}
                onClick={() => setScope('assistant')}
                className={`px-1.5 py-1 text-meta font-medium rounded-ui transition-colors whitespace-nowrap inline-flex items-center gap-1 ${
                  scope === 'assistant'
                    ? 'bg-selected text-ink'
                    : 'text-muted hover:text-ink hover:bg-selected/60'
                }`}
              >
                {assistantChanges.length > 0 && (
                  <span className="trop-dot bg-check-dot" aria-hidden="true" />
                )}
                <span>Asystent ({assistantChanges.length})</span>
              </button>
              <button
                type="button"
                aria-pressed={scope === 'needs_attention'}
                onClick={() => setScope('needs_attention')}
                data-testid="filter-needs-attention"
                className={`px-1.5 py-1 text-meta font-medium rounded-ui transition-colors whitespace-nowrap inline-flex items-center gap-1 ${
                  scope === 'needs_attention'
                    ? 'bg-selected text-ink'
                    : 'text-muted hover:text-ink hover:bg-selected/60'
                }`}
              >
                <span>Do sprawdzenia ({attentionTotalCount})</span>
              </button>
              <button
                type="button"
                aria-pressed={scope === 'all'}
                onClick={() => setScope('all')}
                className={`px-1.5 py-1 text-meta font-medium rounded-ui transition-colors whitespace-nowrap ${
                  scope === 'all'
                    ? 'bg-selected text-ink'
                    : 'text-muted hover:text-ink hover:bg-selected/60'
                }`}
              >
                Wszystkie ({trackedChanges.length})
              </button>
            </div>

            {/* Text search across changes and comments */}
            <div className="relative">
              <Search
                className="w-3.5 h-3.5 text-muted pointer-events-none absolute left-2.5 top-1/2 -translate-y-1/2"
                aria-hidden="true"
              />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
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

            {/* Author filter + bulk assistant accept */}
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div ref={authorMenuRef} className="relative flex-1 min-w-[130px]">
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
                    className="absolute left-0 right-0 mt-1 z-30 bg-card border border-edge rounded-ui shadow-dialog py-1 max-h-48 overflow-y-auto"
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

              <button
                type="button"
                onClick={() => onAcceptAllAi(eligibleAssistantIds)}
                disabled={isAcceptingAllAi || eligibleAssistantIds.length === 0}
                title="Zmiany oznaczone jako „do sprawdzenia” rozstrzygnij osobno."
                className="inline-flex items-center gap-1 px-2.5 py-1 text-meta font-medium action-secondary transition-colors whitespace-nowrap shrink-0"
              >
                <CheckCheck className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Przyjmij zmiany Asystenta ({eligibleAssistantIds.length})</span>
              </button>
            </div>

            {/* Auto-advance option + active position / step buttons */}
            <div className="flex items-center justify-between gap-2 pt-0.5">
              <label className="inline-flex items-center gap-1.5 text-meta text-muted cursor-pointer select-none min-w-0">
                <input
                  type="checkbox"
                  checked={autoAdvance}
                  onChange={(e) => setAutoAdvance(e.target.checked)}
                  data-testid="auto-advance-toggle"
                  className="w-3.5 h-3.5 rounded-sm accent-[var(--primary)] shrink-0"
                />
                <span className="truncate">Po decyzji przejdź do następnej</span>
              </label>

              {visibleChanges.length > 0 && (
                <div className="inline-flex items-center gap-1 shrink-0">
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
                    className="font-mono text-meta text-muted tabular-nums whitespace-nowrap"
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
          </div>

          {/* Screen-reader status for active change selection */}
          <div className="sr-only" aria-live="polite" aria-atomic="true">
            {activeChange
              ? `Wybrana zmiana ${activeChangeIndex + 1} z ${visibleChanges.length}: ${activeChange.locationLabel}, ${activeChange.author}.`
              : ''}
          </div>

          <div ref={scrollContainerRef} className="flex-1 overflow-y-auto divide-y divide-rule">
            {visibleChanges.length === 0 ? (
              hasTextOrAuthorFilter ? (
                <div className="px-5 py-8 text-center space-y-2">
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
              ) : scope === 'needs_attention' && visibleAttentionAuditFindings.length > 0 ? (
                <div className="px-5 py-6 text-center space-y-1.5">
                  <p className="text-ui font-medium text-heading">
                    Brak otwartych propozycji zmian do sprawdzenia
                  </p>
                  <p className="text-label text-muted leading-relaxed">
                    Poniżej pozostały nierozstrzygnięte uwagi audytu prawniczego.
                  </p>
                </div>
              ) : (
                <div className="px-5 py-10 text-center space-y-2">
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
                    className={`px-4 py-3.5 border-l-2 transition-colors ${
                      isSelected
                        ? isAssistant
                          ? 'border-l-check-dot bg-selected'
                          : 'border-l-ink bg-selected'
                        : isAssistant
                          ? 'border-l-check-dot bg-paper hover:bg-surface'
                          : 'border-l-transparent bg-paper hover:bg-surface'
                    }`}
                  >
                    {/* Gdzie + Autor + Flag (Trop status dot + unboxed metadata) */}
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
                          <span className="font-medium text-ink group-enabled:group-hover:underline">
                            {change.locationLabel}
                          </span>
                          <span aria-hidden="true">·</span>
                          <span className={isAssistant ? 'text-check font-medium' : ''}>
                            {change.author}
                          </span>
                          {change.needsVerification && (
                            <>
                              <span aria-hidden="true">·</span>
                              <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-ui bg-check-soft text-check font-medium">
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
                    <div className="mt-2 space-y-1 text-label doc-prose leading-relaxed">
                      {change.oldText && (
                        <p className="text-danger bg-danger-soft px-2 py-1 rounded-ui line-through">
                          {change.oldText}
                        </p>
                      )}
                      {change.newText ? (
                        <p className="text-confirm bg-confirm-soft px-2 py-1 rounded-ui">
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
                      <p className="mt-2 text-label text-muted leading-relaxed">
                        <span className="font-medium text-ink">Dlaczego: </span>
                        {change.reason}
                      </p>
                    )}

                    {(change.legalBasis.length > 0 || change.detectedCitations.length > 0) && (
                      <p className="mt-1.5 text-meta text-check font-mono break-words leading-relaxed">
                        Podstawa:{' '}
                        {Array.from(
                          new Set([...change.legalBasis, ...change.detectedCitations])
                        ).join(' · ')}
                      </p>
                    )}

                    {change.verifications && change.verifications.length > 0 && (
                      <div className="mt-1.5 space-y-1">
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

                    {/* Przyjmij / Odrzuć */}
                    {change.resolutionMessage ? (
                      <p className="mt-3 text-label text-danger">{change.resolutionMessage}</p>
                    ) : (
                      <div className="mt-3 flex items-center gap-2">
                        {isChangeActionAvailable(change, 'accept') && (
                          <button
                            type="button"
                            onClick={() => onAcceptChange(change.changeId)}
                            className="flex-1 inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 text-label font-medium text-confirm bg-confirm-soft hover:bg-confirm-strong border border-confirm-strong rounded-ui transition-colors"
                          >
                            <Check className="w-3.5 h-3.5" aria-hidden="true" />
                            <span>Przyjmij</span>
                          </button>
                        )}
                        {isChangeActionAvailable(change, 'reject') && (
                          <button
                            type="button"
                            onClick={() => onRejectChange(change.changeId)}
                            className="flex-1 inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 text-label font-medium text-danger bg-paper hover:bg-danger-soft border border-edge hover:border-danger-strong rounded-ui transition-colors"
                          >
                            <X className="w-3.5 h-3.5" aria-hidden="true" />
                            <span>Odrzuć</span>
                          </button>
                        )}
                      </div>
                    )}
                  </div>
                );
              })
            )}

            {lostInternalMarks && lostInternalMarks.length > 0 && onSetCommentInternal && (
              <div id="lost-internal-marks" role="alert" className="px-4 py-3.5 bg-gap-soft border-b border-gap-strong space-y-2 text-label">
                <p className="font-medium text-gap flex items-start gap-2">
                  <span className="trop-dot bg-gap-dot mt-1.5" aria-hidden="true" />
                  <span>{`Nie znaleziono w pliku komentarzy oznaczonych jako wewnętrzne (liczba: ${lostInternalMarks.length}). Eksport dla drugiej strony jest zablokowany, dopóki nie zdejmiesz starego oznaczenia i nie oznaczysz komentarza jeszcze raz.`}</span>
                </p>
                {lostInternalMarks.map((mark) => (
                  <div key={mark.stableId} className="flex items-center justify-between gap-3">
                    <span className="text-muted truncate">{`„${mark.preview || '(bez tekstu)'}”`}</span>
                    <button type="button" onClick={() => onSetCommentInternal(mark.stableId, false)} className="text-ink font-medium hover:underline shrink-0">Zdejmij oznaczenie</button>
                  </div>
                ))}
              </div>
            )}

            {/* Open Comments Summary inside Changes tab */}
            {comments.length > 0 && (
              <div data-testid="comments-section" className="px-4 py-3.5 bg-surface">
                <div className="flex items-center justify-between mb-2.5 gap-2">
                  <span className="text-label font-medium text-heading flex items-center gap-1.5">
                    <MessageSquare className="w-3.5 h-3.5 text-muted" aria-hidden="true" />
                    <span>
                      {hasTextOrAuthorFilter || scope === 'needs_attention'
                        ? `Komentarze (${visibleComments.length} z ${comments.length})`
                        : `Komentarze (${polishCount(openComments.length, 'otwarty', 'otwarte', 'otwartych')})`}
                    </span>
                  </span>
                </div>
                {visibleComments.length === 0 ? (
                  <p className="text-meta text-muted py-2">
                    {hasTextOrAuthorFilter
                      ? 'Brak komentarzy pasujących do filtrów.'
                      : 'Brak otwartych komentarzy wymagających sprawdzenia.'}
                  </p>
                ) : (
                  <div className="space-y-2.5">
                    {visibleComments.map((comment) => (
                      <div
                        key={comment.id}
                        data-testid="inspector-comment-card"
                        data-comment-id={comment.id}
                        className="p-3 bg-card border border-rule rounded-ui text-label space-y-1.5"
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
                        <div className="flex items-center justify-between pt-1 text-meta">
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
              <div data-testid="attention-audit-section" className="px-4 py-3.5 bg-surface">
                <div className="flex items-center justify-between gap-2 mb-2.5">
                  <span className="text-label font-medium text-heading flex items-center gap-1.5">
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
                <div className="space-y-2">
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
                        className="w-full text-left p-3 bg-card hover:bg-selected border border-rule rounded-ui text-label space-y-1 transition-colors block"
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
        </div>
      )}

      {/* TAB 2: AUDYT PRAWNICZY (Deterministyczny, zero AI) */}
      {activeTab === 'audit' && (
        <div role="tabpanel" className="flex-1 flex flex-col overflow-hidden">
          <div className="shrink-0 px-4 py-3 bg-paper border-b border-rule space-y-2.5">
            <div className="flex items-center justify-between gap-2">
              <div className="text-label text-muted">
                <span className="font-medium text-ink">Kontrole lokalne</span>
                <span className="mx-1.5 text-control" aria-hidden="true">
                  ·
                </span>
                <span>deterministyczne</span>
              </div>
              <button
                type="button"
                onClick={() => onRunAudit({ includeOrphanSpaces: auditIncludeOrphanSpaces })}
                disabled={isAuditing}
                className="inline-flex items-center gap-1.5 px-2.5 py-1 text-label font-medium action-secondary transition-colors whitespace-nowrap shrink-0"
              >
                <RefreshCw
                  className={`w-3.5 h-3.5 ${isAuditing ? 'animate-spin' : ''}`}
                  aria-hidden="true"
                />
                <span>Uruchom audyt</span>
              </button>
            </div>

            {/* Category filter chips (Wszystkie full width + 2x2 grid — zero overlap even with 2-3 digit counts) */}
            <div className="grid grid-cols-2 gap-1 p-1 bg-surface border border-rule rounded-ui">
              {[
                { key: 'all', label: 'Wszystkie', count: audit?.summary.total ?? 0, span: true },
                { key: 'definitions', label: 'Definicje', count: audit?.summary.definitions ?? 0, span: false },
                { key: 'cross_refs', label: 'Odesłania', count: audit?.summary.crossRefs ?? 0, span: false },
                { key: 'citations', label: 'Cytowania', count: audit?.summary.citations ?? 0, span: false },
                {
                  key: 'pre_send',
                  label: 'Przed wysłaniem',
                  count:
                    audit?.summary.preSend ??
                    allAuditFindings.filter((f) => f.category === 'pre_send').length,
                  span: false,
                },
              ].map((tab) => (
                <button
                  key={tab.key}
                  type="button"
                  data-testid={`audit-filter-${tab.key}`}
                  onClick={() => setAuditFilter(tab.key as 'all' | AuditCheckType)}
                  className={`px-2 py-1 text-meta font-medium rounded-ui transition-colors text-center tabular-nums whitespace-nowrap ${
                    tab.span ? 'col-span-2' : ''
                  } ${
                    auditFilter === tab.key
                      ? 'bg-selected text-ink'
                      : 'text-muted hover:text-ink hover:bg-selected/60'
                  }`}
                >
                  {tab.label} ({tab.count})
                </button>
              ))}
            </div>

            {/* Audit toggles: attention-only + opt-in orphan NBSP check */}
            <div className="flex flex-col gap-1.5">
              <label className="inline-flex items-center gap-1.5 text-meta text-muted cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={auditOnlyNeedsAttention}
                  onChange={(e) => setAuditOnlyNeedsAttention(e.target.checked)}
                  data-testid="audit-needs-attention-toggle"
                  className="w-3.5 h-3.5 rounded-sm accent-[var(--primary)] shrink-0"
                />
                <span>Tylko do sprawdzenia ({attentionAuditAll.length})</span>
              </label>

              <label className="inline-flex items-center gap-1.5 text-meta text-muted cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={auditIncludeOrphanSpaces}
                  onChange={(e) => {
                    const next = e.target.checked;
                    setAuditIncludeOrphanSpaces(next);
                    onRunAudit({ includeOrphanSpaces: next });
                  }}
                  data-testid="audit-orphan-spaces-toggle"
                  className="w-3.5 h-3.5 rounded-sm accent-[var(--primary)] shrink-0"
                />
                <span>Sprawdzaj spójniki (twarde spacje)</span>
              </label>
            </div>
          </div>

          <div className="flex-1 overflow-y-auto divide-y divide-rule">
            {/* ADR-043 factual cross-reference coverage sentence */}
            {audit?.crossRefSummary &&
              (auditFilter === 'all' || auditFilter === 'cross_refs') && (
                <div className="px-4 py-2.5 bg-surface border-b border-rule text-meta text-ink leading-relaxed">
                  <span className="font-medium text-heading">Odesłania: </span>
                  <span>{audit.crossRefSummary.summarySentence}</span>
                </div>
              )}

            {visibleFindings.length === 0 ? (
              <div className="px-5 py-10 text-center space-y-2">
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

                const accentBorder = isGap
                  ? 'border-l-gap-dot'
                  : isProblem
                    ? 'border-l-danger-dot'
                    : isCheck
                      ? 'border-l-check-dot'
                      : 'border-l-transparent';

                return (
                  <button
                    key={finding.id}
                    type="button"
                    data-audit-finding-id={finding.id}
                    data-audit-category={finding.category}
                    onClick={() => onJumpToAnchor(finding.anchorId)}
                    className={`w-full text-left px-4 py-3.5 border-l-2 ${accentBorder} bg-paper hover:bg-surface transition-colors block`}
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
                    <p className="mt-1 text-label text-muted leading-relaxed whitespace-break-spaces">
                      {finding.description}
                    </p>
                    {finding.why && (
                      <p className="mt-1 text-meta text-muted leading-relaxed">
                        <span className="font-medium text-ink">Dlaczego: </span>
                        {finding.why}
                      </p>
                    )}
                    {finding.excerpt && (
                      <p className="mt-1.5 text-meta text-muted doc-prose italic line-clamp-2">
                        {finding.excerpt}
                      </p>
                    )}
                    {finding.verification && finding.verification.checks.length > 0 && (
                      <p className="mt-1.5 font-mono text-meta text-muted">
                        {finding.verification.checks.map(formatCheckBadge).join(' · ')}
                      </p>
                    )}
                    {!finding.verification && finding.needsVerification && (
                      <p className="mt-1.5 inline-flex items-center gap-1.5 text-meta text-gap font-medium">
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
