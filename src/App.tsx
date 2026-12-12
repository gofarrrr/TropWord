import { lazy, startTransition, Suspense, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { AlertCircle, ArrowLeft, CheckCircle2, Download, Eye, X } from 'lucide-react';
import type {
  CompareWorkspaceResult,
  DocumentModel,
  CommentThread,
  DocumentSnapshot,
  ExportMode,
  ExportOptions,
  ExportPdfOptions,
  ExternalChangeNotice,
  LegalAuditReport,
  ParagraphStyle,
  RedlineFileSummary,
  RedlinePreviewData,
  SessionLogEntry,
  WorkMode,
  WorkspaceFileSummary,
} from './core/types';
import { hubClient, SESSION_LOST_MESSAGE, type HubConnectionState, type StateStamp } from './api/hub-client';
import { createDocStateGate, type DocStateGate } from './api/doc-state-gate';
import type { FolioDocumentViewHandle } from './components/FolioDocumentView';
import type { RedlinePreviewHandle } from './components/RedlinePreviewView';

// R3: the folio window is loaded lazily and the sheet bundle does not carry it. R5: folio is the default window (the hub says so in the boot reply); LEXDOCX_UI=sheet shows the old one.
/** R3g: input refused in the old document while a switch was in progress (it is in no document). */
export const SWITCH_DROPPED_MESSAGE = (count: number) =>
  `Nie przyjęto znaków wpisanych podczas przełączania dokumentu (liczba odrzuconych naciśnięć klawiszy, wpisanych tekstów, wklejeń lub upuszczeń: ${count}). Tych znaków nie ma w żadnym dokumencie; jeśli były potrzebne, otwórz poprzedni dokument i wpisz je ponownie.`;

/** R3h item 2: an action that reads the hub's copy, refused because the window's edits are not in the hub yet. */
export const FLUSH_REFUSED_MESSAGE = (action: string) =>
  `${action}: poprawki z okna nie są jeszcze zapisane w Hubie (zapis nie powiódł się albo okno pokazuje konflikt), więc wynik by ich nie zawierał. Poczekaj na „Poprawki zapisane w Hubie” i spróbuj ponownie.`;

/** R3h item 5: input on the connecting screen (before the window listens). */
export const CONNECTING_DROPPED_MESSAGE = (count: number) =>
  `Nie przyjęto znaków wpisanych podczas łączenia z Hubem (liczba odrzuconych naciśnięć klawiszy, wpisanych tekstów, wklejeń lub upuszczeń: ${count}). Wpisz je ponownie w dokumencie.`;

/** R3h item 4: the document the window last showed (this tab only); a reload reopens it. */
const WINDOW_DOC_KEY = 'lexdocx.window.docId';
const readWindowDoc = () => {
  try {
    return window.sessionStorage.getItem(WINDOW_DOC_KEY);
  } catch {
    return null;
  }
};

/** R3f item B: the folio window could not save its pending edits; the document is not left. */
export const LEAVE_REFUSED_MESSAGE = 'Nie opuszczono dokumentu: poprawek z okna nie udało się zapisać w Hubie (Hub nie potwierdził zapisu albo okno pokazuje konflikt). Zostajesz w tym dokumencie, żeby poprawki nie zniknęły; pobierz swoją wersję albo spróbuj ponownie.';

const FolioDocumentView = lazy(() => import('./components/FolioDocumentView').then((m) => ({ default: m.FolioDocumentView })));
const RedlinePreviewView = lazy(() => import('./components/RedlinePreviewView').then((m) => ({ default: m.RedlinePreviewView })));
import { TopBar, type FolioSyncBannerState } from './components/TopBar';
import { collapseCompanionParagraphMarks } from './components/review-flow';
const DocumentSheet = lazy(() => import('./components/DocumentSheet').then((m) => ({ default: m.DocumentSheet })));
import { InspectorPanel } from './components/InspectorPanel';
import { RedlinePreviewPanel } from './components/RedlinePreviewPanel';
const ExportClientModal = lazy(() => import('./components/ExportClientModal').then((m) => ({ default: m.ExportClientModal })));
const McpConnectModal = lazy(() => import('./components/McpConnectModal').then((m) => ({ default: m.McpConnectModal })));
import { DocumentPickerModal } from './components/DocumentPickerModal';
const NewDocumentModal = lazy(() => import('./components/NewDocumentModal').then((m) => ({ default: m.NewDocumentModal })));
import type { DiskCompareContext, OpenChangesChoice } from './components/CompareVersionsModal';
const CompareVersionsModal = lazy(() => import('./components/CompareVersionsModal').then((m) => ({ default: m.CompareVersionsModal })));
import { ShortcutsHelpModal } from './components/ShortcutsHelpModal';
import type { CommandPaletteItem } from './components/CommandPaletteModal';
const CommandPaletteModal = lazy(() => import('./components/CommandPaletteModal').then((m) => ({ default: m.CommandPaletteModal })));
import { isEditableTarget } from './components/review-flow';
import { useReviewFlow } from './components/useReviewFlow';
import { useStableHandler } from './components/useStableHandler';
import { isDarkThemeActive, toggleThemePreference } from './theme';

const INSPECTOR_WIDTH_KEY = 'tropword:inspector-width';
const INSPECTOR_WIDTH_DEFAULT = 344;
const INSPECTOR_WIDTH_MIN = 320;
const INSPECTOR_WIDTH_MAX = 560;
const INSPECTOR_WIDTH_STEP = 16;

function clampInspectorWidth(value: number): number {
  const rounded = Math.round(value);
  if (!Number.isFinite(rounded)) return INSPECTOR_WIDTH_DEFAULT;
  return Math.min(INSPECTOR_WIDTH_MAX, Math.max(INSPECTOR_WIDTH_MIN, rounded));
}

function readInspectorWidth(): number {
  if (typeof window === 'undefined') return INSPECTOR_WIDTH_DEFAULT;
  try {
    const raw = window.localStorage.getItem(INSPECTOR_WIDTH_KEY);
    if (!raw) return INSPECTOR_WIDTH_DEFAULT;
    const parsed = Number(raw);
    return Number.isFinite(parsed) ? clampInspectorWidth(parsed) : INSPECTOR_WIDTH_DEFAULT;
  } catch {
    return INSPECTOR_WIDTH_DEFAULT;
  }
}

function saveInspectorWidth(width: number): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(INSPECTOR_WIDTH_KEY, String(width));
  } catch {
    // Ignore storage errors in private/restricted contexts.
  }
}

interface NoticeBanner {
  id: number;
  kind: 'info' | 'error';
  message: string;
}

export default function App() {
  const [loading, setLoading] = useState(true);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [wsConnected, setWsConnected] = useState(false);
  const [connectionState, setConnectionState] = useState<HubConnectionState>('reconnecting');
  const [ui, setUi] = useState<'sheet' | 'folio'>('sheet');
  const folioRef = useRef<FolioDocumentViewHandle>(null);
  const redlinePreviewRef = useRef<RedlinePreviewHandle>(null);
  const redlineSeq = useRef(0);
  const [redlineFiles, setRedlineFiles] = useState<RedlineFileSummary[]>([]);
  const [redlinePreview, setRedlinePreview] = useState<RedlinePreviewData | null>(null);
  const [redlineActiveChangeId, setRedlineActiveChangeId] = useState<string | null>(null);
  const [isOpeningRedline, setIsOpeningRedline] = useState(false);
  /** R3g: every committed switch gets a number; only the newest one may change the document shown. */
  const switchSeq = useRef(0);
  const [switchDropped, setSwitchDropped] = useState(0);
  /** R3h item 5: input before the window's choke point listens (connecting screen, editor chunk loading). */
  const [inputGuarded, setInputGuarded] = useState(false);
  const [connectingDropped, setConnectingDropped] = useState(0);
  const shownDocId = useRef<string | null>(null);

  const [workspaceDir, setWorkspaceDir] = useState('');
  const [defaultAuthor, setDefaultAuthor] = useState('r.pr. Jan Kowalski');
  const [workspaceFiles, setWorkspaceFiles] = useState<WorkspaceFileSummary[]>([]);

  const [model, setModel] = useState<DocumentModel | null>(null);
  const [snapshot, setSnapshot] = useState<DocumentSnapshot | null>(null);
  const [audit, setAudit] = useState<LegalAuditReport | null>(null);
  const [logs, setLogs] = useState<SessionLogEntry[]>([]);

  const [isAcceptingAllAi, setIsAcceptingAllAi] = useState(false);
  const [sidebarOpen, setSidebarOpen] = useState<boolean>(() =>
    typeof window === 'undefined' ? true : window.innerWidth >= 1024,
  );
  const [inspectorWidth, setInspectorWidth] = useState<number>(() => readInspectorWidth());
  const [isResizingInspector, setIsResizingInspector] = useState(false);
  const inspectorDragRef = useRef<{ startX: number; startWidth: number } | null>(null);
  const [isDarkTheme, setIsDarkTheme] = useState<boolean>(() => isDarkThemeActive());
  const [outlineOpen, setOutlineOpen] = useState(false);
  const [formattingOpen, setFormattingOpen] = useState(false);
  const [folioSync, setFolioSync] = useState<FolioSyncBannerState | null>(null);
  const [showCommandPalette, setShowCommandPalette] = useState(false);
  const [filterFocusNonce, setFilterFocusNonce] = useState(0);
  const autoCollapsedSidebarForCommentsRef = useRef(false);
  const sidebarOpenRef = useRef(sidebarOpen);
  sidebarOpenRef.current = sidebarOpen;
  const [inspectorTab, setInspectorTab] = useState<'changes' | 'audit'>('changes');
  const [highlightedAnchorId, setHighlightedAnchorId] = useState<string | null>(null);
  const [activeChangeId, setActiveChangeId] = useState<string | null>(null);
  const [editorHasFocus, setEditorHasFocus] = useState(false);
  const [isSaving, setIsSaving] = useState(false);
  const [isAuditing, setIsAuditing] = useState(false);

  const [showExportModal, setShowExportModal] = useState(false);
  const hasOpenAssistantChanges = useMemo(
    () => Boolean(snapshot?.trackedChanges.some((c) => c.author === 'Asystent')),
    [snapshot?.trackedChanges],
  );
  // EKS-08 + Stage 3 #3: a snapshot sent after an operation does not carry the lists of what blocks each export.
  // Fetch them while the export screen is open OR when Assistant changes hit 0 (so the hand-off card reflects real exportInfo).
  useEffect(() => {
    const needsExportInfo = showExportModal || (!hasOpenAssistantChanges && !redlinePreview);
    if (!needsExportInfo || !model || !snapshot) return;
    if (snapshot.exportInfoRevision === snapshot.docRevision) return;
    let current = true;
    const requestedDocId = model.docId;
    hubClient.getExportInfo(requestedDocId).then((info) => {
      if (!current) return;
      setSnapshot((previous) =>
        previous && previous.docId === requestedDocId && previous.docRevision === info.docRevision
          ? { ...previous, ...info }
          : previous,
      );
    }).catch(() => undefined);
    return () => { current = false; };
  }, [showExportModal, hasOpenAssistantChanges, redlinePreview, model?.docId, snapshot?.docRevision, snapshot?.exportInfoRevision]);

  // Stage 3 #1b: track whether focus currently sits inside Folio's .ProseMirror editor so InspectorPanel can show a calm shortcut hint.
  useEffect(() => {
    const syncFocus = () => {
      setEditorHasFocus(Boolean(document.activeElement?.closest?.('.ProseMirror')));
    };
    const onFocusIn = (e: FocusEvent) => {
      const target = e.target instanceof Element ? e.target : null;
      setEditorHasFocus(Boolean(target?.closest?.('.ProseMirror') || document.activeElement?.closest?.('.ProseMirror')));
    };
    const onFocusOut = () => {
      window.requestAnimationFrame(syncFocus);
    };
    syncFocus();
    document.addEventListener('focusin', onFocusIn, true);
    document.addEventListener('focusout', onFocusOut, true);
    window.addEventListener('blur', syncFocus);
    return () => {
      document.removeEventListener('focusin', onFocusIn, true);
      document.removeEventListener('focusout', onFocusOut, true);
      window.removeEventListener('blur', syncFocus);
    };
  }, []);
  const [showMcpModal, setShowMcpModal] = useState(false);
  const [showDocPicker, setShowDocPicker] = useState(false);
  const [showNewDocModal, setShowNewDocModal] = useState(false);
  const [showCompareModal, setShowCompareModal] = useState(false);
  const showCompareModalRef = useRef(false);
  showCompareModalRef.current = showCompareModal;
  const [compareLeft, setCompareLeft] = useState('');
  const [compareRight, setCompareRight] = useState('');
  const [compareLeftPolicy, setCompareLeftPolicy] = useState<OpenChangesChoice | null>(null);
  const [compareRightPolicy, setCompareRightPolicy] = useState<OpenChangesChoice | null>(null);
  const [compareOverwrite, setCompareOverwrite] = useState(false);
  const [isComparing, setIsComparing] = useState(false);
  const [compareResult, setCompareResult] = useState<CompareWorkspaceResult | null>(null);
  const [compareError, setCompareError] = useState<string | null>(null);
  const [diskCompare, setDiskCompare] = useState<(DiskCompareContext & { target: 'oryginał' | 'kopia robocza' }) | null>(null);
  const compareSeq = useRef(0);

  const [notice, setNotice] = useState<NoticeBanner | null>(null);
  const [externalChange, setExternalChange] = useState<ExternalChangeNotice | null>(null);
  const [isReloading, setIsReloading] = useState(false);
  const [isSavingCopy, setIsSavingCopy] = useState(false);
  const [busyAlias, setBusyAlias] = useState<string | null>(null);
  const [reloadNonce, setReloadNonce] = useState(0);
  // PR4: every document state (WebSocket `doc:state` and the HTTP answers of open/active/mutations) goes through one
  // gate keyed by the hub's stateSeq/hubEpoch, so the second copy of the same state (or a stale one) is not re-rendered.
  const docStateGateRef = useRef<DocStateGate | null>(null);
  if (docStateGateRef.current === null) docStateGateRef.current = createDocStateGate();
  const applyDocState = useCallback(
    (
      next: { model: DocumentModel; snapshot: DocumentSnapshot; audit: LegalAuditReport } & StateStamp,
      options?: { transition?: boolean },
    ): boolean => {
      const gate = docStateGateRef.current!;
      if (!gate.offer({ docId: next.model.docId, stateSeq: next.stateSeq, hubEpoch: next.hubEpoch })) return false;
      const apply = () => {
        setModel((prev) => {
          if (prev && prev.docId === next.model.docId && next.model.docRevision < prev.docRevision) {
            setReloadNonce((n) => n + 1);
          }
          return next.model;
        });
        setSnapshot(next.snapshot);
        setAudit(next.audit);
      };
      if (options?.transition) startTransition(apply);
      else apply();
      return true;
    },
    [],
  );
  // Warm the folio editor chunk while the lawyer is still looking at the file list / the first paint.
  useEffect(() => {
    if (connectionState !== 'connected' || ui !== 'folio') return;
    const warm = () => { void import('./components/FolioDocumentView'); };
    const w = window as Window & { requestIdleCallback?: (cb: () => void) => number; cancelIdleCallback?: (id: number) => void };
    if (typeof w.requestIdleCallback === 'function') {
      const id = w.requestIdleCallback(warm);
      return () => w.cancelIdleCallback?.(id);
    }
    const id = window.setTimeout(warm, 200);
    return () => window.clearTimeout(id);
  }, [connectionState, ui]);

  const notify = useCallback((message: string, kind: 'info' | 'error' = 'info') => {
    const id = Date.now();
    setNotice({ id, kind, message });
    window.setTimeout(() => {
      setNotice((prev) => (prev?.id === id ? null : prev));
    }, kind === 'error' ? 7000 : 3500);
  }, []);

  useEffect(() => {
    if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') return;
    const mq = window.matchMedia('(prefers-color-scheme: dark)');
    const sync = () => setIsDarkTheme(isDarkThemeActive());
    mq.addEventListener('change', sync);
    return () => mq.removeEventListener('change', sync);
  }, []);

  const handleToggleTheme = useCallback(() => {
    const next = toggleThemePreference();
    setIsDarkTheme(next === 'dark');
  }, []);

  const updateInspectorWidth = useCallback((nextWidth: number) => {
    const clamped = clampInspectorWidth(nextWidth);
    setInspectorWidth(clamped);
    saveInspectorWidth(clamped);
  }, []);

  useEffect(() => {
    if (!isResizingInspector) return;
    const prevUserSelect = document.body.style.userSelect;
    const prevCursor = document.body.style.cursor;
    document.body.style.userSelect = 'none';
    document.body.style.cursor = 'col-resize';

    const onPointerMove = (e: PointerEvent) => {
      const drag = inspectorDragRef.current;
      if (!drag) return;
      const delta = drag.startX - e.clientX;
      updateInspectorWidth(drag.startWidth + delta);
    };

    const finishDrag = () => {
      inspectorDragRef.current = null;
      setIsResizingInspector(false);
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', finishDrag);
    window.addEventListener('pointercancel', finishDrag);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', finishDrag);
      window.removeEventListener('pointercancel', finishDrag);
      document.body.style.userSelect = prevUserSelect;
      document.body.style.cursor = prevCursor;
    };
  }, [isResizingInspector, updateInspectorWidth]);

  const refreshWorkspaceList = useCallback(async () => {
    try {
      const ws = await hubClient.listWorkspaceFiles();
      setWorkspaceFiles(ws.files);
      setRedlineFiles(ws.redlineFiles ?? []);
      setWorkspaceDir(ws.workspaceDir);
    } catch {
      // Ignore transient refresh error
    }
  }, []);

  // Bootstrap secure Hub session + WebSocket live sync
  useEffect(() => {
    let active = true;

    const unsubscribeStatus = hubClient.subscribeStatus((connected) => {
      if (active) setWsConnected(connected);
    });
    const unsubscribeState = hubClient.subscribeState((state) => {
      if (active) setConnectionState(state);
    });

    const onHashChange = () => {
      if (/#.*token=[a-f0-9]+/i.test(window.location.hash)) {
        window.location.reload();
      }
    };
    window.addEventListener('hashchange', onHashChange);

    const unsubscribeWs = hubClient.subscribeWs((event) => {
      if (!active) return;
      if (event.type === 'doc:state') {
        const p = event.payload as {
          model: DocumentModel;
          snapshot: DocumentSnapshot;
          audit: LegalAuditReport;
        };
        if (p?.model) {
          applyDocState({ ...p, stateSeq: event.stateSeq, hubEpoch: event.hubEpoch }, { transition: true });
        }
      } else if (event.type === 'audit:report') {
        setAudit(event.payload as LegalAuditReport);
      } else if (event.type === 'session:log') {
        const entry = event.payload as SessionLogEntry;
        setLogs((prev) => [entry, ...prev.filter((x) => x.id !== entry.id)]); // R4h: nothing is dropped; the list shows the newest and a control for the older ones
      } else if (event.type === 'doc:external_change') {
        const info = event.payload as ExternalChangeNotice | null;
        if (info?.message) setExternalChange(info);
      }
    });

    // PR5: a doc:state emitted while the WebSocket was down is lost; after a reconnect the window re-reads the active
    // document (the stateSeq gate drops it when nothing changed meanwhile).
    const unsubscribeReconnect = hubClient.subscribeReconnect(() => {
      const docId = shownDocId.current;
      if (!docId) return;
      void hubClient.getActiveSession(docId).then((session) => {
        if (!active || !session || session.model.docId !== shownDocId.current) return;
        if (applyDocState(session, { transition: true })) setLogs(session.logs ?? []);
        if (session.externalChange) setExternalChange(session.externalChange);
      }).catch(() => undefined);
    });

    (async () => {
      try {
        const boot = await hubClient.initSession();
        if (!active) return;
        setDefaultAuthor(boot.author);
        const nextUi = boot.ui === 'folio' ? 'folio' : 'sheet';
        // PR5: the Folio window never reads model.blocks/comments, so it asks for slim models before the first one.
        hubClient.setSlimModel(nextUi === 'folio');
        setUi(nextUi);
        setWorkspaceDir(boot.workspaceDir);

        const [session, ws] = await Promise.all([
          hubClient.getActiveSession(readWindowDoc()),
          hubClient.listWorkspaceFiles(),
        ]);
        if (!active) return;
        setWorkspaceFiles(ws.files);
        setRedlineFiles(ws.redlineFiles ?? []);

        if (session) {
          applyDocState(session);
          setLogs(session.logs ?? []);
          setExternalChange(session.externalChange ?? null);
        } else if (ws.files.length > 0) {
          const opened = await hubClient.openDocument(ws.files[0].relativePath, 'review');
          if (!active) return;
          applyDocState(opened);
          setLogs(opened.logs ?? []);
          setExternalChange(opened.externalChange ?? null);
        }
      } catch (err) {
        if (active) {
          setLoadError(
            err instanceof Error ? err.message : 'Nie udało się połączyć z lokalnym Hubem MCP.'
          );
        }
      } finally {
        if (active) setLoading(false);
      }
    })();

    return () => {
      active = false;
      window.removeEventListener('hashchange', onHashChange);
      unsubscribeStatus();
      unsubscribeState();
      unsubscribeWs();
      unsubscribeReconnect();
    };
  }, []);

  // BEZ-09: this tab receives events of the document it shows only (the folio window subscribes itself, with flush).
  const watchedDocId = model?.docId ?? null;
  useEffect(() => {
    if (ui === 'sheet') hubClient.watchDocument(watchedDocId);
  }, [ui, watchedDocId]);

  // Close open modals on Escape + global Agent-First shortcuts (⌘K, ⌘⌥R, ⌘\, ⌘S, /)
  const saveWorkingCopyRef = useRef<() => void>(() => undefined);
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        const hadAppModal =
          showExportModal ||
          showMcpModal ||
          showDocPicker ||
          showNewDocModal ||
          showCompareModal ||
          showCommandPalette ||
          Boolean(diskCompareRef.current);
        if (hadAppModal) {
          setShowExportModal(false);
          setShowMcpModal(false);
          setShowDocPicker(false);
          setShowNewDocModal(false);
          setShowCompareModal(false);
          setShowCommandPalette(false);
          if (diskCompareRef.current) {
            compareSeq.current += 1;
            setDiskCompare(null);
            setCompareLeftPolicy(null);
            setCompareRightPolicy(null);
            setCompareOverwrite(false);
            setCompareResult(null);
            setCompareError(null);
            setIsComparing(false);
          }
          return;
        }
        // Stage 3 #1b: when no modal/popover/find-dialog is open and focus sits in .ProseMirror,
        // Escape cleanly blurs the editor so the lawyer can immediately resume J/K/A/R review.
        // Note: ProseMirror's BaseKeymap binds Escape to selectParentNode (which calls preventDefault),
        // while open popovers/menus call stopPropagation() in capture phase and never reach this listener.
        const activeEl = document.activeElement instanceof HTMLElement ? document.activeElement : null;
        if (
          activeEl?.closest('.ProseMirror') &&
          !document.querySelector('[role="dialog"], [role="menu"], .docx-find-replace-dialog')
        ) {
          activeEl.blur();
          setEditorHasFocus(false);
        }
        return;
      }

      const mod = e.metaKey || e.ctrlKey;
      const lower = e.key.toLowerCase();

      // ⌘K / Ctrl+K: Command Palette
      if (mod && !e.altKey && lower === 'k') {
        e.preventDefault();
        setShowCommandPalette((open) => !open);
        return;
      }

      // ⌘S / Ctrl+S: Save working copy (prevent browser save dialog)
      if (mod && !e.altKey && !e.shiftKey && lower === 's') {
        e.preventDefault();
        if (!redlinePreview && !isSaving) {
          saveWorkingCopyRef.current();
        }
        return;
      }

      // ⌘\ / Ctrl+\: Toggle Document Outline (Konspekt)
      if (mod && !e.altKey && (e.key === '\\' || e.code === 'Backslash')) {
        if (!redlinePreview && ui === 'folio') {
          e.preventDefault();
          setOutlineOpen((open) => !open);
        }
        return;
      }

      // ⌘⌥R / Ctrl+Alt+R: Toggle Formatting Toolbar (on macOS Option+R produces '®', so match e.code === 'KeyR' too)
      if (mod && e.altKey && (lower === 'r' || e.code === 'KeyR')) {
        if (!redlinePreview && ui === 'folio') {
          e.preventDefault();
          setFormattingOpen((open) => !open);
        }
        return;
      }

      // `/`: Open & focus Inspector search/filter drawer (when outside text inputs and modals)
      if (
        !mod &&
        !e.altKey &&
        !e.isComposing &&
        e.key === '/' &&
        !redlinePreview &&
        !showExportModal &&
        !showCompareModal &&
        !showMcpModal &&
        !showDocPicker &&
        !showNewDocModal &&
        !showCommandPalette &&
        !isEditableTarget(e.target, document.activeElement)
      ) {
        e.preventDefault();
        setSidebarOpen(true);
        setInspectorTab('changes');
        setFilterFocusNonce((n) => n + 1);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [redlinePreview, isSaving, ui, showExportModal, showCompareModal, showMcpModal, showDocPicker, showNewDocModal, showCommandPalette]);

  /**
   * R3f item B / R3g: a committed document switch (another document, an upload, a reset). From the commit until the
   * end (flush the old document → open the new one → install it) the folio window is frozen: input into the old
   * document is refused and counted. The old document's pending edits are saved and the hub's answer is awaited; if
   * that fails the window stays and the reason is shown. Each switch gets a sequence number: the answer of a switch
   * that a newer one replaced is ignored, so it never replaces the document the lawyer works in.
   */
  const switchDocument = async <T,>(open: () => Promise<T>, apply: (out: T) => void) => {
    const seq = ++switchSeq.current;
    const view = ui === 'folio' ? folioRef.current : null;
    view?.freeze();
    let out: T;
    try {
      if (view && !(await view.leave())) {
        notify(LEAVE_REFUSED_MESSAGE, 'error');
        throw new Error(LEAVE_REFUSED_MESSAGE);
      }
      out = await open();
    } catch (error) {
      if (seq === switchSeq.current) view?.unfreeze(true); // the window stays: it reports what it refused
      throw error;
    }
    if (seq !== switchSeq.current) {
      // Abandoned: a newer switch owns the window. Its late open made another document the hub's active one; the
      // document the window shows becomes active again (MCP tools and a reload follow the window).
      if (shownDocId.current) void hubClient.getActiveSession(shownDocId.current).catch(() => undefined);
      return;
    }
    const refused = view?.unfreeze(false) ?? 0;
    if (refused > 0) setSwitchDropped((count) => count + refused);
    apply(out);
  };

  const handleJumpToAnchor = useStableHandler((anchorId: string, changeId?: string, options?: { silent?: boolean }) => {
    if (ui === 'folio' && model) {
      const targetChange = changeId ? snapshot?.trackedChanges.find((c) => c.changeId === changeId) : undefined;
      const targetRevisionIds = targetChange?.revisionIds;
      if (changeId) setActiveChangeId(changeId);
      // Stage 3 #1a: if the body [data-revision-id] element is already mounted, scroll directly to it without touching ProseMirror focus.
      if (targetRevisionIds && targetRevisionIds.length > 0 && folioRef.current?.scrollToAnchor('', targetRevisionIds)) {
        return;
      }
      // Non-body story changes (headers, footers, footnotes) have no body anchorId — selecting the card is enough.
      if (!anchorId) return;
      // Fallback: scroll folio's window to the paragraph by its w14:paraId (UI: panel stays the place of decisions).
      void hubClient.paraIdMap(model.docId).then(({ paraIds }) => {
        const paraId = paraIds[anchorId];
        if (!paraId) {
          if (!options?.silent) {
            notify(`Nie udało się przewinąć okna do akapitu ${anchorId} (brak identyfikatora akapitu w kopii roboczej).`, 'error');
          }
          return;
        }
        if (!folioRef.current?.scrollToAnchor(paraId, targetRevisionIds)) {
          if (options?.silent) {
            window.setTimeout(() => {
              folioRef.current?.scrollToAnchor(paraId, targetRevisionIds);
            }, 150);
          } else {
            notify(`Nie udało się przewinąć okna do akapitu ${anchorId} (brak identyfikatora akapitu w kopii roboczej).`, 'error');
          }
        }
      }).catch((err: unknown) => {
        if (!options?.silent) {
          notify(err instanceof Error ? err.message : 'Nie udało się przewinąć okna.', 'error');
        }
      });
      return;
    }
    setHighlightedAnchorId(null);
    window.requestAnimationFrame(() => {
      setHighlightedAnchorId(anchorId);
    });
    if (changeId) {
      setActiveChangeId(changeId);
    }
  });

  const handleChangeMode = useStableHandler(async (nextMode: WorkMode) => {
    if (!model || model.mode === nextMode) return;
    try {
      if (!(await flushWindow())) {
        notify(FLUSH_REFUSED_MESSAGE('Nie zmieniono trybu pracy'), 'error');
        return;
      }
      await hubClient.setWorkMode(model.docId, nextMode);
      if (nextMode === 'draft') {
        setFormattingOpen(true);
      }
      notify(
        nextMode === 'review'
          ? 'Przełączono na tryb Recenzja umowy (Track Changes).'
          : 'Przełączono na tryb Własny projekt.'
      );
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Błąd zmiany trybu.', 'error');
    }
  });

  /** R3h item 2: an action that reads the hub's copy first saves the window's edits and waits for the hub. */
  const flushWindow = async () => ui !== 'folio' || !folioRef.current || folioRef.current.leave();

  // R3h item 4: the document the window shows is remembered for this tab (a reload reopens it).
  const currentDocId = model?.docId ?? null;
  useEffect(() => {
    shownDocId.current = currentDocId;
    if (!currentDocId) return;
    try {
      window.sessionStorage.setItem(WINDOW_DOC_KEY, currentDocId);
    } catch {
      // storage unavailable: a reload opens the hub's active document
    }
  }, [currentDocId]);

  // R3h item 5: until the window's own choke point listens, the lawyer's input is counted here.
  useEffect(() => {
    if (inputGuarded && ui === 'folio') return;
    if (!loading && ui !== 'folio') return;
    let count = 0;
    let keyCounted = false;
    const onInput = (event: Event) => {
      if (!event.isTrusted) return;
      const target = event.target instanceof Element ? event.target : null;
      if (target?.closest?.('input, textarea, [contenteditable="true"]')) return;
      const key = event instanceof KeyboardEvent ? event.key : '';
      if (event.type === 'keyup') { keyCounted = false; return; }
      let edit = false;
      if (event.type === 'keydown') {
        const copy = event instanceof KeyboardEvent && (event.metaKey || event.ctrlKey);
        edit = !copy && !(event as KeyboardEvent).isComposing && (key.length === 1 || key === 'Enter' || key === 'Backspace' || key === 'Delete' || key === 'Tab');
        keyCounted = edit;
      } else if (event.type === 'beforeinput') {
        edit = !keyCounted && !(event as InputEvent).isComposing;
      } else if (event.type === 'compositionend') {
        edit = !!(event as CompositionEvent).data;
      } else {
        edit = true; // paste, drop
      }
      if (edit) count += 1;
    };
    const types = ['keydown', 'keyup', 'beforeinput', 'compositionend', 'paste', 'drop'] as const;
    for (const type of types) document.addEventListener(type, onInput, true);
    return () => {
      for (const type of types) document.removeEventListener(type, onInput, true);
      if (count > 0) setConnectingDropped((previous) => previous + count);
    };
  }, [loading, ui, inputGuarded]);

  const handleSaveWorkingCopy = useStableHandler(async () => {
    if (!model) return;
    setIsSaving(true);
    try {
      if (!(await flushWindow())) {
        notify(FLUSH_REFUSED_MESSAGE('Nie zapisano kopii'), 'error');
        return;
      }
      const { result } = await hubClient.callMcpTool<{ workingFileName?: string; status?: string; reason?: string }>(
        'save_working_copy',
        { docId: model.docId }
      );
      if (result.status === 'rejected') {
        notify(result.reason || 'Nie udało się zapisać kopii roboczej.', 'error');
        return;
      }
      notify(`Zapisano kopię roboczą: ${result.workingFileName}`);
      await refreshWorkspaceList();
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Nie udało się zapisać kopii roboczej.', 'error');
    } finally {
      setIsSaving(false);
    }
  });
  saveWorkingCopyRef.current = () => {
    void handleSaveWorkingCopy();
  };

  const handleManualEdit = useStableHandler(async (anchorId: string, newText: string) => {
    if (!model) return false;
    const out = await hubClient.applyManualEdit(model.docId, anchorId, newText);
    applyDocState(out);
    if (out.result.status === 'rejected') {
      notify(out.result.reason || 'Nie udało się zapisać edycji ręcznej.', 'error');
      return false;
    }
    notify(`Zapisano edycję ręczną w ${anchorId} i zaktualizowano kopię roboczą.`);
    return true;
  });

  const handleInsertClause = async (
    afterAnchorId: string,
    text: string,
    style: ParagraphStyle
  ) => {
    if (!model) return;
    const { result } = await hubClient.applyLawyerProposal<{ status: string; reason?: string; anchorId?: string }>(
      model.docId,
      'propose_insert_paragraph',
      {
        afterAnchorId,
        text,
        style,
        reason: 'Klauzula dodana bezpośrednio przez prawnika w edytorze.',
      }
    );
    if (result.status === 'rejected') {
      notify(result.reason || 'Nie udało się wstawić klauzuli.', 'error');
    } else if (result.anchorId) {
      handleJumpToAnchor(result.anchorId);
      notify(`Dodano nową klauzulę (${result.anchorId}).`);
    }
  };

  const handleAddComment = async (anchorId: string, quote: string, body: string) => {
    if (!model) return;
    const { result } = await hubClient.applyLawyerProposal<{ status: string; reason?: string }>(
      model.docId,
      'propose_comment',
      {
        anchorId,
        quote,
        body,
        category: 'drafting',
      }
    );
    if (result.status === 'rejected') {
      notify(result.reason || 'Nie udało się dodać komentarza.', 'error');
    } else {
      notify(`Dodano komentarz w ${anchorId}.`);
    }
  };

  const handleReplyComment = async (commentId: string, body: string) => {
    if (!model) return;
    const { result } = await hubClient.applyLawyerProposal<{ status: string; reason?: string }>(
      model.docId,
      'propose_comment',
      {
        anchorId: '',
        quote: '',
        body,
        replyToCommentId: commentId,
      }
    );
    if (result.status === 'rejected') {
      notify(result.reason || 'Nie udało się dodać odpowiedzi.', 'error');
    } else {
      notify('Dodano odpowiedź w wątku komentarza.');
    }
  };

  const handleResolveComment = useStableHandler(async (commentId: string, resolved: boolean) => {
    if (!model) return;
    const out = await hubClient.resolveComment(model.docId, commentId, resolved);
    applyDocState(out);
  });

  // R4g D9: the whole thread of the assistant goes after the lawyer confirms the numbers the hub counted in the file.
  // R4h: the window saves first (the hub reads and reopens its own copy), and the numbers come from the hub, not from the panel.
  const handleDeleteAssistantThread = useStableHandler(async (comment: CommentThread) => {
    if (!model) return;
    if (!(await flushWindow())) {
      notify(FLUSH_REFUSED_MESSAGE('Nie usunięto wątku'), 'error');
      return;
    }
    const key = comment.stableId ?? comment.id;
    try {
      let numbers = '';
      try {
        await hubClient.deleteAssistantCommentThread(model.docId, key, false);
      } catch (err) {
        numbers = err instanceof Error ? err.message : '';
      }
      if (!/Potwierdź usunięcie/.test(numbers)) throw new Error(numbers || 'Nie udało się usunąć wątku komentarzy.');
      if (!window.confirm(`${numbers.replace(' Potwierdź usunięcie.', '').replace(/\.$/, '')}. Usunąć cały wątek? Tej operacji nie można cofnąć.`)) return;
      const out = await hubClient.deleteAssistantCommentThread(model.docId, key, true);
      applyDocState(out);
      setLogs(out.logs ?? []);
      notify('Usunięto wątek komentarzy Asystenta.');
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Nie udało się usunąć wątku komentarzy.', 'error');
    }
  });

  // R4g B5: a comment of the lawyer marked internal stays out of the exports for the other side.
  const handleSetCommentInternal = useStableHandler(async (commentId: string, internal: boolean) => {
    if (!model) return;
    if (!(await flushWindow())) {
      notify(FLUSH_REFUSED_MESSAGE('Nie oznaczono komentarza'), 'error');
      return;
    }
    try {
      const out = await hubClient.setCommentInternal(model.docId, commentId, internal);
      applyDocState(out);
      setLogs(out.logs ?? []);
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Nie udało się oznaczyć komentarza.', 'error');
    }
  });

  // R-WC5 (G4): lawyer explicitly confirms (or revokes) an author alias as their own for this document.
  const handleSetAuthorAlias = useStableHandler(async (alias: string, treatAsOwn: boolean) => {
    if (!model) return;
    setBusyAlias(alias);
    try {
      if (!(await flushWindow())) {
        notify(FLUSH_REFUSED_MESSAGE('Nie zapisano decyzji o aliasie autora'), 'error');
        return;
      }
      const out = await hubClient.setAuthorAlias(model.docId, alias, treatAsOwn);
      applyDocState(out);
      setLogs(out.logs ?? []);
      notify(
        treatAsOwn
          ? `Potwierdzono alias „${alias}” jako własnego autora („${defaultAuthor}”) w tym dokumencie.`
          : `Cofnięto potwierdzenie aliasu „${alias}” jako własnego autora w tym dokumencie.`,
      );
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Nie udało się zapisać decyzji o aliasie autora.', 'error');
      throw err;
    } finally {
      setBusyAlias(null);
    }
  });

  const handleAcceptChange = useStableHandler(async (changeId: string, options?: { skipAutoAdvance?: boolean }): Promise<void> => {
    if (!model) return;
    const beforeVisible = reviewFlow.beginChangeDecision(changeId);
    try {
      const out = await hubClient.resolveChange(model.docId, changeId, 'accept');
      applyDocState(out);
      reviewFlow.afterChangeDecision(changeId, out.result.status, beforeVisible, out.snapshot.trackedChanges, options);
      notify(
        out.result.status === 'applied'
          ? 'Przyjęto zmianę. Decyzja została zapisana w historii dokumentu.'
          : out.decisionMessage,
        out.result.status === 'applied' ? 'info' : 'error',
      );
    } catch (err) {
      reviewFlow.cancelPendingDecision();
      throw err;
    }
  });

  const handleRejectChange = useStableHandler(async (changeId: string, options?: { skipAutoAdvance?: boolean }): Promise<void> => {
    if (!model) return;
    const beforeVisible = reviewFlow.beginChangeDecision(changeId);
    try {
      const out = await hubClient.resolveChange(model.docId, changeId, 'reject');
      applyDocState(out);
      reviewFlow.afterChangeDecision(changeId, out.result.status, beforeVisible, out.snapshot.trackedChanges, options);
      notify(
        out.result.status === 'applied'
          ? 'Odrzucono zmianę. Decyzja została zapisana w historii dokumentu.'
          : out.decisionMessage,
        out.result.status === 'applied' ? 'info' : 'error',
      );
    } catch (err) {
      reviewFlow.cancelPendingDecision();
      throw err;
    }
  });

  const reviewFlow = useReviewFlow({
    docId: model?.docId ?? null,
    trackedChanges: snapshot?.trackedChanges ?? [],
    activeChangeId,
    setActiveChangeId,
    sidebarOpen,
    inspectorTab,
    otherModalOpen: showExportModal || showCompareModal || showMcpModal || showDocPicker || showNewDocModal || showCommandPalette || redlinePreview !== null,
    isAcceptingAllAi,
    onJumpToAnchor: handleJumpToAnchor,
    onAcceptChange: handleAcceptChange,
    onRejectChange: handleRejectChange,
    onNotify: notify,
  });

  // Stage 3 #1a: numeric revision IDs of the currently selected body tracked change card (for canvas outline).
  const activeRevisionIdsRaw = useMemo(() => {
    if (!activeChangeId || !snapshot) return undefined;
    const active = snapshot.trackedChanges.find((c) => c.changeId === activeChangeId);
    if (!active) return undefined;
    if (active.revisionIds && active.revisionIds.length > 0) return active.revisionIds;
    if (!active.partName || active.partName === 'word/document.xml') {
      const match = /^chg_(\d+)$/.exec(active.changeId);
      if (match) return [Number(match[1])];
    }
    return undefined;
  }, [activeChangeId, snapshot]);
  const activeRevisionIdsRef = useRef<number[] | undefined>(undefined);
  const activeRevisionIds = useMemo(() => {
    const prev = activeRevisionIdsRef.current;
    const next = activeRevisionIdsRaw;
    if (prev && next && prev.length === next.length && prev.every((v, i) => v === next[i])) return prev;
    activeRevisionIdsRef.current = next;
    return next;
  }, [activeRevisionIdsRaw]);

  // Stage 3 #1b: clicking a tracked change inside the A4 page selects its matching card in InspectorPanel.
  const reviewScope = reviewFlow.inspectorProps.reviewScope;
  const onChangeReviewScope = reviewFlow.inspectorProps.onChangeReviewScope;
  const handleSelectRevisionFromPage = useStableHandler((revId: number) => {
    if (!snapshot) return;
    const matched = snapshot.trackedChanges.find(
      (c) => c.revisionIds?.includes(revId) || c.changeId === `chg_${revId}`,
    );
    if (!matched) return;
    setActiveChangeId(matched.changeId);
    if (matched.anchorId) {
      setHighlightedAnchorId(matched.anchorId);
    }
    if (sidebarOpenRef.current) {
      setInspectorTab('changes');
    }
    if (matched.author !== 'Asystent' && reviewScope === 'assistant') {
      onChangeReviewScope('all');
    }
  });

  // Stage 3 #3: real export readiness summary passed to InspectorPanel's calm hand-off card.
  const handoffExportInfo = useMemo(
    () =>
      snapshot
        ? {
            ready: snapshot.exportInfoRevision === snapshot.docRevision,
            clientExportBlockers: snapshot.clientExportBlockers,
            cleanExportBlockers: snapshot.cleanExportBlockers,
            openVerificationFlags: audit?.summary.openVerificationFlags ?? 0,
            hiddenText: snapshot.hiddenText,
            missingFonts: snapshot.missingFonts,
          }
        : undefined,
    [snapshot, audit?.summary.openVerificationFlags],
  );

  const handleAcceptAllByAuthor = async (author: string) => {
    if (!model) return;
    const out = await hubClient.acceptAllChanges(model.docId, author);
    applyDocState(out);
    setActiveChangeId(null);
    notify(
      out.decisionMessage,
      out.unresolved.length > 0 || (out.listedCount > 0 && out.acceptedCount === 0) ? 'error' : 'info',
    );
  };

  const handleRejectAllByAuthor = async (author: string) => {
    if (!model) return;
    const out = await hubClient.rejectAllChanges(model.docId, author);
    applyDocState(out);
    setActiveChangeId(null);
    notify(
      out.decisionMessage,
      out.unresolved.length > 0 || (out.listedCount > 0 && out.rejectedCount === 0) ? 'error' : 'info',
    );
  };

  const handleAcceptAllAi = useStableHandler(async (changeIds: string[]) => {
    if (isAcceptingAllAi) return;
    setIsAcceptingAllAi(true);
    try {
      for (const changeId of changeIds) {
        await handleAcceptChange(changeId, { skipAutoAdvance: true });
      }
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Nie udało się przyjąć zmian Asystenta.', 'error');
    } finally {
      setIsAcceptingAllAi(false);
    }
  });

  const handleRunAudit = useStableHandler(async (options?: { includeOrphanSpaces?: boolean }) => {
    if (!model) return;
    setIsAuditing(true);
    try {
      const { result } = await hubClient.callMcpTool<LegalAuditReport>('run_legal_audit', {
        docId: model.docId,
        checks: ['definitions', 'cross_refs', 'citations', 'pre_send'],
        ...(options?.includeOrphanSpaces ? { includeOrphanSpaces: true } : {}),
      });
      setAudit(result);
      notify(
        `Audyt zakończony: ${result.summary.total} uwag (definicje: ${result.summary.definitions}, odesłania: ${result.summary.crossRefs}, cytowania: ${result.summary.citations}, przed wysłaniem: ${result.summary.preSend ?? 0}).`
      );
    } finally {
      setIsAuditing(false);
    }
  });

  const handleApplyTypography = async (
    scope: 'new_changes_only' | 'full_clean_no_track_changes'
  ) => {
    if (!model) return;
    const { result } = await hubClient.callMcpTool<{
      status: string;
      reason?: string;
      updatedSegments?: number;
    }>('apply_typography', { docId: model.docId, scope });

    if (result.status === 'rejected') {
      notify(result.reason || 'Zablokowano operację typografii.', 'error');
    } else {
      notify(`Zastosowano polską typografię (zaktualizowano segmentów: ${result.updatedSegments ?? 0}).`);
    }
  };

  const handleExecuteMcpTool = async (tool: string, args: Record<string, unknown>) => {
    const { result } = await hubClient.callMcpTool(tool, args);
    const resObj = result as { status?: string; reason?: string; anchorId?: string } | null;
    if (resObj?.status === 'rejected') {
      notify(resObj.reason || `Narzędzie ${tool} odrzuciło operację.`, 'error');
    } else if (resObj?.anchorId) {
      handleJumpToAnchor(resObj.anchorId);
      notify(`MCP ${tool} zastosowano w ${resObj.anchorId}.`);
    }
    return result;
  };

  const handleReloadFromDisk = async (confirm = false) => {
    if (!model || isReloading) return;
    setIsReloading(true);
    try {
      const reloaded = await hubClient.reloadDocument(model.docId, confirm);
      setExternalChange(null);
      setShowExportModal(false);
      applyDocState(reloaded);
      setLogs(reloaded.logs ?? []);
      setActiveChangeId(null);
      setReloadNonce((n) => n + 1);
      notify(`Przeładowano z dysku: ${reloaded.reloadedFrom ?? reloaded.model.fileName}`);
    } catch (err) {
      const code = (err as { code?: string })?.code;
      if (!confirm && code === 'reload_confirmation_required') {
        const msg = err instanceof Error ? err.message : 'Sesja ma niezapisane zmiany Asystenta.';
        if (window.confirm(`${msg}\n\nPrzeładować z dysku i odrzucić te zmiany?`)) {
          setIsReloading(false);
          await handleReloadFromDisk(true);
          return;
        }
        return;
      }
      notify(err instanceof Error ? err.message : 'Nie udało się przeładować pliku z dysku.', 'error');
    } finally {
      setIsReloading(false);
    }
  };

  const handleExportForClient = async (mode: ExportMode, lawyerAuthor: string, options?: ExportOptions) => {
    if (!model) throw new Error('Brak aktywnego dokumentu.');
    if (!(await flushWindow())) throw new Error(FLUSH_REFUSED_MESSAGE('Nie wyeksportowano dokumentu'));
    return hubClient.exportForClient(model.docId, mode, lawyerAuthor, options);
  };

  const handleExportPdf = async (lawyerAuthor: string, options?: ExportPdfOptions) => {
    if (!model) throw new Error('Brak aktywnego dokumentu.');
    if (!(await flushWindow())) throw new Error(FLUSH_REFUSED_MESSAGE('Nie zapisano pliku PDF'));
    return hubClient.exportPdf(model.docId, lawyerAuthor, options);
  };

  const diskCompareRef = useRef(diskCompare);
  diskCompareRef.current = diskCompare;

  const captureWindowBytes = async (): Promise<Uint8Array | undefined> => {
    if (ui !== 'folio' || !folioRef.current) return undefined;
    try {
      const bytes = await folioRef.current.exportCurrentBytes();
      if (bytes && bytes.byteLength > 0) return bytes;
    } catch {
      // fall through to explicit warning below
    }
    notify('Uwaga: nie udało się odczytać bieżącej treści okna edytora — użyto ostatniego stanu zapisanego w Hubie.', 'error');
    return undefined;
  };

  const handleSaveSessionAsCopy = async () => {
    if (!model || isSavingCopy) return;
    setIsSavingCopy(true);
    try {
      const windowBytes = await captureWindowBytes();
      const saved = await hubClient.saveSessionAsCopy(model.docId, windowBytes);
      if (saved.logs) setLogs(saved.logs);
      setExternalChange(null);
      notify(`Zapisano kopię sesji: ${saved.fileName}. Aby dalej zapisywać ten dokument, przeładuj z dysku lub otwórz zapisaną kopię.`);
      await refreshWorkspaceList();
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Nie udało się zapisać kopii sesji.', 'error');
    } finally {
      setIsSavingCopy(false);
    }
  };

  const handleOpenCompareModal = async () => {
    if (diskCompare) {
      compareSeq.current += 1;
      setDiskCompare(null);
      resetCompareOutcome();
      setIsComparing(false);
    }
    setShowCompareModal(true);
    try {
      const ws = await hubClient.listWorkspaceFiles();
      setWorkspaceFiles(ws.files);
      setWorkspaceDir(ws.workspaceDir);
      if (!isComparing) {
        const paths = new Set(ws.files.map((f) => f.relativePath));
        const leftValid = compareLeft && paths.has(compareLeft);
        const rightValid = compareRight && paths.has(compareRight);
        if (!leftValid || !rightValid) {
          setCompareLeft(ws.files[0]?.relativePath ?? '');
          setCompareRight(ws.files[1]?.relativePath ?? '');
          resetCompareOutcome();
        }
      }
    } catch {
      // Keep current workspace list if refresh transiently fails.
    }
  };

  const resetCompareOutcome = () => {
    setCompareLeftPolicy(null);
    setCompareRightPolicy(null);
    setCompareOverwrite(false);
    setCompareResult(null);
    setCompareError(null);
  };

  const executeDiskCompare = async (
    docId: string,
    target: 'oryginał' | 'kopia robocza',
    options: {
      openChanges?: { left?: OpenChangesChoice; right?: OpenChangesChoice };
      overwrite?: boolean;
    } = {},
  ) => {
    const seq = ++compareSeq.current;
    setIsComparing(true);
    setCompareError(null);
    try {
      const windowBytes = await captureWindowBytes();
      const res = await hubClient.compareSessionWithDisk(docId, {
        target,
        ...(options.openChanges ? { openChanges: options.openChanges } : {}),
        ...(options.overwrite ? { overwrite: true } : {}),
        ...(windowBytes ? { windowBytes } : {}),
      });
      if (seq !== compareSeq.current) return;
      setCompareResult(res);
      if (res.ok) {
        setCompareOverwrite(false);
        void refreshWorkspaceList();
        if (!showCompareModalRef.current) {
          notify(`Porównanie z dyskiem zakończone: zapisano ${res.outputFileName}.`);
        }
      } else if (!showCompareModalRef.current) {
        notify(res.reason, 'error');
      }
    } catch (err) {
      if (seq !== compareSeq.current) return;
      const msg = err instanceof Error ? err.message : 'Nie udało się porównać sesji z wersją na dysku.';
      setCompareError(msg);
      if (!showCompareModalRef.current) {
        notify(msg, 'error');
      }
    } finally {
      if (seq === compareSeq.current) setIsComparing(false);
    }
  };

  const handleCompareWithDisk = async () => {
    if (!model || !externalChange || isComparing) return;
    const target = externalChange.role;
    const expectedOutputName = `${model.fileName.replace(/\.docx$/i, '')}.redline.docx`;
    setDiskCompare({
      target,
      sessionLabel: `${model.fileName} (sesja w TropWord, rev. ${model.docRevision})`,
      diskLabel: `${externalChange.fileName} (wersja na dysku — ${target})`,
      expectedOutputName,
    });
    resetCompareOutcome();
    setShowCompareModal(true);
    await executeDiskCompare(model.docId, target);
  };

  const handleRunCompare = async () => {
    if (isComparing) return;
    const openChanges =
      compareLeftPolicy || compareRightPolicy
        ? {
            ...(compareLeftPolicy ? { left: compareLeftPolicy } : {}),
            ...(compareRightPolicy ? { right: compareRightPolicy } : {}),
          }
        : undefined;
    if (diskCompare && model) {
      await executeDiskCompare(model.docId, diskCompare.target, {
        openChanges,
        overwrite: compareOverwrite,
      });
      return;
    }
    const seq = ++compareSeq.current;
    setIsComparing(true);
    setCompareError(null);
    try {
      const res = await hubClient.compareWorkspaceDocuments({
        left: compareLeft,
        right: compareRight,
        ...(openChanges ? { openChanges } : {}),
        ...(compareOverwrite ? { overwrite: true } : {}),
      });
      if (seq !== compareSeq.current) return;
      setCompareResult(res);
      if (res.ok) {
        setCompareOverwrite(false);
        void refreshWorkspaceList();
        if (!showCompareModalRef.current) {
          notify(`Porównanie zakończone: zapisano ${res.outputFileName}.`);
        }
      } else if (!showCompareModalRef.current) {
        notify(res.reason, 'error');
      }
    } catch (err) {
      if (seq !== compareSeq.current) return;
      const msg = err instanceof Error ? err.message : 'Nie udało się porównać wersji dokumentów.';
      setCompareError(msg);
      if (!showCompareModalRef.current) {
        notify(msg, 'error');
      }
    } finally {
      if (seq === compareSeq.current) setIsComparing(false);
    }
  };

  const handleInputGuard = useCallback(() => setInputGuarded(true), []);
  const handleOpenExportModal = useCallback(() => setShowExportModal(true), []);
  const handleOpenDocPicker = useStableHandler(async () => {
    await refreshWorkspaceList();
    setShowDocPicker(true);
  });
  const handleToggleOutline = useCallback(() => setOutlineOpen((v) => !v), []);
  const handleToggleFormatting = useCallback(() => setFormattingOpen((v) => !v), []);
  const handleOpenMcpModal = useCallback(() => setShowMcpModal(true), []);
  const handleOpenCompareModalClick = useStableHandler(() => {
    void handleOpenCompareModal();
  });
  const handleOpenCommandPalette = useCallback(() => setShowCommandPalette(true), []);
  const handleToggleSidebar = useCallback(() => {
    autoCollapsedSidebarForCommentsRef.current = false;
    setSidebarOpen((v) => !v);
  }, []);
  /**
   * R6: opens a `.redline.docx` file in read-only preview without creating `.asystent.*` or a session.
   * When leaving the live Folio editor, flushes pending edits first via `leave()` so no typing is lost.
   */
  const handleCommentsSidebarSurfaceChange = useCallback((surface: 'drawer' | 'column' | null) => {
    if (surface === 'drawer') {
      if (sidebarOpenRef.current) {
        autoCollapsedSidebarForCommentsRef.current = true;
        setSidebarOpen(false);
      }
    } else if (surface === null && autoCollapsedSidebarForCommentsRef.current) {
      autoCollapsedSidebarForCommentsRef.current = false;
      setSidebarOpen(true);
    }
  }, []);

  useEffect(() => {
    if (!externalChange) return;
    setNotice((prev) => {
      if (!prev) return null;
      if (prev.kind === 'info') return null;
      if (prev.kind === 'error' && /zmienił się na dysku poza TropWord|usunięty z dysku/i.test(prev.message)) {
        return null;
      }
      return prev;
    });
  }, [externalChange]);

  const handleOpenRedlinePreview = async (relativePath: string) => {
    const seq = ++redlineSeq.current;
    const leavingEditor = !redlinePreview && ui === 'folio' ? folioRef.current : null;
    setIsOpeningRedline(true);
    leavingEditor?.freeze();
    try {
      if (leavingEditor && !(await leavingEditor.leave())) {
        notify(LEAVE_REFUSED_MESSAGE, 'error');
        throw new Error(LEAVE_REFUSED_MESSAGE);
      }
      const preview = await hubClient.getRedlinePreview(relativePath);
      if (seq !== redlineSeq.current) {
        // Superseded by a newer preview open, exit, or document switch — do NOT unfreeze the editor here;
        // the newer operation owns the freeze lifecycle (same invariant as switchDocument).
        return;
      }
      const refused = leavingEditor?.unfreeze(false) ?? 0;
      if (refused > 0) setSwitchDropped((count) => count + refused);
      setRedlinePreview(preview);
      setRedlineActiveChangeId(preview.trackedChanges[0]?.changeId ?? null);
      setShowCompareModal(false);
      setShowDocPicker(false);
      if (diskCompareRef.current) {
        compareSeq.current += 1;
        setDiskCompare(null);
        resetCompareOutcome();
        setIsComparing(false);
      }
      autoCollapsedSidebarForCommentsRef.current = false;
      setNotice(null);
    } catch (err) {
      if (seq === redlineSeq.current) leavingEditor?.unfreeze(true);
      const msg = err instanceof Error ? err.message : 'Nie udało się otworzyć podglądu porównania.';
      if (msg !== LEAVE_REFUSED_MESSAGE) notify(msg, 'error');
      throw err;
    } finally {
      if (seq === redlineSeq.current) setIsOpeningRedline(false);
    }
  };

  const handleExitRedlinePreview = () => {
    redlineSeq.current += 1;
    setIsOpeningRedline(false);
    setRedlinePreview(null);
    setRedlineActiveChangeId(null);
    setReloadNonce((n) => n + 1);
  };

  const handleJumpToRedlineAnchor = (anchorId: string, changeId?: string) => {
    if (changeId) setRedlineActiveChangeId(changeId);
    const paraId = redlinePreview?.paraIds[anchorId];
    if (!paraId) {
      notify(`Nie udało się przewinąć podglądu do akapitu ${anchorId}.`, 'error');
      return;
    }
    if (!redlinePreviewRef.current?.scrollToParaId(paraId)) {
      window.setTimeout(() => {
        redlinePreviewRef.current?.scrollToParaId(paraId);
      }, 150);
    }
  };

  const isRedlinePreview = redlinePreview !== null;

  const commandPaletteItems = useMemo<CommandPaletteItem[]>(() => {
    const items: CommandPaletteItem[] = [
      {
        id: 'new-doc',
        label: 'Nowy dokument (Legal Design)',
        description: 'Utwórz czysty plik .docx z szablonu (Umowa B2B, Pismo/Wezwanie, Pusty) w trybie Własny projekt',
        keywords: 'nowy dokument utwórz szablon umowa pismo wezwanie legal design',
        onSelect: () => {
          void refreshWorkspaceList().then(() => setShowNewDocModal(true));
        },
      },
      {
        id: 'switch-doc',
        label: 'Zmień lub wgraj dokument',
        description: 'Otwórz inny plik .docx, podgląd .redline.docx albo przywróć oryginał',
        keywords: 'plik otwórz dokument wgraj oryginał',
        onSelect: () => {
          void refreshWorkspaceList().then(() => setShowDocPicker(true));
        },
      },
      {
        id: 'toggle-formatting',
        label: formattingOpen ? 'Ukryj pasek formatowania' : 'Pokaż pasek formatowania',
        description: 'Narzędzia stylów, pogrubienia, list numerowanych i linijki',
        shortcut: '⌘⌥R',
        keywords: 'formatuj edycja pasek narzędzi styl pogrubienie',
        disabled: isRedlinePreview || ui !== 'folio',
        active: formattingOpen,
        onSelect: () => setFormattingOpen((v) => !v),
      },
      {
        id: 'toggle-outline',
        label: outlineOpen ? 'Ukryj konspekt dokumentu' : 'Pokaż konspekt dokumentu',
        description: 'Lewy pasek nawigacji po nagłówkach umowy',
        shortcut: '⌘\\',
        keywords: 'konspekt spis treści nagłówki outline',
        disabled: isRedlinePreview || ui !== 'folio',
        active: outlineOpen,
        onSelect: () => setOutlineOpen((v) => !v),
      },
      {
        id: 'save-working-copy',
        label: 'Zapisz kopię roboczą',
        description: 'Wymuś zapisanie bieżącego stanu do pliku .asystent.docx',
        shortcut: '⌘S',
        keywords: 'zapisz kopię roboczą save',
        disabled: isRedlinePreview || isSaving,
        onSelect: () => {
          void handleSaveWorkingCopy();
        },
      },
      {
        id: 'compare-versions',
        label: 'Porównaj wersje dokumentów',
        description: 'Utwórz redline między dwiema wersjami umowy',
        keywords: 'porównaj wersje redline diff',
        onSelect: () => {
          void handleOpenCompareModal();
        },
      },
      {
        id: 'run-audit',
        label: 'Uruchom audyt prawniczy',
        description: 'Deterministyczne sprawdzenie definicji, odesłań, cytowań i braków przed wysłaniem',
        keywords: 'audyt prawniczy definicje odesłania cytowania przed wysłaniem',
        disabled: isRedlinePreview,
        onSelect: () => {
          setSidebarOpen(true);
          setInspectorTab('audit');
          void handleRunAudit();
        },
      },
      {
        id: 'export-client',
        label: 'Eksportuj dla klienta',
        description: 'Wygeneruj .klient.docx, .final.docx lub .final.pdf',
        keywords: 'eksportuj klient final pdf docx',
        disabled: isRedlinePreview,
        onSelect: () => setShowExportModal(true),
      },
      {
        id: 'mcp-connect',
        label: 'Połączenie z asystentem AI (MCP)',
        description: 'Konfiguracja klienta MCP i dziennik sesji',
        keywords: 'połączenie asystent mcp konfiguracja dziennik',
        onSelect: () => setShowMcpModal(true),
      },
      {
        id: 'mode-review',
        label: 'Tryb pracy: Recenzja umowy',
        description: 'Edycje zapisują się jako Track Changes',
        keywords: 'tryb recenzja track changes',
        disabled: isRedlinePreview,
        active: model?.mode === 'review',
        onSelect: () => {
          void handleChangeMode('review');
        },
      },
      {
        id: 'mode-draft',
        label: 'Tryb pracy: Własny projekt',
        description: 'Edycja bezpośrednia bez znaczników zmian',
        keywords: 'tryb własny projekt draft edycja',
        disabled: isRedlinePreview,
        active: model?.mode === 'draft',
        onSelect: () => {
          void handleChangeMode('draft');
        },
      },
      {
        id: 'toggle-sidebar',
        label: sidebarOpen ? 'Zwiń panel zmian' : 'Rozwiń panel zmian',
        description: 'Prawy panel propozycji zmian i audytu',
        keywords: 'panel boczny zmiany inspektor',
        onSelect: () => {
          autoCollapsedSidebarForCommentsRef.current = false;
          setSidebarOpen((v) => !v);
        },
      },
      {
        id: 'toggle-theme',
        label: isDarkTheme ? 'Przełącz na jasny wygląd' : 'Przełącz na ciemny wygląd',
        description: 'Zmień motyw interfejsu (kartka dokumentu pozostaje biała)',
        keywords: 'motyw temat wygląd ciemny jasny dark light theme',
        onSelect: handleToggleTheme,
      },
      {
        id: 'shortcuts-help',
        label: 'Skróty klawiaturowe',
        description: 'Lista skrótów nawigacji i decyzji (J, K, A, R, /, ⌘K)',
        shortcut: '?',
        keywords: 'skróty klawiaturowe pomoc',
        onSelect: () => reviewFlow.openShortcutsHelp(),
      },
    ];
    return items;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [formattingOpen, outlineOpen, isRedlinePreview, ui, isSaving, model?.mode, sidebarOpen, isDarkTheme, handleToggleTheme]);

  if (loading) {
    return (
      <div className="h-screen flex items-center justify-center bg-chrome text-ui text-muted">
        Łączenie z lokalnym Hubem TropWord…
      </div>
    );
  }

  if (loadError || !model || !snapshot) {
    return (
      <div className="h-screen flex items-center justify-center bg-chrome p-6">
        <div className="max-w-md w-full bg-card border border-rule rounded-[12px] shadow-dialog p-6 space-y-3">
          <h1 className="text-dialog-title font-medium text-heading">Nie można uruchomić sesji</h1>
          <p className="text-ui text-muted">
            {loadError || 'Brak otwartego dokumentu w katalogu roboczym.'}
          </p>
          <button
            type="button"
            onClick={() => window.location.reload()}
            className="px-3 py-2 text-ui font-medium action-primary"
          >
            Odśwież sesję
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="h-screen flex flex-col overflow-hidden bg-chrome">
      <TopBar
        fileName={redlinePreview ? redlinePreview.fileName : model.fileName}
        mode={model.mode}
        wsConnected={wsConnected}
        folioSync={redlinePreview || ui !== 'folio' ? null : folioSync}
        isSaving={isSaving}
        isComparing={isComparing}
        isRedlinePreview={isRedlinePreview}
        outlineOpen={outlineOpen}
        formattingOpen={formattingOpen}
        sidebarOpen={sidebarOpen}
        openChangeCount={
          redlinePreview
            ? redlinePreview.trackedChanges.length
            : collapseCompanionParagraphMarks(snapshot.trackedChanges).length
        }
        isDarkTheme={isDarkTheme}
        onOpenDocPicker={handleOpenDocPicker}
        onChangeMode={handleChangeMode}
        onToggleOutline={ui === 'folio' ? handleToggleOutline : undefined}
        onToggleFormatting={ui === 'folio' ? handleToggleFormatting : undefined}
        onOpenMcpModal={handleOpenMcpModal}
        onOpenCompareModal={handleOpenCompareModalClick}
        onSaveWorkingCopy={handleSaveWorkingCopy}
        onOpenExportModal={handleOpenExportModal}
        onOpenCommandPalette={handleOpenCommandPalette}
        onOpenShortcutsHelp={reviewFlow.openShortcutsHelp}
        onToggleTheme={handleToggleTheme}
        onToggleSidebar={handleToggleSidebar}
      />

      {redlinePreview && (
        <div
          role="region"
          aria-label="Podgląd porównania tylko do odczytu"
          data-testid="redline-preview-banner"
          className="shrink-0 px-4 lg:px-6 py-2 text-label flex flex-wrap items-center justify-between gap-3 border-b bg-check-soft text-check border-check-strong"
        >
          <div className="flex items-center gap-2 min-w-0">
            <Eye className="w-4 h-4 shrink-0" aria-hidden="true" />
            <span className="min-w-0">
              {`Podgląd porównania (tylko do odczytu): ${redlinePreview.fileName} — plik nie jest edytowany ani nie tworzy kopii roboczej.`}
            </span>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <a
              href={redlinePreview.downloadUrl}
              download={redlinePreview.fileName}
              className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper text-ink border border-check-strong transition-colors"
            >
              <Download className="w-3.5 h-3.5" aria-hidden="true" />
              <span>Pobierz</span>
            </a>
            <button
              type="button"
              data-testid="exit-redline-preview-btn"
              onClick={handleExitRedlinePreview}
              className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-meta font-medium action-primary transition-colors"
            >
              <ArrowLeft className="w-3.5 h-3.5" aria-hidden="true" />
              <span>Wróć do dokumentu roboczego</span>
            </button>
          </div>
        </div>
      )}

      {connectionState !== 'connected' && (
        <div role="status" data-testid="hub-connection" className="shrink-0 px-4 lg:px-6 py-2 text-label border-b border-danger-strong bg-danger-soft text-danger">
          {connectionState === 'session-lost'
            ? SESSION_LOST_MESSAGE
            : 'Brak połączenia z Hubem TropWord; ponawiam połączenie i uwierzytelnienie. Zmiany z okna zapiszą się po odzyskaniu połączenia.'}
        </div>
      )}

      {connectingDropped > 0 && (
        <div role="alert" data-testid="connecting-dropped-input" className="shrink-0 px-4 lg:px-6 py-2 text-label flex flex-wrap items-center justify-between gap-3 border-b bg-danger-soft text-danger border-danger-strong">
          <span className="min-w-0 flex-1">{CONNECTING_DROPPED_MESSAGE(connectingDropped)}</span>
          <button type="button" className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 transition-colors" onClick={() => setConnectingDropped(0)}>Rozumiem</button>
        </div>
      )}

      {switchDropped > 0 && (
        <div role="alert" data-testid="switch-dropped-input" className="shrink-0 px-4 lg:px-6 py-2 text-label flex flex-wrap items-center justify-between gap-3 border-b bg-danger-soft text-danger border-danger-strong">
          <span className="min-w-0 flex-1">{SWITCH_DROPPED_MESSAGE(switchDropped)}</span>
          <button type="button" className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 transition-colors" onClick={() => setSwitchDropped(0)}>Rozumiem</button>
        </div>
      )}

      {/* R4g D10: a package with unusual namespace prefixes is announced at opening, with the sentence the export refuses with */}
      {!redlinePreview && snapshot?.namespaceWarning && (
        <div role="alert" data-testid="namespace-warning" className="shrink-0 px-4 lg:px-6 py-2 text-label border-b bg-danger-soft text-danger border-danger-strong">
          {snapshot.namespaceWarning}
        </div>
      )}

      {/* R-WC2: X.asystent.docx differed from sidecar workingSha256 on load; metadata was re-paired by content fingerprint */}
      {!redlinePreview && snapshot?.externalWorkingCopyWarning && (
        <div
          role="alert"
          data-testid="external-working-copy-warning"
          className={`shrink-0 px-4 lg:px-6 py-2 text-label border-b ${
            snapshot.externalWorkingCopyWarning.flaggedChangeIds.length > 0
              ? 'bg-danger-soft text-danger border-danger-strong'
              : 'bg-check-soft text-check border-check-strong'
          }`}
        >
          {snapshot.externalWorkingCopyWarning.message}
        </div>
      )}

      {/* R-WC5 (G4): suspected default editor aliases (e.g. WordCraft User) or variants of lawyer's name */}
      {!redlinePreview && snapshot?.authorAliasWarnings && snapshot.authorAliasWarnings.length > 0 && (
        <div
          role="region"
          aria-label="Ostrzeżenie o aliasach autora"
          data-testid="author-alias-warning"
          className="shrink-0 px-4 lg:px-6 py-2 text-label border-b bg-check-soft text-check border-check-strong space-y-1.5"
        >
          {snapshot.authorAliasWarnings.map((warning) => (
            <div key={warning.alias} className="flex flex-wrap items-center justify-between gap-2">
              <span className="min-w-0 flex-1">{warning.message}</span>
              <button
                type="button"
                data-testid="confirm-author-alias-btn"
                data-alias={warning.alias}
                disabled={busyAlias !== null}
                onClick={() => void handleSetAuthorAlias(warning.alias, true).catch(() => undefined)}
                className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-check-strong shrink-0 disabled:opacity-50 transition-colors"
              >
                {busyAlias === warning.alias
                  ? 'Zapisywanie…'
                  : `Traktuj „${warning.alias}” jako własnego autora`}
              </button>
            </div>
          ))}
        </div>
      )}

      {/* R-WC1 / R-WC3: external disk change to X.docx or X.asystent.docx with reload, compare-disk and save-copy */}
      {!redlinePreview && externalChange && (
        <div role="alert" data-testid="external-change-banner" className="shrink-0 px-4 lg:px-6 py-2 text-label flex flex-wrap items-center gap-2.5 border-b bg-danger-soft text-danger border-danger-strong">
          <span className="min-w-0 flex-1">{externalChange.message}</span>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              disabled={isReloading || isSavingCopy}
              onClick={() => void handleReloadFromDisk(false)}
              className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 disabled:opacity-50 transition-colors"
            >
              {isReloading ? 'Przeładowywanie…' : 'Przeładuj z dysku'}
            </button>
            {externalChange.change !== 'removed' && (
              <button
                type="button"
                disabled={isReloading || isComparing || isSavingCopy}
                onClick={() => void handleCompareWithDisk()}
                className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 disabled:opacity-50 transition-colors"
              >
                {isComparing && diskCompare ? 'Porównywanie…' : 'Porównaj z wersją na dysku (redline)'}
              </button>
            )}
            <button
              type="button"
              disabled={isReloading || isSavingCopy}
              onClick={() => void handleSaveSessionAsCopy()}
              className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 disabled:opacity-50 transition-colors"
            >
              {isSavingCopy ? 'Zapisywanie kopii…' : 'Zignoruj i zapisz jako kopię'}
            </button>
          </div>
        </div>
      )}

      {/* High-contrast top banner ONLY for error notices (suppressed when duplicate of external-change-banner); info notices float inside canvas */}
      {notice &&
        notice.kind === 'error' &&
        !(
          !redlinePreview &&
          externalChange &&
          /zmienił się na dysku poza TropWord|usunięty z dysku/i.test(notice.message)
        ) && (
          <div
            role="status"
            className="shrink-0 px-4 lg:px-6 py-2 text-label flex items-start justify-between gap-3 border-b bg-danger-soft text-danger border-danger-strong"
          >
            <div className="flex items-start gap-2 min-w-0">
              <AlertCircle className="w-3.5 h-3.5 shrink-0 mt-0.5 text-danger" aria-hidden="true" />
              <span className="leading-snug break-words">{notice.message}</span>
            </div>
            <button
              type="button"
              onClick={() => setNotice(null)}
              aria-label="Zamknij komunikat"
              className="p-1 rounded-ui hover:bg-danger-strong/50 shrink-0 transition-colors"
            >
              <X className="w-3.5 h-3.5" aria-hidden="true" />
            </button>
          </div>
        )}

      {/* Main Split Workbench: A4 Document Canvas + Collapsible Right Inspector (isolated at z-10 so TopBar z-40 menus always paint above Folio's internal z-50 toolbar, while modals stay z-50 above TopBar) */}
      <div className="relative z-10 isolate flex-1 min-h-0 flex flex-col lg:flex-row overflow-hidden">
        <div className="relative flex-1 min-w-0 min-h-0 flex flex-col overflow-hidden">
          {redlinePreview ? (
            <Suspense fallback={<div className="flex-1 p-6 text-label text-muted">Wczytywanie podglądu porównania…</div>}>
              <RedlinePreviewView
                key={redlinePreview.bytesUrl}
                ref={redlinePreviewRef}
                fileName={redlinePreview.fileName}
                bytesUrl={redlinePreview.bytesUrl}
                onNotice={notify}
              />
            </Suspense>
          ) : ui === 'folio' ? (
            <Suspense fallback={<div className="flex-1 p-6 text-label">Wczytywanie edytora…</div>}>
              <FolioDocumentView
                key={`${model.docId}:${reloadNonce}`}
                ref={folioRef}
                docId={model.docId}
                mode={model.mode}
                lawyerAuthor={defaultAuthor}
                outlineOpen={outlineOpen}
                formattingOpen={formattingOpen}
                commentCount={snapshot.comments.length}
                activeRevisionIds={activeRevisionIds}
                onSelectRevisionFromPage={handleSelectRevisionFromPage}
                onNotice={notify}
                onInputGuard={handleInputGuard}
                onCommentsSidebarSurfaceChange={handleCommentsSidebarSurfaceChange}
                onSyncStatusChange={setFolioSync}
              />
            </Suspense>
          ) : (
            <Suspense fallback={<div className="flex-1 p-6 text-label">Wczytywanie…</div>}>
            <DocumentSheet
              model={model}
              lawyerAuthor={defaultAuthor}
              highlightedAnchorId={highlightedAnchorId}
              activeChangeId={activeChangeId}
              onSelectChange={setActiveChangeId}
              onAcceptChange={handleAcceptChange}
              onRejectChange={handleRejectChange}
              onManualEdit={handleManualEdit}
              onInsertClause={handleInsertClause}
              onReplyComment={handleReplyComment}
              onAddComment={handleAddComment}
              onResolveComment={handleResolveComment}
              onApplyTypography={handleApplyTypography}
            />
            </Suspense>
          )}

          {/* Floating bottom-center info toast inside canvas column (0px layout shift, strictly above Canvas Micro-Pill) */}
          {notice && notice.kind === 'info' && (
            <div
              role="status"
              data-testid="info-toast"
              className="absolute bottom-14 left-1/2 -translate-x-1/2 z-50 max-w-[min(480px,calc(100%-2rem))] bg-tooltip text-on-tooltip border border-white/10 rounded-full shadow-dialog px-3.5 py-2 text-label flex items-center gap-2.5"
            >
              <CheckCircle2 className="w-3.5 h-3.5 shrink-0 text-confirm-dot" aria-hidden="true" />
              <span className="truncate">{notice.message}</span>
              <button
                type="button"
                onClick={() => setNotice(null)}
                aria-label="Zamknij komunikat"
                className="p-0.5 rounded-full opacity-75 hover:opacity-100 shrink-0 transition-opacity"
              >
                <X className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
            </div>
          )}
        </div>

        {sidebarOpen && (
          <>
            <div
              data-testid="inspector-resize-handle"
              role="separator"
              aria-orientation="vertical"
              aria-label="Szerokość panelu bocznego"
              aria-valuemin={INSPECTOR_WIDTH_MIN}
              aria-valuemax={INSPECTOR_WIDTH_MAX}
              aria-valuenow={inspectorWidth}
              tabIndex={0}
              data-dragging={isResizingInspector ? 'true' : 'false'}
              title="Przeciągnij, aby zmienić szerokość panelu (podwójne kliknięcie przywraca domyślną)"
              className="hidden lg:block inspector-split"
              onPointerDown={(e) => {
                if (e.button !== 0) return;
                e.preventDefault();
                inspectorDragRef.current = { startX: e.clientX, startWidth: inspectorWidth };
                setIsResizingInspector(true);
                try {
                  e.currentTarget.setPointerCapture(e.pointerId);
                } catch {
                  // Synthetic mouse events in tests may not support pointer capture.
                }
              }}
              onDoubleClick={() => updateInspectorWidth(INSPECTOR_WIDTH_DEFAULT)}
              onKeyDown={(e) => {
                if (e.key === 'ArrowLeft') {
                  e.preventDefault();
                  updateInspectorWidth(inspectorWidth + INSPECTOR_WIDTH_STEP);
                } else if (e.key === 'ArrowRight') {
                  e.preventDefault();
                  updateInspectorWidth(inspectorWidth - INSPECTOR_WIDTH_STEP);
                } else if (e.key === 'Home') {
                  e.preventDefault();
                  updateInspectorWidth(INSPECTOR_WIDTH_MIN);
                } else if (e.key === 'End') {
                  e.preventDefault();
                  updateInspectorWidth(INSPECTOR_WIDTH_MAX);
                }
              }}
            />
            {redlinePreview ? (
              <RedlinePreviewPanel
                fileName={redlinePreview.fileName}
                trackedChanges={redlinePreview.trackedChanges}
                comments={redlinePreview.comments}
                activeChangeId={redlineActiveChangeId}
                shortcutsDisabled={showExportModal || showCompareModal || showMcpModal || showDocPicker || showNewDocModal || showCommandPalette}
                onJumpToAnchor={handleJumpToRedlineAnchor}
                width={inspectorWidth}
              />
            ) : (
              <InspectorPanel
                trackedChanges={snapshot.trackedChanges}
                comments={snapshot.comments}
                audit={audit}
                activeTab={inspectorTab}
                activeChangeId={activeChangeId}
                isAuditing={isAuditing}
                onChangeTab={setInspectorTab}
                onJumpToAnchor={handleJumpToAnchor}
                onAcceptChange={handleAcceptChange}
                onRejectChange={handleRejectChange}
                onAcceptAllAi={handleAcceptAllAi}
                isAcceptingAllAi={isAcceptingAllAi}
                onRunAudit={handleRunAudit}
                onResolveComment={handleResolveComment}
                onDeleteAssistantThread={handleDeleteAssistantThread}
                onSetCommentInternal={handleSetCommentInternal}
                lostInternalMarks={snapshot?.lostInternalMarks}
                lawyerAuthor={defaultAuthor}
                confirmedAuthorAliases={snapshot?.confirmedAuthorAliases}
                filterFocusNonce={filterFocusNonce}
                width={inspectorWidth}
                exportInfo={handoffExportInfo}
                onOpenExportModal={handleOpenExportModal}
                editorHasFocus={editorHasFocus}
                {...reviewFlow.inspectorProps}
              />
            )}
          </>
        )}
      </div>

      {/* Modals (the heavy ones are lazy chunks, loaded when first opened) */}
      <Suspense fallback={null}>
      {showExportModal && (
        <ExportClientModal
          fileName={model.fileName}
          defaultAuthor={defaultAuthor}
          openVerificationFlags={audit?.summary.openVerificationFlags ?? 0}
          trackedChanges={snapshot.trackedChanges}
          comments={snapshot.comments}
          clientExportBlockers={snapshot.clientExportBlockers}
          cleanExportBlockers={snapshot.cleanExportBlockers}
          clientExportBlockersWithComments={snapshot.clientExportBlockersWithComments}
          hiddenText={snapshot.hiddenText}
          authorAliasWarnings={snapshot.authorAliasWarnings}
          confirmedAuthorAliases={snapshot.confirmedAuthorAliases}
          missingFonts={snapshot.missingFonts}
          assistantCommentCount={snapshot.assistantComments}
          exportListsReady={snapshot.exportInfoRevision === snapshot.docRevision}
          docRevision={snapshot.docRevision}
          onClose={() => setShowExportModal(false)}
          onExport={handleExportForClient}
          onExportPdf={handleExportPdf}
          onConfirmAuthorAlias={handleSetAuthorAlias}
          onAcceptChange={handleAcceptChange}
          onRejectChange={handleRejectChange}
          onAcceptAllByAuthor={handleAcceptAllByAuthor}
          onRejectAllByAuthor={handleRejectAllByAuthor}
        />
      )}

      {showCompareModal && (
        <CompareVersionsModal
          files={workspaceFiles}
          left={compareLeft}
          right={compareRight}
          leftPolicy={compareLeftPolicy}
          rightPolicy={compareRightPolicy}
          overwrite={compareOverwrite}
          isComparing={isComparing}
          result={compareResult}
          error={compareError}
          diskCompare={diskCompare}
          onChangeLeft={(value) => {
            setCompareLeft(value);
            resetCompareOutcome();
          }}
          onChangeRight={(value) => {
            setCompareRight(value);
            resetCompareOutcome();
          }}
          onChangeLeftPolicy={setCompareLeftPolicy}
          onChangeRightPolicy={setCompareRightPolicy}
          onChangeOverwrite={setCompareOverwrite}
          onSubmit={() => {
            void handleRunCompare();
          }}
          isOpeningRedline={isOpeningRedline}
          onOpenRedlinePreview={(fileName) => {
            void handleOpenRedlinePreview(fileName).catch(() => undefined);
          }}
          onClose={() => {
            setShowCompareModal(false);
            if (diskCompare) {
              compareSeq.current += 1;
              setDiskCompare(null);
              resetCompareOutcome();
              setIsComparing(false);
            }
          }}
        />
      )}

      {showMcpModal && (
        <McpConnectModal
          docId={model.docId}
          workspaceDir={workspaceDir}
          defaultAuthor={defaultAuthor}
          logs={logs}
          onClose={() => setShowMcpModal(false)}
          onExecuteTool={handleExecuteMcpTool}
        />
      )}

      {showDocPicker && (
        <DocumentPickerModal
          files={workspaceFiles}
          redlineFiles={redlineFiles}
          currentFileName={model.fileName}
          activeRedlineFileName={redlinePreview?.fileName ?? null}
          workspaceDir={workspaceDir}
          onClose={() => setShowDocPicker(false)}
          onNewDocument={() => {
            setShowDocPicker(false);
            setShowNewDocModal(true);
          }}
          onOpenRedlinePreview={(relPath) => handleOpenRedlinePreview(relPath)}
          onOpenFile={(relPath) => switchDocument(() => hubClient.openDocument(relPath, 'review'), (opened) => {
            redlineSeq.current += 1;
            setRedlinePreview(null);
            setRedlineActiveChangeId(null);
            setExternalChange(opened.externalChange ?? null);
            applyDocState(opened);
            setLogs(opened.logs ?? []);
            setActiveChangeId(null);
            notify(`Otwarto dokument: ${opened.model.fileName}`);
          })}
          onUploadFile={(file) => switchDocument(() => hubClient.uploadDocx(file), (uploaded) => {
            redlineSeq.current += 1;
            setRedlinePreview(null);
            setRedlineActiveChangeId(null);
            setExternalChange(null);
            applyDocState(uploaded);
            setLogs(uploaded.logs ?? []);
            setActiveChangeId(null);
            void refreshWorkspaceList();
            notify(`Wgrano i otwarto plik: ${uploaded.model.fileName}`);
          })}
          onResetCurrent={() => switchDocument(() => hubClient.resetToOriginal(model.docId), (reset) => {
            redlineSeq.current += 1;
            setRedlinePreview(null);
            setRedlineActiveChangeId(null);
            setExternalChange(null);
            applyDocState(reset);
            setLogs(reset.logs ?? []);
            setActiveChangeId(null);
            setReloadNonce((n) => n + 1);
            notify('Przywrócono stan z pliku oryginalnego (read-only).');
          })}
        />
      )}
      {showNewDocModal && (
        <NewDocumentModal
          existingFileNames={workspaceFiles.map((f) => f.fileName)}
          onClose={() => setShowNewDocModal(false)}
          onCreate={(input) => switchDocument(() => hubClient.createDocument(input), (created) => {
            redlineSeq.current += 1;
            setRedlinePreview(null);
            setRedlineActiveChangeId(null);
            setExternalChange(null);
            applyDocState(created);
            setLogs(created.logs ?? []);
            setActiveChangeId(null);
            setFormattingOpen(true);
            void refreshWorkspaceList();
            notify(`Utworzono i otwarto w trybie Własny projekt: ${created.model.fileName}`);
          })}
        />
      )}
      {reviewFlow.showShortcutsHelp && (
        <ShortcutsHelpModal onClose={reviewFlow.closeShortcutsHelp} />
      )}
      {showCommandPalette && (
        <CommandPaletteModal
          items={commandPaletteItems}
          onClose={() => setShowCommandPalette(false)}
        />
      )}
      </Suspense>
    </div>
  );
}
