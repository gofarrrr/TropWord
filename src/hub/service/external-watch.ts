import fs from 'node:fs';
import path from 'node:path';
import type { ExternalChangeNotice } from '../../core/types';
import {
  externalChangeMessage,
  inspectExternalChange,
  stampFile,
  type ExternalChangeOperation,
  type FileStamp,
} from '../editor-sync';
import { ExternalChangeError } from '../hub-errors';
import type { HubHost } from './hub-host';

export type DocFileStamps = { original: FileStamp | null; working: FileStamp | null };

export interface ExternalWatchOptions {
  watchDebounceMs?: number;
  enableDiskWatch?: boolean;
}

/**
 * PR10: R3 / A4 / R-WC1 / R-WC3 external file-change detection, extracted from `LexDocxHubService`:
 * disk stamps of the original and the working copy, passive directory watchers with debounce, and
 * `doc:external_change` events. Sessions, events and the closed flag are read through the hub host.
 */
export class ExternalWatch {
  /** R3 / A4: size, mtime and sha256 of the original and the working copy at the hub's last read or write. */
  private fileStamps = new Map<string, DocFileStamps>();
  /** R-WC3 (G2): passive directory watchers (ref-counted by open docIds), debounce timers and dedup keys. */
  private readonly watchDebounceMs: number;
  private readonly enableDiskWatch: boolean;
  private dirWatchers = new Map<string, { watcher: fs.FSWatcher; docIds: Set<string> }>();
  private watchTimers = new Map<string, ReturnType<typeof setTimeout>>();
  private lastEmittedExternalKey = new Map<string, string>();

  constructor(private readonly host: HubHost, options: ExternalWatchOptions = {}) {
    this.watchDebounceMs =
      typeof options.watchDebounceMs === 'number' && Number.isFinite(options.watchDebounceMs) && options.watchDebounceMs >= 0
        ? options.watchDebounceMs
        : 300;
    this.enableDiskWatch = options.enableDiskWatch !== false;
  }

  /** The disk stamps recorded for a document at the hub's last read or write (undefined before the first one). */
  stampsOf(docId: string): DocFileStamps | undefined {
    return this.fileStamps.get(docId);
  }

  /** R-WC3: clears every debounce timer and closes every directory watcher (hub shutdown). */
  dispose(): void {
    for (const timer of this.watchTimers.values()) clearTimeout(timer);
    this.watchTimers.clear();
    for (const entry of this.dirWatchers.values()) {
      try {
        entry.watcher.close();
      } catch {
        // Ignore watcher close error on shutdown
      }
    }
    this.dirWatchers.clear();
  }

  recordFileStamps(
    docId: string,
    originalPath: string,
    workingPath: string,
    precomputed?: { original: FileStamp | null; working: FileStamp | null },
  ): void {
    this.fileStamps.set(
      docId,
      precomputed ?? { original: stampFile(originalPath), working: stampFile(workingPath) },
    );
    this.lastEmittedExternalKey.delete(docId);
    this.ensureWatching(docId, originalPath);
  }

  /** R-WC3 review #2: refreshes only the working-copy stamp after writeVerifiedCopy so any concurrent X.docx edit stays detectable. */
  recordWorkingStamp(docId: string, originalPath: string, workingPath: string): void {
    const existing = this.fileStamps.get(docId);
    this.fileStamps.set(docId, {
      original: existing ? existing.original : stampFile(originalPath),
      working: stampFile(workingPath),
    });
    this.lastEmittedExternalKey.delete(docId);
    this.ensureWatching(docId, originalPath);
  }

  /** R-WC3 (G2): arms a lightweight, ref-counted directory fs.watch for an open document (unref'd so tests never hang). */
  private ensureWatching(docId: string, originalPath: string): void {
    if (!this.enableDiskWatch || this.host.isClosed()) return;
    const dir = path.dirname(originalPath);
    const existing = this.dirWatchers.get(dir);
    if (existing) {
      existing.docIds.add(docId);
      return;
    }
    try {
      const docIds = new Set<string>([docId]);
      const watcher = fs.watch(dir, () => {
        if (this.host.isClosed()) return;
        for (const watchedDocId of docIds) {
          this.scheduleWatchCheck(watchedDocId);
        }
      });
      watcher.unref();
      watcher.on('error', () => {
        try {
          watcher.close();
        } catch {
          // ignore
        }
        if (this.dirWatchers.get(dir)?.watcher === watcher) {
          this.dirWatchers.delete(dir);
        }
      });
      this.dirWatchers.set(dir, { watcher, docIds });
    } catch {
      // Platform or EMFILE fallback: active checks on open/active/save/export still protect all data.
    }
  }

  private scheduleWatchCheck(docId: string): void {
    if (this.host.isClosed()) return;
    const prev = this.watchTimers.get(docId);
    if (prev) clearTimeout(prev);
    const timer = setTimeout(() => {
      this.watchTimers.delete(docId);
      this.runWatchCheck(docId);
    }, this.watchDebounceMs);
    timer.unref();
    this.watchTimers.set(docId, timer);
  }

  private runWatchCheck(docId: string): void {
    if (this.host.isClosed()) return;
    const session = this.host.getSession(docId);
    if (!session) return;
    const model = session.projection;
    const changed = this.detectExternalChange(docId, model.originalPath, model.workingPath, 'watch');
    if (!changed) {
      this.lastEmittedExternalKey.delete(docId);
      return;
    }
    const dedupKey = `${changed.role}:${changed.change}:${changed.diskSha256 ?? 'removed'}`;
    if (this.lastEmittedExternalKey.get(docId) === dedupKey) return;
    this.lastEmittedExternalKey.set(docId, dedupKey);
    this.host.emit({ type: 'doc:external_change', docId, payload: changed });
  }

  /** R-WC3 (G2): on-demand check used when a browser refreshes or reconnects (`GET /api/documents/active`). */
  checkExternalChange(docId: string, operation: ExternalChangeOperation = 'open'): ExternalChangeNotice | null {
    const session = this.host.getSession(docId);
    if (!session) return null;
    const model = session.projection;
    return this.detectExternalChange(docId, model.originalPath, model.workingPath, operation);
  }

  /** R-WC1 / R-WC3: inspects recorded disk stamps for original and working copy and returns structured notice with diskSha256 when either moved. */
  detectExternalChange(
    docId: string,
    originalPath: string,
    workingPath: string,
    operation: ExternalChangeOperation = 'save',
  ): ExternalChangeNotice | null {
    const recorded = this.fileStamps.get(docId);
    if (!recorded) return null;
    const original = inspectExternalChange(originalPath, recorded.original);
    if (original) {
      return {
        fileName: path.basename(originalPath),
        role: 'oryginał',
        change: original.change,
        diskSha256: original.diskSha256,
        detectedAt: new Date().toISOString(),
        message: externalChangeMessage(originalPath, 'oryginał', original.change, operation),
      };
    }
    const working = inspectExternalChange(workingPath, recorded.working);
    if (working) {
      return {
        fileName: path.basename(workingPath),
        role: 'kopia robocza',
        change: working.change,
        diskSha256: working.diskSha256,
        detectedAt: new Date().toISOString(),
        message: externalChangeMessage(workingPath, 'kopia robocza', working.change, operation),
      };
    }
    return null;
  }

  /** A4 / R-WC1: refuses a write, export or reset when the original or the working copy changed on disk since the hub last read or wrote it. */
  assertNoExternalChange(
    docId: string,
    originalPath: string,
    workingPath: string,
    operation: ExternalChangeOperation = 'save',
  ): void {
    const changed = this.detectExternalChange(docId, originalPath, workingPath, operation);
    if (!changed) return;
    this.host.emit({ type: 'doc:external_change', docId, payload: changed });
    throw new ExternalChangeError(changed);
  }
}
