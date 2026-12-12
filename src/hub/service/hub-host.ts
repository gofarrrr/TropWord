import type { EngineSession } from '../../core/engine-session';
import type { SessionLogEntry } from '../../core/types';
import type { HubEvent } from '../hub-types';

/**
 * PR10: what the hub's collaborators (external-watch, compare-service) may read or call on `LexDocxHubService`.
 *
 * Every member is a live accessor or a call forwarded to the hub at call time: collaborators never keep a copy of
 * hub state or a bound reference to a hub method, so a method replaced on the hub instance at runtime (tests wrap
 * `enqueueForDoc`, for example) is the one that runs.
 */
export interface HubHost {
  readonly workspaceDir: string;
  readonly realWorkspaceDir: string;
  readonly defaultAuthor: string;
  /** False when the hub was started without a lawyer's name (`--author`). */
  readonly authorConfigured: boolean;
  /** True once `close()` has started: no new compare, preview or watch work may run. */
  isClosed(): boolean;
  getSession(docId: string): EngineSession | undefined;
  emit(event: HubEvent): void;
  enqueueForDoc<T>(docId: string, task: () => Promise<T>): Promise<T>;
  appendLog(docId: string, entry: Omit<SessionLogEntry, 'id' | 'timestamp'>): SessionLogEntry;
  resolveSandboxPath(inputPath: string, allowMissingFile?: boolean): string;
  resolveDerivedOutputPath(realOriginalPath: string, suffix: string): string;
  checkDerivedOutputTarget(outputPath: string): { exists: boolean; refusal?: string };
  sha256File(filePath: string): string;
}
