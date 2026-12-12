/**
 * PR4: client-side gate for document state updates.
 *
 * The window receives the same `{ model, snapshot, audit }` twice after its own operation: once in the HTTP answer and
 * once as the WebSocket `doc:state` event (in either order). The hub stamps every `doc:state` with a per-document,
 * monotonic `stateSeq` and the `hubEpoch` of its process; the HTTP answer carries the stamp of the same emission.
 * The gate applies an update only when it is newer than the last one applied, so duplicates and stale out-of-order
 * answers do not re-render the document.
 *
 * Rules (an update is APPLIED when any holds):
 *   - nothing was applied yet, or the document changed (`docId`);
 *   - the hub restarted (`hubEpoch` differs: its `stateSeq` starts again from 1);
 *   - the update is untagged (`stateSeq` absent: an older hub or a state that was never emitted);
 *   - no `stateSeq` was seen yet for this document, or `incoming.stateSeq > lastSeq`.
 * Otherwise (`===` duplicate, `<` stale) it is DROPPED.
 *
 * Never deduplicate by `docRevision`: `setWorkMode` emits a new state without bumping it.
 */

export interface DocStateStamp {
  docId: string;
  stateSeq?: number;
  hubEpoch?: string;
}

export interface DocStateGateState {
  docId: string;
  hubEpoch?: string;
  lastSeq?: number;
}

export function shouldApplyDocState(prev: DocStateGateState | null | undefined, incoming: DocStateStamp): boolean {
  if (!prev) return true;
  if (prev.docId !== incoming.docId) return true;
  if (incoming.hubEpoch !== undefined && prev.hubEpoch !== undefined && incoming.hubEpoch !== prev.hubEpoch) return true;
  if (incoming.stateSeq === undefined) return true;
  if (prev.lastSeq === undefined) return true;
  return incoming.stateSeq > prev.lastSeq;
}

/** The gate state after `incoming` was applied (call only when `shouldApplyDocState` said so). */
export function nextDocStateGateState(prev: DocStateGateState | null | undefined, incoming: DocStateStamp): DocStateGateState {
  const sameDoc = Boolean(prev && prev.docId === incoming.docId);
  const epochChanged =
    sameDoc && incoming.hubEpoch !== undefined && prev!.hubEpoch !== undefined && incoming.hubEpoch !== prev!.hubEpoch;
  const keep = sameDoc && !epochChanged;
  return {
    docId: incoming.docId,
    hubEpoch: incoming.hubEpoch ?? (keep ? prev!.hubEpoch : undefined),
    // An untagged update keeps the last known sequence number, so an older tagged update is still dropped after it.
    lastSeq: incoming.stateSeq ?? (keep ? prev!.lastSeq : undefined),
  };
}

export interface DocStateGate {
  /** True when the update must be applied; the gate then remembers it. False = duplicate or stale, drop it. */
  offer(incoming: DocStateStamp): boolean;
  /** The last applied stamp (tests, diagnostics). */
  peek(): DocStateGateState | null;
  /** Forget everything (next update is always applied). */
  reset(): void;
}

export function createDocStateGate(): DocStateGate {
  let state: DocStateGateState | null = null;
  return {
    offer(incoming) {
      if (!shouldApplyDocState(state, incoming)) return false;
      state = nextDocStateGateState(state, incoming);
      return true;
    },
    peek: () => (state ? { ...state } : null),
    reset() {
      state = null;
    },
  };
}
