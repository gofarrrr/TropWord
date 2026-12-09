/**
 * R3o B2 / R3p B2: the lawyer's input held during an assistant operation, and typing it back (FolioDocumentView).
 *
 * Each held input remembers where it was typed (HeldTarget: the paragraph's paraId, the selection in it, the text
 * before and inside the selection). When the hold ends, every target is checked against the document as it is when the
 * replay starts (the assistant's change is installed by then): a target whose paragraph or text changed is not typed
 * anywhere, its text is returned as `lost` (shown for copying). R3p: the replay's own edits move later targets, so each
 * target is mapped through every change the replay made before it (a ProseMirror-style position map from the document
 * before and after each typed batch). Two batches typed at two places of one unchanged paragraph both land.
 * A selection across paragraphs is not remembered (its text is shown for copying).
 * Browser-free except for the injected `io` (paste and key events), so it is tested in node with a real ProseMirror state.
 */
import type { Node as PmNode } from 'prosemirror-model';
import { TextSelection, type EditorState, type Transaction } from 'prosemirror-state';

/** One held input: text (typed back as pasted plain text) or a key (typed back as a key event). */
export type HeldInput = { text: string } | { key: KeyboardEventInit };
export interface HeldTarget { paraId: string; from: number; to: number; prefix: string; selected: string }
export interface HeldItem { input: HeldInput; at: HeldTarget | null }

export interface ReplayView {
  state: EditorState;
  dispatch(tr: Transaction): void;
  focus(): void;
}
export interface ReplayIo {
  /** Types `text` at the selection as the lawyer's input (a paste event in the window). */
  typeText(view: ReplayView, text: string): void;
  /** Presses a key at the selection as the lawyer's input (a keydown event in the window). */
  pressKey(view: ReplayView, key: KeyboardEventInit): void;
}

export function targetOf(view: { state: EditorState }): HeldTarget | null {
  const { selection } = view.state;
  const { $from, $to } = selection;
  for (let depth = $from.depth; depth > 0; depth--) {
    const node = $from.node(depth);
    if (!node.isTextblock || !node.attrs.paraId) continue;
    if ($to.depth < depth || $to.node(depth) !== node) return null; // a selection across paragraphs
    const start = $from.start(depth);
    const from = selection.from - start;
    const to = selection.to - start;
    return { paraId: node.attrs.paraId as string, from, to, prefix: node.textBetween(0, from, '\n', ' '), selected: node.textBetween(from, to, '\n', ' ') };
  }
  return null;
}

export const sameTarget = (a: HeldTarget | null, b: HeldTarget | null) => !!a && !!b && a.paraId === b.paraId && a.from === b.from && a.to === b.to && a.prefix === b.prefix;

function paragraphIn(doc: PmNode, paraId: string): { node: PmNode; start: number } | null {
  let found: { node: PmNode; start: number } | null = null;
  doc.descendants((node, pos) => {
    if (found) return false;
    if (node.isTextblock && node.attrs.paraId === paraId) {
      found = { node, start: pos + 1 };
      return false;
    }
    return true;
  });
  return found;
}

/** The change between two documents as one replaced range: maps a position of `before` to `after` (null inside it). */
function changeOf(before: PmNode, after: PmNode): (pos: number) => number | null {
  const start = before.content.findDiffStart(after.content);
  if (start === null) return (pos) => pos;
  const end = before.content.findDiffEnd(after.content) ?? { a: before.content.size, b: after.content.size };
  let { a: endA, b: endB } = end;
  const overlap = start - Math.min(endA, endB);
  if (overlap > 0) {
    endA += overlap;
    endB += overlap;
  }
  return (pos) => (pos <= start && pos < endA ? pos : pos >= endA ? pos + (endB - endA) : null);
}

/**
 * Types the held items back. Returns the texts that could not be placed (`lost`) and the number of keys or inputs that
 * changed nothing or could not be placed (`refused`).
 */
export function replayHeld(view: ReplayView, items: HeldItem[], io: ReplayIo): { lost: string[]; refused: number } {
  const startDoc = view.state.doc;
  const maps: Array<(pos: number) => number | null> = [];
  const lost: string[] = [];
  let refused = 0;

  const place = (at: HeldTarget | null): boolean => {
    if (!at) return false;
    const para = paragraphIn(startDoc, at.paraId);
    if (!para || at.to > para.node.content.size) return false;
    if (para.node.textBetween(0, at.from, '\n', ' ') !== at.prefix || para.node.textBetween(at.from, at.to, '\n', ' ') !== at.selected) return false;
    let from: number | null = para.start + at.from;
    let to: number | null = para.start + at.to;
    for (const map of maps) {
      from = from === null ? null : map(from);
      to = to === null ? null : map(to);
    }
    const doc = view.state.doc;
    if (from === null || to === null || to > doc.content.size) return false;
    try {
      const $from = doc.resolve(from);
      const $to = doc.resolve(to);
      if (!$from.parent.isTextblock || $from.parent !== $to.parent) return false;
      view.focus();
      view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, from, to)));
      return true;
    } catch {
      return false;
    }
  };
  const track = (before: PmNode) => {
    if (view.state.doc !== before) maps.push(changeOf(before, view.state.doc));
  };

  let batch: HeldTarget | null = null;
  let placed = false;
  let text = '';
  const typeText = () => {
    if (!text) return;
    if (!placed) lost.push(text);
    else {
      const before = view.state.doc;
      io.typeText(view, text);
      if (view.state.doc === before) lost.push(text);
      track(before);
    }
    text = '';
  };
  for (const item of items) {
    if (!sameTarget(item.at, batch) || item.at === null) {
      typeText();
      batch = item.at;
      placed = place(item.at);
    }
    if ('text' in item.input) {
      text += item.input.text;
      continue;
    }
    typeText();
    if (!placed) {
      refused += 1;
      continue;
    }
    const { doc, selection, storedMarks } = view.state;
    io.pressKey(view, item.input.key);
    const now = view.state;
    if (doc === now.doc && selection === now.selection && storedMarks === now.storedMarks) refused += 1;
    track(doc);
  }
  typeText();
  return { lost, refused };
}

/** The texts of held items (what the lawyer typed), for showing them when they cannot be typed. */
export const heldTexts = (items: HeldItem[]): string[] => items.flatMap((item) => ('text' in item.input ? [item.input.text] : []));

/**
 * R3p-B1b: the held text shown for copying after `texts` are added. The window's own list is the source of truth;
 * sessionStorage only mirrors it (it can be refused or empty in a private window, or hold text written at page hide
 * that the list does not show yet). Both lists only grow until the lawyer dismisses them, so the longer one is kept.
 */
export function withUnplaced(shown: readonly string[], stored: readonly string[], texts: readonly string[]): string[] {
  const base = stored.length > shown.length ? stored : shown;
  return [...base, ...texts];
}
