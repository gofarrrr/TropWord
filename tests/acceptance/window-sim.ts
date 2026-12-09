/**
 * R3: a stand-in for the folio window in node tests. The window (`DocxEditor` in suggesting mode) edits the
 * working-copy bytes as the lawyer and saves them; here folio-core does the same on the same bytes, so the hub
 * receives what a window would send: the lawyer's edits as tracked changes authored by the lawyer.
 */
import { FolioEngineSession } from '../../src/core/folio-engine-session';
import { validateProposeComment, validateProposeEdit } from '../../src/core/anchor-validator';
import type { EngineOpenMeta } from '../../src/core/engine-session';
import type { ProposeCommentInput } from '../../src/core/types';

const meta = (docRevision = 1): EngineOpenMeta => ({
  docId: 'okno', fileName: 'okno.docx', originalPath: '', workingPath: '', sessionPath: '', originalSha256: '',
  mode: 'review', docRevision, lastCheckpointAt: null,
});

async function windowSession(bytes: Uint8Array): Promise<FolioEngineSession> {
  return FolioEngineSession.open(bytes, meta());
}

/** The lawyer replaces `oldText` with `newText` in one paragraph (tracked, authored by `author`). */
export async function windowEdit(bytes: Uint8Array, anchorId: string, oldText: string, newText: string, author: string): Promise<Uint8Array> {
  const session = await windowSession(bytes);
  const validation = validateProposeEdit(session.projection, {
    docId: 'okno', anchorId, oldText, newText, reason: 'edycja w oknie', author,
  });
  if (!validation.ok) throw new Error(validation.reason);
  const result = await session.proposeEdit(validation.command);
  if (result.status !== 'applied') throw new Error(result.reason);
  return session.serialize();
}

/** What the folio window's own accept/reject would send (decision 2 forbids it; the hub must refuse it). */
export async function windowDecide(bytes: Uint8Array, changeId: string, action: 'accept' | 'reject', author: string): Promise<Uint8Array> {
  const session = await windowSession(bytes);
  const result = action === 'accept' ? await session.acceptChange(changeId, author) : await session.rejectChange(changeId, author);
  if (result.status !== 'applied') throw new Error(result.reason);
  return session.serialize();
}

/** R3n: the lawyer (or another person) adds a comment, or a reply (`replyToCommentId`), in the window; `author` signs it. */
export async function windowComment(
  bytes: Uint8Array,
  input: Omit<ProposeCommentInput, 'docId' | 'author'> & { replyToText?: string },
  author: string,
): Promise<Uint8Array> {
  const session = await windowSession(bytes);
  const { replyToText, ...rest } = input;
  // The window knows the threads by their own ids; a test names the thread by what it says.
  const parent = replyToText === undefined ? undefined : session.projection.comments.find((thread) => thread.body.includes(replyToText));
  if (replyToText !== undefined && !parent) throw new Error(`the window has no thread saying "${replyToText}"`);
  const validation = validateProposeComment(session.projection, { ...rest, ...(parent ? { replyToCommentId: parent.id } : {}), docId: 'okno', author });
  if (!validation.ok) throw new Error(validation.reason);
  const result = await session.proposeComment(validation.command);
  if (result.status !== 'applied') throw new Error(result.reason);
  return session.serialize();
}
