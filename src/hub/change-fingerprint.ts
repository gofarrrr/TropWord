import { createHash } from 'node:crypto';
import type { TrackedChangeSummary } from '../core/types';

/**
 * R4c-C: the fingerprint of the content of one change: a SHA-256 over its id, author, type, date, the text it removes and
 * the text it puts in, its anchor and its part. The export screen sends the fingerprints it showed; the hub compares them
 * with the document it is about to export, so a confirmation given for one content is void for another content under the
 * same id and the same revision. The fields are joined as JSON, so no two different contents write the same bytes.
 * Formatting of the runs inside a change is not among the fields the summary carries, so it is not covered.
 */
export function changeFingerprint(change: Pick<TrackedChangeSummary, 'changeId' | 'author' | 'kind' | 'date' | 'oldText' | 'newText' | 'anchorId' | 'partName'>): string {
  const content = [change.changeId, change.author, change.kind, change.date, change.oldText, change.newText, change.anchorId, change.partName ?? ''];
  return createHash('sha256').update(JSON.stringify(content), 'utf8').digest('hex');
}
