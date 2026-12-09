import { listCommentRecords, type CommentRecord } from '../core/assistant-comments';
import JSZip from 'jszip';
import { protectedCommentProblemsOfPackages } from '../core/comment-protection';
import { EDITOR_SAVE_PREFIX } from './editor-sync';

/**
 * R4j C: the identity of a comment is its w14:paraId. A save from the window must not change it: for each comment of the file
 * as it is that had a usable paraId, the save is refused when
 *  - the paraId is gone while a comment of the same author and the same text is in the saved file (the window dropped or changed
 *    the id; a comment that is really deleted, with no such twin, is the lawyer's deletion and goes through);
 *  - the paraId is now on a comment of another author;
 *  - the paraId is now repeated in the package (it can no longer tell the comments apart).
 * Text edits and renumbering of w:id are allowed: they do not touch the identity.
 */
export async function commentIdentityRefusal(before: Uint8Array, after: Uint8Array): Promise<string | null> {
  const [was, now] = await Promise.all([listCommentRecords(before), listCommentRecords(after)]);
  const broken: CommentRecord[] = [];
  for (const old of was) {
    if (old.paraIds.length === 0) continue;
    const same = now.find((candidate) => candidate.paraIds.some((paraId) => old.paraIds.includes(paraId)));
    if (same) {
      if (same.author !== old.author) broken.push(old);
      continue;
    }
    // Gone (or repeated, which makes it unusable): fine only when the comment itself is gone.
    const twin = now.some((candidate) => candidate.author === old.author && candidate.text === old.text);
    if (twin) broken.push(old);
  }
  if (broken.length === 0) return null;
  const starts = broken.slice(0, 3).map((comment) => `„${comment.text.slice(0, 40)}”`).join(', ');
  return `${EDITOR_SAVE_PREFIX} Zapis zmienia identyfikator (w14:paraId) istniejących komentarzy, powtarza go albo przenosi na komentarz innego autora (liczba komentarzy: ${broken.length}; początek: ${starts}); sprawdzono identyfikator akapitu każdego komentarza przed zapisem i po nim. Komentarz zachowuje swój identyfikator przy każdym zapisie, inaczej nie da się pewnie rozpoznać, który komentarz jest oznaczony jako wewnętrzny lub wybrany do wysłania.`;
}

/**
 * R3o B5: every comment of another author or of the assistant stays as it is, by identity (src/core/comment-protection.ts):
 * its text, author, date, initials, anchor in the body, thread and w14:paraId. The lawyer's comments and replies are free
 * (D9 deletion of an assistant thread goes through the hub's own path, not a save from the window). Authors are compared
 * exactly after trimming, case-sensitive, as in editor-sync.ts. `before` should carry the paraIds the window was given.
 * A new comment of another author is not refused here (the hub has always let one in, R4h D); the window guard refuses it.
 * Returns the Polish refusal sentence, or null (also when the packages cannot be read: the other guards still apply).
 */
export async function protectedCommentsRefusal(before: Uint8Array, after: Uint8Array, lawyer: string): Promise<string | null> {
  let problems: string[] | null;
  try {
    problems = await protectedCommentProblemsOfPackages(await JSZip.loadAsync(before), await JSZip.loadAsync(after), lawyer, { allowAdded: true });
  } catch {
    return null;
  }
  if (problems === null || problems.length === 0) return null;
  return `${EDITOR_SAVE_PREFIX} Zapis zmienia komentarz innego autora lub Asystenta, a te komentarze są w oknie tylko do odczytu (liczba: ${problems.length}): ${problems.slice(0, 3).join('; ')}. Porównano treść, autora, datę, inicjały, miejsce w tekście i wątek każdego takiego komentarza przed zapisem i po nim. Własne komentarze i odpowiedzi prawnika można dodawać, zmieniać i usuwać; cały wątek Asystenta usuwa się w panelu TropWord.`;
}
