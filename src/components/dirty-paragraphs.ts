/**
 * R3c item 4: which paragraphs of the window differ from the last bytes the hub holds for it (the last save the hub
 * applied, or the bytes the window loaded). Computed from the documents themselves, not from cursor or debounce
 * state. Browser-safe (JSZip only).
 *
 * A paragraph is named by its w14:paraId. Its signature is its XML without attributes that a serializer may rewrite
 * on its own (rsid*, w14:textId, revision ids and dates), so a difference means different content, formatting or
 * tracked changes. A paragraph without a paraId is named by the closest earlier paragraph that has one. When
 * nothing can be computed the answer is null: the caller reports "unknown" and the hub refuses agent operations on
 * the document (never an empty list).
 *
 * The signature itself is computed in docx-package-cache.ts (paragraphSignaturesOfXml), once per package.
 */
import { docxPackage } from './docx-package-cache';

/** PR 6: the body and its signatures are read once per ArrayBuffer (docx-package-cache.ts), shared with story-guard.ts. */
async function paragraphSignatures(bytes: ArrayBuffer): Promise<Array<[string, string]> | null> {
  return (await docxPackage(bytes)).paragraphSignatures();
}

function grouped(signatures: Array<[string, string]>): Map<string, string> {
  const out = new Map<string, string>();
  for (const [name, signature] of signatures) out.set(name, (out.get(name) ?? '') + signature);
  return out;
}

/** paraIds of the paragraphs that differ (changed, added or removed); null when it cannot be computed. */
export async function docxDirtyParagraphs(current: ArrayBuffer, saved: ArrayBuffer): Promise<string[] | null> {
  try {
    const [left, right] = await Promise.all([paragraphSignatures(current), paragraphSignatures(saved)]);
    if (!left || !right) return null;
    const [a, b] = [grouped(left), grouped(right)];
    return [...new Set([...a.keys(), ...b.keys()])].filter((id) => a.get(id) !== b.get(id));
  } catch {
    return null;
  }
}
