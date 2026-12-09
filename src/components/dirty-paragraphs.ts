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
 */
import JSZip from 'jszip';
import { indexXmlElements, type XmlElementSpan } from '../core/xml-spans';

const VOLATILE = /\s(?:w:rsid\w*|w14:textId|w:id|w:date|w16du:dateUtc)\s*=\s*"[^"]*"/g;

async function paragraphSignatures(bytes: ArrayBuffer): Promise<Array<[string, string]> | null> {
  const zip = await JSZip.loadAsync(bytes);
  const part = zip.file('word/document.xml');
  if (!part) return null;
  const xml = await part.async('string');
  // R3d: a nesting-aware scan; a paragraph that holds a text box (with paragraphs of its own) keeps everything up to
  // its own end tag, so text after the text box belongs to it.
  const paragraphs: XmlElementSpan[] = [];
  const walk = (elements: readonly XmlElementSpan[]) => {
    for (const element of elements) {
      if (element.name === 'w:p') paragraphs.push(element);
      walk(element.children);
    }
  };
  walk(indexXmlElements(xml));
  const out: Array<[string, string]> = [];
  let last = '';
  for (const paragraph of paragraphs) {
    const open = xml.slice(paragraph.start, paragraph.openEnd);
    const id = /\sw14:paraId\s*=\s*"([0-9A-Fa-f]{1,8})"/.exec(open)?.[1]?.toUpperCase();
    const name = id ?? last;
    if (!name) return null;
    if (id) last = id;
    out.push([name, xml.slice(paragraph.start, paragraph.end).replace(VOLATILE, '').replace(/\sw14:paraId\s*=\s*"[^"]*"/, '')]);
  }
  return out;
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
